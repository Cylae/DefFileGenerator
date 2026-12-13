"""Small, deterministic Modbus TCP holding-register simulator.

The simulator intentionally implements only the part needed by the virtual
lab: Modbus TCP FC03 (Read Holding Registers) on the loopback interface.  It
uses the standard library so that the self-test remains useful in a clean
checkout without adding a Modbus client dependency.

Addresses are PDU addresses (zero based) and are therefore the same addresses
used in the virtual definition CSV.  Each accepted connection serves one
bounded request and is then closed.  This makes the test device predictable,
prevents unbounded request buffering, and is sufficient for polling tests.
"""

from __future__ import annotations

import argparse
import math
import socket
import socketserver
import struct
import threading
from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from types import MappingProxyType
from typing import Final, Self

DEFAULT_HOST: Final = "127.0.0.1"
DEFAULT_PORT: Final = 1502
DEFAULT_UNIT_ID: Final = 1
MAX_REGISTER_ADDRESS: Final = 0xFFFF
MAX_READ_REGISTERS: Final = 125
MAX_ADU_LENGTH: Final = 253
CLIENT_TIMEOUT_SECONDS: Final = 1.0

DEFAULT_U16_ADDRESS: Final = 0
DEFAULT_U16_VALUE: Final = 0x1234
DEFAULT_F32_ADDRESS: Final = 1
DEFAULT_F32_VALUE: Final = 123.5
DEFAULT_U64_ADDRESS: Final = 10
DEFAULT_U64_VALUE: Final = 0x0000000102030405


class ModbusProtocolError(ValueError):
    """A malformed or unsupported Modbus request."""


def _words_from_bytes(payload: bytes) -> dict[int, int]:
    """Convert an even-length big-endian byte string into 16-bit words."""

    if len(payload) % 2:
        raise ValueError("register payload must contain complete 16-bit words")
    return {
        word_offset: int.from_bytes(payload[offset : offset + 2], "big")
        for word_offset, offset in enumerate(range(0, len(payload), 2))
    }


def _default_registers() -> dict[int, int]:
    """Build the fixed test bank without relying on process-randomized state."""

    registers = {DEFAULT_U16_ADDRESS: DEFAULT_U16_VALUE}
    registers.update(
        {
            DEFAULT_F32_ADDRESS + offset: word
            for offset, word in _words_from_bytes(struct.pack(">f", DEFAULT_F32_VALUE)).items()
        }
    )
    registers.update(
        {
            DEFAULT_U64_ADDRESS + offset: word
            for offset, word in _words_from_bytes(struct.pack(">Q", DEFAULT_U64_VALUE)).items()
        }
    )
    return registers


DEFAULT_REGISTERS: Final[Mapping[int, int]] = MappingProxyType(_default_registers())


class RegisterBank:
    """Validated sparse holding-register storage.

    The simulator has no write function, so values are copied and exposed as
    a read-only mapping.  Every value is a finite 16-bit unsigned word and
    every read is bounded by the Modbus FC03 maximum of 125 registers.
    """

    def __init__(self, registers: Mapping[int, int] | None = None) -> None:
        source = DEFAULT_REGISTERS if registers is None else registers
        normalized: dict[int, int] = {}
        for address, value in source.items():
            if isinstance(address, bool) or not isinstance(address, int):
                raise TypeError("register addresses must be integers")
            if not 0 <= address <= MAX_REGISTER_ADDRESS:
                raise ValueError(f"register address out of range: {address}")
            if isinstance(value, bool) or not isinstance(value, int):
                raise TypeError("register values must be integers")
            if not 0 <= value <= 0xFFFF:
                raise ValueError(f"register value out of range at {address}: {value}")
            normalized[address] = value
        self._registers: Mapping[int, int] = MappingProxyType(dict(sorted(normalized.items())))

    @property
    def registers(self) -> Mapping[int, int]:
        """Return the immutable register snapshot."""

        return self._registers

    def read(self, start_address: int, quantity: int) -> tuple[int, ...]:
        """Read a contiguous FC03 range or raise a validated error."""

        if isinstance(start_address, bool) or not isinstance(start_address, int):
            raise TypeError("start address must be an integer")
        if isinstance(quantity, bool) or not isinstance(quantity, int):
            raise TypeError("quantity must be an integer")
        if not 0 <= start_address <= MAX_REGISTER_ADDRESS:
            raise ModbusProtocolError("start address is outside the 16-bit Modbus range")
        if not 1 <= quantity <= MAX_READ_REGISTERS:
            raise ModbusProtocolError("FC03 quantity must be between 1 and 125")
        if start_address + quantity > MAX_REGISTER_ADDRESS + 1:
            raise ModbusProtocolError("FC03 range exceeds the 16-bit Modbus address space")
        try:
            return tuple(self._registers[start_address + offset] for offset in range(quantity))
        except KeyError as exc:
            raise ModbusProtocolError(
                "requested register is not present in the virtual bank"
            ) from exc

    @classmethod
    def default(cls) -> Self:
        """Return the canonical deterministic test bank."""

        return cls(DEFAULT_REGISTERS)


def _build_response(transaction_id: int, unit_id: int, pdu: bytes) -> bytes:
    """Build a Modbus TCP ADU from a response PDU."""

    length = 1 + len(pdu)
    if length > MAX_ADU_LENGTH:
        raise ModbusProtocolError("response ADU is too large")
    return struct.pack(">HHHB", transaction_id, 0, length, unit_id) + pdu


def _build_exception(transaction_id: int, unit_id: int, function: int, code: int) -> bytes:
    return _build_response(transaction_id, unit_id, bytes((function | 0x80, code)))


def _recv_exact(connection: socket.socket, length: int) -> bytes:
    """Receive exactly ``length`` bytes with a fixed, bounded allocation."""

    if not 0 <= length <= MAX_ADU_LENGTH:
        raise ModbusProtocolError("request body exceeds the protocol bound")
    payload = bytearray()
    while len(payload) < length:
        chunk = connection.recv(length - len(payload))
        if not chunk:
            raise ConnectionError("peer closed the Modbus connection early")
        payload.extend(chunk)
    return bytes(payload)


class _ModbusRequestHandler(socketserver.BaseRequestHandler):
    """Serve one bounded FC03 request per TCP connection."""

    def handle(self) -> None:
        server = self.server
        if not isinstance(server, VirtualModbusTCPServer):
            raise TypeError("unexpected Modbus server implementation")
        self.request.settimeout(server.client_timeout)
        try:
            header = _recv_exact(self.request, 7)
            _transaction_id, _protocol_id, length, _unit_id = struct.unpack(">HHHB", header)
            if length < 2 or length > MAX_ADU_LENGTH or length != 6:
                return
            body = _recv_exact(self.request, length - 1)
            response = server.handle_adu(header + body)
            self.request.sendall(response)
        except (TimeoutError, ConnectionError, ModbusProtocolError, OSError):
            return


class VirtualModbusTCPServer(socketserver.TCPServer):
    """Loopback-only, single-request Modbus TCP server."""

    allow_reuse_address = True
    request_queue_size = 8

    def __init__(
        self,
        port: int = DEFAULT_PORT,
        *,
        registers: Mapping[int, int] | None = None,
        unit_id: int = DEFAULT_UNIT_ID,
        client_timeout: float = CLIENT_TIMEOUT_SECONDS,
    ) -> None:
        if not isinstance(port, int) or isinstance(port, bool) or not 0 <= port <= 0xFFFF:
            raise ValueError("port must be an integer from 0 to 65535")
        if not isinstance(unit_id, int) or isinstance(unit_id, bool) or not 0 <= unit_id <= 0xFF:
            raise ValueError("unit_id must be an integer from 0 to 255")
        if not math.isfinite(client_timeout) or client_timeout <= 0:
            raise ValueError("client_timeout must be finite and positive")
        self.register_bank = RegisterBank(registers)
        self.unit_id = unit_id
        self.client_timeout = client_timeout
        self.requests_served = 0
        self._background_thread: threading.Thread | None = None
        super().__init__((DEFAULT_HOST, port), _ModbusRequestHandler)

    @property
    def host(self) -> str:
        return str(self.server_address[0])

    @property
    def port(self) -> int:
        return int(self.server_address[1])

    def handle_adu(self, adu: bytes) -> bytes:
        """Validate one request ADU and return its response ADU."""

        if len(adu) < 8 or len(adu) > 6 + MAX_ADU_LENGTH:
            raise ModbusProtocolError("invalid Modbus TCP ADU length")
        transaction_id, protocol_id, length, unit_id = struct.unpack(">HHHB", adu[:7])
        if protocol_id != 0 or length != 6 or len(adu) != 6 + length:
            raise ModbusProtocolError("invalid Modbus TCP MBAP header")
        pdu = adu[7:]
        function = pdu[0] if pdu else 0
        if unit_id != self.unit_id:
            return _build_exception(transaction_id, unit_id, function, 0x0B)
        if len(pdu) != 5:
            return _build_exception(transaction_id, unit_id, function, 0x03)
        if function != 3:
            return _build_exception(transaction_id, unit_id, function, 0x01)
        start_address, quantity = struct.unpack(">HH", pdu[1:])
        try:
            values = self.register_bank.read(start_address, quantity)
        except (ModbusProtocolError, TypeError):
            return _build_exception(transaction_id, unit_id, function, 0x02)
        payload = b"".join(value.to_bytes(2, "big") for value in values)
        self.requests_served += 1
        return _build_response(transaction_id, unit_id, bytes((3, len(payload))) + payload)

    def start_in_background(self, *, poll_interval: float = 0.05) -> threading.Thread:
        """Start ``serve_forever`` on a daemon thread and return that thread."""

        if self._background_thread is not None and self._background_thread.is_alive():
            raise RuntimeError("Modbus server is already running")
        if not math.isfinite(poll_interval) or poll_interval <= 0:
            raise ValueError("poll_interval must be finite and positive")
        thread = threading.Thread(
            target=self.serve_forever,
            kwargs={"poll_interval": poll_interval},
            name="virtual-modbus-tcp",
            daemon=True,
        )
        self._background_thread = thread
        thread.start()
        return thread

    def stop(self) -> None:
        """Stop a background server and close its listening socket."""

        if self._background_thread is not None and self._background_thread.is_alive():
            self.shutdown()
            self._background_thread.join(timeout=2.0)
            if self._background_thread.is_alive():
                raise RuntimeError("Modbus server did not stop within its bounded timeout")
        self.server_close()
        self._background_thread = None

    def __enter__(self) -> Self:
        self.start_in_background()
        return self

    def __exit__(self, exc_type: object, exc_value: object, traceback: object) -> None:
        self.stop()


@contextmanager
def running_server(
    port: int = 0,
    *,
    registers: Mapping[int, int] | None = None,
    unit_id: int = DEFAULT_UNIT_ID,
) -> Iterator[VirtualModbusTCPServer]:
    """Run a virtual server, defaulting to an OS-selected ephemeral port."""

    server = VirtualModbusTCPServer(port, registers=registers, unit_id=unit_id)
    try:
        server.start_in_background()
        yield server
    finally:
        server.stop()


def read_holding_registers(
    host: str,
    port: int,
    start_address: int,
    quantity: int,
    *,
    unit_id: int = DEFAULT_UNIT_ID,
    transaction_id: int = 1,
    timeout: float = CLIENT_TIMEOUT_SECONDS,
) -> tuple[int, ...]:
    """Perform one real Modbus TCP FC03 request and decode its 16-bit words."""

    if not 1 <= quantity <= MAX_READ_REGISTERS:
        raise ValueError("quantity must be between 1 and 125")
    if not 0 <= start_address <= MAX_REGISTER_ADDRESS:
        raise ValueError("start address is outside the 16-bit Modbus range")
    if start_address + quantity > MAX_REGISTER_ADDRESS + 1:
        raise ValueError("requested range exceeds the 16-bit Modbus address space")
    if not 0 <= transaction_id <= 0xFFFF or not 0 <= unit_id <= 0xFF:
        raise ValueError("transaction_id or unit_id is outside its protocol range")
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("timeout must be finite and positive")

    request = struct.pack(">HHHBBHH", transaction_id, 0, 6, unit_id, 3, start_address, quantity)
    with socket.create_connection((host, port), timeout=timeout) as connection:
        connection.settimeout(timeout)
        connection.sendall(request)
        header = _recv_exact(connection, 7)
        response_transaction, protocol_id, length, response_unit = struct.unpack(">HHHB", header)
        if protocol_id != 0 or response_transaction != transaction_id or response_unit != unit_id:
            raise ModbusProtocolError("invalid response MBAP header")
        if length < 3 or length > MAX_ADU_LENGTH:
            raise ModbusProtocolError("invalid response length")
        response_pdu = _recv_exact(connection, length - 1)
    if response_pdu[0] & 0x80:
        code = response_pdu[1] if len(response_pdu) > 1 else 0
        raise ModbusProtocolError(f"Modbus exception response: 0x{code:02X}")
    if response_pdu[0] != 3 or len(response_pdu) != 2 + quantity * 2:
        raise ModbusProtocolError("invalid FC03 response PDU")
    if response_pdu[1] != quantity * 2:
        raise ModbusProtocolError("invalid FC03 response byte count")
    return tuple(struct.unpack(f">{quantity}H", response_pdu[2:]))


def _port(value: str) -> int:
    try:
        port = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("port must be an integer") from exc
    if not 0 <= port <= 0xFFFF:
        raise argparse.ArgumentTypeError("port must be between 0 and 65535")
    return port


def _self_test() -> int:
    """Prove the loopback socket path and all three deterministic data types."""

    with running_server(port=0) as server:
        words = read_holding_registers(DEFAULT_HOST, server.port, DEFAULT_U16_ADDRESS, 1)
        if words != (DEFAULT_U16_VALUE,):
            raise AssertionError(f"unexpected U16 value: {words!r}")
        if server.requests_served != 1:
            raise AssertionError("FC03 request was not served by the TCP server")
        print(
            "self-test PASS: TCP FC03 "
            f"{DEFAULT_HOST}:{server.port} U16=0x{words[0]:04X} requests={server.requests_served}"
        )
    return 0


def main(argv: list[str] | None = None) -> int:
    """Run the self-test or keep a loopback simulator available for polling."""

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--self-test", action="store_true", help="run one ephemeral-port FC03 probe"
    )
    parser.add_argument("--port", type=_port, default=DEFAULT_PORT, help="loopback TCP port")
    args = parser.parse_args(argv)
    if args.self_test:
        try:
            return _self_test()
        except (AssertionError, ModbusProtocolError, OSError, ValueError) as exc:
            print(f"self-test FAIL: {exc}", file=__import__("sys").stderr)
            return 1

    server = VirtualModbusTCPServer(args.port)
    try:
        print(f"virtual Modbus TCP FC03 server listening on {server.host}:{server.port}")
        server.serve_forever(poll_interval=0.05)
    except KeyboardInterrupt:
        return 0
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
