#!/usr/bin/env python3
"""Read-only live commissioning and Modbus probing CLI commands."""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
from dataclasses import asdict
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from DefFileGenerator.virtual_lab.live_prober import (
        AddressFingerprintResult,
        EndiannessFingerprintResult,
        ModbusTransport,
        SunSpecDiscoveryResult,
        TargetIdentity,
    )


def _create_target_and_transport(
    args: argparse.Namespace,
) -> tuple[TargetIdentity, ModbusTransport]:
    from DefFileGenerator.virtual_lab.live_prober import (
        RtuModbusTransport,
        TargetIdentity,
        TcpModbusTransport,
    )

    host = getattr(args, "host", None)
    rtu_port = getattr(args, "rtu_port", None)
    unit_id = int(getattr(args, "unit_id", 1))
    timeout = float(getattr(args, "timeout", 2.0))

    if host and rtu_port:
        raise ValueError("Specify either --host (TCP) or --rtu-port (RTU), not both.")
    if not host and not rtu_port:
        raise ValueError("Either --host (TCP) or --rtu-port (RTU) is required.")

    if host:
        port = int(getattr(args, "port", 502))
        target = TargetIdentity(transport="tcp", endpoint=f"{host}:{port}", unit_id=unit_id)
        transport: ModbusTransport = TcpModbusTransport(host=host, port=port, timeout=timeout)
        return target, transport

    baudrate = int(getattr(args, "baudrate", 9600))
    target = TargetIdentity(transport="rtu", endpoint=str(rtu_port), unit_id=unit_id)
    transport = RtuModbusTransport(port=str(rtu_port), baudrate=baudrate, timeout=timeout)
    return target, transport


def verify_live_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'verify-live': strictly read-only live CSV verification."""
    from DefFileGenerator.virtual_lab.live_prober import (
        LiveProber,
        ModbusProtocolError,
        OptionalDependencyError,
        ReadOnlySafetyError,
        verify_live_definition,
    )

    definition_file = str(getattr(args, "definition_file", ""))
    as_json = bool(getattr(args, "json", False))
    max_registers = int(getattr(args, "max_registers", 250))
    fingerprint = bool(getattr(args, "fingerprint", False))
    timeout = float(getattr(args, "timeout", 2.0))

    if not definition_file or not os.path.isfile(definition_file):
        msg = f"Definition file not found: {definition_file}"
        if as_json:
            print(json.dumps({"passed": False, "error": msg}, indent=2))
        else:
            logging.error(msg)
        sys.exit(1)

    try:
        target, transport = _create_target_and_transport(args)
    except ValueError as exc:
        if as_json:
            print(json.dumps({"passed": False, "error": str(exc)}, indent=2))
        else:
            logging.error(str(exc))
        sys.exit(1)

    try:
        with LiveProber(
            target=target,
            transport=transport,
            allow_writes=False,
            timeout=timeout,
        ) as prober:
            try:
                report = verify_live_definition(
                    definition_file,
                    prober=prober,
                    max_registers=max_registers,
                    timeout=timeout,
                    fingerprint=fingerprint,
                )
            finally:
                transport.close()
    except OptionalDependencyError as exc:
        if as_json:
            print(
                json.dumps(
                    {"passed": False, "error_code": exc.code, "error": str(exc)},
                    indent=2,
                )
            )
        else:
            logging.error(f"[{exc.code}] {exc}")
        sys.exit(1)
    except (
        OSError,
        EOFError,
        TimeoutError,
        ValueError,
        ModbusProtocolError,
        ReadOnlySafetyError,
        RuntimeError,
    ) as exc:
        if as_json:
            print(json.dumps({"passed": False, "error": str(exc)}, indent=2))
        else:
            logging.error(f"Live verification error: {exc}")
        sys.exit(1)

    if as_json:
        print(json.dumps(report.to_dict(), indent=2, allow_nan=False))
    else:
        logging.info(
            f"Live verification ({report.target.transport}://{report.target.endpoint} "
            f"unit={report.target.unit_id}): {report.ok_count}/{report.checked_count} OK, "
            f"{report.skipped_count} skipped, {report.read_errors} read error(s), "
            f"{report.non_finite_count} non-finite."
        )
        for diag in report.diagnostics:
            logging.warning(diag)
        for chk in report.checks:
            if chk.status in {"read_error", "non_finite"}:
                logging.error(
                    f"  Row {chk.index} ({chk.name} FC{chk.fc}@{chk.address} {chk.dtype}): "
                    f"{chk.error}"
                )

    if not report.passed:
        sys.exit(1)


def probe_command(args: argparse.Namespace) -> None:
    """Subcommand handler for 'probe': strictly read-only SunSpec & protocol fingerprinting."""
    from DefFileGenerator.virtual_lab.live_prober import (
        LiveProber,
        ModbusProtocolError,
        OptionalDependencyError,
        ReadOnlySafetyError,
    )

    as_json = bool(getattr(args, "json", False))
    want_sunspec = bool(getattr(args, "sunspec", False))
    want_fingerprint = bool(getattr(args, "fingerprint", False))
    run_sunspec = want_sunspec or not want_fingerprint
    base_arg = getattr(args, "base", None)
    timeout = float(getattr(args, "timeout", 2.0))

    try:
        target, transport = _create_target_and_transport(args)
    except ValueError as exc:
        if as_json:
            print(json.dumps({"found": False, "error": str(exc)}, indent=2))
        else:
            logging.error(str(exc))
        sys.exit(1)

    sunspec_res: SunSpecDiscoveryResult | None = None
    addr_fp: AddressFingerprintResult | None = None
    endian_fp: EndiannessFingerprintResult | None = None

    try:
        with LiveProber(
            target=target,
            transport=transport,
            allow_writes=False,
            timeout=timeout,
        ) as prober:
            try:
                if run_sunspec:
                    bases = (int(base_arg),) if base_arg is not None else (40000, 40001, 50000)
                    sunspec_res = prober.probe_sunspec(base_addresses=bases)

                if want_fingerprint:
                    probe_base = (
                        sunspec_res.base_address
                        if sunspec_res is not None and sunspec_res.base_address is not None
                        else (int(base_arg) if base_arg is not None else 40000)
                    )
                    probe_fc = (
                        sunspec_res.fc
                        if sunspec_res is not None and sunspec_res.fc is not None
                        else 3
                    )
                    addr_fp = prober.fingerprint_address_convention(
                        [
                            {
                                "fc": probe_fc,
                                "address": probe_base,
                                "dtype": "U32",
                                "expected_value": 0x53756E53,
                                "label": "SunS",
                            }
                        ]
                    )
                    try:
                        endian_addr = probe_base + (addr_fp.offset_delta or 0)
                        if 0 <= endian_addr <= 65534:
                            endian_fp = prober.fingerprint_endianness(
                                probe_fc,
                                endian_addr,
                                expected_value=0x53756E53,
                                dtype="U32",
                            )
                    except (OptionalDependencyError, ReadOnlySafetyError):
                        raise
                    except (ModbusProtocolError, RuntimeError, OSError, TimeoutError, EOFError):
                        endian_fp = None
            finally:
                transport.close()
    except OptionalDependencyError as exc:
        if as_json:
            print(
                json.dumps(
                    {"found": False, "error_code": exc.code, "error": str(exc)},
                    indent=2,
                )
            )
        else:
            logging.error(f"[{exc.code}] {exc}")
        sys.exit(1)
    except (
        OSError,
        EOFError,
        TimeoutError,
        ValueError,
        ModbusProtocolError,
        ReadOnlySafetyError,
        RuntimeError,
    ) as exc:
        if as_json:
            print(json.dumps({"found": False, "error": str(exc)}, indent=2))
        else:
            logging.error(f"Live probe error: {exc}")
        sys.exit(1)

    payload: dict[str, Any] = {
        "target": asdict(target),
        "read_only": True,
    }
    if sunspec_res is not None:
        payload["sunspec"] = sunspec_res.to_dict()
    if want_fingerprint:
        payload["fingerprint"] = {
            "address_convention": addr_fp.to_dict() if addr_fp is not None else None,
            "endianness": endian_fp.to_dict() if endian_fp is not None else None,
        }

    if as_json:
        print(json.dumps(payload, indent=2, allow_nan=False))
    else:
        if sunspec_res is not None:
            if sunspec_res.found:
                logging.info(
                    f"SunSpec detected at FC{sunspec_res.fc} base={sunspec_res.base_address}: "
                    f"{len(sunspec_res.models)} model(s) discovered."
                )
                for m in sunspec_res.models:
                    logging.info(
                        f"  Model {m.model_id} ({m.name}, {m.category}) "
                        f"@{m.start_addr} len={m.length} points={m.point_count}"
                    )
            else:
                logging.warning(
                    f"No SunSpec header (0x53756E53) found at bases {sunspec_res.scanned_bases}."
                )
        if addr_fp is not None:
            logging.info(
                f"Address convention fingerprint: {addr_fp.detected_convention} "
                f"(offset_delta={addr_fp.offset_delta}, confidence={addr_fp.confidence:.2f})"
            )
        if endian_fp is not None:
            logging.info(
                f"Endianness fingerprint: {endian_fp.detected_byte_order} "
                f"(confidence={endian_fp.confidence:.2f})"
            )

    if run_sunspec and (sunspec_res is None or not sunspec_res.found):
        sys.exit(1)
    if (
        not run_sunspec
        and want_fingerprint
        and (addr_fp is None or addr_fp.offset_delta is None)
        and (endian_fp is None or endian_fp.detected_byte_order is None)
    ):
        sys.exit(1)
