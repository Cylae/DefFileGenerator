"""Deterministic fault-injection primitives for the virtual Modbus TCP lab."""

from __future__ import annotations

import math
import threading
from collections.abc import Sequence
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any

_MAX_TIMEOUT_DELAY_S = 5.0
_MAX_HISTORY_ENTRIES = 10_000


class FaultMode(StrEnum):
    """Supported Modbus TCP fault-injection modes."""

    NONE = "none"
    TIMEOUT = "timeout"
    ILLEGAL_FUNCTION = "illegal_function"
    ILLEGAL_DATA_ADDRESS = "illegal_data_address"
    ILLEGAL_DATA_VALUE = "illegal_data_value"
    SLAVE_DEVICE_FAILURE = "slave_device_failure"
    TRUNCATED_FRAME = "truncated_frame"
    TID_MISMATCH = "tid_mismatch"
    ENDIAN_SWAP_FAULT = "endian_swap_fault"
    OFFSET_PLUS_ONE_SKEW = "offset_plus_one_skew"
    SENTINEL_NAN = "sentinel_nan"


EXCEPTION_CODES: dict[FaultMode, int] = {
    FaultMode.ILLEGAL_FUNCTION: 0x01,
    FaultMode.ILLEGAL_DATA_ADDRESS: 0x02,
    FaultMode.ILLEGAL_DATA_VALUE: 0x03,
    FaultMode.SLAVE_DEVICE_FAILURE: 0x04,
}


@dataclass(frozen=True)
class FaultRule:
    """Deterministic fault-injection rule matching Modbus TCP requests."""

    mode: FaultMode
    fc: int | None = None
    address_start: int | None = None
    address_end: int | None = None
    address: int | None = None
    unit_id: int | None = None
    trigger_on_call: int = 1
    repeat: int | None = 1
    delay_s: float = 0.25
    drop_response: bool = True

    def __post_init__(self) -> None:
        if not isinstance(self.mode, FaultMode):
            object.__setattr__(self, "mode", FaultMode(str(self.mode)))
        for int_field in (
            "fc",
            "address_start",
            "address_end",
            "address",
            "unit_id",
            "trigger_on_call",
            "repeat",
        ):
            val = getattr(self, int_field)
            if val is not None:
                if isinstance(val, bool):
                    raise TypeError(f"{int_field} must not be a bool, got {val!r}")
                if not isinstance(val, int):
                    raise TypeError(f"{int_field} must be an int, got {type(val).__name__}")
        if isinstance(self.delay_s, bool):
            raise TypeError(f"delay_s must not be a bool, got {self.delay_s!r}")
        if not isinstance(self.delay_s, (int, float)):
            raise TypeError(f"delay_s must be a float/int, got {type(self.delay_s).__name__}")
        if self.fc is not None and not (1 <= self.fc <= 255):
            raise ValueError(f"fc out of range: {self.fc}")
        if self.unit_id is not None and not (0 <= self.unit_id <= 255):
            raise ValueError(f"unit_id out of range: {self.unit_id}")
        if self.trigger_on_call < 1:
            raise ValueError(f"trigger_on_call must be >= 1, got {self.trigger_on_call}")
        if self.repeat is not None and self.repeat < 0:
            raise ValueError(f"repeat must be >= 0 or None, got {self.repeat}")
        if not math.isfinite(self.delay_s) or self.delay_s < 0.0:
            raise ValueError(f"delay_s must be finite and >= 0, got {self.delay_s}")
        if self.delay_s > _MAX_TIMEOUT_DELAY_S:
            object.__setattr__(self, "delay_s", _MAX_TIMEOUT_DELAY_S)
        if self.address is not None:
            if not (0 <= self.address <= 65535):
                raise ValueError(f"address out of range: {self.address}")
            if self.address_start is None and self.address_end is None:
                object.__setattr__(self, "address_start", self.address)
                object.__setattr__(self, "address_end", self.address)
        if self.address_start is not None and not (0 <= self.address_start <= 65535):
            raise ValueError(f"address_start out of range: {self.address_start}")
        if self.address_end is not None and not (0 <= self.address_end <= 65535):
            raise ValueError(f"address_end out of range: {self.address_end}")
        if (
            self.address_start is not None
            and self.address_end is not None
            and self.address_start > self.address_end
        ):
            raise ValueError(
                f"address_start ({self.address_start}) must be <= address_end ({self.address_end})"
            )

    def matches(self, unit_id: int, fc: int, start_addr: int, count: int) -> bool:
        """Return True if this rule targets the given Modbus TCP read request."""
        if self.unit_id is not None and self.unit_id != unit_id:
            return False
        if self.fc is not None and self.fc != fc:
            return False
        if self.address_start is not None or self.address_end is not None:
            req_end = start_addr + max(count, 1) - 1
            lo = 0 if self.address_start is None else self.address_start
            hi = 65535 if self.address_end is None else self.address_end
            if req_end < lo or start_addr > hi:
                return False
        return True


@dataclass
class FaultInjector:
    """Thread-safe deterministic fault injector for VirtualModbusServer."""

    rules: list[FaultRule] = field(default_factory=list)

    def __post_init__(self) -> None:
        self.rules = list(self.rules)
        self._lock = threading.Lock()
        self._call_counts: dict[int, int] = {}
        self._history: list[dict[str, Any]] = []

    def add_rule(self, rule: FaultRule) -> None:
        """Append a fault rule under lock."""
        with self._lock:
            self.rules.append(rule)

    def reset(self) -> None:
        """Reset all per-rule call counters and fault history."""
        with self._lock:
            self._call_counts.clear()
            self._history.clear()

    def clear(self) -> None:
        """Remove all rules and reset counters/history."""
        with self._lock:
            self.rules.clear()
            self._call_counts.clear()
            self._history.clear()

    @property
    def history(self) -> list[dict[str, Any]]:
        """Return a snapshot list of injected fault events."""
        with self._lock:
            return list(self._history)

    @property
    def call_counts(self) -> dict[int, int]:
        """Return a snapshot of matching call counts keyed by rule index."""
        with self._lock:
            return dict(self._call_counts)

    def evaluate(self, unit_id: int, fc: int, start_addr: int, count: int) -> FaultRule | None:
        """Evaluate matching rules in order and return the first triggered fault rule."""
        with self._lock:
            for idx, rule in enumerate(self.rules):
                if not rule.matches(unit_id, fc, start_addr, count):
                    continue
                call_num = self._call_counts.get(idx, 0) + 1
                self._call_counts[idx] = call_num
                if call_num < rule.trigger_on_call:
                    continue
                if rule.repeat is not None and call_num >= rule.trigger_on_call + rule.repeat:
                    continue
                if rule.mode == FaultMode.NONE:
                    return None
                if len(self._history) < _MAX_HISTORY_ENTRIES:
                    self._history.append(
                        {
                            "rule_index": idx,
                            "mode": rule.mode.value,
                            "unit_id": unit_id,
                            "fc": fc,
                            "start_addr": start_addr,
                            "count": count,
                            "call_num": call_num,
                        }
                    )
                return rule
            return None


def make_single_fault(
    mode: FaultMode,
    *,
    fc: int | None = None,
    address_start: int | None = None,
    address_end: int | None = None,
    address: int | None = None,
    unit_id: int | None = None,
    trigger_on_call: int = 1,
    repeat: int | None = 1,
    delay_s: float = 0.25,
    drop_response: bool = True,
) -> FaultInjector:
    """Convenience helper building a FaultInjector with one deterministic rule."""
    return FaultInjector(
        rules=[
            FaultRule(
                mode=mode,
                fc=fc,
                address_start=address_start,
                address_end=address_end,
                address=address,
                unit_id=unit_id,
                trigger_on_call=trigger_on_call,
                repeat=repeat,
                delay_s=delay_s,
                drop_response=drop_response,
            )
        ]
    )


__all__: Sequence[str] = [
    "EXCEPTION_CODES",
    "FaultInjector",
    "FaultMode",
    "FaultRule",
    "make_single_fault",
]
