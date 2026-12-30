"""Read-only-by-default LiveProber session, fingerprinting, and SunSpec scan."""

from __future__ import annotations

import math
import re
import threading
from collections import OrderedDict
from collections.abc import Mapping, Sequence
from typing import Any

from DefFileGenerator.sunspec.models_registry import get_sunspec_model
from DefFileGenerator.virtual_lab.live_constants import (
    _BYTE_ORDER_SUFFIX,
    _MAX_SUNSPEC_MODELS,
    _TYPE_WORD_MAP,
    _VALID_BYTE_ORDERS,
    _WRITE_FCS,
)
from DefFileGenerator.virtual_lab.live_errors import (
    ModbusProtocolError,
    OptionalDependencyError,
    ReadOnlySafetyError,
)
from DefFileGenerator.virtual_lab.live_results import (
    AddressFingerprintResult,
    AddressProbeSpec,
    DiscoveredSunSpecModel,
    EndiannessFingerprintResult,
    SunSpecDiscoveryResult,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    ModbusTransport,
    TargetIdentity,
    _build_transport_for_target,
    _validate_fc_int,
    _validate_int_bounds,
    _validate_read_span,
    _validate_timeout,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _word_count_for_type,
    decode_registers,
)


def _categorize_sunspec_model(model_id: int) -> str:
    if model_id == 1:
        return "Common"
    if 100 <= model_id <= 199:
        return "Inverter"
    if 200 <= model_id <= 299:
        return "Meter"
    if 300 <= model_id <= 399:
        return "Environmental"
    if 400 <= model_id <= 499:
        return "StringCombiner"
    if 700 <= model_id <= 799:
        return "DER"
    if 800 <= model_id <= 899:
        return "Storage"
    return "SunSpec"


def _word_count_for_probe_type(dtype: str, raw_addr: str = "") -> int:
    clean_dtype = dtype.strip().upper()
    base = clean_dtype.split("_", 1)[0]
    if base == "STRING":
        m = re.fullmatch(r"\d+_(\d+)", raw_addr.strip())
        if m:
            byte_len = int(m.group(1))
            return max(1, (byte_len + 1) // 2)
        return 8
    if base.startswith("STR") and base[3:].isdigit():
        byte_len = int(base[3:])
        return max(1, (byte_len + 1) // 2)
    if base == "RAW":
        m = re.fullmatch(r"\d+_(\d+)", raw_addr.strip())
        if m:
            byte_len = int(m.group(1))
            return max(1, (byte_len + 1) // 2)
        return 1
    if base in _TYPE_WORD_MAP:
        return _TYPE_WORD_MAP[base]
    return _word_count_for_type(clean_dtype, None)


class LiveProber:
    """Read-only-by-default Modbus live prober with target pinning and bounded caching."""

    def __init__(
        self,
        target: TargetIdentity,
        transport: ModbusTransport | None = None,
        allow_writes: bool = False,
        *,
        timeout: float = 2.0,
        max_cache_entries: int = 1024,
    ) -> None:
        if not isinstance(target, TargetIdentity):
            raise TypeError(f"target must be TargetIdentity, got {type(target).__name__}")
        validated_timeout = _validate_timeout(timeout)
        self._target = target
        self._allow_writes = bool(allow_writes)
        self._timeout = validated_timeout
        self._max_cache_entries = _validate_int_bounds(
            max_cache_entries, "max_cache_entries", 1, 100_000
        )
        if transport is None:
            self._transport: ModbusTransport = _build_transport_for_target(
                target, timeout=validated_timeout
            )
            self._owns_transport = True
        else:
            self._transport = transport
            self._owns_transport = False
        self._cache: OrderedDict[tuple[TargetIdentity, int, int, int], tuple[Any, ...]] = (
            OrderedDict()
        )
        self._lock = threading.Lock()

    @property
    def target(self) -> TargetIdentity:
        return self._target

    @property
    def allow_writes(self) -> bool:
        return self._allow_writes

    @property
    def cache_size(self) -> int:
        with self._lock:
            return len(self._cache)

    def clear_cache(self) -> None:
        with self._lock:
            self._cache.clear()

    def close(self) -> None:
        with self._lock:
            self._cache.clear()
        if self._owns_transport:
            self._transport.close()

    def __enter__(self) -> LiveProber:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def retarget(
        self,
        new_target: TargetIdentity,
        *,
        transport: ModbusTransport | None = None,
    ) -> None:
        """Switch pinned target and immediately invalidate all cached probe responses."""
        if not isinstance(new_target, TargetIdentity):
            raise TypeError(f"new_target must be TargetIdentity, got {type(new_target).__name__}")
        with self._lock:
            self._cache.clear()
            old_target = self._target
            self._target = new_target
            if transport is not None:
                if self._owns_transport:
                    self._transport.close()
                self._transport = transport
                self._owns_transport = False
            elif self._owns_transport and (
                new_target.transport != old_target.transport
                or new_target.endpoint != old_target.endpoint
            ):
                self._transport.close()
                self._transport = _build_transport_for_target(new_target, timeout=self._timeout)

    def _assert_target_matches(self, target: TargetIdentity | None) -> None:
        if target is not None and target != self._target:
            with self._lock:
                self._cache.clear()
            raise ReadOnlySafetyError(
                f"Target identity mismatch: expected {self._target!r}, got {target!r}.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )

    def _assert_write_allowed(
        self,
        *,
        target: TargetIdentity | None = None,
        fc: int | None = None,
    ) -> None:
        self._assert_target_matches(target)
        if not self._allow_writes:
            fc_label = f" (FC{fc:02d})" if fc is not None else ""
            raise ReadOnlySafetyError(
                f"Write operation{fc_label} blocked: LiveProber is read-only (allow_writes=False).",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )

    def _cache_get(self, key: tuple[TargetIdentity, int, int, int]) -> list[Any] | None:
        with self._lock:
            val = self._cache.get(key)
            if val is None:
                return None
            self._cache.move_to_end(key)
            return list(val)

    def _cache_put(self, key: tuple[TargetIdentity, int, int, int], values: Sequence[Any]) -> None:
        with self._lock:
            if key[0] != self._target:
                return
            self._cache[key] = tuple(values)
            self._cache.move_to_end(key)
            while len(self._cache) > self._max_cache_entries:
                self._cache.popitem(last=False)

    def read_coils(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[bool]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 1, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [bool(x) for x in cached]
        result = [bool(x) for x in self._transport.read_coils(self._target.unit_id, addr, cnt)]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_discrete_inputs(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[bool]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 2, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [bool(x) for x in cached]
        result = [
            bool(x) for x in self._transport.read_discrete_inputs(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_holding_registers(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 3, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [int(x) for x in cached]
        result = [
            int(x) & 0xFFFF
            for x in self._transport.read_holding_registers(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_input_registers(
        self,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        self._assert_target_matches(target)
        addr, cnt = _validate_read_span(address, count)
        key = (self._target, 4, addr, cnt)
        if use_cache:
            cached = self._cache_get(key)
            if cached is not None:
                return [int(x) for x in cached]
        result = [
            int(x) & 0xFFFF
            for x in self._transport.read_input_registers(self._target.unit_id, addr, cnt)
        ]
        if use_cache:
            self._cache_put(key, result)
        return result

    def read_fc(
        self,
        fc: int,
        address: int,
        count: int = 1,
        *,
        use_cache: bool = True,
        target: TargetIdentity | None = None,
    ) -> list[int]:
        """Dispatch a strictly read-only Modbus function code (FC01..FC04)."""
        self._assert_target_matches(target)
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            raise ReadOnlySafetyError(
                f"Write function code FC{fc_int:02d} blocked by read-only guard.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )
        if fc_int == 1:
            return [
                int(b) for b in self.read_coils(address, count, use_cache=use_cache, target=target)
            ]
        if fc_int == 2:
            return [
                int(b)
                for b in self.read_discrete_inputs(
                    address, count, use_cache=use_cache, target=target
                )
            ]
        if fc_int == 3:
            return self.read_holding_registers(address, count, use_cache=use_cache, target=target)
        if fc_int == 4:
            return self.read_input_registers(address, count, use_cache=use_cache, target=target)
        raise ValueError(f"Unsupported Modbus read function code: {fc!r}")

    def write_coil(
        self,
        address: int,
        value: bool,
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=5)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        write_fn = getattr(self._transport, "write_coil", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, bool(value))
            return
        raise NotImplementedError("Underlying transport does not implement write_coil (FC05)")

    def write_coils(
        self,
        address: int,
        values: Sequence[bool],
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=15)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        write_fn = getattr(self._transport, "write_coils", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, [bool(v) for v in values])
            return
        raise NotImplementedError("Underlying transport does not implement write_coils (FC15)")

    def write_register(
        self,
        address: int,
        value: int,
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=6)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        val = _validate_int_bounds(value, "value", 0, 0xFFFF)
        self._transport.write_register(self._target.unit_id, addr, val)

    def write_registers(
        self,
        address: int,
        values: Sequence[int],
        *,
        target: TargetIdentity | None = None,
    ) -> None:
        self._assert_write_allowed(target=target, fc=16)
        addr = _validate_int_bounds(address, "address", 0, 65535)
        norm_vals = [_validate_int_bounds(v, "value", 0, 0xFFFF) for v in values]
        write_fn = getattr(self._transport, "write_registers", None)
        if callable(write_fn):
            write_fn(self._target.unit_id, addr, norm_vals)
            return
        raise NotImplementedError("Underlying transport does not implement write_registers (FC16)")

    def execute_fc(
        self,
        fc: int,
        address: int,
        count_or_value: Any,
        *,
        target: TargetIdentity | None = None,
    ) -> Any:
        """Execute a Modbus FC, enforcing the read-only guard on all write FCs."""
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            self._assert_write_allowed(target=target, fc=fc_int)
            if fc_int == 5:
                return self.write_coil(address, bool(count_or_value), target=target)
            if fc_int == 6:
                return self.write_register(address, int(count_or_value), target=target)
            if fc_int == 15:
                return self.write_coils(address, list(count_or_value), target=target)
            if fc_int == 16:
                return self.write_registers(address, list(count_or_value), target=target)
        return self.read_fc(fc_int, address, int(count_or_value), target=target)

    def fingerprint_address_convention(
        self,
        expected_probes: Sequence[AddressProbeSpec | Mapping[str, Any]],
    ) -> AddressFingerprintResult:
        """Probe candidate offset deltas (0, -1, 1) to detect N vs N+1 vs N-1 addressing."""
        if not expected_probes:
            raise ValueError("expected_probes must contain at least one probe specification")

        specs: list[AddressProbeSpec] = []
        for item in expected_probes:
            if isinstance(item, AddressProbeSpec):
                specs.append(item)
            elif isinstance(item, Mapping):
                specs.append(
                    AddressProbeSpec(
                        fc=_validate_fc_int(item["fc"]),
                        address=_validate_int_bounds(item["address"], "address", 0, 65535),
                        dtype=str(item.get("dtype", "U16")),
                        expected_value=item.get("expected_value"),
                        expected_range=item.get("expected_range"),
                        tolerance=float(item.get("tolerance", 1e-3)),
                        label=str(item.get("label", "")),
                    )
                )
            else:
                raise TypeError(f"Unsupported probe spec type: {type(item).__name__}")

        deltas = (0, -1, 1)
        convention_names = {0: "N", -1: "N-1", 1: "N+1"}
        candidate_scores: dict[int, float] = {}
        evidence: list[str] = []

        for delta in deltas:
            total_points = 0.0
            delta_notes: list[str] = []
            for spec in specs:
                spec_fc = _validate_fc_int(spec.fc)
                probe_addr = spec.address + delta
                if not (0 <= probe_addr <= 65535):
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:out_of_bounds")
                    continue
                if spec_fc in {1, 2}:
                    word_count = 1
                elif spec_fc in {3, 4}:
                    word_count = _word_count_for_probe_type(spec.dtype)
                else:
                    raise ReadOnlySafetyError(
                        f"Probe FC{spec_fc:02d} violates read-only constraint.",
                        code="E_LIVE_READ_ONLY_VIOLATION",
                    )
                if probe_addr + word_count > 65536:
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:span_overflow")
                    continue
                try:
                    raw = self.read_fc(spec_fc, probe_addr, word_count)
                except (OptionalDependencyError, ReadOnlySafetyError):
                    raise
                except (ModbusProtocolError, RuntimeError, OSError, TimeoutError, EOFError) as exc:
                    delta_notes.append(f"fc{spec_fc}@{probe_addr}:err({exc})")
                    continue

                if spec_fc in {1, 2}:
                    decoded = float(raw[0])
                else:
                    decoded = decode_registers(raw, spec.dtype)

                if not math.isfinite(decoded):
                    delta_notes.append(f"fc{spec.fc}@{probe_addr}:non_finite")
                    continue

                if spec.expected_value is not None:
                    tol = max(spec.tolerance, abs(float(spec.expected_value)) * 1e-4)
                    if abs(decoded - float(spec.expected_value)) <= tol:
                        total_points += 1.0
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:exact")
                    else:
                        total_points += 0.1
                        delta_notes.append(
                            f"fc{spec.fc}@{probe_addr}={decoded}!=expected({spec.expected_value})"
                        )
                elif spec.expected_range is not None:
                    lo, hi = spec.expected_range
                    if lo <= decoded <= hi:
                        total_points += 1.0
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:in_range")
                    else:
                        total_points += 0.1
                        delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:out_of_range")
                else:
                    total_points += 1.0
                    delta_notes.append(f"fc{spec.fc}@{probe_addr}={decoded}:readable")

            score = round(total_points / len(specs), 4)
            candidate_scores[delta] = score
            evidence.append(
                f"delta={delta:+d} ({convention_names[delta]}): score={score:.4f} [{', '.join(delta_notes)}]"
            )

        best_delta = max(deltas, key=lambda d: (candidate_scores[d], -abs(d), -d))
        best_score = candidate_scores[best_delta]
        if best_score <= 0.0:
            return AddressFingerprintResult(
                detected_convention="unknown",
                offset_delta=None,
                confidence=0.0,
                evidence=evidence,
                candidate_scores=candidate_scores,
            )

        other_scores = sorted(
            (candidate_scores[d] for d in deltas if d != best_delta), reverse=True
        )
        second_best = other_scores[0] if other_scores else 0.0
        confidence = round(
            max(0.0, min(1.0, best_score * (1.0 - 0.5 * (second_best / best_score)))), 4
        )
        return AddressFingerprintResult(
            detected_convention=convention_names[best_delta],
            offset_delta=best_delta,
            confidence=confidence,
            evidence=evidence,
            candidate_scores=candidate_scores,
        )

    def fingerprint_endianness(
        self,
        fc: int,
        address: int,
        expected_min: float | None = None,
        expected_max: float | None = None,
        expected_value: float | int | None = None,
        *,
        dtype: str | None = None,
        tolerance: float = 1e-3,
    ) -> EndiannessFingerprintResult:
        """Read 2 or 4 words and evaluate ABCD/CDAB/BADC/DCBA byte orders."""
        fc_int = _validate_fc_int(fc)
        if fc_int in _WRITE_FCS:
            raise ReadOnlySafetyError(
                f"Endianness fingerprint FC{fc_int:02d} blocked by read-only guard.",
                code="E_LIVE_READ_ONLY_VIOLATION",
            )
        if fc_int not in {3, 4}:
            raise ValueError(f"Endianness fingerprinting requires FC 3 or 4, got {fc}")

        if dtype is None:
            resolved_dtype = (
                "U32"
                if isinstance(expected_value, int)
                and not isinstance(expected_value, bool)
                and expected_value == 0x53756E53
                else "F32"
            )
        else:
            resolved_dtype = dtype.strip().upper()
        base_dtype = resolved_dtype.split("_", 1)[0]
        if base_dtype not in {"U32", "I32", "S32", "F32", "U64", "I64", "S64", "F64"}:
            raise ValueError(f"Unsupported multi-word dtype for endianness: {resolved_dtype!r}")

        word_count = _word_count_for_probe_type(base_dtype)
        words = self.read_fc(fc, address, word_count)

        decoded_candidates: dict[str, float | None] = {}
        scores: dict[str, float] = {}
        evidence: list[str] = []

        for order in _VALID_BYTE_ORDERS:
            cand_dtype = f"{base_dtype}{_BYTE_ORDER_SUFFIX[order]}"
            val = decode_registers(words, cand_dtype)
            if not math.isfinite(val):
                decoded_candidates[order] = None
                scores[order] = 0.0
                evidence.append(f"{order}: non-finite")
                continue

            decoded_candidates[order] = val
            score = 0.0
            note = f"val={val}"

            if expected_value is not None:
                exp_f = float(expected_value)
                tol = max(tolerance, abs(exp_f) * 1e-4)
                if abs(val - exp_f) <= tol:
                    score = 1.0
                    note += " (matches expected_value)"
                else:
                    score = 0.0
                    note += f" (expected {exp_f})"
            elif expected_min is not None or expected_max is not None:
                lo = -math.inf if expected_min is None else float(expected_min)
                hi = math.inf if expected_max is None else float(expected_max)
                if lo <= val <= hi:
                    score = 1.0
                    if base_dtype in {"F32", "F64"} and 0.0 < abs(val) < 1e-9:
                        score = 0.6
                        note += " (in range, near-subnormal)"
                    else:
                        note += f" (in [{lo}, {hi}])"
                else:
                    score = 0.0
                    note += f" (outside [{lo}, {hi}])"
            else:
                if base_dtype in {"F32", "F64"}:
                    if val == 0.0 or (1e-6 <= abs(val) <= 1e9):
                        score = 0.75
                        note += " (plausible float magnitude)"
                    else:
                        score = 0.1
                        note += " (implausible float magnitude)"
                else:
                    score = 0.5
                    note += " (finite integer)"

            scores[order] = score
            evidence.append(f"{order}: {note}")

        best_order = max(_VALID_BYTE_ORDERS, key=lambda o: scores[o])
        best_score = scores[best_order]
        if best_score <= 0.0:
            return EndiannessFingerprintResult(
                detected_byte_order=None,
                confidence=0.0,
                decoded_candidates=decoded_candidates,
                evidence=evidence,
            )

        top_matches = sum(1 for o in _VALID_BYTE_ORDERS if scores[o] == best_score)
        confidence = round(best_score / top_matches, 4)
        return EndiannessFingerprintResult(
            detected_byte_order=best_order,
            confidence=confidence,
            decoded_candidates=decoded_candidates,
            evidence=evidence,
        )

    def probe_sunspec(
        self,
        *,
        base_addresses: Sequence[int] = (40000, 40001, 50000),
        fcs: Sequence[int] = (3, 4),
        max_models: int = _MAX_SUNSPEC_MODELS,
    ) -> SunSpecDiscoveryResult:
        """Scan SunSpec base addresses for 0x53756E53 and walk (ModelID, Length) models."""
        max_m = _validate_int_bounds(max_models, "max_models", 1, _MAX_SUNSPEC_MODELS)
        for fc in fcs:
            fc_int = _validate_fc_int(fc)
            if fc_int in _WRITE_FCS:
                raise ReadOnlySafetyError(
                    f"SunSpec scan FC{fc_int:02d} blocked by read-only guard.",
                    code="E_LIVE_READ_ONLY_VIOLATION",
                )
            if fc_int not in {3, 4}:
                raise ValueError(f"SunSpec scan only supports FC 3 or 4, got {fc}")

        scanned: list[int] = []
        for b in base_addresses:
            if isinstance(b, bool) or not isinstance(b, int):
                raise ValueError(f"SunSpec base_address must be an integer, got {b!r}")
            scanned.append(b)
        evidence: list[str] = []

        for base_addr in scanned:
            if not (0 <= base_addr <= 65534):
                evidence.append(f"base={base_addr}: out of bounds")
                continue
            for fc in fcs:
                try:
                    header_words = self.read_fc(fc, base_addr, 2)
                except (OptionalDependencyError, ReadOnlySafetyError):
                    raise
                except (ModbusProtocolError, RuntimeError, OSError, TimeoutError, EOFError) as exc:
                    evidence.append(f"fc{fc}@{base_addr}: read failed ({exc})")
                    continue
                magic = ((header_words[0] & 0xFFFF) << 16) | (header_words[1] & 0xFFFF)
                if magic != 0x53756E53:
                    evidence.append(f"fc{fc}@{base_addr}: magic=0x{magic:08X} != 0x53756E53")
                    continue

                evidence.append(f"fc{fc}@{base_addr}: SunS header matched (0x53756E53)")
                models: list[DiscoveredSunSpecModel] = []
                cursor = base_addr + 2
                terminated = False
                truncated = False
                max_models_reached = False

                for _ in range(max_m):
                    if not (0 <= cursor <= 65534):
                        truncated = True
                        evidence.append(f"cursor={cursor}: out of 0..65535 range")
                        break
                    try:
                        hdr = self.read_fc(fc, cursor, 2)
                    except (OptionalDependencyError, ReadOnlySafetyError):
                        raise
                    except (
                        ModbusProtocolError,
                        RuntimeError,
                        OSError,
                        TimeoutError,
                        EOFError,
                    ) as exc:
                        truncated = True
                        evidence.append(f"cursor={cursor}: header read failed ({exc})")
                        break
                    model_id = hdr[0] & 0xFFFF
                    length = hdr[1] & 0xFFFF
                    if model_id == 0xFFFF:
                        terminated = True
                        evidence.append(f"cursor={cursor}: terminator 0xFFFF (L={length})")
                        break
                    if cursor + 2 + length > 65536:
                        truncated = True
                        evidence.append(f"model={model_id}@{cursor}: span L={length} exceeds 65535")
                        break

                    model_def = get_sunspec_model(model_id)
                    if model_def is not None:
                        if model_id == 1 and length in (65, 66):
                            pts = model_def.get_points(l_common=length)
                        elif (
                            model_def.is_variable_length
                            and model_def.repeating_block_length > 0
                            and length >= model_def.standard_length
                        ):
                            repeats = (
                                length - model_def.standard_length
                            ) // model_def.repeating_block_length
                            pts = model_def.get_points(num_repeats=repeats)
                        else:
                            pts = model_def.get_points()
                        point_symbols = [p.symbol for p in pts if not p.is_pad]
                        m_name = model_def.name
                        m_desc = model_def.description
                        m_known = True
                    else:
                        point_symbols = []
                        m_name = f"Model_{model_id}"
                        m_desc = f"Vendor or unregistered SunSpec model {model_id}"
                        m_known = False

                    models.append(
                        DiscoveredSunSpecModel(
                            model_id=model_id,
                            start_addr=cursor,
                            payload_addr=cursor + 2,
                            length=length,
                            name=m_name,
                            description=m_desc,
                            category=_categorize_sunspec_model(model_id),
                            point_count=len(point_symbols),
                            known_model=m_known,
                            points=point_symbols,
                        )
                    )
                    cursor = cursor + 2 + length
                else:
                    max_models_reached = True
                    truncated = True
                    evidence.append(f"Reached max_models={max_m} safety bound")

                return SunSpecDiscoveryResult(
                    found=True,
                    fc=fc,
                    base_address=base_addr,
                    models=models,
                    terminated=terminated,
                    truncated=truncated,
                    max_models_reached=max_models_reached,
                    scanned_bases=scanned,
                    evidence=evidence,
                )

        return SunSpecDiscoveryResult(
            found=False,
            fc=None,
            base_address=None,
            models=[],
            terminated=False,
            truncated=False,
            max_models_reached=False,
            scanned_bases=scanned,
            evidence=evidence,
        )
