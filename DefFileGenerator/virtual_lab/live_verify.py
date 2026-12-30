"""Read-only verification of a WebdynSunPM CSV against a live Modbus target."""

from __future__ import annotations

import csv
import math
from pathlib import Path

from DefFileGenerator.virtual_lab.live_constants import _MAX_TOTAL_COUNT, _READ_ONLY_FCS
from DefFileGenerator.virtual_lab.live_engine import LiveProber, _word_count_for_probe_type
from DefFileGenerator.virtual_lab.live_errors import (
    ModbusProtocolError,
    OptionalDependencyError,
    ReadOnlySafetyError,
)
from DefFileGenerator.virtual_lab.live_results import (
    AddressFingerprintResult,
    AddressProbeSpec,
    EndiannessFingerprintResult,
    LiveRegisterCheck,
    LiveVerifyReport,
)
from DefFileGenerator.virtual_lab.modbus_transport import (
    ModbusTransport,
    TargetIdentity,
    _validate_int_bounds,
    _validate_timeout,
)
from DefFileGenerator.virtual_lab.register_codec import (
    _parse_sunpm_address,
    _word_count_for_type,
    decode_registers,
)


def verify_live_definition(
    csv_path: str | Path,
    prober: LiveProber | None = None,
    *,
    target: TargetIdentity | None = None,
    transport: ModbusTransport | None = None,
    max_registers: int = 250,
    timeout: float = 2.0,
    fingerprint: bool = False,
) -> LiveVerifyReport:
    """Verify a WebdynSunPM CSV against a live Modbus target strictly in read-only mode."""
    max_regs = _validate_int_bounds(max_registers, "max_registers", 1, _MAX_TOTAL_COUNT)
    validated_timeout = _validate_timeout(timeout)
    path_obj = Path(csv_path)
    if not path_obj.is_file():
        raise FileNotFoundError(f"Definition file not found: {csv_path}")

    owns_prober = False
    active_prober = prober
    if active_prober is None:
        if target is None:
            raise ValueError("Either prober or target must be provided to verify_live_definition()")
        active_prober = LiveProber(
            target=target,
            transport=transport,
            allow_writes=False,
            timeout=validated_timeout,
        )
        owns_prober = True
    elif target is not None and target != active_prober.target:
        raise ReadOnlySafetyError(
            f"Target identity mismatch: expected {active_prober.target!r}, got {target!r}.",
            code="E_LIVE_READ_ONLY_VIOLATION",
        )

    try:
        text = path_obj.read_text(encoding="utf-8-sig")
        rows = [r for r in csv.reader(text.splitlines(), delimiter=";") if r and any(r)]
        if not rows or len(rows[0]) != 11 or rows[0][0] != "Modbus":
            raise ValueError(f"Invalid WebdynSunPM 11-column header in {csv_path}")

        checks: list[LiveRegisterCheck] = []
        diagnostics: list[str] = []
        probe_candidates: list[AddressProbeSpec] = []
        endian_candidate: tuple[int, int, str] | None = None
        checked_count = 0
        ok_count = 0
        skipped_count = 0
        read_errors = 0
        non_finite_count = 0

        for cols in rows[1 : 1 + max_regs]:
            if len(cols) != 11:
                raise ValueError(f"Expected 11 columns in {csv_path}, got {len(cols)}")
            idx = int(cols[0])
            fc = int(cols[1])
            raw_addr = cols[2].strip()
            dtype = cols[3].strip().upper()
            name = cols[5].strip()
            tag = cols[6].strip()
            coef_a = float(cols[7] or "1")
            coef_b = float(cols[8] or "0")
            unit = cols[9].strip()
            action = int(cols[10] or "0")

            start_addr, bit_offset, bit_width = _parse_sunpm_address(raw_addr, dtype)

            if action == 0:
                skipped_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="skipped",
                    )
                )
                continue

            if fc not in _READ_ONLY_FCS:
                read_errors += 1
                checked_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="read_error",
                        error=f"Unsafe or unsupported function code FC={fc} in read-only mode",
                    )
                )
                continue

            checked_count += 1
            base_dtype = dtype.split("_", 1)[0]
            is_non_numeric = base_dtype in {
                "STRING",
                "RAW",
                "IP",
                "IPV6",
                "MAC",
            } or base_dtype.startswith("STR")
            word_count = (
                1
                if fc in {1, 2}
                else _word_count_for_type(dtype, bit_width, bit_offset=bit_offset)
                if not is_non_numeric
                else _word_count_for_probe_type(dtype, raw_addr)
            )

            try:
                raw = active_prober.read_fc(fc, start_addr, word_count)
            except (OptionalDependencyError, ReadOnlySafetyError):
                raise
            except (
                ModbusProtocolError,
                RuntimeError,
                OSError,
                TimeoutError,
                ValueError,
                EOFError,
            ) as exc:
                read_errors += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=[],
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="read_error",
                        error=str(exc),
                    )
                )
                if len(probe_candidates) < 20 and not is_non_numeric:
                    probe_candidates.append(
                        AddressProbeSpec(fc=fc, address=start_addr, dtype=dtype, label=name)
                    )
                continue

            if is_non_numeric:
                ok_count += 1
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=raw,
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="ok",
                    )
                )
                continue

            if fc in {1, 2}:
                raw_val = float(raw[0])
            else:
                raw_val = decode_registers(raw, dtype, bit_offset=bit_offset, bit_width=bit_width)
            scaled_val = raw_val * coef_a + coef_b

            if not (math.isfinite(raw_val) and math.isfinite(scaled_val)):
                non_finite_count += 1
                if endian_candidate is None and base_dtype in {"F32", "F64"}:
                    endian_candidate = (fc, start_addr, base_dtype)
                checks.append(
                    LiveRegisterCheck(
                        index=idx,
                        name=name,
                        tag=tag,
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        raw_words=raw,
                        value=None,
                        scaled_value=None,
                        unit=unit,
                        status="non_finite",
                        error="Decoded register value is non-finite (NaN/Infinity)",
                    )
                )
                continue

            if len(probe_candidates) < 20 and fc in {3, 4}:
                probe_candidates.append(
                    AddressProbeSpec(
                        fc=fc,
                        address=start_addr,
                        dtype=dtype,
                        label=name,
                    )
                )
            if endian_candidate is None and fc in {3, 4} and base_dtype in {"F32", "F64"}:
                endian_candidate = (fc, start_addr, base_dtype)

            ok_count += 1
            checks.append(
                LiveRegisterCheck(
                    index=idx,
                    name=name,
                    tag=tag,
                    fc=fc,
                    address=start_addr,
                    dtype=dtype,
                    raw_words=raw,
                    value=raw_val,
                    scaled_value=scaled_val,
                    unit=unit,
                    status="ok",
                )
            )

        addr_fp: AddressFingerprintResult | None = None
        endian_fp: EndiannessFingerprintResult | None = None
        if (fingerprint or read_errors > 0) and probe_candidates:
            addr_fp = active_prober.fingerprint_address_convention(probe_candidates)
            if addr_fp.offset_delta not in (None, 0):
                diagnostics.append(
                    f"Detected address skew offset_delta={addr_fp.offset_delta:+d} "
                    f"({addr_fp.detected_convention}, confidence={addr_fp.confidence:.2f})"
                )
        if (fingerprint or non_finite_count > 0) and endian_candidate is not None:
            e_fc, e_addr, e_dtype = endian_candidate
            endian_fp = active_prober.fingerprint_endianness(e_fc, e_addr, dtype=e_dtype)
            if endian_fp.detected_byte_order is not None:
                diagnostics.append(
                    f"Endianness fingerprint at FC{e_fc}@{e_addr} ({e_dtype}): "
                    f"{endian_fp.detected_byte_order} (confidence={endian_fp.confidence:.2f})"
                )

        passed = checked_count > 0 and read_errors == 0 and non_finite_count == 0
        if checked_count == 0:
            diagnostics.append("No active (Action != 0) registers were checked.")

        return LiveVerifyReport(
            csv_path=str(path_obj),
            target=active_prober.target,
            passed=passed,
            checked_count=checked_count,
            ok_count=ok_count,
            skipped_count=skipped_count,
            read_errors=read_errors,
            non_finite_count=non_finite_count,
            checks=checks,
            address_fingerprint=addr_fp,
            endianness_fingerprint=endian_fp,
            diagnostics=diagnostics,
        )
    finally:
        if owns_prober:
            active_prober.close()
