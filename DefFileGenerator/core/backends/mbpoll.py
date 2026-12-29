"""mbpoll CLI script and Modbus Poll CSV table lowering backend."""

from __future__ import annotations

import csv
import io
import re
import shlex
from dataclasses import dataclass, field

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.ir import IRModel, IRRegister
from DefFileGenerator.core.sanitization import sanitize_csv_field, sanitize_unit

_CONTROL_RE = re.compile(r"[\r\n\x00-\x1f\x7f]+")


def _clean_comment(text: str) -> str:
    return _CONTROL_RE.sub(" ", text).strip()


def _mbpoll_type_flag(reg: IRRegister) -> str:
    if reg.read_fc == 1:
        return "0"
    if reg.read_fc == 2:
        return "1"
    prefix = "3" if reg.read_fc == 4 else "4"
    if reg.data_type in {"F32", "F64"}:
        return f"{prefix}:float"
    if reg.data_type in {"I16", "I32", "I64", "I8"}:
        return f"{prefix}:int"
    if reg.data_type in {"BITS", "BITFIELD16", "BITFIELD32"}:
        return f"{prefix}:hex"
    return prefix


def render_mbpoll_script(
    ir: IRModel,
    *,
    host: str = "192.168.1.100",
    port: int = 502,
    unit_id: int = 1,
) -> str:
    """Render deterministic mbpoll CLI commands grouped by contiguous FC & address windows."""
    clean_host = _clean_comment(host) or "127.0.0.1"
    if clean_host.startswith("-"):
        raise ValueError(f"Invalid Modbus host (leading '-' prohibited): {host!r}")
    safe_host = shlex.quote(clean_host)
    lines: list[str] = [
        "#!/usr/bin/env bash",
        "set -euo pipefail",
        f"# Equipment: {_clean_comment(ir.manufacturer)} {_clean_comment(ir.model)} ({_clean_comment(ir.category)})",
        f"# Target: {clean_host}:{int(port)} (Unit ID {int(unit_id)})",
        "",
    ]

    sorted_regs = sorted(ir.registers, key=lambda r: (r.read_fc, r.address, r.id))

    @dataclass
    class _MbpollBlock:
        fc: int
        start: int
        end: int
        tflag: str
        names: list[str] = field(default_factory=list)

    blocks: list[_MbpollBlock] = []
    for reg in sorted_regs:
        if reg.webdyn_action == "0":
            continue
        tflag = _mbpoll_type_flag(reg)
        reg_end = reg.address + reg.register_count
        if blocks:
            last = blocks[-1]
            if (
                last.fc == reg.read_fc
                and last.tflag == tflag
                and reg.address >= last.end
                and (reg.address - last.end) <= 4
                and (reg_end - last.start) <= 125
            ):
                last.end = reg_end
                last.names.append(_clean_comment(reg.tag or reg.name))
                continue
        blocks.append(
            _MbpollBlock(
                fc=reg.read_fc,
                start=reg.address,
                end=reg_end,
                tflag=tflag,
                names=[_clean_comment(reg.tag or reg.name)],
            )
        )

    for block in blocks:
        count = max(1, block.end - block.start)
        preview = ", ".join(block.names[:5]) + (" ..." if len(block.names) > 5 else "")
        lines.append(f"# {preview}")
        lines.append(
            f"mbpoll -m tcp -p {int(port)} -a {int(unit_id)} -0 -1 -t {block.tflag} -r {block.start} -c {count} {safe_host}"
        )

    return "\n".join(lines) + "\n"


def render_modbus_poll_csv(ir: IRModel) -> str:
    """Render Modbus Poll definition table CSV."""
    buf = io.StringIO(newline="")
    writer = csv.writer(buf, delimiter=",", lineterminator="\r\n")
    writer.writerow(
        [
            "Index",
            "FC",
            "Address",
            "Type",
            "Endianness",
            "Registers",
            "Name",
            "Tag",
            "Scale",
            "Offset",
            "Unit",
            "Access",
        ]
    )
    for idx, reg in enumerate(ir.registers, start=1):
        writer.writerow(
            [
                str(idx),
                str(reg.read_fc),
                str(reg.address),
                reg.data_type,
                reg.endianness,
                str(reg.register_count),
                sanitize_csv_field(reg.name),
                sanitize_csv_field(reg.tag),
                f"{reg.factor:.6g}",
                f"{reg.offset:.6g}",
                sanitize_unit(reg.unit),
                "RW" if reg.is_writable else "R",
            ]
        )
    return buf.getvalue()


class MbpollBackend:
    """Lower Canonical IR v3 to mbpoll CLI commands and Modbus Poll table CSV."""

    name: str = "mbpoll"
    aliases: tuple[str, ...] = ("modbus_poll", "mbp")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        script = render_mbpoll_script(ir, host=ctx.host, port=ctx.port, unit_id=ctx.unit_id)
        table_csv = render_modbus_poll_csv(ir)
        return BackendResult(
            target=self.name,
            success=True,
            artifacts=[
                BackendArtifact(
                    filename=f"{stem}_mbpoll.sh",
                    content=script,
                    media_type="text/x-shellscript; charset=utf-8",
                    encoding="utf-8",
                    description="Executable mbpoll TCP read commands",
                ),
                BackendArtifact(
                    filename=f"{stem}_modbus_poll.csv",
                    content=table_csv,
                    media_type="text/csv; charset=utf-8",
                    encoding="utf-8",
                    description="Modbus Poll register definition table",
                ),
            ],
            metadata={"register_count": len(ir.registers)},
        )


__all__ = ["MbpollBackend", "render_mbpoll_script", "render_modbus_poll_csv"]
