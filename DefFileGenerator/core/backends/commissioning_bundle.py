"""Commissioning Datasheet HTML/PDF Bundle lowering backend."""

from __future__ import annotations

import base64
import html
import importlib
import tempfile
from pathlib import Path
from typing import Any

from DefFileGenerator.core.backends.base import (
    BackendArtifact,
    BackendContext,
    BackendResult,
    safe_filename_stem,
)
from DefFileGenerator.core.backends.webdyn_sunpm import render_webdyn_sunpm_csv
from DefFileGenerator.core.ir import IRModel
from DefFileGenerator.core.validator import validate_csv_text_detailed


def _esc(value: Any) -> str:
    return html.escape(str(value if value is not None else ""), quote=True)


def _render_wiring_png_b64(csv_text: str, stem: str) -> tuple[str | None, str | None]:
    """Generate a base64-encoded wiring diagram PNG using `wiring_illustrations.render`."""
    try:
        from DefFileGenerator.io_utils import staged_bytes_output
        from DefFileGenerator.wiring_illustrations import render as render_wiring_png

        with tempfile.TemporaryDirectory(prefix="dfg_wiring_") as tmp_dir:
            tmp_root = Path(tmp_dir)
            csv_path = tmp_root / f"{stem}.csv"
            png_path = tmp_root / f"{stem}_wiring.png"
            with staged_bytes_output(csv_path) as bfp:
                bfp.write(csv_text.encode("utf-8"))
            render_wiring_png(csv_path, png_path, production_root=tmp_root, reuse_cached=False)
            if png_path.is_file():
                return base64.b64encode(png_path.read_bytes()).decode("ascii"), None
    except Exception as exc:
        return None, str(exc)
    return None, "Wiring illustration did not produce a PNG file."


def _try_render_pdf(html_text: str) -> tuple[bytes | None, str | None]:
    """Optionally render PDF bytes when weasyprint is installed."""
    try:
        weasyprint = importlib.import_module("weasyprint")
    except ImportError:
        return None, "Optional PDF backend (weasyprint) is not installed; emitted HTML datasheet."
    try:
        pdf_bytes = weasyprint.HTML(string=html_text).write_pdf()
        return bytes(pdf_bytes), None
    except Exception as exc:
        return None, f"PDF rendering skipped due to backend error: {exc}"


def _resolve_scorecard(ir: IRModel, csv_text: str, ctx: BackendContext) -> dict[str, Any]:
    if ctx.scorecard is not None:
        if hasattr(ctx.scorecard, "to_dict"):
            data: dict[str, Any] = ctx.scorecard.to_dict()
            return data
        if isinstance(ctx.scorecard, dict):
            return dict(ctx.scorecard)
    if isinstance(ir.quality_scorecard, dict):
        return dict(ir.quality_scorecard)

    from DefFileGenerator.core.compiler import compute_quality_scorecard

    report = validate_csv_text_detailed(csv_text, strict=True)
    return compute_quality_scorecard(csv_text, report, ini_stats=ctx.ini_stats).to_dict()


def build_commissioning_html(
    ir: IRModel,
    *,
    scorecard: dict[str, Any],
    wiring_b64: str | None,
    host: str,
    port: int,
    unit_id: int,
) -> str:
    """Build a self-contained, XSS-safe HTML5 commissioning datasheet."""
    mfg = _esc(ir.manufacturer)
    model = _esc(ir.model)
    cat = _esc(ir.category)
    proto = _esc(ir.protocol)
    transport = _esc(ir.transport)
    score = _esc(scorecard.get("score", 0))
    grade = _esc(scorecard.get("grade", "N/A"))
    dims = scorecard.get("dimensions", {})
    metrics = scorecard.get("metrics", {})

    dim_rows = "".join(
        f"<tr><td>{_esc(k)}</td><td><strong>{_esc(v)}</strong></td></tr>"
        for k, v in (dims.items() if isinstance(dims, dict) else ())
    )

    wiring_html = (
        f'<figure class="wiring"><img src="data:image/png;base64,{wiring_b64}" '
        f'alt="Wiring topology for {mfg} {model}"></figure>'
        if wiring_b64
        else '<p class="muted">Wiring diagram unavailable in this environment.</p>'
    )

    reg_rows_list: list[str] = []
    for idx, reg in enumerate(ir.registers, start=1):
        access = (
            f"RW (FC{reg.write_fc})"
            if reg.is_writable and reg.write_fc
            else f"RO (FC{reg.read_fc})"
        )
        reg_rows_list.append(
            "<tr>"
            f"<td>{idx}</td>"
            f"<td>FC{reg.read_fc:02d}</td>"
            f"<td><code>{_esc(reg.webdyn_address())}</code></td>"
            f"<td><code>{_esc(reg.webdyn_type())}</code></td>"
            f"<td>{_esc(reg.endianness)}</td>"
            f"<td>{_esc(reg.name)}</td>"
            f"<td><code>{_esc(reg.tag)}</code></td>"
            f"<td>{reg.factor:.6g}</td>"
            f"<td>{reg.offset:.6g}</td>"
            f"<td>{_esc(reg.unit)}</td>"
            f"<td>{_esc(access)}</td>"
            f"<td>{_esc(reg.webdyn_action)}</td>"
            "</tr>"
        )
    reg_rows = "\n".join(reg_rows_list)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:;">
<title>Commissioning Datasheet — {mfg} {model}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 24px; color: #0f172a; background: #f8fafc; }}
  .card {{ background: #ffffff; border: 1px solid #cbd5e1; border-radius: 10px; padding: 18px 22px; margin-bottom: 18px; }}
  h1, h2 {{ margin: 0 0 10px; color: #0f172a; }}
  .meta {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 10px; }}
  .pill {{ background: #eff6ff; border: 1px solid #93c5fd; border-radius: 6px; padding: 8px 12px; }}
  .score {{ font-size: 1.5rem; font-weight: 700; color: #1d4ed8; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; }}
  th {{ background: #1e293b; color: #ffffff; position: sticky; top: 0; }}
  tr:nth-child(even) {{ background: #f8fafc; }}
  code {{ background: #f1f5f9; padding: 1px 4px; border-radius: 4px; }}
  .wiring img {{ max-width: 100%; height: auto; border: 1px solid #cbd5e1; border-radius: 8px; }}
  .muted {{ color: #64748b; }}
</style>
</head>
<body>
  <section class="card">
    <h1>Commissioning Datasheet: {mfg} {model}</h1>
    <div class="meta">
      <div class="pill"><strong>Category:</strong> {cat}</div>
      <div class="pill"><strong>Protocol:</strong> {proto} ({transport})</div>
      <div class="pill"><strong>Target Endpoint:</strong> {_esc(host)}:{int(port)} (Unit {int(unit_id)})</div>
      <div class="pill"><strong>IR Schema:</strong> v{_esc(ir.ir_schema_version)} · {len(ir.registers)} registers</div>
    </div>
  </section>

  <section class="card">
    <h2>Quality Scorecard</h2>
    <p class="score">Grade {grade} ({score}/100)</p>
    <p class="muted">Tag Coverage: {_esc(metrics.get("tag_coverage_pct", 0.0))}% · Canonical Tags: {_esc(metrics.get("canonical_tag_pct", 0.0))}% · Overlaps: {_esc(metrics.get("overlap_count", 0))}</p>
    <table>
      <thead><tr><th>Dimension</th><th>Points</th></tr></thead>
      <tbody>{dim_rows}</tbody>
    </table>
  </section>

  <section class="card">
    <h2>Wiring Topology Overview</h2>
    {wiring_html}
  </section>

  <section class="card">
    <h2>Modbus Register Map</h2>
    <table>
      <thead>
        <tr>
          <th>#</th><th>FC</th><th>Address</th><th>Type</th><th>Endian</th>
          <th>Name</th><th>SunPM Tag</th><th>Factor</th><th>Offset</th><th>Unit</th><th>Access</th><th>Action</th>
        </tr>
      </thead>
      <tbody>
        {reg_rows}
      </tbody>
    </table>
  </section>
</body>
</html>
"""


class CommissioningBundleBackend:
    """Lower Canonical IR v3 to self-contained HTML (+ optional PDF) commissioning bundle."""

    name: str = "commissioning_bundle"
    aliases: tuple[str, ...] = ("html", "bundle", "commissioning", "commissioning_html")

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        ctx = context or BackendContext()
        stem = safe_filename_stem(ir, ctx.filename_stem)
        csv_text = ctx.csv_content if ctx.csv_content is not None else render_webdyn_sunpm_csv(ir)
        scorecard = _resolve_scorecard(ir, csv_text, ctx)
        wiring_b64, wiring_err = _render_wiring_png_b64(csv_text, stem)

        diagnostics: list[dict[str, Any]] = []
        if wiring_err:
            diagnostics.append(
                {
                    "line": 0,
                    "severity": "WARNING",
                    "code": "WIRING_PNG_UNAVAILABLE",
                    "message": wiring_err,
                }
            )

        html_text = build_commissioning_html(
            ir,
            scorecard=scorecard,
            wiring_b64=wiring_b64,
            host=ctx.host,
            port=ctx.port,
            unit_id=ctx.unit_id,
        )
        artifacts = [
            BackendArtifact(
                filename=f"{stem}_commissioning.html",
                content=html_text,
                media_type="text/html; charset=utf-8",
                encoding="utf-8",
                description="Self-contained HTML commissioning datasheet with embedded wiring PNG",
            )
        ]

        if ctx.include_pdf:
            pdf_bytes, pdf_err = _try_render_pdf(html_text)
            if pdf_bytes is not None:
                artifacts.append(
                    BackendArtifact(
                        filename=f"{stem}_commissioning.pdf",
                        content=pdf_bytes,
                        media_type="application/pdf",
                        encoding="utf-8",
                        description="Rendered PDF commissioning datasheet",
                    )
                )
            elif pdf_err:
                diagnostics.append(
                    {
                        "line": 0,
                        "severity": "INFO",
                        "code": "PDF_BACKEND_UNAVAILABLE",
                        "message": pdf_err,
                    }
                )

        return BackendResult(
            target=self.name,
            success=True,
            artifacts=artifacts,
            diagnostics=diagnostics,
            metadata={"has_wiring_png": wiring_b64 is not None, "scorecard": scorecard},
        )


__all__ = ["CommissioningBundleBackend", "build_commissioning_html"]
