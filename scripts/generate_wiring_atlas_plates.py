#!/usr/bin/env python3
"""Generate flagship HD (2800x1640) CAD-style hardware wiring plates under docs/images/.

Renders crisp vector HTML5 + SVG engineering blueprints at 2x HiDPI (1400x820 CSS px ->
2800x1640 PNG) using headless Chrome/Edge, matching the visual language of the existing
WebdynSunPM wiring atlas. Every pinout, UART profile, TCP port, Slave ID, and safety rule
is verified directly from archived vendor manuals in `sources/` and `production/*/sources/`.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
IMAGES_DIR = REPO_ROOT / "docs" / "images"

BROWSER_CANDIDATES = (
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
)

COMMON_CSS = """
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body {
  width: 1400px; height: 820px; overflow: hidden;
  font-family: 'Segoe UI', -apple-system, BlinkMacSystemFont, Inter, Arial, sans-serif;
  background-color: #eef3f8;
  background-image:
    linear-gradient(to right, rgba(203, 213, 225, 0.35) 1px, transparent 1px),
    linear-gradient(to bottom, rgba(203, 213, 225, 0.35) 1px, transparent 1px);
  background-size: 28px 28px;
  color: #0f172a;
}
.sheet {
  width: 1400px; height: 820px; padding: 14px 18px 12px 18px;
  display: flex; flex-direction: column; gap: 11px;
}
.header {
  background: linear-gradient(135deg, #0d1b2e 0%, #162944 100%);
  border-radius: 12px; padding: 13px 20px 13px 22px;
  display: flex; align-items: center; justify-content: space-between;
  border-left: 6px solid #f59e0b;
  box-shadow: 0 4px 14px rgba(15, 23, 42, 0.18);
}
.header-title { color: #ffffff; font-size: 21px; font-weight: 700; letter-spacing: -0.2px; }
.header-sub { color: #cbd5e1; font-size: 12px; margin-top: 3px; }
.header-pill {
  background: rgba(245, 158, 11, 0.14); border: 1.5px solid #f59e0b;
  color: #fde68a; border-radius: 999px; padding: 6px 14px;
  font-size: 11.5px; font-weight: 700; white-space: nowrap;
}
.grid-2x2 {
  flex: 1; display: grid; grid-template-columns: 1fr 1fr; grid-template-rows: 1fr 1fr;
  gap: 11px; min-height: 0;
}
.grid-top-2 {
  flex: 1; display: grid; grid-template-columns: 1.15fr 0.85fr; gap: 12px; min-height: 0;
}
.col-stack { display: flex; flex-direction: column; gap: 11px; min-height: 0; }
.card {
  background: #ffffff; border: 1px solid #cbd5e1; border-radius: 11px;
  padding: 11px 14px; display: flex; flex-direction: column; gap: 7px;
  box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06); min-height: 0; overflow: hidden;
}
.card-head {
  display: flex; align-items: center; justify-content: space-between;
  border-bottom: 1.5px solid #e2e8f0; padding-bottom: 5px;
}
.card-title { font-size: 13.5px; font-weight: 700; color: #0f172a; }
.badge {
  font-size: 10.5px; font-weight: 700; padding: 2px 9px; border-radius: 999px;
  font-family: Consolas, ui-monospace, monospace;
}
.badge-amber { background: #fef3c7; color: #92400e; border: 1px solid #f59e0b; }
.badge-blue { background: #dbeafe; color: #1e40af; border: 1px solid #60a5fa; }
.badge-green { background: #dcfce7; color: #166534; border: 1px solid #4ade80; }
.badge-red { background: #fee2e2; color: #991b1b; border: 1px solid #f87171; }
.badge-purple { background: #f3e8ff; color: #6b21a8; border: 1px solid #c084fc; }
.note-box {
  background: #f8fafc; border-left: 3.5px solid #2563eb; border-radius: 0 6px 6px 0;
  padding: 6px 9px; font-size: 10.8px; line-height: 1.4; color: #334155;
}
.warn-box {
  background: #fffbeb; border: 1px solid #f59e0b; border-left: 4px solid #d97706;
  border-radius: 6px; padding: 6px 10px; font-size: 10.8px; line-height: 1.38; color: #78350f;
}
.danger-box {
  background: #fef2f2; border: 1px solid #f87171; border-left: 4px solid #dc2626;
  border-radius: 6px; padding: 6px 10px; font-size: 10.8px; line-height: 1.38; color: #7f1d1d;
}
.csv-ref {
  font-family: Consolas, ui-monospace, monospace; font-size: 10px; color: #1d4ed8;
  margin-top: auto; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
table { width: 100%; border-collapse: collapse; font-size: 10.8px; }
th {
  text-align: left; font-size: 10px; text-transform: uppercase; letter-spacing: 0.4px;
  color: #475569; background: #f1f5f9; padding: 4px 7px; border-bottom: 1.5px solid #cbd5e1;
}
td { padding: 4px 7px; border-bottom: 1px solid #e2e8f0; color: #1e293b; vertical-align: top; }
.mono { font-family: Consolas, ui-monospace, monospace; font-weight: 600; }
.footer {
  background: #0d1b2e; color: #cbd5e1; border-radius: 9px;
  padding: 7px 16px; display: flex; align-items: center; justify-content: space-between;
  font-size: 10.8px;
}
.footer-warn { color: #fbbf24; font-weight: 700; letter-spacing: 0.2px; }
.footer-sheet { color: #93c5fd; font-family: Consolas, monospace; font-weight: 700; }
svg text { font-family: 'Segoe UI', Arial, sans-serif; }
"""


def _wrap_html(
    title: str, subtitle: str, pill: str, body: str, f_left: str, f_mid: str, f_right: str
) -> str:
    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<style>{COMMON_CSS}</style>
</head>
<body>
<div class="sheet">
  <div class="header">
    <div>
      <div class="header-title">{title}</div>
      <div class="header-sub">{subtitle}</div>
    </div>
    <div class="header-pill">{pill}</div>
  </div>
  {body}
  <div class="footer">
    <span>{f_left}</span>
    <span class="footer-warn">{f_mid}</span>
    <span class="footer-sheet">{f_right}</span>
  </div>
</div>
</body>
</html>"""


def plate_15_bess() -> str:
    body = """
  <div class="card" style="flex:0 0 132px; padding:8px 14px;">
    <svg viewBox="0 0 1330 112" width="100%" height="110">
      <defs>
        <marker id="arrB" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
          <path d="M 0 1 L 10 5 L 0 9 z" fill="#2563eb"/>
        </marker>
        <marker id="arrR" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse">
          <path d="M 0 1 L 10 5 L 0 9 z" fill="#dc2626"/>
        </marker>
      </defs>
      <!-- WAN/SCADA -->
      <rect x="8" y="14" width="195" height="84" rx="10" fill="#f8fafc" stroke="#94a3b8" stroke-width="1.8"/>
      <text x="105" y="34" text-anchor="middle" font-size="12" font-weight="700" fill="#0f172a">SCADA / Cloud WAN</text>
      <text x="105" y="51" text-anchor="middle" font-size="10.5" fill="#475569">4G LTE / VPN / SFTP</text>
      <rect x="24" y="61" width="163" height="25" rx="5" fill="#fee2e2" stroke="#f87171"/>
      <text x="105" y="77" text-anchor="middle" font-size="10" font-weight="700" fill="#991b1b">NO Direct Port 502 Exposure</text>

      <!-- LAN2 Link -->
      <line x1="203" y1="56" x2="282" y2="56" stroke="#64748b" stroke-width="3"/>
      <rect x="215" y="42" width="54" height="16" rx="4" fill="#e2e8f0"/>
      <text x="242" y="53" text-anchor="middle" font-size="9.5" font-weight="700" fill="#334155">LAN2 WAN</text>

      <!-- WebdynSunPM -->
      <rect x="282" y="8" width="250" height="96" rx="11" fill="#0f172a" stroke="#f59e0b" stroke-width="2.2"/>
      <text x="407" y="30" text-anchor="middle" font-size="13.5" font-weight="700" fill="#ffffff">WebdynSunPM Gateway</text>
      <text x="407" y="49" text-anchor="middle" font-size="10.5" fill="#93c5fd">LAN1: Static OT VLAN (Modbus TCP :502)</text>
      <text x="407" y="66" text-anchor="middle" font-size="10.5" fill="#cbd5e1">LAN2: Uplink SCADA  ·  Serial 1..3: Meters</text>
      <text x="407" y="85" text-anchor="middle" font-size="10" fill="#fde68a">DI1–3: E-Stop / Fire Interlock Dry Contacts</text>

      <!-- LAN1 Link -->
      <line x1="532" y1="56" x2="625" y2="56" stroke="#2563eb" stroke-width="3.5" marker-end="url(#arrB)"/>
      <rect x="543" y="36" width="70" height="17" rx="4" fill="#dbeafe"/>
      <text x="578" y="48" text-anchor="middle" font-size="9.5" font-weight="700" fill="#1e40af">LAN1 CAT6</text>

      <!-- Managed OT Switch -->
      <rect x="628" y="14" width="185" height="84" rx="10" fill="#1d4ed8"/>
      <text x="720" y="36" text-anchor="middle" font-size="12.5" font-weight="700" fill="#ffffff">BESS OT Switch</text>
      <text x="720" y="54" text-anchor="middle" font-size="10.5" fill="#dbeafe">Isolated VLAN · Port 502</text>
      <text x="720" y="71" text-anchor="middle" font-size="10" fill="#bfdbfe">Static IP Subnet 192.168.x.0/24</text>
      <text x="720" y="87" text-anchor="middle" font-size="9.5" fill="#fde68a">FC 02/03/04 Read + FC 06/16 EMS</text>

      <!-- Branches to 5 BESS platforms -->
      <path d="M 813 30 L 860 18 L 895 18" fill="none" stroke="#2563eb" stroke-width="2.2" marker-end="url(#arrB)"/>
      <path d="M 813 43 L 860 40 L 895 40" fill="none" stroke="#059669" stroke-width="2.2"/>
      <path d="M 813 56 L 895 62" fill="none" stroke="#7c3aed" stroke-width="2.2"/>
      <path d="M 813 69 L 860 84 L 895 84" fill="none" stroke="#d97706" stroke-width="2.2"/>
      <path d="M 813 82 L 855 103 L 895 103" fill="none" stroke="#dc2626" stroke-width="2.2" marker-end="url(#arrR)"/>

      <rect x="898" y="6" width="424" height="20" rx="5" fill="#eff6ff" stroke="#93c5fd"/>
      <text x="908" y="20" font-size="10.5" font-weight="700" fill="#1e3a8a">Dyness DH100F/DH200F/DH200Y  —  TCP :502 / RS-485 · 1,024 regs</text>

      <rect x="898" y="29" width="424" height="20" rx="5" fill="#ecfdf5" stroke="#6ee7b7"/>
      <text x="908" y="43" font-size="10.5" font-weight="700" fill="#065f46">MarsEnergy Local Controller V7.0  —  TCP :502 · Multi-Slave ID 1 / 247 / N+1</text>

      <rect x="898" y="51" width="424" height="20" rx="5" fill="#f5f3ff" stroke="#c4b5fd"/>
      <text x="908" y="65" font-size="10.5" font-weight="700" fill="#5b21b6">X7 Containerized BESS (100kW/215kWh)  —  TCP :502 · ID 1 · 794 regs (368 cells)</text>

      <rect x="898" y="73" width="424" height="20" rx="5" fill="#fffbeb" stroke="#fcd34d"/>
      <text x="908" y="87" font-size="10.5" font-weight="700" fill="#92400e">FoxESS G-MAX (215kWh, 1,705 regs) &amp; P3/H3 Pro All-In-One (1,280 regs)</text>

      <rect x="898" y="94" width="424" height="17" rx="4" fill="#fef2f2" stroke="#fca5a5"/>
      <text x="908" y="106" font-size="10" font-weight="700" fill="#991b1b">Sigenergy SigenStor Plant ESS  —  TCP :502 · Plant ID 247 (FC04 30000+ / FC03 40000+)</text>
    </svg>
  </div>

  <div class="grid-2x2">
    <div class="card">
      <div class="card-head">
        <span class="card-title">1. Dyness DH-Series (DH100F · DH200F · DH200Y)</span>
        <span class="badge badge-blue">TCP :502 · RTU 9600/19200 8N1</span>
      </div>
      <table>
        <tr><th>Subsystem / Block</th><th>Verified Modbus Space</th><th>Calibration &amp; Notes</th></tr>
        <tr><td class="mono">PCS #4 / #5 &amp; DCDC</td><td>FC 03/04 · 0x1000+</td><td>AC/DC power, grid V/I/Hz, operating states</td></tr>
        <tr><td class="mono">Liquid / Air Cooling</td><td>DH200Y (Liquid) / DH200F (Air)</td><td>HVAC, chiller loop, fire &amp; ambient sensors</td></tr>
        <tr><td class="mono">Cell Voltages / Temps</td><td>240–260 cells · 60–80 probes</td><td><span class="mono">0.001 V</span> cells · <span class="mono">-40 °C</span> T · <span class="mono">-3200 A</span> offset</td></tr>
      </table>
      <div class="note-box"><b>Source:</b> <code>Dyness_DH_Series_Modbus_Protocol_V2.2.csv</code> &amp; XLSX. Universal superset <b>1,024 regs</b> covers DH100F/DH200F/DH200Y cleanly.</div>
      <div class="csv-ref">CSV: production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">2. MarsEnergy Local Controller V7.0 (Multi-Slave)</span>
        <span class="badge badge-green">TCP :502 · ID 1 / 247 / N+1</span>
      </div>
      <table>
        <tr><th>Slave ID</th><th>Role &amp; Function Codes</th><th>Address Space &amp; Subsystems</th></tr>
        <tr><td class="mono">ID 247</td><td>EMS Overview (FC04) + Dispatch (FC03/16)</td><td>Plant active power dispatch <span class="mono">CMD_P_AC_SET_ABS</span></td></tr>
        <tr><td class="mono">ID 1</td><td>Local Controller Base (FC02/04)</td><td>Alarms (0..3), PCS (0..4999), Bank (5000+), Meter (10000+), AC (15000+), DIO (20000+), PV (25000+), LC (30000+)</td></tr>
        <tr><td class="mono">ID N+1</td><td>Battery Rack &amp; Cell Telemetry (FC04)</td><td>Rack summary (1..99) + Cell array (100+, stride 10)</td></tr>
      </table>
      <div class="note-box"><b>Source:</b> <code>MarsLocalController_IO List_ModbusTCP_V7.0.xlsx</code>. Configure <b>separate logical devices</b> in WebdynSunPM per Slave ID (247, 1, 2..N).</div>
      <div class="csv-ref">CSV: production/MarsEnergy/LocalController_AllInOne/WebdynSunPM/BAT_MarsEnergy_LocalController_AllInOne_Generic.csv</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">3. X7 All-In-One Containerized BESS (100 kW / 215 kWh)</span>
        <span class="badge badge-purple">TCP :502 · Slave ID 1 · FC 02/03/04</span>
      </div>
      <table>
        <tr><th>Subsystem</th><th>Address Block</th><th>Key Field Signals</th></tr>
        <tr><td class="mono">EMS &amp; PCS</td><td>80..186 &amp; PCS regs</td><td>System SOC/SOH, active/reactive power, grid tie</td></tr>
        <tr><td class="mono">Cabinet Safety DI</td><td>FC 02 · 54200..56000</td><td>E-Stop, smoke, fire extinguisher, flood, door access</td></tr>
        <tr><td class="mono">BMS Cells &amp; Meters</td><td>6200..6327 (T) · 6600..6839 (V)</td><td>128 temp probes + 240 cell voltages + 3 internal meters</td></tr>
      </table>
      <div class="note-box"><b>Source:</b> <code>X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx</code>. Unified <b>794-register</b> map validated with strict zero-overlap compliance.</div>
      <div class="csv-ref">CSV: production/X7/X7_BESS/WebdynSunPM/BAT_X7_X7_BESS_Generic.csv</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">4. FoxESS G-MAX (215 kWh) &amp; Sigenergy SigenStor</span>
        <span class="badge badge-amber">TCP :502 · RTU 9600 8N1</span>
      </div>
      <table>
        <tr><th>Platform</th><th>Transport &amp; ID</th><th>Verified Register Architecture</th></tr>
        <tr><td class="mono">FoxESS G-MAX</td><td>TCP :502 · FC 02/03/04</td><td><b>1,705 regs</b>: EMS, PCS, BMS, HVAC, fire safety DI (54200+)</td></tr>
        <tr><td class="mono">FoxESS P3/H3 Pro</td><td>RS-485 9600 8N1 / TCP</td><td><b>1,280 regs</b>: 24 MPPT + Meter1/2 + CT1/2 + BMS1/2 (V1.05.05)</td></tr>
        <tr><td class="mono">Sigenergy Plant</td><td>TCP :502 · Plant ID 247</td><td>FC04 <span class="mono">30000..30087</span> (SOC/SOH/PV/ESS/Grid) + FC03 <span class="mono">40000..40036</span> EMS dispatch</td></tr>
      </table>
      <div class="danger-box"><b>OT Cybersecurity &amp; Safety Rule:</b> BESS write registers (<code>FC 06 / FC 16</code>) command active power &amp; shutdown. Always keep BESS behind <b>WebdynSunPM LAN1 isolated VLAN</b> with physical E-Stop wired independently.</div>
      <div class="csv-ref">CSV: production/FoxESS/G_MAX/.../BAT_FoxESS_G_MAX_Generic.csv · production/Sigenergy/SigenStor_Plant_ESS/...</div>
    </div>
  </div>
"""
    return _wrap_html(
        "Utility & C&I BESS Storage Wiring Blueprint — Dyness, MarsEnergy, X7, FoxESS & Sigenergy",
        "Dual-LAN OT Isolation (LAN1 :502 vs LAN2 WAN), Multi-Slave ID Routing, Cabinet Safety DI & Verified High-Density Register Maps",
        "5 BESS Suites · Port 502 · OT VLAN",
        body,
        "Verified directly against archived BESS workbooks & Sigenergy V2.5-V2.9 official protocol",
        "ISOLATE BESS PORT 502 ON LAN1 OT VLAN — NEVER EXPOSE DIRECTLY TO WAN",
        "Sheet 15 / 20 · BESS Storage Blueprint",
    )


def plate_16_sma_sungrow() -> str:
    body = """
  <div class="grid-top-2">
    <div class="col-stack">
      <div class="card" style="flex:1;">
        <div class="card-head">
          <span class="card-title">A. SMA Commercial &amp; Utility Plant (Speedwire / Ethernet TCP :502)</span>
          <span class="badge badge-blue">TCP :502 · Unit ID 3 / 126 · Speedwire</span>
        </div>
        <svg viewBox="0 0 740 248" width="100%" height="238">
          <rect x="8" y="14" width="165" height="90" rx="9" fill="#0f172a" stroke="#f59e0b" stroke-width="2"/>
          <text x="90" y="37" text-anchor="middle" font-size="12.5" font-weight="700" fill="#fff">WebdynSunPM</text>
          <text x="90" y="55" text-anchor="middle" font-size="10.5" fill="#93c5fd">LAN1 Static Plant IP</text>
          <text x="90" y="72" text-anchor="middle" font-size="10" fill="#cbd5e1">Modbus TCP Master</text>
          <text x="90" y="89" text-anchor="middle" font-size="10" fill="#fde68a">Port 502 · FC 03/04</text>

          <line x1="173" y1="59" x2="225" y2="59" stroke="#2563eb" stroke-width="3"/>
          <rect x="225" y="25" width="118" height="68" rx="8" fill="#1d4ed8"/>
          <text x="284" y="50" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">Plant Switch</text>
          <text x="284" y="67" text-anchor="middle" font-size="9.5" fill="#dbeafe">CAT6 / Speedwire</text>
          <text x="284" y="81" text-anchor="middle" font-size="9.5" fill="#bfdbfe">TCP Port 502</text>

          <!-- Direct Inverters -->
          <path d="M 343 42 L 380 42" fill="none" stroke="#2563eb" stroke-width="2.5"/>
          <rect x="380" y="10" width="352" height="72" rx="8" fill="#eff6ff" stroke="#3b82f6" stroke-width="1.6"/>
          <text x="392" y="29" font-size="11.2" font-weight="700" fill="#1e3a8a">Direct Ethernet: STP-X · Core1 (STP50) · Core2 (STP110)</text>
          <text x="392" y="46" font-size="9.9" fill="#1e40af">• Enable Modbus TCP Server in Inverter WebUI (Port 502)</text>
          <text x="392" y="61" font-size="9.9" fill="#334155">• Default Unit ID = 3 (SMA) · SunSpec Base = 40001 (ID 126)</text>
          <text x="392" y="75" font-size="9.6" fill="#475569">• Dual RJ45 ports support Ethernet daisy-chain (≤ 100 m/hop)</text>

          <!-- Data Manager M / Cluster Controller -->
          <path d="M 343 76 L 362 76 L 362 134 L 380 134" fill="none" stroke="#059669" stroke-width="2.5"/>
          <rect x="380" y="96" width="352" height="74" rx="8" fill="#ecfdf5" stroke="#10b981" stroke-width="1.6"/>
          <text x="392" y="115" font-size="11.2" font-weight="700" fill="#065f46">SMA Data Manager M (EDMM) / Cluster Controller</text>
          <text x="392" y="132" font-size="9.9" fill="#047857">• Unit ID 1 = Gateway/Controller · Unit ID 2 = Plant Aggregated</text>
          <text x="392" y="147" font-size="9.9" fill="#334155">• Unit ID 3..247 = Downstream SMA Inverters &amp; Energy Meters</text>
          <text x="392" y="162" font-size="9.6" fill="#475569">• Aggregates Speedwire fleet + SunSpec / SMA Modbus registers</text>

          <!-- Notes -->
          <rect x="8" y="182" width="722" height="58" rx="7" fill="#fffbeb" stroke="#f59e0b"/>
          <text x="20" y="200" font-size="10.8" font-weight="700" fill="#92400e">SMA Field Commissioning Rules (SMA-Modbus-general-TI-en-10 &amp; ClusterController TI-en-17):</text>
          <text x="20" y="216" font-size="10.2" fill="#78350f">1. SMA STP-X exposes 1,431 registers (37 canonical SunPM tags); verify 32-bit NaN sentinels (0x80000000 / 0xFFFFFFFF).</text>
          <text x="20" y="231" font-size="10.2" fill="#78350f">2. Always assign static DHCP leases or fixed IPs on LAN1 so Unit ID + IP routing never drifts after power outages.</text>
        </svg>
        <div class="csv-ref">CSV: production/SMA/Sunny_Tripower_X/... · Core1/... · DataManager_M/... · ClusterController/...</div>
      </div>

      <div class="card" style="flex:0 0 232px;">
        <div class="card-head">
          <span class="card-title">B. SMA Verified Unit ID &amp; Definition Matrix</span>
          <span class="badge badge-amber">46 Ranges in production/SMA/</span>
        </div>
        <table>
          <tr><th>SMA Hardware</th><th>Interface &amp; Unit ID</th><th>Key Registers / Profile</th><th>Production CSV</th></tr>
          <tr><td class="mono">Sunny Tripower X</td><td>TCP :502 · ID 3</td><td>1,431 regs · FC03/04 · 37 tags</td><td class="mono">INV_SMA_Sunny_Tripower_X_Generic.csv</td></tr>
          <tr><td class="mono">Core1 (STP50-41)</td><td>TCP :502 · ID 3</td><td>SMA TI-en-22 / SunSpec</td><td class="mono">INV_SMA_Core1_Generic.csv</td></tr>
          <tr><td class="mono">Data Manager M</td><td>TCP :502 · ID 1/2/3+</td><td>Plant aggregator &amp; PPC</td><td class="mono">COM_SMA_DataManager_M_Generic.csv</td></tr>
          <tr><td class="mono">Cluster Controller</td><td>TCP :502 · ID 1/2/3+</td><td>Legacy cluster fleet gateway</td><td class="mono">COM_SMA_ClusterController_Generic.csv</td></tr>
        </table>
      </div>
    </div>

    <div class="col-stack">
      <div class="card" style="flex:1;">
        <div class="card-head">
          <span class="card-title">C. Sungrow PV &amp; Logger1000 / Logger3000 Wiring</span>
          <span class="badge badge-green">TCP :502 · RS-485 9600 8N1</span>
        </div>
        <svg viewBox="0 0 540 278" width="100%" height="265">
          <!-- WebdynSunPM -->
          <rect x="10" y="12" width="150" height="72" rx="8" fill="#0f172a" stroke="#f59e0b" stroke-width="2"/>
          <text x="85" y="34" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">WebdynSunPM</text>
          <text x="85" y="51" text-anchor="middle" font-size="10" fill="#93c5fd">LAN1 (TCP :502)</text>
          <text x="85" y="68" text-anchor="middle" font-size="10" fill="#6ee7b7">Serial 2 (9600 8N1)</text>

          <!-- Path 1: Ethernet to Logger -->
          <line x1="160" y1="36" x2="215" y2="36" stroke="#2563eb" stroke-width="3"/>
          <rect x="215" y="10" width="315" height="92" rx="8" fill="#eff6ff" stroke="#2563eb" stroke-width="1.6"/>
          <text x="228" y="29" font-size="11.5" font-weight="700" fill="#1e3a8a">Option 1: Logger1000 / Logger3000 (TCP :502)</text>
          <text x="228" y="46" font-size="10" fill="#1e40af">• Logger1000 default IP: 12.12.12.12 · Logger ID = 247</text>
          <text x="228" y="61" font-size="10" fill="#1e40af">• Logger3000: ETH1 12.12.12.12 · ETH2 13.13.13.13</text>
          <text x="228" y="76" font-size="10" fill="#334155">• Forwards downstream RS-485 inverter Slave IDs via :502</text>
          <text x="228" y="91" font-size="10" fill="#334155">• Exposes DO1..DO3 relays (8014..8015) &amp; plant control</text>

          <!-- Path 2: Direct RS-485 to SG Inverters -->
          <path d="M 160 66 L 188 66 L 188 150 L 215 150" fill="none" stroke="#059669" stroke-width="3"/>
          <rect x="215" y="114" width="315" height="82" rx="8" fill="#ecfdf5" stroke="#10b981" stroke-width="1.6"/>
          <text x="228" y="133" font-size="11.5" font-weight="700" fill="#065f46">Option 2: Direct RS-485 2-Wire (SG / SH / Combiner)</text>
          <text x="228" y="150" font-size="10" fill="#047857">• UART: 9600 bps · 8 data · No parity · 1 stop (8N1)</text>
          <text x="228" y="165" font-size="10" fill="#334155">• Wire Webdyn Tx+/Rx+ → RS485 A+ · Tx-/Rx- → RS485 B-</text>
          <text x="228" y="180" font-size="10" fill="#334155">• WiNet-S / WiNet-S2 Ethernet also exposes TCP :502</text>

          <!-- Warning box -->
          <rect x="10" y="208" width="520" height="60" rx="7" fill="#fef2f2" stroke="#f87171"/>
          <text x="22" y="226" font-size="10.8" font-weight="700" fill="#991b1b">Sungrow Manual Restrictions (TI_20240929 V1.1.73 &amp; TI_20210113):</text>
          <text x="22" y="242" font-size="10" fill="#7f1d1d">• Do NOT poll through iHomeManager (unsupported for standard PV Modbus protocol).</text>
          <text x="22" y="257" font-size="10" fill="#7f1d1d">• Read-only live data uses FC 04 (Input Regs); writable setpoints use FC 03/06/16.</text>
        </svg>
        <div class="csv-ref">CSV: production/Sungrow/Logger1000_3000/... · SG_Series/... · LC300/...</div>
      </div>

      <div class="card" style="flex:0 0 185px;">
        <div class="card-head">
          <span class="card-title">D. Sungrow Key Definitions (35 Ranges)</span>
          <span class="badge badge-green">FC 03 / FC 04</span>
        </div>
        <table>
          <tr><th>Model / Family</th><th>Transport</th><th>Production CSV</th></tr>
          <tr><td class="mono">Logger1000 / 3000</td><td>TCP :502 · ID 247</td><td class="mono">COM_Sungrow_Logger1000_3000_Generic.csv</td></tr>
          <tr><td class="mono">SG110CX / Commercial</td><td>RS-485 / WiNet-S</td><td class="mono">INV_Sungrow_SG_Series_Generic.csv</td></tr>
          <tr><td class="mono">LC300 BESS Controller</td><td>TCP :502</td><td class="mono">COM_Sungrow_LC300_Generic.csv</td></tr>
          <tr><td class="mono">PV Combiner Box</td><td>RS-485 9600 8N1</td><td class="mono">INV_Sungrow_PVCombinerBox_Generic.csv</td></tr>
        </table>
      </div>
    </div>
  </div>
"""
    return _wrap_html(
        "SMA & Sungrow Commercial / Utility PV Plant Wiring Blueprint",
        "Speedwire Ethernet Multi-Unit-ID Architecture, Sungrow Logger1000/3000 Forwarding & Direct RS-485 String Buses",
        "SMA (46) · Sungrow (35) · TCP & RTU",
        body,
        "Sources: SMA-Modbus-general-TI-en-10, ClusterController TI-en-17, Sungrow TI_20240929 V1.1.73 & TI_20210113",
        "VERIFY UNIT IDs (SMA 1/2/3/126 · SUNGROW LOGGER 247) & STATIC LAN1 IPs",
        "Sheet 16 / 20 · SMA & Sungrow Plants",
    )


def plate_17_solaredge_growatt_kaco_cyberpower() -> str:
    body = """
  <div class="grid-2x2">
    <div class="card">
      <div class="card-head">
        <span class="card-title">1. SolarEdge SetApp / LCD Inverters (SunSpec RTU &amp; TCP)</span>
        <span class="badge badge-red">115200 8N1 def.! · TCP :502</span>
      </div>
      <svg viewBox="0 0 640 142" width="100%" height="136">
        <rect x="6" y="16" width="132" height="72" rx="8" fill="#0f172a" stroke="#f59e0b" stroke-width="1.8"/>
        <text x="72" y="38" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">WebdynSunPM</text>
        <text x="72" y="54" text-anchor="middle" font-size="9.5" fill="#93c5fd">Serial x (RS-485)</text>
        <text x="72" y="69" text-anchor="middle" font-size="9.5" fill="#fde68a">or LAN1 TCP :502</text>

        <line x1="138" y1="44" x2="210" y2="44" stroke="#d97706" stroke-width="3"/>
        <line x1="138" y1="62" x2="210" y2="62" stroke="#475569" stroke-width="3"/>
        <text x="174" y="37" text-anchor="middle" font-size="9" font-weight="700" fill="#92400e">RS485-2 / E</text>

        <rect x="210" y="10" width="195" height="84" rx="8" fill="#fef3c7" stroke="#f59e0b" stroke-width="1.6"/>
        <text x="307" y="29" text-anchor="middle" font-size="11" font-weight="700" fill="#92400e">Leader Inverter (ID 1)</text>
        <text x="307" y="46" text-anchor="middle" font-size="9.5" fill="#78350f">RS485-2 (SetApp) / RS485-E (LCD)</text>
        <text x="307" y="61" text-anchor="middle" font-size="9.5" fill="#78350f">Protocol: SunSpec (Non-SE Logger)</text>
        <text x="307" y="76" text-anchor="middle" font-size="9.5" fill="#78350f">LAN RJ45 → Monitoring + TCP</text>

        <line x1="405" y1="52" x2="455" y2="52" stroke="#2563eb" stroke-width="2.5"/>
        <text x="430" y="45" text-anchor="middle" font-size="8.8" font-weight="700" fill="#1e40af">RS485-1</text>

        <rect x="455" y="16" width="178" height="72" rx="8" fill="#f8fafc" stroke="#64748b" stroke-width="1.5"/>
        <text x="544" y="37" text-anchor="middle" font-size="11" font-weight="700" fill="#0f172a">Follower Chain (ID 2..N)</text>
        <text x="544" y="54" text-anchor="middle" font-size="9.5" fill="#334155">Unique MODBUS IDs (1..247)</text>
        <text x="544" y="69" text-anchor="middle" font-size="9.5" fill="#334155">120 Ω EOL on last Follower</text>

        <rect x="6" y="103" width="627" height="34" rx="6" fill="#fef2f2" stroke="#f87171"/>
        <text x="16" y="118" font-size="9.8" font-weight="700" fill="#991b1b">BAUDRATE TRAP: Default COM port is 115200 bps 8N1 (configurable 9600..115200 from CPU ≥ 2.0549).</text>
        <text x="16" y="131" font-size="9.6" fill="#7f1d1d">Do NOT mix 115200 bps SolarEdge on a 9600 bps bus! LCD units require FW ≥ 3.xxxx for SunSpec.</text>
      </svg>
      <div class="csv-ref">CSV: production/SolarEdge/SE_Series/... · EnhancedPowerControl/... · ActivePowerControl/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">2. Growatt MAX / MOD / MIN String Inverters</span>
        <span class="badge badge-green">RS-485 · 9600 8N1 · ID 1..247</span>
      </div>
      <svg viewBox="0 0 640 142" width="100%" height="136">
        <rect x="6" y="16" width="142" height="72" rx="8" fill="#0f172a" stroke="#10b981" stroke-width="1.8"/>
        <text x="77" y="38" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">WebdynSunPM</text>
        <text x="77" y="55" text-anchor="middle" font-size="9.5" fill="#6ee7b7">Tx+/Rx+ (Data +)</text>
        <text x="77" y="71" text-anchor="middle" font-size="9.5" fill="#cbd5e1">Tx-/Rx- (Data -)</text>

        <line x1="148" y1="45" x2="262" y2="45" stroke="#d97706" stroke-width="3.2"/>
        <line x1="148" y1="64" x2="262" y2="64" stroke="#475569" stroke-width="3.2"/>
        <rect x="188" y="45" width="14" height="19" fill="#fff" stroke="#16a34a" stroke-width="1.5"/>
        <text x="206" y="39" font-size="9" font-weight="700" fill="#166534">120 Ω</text>

        <rect x="262" y="12" width="180" height="78" rx="8" fill="#ecfdf5" stroke="#10b981" stroke-width="1.6"/>
        <text x="352" y="32" text-anchor="middle" font-size="11" font-weight="700" fill="#065f46">Growatt MAX / MOD #1</text>
        <text x="352" y="49" text-anchor="middle" font-size="9.5" fill="#047857">RS485 A (+) / B (-) · ID 1</text>
        <text x="352" y="64" text-anchor="middle" font-size="9.5" fill="#334155">FC 04 Input (live telemetry)</text>
        <text x="352" y="79" text-anchor="middle" font-size="9.5" fill="#334155">FC 03 Holding (131..176 set)</text>

        <line x1="442" y1="45" x2="495" y2="45" stroke="#d97706" stroke-width="2.5"/>
        <line x1="442" y1="64" x2="495" y2="64" stroke="#475569" stroke-width="2.5"/>

        <rect x="495" y="16" width="138" height="72" rx="8" fill="#f8fafc" stroke="#64748b" stroke-width="1.5"/>
        <text x="564" y="38" text-anchor="middle" font-size="11" font-weight="700" fill="#0f172a">Inverters #2..N</text>
        <text x="564" y="55" text-anchor="middle" font-size="9.5" fill="#334155">ID 2..247 (0=bcast)</text>
        <text x="564" y="71" text-anchor="middle" font-size="9.5" fill="#334155">120 Ω EOL at last</text>

        <rect x="6" y="103" width="627" height="34" rx="6" fill="#f0fdf4" stroke="#4ade80"/>
        <text x="16" y="118" font-size="9.8" font-weight="700" fill="#166534">Source: Growatt PV Inverter Modbus RS485 RTU Protocol V3.14 (16-bit Big-Endian unsigned/signed words).</text>
        <text x="16" y="131" font-size="9.6" fill="#14532d">Set unique RS485 addresses on each inverter LCD/ShineTools before daisy-chaining onto WebdynSunPM Serial 2.</text>
      </svg>
      <div class="csv-ref">CSV: production/Growatt/MAX_Series/... · MAX1500V_MAX-XLV/... · MOD_TL3-XH/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">3. KACO new energy blueplanet (NX1 · NX3 · TL3)</span>
        <span class="badge badge-blue">SunSpec TCP :502 · RTU 9600 8N1</span>
      </div>
      <table>
        <tr><th>Parameter</th><th>Verified Specification (APL_Modbus-Protocol_12 &amp; APL_RS485)</th></tr>
        <tr><td class="mono">SunSpec Chaining</td><td><code>"SunS"</code> @ 40001 → Model 1 (<span class="mono">L=66</span>) → Model 103 @ 40071 → Model 123 (Control)</td></tr>
        <tr><td class="mono">Wire PDU Offset</td><td><b>Use <code>register_address - 1</code> on the wire</b> (0-based PDU) for SunSpec dynamic models</td></tr>
        <tr><td class="mono">RS-485 Interface</td><td><span class="mono">9600 bps · 8N1</span> · blueplanet 87.0–165 TL3 IDs <span class="mono">1..99</span> · NX1/NX3 RS485 or RS422</td></tr>
        <tr><td class="mono">Firmware Rule</td><td>All inverters sharing Modbus-UDP/SunSpec templates must run identical firmware version</td></tr>
      </table>
      <div class="csv-ref">CSV: production/Kaco/blueplanet_125/... · blueplanet_50.0/... · blueplanet_100/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">4. CyberPower CPSPV Grid-Tied Inverters (120K / 140K / 50K)</span>
        <span class="badge badge-amber">RS-485 RTU · 9600 8N1 · 1/8 UL</span>
      </div>
      <table>
        <tr><th>Parameter</th><th>Verified Specification (CyberPower Modbus Protocol V0104, p.5)</th></tr>
        <tr><td class="mono">Physical Bus</td><td>TIA/EIA-485-A half-duplex 2-wire STP · <b>RTU mode only</b> (ASCII not supported)</td></tr>
        <tr><td class="mono">Default UART</td><td><span class="mono">9600 bps · 8 data bits · No parity · 1 stop bit (8N1)</span> (reconfigurable)</td></tr>
        <tr><td class="mono">Bus Capacity</td><td><b>1/8 Unit Load (UL)</b> transceiver — supports 32 to 255 devices depending on biasing</td></tr>
        <tr><td class="mono">Function Codes</td><td>FC 03 Holding / FC 04 Input / FC 06 &amp; FC 16 Write · Big-Endian word order</td></tr>
      </table>
      <div class="csv-ref">CSV: production/CyberPower/CPSPV120K_140K/... · 50000ETL/... · 3-Phases/...</div>
    </div>
  </div>
"""
    return _wrap_html(
        "String Inverter Wiring Blueprint — SolarEdge, Growatt, KACO & CyberPower",
        "Dual-Bus Leader/Follower Topology, 115200 bps Isolation Guard, SunSpec Model Chaining (L=66) & 1/8 UL Bus Rules",
        "4 Inverter Families · RTU & SunSpec TCP",
        body,
        "Sources: SolarEdge SunSpec Tech Note, Growatt V3.14, KACO APL_Modbus_12/RS485, CyberPower V0104",
        "NEVER MIX 115200 bps (SOLAREDGE) WITH 9600 bps (GROWATT/KACO/CYBERPOWER) ON ONE PORT",
        "Sheet 17 / 20 · Commercial String Inverters",
    )


def plate_18_kippzonen_dustiq() -> str:
    body = """
  <div class="grid-top-2">
    <div class="card">
      <div class="card-head">
        <span class="card-title">A. Kipp &amp; Zonen Complete Weather &amp; Soiling Bus (Serial 1 — 19200 bps, 8E1)</span>
        <span class="badge badge-amber">19200 8E1 · Multi-ID Daisy-Chain</span>
      </div>
      <svg viewBox="0 0 740 535" width="100%" height="525">
        <!-- WebdynSunPM Gateway -->
        <rect x="10" y="16" width="182" height="238" rx="10" fill="#0f172a" stroke="#f59e0b" stroke-width="2.2"/>
        <text x="101" y="38" text-anchor="middle" font-size="13" font-weight="700" fill="#fff">WebdynSunPM</text>
        <text x="101" y="54" text-anchor="middle" font-size="10" fill="#fde68a">Serial 1 · 19200 8E1</text>

        <!-- Terminals on Webdyn -->
        <rect x="22" y="68" width="158" height="26" rx="5" fill="#1e293b" stroke="#ef4444"/>
        <text x="30" y="85" font-size="10.2" font-weight="700" fill="#fca5a5">+12–24 VDC (500mA Fuse)</text>

        <rect x="22" y="100" width="158" height="26" rx="5" fill="#1e293b" stroke="#94a3b8"/>
        <text x="30" y="117" font-size="10.2" font-weight="700" fill="#e2e8f0">Power GND / 0V</text>

        <rect x="22" y="132" width="158" height="26" rx="5" fill="#14532d" stroke="#facc15"/>
        <text x="30" y="149" font-size="10.2" font-weight="700" fill="#fef08a">Tx+↔Rx+ (Data +)</text>

        <rect x="22" y="164" width="158" height="26" rx="5" fill="#14532d" stroke="#cbd5e1"/>
        <text x="30" y="181" font-size="10.2" font-weight="700" fill="#f1f5f9">Tx-↔Rx- (Data -)</text>

        <rect x="22" y="196" width="158" height="22" rx="5" fill="#1e293b" stroke="#60a5fa"/>
        <text x="30" y="211" font-size="9.8" font-weight="700" fill="#93c5fd">RS-485 COM (Blue)</text>

        <rect x="22" y="222" width="158" height="22" rx="5" fill="#1e293b" stroke="#22c55e"/>
        <text x="30" y="237" font-size="9.8" font-weight="700" fill="#86efac">Ω 120 Ω EOL + Earth</text>

        <!-- Bus backbone wires -->
        <!-- +VDC White -->
        <line x1="192" y1="81" x2="690" y2="81" stroke="#dc2626" stroke-width="3"/>
        <text x="204" y="75" font-size="9.5" font-weight="700" fill="#b91c1c">Pin 7 White (+12–30 VDC)</text>
        <!-- 0V Black -->
        <line x1="192" y1="113" x2="690" y2="113" stroke="#0f172a" stroke-width="3"/>
        <text x="204" y="107" font-size="9.5" font-weight="700" fill="#0f172a">Pin 8 Black (GND / 0V)</text>
        <!-- Data + Yellow -->
        <line x1="192" y1="145" x2="690" y2="145" stroke="#eab308" stroke-width="3.5"/>
        <text x="204" y="139" font-size="9.5" font-weight="700" fill="#854d0e">Pin 4 Yellow (Modbus B+)</text>
        <!-- Data - Grey -->
        <line x1="192" y1="177" x2="690" y2="177" stroke="#64748b" stroke-width="3.5"/>
        <text x="204" y="171" font-size="9.5" font-weight="700" fill="#334155">Pin 5 Grey (Modbus A-)</text>
        <!-- COM Blue -->
        <line x1="192" y1="207" x2="690" y2="207" stroke="#2563eb" stroke-width="2.4"/>
        <text x="204" y="201" font-size="9.2" font-weight="700" fill="#1e40af">Pin 2 Blue (Modbus COM)</text>

        <!-- 120 ohm EOL at far right -->
        <line x1="690" y1="145" x2="716" y2="145" stroke="#eab308" stroke-width="2.5"/>
        <line x1="690" y1="177" x2="716" y2="177" stroke="#64748b" stroke-width="2.5"/>
        <rect x="708" y="149" width="16" height="24" rx="2" fill="#dcfce7" stroke="#16a34a" stroke-width="1.8"/>
        <text x="716" y="138" text-anchor="middle" font-size="9.5" font-weight="700" fill="#166534">120 Ω</text>
        <text x="716" y="191" text-anchor="middle" font-size="8.8" fill="#166534">EOL</text>

        <!-- Drop taps to 4 daisy-chained sensors -->
        <!-- Sensor 1: SMP10 -->
        <line x1="265" y1="81" x2="265" y2="275" stroke="#cbd5e1" stroke-width="2" stroke-dasharray="3 2"/>
        <circle cx="265" cy="145" r="4" fill="#eab308" stroke="#0f172a"/>
        <circle cx="265" cy="177" r="4" fill="#64748b" stroke="#0f172a"/>
        <rect x="208" y="275" width="118" height="118" rx="8" fill="#eff6ff" stroke="#2563eb" stroke-width="1.8"/>
        <text x="267" y="294" text-anchor="middle" font-size="11" font-weight="700" fill="#1e3a8a">ID 1 · SMP10</text>
        <text x="267" y="310" text-anchor="middle" font-size="9.5" fill="#1e40af">Class A Pyranometer</text>
        <text x="267" y="326" text-anchor="middle" font-size="9.2" fill="#334155">FC 04 · 35 regs</text>
        <text x="267" y="341" text-anchor="middle" font-size="9.2" fill="#334155">Addr 5: IRR (W/m²)</text>
        <text x="267" y="356" text-anchor="middle" font-size="9.2" fill="#334155">Addr 8: Body Temp</text>
        <text x="267" y="378" text-anchor="middle" font-size="9" font-weight="700" fill="#1d4ed8">5..30 VDC · SmartExp</text>

        <!-- Sensor 2: SMP12 -->
        <line x1="398" y1="81" x2="398" y2="275" stroke="#cbd5e1" stroke-width="2" stroke-dasharray="3 2"/>
        <circle cx="398" cy="145" r="4" fill="#eab308" stroke="#0f172a"/>
        <circle cx="398" cy="177" r="4" fill="#64748b" stroke="#0f172a"/>
        <rect x="339" y="275" width="118" height="118" rx="8" fill="#f5f3ff" stroke="#7c3aed" stroke-width="1.8"/>
        <text x="398" y="294" text-anchor="middle" font-size="11" font-weight="700" fill="#5b21b6">ID 2 · SMP12</text>
        <text x="398" y="310" text-anchor="middle" font-size="9.5" fill="#6d28d9">Next-Gen Class A</text>
        <text x="398" y="326" text-anchor="middle" font-size="9.2" fill="#334155">FC 03 (F32) + FC 04</text>
        <text x="398" y="341" text-anchor="middle" font-size="9.2" fill="#334155">53 regs · Tilt &amp; RH</text>
        <text x="398" y="356" text-anchor="middle" font-size="9.2" fill="#334155">DM Ver 107 · Heated</text>
        <text x="398" y="378" text-anchor="middle" font-size="9" font-weight="700" fill="#6d28d9">12–24 VDC · SmartExp</text>

        <!-- Sensor 3: RT1 -->
        <line x1="531" y1="81" x2="531" y2="275" stroke="#cbd5e1" stroke-width="2" stroke-dasharray="3 2"/>
        <circle cx="531" cy="145" r="4" fill="#eab308" stroke="#0f172a"/>
        <circle cx="531" cy="177" r="4" fill="#64748b" stroke="#0f172a"/>
        <rect x="470" y="275" width="122" height="118" rx="8" fill="#ecfdf5" stroke="#10b981" stroke-width="1.8"/>
        <text x="531" y="294" text-anchor="middle" font-size="11" font-weight="700" fill="#065f46">ID 3 · RT1 + NTC</text>
        <text x="531" y="310" text-anchor="middle" font-size="9.5" fill="#047857">PV Reference Cell</text>
        <text x="531" y="326" text-anchor="middle" font-size="9.2" fill="#334155">FC 04 · 15 regs</text>
        <text x="531" y="341" text-anchor="middle" font-size="9.2" fill="#334155">Addr 6: POA W/m²</text>
        <text x="531" y="356" text-anchor="middle" font-size="9.2" fill="#334155">Addr 9: 10kΩ NTC °C</text>
        <text x="531" y="378" text-anchor="middle" font-size="9" font-weight="700" fill="#059669">5-wire + 2-pin NTC</text>

        <!-- Sensor 4: DustIQ (End of Bus) -->
        <line x1="664" y1="81" x2="664" y2="275" stroke="#f59e0b" stroke-width="2.2" stroke-dasharray="3 2"/>
        <circle cx="664" cy="145" r="4.5" fill="#eab308" stroke="#0f172a"/>
        <circle cx="664" cy="177" r="4.5" fill="#64748b" stroke="#0f172a"/>
        <rect x="603" y="275" width="128" height="118" rx="8" fill="#fffbeb" stroke="#d97706" stroke-width="2.2"/>
        <text x="667" y="294" text-anchor="middle" font-size="11" font-weight="700" fill="#92400e">ID 4 · DustIQ (EOL)</text>
        <text x="667" y="310" text-anchor="middle" font-size="9.5" fill="#b45309">Optical Soiling Monitor</text>
        <text x="667" y="326" text-anchor="middle" font-size="9.2" fill="#334155">FC 04 · 19 regs</text>
        <text x="667" y="341" text-anchor="middle" font-size="9.2" fill="#334155">Addr 20/24: Soiling %</text>
        <text x="667" y="356" text-anchor="middle" font-size="9.2" fill="#334155">Addr 21/25: Loss %</text>
        <text x="667" y="378" text-anchor="middle" font-size="9" font-weight="700" fill="#b45309">12–30 VDC · 500mA Fuse</text>

        <!-- Commissioning Box -->
        <rect x="10" y="408" width="720" height="115" rx="8" fill="#f8fafc" stroke="#94a3b8" stroke-width="1.4"/>
        <text x="24" y="428" font-size="11.2" font-weight="700" fill="#0f172a">Mandatory Multi-Sensor Commissioning Workflow (SmartExplorer / DustExplorer):</text>
        <text x="24" y="446" font-size="10.2" fill="#334155">1. Every Kipp &amp; Zonen sensor ships at factory default Slave ID = 1 (19200 bps, 8E1). Connect ONE sensor at a time via isolated USB-RS485</text>
        <text x="24" y="461" font-size="10.2" fill="#334155">   (e.g. B&amp;B USOPTL4) and assign unique IDs (1=SMP10, 2=SMP12, 3=RT1, 4=DustIQ) before connecting them to WebdynSunPM Serial 1.</text>
        <text x="24" y="479" font-size="10.2" fill="#334155">2. DustIQ Power Budget (Manual p.27): Min 12 VDC (12–24 VDC rec.), 500 mA fast-blow fuse, 300 mA max inrush, 130 mA @ 12V LEDs ON.</text>
        <text x="24" y="497" font-size="10.2" fill="#334155">3. Compatible 19200 8E1 sensors on the SAME Serial 1 bus: Hukseflux SR20-D2 &amp; DeltaOhm HD52.3D. Isolate 9600 8N1 meters onto Serial 2!</text>
        <text x="24" y="513" font-size="10.2" font-weight="700" fill="#b91c1c">4. DustIQ Shield Rule (Manual p.26): Shield is bonded to DustIQ housing — earth the housing AND leave shield open at WebdynSunPM!</text>
      </svg>
    </div>

    <div class="col-stack">
      <div class="card" style="flex:1;">
        <div class="card-head">
          <span class="card-title">B. DustIQ 8-Pin Yellow Cable Pinout (Manual p.26)</span>
          <span class="badge badge-amber">10m / 25m / 50m UV Cable</span>
        </div>
        <table>
          <tr><th>Pin</th><th>Color</th><th>Signal Function</th><th>WebdynSunPM / PSU</th></tr>
          <tr><td class="mono">7</td><td><b>White</b></td><td>Power + (12..30 VDC)</td><td>+12–24 VDC (500 mA fuse)</td></tr>
          <tr><td class="mono">8</td><td><b>Black</b></td><td>Power GND / RS-485 COM</td><td>Power 0V / GND</td></tr>
          <tr><td class="mono">4</td><td style="color:#a16207"><b>Yellow</b></td><td>Modbus RS-485 B+</td><td><b>Tx+ / Rx+ (Data +)</b></td></tr>
          <tr><td class="mono">5</td><td style="color:#475569"><b>Grey</b></td><td>Modbus RS-485 A-</td><td><b>Tx- / Rx- (Data -)</b></td></tr>
          <tr><td class="mono">2</td><td style="color:#1d4ed8"><b>Blue</b></td><td>Modbus Common</td><td>RS-485 COM / GND</td></tr>
          <tr><td class="mono">1/3/6</td><td>Red/Grn/Brn</td><td>None (Unused)</td><td>Insulate cleanly</td></tr>
          <tr><td class="mono">SHLD</td><td>Braid</td><td>Housing Ground</td><td>Open if frame earthed</td></tr>
        </table>
      </div>

      <div class="card" style="flex:1;">
        <div class="card-head">
          <span class="card-title">C. DustIQ Key Input Registers (FC 04 · 19 Regs)</span>
          <span class="badge badge-blue">IEC 61724-1:2017</span>
        </div>
        <table>
          <tr><th>PDU</th><th>Type</th><th>Scale</th><th>Unit</th><th>Register &amp; Role</th></tr>
          <tr><td class="mono">0..5</td><td>U16</td><td>1.0</td><td>—</td><td>Device Type, DataModel, Serial, SW/HW</td></tr>
          <tr><td class="mono">20</td><td>U16</td><td>0.1</td><td>%</td><td><b>IR_SOILING_RATIO_SENSOR1</b></td></tr>
          <tr><td class="mono">21</td><td>I16</td><td>0.1</td><td>%</td><td><b>IR_TR_LOSS_SENSOR1</b> (Dust Loss)</td></tr>
          <tr><td class="mono">24</td><td>U16</td><td>0.1</td><td>%</td><td><b>IR_SOILING_RATIO_SENSOR2</b></td></tr>
          <tr><td class="mono">25</td><td>I16</td><td>0.1</td><td>%</td><td><b>IR_TR_LOSS_SENSOR2</b> (Dust Loss)</td></tr>
          <tr><td class="mono">32..34</td><td>U16</td><td>1.0</td><td>—</td><td>Supply Voltage, Op Mode, Status Flags</td></tr>
        </table>
        <div class="warn-box"><b>Stabilization &amp; Calibration:</b> Allow <b>5–10 min</b> after power-up and perform clean-glass local calibration via <b>DustExplorer</b>.</div>
        <div class="csv-ref">CSV: production/KippZonen/DustIQ/WebdynSunPM/SEN_KippZonen_DustIQ_Generic.csv</div>
      </div>
    </div>
  </div>
"""
    return _wrap_html(
        "Kipp & Zonen Complete Weather & Soiling Bus — SMP10, SMP12, RT1 & DustIQ",
        "Verified DustIQ 8-Pin Color Matrix, Multi-Sensor 19200 8E1 Daisy-Chain Bus, 500 mA Fuse Budget & FC 04 Soiling Map",
        "Kipp & Zonen Suite · 19200 8E1 · FC 04",
        body,
        "Sources: DustIQ Manual 0386900 (pp.26–27), SMP12 V01-0324, SMP10 & RT1 Manuals",
        "ASSIGN UNIQUE SLAVE IDs (1..4) BEFORE DAISY-CHAINING ON SERIAL 1",
        "Sheet 18 / 20 · Kipp & Zonen Weather Suite",
    )


def plate_19_evse_meters_io_ct() -> str:
    body = """
  <div class="grid-2x2">
    <div class="card">
      <div class="card-head">
        <span class="card-title">1. EV Chargers — ABB Terra AC · KEBA P30 · Alpitronic HYC</span>
        <span class="badge badge-blue">TCP :502 · RTU Load Mgmt</span>
      </div>
      <table>
        <tr><th>EVSE Platform</th><th>Transport &amp; ID</th><th>Mandatory Commissioning Rules</th></tr>
        <tr><td class="mono">ABB Terra AC</td><td>TCP :502 / RS-485<br>(4800..115200)</td><td><b>Watchdog 30s–90s:</b> Webdyn must poll ≥1 reg every 30–90s or charging stops! Dual role: Primary to meter (B21/23/24, PAC3100, iEM3000) + Secondary to Webdyn.</td></tr>
        <tr><td class="mono">KEBA KeContact P30</td><td>TCP :502 · <b>ID 255</b><br>(FC03 U32 / FC06)</td><td>Set internal DIP switch <b>DSW1.3 = ON</b> &amp; reboot via T1 button. Poll interval &gt;0.5s. Reg 5004 sets 6000..63000 mA; Reg 5014 enables/pauses.</td></tr>
        <tr><td class="mono">Alpitronic HYC50..1000</td><td>TCP :502 · FC 04<br>(Big-Endian)</td><td>Enable in WebUI (<i>General → Power → ModBus Enabled = True</i> + reset). Per-connector offset blocks (1xx=Conn1, 2xx=Conn2).</td></tr>
      </table>
      <div class="csv-ref">CSV: production/ABB/Terra_AC_Charger/... · production/KEBA/KeContact_P30/... · production/Hypercharger/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">2. Modern Smart Meters — Eastron SDM630 · Shelly Pro 3EM · Smappee</span>
        <span class="badge badge-purple">F32 ABCD vs CDAB Word-Swap</span>
      </div>
      <table>
        <tr><th>Smart Meter</th><th>Wiring / Interface</th><th>Encoding &amp; Key Traps</th></tr>
        <tr><td class="mono">Eastron SDM630 V2 / MCT</td><td>RS-485: Pin 14 (A+), 13 (B-), 12 (GND)<br>9600 8N1 · ID 1 (PW 1000)</td><td><b>FC 04 Input Regs</b> · IEEE 754 <b>F32 Big-Endian (ABCD)</b>. Always request even register count (2 regs/metric).</td></tr>
        <tr><td class="mono">Shelly Pro 3EM</td><td>Ethernet LAN1 · TCP :502<br>3× Split-Core CTs (120/400A)</td><td><b>FC 04</b> EM (31000+) &amp; EMData (31160+). <b>CRITICAL: CDAB Word-Swap (<code>F32_W / U32_W</code>)</b>!</td></tr>
        <tr><td class="mono">Smappee Infinity</td><td>RS-485 2-wire · 1/8 UL<br>38400/115200 8N1 · ID 61</td><td><b>FC 03 Holding</b> · <b>CRITICAL: Low-Word-First (<code>F32_W / I32_W</code>)</b> per official Encoding sheet.</td></tr>
        <tr><td class="mono">Fronius SmartMeter TS</td><td>SunSpec TCP :502 (ID 240)<br>or RTU 9600 8N1</td><td>SunSpec Model 1 (40001) + Float AC-Meter 21x (40070..40195), FC 03 Big-Endian <code>F32</code>.</td></tr>
      </table>
      <div class="csv-ref">CSV: production/Eastron/SDM630_Modbus_V2/... · Shelly/Pro_3EM/... · Smappee/Infinity/... · Fronius/SmartMeter_TS/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">3. WebdynSunPM Native I/O (4×AI · 3×DI · 1×DO) &amp; Sens'IO</span>
        <span class="badge badge-green">0–10 V · 4–20 mA · S0 · Relay</span>
      </div>
      <svg viewBox="0 0 640 156" width="100%" height="150">
        <rect x="6" y="10" width="170" height="136" rx="9" fill="#0f172a" stroke="#10b981" stroke-width="1.8"/>
        <text x="91" y="30" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">WebdynSunPM I/O</text>
        <rect x="18" y="40" width="146" height="26" rx="4" fill="#1e3a8a"/>
        <text x="91" y="57" text-anchor="middle" font-size="10" font-weight="700" fill="#dbeafe">AI 1..4 (0–10V / 4–20mA)</text>
        <rect x="18" y="74" width="146" height="26" rx="4" fill="#065f46"/>
        <text x="91" y="91" text-anchor="middle" font-size="10" font-weight="700" fill="#d1fae5">DI 1..3 (Dry Contact / S0)</text>
        <rect x="18" y="108" width="146" height="26" rx="4" fill="#92400e"/>
        <text x="91" y="125" text-anchor="middle" font-size="10" font-weight="700" fill="#fef3c7">DO 1 (Relay 24V / 1A)</text>

        <!-- Wiring lines -->
        <line x1="176" y1="53" x2="242" y2="53" stroke="#2563eb" stroke-width="2.5"/>
        <line x1="176" y1="87" x2="242" y2="87" stroke="#10b981" stroke-width="2.5"/>
        <line x1="176" y1="121" x2="242" y2="121" stroke="#d97706" stroke-width="2.5"/>

        <rect x="242" y="12" width="390" height="38" rx="6" fill="#eff6ff" stroke="#93c5fd"/>
        <text x="252" y="28" font-size="10.2" font-weight="700" fill="#1e3a8a">Analog Sensors (Pyranometer 4–20mA, PT100 Transmitter, Wind)</text>
        <text x="252" y="42" font-size="9.5" fill="#334155">Shielded twisted pair; verify loop power (24 VDC) &amp; 0–10V vs 4–20mA mode.</text>

        <rect x="242" y="60" width="390" height="38" rx="6" fill="#ecfdf5" stroke="#6ee7b7"/>
        <text x="252" y="76" font-size="10.2" font-weight="700" fill="#065f46">Dry Contacts / Pulse S0 (Breaker Trip, SPD Fault, E-Stop, Pulse Meter)</text>
        <text x="252" y="90" font-size="9.5" fill="#334155">Potential-free dry contact or DIN 43864 S0 pulse output; never inject 230 VAC!</text>

        <rect x="242" y="108" width="390" height="38" rx="6" fill="#fffbeb" stroke="#fcd34d"/>
        <text x="252" y="124" font-size="10.2" font-weight="700" fill="#92400e">Relay Output &amp; Expansion (Sens'IO-8AI / 16DI / 8DI-6DO on RS-485)</text>
        <text x="252" y="138" font-size="9.5" fill="#78350f">Max 24 VDC / 1 A on DO1 (use interposing DIN relay for AC contactor coils).</text>
      </svg>
      <div class="csv-ref">CSV: production/Webdyn/Sens_IO/... · Sens_IO-8AI/... · production/ICPDAS/M-7000/...</div>
    </div>

    <div class="card">
      <div class="card-head">
        <span class="card-title">4. 3P4W Current Transformer (CT) &amp; VT Wiring Safety</span>
        <span class="badge badge-red">HIGH-VOLTAGE SAFETY CRITICAL</span>
      </div>
      <svg viewBox="0 0 640 156" width="100%" height="150">
        <!-- 3-phase bars -->
        <line x1="18" y1="26" x2="290" y2="26" stroke="#991b1b" stroke-width="4"/>
        <line x1="18" y1="52" x2="290" y2="52" stroke="#1e293b" stroke-width="4"/>
        <line x1="18" y1="78" x2="290" y2="78" stroke="#64748b" stroke-width="4"/>
        <line x1="18" y1="104" x2="290" y2="104" stroke="#2563eb" stroke-width="3"/>
        <text x="18" y="19" font-size="9.5" font-weight="700" fill="#991b1b">L1 (P1 → P2 / K → L)</text>
        <text x="18" y="45" font-size="9.5" font-weight="700" fill="#0f172a">L2</text>
        <text x="18" y="71" font-size="9.5" font-weight="700" fill="#475569">L3</text>
        <text x="18" y="97" font-size="9.5" font-weight="700" fill="#1d4ed8">N (Neutral)</text>

        <!-- CT rings -->
        <ellipse cx="155" cy="26" rx="9" ry="14" fill="none" stroke="#d97706" stroke-width="3"/>
        <ellipse cx="195" cy="52" rx="9" ry="14" fill="none" stroke="#d97706" stroke-width="3"/>
        <ellipse cx="235" cy="78" rx="9" ry="14" fill="none" stroke="#d97706" stroke-width="3"/>
        <text x="155" y="130" text-anchor="middle" font-size="9" font-weight="700" fill="#92400e">CT1/CT2/CT3 (S1/S2)</text>

        <!-- Shorting Test Block -->
        <rect x="308" y="14" width="128" height="92" rx="7" fill="#fef3c7" stroke="#d97706" stroke-width="1.8"/>
        <text x="372" y="34" text-anchor="middle" font-size="10.5" font-weight="700" fill="#92400e">CT Shorting Block</text>
        <text x="372" y="51" text-anchor="middle" font-size="9.2" fill="#78350f">S1 / S2 Test Links</text>
        <text x="372" y="66" text-anchor="middle" font-size="9.2" fill="#78350f">V Fuses (0.5–2 A)</text>
        <text x="372" y="83" text-anchor="middle" font-size="9.2" font-weight="700" fill="#166534">Earth S2 (Check Spec!)</text>
        <text x="372" y="98" text-anchor="middle" font-size="8.8" fill="#78350f">Min 2.5 mm² CT wire</text>

        <!-- Meter -->
        <line x1="436" y1="60" x2="474" y2="60" stroke="#0f172a" stroke-width="2.5"/>
        <rect x="474" y="16" width="158" height="88" rx="8" fill="#0f172a" stroke="#60a5fa" stroke-width="1.8"/>
        <text x="553" y="38" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">3P4W Smart Meter</text>
        <text x="553" y="55" text-anchor="middle" font-size="9.5" fill="#93c5fd">V: L1, L2, L3, N</text>
        <text x="553" y="71" text-anchor="middle" font-size="9.5" fill="#fde68a">I: I1±, I2±, I3±</text>
        <text x="553" y="88" text-anchor="middle" font-size="9.5" fill="#6ee7b7">RS-485 → Webdyn</text>

        <!-- Danger footer inside card -->
        <rect x="6" y="114" width="626" height="38" rx="6" fill="#fef2f2" stroke="#dc2626" stroke-width="1.4"/>
        <text x="16" y="130" font-size="9.8" font-weight="700" fill="#991b1b">NEVER OPEN-CIRCUIT AN ENERGIZED CT SECONDARY (lethal kV spike!) — Always close shorting links first.</text>
        <text x="16" y="144" font-size="9.5" fill="#7f1d1d">Check vendor S2 grounding: Earth S2 on standard 5A/1A CTs (ITF), NEVER earth S2 on Circutor MC (0.25A) or mV CTs!</text>
      </svg>
    </div>
  </div>
"""
    return _wrap_html(
        "EV Chargers, Modern Smart Meters, Webdyn I/O & CT/VT Metering Safety",
        "ABB Terra AC, KEBA P30, Alpitronic HYC, Eastron SDM630 V2, Shelly Pro 3EM, Smappee Infinity, Native I/O & 3P4W CT Safety",
        "EVSE · Smart Meters · I/O · CT Safety",
        body,
        "Sources: ABB Terra v1.7, KEBA P30 Guide, Eastron V2, Shelly Gen2+ API, Smappee XLSX, Fronius SmartMeter Float",
        "SHORT-CIRCUIT CT SECONDARIES BEFORE DISCONNECTING — CHECK WORD ORDER (ABCD vs CDAB)",
        "Sheet 19 / 20 · EVSE, Meters & Safety",
    )


def plate_20_overview_ecosystem() -> str:
    body = """
  <div class="grid-top-2">
    <div class="card">
      <div class="card-head">
        <span class="card-title">A. WebdynSunPM 3-Serial + Dual-LAN Complete Field Assignment Matrix</span>
        <span class="badge badge-blue">Zero Bus-Collision Architecture</span>
      </div>
      <svg viewBox="0 0 740 535" width="100%" height="525">
        <!-- Central Gateway -->
        <rect x="10" y="20" width="206" height="495" rx="12" fill="#0f172a" stroke="#f59e0b" stroke-width="2.5"/>
        <text x="113" y="48" text-anchor="middle" font-size="15" font-weight="700" fill="#ffffff">WebdynSunPM</text>
        <text x="113" y="66" text-anchor="middle" font-size="10.5" fill="#fde68a">DIN-Rail Concentrator · v0.5.0</text>

        <!-- Port blocks inside Webdyn -->
        <rect x="24" y="88" width="178" height="72" rx="8" fill="#1e3a8a" stroke="#60a5fa" stroke-width="1.5"/>
        <text x="113" y="109" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">Serial 1 (RS-485)</text>
        <text x="113" y="126" text-anchor="middle" font-size="10" fill="#dbeafe">19200 bps · 8E1 (Even)</text>
        <text x="113" y="144" text-anchor="middle" font-size="9.5" fill="#fde68a">Tx+↔Rx+ · Tx-↔Rx- · Ω 120Ω</text>

        <rect x="24" y="176" width="178" height="72" rx="8" fill="#065f46" stroke="#34d399" stroke-width="1.5"/>
        <text x="113" y="197" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">Serial 2 (RS-485)</text>
        <text x="113" y="214" text-anchor="middle" font-size="10" fill="#d1fae5">9600 bps · 8N1 (None)</text>
        <text x="113" y="232" text-anchor="middle" font-size="9.5" fill="#fde68a">Max 32 UL · Daisy-Chain</text>

        <rect x="24" y="264" width="178" height="72" rx="8" fill="#7c2d12" stroke="#fb923c" stroke-width="1.5"/>
        <text x="113" y="285" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">Serial 3 (RS-485)</text>
        <text x="113" y="302" text-anchor="middle" font-size="10" fill="#ffedd5">Special UART Isolation</text>
        <text x="113" y="320" text-anchor="middle" font-size="9.5" fill="#fde68a">115200 8N1 or 19200 8N2</text>

        <rect x="24" y="352" width="178" height="72" rx="8" fill="#4c1d95" stroke="#c084fc" stroke-width="1.5"/>
        <text x="113" y="373" text-anchor="middle" font-size="11.5" font-weight="700" fill="#fff">LAN1 (10/100 RJ45)</text>
        <text x="113" y="390" text-anchor="middle" font-size="10" fill="#f3e8ff">Plant OT VLAN · TCP :502</text>
        <text x="113" y="408" text-anchor="middle" font-size="9.5" fill="#fde68a">Static IP · BESS / Loggers</text>

        <rect x="24" y="440" width="178" height="60" rx="8" fill="#1e293b" stroke="#94a3b8" stroke-width="1.5"/>
        <text x="113" y="462" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">LAN2 / 4G LTE + I/O</text>
        <text x="113" y="479" text-anchor="middle" font-size="9.3" fill="#cbd5e1">SCADA HTTPS/SFTP · 4AI/3DI/1DO</text>

        <!-- Connectors & Right-hand Bus Cards -->
        <line x1="216" y1="124" x2="262" y2="124" stroke="#2563eb" stroke-width="3.5"/>
        <rect x="262" y="84" width="468" height="80" rx="9" fill="#eff6ff" stroke="#3b82f6" stroke-width="1.8"/>
        <text x="276" y="105" font-size="11.8" font-weight="700" fill="#1e3a8a">Environmental &amp; Irradiance Bus (19200 bps, 8E1)</text>
        <text x="276" y="123" font-size="9.8" fill="#1e40af">• Kipp &amp; Zonen SMP10 (ID 1) → SMP12 (ID 2) → RT1 (ID 3) → DustIQ (ID 4)</text>
        <text x="276" y="139" font-size="9.8" fill="#334155">• Compatible 19200 8E1: Hukseflux SR20-D2 · DeltaOhm HD52.3D</text>
        <text x="276" y="154" font-size="9.5" fill="#475569">• Dedicated 12–24 VDC DIN PSU (500mA fuse DustIQ; ≥35W for heated Lufft WS10)</text>

        <line x1="216" y1="212" x2="262" y2="212" stroke="#059669" stroke-width="3.5"/>
        <rect x="262" y="172" width="468" height="80" rx="9" fill="#ecfdf5" stroke="#10b981" stroke-width="1.8"/>
        <text x="276" y="193" font-size="11.8" font-weight="700" fill="#065f46">Standard Inverters &amp; Smart Meters Bus (9600 bps, 8N1)</text>
        <text x="276" y="211" font-size="9.8" fill="#047857">• Meters: Chint DTSU666 · Huawei DTSU666-H · Eastron SDM630 · Gavazzi · Socomec</text>
        <text x="276" y="227" font-size="9.8" fill="#334155">• Inverters: Huawei SUN2000 · Sungrow SG · Growatt · GoodWe · Sofar · CyberPower · Kaco</text>
        <text x="276" y="242" font-size="9.5" fill="#475569">• Caution: Solis requires &gt;300 ms inter-frame gap; Legrand CS141M timeout ≥500 ms</text>

        <line x1="216" y1="300" x2="262" y2="300" stroke="#ea580c" stroke-width="3.5"/>
        <rect x="262" y="260" width="468" height="80" rx="9" fill="#fff7ed" stroke="#f97316" stroke-width="1.8"/>
        <text x="276" y="281" font-size="11.8" font-weight="700" fill="#9a3412">Non-Standard Framing &amp; High-Speed Isolation Bus</text>
        <text x="276" y="299" font-size="9.8" fill="#c2410c">• High-speed 115200 8N1: SolarEdge RS485 default · Hyxi HYX-S · Smappee Infinity</text>
        <text x="276" y="315" font-size="9.8" fill="#c2410c">• Two stop bits 19200 8N2: Kostal PIKO CI 50/60 (mandatory dedicated bus!)</text>
        <text x="276" y="330" font-size="9.5" fill="#7c2d12">• 19200 8N1 / 8E1: Schneider Conext CL125 · Delta RPI-M · Jema IFX3 · Enerfox FXM-210</text>

        <line x1="216" y1="388" x2="262" y2="388" stroke="#7c3aed" stroke-width="3.5"/>
        <rect x="262" y="348" width="468" height="80" rx="9" fill="#f5f3ff" stroke="#8b5cf6" stroke-width="1.8"/>
        <text x="276" y="369" font-size="11.8" font-weight="700" fill="#5b21b6">Ethernet Modbus TCP (:502) — Plant OT Switch</text>
        <text x="276" y="387" font-size="9.8" fill="#6d28d9">• BESS: Dyness DH · MarsEnergy LC (1/247/N) · X7 (ID 1) · FoxESS G-MAX · Sigenergy (247)</text>
        <text x="276" y="403" font-size="9.8" fill="#334155">• Loggers &amp; Inv: SMA STP-X/Core/EDMM · Sungrow Logger · Fronius GEN24/Tauro/Meter</text>
        <text x="276" y="418" font-size="9.5" fill="#475569">• EVSE &amp; Meters: ABB Terra AC · KEBA P30 (ID 255) · Alpitronic HYC · Shelly Pro 3EM (CDAB)</text>

        <line x1="216" y1="470" x2="262" y2="470" stroke="#475569" stroke-width="3"/>
        <rect x="262" y="440" width="468" height="60" rx="9" fill="#f8fafc" stroke="#94a3b8" stroke-width="1.6"/>
        <text x="276" y="461" font-size="11.5" font-weight="700" fill="#0f172a">Uplink Supervision, Local Storage &amp; Hardwired Safety</text>
        <text x="276" y="478" font-size="9.8" fill="#334155">• LAN2 / 4G LTE (Mini-SIM + SMA antenna) → Store &amp; Forward on Micro-SD (≤32 GB)</text>
        <text x="276" y="492" font-size="9.8" fill="#334155">• Native 4×AI + 3×DI + 1×DO for breaker status, SPD fault, E-Stop &amp; analog probes</text>
      </svg>
    </div>

    <div class="col-stack">
      <div class="card" style="flex:1;">
        <div class="card-head">
          <span class="card-title">B. Critical Endianness &amp; Framing Trap Reference</span>
          <span class="badge badge-red">Commissioning Checklist</span>
        </div>
        <table>
          <tr><th>Vendor / Device</th><th>Trap to Catch Before Commissioning</th></tr>
          <tr><td class="mono">WebdynSunPM</td><td>2-wire RS-485 requires <b>Tx+↔Rx+</b> and <b>Tx-↔Rx-</b> jumpers!</td></tr>
          <tr><td class="mono">Kipp &amp; Zonen</td><td>Yellow=<b>B(+)</b>, Grey=<b>A(-)</b>; factory ID=1 on all sensors; <b>19200 8E1</b>.</td></tr>
          <tr><td class="mono">Chint DTSU666</td><td>Pin 2=<b>A(+)</b>, Pin 1=<b>B(-)</b>; opposite letter convention vs Kipp &amp; Zonen!</td></tr>
          <tr><td class="mono">Kostal PIKO CI</td><td>Requires <b>19200 8N2 (2 stop bits)</b> — isolate from 8N1 devices.</td></tr>
          <tr><td class="mono">SolarEdge / Hyxi</td><td>Default <b>115200 bps 8N1</b> — never mix on a 9600 bps bus!</td></tr>
          <tr><td class="mono">Solis Grid-Tied</td><td>Requires <b>&gt;300 ms</b> inter-frame delay between Modbus polls.</td></tr>
          <tr><td class="mono">Shelly / Smappee</td><td>32-bit floats use <b>CDAB Word-Swap</b> (<code>F32_W / U32_W / I32_W</code>).</td></tr>
          <tr><td class="mono">KEBA P30</td><td>Enable TCP via internal DIP <b>DSW1.3 = ON</b> + reboot; Unit ID <b>255</b>.</td></tr>
          <tr><td class="mono">ABB Terra AC</td><td>Poll ≥1 register every <b>30s–90s</b> or charger enters fault state.</td></tr>
          <tr><td class="mono">Panasonic KW8M</td><td>Pin 10 (E) is NOT GND — bridge <b>10 ↔ 9</b> only for EOL termination!</td></tr>
          <tr><td class="mono">Janitza UMG604</td><td><b>No CAT cable</b>; use Lapp <code>Li2YCY(TP)</code> + external 120 Ω 1/4W.</td></tr>
          <tr><td class="mono">Circutor CVM-E3</td><td>Earth CT S2 on <b>ITF</b>; do <b>NOT</b> earth S2 on <b>MC (0.25A)</b>!</td></tr>
        </table>
      </div>

      <div class="card" style="flex:0 0 118px;">
        <div class="card-head">
          <span class="card-title">C. Certified Catalog Metrics (v0.5.0)</span>
          <span class="badge badge-green">100% 5-Pillar PASS</span>
        </div>
        <div class="note-box">
          <b>137 Manufacturers</b> · <b>1,244 Certified Production CSV/INI Pairs</b> · <b>21 HD Engineering &amp; Wiring Plates</b> + <b>1,244 Per-Range Illustrations</b>.<br>
          Full source provenance ledger: <code>docs/MANUFACTURERS_SOURCES_CATALOG.md</code> · <code>production/SOURCES.md</code> · <code>sources/MANIFEST.json</code>.
        </div>
      </div>
    </div>
  </div>
"""
    return _wrap_html(
        "WebdynSunPM Complete Multi-Bus Assignment & Commissioning Cheat Sheet",
        "Reference Port Allocation Across Serial 1 / 2 / 3 & Dual-LAN Ethernet + Top 12 Field Commissioning Traps",
        "137 Vendors · 1,244 Definitions · v0.5.0",
        body,
        "DefFileGenerator v0.5.0 Engineering Atlas — All entries verified against official manufacturer documentation",
        "ALWAYS VALIDATE DEFINITIONS WITH python scripts/validate_production.py BEFORE DEPLOYMENT",
        "Sheet 20 / 20 · Commissioning Master Matrix",
    )


PLATES: list[tuple[str, str]] = [
    ("wiring_bess_dyness_mars_x7_foxess.png", plate_15_bess()),
    ("wiring_inverters_sma_sungrow_plant.png", plate_16_sma_sungrow()),
    (
        "wiring_inverters_solaredge_growatt_kaco_cyberpower.png",
        plate_17_solaredge_growatt_kaco_cyberpower(),
    ),
    ("wiring_sensors_kippzonen_dustiq_weather_bus.png", plate_18_kippzonen_dustiq()),
    ("wiring_evse_smartmeters_io_ct_safety.png", plate_19_evse_meters_io_ct()),
    ("wiring_webdynsunpm_commissioning_master_matrix.png", plate_20_overview_ecosystem()),
]


def _find_browser() -> Path:
    for cand in BROWSER_CANDIDATES:
        if cand.is_file():
            return cand
    for name in ("chrome", "msedge", "chromium"):
        found = shutil.which(name)
        if found:
            return Path(found)
    raise RuntimeError("No headless Chromium/Edge browser found to render CAD wiring plates.")


def main() -> int:
    browser = _find_browser()
    IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="wiring_atlas_") as tmp_dir:
        tmp = Path(tmp_dir)
        for filename, html in PLATES:
            html_file = tmp / f"{Path(filename).stem}.html"
            html_file.write_text(html, encoding="utf-8")
            out_png = IMAGES_DIR / filename
            cmd = [
                str(browser),
                "--headless=new",
                "--disable-gpu",
                "--hide-scrollbars",
                "--window-size=1400,820",
                "--force-device-scale-factor=2",
                f"--screenshot={out_png}",
                html_file.as_uri(),
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=60, check=False)
            if res.returncode != 0 or not out_png.is_file():
                raise RuntimeError(
                    f"Failed rendering {filename} (rc={res.returncode}): {res.stderr.strip()}"
                )
            print(f"[RENDERED] docs/images/{filename} ({out_png.stat().st_size // 1024} KB)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
