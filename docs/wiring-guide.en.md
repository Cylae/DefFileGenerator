# WebdynSunPM field integration and definition deployment

[Français](wiring-guide.md) · [Catalog](../production/README.md) · [Input format](input-format.md) · [SunPM tags](tags-reference.md)

Use this guide to match a gateway port, device revision and register map before deployment. The drawings illustrate example installations. Confirm electrical ratings, terminal order, grounding and termination with the current installation manuals for the exact hardware. Qualified personnel should carry out physical work under the site's electrical isolation procedure. Software validation covers file structure and simulated data exchange only.

![Example photovoltaic plant and storage topology](images/webdynsunpm_pv_plant_architecture.png)

## Inventory the gateway and each device

Record the gateway model, firmware, power supply, communication modules, available serial ports, Ethernet interfaces, analog and digital channels, and storage options. For each device record the full model suffix, firmware revision, protocol document revision, bus, unit ID and definition filename. Identify the measurement point for each meter and the direction used for imported energy.

| Connection | Settings to verify |
|---|---|
| Serial RTU | Port, two-wire or four-wire interface, polarity, bit rate, data bits, parity, stop bits, unique unit ID |
| Ethernet Modbus TCP | Interface, network segment, address, configured TCP port and unit ID behind any protocol bridge |
| Local inputs and outputs | Channel identity, electrical input mode, pulse weight or analog scale, engineering unit and output permissions |
| Remote supervision | Separate monitoring traffic from the device network and confirm buffering requirements during an uplink outage |

## Plan the serial buses

![Serial terminal reference](images/wiring_webdynsunpm_rs485_pinout.png)

The drawing identifies transmit terminals `Tx+` and `Tx-`, receive terminals `Rx+` and `Rx-`, and the termination terminal `Ω`. Check the manufacturer's two-wire link arrangement or separate four-wire pairs for the selected mode. A and B labels vary between manufacturers. Compare the documented electrical polarity on both endpoints. Record termination at the two physical ends of a linear bus and verify the specified impedance, bias, shielding and signal reference for the installation.

![Example serial trunk and TCP segment](images/wiring_webdynsunpm_daisy_chain_bus.png)

Each serial port uses one set of framing settings. For example, a group configured for 19200 baud, 8E1 and a meter configured for 9600 baud, 8N1 require separate ports unless their settings are harmonized. Verify actual values on the equipment. Assign distinct unit IDs within each bus. The same ID can occur on independent buses.

## Select a device profile

| Example group | Definition or drawing | Check before use |
|---|---|---|
| Kipp & Zonen environmental sensors | [SMP10 drawing](images/webdynsunpm_kippzonen_smp10_wiring.png), [RT1 drawing](images/wiring_webdynsunpm_kippzonen_rt1.png), [sensor profiles](../production/KippZonen/) | Match probe type, irradiance plane, module temperature input and sensor IDs |
| Chint meter | [DTSU666 CSV](../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) | Confirm the exact model suffix, wiring configuration, current and voltage transformer ratios and power direction |
| FoxESS inverters | [P3/H3 Pro](../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv), [P3/H3 Smart](../production/FoxESS/P3_H3_Smart_Common/WebdynSunPM/INV_FoxESS_P3_H3_Smart_Common_Generic.csv) | Match the device family, installed trackers, external meters and battery interfaces |
| Storage and other equipment | [Commissioning matrix](images/wiring_webdynsunpm_commissioning_master_matrix.png), [drawing library](images/) | Confirm the target controller, installed racks and supported register groups |

### Two wiring illustration layers

1. **21 shared HD CAD plates** (`docs/images/`): reference pinouts by bus family (RS-485 2-wire/4-wire, Ethernet/Modbus TCP, 120 Ω termination, WebdynSunPM commissioning).
2. **888 unique per-equipment / per-reference illustrations** (1 unique PNG per equipment definition: **864** `production/` + **24** `catalog/` across **164+ manufacturers**, keyed by a 10-character SHA-1 prefix of the relative path while the CSV+INI content digest is stored in PNG `WebdynProfile` metadata): generated locally via `python scripts/dev_actions.py refresh-wiring` (into gitignored `docs/images/ranges/`) or rendered on-demand in **Web Studio** (`web/wiring_bundle.py`).

Web Studio and `refresh-wiring` use the [same renderer](../DefFileGenerator/wiring_illustrations.py). For Gill and IMT, the catalog index identifies the companion INI even when multiple models share it. Web Studio keeps each library's diagrams separate and refreshes the PNG when the CSV or the availability of its INI changes. The Python wheel includes the renderer. The catalogs and HD plates are distributed separately.

### Commissioning quick-reference (recently certified ranges)

| Equipment / Range | Bus | Default settings / Wiring notes |
|---|---|---|
| **Lovato DMG Series** | RS-485 | Modbus RTU (`9600`/`19200` baud, `8N1`/`8E1` per EXP module) — wire `A+`/`B-` and GND reference |
| **Lambrecht uSonic Modbus** | RS-485 | Ultrasonic weather sensor — Modbus RTU (`19200` baud, `8E1`, default unit ID `1`) |
| **Moxa ioLogik E1242** | Ethernet / TCP | Modbus TCP port `502` — RJ45 to gateway switch/LAN, static IP recommended |
| **Teltonika RUTX11** | Ethernet / TCP | Modbus TCP port `502` — enable *Modbus TCP Server* in RutOS |
| **Shelly Pro 3EM / Pro EM-50** | Ethernet / TCP | Modbus TCP port `502` — enable Modbus in network/RPC settings |
| **Eastron SDM120 / SDM230 / SDM72D-M / SDM630** | RS-485 | Modbus RTU (`9600` baud, `8N1`, unit ID `1`) — terminals `A+` / `B-` |

## Check and deploy the definition

![Document extraction and validation workflow](images/webdynsunpm_deffilegenerator_pipeline.png)

1. Locate the manufacturer and range in the catalog. Use the CSV from `WebdynSunPM/` for SunPM and the companion INI from `WebdynSun/` for Classic. Keep a copy of the active configuration and its revision.
2. From the repository root, run the checks below. The catalog check covers encoding, CRLF line endings, column structure, indexing and protocol constraints. The separate audit identifies potential address overlaps.

   ```sh
   python scripts/validate_production.py
   deffilegen audit production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv --strict-overlap --json
   ```

3. Check every required variable against the manual. A Classic companion may omit unsupported SunPM types. If the explicit 64-bit split mode was used, preserve the paired variables and reconstruction metadata.
4. Review the selected port and unit ID before importing the definition through the gateway's documented configuration interface. Start with read-only checks. Compare at least one signed value, a scaled measurement and an energy counter with independent readings. Record configuration revision, observed values and discrepancies before authorizing any controls.

## Diagnose discrepancies

| Observation | First checks |
|---|---|
| All devices time out | Verify port selection, serial mode, terminal mapping, polarity and bus framing against the installed revision |
| Intermittent CRC errors | Review trunk topology, branches, end termination, shielding and electrical noise |
| One sensor responds inconsistently | Look for duplicate unit IDs or a device configured with different parity |
| A meter responds with implausible values | Check zero-based addressing, function code, signedness, word order, ratios and scaling |
| RT1 module temperature is absent or reports a sentinel value | Check probe status and the manufacturer's invalid-value convention before using the reading |
| A Classic counter is missing | Compare the conversion diagnostics with the source type and verify both halves if split mode was selected |
