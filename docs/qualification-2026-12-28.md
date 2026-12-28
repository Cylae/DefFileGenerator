# Definition qualification, 2026-12-28

## Deployment warning

**Do not deploy the legacy Sungrow TI_20251013 Modbus profile.** Row 1112 reads 33303 as U16 with zero gain. The [IEC 104 workbook](../sources/Sungrow/TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) lists that number in the telemetry sheet at row 5. The [Modbus V8 workbook](../sources/Sungrow/TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) gives register 10022 for available charging energy in Master Info-3x row 26. The protocol summary explicitly subtracts one from register numbers. Read FC04 at 10021 as low-word-first U32 with gain 0.1 kWh. System summary is a separate table.

The historical pair remains in the complete archive for traceability. The separate LC300 trial profile covers only the 29 master measurements in rows 4–50. It does not replace the full legacy map. Filter unavailable values as specified in the workbook before using device readings.

## Reproduction

From the repository root with PYTHONPATH set to the checkout and the project environment active, run these commands in sequence.

    python scripts/rebuild_definitions.py
    python scripts/audit_rebuild.py
    python scripts/build_candidates.py

The output directory is generated_definitions. The full archive replays published SunPM rows through the serializer and reconstructs Classic requests. It includes 969 production and 24 supplementary CSVs, 986 distinct Classic files and 131 optional split-counter files. Seven fewer Classic files reflect shared targets. Do not mix the optional variants with their originals. Reassemble halves with the supplied metadata before scaling.

The audit checks the 624 archived source digests and compares multisets of function code, physical start address, Classic type, signedness and both coefficients reconstructed from each Classic request against its CSV. The detailed JSON includes paths, digests, line numbers and omissions. The review CSV gives one summary per map. Counts include shared INIs once per associated CSV. The comparison does not establish hardware support, register meanings, correct firmware, bit selection, string lengths, write privileges or actual responses.

- 223,137 SunPM rows, 220,789 corresponding Classic rows. All 2,348 omissions are declared across 149 maps. 2,333 are 64-bit values and 15 are IP or MAC values.
- 335 zero gains across 24 maps require verification. A zero multiplier can mask real changes. Do not substitute a guessed factor.
- 782 shared-address notices in nine maps are classified as bitfield views by the production auditor. Confirm bit positions on device.
- 68 maps have only Action 0 rows. The virtual reader skips those rows. Review activation before polling.
- 648 production filenames have manifest links. The 321 others lack direct manifest links. A filename match may be heuristic. The 24 supplementary CSVs use separate catalog indexes.
- The EE210 user manual, physical page 18, tables 6–8, supplies the CDAB reference frame. The corrected Classic type is 8. The virtual reader now decodes 29 00 41 C2 as 24.2700195 degrees Celsius.

## Trial sources

The 14 trial maps contain 132 read-only points. Both formats were polled with synthetic register values. No physical device was connected. Check model, firmware, address convention, units and word order before deployment.

- [E+E and Waveshare](model_search.md)
- [A. Eberle](pqi.md)
- [COMET, Apogee, Campbell Scientific, Measurlogic and Veris](new_sources.md)
- [SunSpec JSON revision and extraction results](sunspec_import.md)
