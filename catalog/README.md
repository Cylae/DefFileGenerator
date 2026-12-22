# Supplementary equipment catalog

Choose the CSV for WebdynSunPM or the linked INI for WebdynSun Classic. Check the firmware and installed options before importing either file. The two tables link directly to the manufacturer documents.

| Manufacturer | Equipment | Configurations | Measurements across configurations | Classic files |
|---|---|---:|---:|---:|
| [Gill Instruments](Gill/README.md) | MaxiMet weather stations, including GPS options | 19 | 269 | 13 |
| [IMT Technology](IMT/README.md) | Si-RS485 irradiance sensors | 5 | 16 | 4 |

The 24 configurations include option variants. Seven reuse byte-identical Classic mappings. The default CLI and Web Studio library still point to the existing production catalog. Select this directory explicitly from the repository root.

```console
python -m DefFileGenerator.main catalog search --path catalog --manufacturer Gill
python -m DefFileGenerator.main catalog verify --path catalog
python -m DefFileGenerator.main catalog regenerate-ini --path catalog --check
```

## Verification and maintenance

Each manufacturer directory contains a `definitions.index.json` with the manual URL, source SHA-256, applicability, page references and the hash of each gateway file. The retrieval date is inferred from the staged download's modification date. Source pointers avoid redistributing manufacturer documents.

1. Match the document hash and revision, check the device, firmware, options and notes, and derive the active channels from the indicated tables. Reject ambiguous rows. Never infer units or write access from names.
2. Generate into an isolated staging folder with the canonical generator in strict mode. Convert each CSV to Classic. Repeat in a second working directory and compare bytes.
3. Independently decode the files against the source, including every request range, sign, width, scale, unit and access flag. Share a Classic file only after byte comparison.
4. Update the index and model table together. Keep the CSV and INI in the same folder and preserve CRLF. Indexed sets require a complete reviewed replacement. Single-file regeneration refuses to overwrite a stale shared mapping.
5. Run the three commands above and the catalog tests. The CLI checks file hashes and Classic parity. Source review remains a separate requirement.

## Candidates held for review

These candidates are excluded from the tables and counts above.

| Candidate | Evidence needed before release |
|---|---|
| Gill GMX240 without GPS | Issue 14 p. 126 repeats supply voltage and status at two address pairs. Obtain clarification. |
| EKO MS-40S and MS-80S | Table A4-18 p. 74 marks Reboot and Save write-only. The staged Classic requests also poll them. |
| Hukseflux SR05 and SR30 | Tables 6.2.8 and 10.11.3 mark Restart and Check write-only. Eliminate reads before validation. |
| Solis Hybrid | Confirm types at 43311 and 43313, missing or malformed on p. 74. |
| Siemens PAC2200 | Resolve the one-word unsigned long at 60010 on p. 138 and exclude reads of this write-only command. |
| Sungrow PV and Hybrid | Reparse section transitions in row order. PV V1.1.73 pp. 6, 9 and 20 place the 24 string currents in FC04. The staged file enables writes. Check Hybrid separately. |
| Huawei LC, MA and MC | Recover unreadable gains and split labels before mapping. |
| Victron GX | Review overlapping ranges and missing factors across the eight services. These services belong to one platform. |
| Teltonika RUT240, RUT955 and TRB145 | Confirm units, especially RUT955 GPS speed at address 179. |
| Moxa ioLogik E12xx and Ziehl UFR1002IP | Establish explicit widths, permutations and scaling without name-based inference. |
| Ingeteam Rapid Fusion | Check for missing type and word-order fields before conversion. |
| Chint CPS, SAJ H2 and Carlo Gavazzi WM50 | Reconcile exclusions and access flags against each source. |
| Accuenergy, Janitza, Lovato and Schneider | Restore source provenance and review every range discarded during deduplication, including Lovato 0148H. |
