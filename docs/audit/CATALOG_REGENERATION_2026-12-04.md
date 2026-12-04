# Catalog regeneration audit

Date: 2026-12-04

This audit covers every generated definition root in the project. The inventory was read-only and did not access or modify the shared equipment library.

## Inventory

| Root | CSV | INI | Manifests | Pairs | Vendors | Ranges with local source |
|---|---:|---:|---:|---:|---:|---:|
| production | 1,238 | 1,238 | 1,238 | 1,238 | 134 | 210 |
| Definitions | 384 | 384 | 384 | 384 | 62 | 0 |
| generated | 1,076 | 1,076 | 1,076 | 1,076 | 158 | 0 |
| tagged_definitions | 1,056 | 1,056 | 1,056 | 1,056 | 158 | 0 |

The remaining archived roots contain the expected bundle profiles and are included in the machine-readable inventory produced during validation.

## Findings

- 3,778 definition pairs and 3,778 `VERSIONS` records were found across all roots.
- No companion, `VERSIONS`, README, SHA, size, CSV-width, or structural pairing defect was found by the inventory.
- 288 common profile names have different definitions between roots. They remain separate because the roots represent separate catalog generations.
- 60 provenance records reference different source hashes or sizes between roots. These require source review before any cross-root consolidation.
- 210 production ranges have adjacent source documents. Absence of a local document for the remaining ranges is not proof that no archived source exists.

## Regeneration policy

Only generator outputs with an explicit local source and deterministic replay are eligible for replacement. Existing production files without a reproducible source are preserved byte-for-byte; they are not silently reconstructed from guesses.

## Deterministic replay

The isolated replay covered 11 available generator recipes in two independent passes. It produced 96 candidate CSV outputs and 96 structurally valid INI companions. Seventy-nine CSV outputs passed all five strict definition pillars. The published CSV bytes matched the replay by exact profile or approved alias for X7 (7/7), FoxESS (6/6), Classic (17/18), Socomec (10/11), Carlo Gavazzi (5/19), Schneider (5/9), and Solis (1/5). Historical Mars (13), CyberPower (2), and Solplanet (2) outputs remain unchanged because their current source/format cannot be reproduced losslessly by the available recipes; Dyness (0/4) is likewise retained pending a lossless source mapping. No staged candidate was promoted when the replay differed from the published definition.

The detailed machine-readable evidence is generated under `build/regen-inventory/audit.json` and `build/regen-b/verified-registers.json` during validation. Those build artifacts are intentionally ignored and are not deployment inputs.

