# Documentation

Welcome to the bilingual **DefFileGenerator** documentation hub. Choose your entry point by task below.

## 1. Démarrer / Get Started

| English | Français | Focus |
|---|---|---|
| [Overview](../README.md) | [Présentation](../README.fr.md) | Installation, CLI commands, Web Studio, catalog overview |
| [Quick start](quickstart.md) | [Démarrage](fr/quickstart.md) | First conversion & verification in 5 minutes |

## 2. Catalogue & Câblage / Catalog & Wiring

| English | Français | Focus |
|---|---|---|
| [Production catalog (969 ranges / 166 vendors)](../production/README.md) | [Catalogue production (969 gammes / 166 fabricants)](../production/README.md) | Ready-to-use WebdynSunPM CSV & WebdynSun Classic INI pairs |
| [Field & wiring guide](wiring-guide.en.md) | [Guide terrain & câblage](wiring-guide.md) | 21 HD CAD plates + 993 unique per-reference diagrams (`refresh-wiring`) |
| [Lettel register tables](lettel.md) | [Tables Modbus Lettel](lettel.md) | MAP4-3415 generation and source inventory |
| [Catalog audit](catalog-audit.md) | [Audit du catalogue](catalog-audit.md) | Catalog quality & certification metrics |

## 3. Référence technique / Technical Reference

| English | Français | Focus |
|---|---|---|
| [Input formats](input-format.md) | [Formats d’entrée](fr/input-format.md) | Supported PDF, XLSX, CSV, JSON, XML schemas |
| [SunPM tags](tags-reference.md) | [Tags SunPM](fr/tags-reference.md) | Canonical variable naming & type rules |
| [Architecture](architecture.md) | [Architecture](fr/architecture.md) | Core engine, Classic 64-bit split, SunSpec & validation |
| [Discovery](discovery-specification.md) | [Découverte](fr/discovery-specification.md) | Automated device & register discovery spec |
| [Error codes](error-codes.md) | [Codes d'erreur](error-codes.md) | Structured CLI exit codes & parser diagnostics |

## 4. Développement & Qualité / Development & Quality

| English | Français | Focus |
|---|---|---|
| [Security](security.md) | [Sécurité](fr/security.md) | Atomic I/O, path canonicalization, safe parsing |
| [Development](development.md) | [Développement](fr/development.md) | Local dev setup, `scripts/dev_actions.py`, testing |
| [Verification](verification.md) | [Vérification](verification.md) | 5-Pillar audit, independent oracles & coverage gates |
| [Continuous integration](ci-workflows.md) | [Intégration continue](fr/ci-workflows.md) | GitHub Actions workflows & CI parity |
| [Contributing](../CONTRIBUTING.md) | [Contribution](../CONTRIBUTING.fr.md) | Dev setup, tests, branch/PR rules, CI overview |
| [Security policy](../SECURITY.md) | [Politique de sécurité](../SECURITY.md#politique-de-sécurité) | Supported versions & private vulnerability reporting |
| [Release checklist](releasing.md) | [Checklist de publication](fr/releasing.md) | SemVer, changelog, Windows `.exe` GitHub Release |
| [Maintainer runbook](maintainers.md) | [Runbook mainteneur](fr/maintainers.md) | Add a device or backend, validate catalog, bus-factor recovery |
| [Roadmap (draft)](../ROADMAP.md) | [Feuille de route (brouillon)](../ROADMAP.md) | Owner-editable priorities from ADRs, skips, and open PRs |
