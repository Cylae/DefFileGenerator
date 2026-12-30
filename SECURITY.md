# Security Policy

[Français](#politique-de-sécurité) · [Security model](docs/security.md) · [Modèle de sécurité](docs/fr/security.md)

This file is the GitHub private-reporting policy. Implementation controls (CSV formula injection, XXE, atomic writes, upload bounds) are documented in [docs/security.md](docs/security.md).

## Supported versions

| Version | Supported |
|---|---|
| 0.5.x (latest tagged release: [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0)) | Yes |
| `< 0.5.0` (`pre-alpha`, `alpha`, `beta`) | No |

`main` currently packages version `0.5.0` (`DefFileGenerator/_version.py` and `pyproject.toml`). Fixes land on `main` first. Older tags are historical snapshots.

## Reporting a vulnerability

Please **do not** open a public GitHub issue for a suspected vulnerability.

1. Open a private advisory at [GitHub Security Advisories](https://github.com/Cylae/DefFileGenerator/security/advisories/new) for this repository.
2. Include the affected version or commit, the component (`DefFileGenerator/`, `web/`, packaging, CI), reproduction steps, and impact.
3. Allow time for triage before any public disclosure.

If private advisories are unavailable, contact the repository owner ([@Cylae](https://github.com/Cylae)) through GitHub and mark the message as a security report. Do not attach secrets, live credentials, or customer site data.

Out of scope for this policy: guessed Modbus maps, requests to write to `\\WDN-FILES.WEBDYN.COM`, and issues that require attacking equipment you do not own.

## Politique de sécurité

### Versions prises en charge

| Version | Prise en charge |
|---|---|
| 0.5.x (dernière publication : [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0)) | Oui |
| `< 0.5.0` (`pre-alpha`, `alpha`, `beta`) | Non |

`main` empaquette actuellement la version `0.5.0`. Les correctifs arrivent d’abord sur `main`.

### Signaler une vulnérabilité

N’ouvrez **pas** d’issue GitHub publique pour une faille suspectée.

1. Ouvrez un avis privé via [GitHub Security Advisories](https://github.com/Cylae/DefFileGenerator/security/advisories/new).
2. Indiquez la version ou le commit, le composant, les étapes de reproduction et l’impact.
3. Laissez le temps du triage avant toute divulgation publique.

Si les avis privés sont indisponibles, contactez le propriétaire du dépôt ([@Cylae](https://github.com/Cylae)) via GitHub en marquant le message comme signalement de sécurité. N’envoyez pas de secrets, d’identifiants réels ni de données de site client.
