# Contribuer à DefFileGenerator

[English](CONTRIBUTING.md) · [Guide de développement](docs/fr/development.md) · [Intégration continue](docs/fr/ci-workflows.md) · [Mainteneurs](docs/fr/maintainers.md)

Ce fichier est le point d’entrée GitHub pour les contributions. Les commandes détaillées figurent dans les guides liés. Limitez chaque demande d’intégration à un objectif, conservez les options CLI et les formats Webdyn existants, et n’établissez une définition qu’à partir d’une documentation constructeur officielle.

## Préparer l’environnement

Prérequis : Python 3.11 ou plus, Git, [uv](https://docs.astral.sh/uv/), et Node.js 22+ pour les contrats frontend.

```bash
git clone https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator
uv sync --locked --extra dev --extra web --extra build
uv run --frozen python -m DefFileGenerator.main --version
git config core.hooksPath .githooks
```

L’installation éditable avec pip est décrite dans [docs/fr/development.md](docs/fr/development.md). Utilisez une copie complète (pas un sparse checkout) avant la maintenance du catalogue, la suite complète ou `repo-hygiene`.

Extras optionnels : `gui` (CustomTkinter), `ocr` (Tesseract), `rtu` (pyserial), `e2e` (Playwright).

## Commandes de test et de lint

Depuis la racine du dépôt, environnement activé :

| Contrôle | Commande |
|---|---|
| Contrôle local rapide | `python scripts/dev_actions.py quick` |
| Contrôle local complet | `python scripts/dev_actions.py full` |
| Lint | `ruff check .` |
| Format | `ruff format --check .` |
| Types | `mypy DefFileGenerator web` |
| Analyse Bandit | `bandit -r DefFileGenerator web scripts -ll` |
| Tests | `python -m pytest -p no:cacheprovider` |
| Plancher de couverture | `python -m pytest -p no:cacheprovider --cov=DefFileGenerator --cov=web --cov-fail-under=75` |
| Liens de documentation | `python scripts/dev_actions.py docs-audit` |
| Catalogue | `python scripts/validate_production.py` et `python -m DefFileGenerator.main catalog verify --json` |
| Vérification à froid | `python .autonomy/gatekeeper --clean-room` |

Le hook de commit lance `python .autonomy/gatekeeper --staged`. L’audit 5 piliers est obligatoire dès que `production/` change.

## Branches et demandes d’intégration

1. Partez de `main`. Une correction, une fonctionnalité, une tranche de catalogue ou un refactor isolé par demande.
2. Ouvrez la demande vers `main` et remplissez [`.github/PULL_REQUEST_TEMPLATE.md`](.github/PULL_REQUEST_TEMPLATE.md).
3. N’effectuez pas de force-push sur `main`. N’enregistrez pas les caches, environnements virtuels, `scratch/`, `definitions_history/`, ni les fichiers au-delà des plafonds de [AGENTS.md](AGENTS.md).
4. Consignez les changements visibles dans `## [Unreleased]` de [CHANGELOG.md](CHANGELOG.md).
5. Utilisez les formulaires pour les [anomalies](.github/ISSUE_TEMPLATE/bug_report.yml), les [demandes d’équipement](.github/ISSUE_TEMPLATE/new_equipment_definition.yml) et les [fonctionnalités](.github/ISSUE_TEMPLATE/feature_request.yml).
6. Le partage `\\WDN-FILES.WEBDYN.COM` est en lecture seule. N’inventez aucune adresse Modbus, aucun type, facteur d’échelle ou code fonction.

Le versionnement suit [Semantic Versioning](https://semver.org/). La version du paquet est dans `DefFileGenerator/_version.py` et `pyproject.toml`. La procédure de publication est dans [docs/fr/releasing.md](docs/fr/releasing.md).

## Fonctionnement de la CI

Les push et les demandes vers `main` exécutent [`.github/workflows/ci.yml`](.github/workflows/ci.yml) : un job clean-room gatekeeper et une matrice Python 3.11–3.14 (Ruff, Mypy, Bandit, docs-audit, governance-audit, validation 5 piliers, contrats frontend, pytest avec couverture de branches ≥ 75 %).

Autres workflows : intégrité du catalogue, sécurité/CodeQL, assistant de demande, construction des `.exe` Windows (publication GitHub Release sur une étiquette `v*`), préparation de version, maintenance du catalogue, tests de charge, fusion Jules. Dependabot propose des mises à jour groupées chaque semaine. Le détail est dans [docs/fr/ci-workflows.md](docs/fr/ci-workflows.md).

## Signalement de sécurité

Signalez une vulnérabilité en privé comme indiqué dans [SECURITY.md](SECURITY.md). N’ouvrez pas d’issue publique pour une faille suspectée.
