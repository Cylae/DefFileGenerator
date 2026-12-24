# Intégration continue et publication

[English](../ci-workflows.md) · [Développement](development.md) · [Sécurité](security.md)

Les contrôles locaux se lancent depuis la racine du dépôt. Les tâches GitHub Actions ajoutent les matrices de systèmes, les analyses hébergées et la publication des livrables. Les heures de planification ci-dessous sont en UTC.

## Choisir une tâche GitHub Actions

| Tâche | Déclenchement | Résultat attendu |
|---|---|---|
| [CI](../../.github/workflows/ci.yml) | Push et demande d’intégration vers `main` | Tests Ubuntu sous Python 3.11, 3.12 et 3.13, contrôles Windows, installation isolée, Ruff, Mypy, Bandit, `build_web_frontend.py --check`, `governance-audit`, contrats du Studio, validation du catalogue et couverture avec branches d’au moins 75 %. |
| [Intégrité du catalogue](../../.github/workflows/catalog-integrity.yml) | Modifications des chemins surveillés, lundi à 04 h, lancement manuel | Vérification des paires, empreintes des manuels, planches, agencements FoxESS et X7, métadonnées et liens documentaires. |
| [Sécurité et CodeQL](../../.github/workflows/security-and-codeql.yml) | Modifications des chemins surveillés, lundi à 05 h, lancement manuel | Cohérence du verrou uv, Bandit, pip-audit, contrôle des workflows et analyse CodeQL de Python et JavaScript. |
| [Analyse des demandes](../../.github/workflows/pr-assistant.yml) | Ouverture, réouverture ou actualisation vers `main` | Résumé des domaines touchés, concordance des versions et vérification des fichiers compagnons. |
| [Maintenance du catalogue](../../.github/workflows/catalog-maintenance.yml) | Lancement manuel | Rapport des doublons, reconstruction des index ou génération des schémas. La reconstruction sur `main` peut ouvrir une demande avec `open_pr=true`. |
| [Performances](../../.github/workflows/performance-and-stress.yml) | Dimanche à 03 h ou lancement manuel | Essais de charge, grandes tables, mémoire et temps de validation. Deux modes sont disponibles, `quick` et `full`. |
| [Préparation de version](../../.github/workflows/release-prepare.yml) | Lancement manuel | Validation SemVer, mise à jour facultative, distribution source, wheel et empreintes SHA-256. |
| [Exécutables Windows](../../.github/workflows/build-exe.yml) | Push sur `main`, étiquette `v*` ou lancement manuel | Construction x64, essais de démarrage, archive ZIP et sommes de contrôle. Une étiquette de version déclenche la publication. |
| [Fusion Jules](../../.github/workflows/jules-auto-merge.yml) | Fin réussie de la CI d’une demande du même dépôt | Active la fusion automatique par regroupement des commits pour les demandes admissibles du propriétaire portant le marqueur Jules. |

## Reproduire les contrôles

Avec l’environnement activé, lancer les vérifications utiles à la modification. Les actions disponibles figurent dans [dev_actions.py](../../scripts/dev_actions.py).

```bash
python scripts/dev_actions.py list
python scripts/dev_actions.py quick
python scripts/dev_actions.py repo-hygiene --staged
python scripts/dev_actions.py repo-hygiene
python scripts/dev_actions.py docs-audit
python scripts/dev_actions.py governance-audit
python scripts/dev_actions.py catalog
python scripts/dev_actions.py security
python scripts/dev_actions.py stress --json-out build/bench.json
python scripts/dev_actions.py full
```

Le hook de commit contrôle la sélection Git. Le hook de push lance les contrôles rapides. Sur un candidat propre et enregistré, `python .autonomy/gatekeeper --clean-room` refait l’installation à partir du verrou et exécute la suite complète. En cas d’échec, lire le premier contrôle en erreur dans le rapport, reproduire le défaut sur le test concerné, corriger la cause et relancer la vérification.

## Ajouter une gamme

Préparer la gamme dans une sortie de travail en précisant sa catégorie. Les préfixes sont `INV`, `MET`, `BAT`, `SEN`, `COM` et `OTH`.

```bash
python scripts/dev_actions.py scaffold-range --manufacturer Acme --range SmartMeter_X1 --category MET --output-root build/catalog
```

Remplacer les exemples par les registres vérifiés dans la documentation constructeur. Consigner le transport, le débit ou le port, la base d’adressage et l’ordre des mots. Vérifier les deux formats avant intégration au catalogue. Conserver une seule copie de chaque source. `refresh-catalog` réécrit également les index de sources et le manifeste. Réserver cette commande à une maintenance autorisée de l’archive. `refresh-wiring` régénère les schémas. Terminer par les contrôles `catalog`, `docs-audit` et `full`.

## Préparer une version

Mettre à jour le [journal des modifications](../../CHANGELOG.md). Simuler le changement avant d’appliquer la nouvelle version aux fichiers `_version.py` et `pyproject.toml`. Les commandes suivantes illustrent une livraison en 0.6.0.

```bash
python scripts/dev_actions.py bump-version 0.6.0 --dry-run
python scripts/dev_actions.py bump-version 0.6.0
python scripts/dev_actions.py release-check --out-dir build/release-dist
```

Examiner les artefacts et leurs empreintes. Après fusion de la demande de version, publier l’étiquette annotée ou signée correspondant au commit validé. Utiliser le [modèle de demande](../../.github/PULL_REQUEST_TEMPLATE.md) et les [formulaires de signalement](../../.github/ISSUE_TEMPLATE/) pour joindre les résultats et les références constructeur. [Dependabot](../../.github/dependabot.yml) propose des mises à jour groupées des dépendances Python et des actions.
