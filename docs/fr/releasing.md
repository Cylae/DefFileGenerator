# Checklist de publication

[English](../releasing.md) · [Intégration continue](ci-workflows.md) · [Journal](../../CHANGELOG.md) · [Contribution](../../CONTRIBUTING.fr.md)

DefFileGenerator suit [Semantic Versioning](https://semver.org/) et [Keep a Changelog](https://keepachangelog.com/en/1.1.0/). La version actuelle du paquet est `0.5.0`. L’étiquette Git et la GitHub Release correspondantes sont [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0).

Les exécutables Windows sont déjà automatisés : [`.github/workflows/build-exe.yml`](../../.github/workflows/build-exe.yml) construit `deffilegen.exe`, `DefFileGenerator-GUI.exe`, une archive ZIP et `SHA256SUMS.txt`. Le push d’une étiquette `vX.Y.Z` publie ces artefacts si l’étiquette correspond à `DefFileGenerator/_version.py`.

Les changements de version et les contrôles d’empaquetage passent par [`release-prepare.yml`](../../.github/workflows/release-prepare.yml) et `python scripts/dev_actions.py bump-version` / `release-check`.

## Checklist

1. Vérifier que `main` est vert (CI, intégrité du catalogue, workflow de sécurité).
2. Déplacer les notes terminées de `## [Unreleased]` dans [`CHANGELOG.md`](../../CHANGELOG.md) vers `## [X.Y.Z] - YYYY-MM-DD`.
3. Aligner la version :
   ```bash
   python scripts/dev_actions.py bump-version X.Y.Z --dry-run
   python scripts/dev_actions.py bump-version X.Y.Z
   ```
   Cela met à jour `DefFileGenerator/_version.py` et `pyproject.toml`. Autre voie : **Actions → Release Candidate & Version Bump**.
4. Lancer les contrôles d’empaquetage :
   ```bash
   python scripts/dev_actions.py release-check --out-dir build/release-dist
   python scripts/validate_production.py
   python .autonomy/gatekeeper --clean-room
   ```
5. Ouvrir une demande de version, attendre les contrôles requis, fusionner dans `main`. Pas de force-push sur `main`.
6. Créer et pousser l’étiquette annotée `vX.Y.Z` sur le commit fusionné. `build-exe.yml` construit alors les binaires Windows et publie la GitHub Release.
7. Télécharger les artefacts, vérifier `SHA256SUMS.txt`, confirmer que `deffilegen.exe --version` affiche `X.Y.Z`.
8. Conserver les archives de la GitHub Release : elles sont la copie hors dépôt des binaires Windows de cette version.

Ne pas réétiqueter une version déjà publiée. Publier une nouvelle version corrective.
