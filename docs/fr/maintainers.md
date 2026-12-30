# Runbook mainteneur

[English](../maintainers.md) · [Architecture](architecture.md) · [Checklist de publication](releasing.md) · [Contribution](../../CONTRIBUTING.fr.md)

Ce runbook s’adresse au mainteneur actuel et à toute personne qui doit garder le dépôt utilisable si ce mainteneur est indisponible. Il ne décrit que des chemins et commandes présents sur `main`.

## Architecture

Commencer par [docs/fr/architecture.md](architecture.md) (anglais : [docs/architecture.md](../architecture.md)).

| Zone | Emplacement |
|---|---|
| CLI, GUI, extracteurs, fabricants, SunSpec, découverte, laboratoire virtuel | `DefFileGenerator/` |
| Web Studio FastAPI | `web/` |
| Catalogue CSV/INI certifié | `production/<Fabricant>/<Gamme>/` |
| Archive sources SHA-256 | `sources/<Fabricant>/` et `sources/MANIFEST.json` |
| Couples Gill/IMT complémentaires | `catalog/` |
| Décisions | `docs/adr/` |

La reprise à froid du travail autonome est dans [`.autonomy/RESUME.md`](../../.autonomy/RESUME.md) et [`.autonomy/state.json`](../../.autonomy/state.json).

## Ajouter une définition d’équipement

Les définitions doivent provenir de documents Modbus ou SunSpec officiels. Si le document manque, est incomplet ou protégé, enregistrer le skip dans `.autonomy/state.json` → `vendor_watch` et s’arrêter.

1. Chercher dans le catalogue : `python -m DefFileGenerator.main catalog search --query <mot-clé>`.
2. Archiver la source une seule fois sous `sources/<Fabricant>/`, puis lancer `python scripts/dev_actions.py refresh-catalog`.
3. Préparer une gamme vide si besoin :
   ```bash
   python scripts/dev_actions.py scaffold-range --manufacturer Acme --range SmartMeter_X1 --category MET --source-url "https://vendor.example/modbus-manual.pdf"
   ```
4. Générer via DefFileGenerator (`deffilegen run` / `deffilegen compile`, ou le moteur sous `DefFileGenerator/vendors/`). Ne pas inventer de registres à la main.
5. Écrire le couple sous `production/<Fabricant>/<Gamme>/WebdynSunPM/` (`.csv`) et `WebdynSun/` (`.ini`).
6. Rafraîchir index et schémas : `python scripts/dev_actions.py refresh-catalog` et `python scripts/dev_actions.py refresh-wiring`.
7. Valider : `python scripts/validate_production.py`, `python -m DefFileGenerator.main catalog verify --json`, `python scripts/dev_actions.py catalog`.

Les moteurs fabricants sont dans `DefFileGenerator/vendors/` et partagent `DefFileGenerator/vendors/_base.py`. Les grandes tables vont dans `DefFileGenerator/vendors/data/*.json`. Tout nouveau module runtime doit être inscrit dans `DefFileGenerator.spec`.

## Ajouter un backend d’export

Les backends IR v3 sont dans `DefFileGenerator/core/backends/`. Le registre est `BackendRegistry` (`DefFileGenerator/core/backends/base.py`). `BackendRegistry.default()` charge huit backends : `webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`.

1. Implémenter `ExportBackend` (`name`, `aliases`, `export`).
2. L’exporter depuis `DefFileGenerator/core/backends/__init__.py` et l’instancier dans `BackendRegistry.default()`.
3. Ajouter des tests sous `tests/`.
4. Inscrire le module dans `DefFileGenerator.spec` si l’exécutable Windows ou la wheel doit l’importer.
5. Documenter la cible dans l’architecture et l’ADR-0005 seulement une fois le code présent.

## Régénérer et valider les définitions

| Tâche | Commande |
|---|---|
| Rejouer les couples CSV/INI publiés | `python scripts/rebuild_definitions.py` puis `python scripts/audit_rebuild.py` |
| Vérifier les compagnons Classic | `python -m DefFileGenerator.main catalog regenerate-ini --check` |
| Audit 5 piliers | `python scripts/validate_production.py` |
| Intégrité catalogue | `python scripts/dev_actions.py catalog` |
| Auto-test Modbus virtuel | `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test` |

`production/` est le catalogue de publication. Les tests écrivent dans des répertoires temporaires.

## Données et secrets

| Nature | Emplacement | Notes |
|---|---|---|
| Définitions certifiées | `production/` | Suivi Git. Index : `production/CATALOG.json`, `production/README.md`. |
| Manuels sources | `sources/` | Une copie par document. Empreintes dans `sources/MANIFEST.json`. |
| Bibliothèque partagée | `\\WDN-FILES.WEBDYN.COM` | Lecture seule. |
| Historique local optionnel | `definitions_history/` | Ignoré par Git. |
| Verrou de paquets | `uv.lock` | Suivi Git. |
| Identifiants CI | `GITHUB_TOKEN` GitHub Actions | Aucun secret Actions du dépôt n’est référencé par les workflows de `main`. |
| Secrets applicatifs | Aucun dans l’arbre | Ne pas committer de jetons, mots de passe ou dumps de site. |

## Reprise si le mainteneur est indisponible

Le dépôt a un seul propriétaire GitHub (`Cylae`) et aucun miroir configuré. Une autre personne a besoin de :

1. **Source de vérité** : cloner `https://github.com/Cylae/DefFileGenerator.git` (ou un fork). Branche par défaut : `main`.
2. **Binaires étiquetés** : GitHub Releases, à commencer par [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0).
3. **Reconstruction depuis les sources** : [CONTRIBUTING.fr.md](../../CONTRIBUTING.fr.md), puis [docs/fr/releasing.md](releasing.md).
4. **Sauvegarde recommandée** (action du propriétaire, non automatisée aujourd’hui dans ce dépôt) :
   - miroir Git planifié (`git clone --mirror` ou `git push --mirror`) vers un second remote contrôlé par le propriétaire ;
   - conservation des archives GitHub Release de chaque étiquette `v*` ;
   - export de `uv.lock`, `sources/MANIFEST.json` et `production/CATALOG.json` à chaque version ;
   - activation du signalement privé des vulnérabilités GitHub s’il ne l’est pas déjà.

En cas de perte d’accès GitHub, le dernier clone de `main`, l’étiquette `v0.5.0` et le ZIP de release suffisent pour reconstruire la CLI et régénérer les compagnons à partir des CSV de `production/`.

## Contacts de continuité

- Propriété du code : [`.github/CODEOWNERS`](../../.github/CODEOWNERS)
- Signalements de sécurité : [SECURITY.md](../../SECURITY.md)
- Entrée contribution : [CONTRIBUTING.fr.md](../../CONTRIBUTING.fr.md)
- Priorités (brouillon) : [ROADMAP.md](../../ROADMAP.md)
