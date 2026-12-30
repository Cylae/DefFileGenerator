# Architecture de DefFileGenerator

[English](../architecture.md) · [Développement](development.md) · [Sécurité](security.md) · [Intégration continue](ci-workflows.md)

DefFileGenerator transforme une table de registres Modbus en une définition CSV pour WebdynSunPM. Le convertisseur Classic produit ensuite un fichier INI pour les valeurs prises en charge. La CLI, l’application de bureau et le Studio web partagent les mêmes composants de conversion.

## Du manuel au catalogue

1. Relever le constructeur, le modèle, la révision du matériel et le micrologiciel dans le document local ou dans [l’archive](../../sources/README.md).
2. Extraire les tables, reconnaître les en-têtes et normaliser les lignes. Les modules propres à un constructeur appliquent les conventions de ses équipements. Le parcours [de découverte](discovery-specification.md) possède son propre modèle intermédiaire.
3. Contrôler les adresses, la largeur des valeurs et les coefficients, puis écrire les définitions dans un répertoire de travail. La CLI peut écrire directement à l’emplacement demandé.
4. Comparer les résultats au protocole du modèle. Après revue, publier la paire CSV et INI accompagnée de son historique dans le [catalogue](../../production/README.md).
5. Le Studio lit le catalogue et expose les entrées via `/api/library`. Chaque sélection associe une bibliothèque et un chemin relatif pour distinguer les fichiers homonymes. Le catalogue sert aussi à constituer les lots de livraison.

## Où intervenir

| Responsabilité | Modules |
|---|---|
| Commandes et interfaces | [CLI](../../DefFileGenerator/main.py) (`cli/`, dont [commands_lab.py](../../DefFileGenerator/cli/commands_lab.py) pour `verify-live` et `probe --sunspec`), [bureau](../../DefFileGenerator/gui.py) (`gui_parts/{convert_ui,convert_worker,convert_preview,catalog_browser_tab,scorecard_panel,wiring_preview_dialog,convert_tab,validator_tab,templates_logs_tabs,metadata}.py`), [API](../../web/app.py), `web/routers/{convert,catalog,validation,inspector,lab,system}.py`, [middleware](../../web/middleware.py), [schémas](../../web/schemas.py), `web/services/{documents,lab,library_cache,hooks}.py`, [SunSpec Web](../../web/sunspec.py), `web/frontend/01..08_*.js` (`scripts/build_web_frontend.py`) et [page du Studio](../../web/static/index.html) |
| Lecture des documents | [Extracteur](../../DefFileGenerator/extractor.py) (`extractors/` : PDF, Excel, CSV, XML, JSON, `.md`, `.html`, `.docx`, `.yaml`, SunSpec JSON et OCR enfichable via l’extra optionnel `.[ocr]` / `E_PDF_SCANNED_OCR_REQUIRED`), [Excel](../../DefFileGenerator/excel_modbus_extractor.py), [PDF](../../DefFileGenerator/pdf_parser.py) |
| Types, adresses, IR v3 canonique et compilation multi-cibles | [Générateur](../../DefFileGenerator/def_gen.py) (`core/`), [IR v3 canonique](../../DefFileGenerator/core/ir.py) (façade stable au-dessus de `ir_types.py`, `ir_models.py`, `ir_schema.py`, `ir_parse.py`, `ir_ingest.py`, `ir_webdyn.py`, `ir_adapters.py` ; `SourceFact`, `IRRegister`, `IRModel`, `ir_schema_v3.json`), `core/backends/` (8 cibles d’export : `webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`), [compilateur unifié](../../DefFileGenerator/core/compiler.py) (`DefinitionCompiler`, `QualityScorecard`) et [intelligence protocole](../../DefFileGenerator/core/protocol_intel.py) |
| Sémantique explicable, métrologie et règles par constructeur | [Connaissances](../../DefFileGenerator/knowledge_miner.py), `semantics/` (8 packs métier sous `semantics/packs/`, `TagAttribution` et validation physique dans [métrologie](../../DefFileGenerator/semantics/metrology.py)), [socle constructeur](../../DefFileGenerator/vendors/_base.py), [modules constructeurs](../../DefFileGenerator/vendors/) et `vendors/data/*.json` |
| Requêtes et variables Classic | [Convertisseur INI](../../DefFileGenerator/webdynsun_ini.py) |
| Évaluation des profils et lecture des classeurs PICS | [SunSpec](../../DefFileGenerator/sunspec/) (`sunspec/data/models.json`) |
| Labo Modbus virtuel et sonde terrain en lecture seule | [modbus_sim.py](../../DefFileGenerator/virtual_lab/modbus_sim.py) (façade stable au-dessus de `register_codec.py`, `sim_server.py`, `sim_client.py`, `definition_pollers.py`, `loopback_verify.py`, `sim_self_test.py` ; `VirtualModbusServer` `FC01`–`FC04` et tous types WebdynSunPM), [fault_injection.py](../../DefFileGenerator/virtual_lab/fault_injection.py) (`11` `FaultMode` déterministes) et [live_prober.py](../../DefFileGenerator/virtual_lab/live_prober.py) (façade stable au-dessus de `live_engine.py`, `live_verify.py`, `modbus_transport.py`, `modbus_crc.py`, `live_results.py`, `live_errors.py`, `live_constants.py` ; lecture seule `allow_writes=False` / `E_LIVE_READ_ONLY_VIOLATION`, épinglage de cible, détection `N`/`N+1` + `ABCD`/`CDAB`/`BADC`/`DCBA`, découverte SunSpec `40000`/`40001`/`50000`, extra optionnel `.[rtu]` `pyserial` / `E_RTU_DEPENDENCY_MISSING`) |
| Contrôle, recherche, provenance et synchronisation du catalogue | [Service catalogue canonique](../../DefFileGenerator/catalog_service.py) (`deffilegen catalog` et `/api/catalog/*`), [Règles de production](../../DefFileGenerator/production_governor.py), [consolidation](../../DefFileGenerator/range_consolidator.py) |
| Gouvernance Builder <-> Challenger | [Protocole](../../.autonomy/CHALLENGE_PROTOCOL.md), [registres](../../.autonomy/challenge_ledger.json), [gatekeeper](../../.autonomy/gatekeeper_main.py), [rôles](../../.autonomy/agents/roles.md) et ADR ([0001](../adr/0001-verification.md), [0002](../adr/0002-virtual-modbus-lab-and-fuzz-corpus.md), [0003](../adr/0003-stack-and-toolchain-decision.md), [0004](../adr/0004-v2-modular-clean-architecture.md), [0005](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md), [0006](../adr/0006-sources-corpus-storage.md)) |
| Résolution des chemins et versions | [Arborescence](../../DefFileGenerator/project_layout.py), [registres de versions](../../DefFileGenerator/versioning.py), [instantanés](../../DefFileGenerator/version_manager.py) |

## Provenance et stockage

Chaque manuel a une seule copie dans `sources/<Constructeur>/`. Son empreinte SHA-256 figure dans `sources/MANIFEST.json`. [L’index des sources](../../production/SOURCES.md) permet à plusieurs gammes de partager le même manuel. Conserver cette archive et la bibliothèque réseau en lecture seule pendant les contrôles.

Chaque dossier `production/<Constructeur>/<Gamme>/` regroupe le CSV sous `WebdynSunPM/`, le fichier de même nom de base sous `WebdynSun/` et `VERSIONS.json`. Ce dernier consigne les empreintes et les versions successives. Les gammes `Legacy_*` sont exclues de la publication. La commande `python scripts/generate_definitions_catalog.py --production` reconstruit les index de production après une modification validée.

Les commandes `deffilegen commit`, `history`, `diff` et `restore` gèrent les instantanés locaux dans `definitions_history/`. Le stockage identifie les contenus par empreinte. Choisir `restore --dry-run` avant une restauration. Les exemples réutilisables résident dans `examples/`, les tests dans `tests/` et les planches publiées dans `docs/images/`. Conserver hors Git les rapports de travail, les caches, les schémas générés par gamme et les gros jeux d’essai temporaires.

## Vérification avant diffusion

Exécuter `python scripts/validate_production.py` (`969 / 969` couples CSV/INI sur `166` fabricants) et `deffilegen catalog verify`, ainsi que `python scripts/dev_actions.py governance-audit` et `python scripts/dev_actions.py docs-audit`. Le contrôle porte sur l’encodage, les fins de ligne, les onze colonnes, l’indexation et la cohérence des champs, ainsi que sur les compagnons INI, les versions et le plancher de couverture des branches à `75 %`. Classic regroupe les lectures contiguës jusqu’à 32 unités. Une valeur individuelle peut demander davantage. La requête reste limitée à 125 unités et sa dernière adresse ne peut dépasser 65 535.

Examiner les lignes omises pendant la conversion Classic. Le mode de découpage 64 bits représente une valeur par deux moitiés de 32 bits. Le consommateur doit les recomposer selon le type et l’ordre des mots. Vérifier également l’unité, le facteur et la base d’adressage sur le modèle réel avant diffusion. Les essais de boucle locale vérifient les échanges avec un simulateur.
