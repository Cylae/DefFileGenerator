# Développer et vérifier une modification

[English](../development.md) · [Architecture](architecture.md) · [Intégration continue](ci-workflows.md) · [Sécurité](security.md)

## Installer les dépendances

Depuis la racine du dépôt, utiliser Python 3.11 ou supérieur, Git, uv et Node.js. Node.js 22 ou supérieur permet d’exécuter le client des tests de navigateur. Pour reproduire les versions du fichier `uv.lock`, exécuter les commandes suivantes.

```bash
uv sync --locked --extra dev --extra web --extra build --extra pdf --extra imaging
uv run --frozen python -m DefFileGenerator.main --version
git config core.hooksPath .githooks
```

Le groupe `build` apporte PyInstaller pour les exécutables Windows. Les extras `pdf` et `imaging` couvrent `pdfplumber` (cartes constructeurs PDF) et Pillow (illustrations de câblage) ; le job sécurité CI reste sur `.[dev,web]` sans Pillow. Activer ensuite le répertoire virtuel avec `source .venv/bin/activate` sous Linux ou macOS, ou `.\.venv\Scripts\Activate.ps1` dans PowerShell. Pour une installation modifiable avec pip, créer d’abord l’environnement avec `python -m venv .venv`, l’activer puis lancer `python -m pip install -e ".[dev,web,build,pdf,imaging]"`. Cette dernière méthode résout les versions selon les contraintes du projet.

## Copie de travail légère

Pour une intervention limitée au code, Git peut récupérer le contenu des fichiers à la demande. Les commandes suivantes créent une nouvelle copie.

```bash
git clone --filter=blob:none --sparse --single-branch https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator
git sparse-checkout set DefFileGenerator web docs examples scripts tests .agent .autonomy .github .githooks
```

Ajouter un constructeur avec `git sparse-checkout add sources/FoxESS`. Exécuter `git sparse-checkout disable` avant la suite complète, les contrôles du catalogue ou l’audit des fichiers suivis. Ils requièrent l’inventaire intégral de `production/` et de `sources/`.

## Classement par gamme

Modifier les [règles de classement](../../DefFileGenerator/vendors/data/range_consolidator.json) dans une copie du dépôt. Dans chaque liste, la première règle qui correspond détermine la gamme. Placer les modèles précis avant les familles plus larges. Pour FoxESS, le moteur compare le nom de fichier complet en majuscules, sans extension. Pour la plupart des autres fabricants, il retire aussi le préfixe et le fabricant.

- Chaque règle sous forme d’objet indique une gamme de destination (`range`) et au moins une condition. Utiliser des listes non vides pour `exact`, `any_of` et `all_of`, et des chaînes pour `startswith`, `endswith` et `regex`. Les entrées de `generic_range_rules` sont des paires `[sous-chaîne, gamme]`.
- Une seule condition satisfaite suffit. Pour exiger tous les termes d’une liste **et** au moins un terme d’une autre, associer uniquement `all_of` et `all_any_of`.
- Chaque destination doit être un nom de dossier simple. Inscrire dans `protected_intentional_ranges` les gammes qui doivent rester distinctes malgré des registres identiques.

Le module vérifie le JSON à l’import et le conserve en mémoire. Relancer Python après chaque modification. La première commande doit afficher `H3` sans déplacer de fichiers. La seconde lance les tests de régression, y compris la génération dans des dossiers temporaires.

```bash
python -c "from DefFileGenerator.range_consolidator import canonical_range; print(canonical_range('FoxESS', 'INV_FoxESS_H3.csv'))"
python -m pytest -q tests/test_vendor_declarative_parity.py -k consolidator
```

## Contrôles locaux

| Objectif | Commande depuis l’environnement activé |
|---|---|
| Vérifier rapidement une modification | `python .autonomy/gatekeeper --quick` |
| Détecter les erreurs et vérifier le format | `ruff check .` puis `ruff format --check .` |
| Appliquer le format aux fichiers modifiés | `ruff format chemin/du/fichier.py` |
| Vérifier les types | `mypy DefFileGenerator web` |
| Analyser le code avec Bandit | `bandit -r DefFileGenerator web scripts -ll` |
| Tester la logique métier | `python -m pytest -p no:cacheprovider tests/test_def_gen.py tests/test_webdynsun_ini.py` |
| Mesurer la couverture avec les branches | `python -m pytest --cov=DefFileGenerator --cov=web --cov-fail-under=75` |
| Contrôler les références de la documentation | `python scripts/dev_actions.py docs-audit` |
| Vérifier les fichiers sélectionnés pour le commit | `python scripts/dev_actions.py repo-hygiene --staged` |
| Construire les distributions | `uv build` |

Si le répertoire temporaire système est indisponible, réserver un dossier jetable à `pytest --basetemp=work/pytest-temp`. **Pytest efface le contenu de ce dossier avant de l’utiliser.**

## Tests et livraison

Reproduire chaque défaut dans la suite du domaine concerné. Générer les classeurs, PDF et gros fichiers dans `tmp_path`. Les tests unitaires doivent être déterministes et indépendants du réseau. Les tests d’intégration couvrent l’extraction, la correspondance des colonnes, les unités, les chevauchements, l’écriture atomique et la conservation du dernier fichier valide en cas d’erreur.

```bash
python -m pytest tests/test_manual_corpus.py tests/test_virtual_modbus.py tests/test_live_web.py
python scripts/dev_actions.py stress --json-out build/bench.json
python scripts/dev_actions.py full
```

Le laboratoire utilise des adresses de boucle locale et des fichiers temporaires. Le navigateur sans interface graphique intervient si un navigateur compatible est disponible. Les essais utilisant des manuels externes dépendent de leur disponibilité. Pour rechercher du code potentiellement inutilisé, installer séparément Vulture et lancer `vulture DefFileGenerator web build_exe.py generate_webdyn_def.py --min-confidence 80`. Vérifier les appels dynamiques avant toute suppression.

Une fois le candidat enregistré dans Git et la copie de travail propre, lancer `python .autonomy/gatekeeper --clean-room`. Prévoir un accès au dépôt de paquets pour l’installation à froid. Le contrôle construit une distribution source puis une wheel et exerce la commande installée hors de l’arborescence. Cela révèle notamment les modules de compatibilité `generate_webdyn_def` et `doc_to_webdyn` ou ressources du Studio éventuellement absents du paquet. Consulter `.autonomy/last_report.json` et le journal indiqué. Comparer le commit enregistré au candidat testé.

## Règles de contribution

Limiter chaque proposition à un objectif vérifiable. Préserver les options CLI, `GeneratorConfig`, `generate_webdyn_definition` et les formats de fichiers existants. Pour les grandes tables, privilégier les itérateurs et maintenir leur fichier ouvert pendant toute la lecture. Écarter les caches, environnements, journaux et produits de compilation des commits. Documenter les changements destinés aux utilisateurs en français et en anglais.
