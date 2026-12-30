# Première conversion et commandes utiles

[English](../quickstart.md) · [Formats d’entrée](input-format.md) · [Tags SunPM](tags-reference.md) · [Déploiement](../wiring-guide.md)

## Convertir un exemple local

Depuis la racine du dépôt, avec Python 3.11 ou plus récent et `uv`, installez les dépendances verrouillées. Activez ensuite l’environnement dans le terminal utilisé pour la suite.

```powershell
uv sync --locked --extra web --extra dev --extra build --extra pdf --extra imaging
.\.venv\Scripts\Activate.ps1
deffilegen --version
```

Sous Linux ou macOS, utilisez `source .venv/bin/activate` à la place du script PowerShell. Vous pouvez aussi remplacer `deffilegen` par `python -m DefFileGenerator.main` dans les exemples.

Créez un répertoire de travail distinct de la bibliothèque de production. Les commandes suivantes utilisent le [modèle fourni](../../examples/template.csv).

```sh
mkdir essai
deffilegen run examples/template.csv --manufacturer Lab --model Demo --sunspec off -o essai/demo.csv --diagnostics essai/conversion.json
deffilegen validate essai/demo.csv --diagnostics essai/validation.json
deffilegen audit essai/demo.csv --strict-overlap --json
```

Le CSV doit contenir l’en-tête `Modbus;Inverter;Lab;Demo;;;;;;;`, un entier à l’adresse `30001` et une chaîne à `30030_20`. La longueur de cette chaîne fait partie de l’adresse. Pour obtenir un fichier WebdynSun Classic, lancez ensuite la conversion explicite.

```sh
python -m DefFileGenerator.webdynsun_ini essai/demo.csv essai/demo.ini
```

Ce module écrit le bilan JSON sur la sortie standard. Il refuse les conversions incomplètes et représente les valeurs 64 bits prises en charge par deux variables brutes. Vérifiez le [format de restitution](input-format.md) avant d’exploiter une paire.

## Examiner une extraction avant de la publier

```sh
deffilegen extract examples/template.csv -o essai/registres.csv
deffilegen generate essai/registres.csv --manufacturer Lab --model Demo --sunspec off -o essai/nouveau.csv
deffilegen validate essai/nouveau.csv
```

Pour un manuel réel, remplacez le chemin de l’exemple et choisissez les options selon le document.

| Besoin | Option |
|---|---|
| Limiter la lecture d’un PDF | `--pages "12,14-18"` |
| Sélectionner une feuille Excel | `--sheet "Holding Registers"` |
| Lever une ambiguïté de colonne | `--mapping colonnes.json` |
| Passer d’une numérotation commençant à 1 à une adresse commençant à 0 | `--address-offset -1`, une seule fois |
| Décrire le matériel | `--category Meter`, `Inverter`, `Battery` ou `Sensor` |
| Générer un rapport Markdown | `--report essai/rapport.md` avec `run` ou `generate` |
| Examiner une erreur de validation | `validate --lenient` pour le diagnostic, puis refaire le contrôle strict |

Les commandes `extract`, `generate`, `run` et `validate` acceptent `--diagnostics CHEMIN`. Le JSON contient `success` et une liste `events`. Consultez les champs `code`, `line`, `field` et `message`. Les numéros correspondent aux lignes logiques du traitement. Une ligne PDF peut donc avoir un numéro différent dans le manuel. Utilisez des chemins distincts pour le document, la définition, le rapport et les diagnostics. Choisissez de nouveaux noms à chaque essai ou vérifiez la destination avant d’utiliser `--force` lorsqu’il est disponible.

## Traiter plusieurs documents

```sh
deffilegen batch manuels -o essai/lot --recursive --jobs 4 --strict --sunspec off
deffilegen report essai/lot -o essai/lot.md --json essai/mesures.json
```

Le nombre de travailleurs est compris entre 1 et 32. Évitez de placer les sorties dans l’arborescence à analyser. Deux références qui produisent le même nom de fichier bloquent le traitement. Si une conversion échoue en cours de lot, les sorties réussies restent disponibles. Le code de retour vaut `0` en cas de succès, `1` en cas d’échec d’exécution et `2` pour une erreur de syntaxe des arguments.

## Autres points d’entrée

- `deffilegen web` lance Studio sur `127.0.0.1:8000` par défaut. `deffilegen gui` ouvre l’application de bureau.
- `deffilegen generate --template --template-mode input -o essai/modele.csv` crée un exemple intermédiaire. Utilisez `definition` pour obtenir le format final.
- `deffilegen discover "Sungrow SG110CX" --document carte.csv --no-ocr --sunspec off -o essai/sg.csv --report essai/preuves.md` recherche un profil à partir d’un document local. Une référence non résolue peut bloquer l’export.
- `python scripts/validate_production.py` contrôle les paires du catalogue. `python .autonomy/gatekeeper --clean-room` lance la validation complète sur une révision Git propre avec Python, Git, Node.js et uv.
