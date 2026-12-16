# DefFileGenerator pour WebdynSunPM et WebdynSun Classic

[English](README.md) · [Documentation bilingue](docs/index.md) · [Audit du catalogue](docs/catalog-audit.md)

DefFileGenerator extrait les registres Modbus des documents constructeur et génère des définitions pour les passerelles Webdyn. Le catalogue contient 648 couples CSV et INI répartis entre 148 fabricants. Commencez par chercher la référence exacte dans le [catalogue](production/README.md) ou via `deffilegen catalog search`. Vérifiez la variante, le micrologiciel et le décalage d’adresse avant de retenir un modèle générique.

## Première conversion

Depuis la racine du dépôt, avec Python 3.11 ou plus récent et uv, exécutez les commandes suivantes. Elles utilisent le document de démonstration et écrivent dans le répertoire courant.

```sh
uv sync --locked --extra web --extra dev --extra build
uv run --no-sync deffilegen run tests/fixtures/chint_dtsu666_sample.json --manufacturer CHINT --model DTSU666 --category Meter -o meter.csv --diagnostics events.json
uv run --no-sync deffilegen validate meter.csv
uv run --no-sync deffilegen web --host 127.0.0.1 --port 8000
```

Ouvrez [Studio](http://127.0.0.1:8000) pour charger un document, vérifier l’aperçu et télécharger le CSV. Arrêtez le serveur avec Ctrl+C. Pour l’application de bureau, utilisez `uv run --no-sync deffilegen gui`.

Le fichier JSON contient le résultat de la commande et les événements par ligne. Examinez les lignes ignorées et les coefficients, même si le résultat est valide. Conservez une copie des sorties avant de demander leur remplacement avec `--force`. Un échec renvoie 1 et une erreur de syntaxe renvoie 2.

## Choisir la sortie

- **WebdynSunPM** utilise un CSV à onze champs séparés par des points-virgules, en UTF-8 sans BOM et avec des fins de ligne CRLF. Évitez de le réenregistrer dans un tableur.
- **WebdynSun Classic** utilise deux tables INI. Le format historique omet certains types. Consultez [les écarts par modèle](docs/catalog-audit.md) avant de comparer les compteurs d’énergie.
- **SunSpec** requiert des modèles confirmés. Utilisez `--sunspec off` pour limiter la conversion à la table propriétaire.

## Organisation

Les documents d’origine sont dans `sources/`. Les définitions publiées et leurs historiques sont dans `production/<fabricant>/<gamme>/`. Les sorties de travail restent dans `generated_definitions/` ou un dossier temporaire. Le code de conversion est dans `DefFileGenerator/`, le serveur dans `web/`, les routines dans `scripts/` et les tests dans `tests/`.

Pour contribuer, lisez le [guide de développement](docs/fr/development.md), la [procédure de vérification](docs/verification.md) et le [protocole Builder <-> Challenger](.autonomy/CHALLENGE_PROTOCOL.md) (`python scripts/dev_actions.py governance-audit`). Le laboratoire utilise des données synthétiques et la boucle locale.
