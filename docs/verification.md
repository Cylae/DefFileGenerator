# Verification · Vérification

[Documentation](index.md) · [Catalog audit / Audit du catalogue](catalog-audit.md)

## English

Use a full checkout, Python 3.12, Git, uv and Node 22 or later. Run the following commands at the repository root. The first installs the locked development dependencies. The second runs the fast checks. The final command requires a clean commit, package registry access and free space for a temporary environment.

```sh
uv sync --locked --extra web --extra dev --extra build --extra pdf --extra imaging
uv run --no-sync python .autonomy/gatekeeper --quick
uv run --no-sync python .autonomy/gatekeeper --clean-room
```

The cold check syncs `pdf` + `imaging` extras (vendor PDF maps need `pdfplumber`; the wiring wheel probe needs Pillow), builds and installs a wheel outside the checkout, runs CLI conversion and validation, checks documentation, validates the catalog and runs the full source suite with branch coverage. The security CI job stays on `.[dev,web]` without Pillow. The laboratory uses loopback TCP and synthetic registers. The browser check needs Chrome, Chromium or Edge. It checks static assets alone if no browser is available. Tests that require unavailable private documents can remain skipped.

For a conversion, use `deffilegen run` with `--diagnostics events.json`. Inspect the success flag and row events, including offsets, exclusions and generated fields. Use a separate JSON destination. Batch conversion accepts 1–32 workers and rejects ambiguous output names before dispatch.

## Français

Utilisez une copie complète, Python 3.12, Git, uv et Node 22 ou plus récent. Lancez les trois commandes ci-dessus depuis la racine. Elles installent les dépendances verrouillées, exécutent les contrôles rapides puis recréent un environnement temporaire. La dernière exige un commit propre, de l’espace disque et un accès au registre des paquets.

Le contrôle à froid installe le paquet hors du dépôt, convertit et valide un exemple, vérifie les liens et le catalogue puis lance la suite complète avec couverture des branches. Le laboratoire Modbus TCP utilise la boucle locale et des registres synthétiques. Le test du navigateur utilise Chrome, Chromium ou Edge si disponible. Sinon il vérifie uniquement les ressources statiques. Les tests qui dépendent de documents privés absents peuvent rester ignorés.

Ajoutez `--diagnostics events.json` à `deffilegen run` pour examiner le résultat, les décalages, les exclusions et les champs générés. Réservez un chemin distinct au rapport. La conversion par lots accepte de 1 à 32 traitements simultanés et rejette les noms de destination ambigus avant le lancement.

## Evidence · Résultats

| File / Fichier | English | Français |
|---|---|---|
| `.autonomy/last_report.json` | Latest cold run | Dernier contrôle à froid |
| `.autonomy/logs/` | Local output and fast reports | Journaux locaux et rapports rapides |
| `.autonomy/backlog.json` | Dependencies and retries | Dépendances et tentatives |
| `.autonomy/DONE.json` | Successful candidate only. Check the commit. | Candidat validé uniquement. Contrôlez le commit. |
