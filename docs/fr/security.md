# Sécurité et intégrité des fichiers

[English](../security.md) · [Architecture](architecture.md) · [Développement](development.md) · [Intégration continue](ci-workflows.md)

Traiter comme non fiables les manuels, les classeurs, les métadonnées fournies par les utilisateurs et les fichiers issus de propositions externes. Utiliser un répertoire de sortie distinct des sources, puis contrôler le résultat avant publication.

## Documents et champs CSV

Le [générateur](../../DefFileGenerator/def_gen.py) protège les champs textuels susceptibles d’être interprétés comme des formules par un tableur. Il détecte notamment les préfixes `=`, `+`, `-`, `@`, `|` et `%`, leurs variantes Unicode et les caractères invisibles placés avant le préfixe. L’apostrophe protectrice reste visible pour les lecteurs CSV. Les nombres signés valides tels que `-10` conservent leur valeur. La commande `extract` applique également cette protection au CSV intermédiaire.

[L’extracteur](../../DefFileGenerator/extractor.py) utilise defusedxml pour bloquer les déclarations DTD et les entités XML. Il contrôle la taille décompressée des classeurs avant leur chargement. Une erreur de décodage, un classeur illisible ou une lecture PDF interrompue doit conduire à examiner la source avant toute nouvelle conversion.

| Entrée | Limite à prendre en compte |
|---|---|
| Document local traité par l’extracteur général | 128 Mio, avec un plafond de 10 000 pages PDF |
| Classeur compressé | 128 Mio après décompression au total et 64 Mio par membre |
| Feuille Excel | 2 000 000 de cellules prises en compte, avec contrôle préalable des plages fusionnées |
| Envoi au Studio | 10 Mio par fichier, lecture par blocs de 1 Mio |
| Formulaire multipart | 1 fichier (20 max en lot), quarante champs (60 en lot) et 64 Kio supplémentaires pour l’enveloppe |
| Conversion web | 65 536 registres au maximum |
| Revalidation JSON dans le Studio | 32 Mio pour le corps de la requête |
| Labo Modbus virtuel (`POST /api/lab/simulate`) | 4 simulations concurrentes max, délai max 15 s, `repeat <= 20` |

## Écritures et contrôles Modbus

Le générateur écrit dans un fichier temporaire voisin de la destination. Il vide les tampons, appelle `fsync`, applique la validation demandée puis remplace la destination avec `os.replace`. Une interruption brutale peut laisser un fichier temporaire. Contrôler le résultat booléen de `run_generator` et de `write_output_csv` même si la destination existe déjà. Elle peut encore contenir la version précédente.

Pour les appels directs, `GeneratorConfig.strict_validation=True` active la validation stricte, `False` sélectionne la validation tolérante et `None` conserve le comportement historique de bas niveau. Une conversion avec validation échoue si aucun registre utilisable ne subsiste. Les contrôles d’identité des chemins tiennent compte des liens physiques et symboliques.

Une tranche `BITS` utilise la notation `adresse_premierBit_longueur`. Le premier bit vaut au moins zéro, la longueur vaut au moins un et leur somme ne dépasse pas seize. Deux tranches du même mot doivent être disjointes. Un registre 32 bits à l’adresse 100 occupe aussi l’adresse 101 dans le même espace Modbus. La recherche d’un intervalle est logarithmique, mais l’insertion dans une liste triée peut coûter un temps linéaire.

## Studio web

Lancer `deffilegen web --host 127.0.0.1 --port 8000` pour un usage local. Pour un accès partagé, prévoir un contrôle d’accès et un transport chiffré en amont. L’[API FastAPI](../../web/app.py) vérifie la longueur annoncée puis les octets effectivement reçus. Une requête trop volumineuse entraîne une réponse HTTP 413. Réduire le document et vérifier les champs transmis avant de réessayer.

Les opérations synchrones de conversion et de validation passent par des fils de travail. L’aperçu et le nombre de registres correspondent au fichier produit. Les noms de fichiers et chemins relatifs doivent rester dans la bibliothèque sélectionnée. Les en-têtes HTTP bloquent notamment l’intégration en cadre et la détection automatique du type de contenu. Les requêtes de modification (`POST`/`PUT`/`DELETE`/`PATCH`) vers `/api/*` présentant une origine étrangère sont refusées (HTTP 403). Conserver les traces techniques du serveur dans un emplacement protégé.

## Automatisation GitHub Actions durcie

Les workflows accordent par défaut un accès en lecture au contenu du dépôt. Les tâches de maintenance et de publication demandent les droits supplémentaires nécessaires. Seules les exécutions sur `main` peuvent ouvrir une demande de maintenance ou de préparation de version. Les publications par étiquette exigent une revue indépendante.

Les tâches vérifient `uv.lock` avant chaque installation en mode éditable. Lancer `python scripts/dev_actions.py security` pour contrôler les permissions, les expressions shell, les dépendances installées et l’hygiène du dépôt.
