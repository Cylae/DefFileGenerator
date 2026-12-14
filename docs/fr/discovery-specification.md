# Découverte de tables Modbus et génération de définitions

[English](../discovery-specification.md) · [Architecture](architecture.md) · [Sécurité](security.md)

La découverte associe un équipement à un document, extrait les registres et produit un CSV WebdynSunPM avec un rapport de provenance. Le point de départ le plus reproductible est un manuel local dont on connaît la révision. Une validation hors ligne ne démontre ni la compatibilité avec tous les micrologiciels ni la réponse d’un équipement réel.

## Utiliser le parcours existant

```bash
deffilegen discover "Huawei SUN2000-100KTL-M1" --document manuel.pdf --no-ocr -o onduleur.csv --report preuves.md
deffilegen validate onduleur.csv
deffilegen audit onduleur.csv --strict-overlap --json
```

Le nom du fichier est donné à titre d’exemple. Utiliser un manuel correspondant à la référence. Avec `--document`, omettre la référence ou saisir `auto` pour tenter une détection dans le document. Sans fichier local, le parcours peut télécharger le premier document classé pour le constructeur. Contrôler sa pertinence avant toute réutilisation.

L’[orchestrateur](../../DefFileGenerator/discovery/orchestrator.py) accepte actuellement la cible `webdyn_sunpm`. La cible `webdyn_classic` est définie dans le modèle mais refusée par ce parcours. Pour créer un compagnon à partir du CSV validé, appeler séparément `python -m DefFileGenerator.webdynsun_ini onduleur.csv onduleur.ini`. Cette commande active le découpage des valeurs 64 bits et refuse une conversion incomplète.

## Responsabilités et limites

| Composant | Entrée, traitement et sortie |
|---|---|
| [IdentityResolver](../../DefFileGenerator/discovery/identity_resolver.py) | Analyse la référence et propose des candidats. Vérifier la révision, le marché, les variantes OEM et le micrologiciel. Une passerelle regroupant des onduleurs peut exposer ses propres adresses. |
| [SourceDiscovery](../../DefFileGenerator/discovery/source_discovery.py) | Classe les liens constructeur répertoriés. L’adaptateur de moteur de recherche externe ne renvoie actuellement aucun candidat. |
| [DocumentFetcher](../../DefFileGenerator/discovery/document_fetcher.py) | Contrôle l’URL, les adresses résolues et chaque redirection, puis collecte les octets, le type de contenu, l’URL finale et l’empreinte SHA-256. |
| [DocumentExtractor](../../DefFileGenerator/discovery/document_extractor.py) | Extrait les tables natives, les en-têtes et les lignes selon le format. La détection d’un moteur OCR installé ne produit actuellement aucune table à partir d’un scan seul. Demander une version avec couche texte en cas d’échec. |
| [RegisterNormalizer](../../DefFileGenerator/discovery/register_normalizer.py) | Convertit les lignes en enregistrements typés et répertorie celles qui restent à résoudre. |
| [SemanticValidator](../../DefFileGenerator/discovery/semantic_validator.py) | Signale les incohérences de la carte, les avertissements et les motifs bloquants. |
| [DefinitionExporter](../../DefFileGenerator/discovery/definition_exporter.py) et [EvidenceReporter](../../DefFileGenerator/discovery/evidence_reporter.py) | Sérialisent la définition retenue et documentent son origine. Conserver le rapport avec la version examinée. |

Le téléchargement accepte HTTP et HTTPS, avec un maximum de 25 Mio, cinq redirections et un délai par défaut de 30 secondes. Privilégier HTTPS. Les adresses locales, privées et de liaison locale sont exclues. La connexion utilise une adresse vérifiée et conserve le nom d’hôte pour TLS. Ne jamais exécuter les macros ou programmes provenant des documents récupérés.

## Modèle intermédiaire et décisions métier

Les [schémas Pydantic](../../DefFileGenerator/discovery/models.py) séparent l’identité de l’équipement, la description des registres et la provenance. `CanonicalEquipmentModel` associe constructeur, modèle, révisions, versions de micrologiciel, transport, catégorie, registres et lignes non résolues. `CanonicalRegisterRecord` porte l’adresse, la largeur, l’espace, les fonctions, le type, l’ordre des mots, les coefficients, l’unité, l’action, les sentinelles et les découpages de bits. `ProvenanceRecord` peut préciser le document, la page, la table, la feuille, les cellules, le texte et la confiance de l’extraction.

- **Base d’adressage.** `0x1000` vaut 4096. Ne soustraire 30001 ou 40001 que si le manuel confirme cette notation. Lorsque le registre numéroté 1 correspond à l’adresse de protocole 0, appliquer le décalage une seule fois.
- **Espace de registres.** FC01 lit les bobines, FC02 les entrées discrètes, FC03 les registres de maintien et FC04 les registres d’entrée. Confirmer séparément les droits et fonctions d’écriture, par exemple FC06 et FC16. Un numéro identique dans deux espaces distincts ne suffit pas à conclure à un chevauchement.
- **Ordre et largeur.** Distinguer signe, taille et représentation flottante. Une valeur de 32 bits occupe deux mots et une valeur de 64 bits en occupe quatre. Distinguer inversion des mots et inversion des octets. Vérifier que la dernière adresse reste au plus égale à 65 535.
- **Échelle.** Appliquer la relation `valeur = brut × CoefA + CoefB`. Un gain diviseur de 100 correspond à `CoefA = 0.01`. Pour SunSpec, conserver la référence au registre d’échelle dynamique si l’exposant varie.
- **Reconnaissance visuelle.** Contrôler les confusions entre zéro et la lettre O, entre un et les lettres I ou l, les signes négatifs perdus, les préfixes hexadécimaux et les adresses fusionnées avec un libellé. Vérifier chaque correction dans le document.

## Interpréter le résultat

| État du modèle | Décision |
|---|---|
| `VALIDATED_OFFLINE` | Examiner la définition générée et les preuves avant publication. |
| `REVIEW_REQUIRED` | Résoudre les lignes ou propriétés incertaines. |
| `AMBIGUOUS_MODEL` | Identifier la variante exacte. |
| `SOURCE_CONFLICT` | Comparer les versions du protocole et vérifier leur domaine d’application. |
| `NOT_FOUND` | Affiner la référence ou fournir un manuel. |
| `BLOCKED_ACCESS` | Utiliser une source autorisée ou une copie locale. |
| `FAILED_EXTRACTION` | Vérifier le format et la présence de tables lisibles. |
| `FAILED_VALIDATION` | Corriger les incohérences ou sélectionner un profil pris en charge. |

## Évolutions proposées pour la phase B

Les critères suivants relèvent de la spécification cible. Les seuils de confiance proposés sont de 90 % pour l’identité, 85 % pour la source et l’extraction, 90 % pour la base d’adressage, 95 % pour les fonctions, 90 % pour le type et l’ordre des octets, 85 % pour l’échelle et l’unité. Pour les tags, la proposition distingue 70 % à titre indicatif et 100 % pour la conformité structurelle. Chaque seuil doit être atteint indépendamment.

La comptabilité cible répartit toutes les lignes extraites entre les lignes incluses, réservées, fusionnées en champs de bits et non résolues. L’état supplémentaire `CANCELLED` permettrait de distinguer une interruption d’un échec de validation. Les trois niveaux de cache envisagés couvrent l’archive vérifiée, les réponses HTTP et les résultats d’extraction indexés par empreinte et versions des outils. Toute assistance linguistique éventuelle resterait limitée aux intitulés et unités dont la source est vérifiable.

L’ordre de réalisation proposé commence par l’identité et les accès, puis l’extraction, la normalisation, la validation et enfin les interfaces de recherche. Les décisions ouvertes portent sur le fournisseur de recherche, le déploiement de l’OCR et l’attribution des tags incertains. Les essais doivent couvrir les modèles ambigus, les passerelles, les redirections, les documents trop volumineux, les scans, les feuilles multiples, les conversions de base et les collisions. Exécuter les régressions disponibles avec `python -m pytest tests/test_discovery_unit.py tests/test_discovery_pipeline_integration.py tests/test_cli_discovery.py tests/test_web_discovery.py`.
