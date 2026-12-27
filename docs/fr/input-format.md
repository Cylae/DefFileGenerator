# Formats d’entrée et correspondance des colonnes

[English](../input-format.md) · [Première conversion](quickstart.md) · [Dictionnaire des tags](tags-reference.md)

## Préparer la table

Le générateur accepte les tableaux PDF, les classeurs Excel `.xlsx`, `.xls`, `.xlsm`, `.xltx` et `.xltm`, les textes délimités CSV, TSV ou TXT, ainsi que les documents XML et JSON. Pour un premier essai, préférez une table avec une seule ligne d’en-tête et une ligne par variable.

```csv
Address,Name,RegisterType,Type,Factor,Offset,Unit,Action,Tag
0,Tension,FC03,U16,0.1,0,V,4,U_AC
1,Puissance,FC03,I32,1,0,W,4,P_AC
3,Fréquence,FC03,F32,1,0,Hz,4,FREQ
```

Le champ de puissance occupe deux mots. La fréquence commence donc à 3. Conservez l’adresse zéro, les facteurs nuls et le signe des mesures. Indiquez explicitement le droit d’accès de chaque variable.

## Identifier les colonnes

L’[extracteur](../../DefFileGenerator/extractor.py) exploite les en-têtes rencontrés en début de table. Il applique les correspondances explicites, recherche les noms et synonymes, puis tente des correspondances partielles et approximatives. Il peut aussi reconnaître des lettres espacées ou inversées dans un PDF. Contrôlez les colonnes retenues avec `extract` avant de traiter une série de modèles.

| Champ cible | Signification et exemples |
|---|---|
| `Address` | Adresse, par exemple `Modbus Address`, `Adresse` ou `Addr` |
| `Name` | Libellé de la grandeur, par exemple `Description` ou `Signal Name` |
| `Type` | Encodage de la donnée, par exemple `Data Type` ou `Format` |
| `RegisterType` | Espace Modbus, par exemple `Holding Register` ou `FC04` |
| `Tag` | Identifiant stable de supervision |
| `Factor`, `Gain`, `ScaleFactor`, `Offset` | Multiplicateur, diviseur, exposant décimal et décalage physique |
| `Unit`, `Action` | Unité après conversion et mode d’exploitation |
| `StartBit`, `Length` | Premier bit et largeur du champ, ou longueur d’une chaîne |

Pour imposer la correspondance, enregistrez par exemple cet objet dans `colonnes.json`. Chaque clé est un champ cible et chaque valeur reprend le titre exact de la colonne source.

```json
{
  "Address": "Vendor_Reg_Num",
  "Name": "Signal_Description",
  "Type": "Format_Code",
  "Unit": "Engineering_Unit",
  "Action": "Access_Right"
}
```

```sh
deffilegen extract manuel.xlsx --mapping colonnes.json -o registres.csv --diagnostics extraction.json
```

Pour une table JSON, une liste d’objets peut fournir directement les champs `Address`, `Name` et `Type`. Les sections `input_registers` et `holding_registers` permettent de distinguer les espaces de lecture. En cas de doublons d’en-tête, renommez les colonnes dans une copie de travail.

## Adresses, types et ordre des octets

Une adresse décimale ou hexadécimale désigne le premier mot. Par exemple, `0x9C41` vaut `40001`. Pour une plage telle que `100-101`, le type détermine la largeur effective à partir du début de plage. Vérifiez dans le manuel si la numérotation commence à zéro ou à un et si elle contient un préfixe de fonction. L’option `--address-offset` applique uniquement une translation numérique. Elle conserve les suffixes des adresses composées.

| Code normalisé | Occupation |
|---|---|
| `U8`, `I8` | Un octet, sélectionné par `100_0` ou `100_1` |
| `U16`, `I16` | Un mot, entier non signé ou signé |
| `U32`, `I32`, `F32`, `IP` | Deux mots. Les variantes `FLOAT`, `float32` et `IEEE754` correspondent à `F32` |
| `MAC` | Trois mots |
| `U64`, `I64`, `F64` | Quatre mots |
| `IPV6` | Huit mots |
| `STRING`, `STR20`, `RAW` | Longueur en octets arrondie au nombre supérieur de mots. `RAW` exige une longueur positive paire |
| `BITS` | Champ compris dans un seul mot de 16 bits |

Les suffixes `_W`, `_B` et `_WB` indiquent respectivement une inversion des mots, des octets dans chaque mot ou des deux. Une chaîne de 20 octets à l’adresse 30030 devient `30030_20`. Pour `RAW`, une colonne de quantité en registres indique des mots, tandis que `Length` indique des octets.

Le dernier mot doit rester inférieur ou égal à 65535. Un `U64` peut commencer à 65532 au maximum. Pour `BITS`, la forme est `adresse_premierBit_longueur`. Le premier bit va de 0 à 15, la longueur est positive et la somme ne dépasse pas 16. Les champs `100_0_4` et `100_4_4` sont distincts. Le champ `100_2_4` chevaucherait les deux. Les mêmes adresses dans deux espaces FC03 et FC04 sont indépendantes.

Avec `--address-convention modicon5` ou `modicon6`, la CLI et l’interface web lisent les références numériques en décimal, y compris les zéros initiaux. Un code fonction explicite ou un en-tête de section prime sur le préfixe. Le générateur calcule l’adresse à base zéro, puis applique `--address-offset` une seule fois. Avec `modicon5` et un décalage de `2`, `00012` donne FC01 à l’adresse `13` et `30001` donne FC04 à l’adresse `2`.

## Conversion physique

Le calcul suit `valeur = brut × CoefA + CoefB`, avec `CoefA = Factor × 10^ScaleFactor` et `CoefB = Offset`. En l’absence de facteur explicite, un gain de 10 donne un multiplicateur de 0,1. Un facteur explicite égal à zéro reste prioritaire. Pour un brut de 2305, un facteur de 0,1 et un décalage nul, la valeur attendue est 230,5 V. Employez le point décimal dans les fichiers. Les coefficients non finis et les diviseurs nuls ne permettent pas une conversion fiable.

## Fichiers de sortie

Le CSV WebdynSunPM de production utilise UTF-8 sans BOM, des fins de ligne CRLF et onze champs séparés par des points-virgules. La première ligne identifie l’équipement. Les lignes suivantes contiennent les variables sans ligne supplémentaire de titres.

```text
Modbus;Meter;Lab;Demo;;;;;;;
1;3;0;U16;;Tension;U_AC;0.100000;0.000000;V;4
```

L’ordre est `Index;Info1;Info2;Info3;Info4;Name;Tag;CoefA;CoefB;Unit;Action`. L’index commence à 1. `Info1` vaut 1 pour les bobines, 2 pour les entrées discrètes, 3 pour les registres de maintien et 4 pour les registres d’entrée. `Info2` porte l’adresse, `Info3` le type et `Info4` est réservé. Le code d’action de télémétrie est 4.

Le générateur omet les lignes de réserve telles que `Reserved 12`, même si l’extraction les a désactivées. Un signal nommé avec une action `0` reste désactivé.

Par défaut, la compilation Classic conserve les deux moitiés de chaque mesure 64 bits. Si le format ne permet pas de représenter une disposition, la conversion signale une erreur. Le laboratoire web vérifie le même découpage lorsque le contrôle INI est activé.

Le fichier INI Classic sépare les requêtes à dix champs et les variables à douze champs. Le [convertisseur](../../DefFileGenerator/webdynsun_ini.py) propose un mode explicite `split_64bit=True` pour exposer les deux moitiés de 32 bits en lecture. La seconde paire de mots commence deux adresses après la première. Conservez les métadonnées et utilisez `read_split_metadata` puis `reassemble_split_value` pour respecter le signe, le type et les permutations. Deux moitiés brutes représentent une seule mesure physique. Le mode historique peut omettre des types non représentables. Comparez les variables attendues aux sorties avant déploiement.
