# Dictionnaire des tags WebdynSunPM

[English](../tags-reference.md) · [Formats](input-format.md) · [Commandes](quickstart.md)

Le septième champ du CSV est le `Tag`. La supervision l’utilise pour reconnaître une grandeur même si le constructeur change le texte de la colonne `Name`. Dans cet exemple, `P_AC` identifie la puissance active totale.

```text
1;3;40071;I32;;Puissance active;P_AC;1.000000;0.000000;W;4
```

Le choix dépend de l’unité, du sens de transfert, du caractère instantané ou cumulé et du périmètre de mesure. Attribuez une seule fois les totaux `P_AC`, `Q_AC`, `S_AC`, `P_DC`, `FREQ`, `PF`, `E_TOT` et `E_DAY`. Réservez également `MODEL` et `SERIAL` à l’identité principale. Un suffixe numérique distingue les voies réelles.

## Onduleurs et compteurs

| Tags | Signification |
|---|---|
| `MANUFACTURER`, `MODEL`, `SERIAL`, `UNIT_ID` | Fabricant, modèle, numéro de série et identifiant Modbus |
| `P_RATED`, `Q_RATED` | Puissances nominales active et réactive |
| `P_AC`, `Q_AC`, `S_AC` | Puissances active, réactive et apparente. Par phase, utiliser par exemple `P_AC_1`, `P_AC_2`, `P_AC_3` |
| `PF`, `FREQ` | Facteur de puissance et fréquence du réseau. Les valeurs par phase peuvent porter les suffixes `_1` à `_3` |
| `I_AC`, `I_AC_1` à `I_AC_3` | Intensité globale et par phase |
| `U_AC_1` à `U_AC_3` | Tension simple entre phase et neutre |
| `U_AC_L1L2`, `U_AC_L2L3`, `U_AC_L3L1` | Tension composée entre phases |
| `U_LE_AC_1` à `U_LE_AC_3`, `U_NE` | Tension phase-terre et neutre-terre |
| `E_DAY`, `E_TOT` | Énergie du jour et cumul total en Wh ou kWh selon la définition |
| `E_EXP`, `E_IMP` | Énergie active exportée et importée. Vérifier la convention du compteur |
| `ES`, `ES_EXP`, `ES_IMP` | Énergie apparente totale, exportée et importée |
| `EQ`, `EQ_EXP`, `EQ_IMP` | Énergie réactive totale, exportée et importée |
| `U_DC`, `I_DC`, `P_DC` | Tension, courant et puissance du bus continu |
| `U_DC_MPPT_1`, `I_DC_MPPT_1`, `P_DC_MPPT_1` | Grandeurs du premier tracker. Adapter le numéro au canal |
| `U_DC_STRING_1`, `I_DC_STRING_1` | Tension et courant de la première chaîne photovoltaïque |
| `U_DC_NE`, `U_DC_PE` | Tensions des pôles négatif et positif par rapport à la terre |

Une lecture en kW ne peut pas représenter `E_TOT`. Un code indiquant le mode d’excitation ne permet pas de renseigner la valeur de `PF`. Quand le libellé est ambigu, consultez la table constructeur avant d’accepter la suggestion du logiciel.

## États et consignes

- `STATE`, `STATE_1`, `ALARM_1` et `FAULT_CODE` identifient les états et diagnostics. L’action 9 représente notamment les alarmes. `TEMP_INT`, `R_ISO` et `TOT` couvrent température interne, résistance d’isolement et durée de fonctionnement.
- `CMD_ON`, `CMD_OFF` et `CMD_COMMIT` désignent respectivement la marche, l’arrêt et la validation de paramètres.
- `CMD_P_AC_SET_PERCENT` et `CMD_P_AC_SET_ABS` distinguent une consigne relative d’une consigne absolue. Les limitations correspondantes utilisent `CMD_P_AC_LIM_PERCENT` et `CMD_P_AC_LIM_ABS`. `CMD_P_ENA`, `CMD_RAMP_TIME_S` et `CMD_REVERT_TIME_S` décrivent l’activation et les temporisations.
- `CMD_Q_PERCENT`, `CMD_Q_ENA`, `CMD_PF` et `CMD_PF_ENA` concernent la puissance réactive et le facteur de puissance.

Dans le catalogue, une commande `CMD_*` possède une action d’écriture `1` ou une action désactivée `0`. L’action `4` correspond à la télémétrie. Un nom de tag ne prouve pas qu’un registre est accessible en écriture. Vérifiez le protocole et la révision du matériel.

## Capteurs, stockage et supervision

| Famille | Tags et interprétation |
|---|---|
| Rayonnement | `POA` dans le plan des modules et `GHI` sur plan horizontal, en W/m² |
| Température | `TEMP_AMB` pour l’air ambiant et `TEMP_CELL` pour le module, en °C |
| Météo | `WIND_SPEED` en m/s, `WIND_BEARING` en degrés, `HUMIDITY` en %, `PRESSURE` en hPa et `RAIN` en mm |
| Batteries | `SOC` pour la charge, `SOH` pour l’état de santé, `TEMP` pour la température et `U_DC` pour la tension du rack |
| Passerelles | `P_AC`, `E_DAY`, `E_TOT` et `PF` peuvent représenter les agrégats du site |
| Afficheurs | `AVOIDED_CO2`, `AVOIDED_CO2_DAY`, `SELF_CONSUMPTION_RATIO` et `LOAD_P_AC` pour les émissions évitées, l’autoconsommation et la charge |

## Migrer des définitions anciennes

| Ancien libellé | Tag cible |
|---|---|
| `RealPower`, `ActivePowSumkW`, `Pac-Tag` | `P_AC` |
| `ReactivePower`, `ReactivePowSumkW` | `Q_AC` |
| `EnergyTotal`, `Eac-Tag` | `E_TOT` |
| `EnergyDay`, `EacDay-Tag` | `E_DAY` |
| `NominalPower`, `GridFrequency`, `CosPhi` | `P_RATED`, `FREQ`, `PF` respectivement |
| `DisplayModel`, `DisplaySerialNumber`, `ManufacturerStr` | `MODEL`, `SERIAL`, `MANUFACTURER` |
| `SlaveAddress`, `cmdPwrPercent`, `OutPFSet` | `UNIT_ID`, `CMD_P_AC_SET_PERCENT`, `CMD_PF` |

Travaillez sur une copie et comparez la sortie enrichie avant d’intégrer une modification. Sans `-o`, la commande `tag` modifie le fichier d’entrée.

```sh
deffilegen tag essai/demo.csv --category Inverter -o essai/enrichi.csv
deffilegen audit essai/enrichi.csv --strict-overlap --json
deffilegen audit essai/enrichi.csv --fix -o essai/corrige.csv
deffilegen validate essai/corrige.csv
```

En Python, [knowledge_miner.py](../../DefFileGenerator/knowledge_miner.py) expose `normalize_tag_to_sunpm` pour les anciens tags, `infer_sunpm_tag` pour les suggestions et `audit_definition_file` pour contrôler un fichier. L’option `strict_overlap=True` transforme les collisions d’adresses en erreurs.
