===============================================================================
FOXESS - CATALOGUE EPURE MULTI-GAMMES WEBDYN SUNPM / WEBDYN SUN (ZERO DOUBLON)
===============================================================================
Ce dossier regroupe l'ensemble des 9 definitions officielles consolidees pour
couvrir toutes les gammes d'onduleurs, compteurs, capteurs et batteries FoxESS
sans aucun fichier en double.

1. ARCHITECTURE CONSOLIDEE (9 DOSSIERS · 9 CSV · 9 INI) :
-------------------------------------------------------------------------------
1. H1_G1_AC1/WebdynSunPM/INV_FoxESS_H1_G1_AC1_Generic.csv (149 reg.)
   -> Gammes : H1-G1, H1-LAN, AC1, AIO-H1, H1-US (EU + US split-phase)
2. H1_G2_P1/WebdynSunPM/INV_FoxESS_H1_G2_P1_Generic.csv (59 reg.)
   -> Gammes : H1-G2, AC1-G2, P1-E
3. H3/WebdynSunPM/INV_FoxESS_H3_Generic.csv (58 reg.)
   -> Gammes : H3 Standard, AC3, AIO-H3
4. P3_H3_Smart_Common/WebdynSunPM/INV_FoxESS_P3_H3_Smart_Common_Generic.csv (154 reg.)
   -> Gammes : P3 (P3-5.0..15.0-SH), H3 Smart, EVO, KH (KH7..KH10.5)
5. P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv (1 280 reg.)
   -> Gammes : P3 Pro & H3 Pro Tout-en-Un (V1.05.05.00 complet : Onduleur 24 MPPT + Meter1/2 + CT1/2 + BMS1/2 + kWh + Load)
6. R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv (757 reg.)
   -> Gammes : R75, R100, R110 (SunSpec 701 + 65000 Strings 1..32, sans lignes 'reserve')
7. R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv (87 reg.)
   -> Gammes : R-Series, V/VL, H3 Plus, G-MAX Plus (SunSpec V1.07 / V1.08)
8. Battery_HV_ECS_EP_Mira/WebdynSunPM/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv (62 reg.)
   -> Gammes : ECS, EP5/EP11, Energy Cube, Mira, Mini-Qube MQ2200
9. G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv (1 705 reg.)
   -> Gammes : G-MAX 215 kWh C&I BESS (EMS, PCS, BMS, HVAC, securite incendie)

2. CONFORMITE WEBDYN :
-------------------------------------------------------------------------------
- Format : 11 colonnes separees par des points-virgules (;), encodage UTF-8 sans BOM, CRLF.
- Colonne 5 (ScaleFactor) : strictement vide.
- Chaque dossier contient egalement WebdynSun/*.ini (requetes <= 32 mots) et VERSIONS.json.
