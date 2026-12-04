# Changelog — RAI RSDE Générateur IANESCO

Toutes les modifications notables sont documentées ici.
Format : `MAJEUR.MINEUR.PATCH` — voir [Semantic Versioning](https://semver.org/lang/fr/).

---

## [4.2.14] — 2026-12-04

### Améliorations (sandre_etape1_gui.py — étape 1 fichier à plat)
- **Rapport de couverture DAI hyper-détaillé** : lorsqu'un fichier DAI XML (COM_LABO)
  est fourni, le générateur produit maintenant un fichier
  `_couverture_dai.xlsx` listant **toutes les analyses demandées** dans la DAI avec
  leur statut `OK` / `ABSENT` dans le fichier à plat final.
  Chaque ligne du rapport contient :
  - `PM` — point de mesure (3=ENTREE, 4=SORTIE)
  - `Station` — libellé ENTREE/SORTIE
  - `CdStation` — code station SANDRE depuis la DAI
  - `CdParametre` — code SANDRE du paramètre
  - `CdFraction` — code SANDRE de la fraction analysée (extrait de `<CdFractionAnalysee>`,
    champ OBLIGATOIRE dans la DAI COM_LABO v1.1)
  - `Statut` — `OK` (vert) si présent dans le fichier à plat, `ABSENT` (rouge) sinon
  Les lignes `ABSENT` apparaissent en premier (tri par statut), pour identification
  immédiate des manques.
- **Vérification inverse enrichie** : pour les DAI XML, la vérification se fait
  désormais par triplet `(PM, CdParametre, CdFraction)` au lieu de paire `(PM, CdParametre)`,
  ce qui détecte aussi les analyses présentes mais avec une fraction incorrecte.
  Pour les DAI Excel (sans fraction), la vérification par `(PM, CdParametre)` est conservée.
- Parseur `_dai_from_xml` enrichi : extrait en plus `CdFractionAnalysee` et
  `CdStationPrelevement` depuis chaque `<Analyse>` de la DAI.

---

## [4.2.13] — 2026-12-04

### Améliorations (sandre_etape1_gui.py — étape 1 fichier à plat)
- **Vérification de couverture DAI** : lorsqu'un fichier DAI est fourni, le générateur
  vérifie maintenant dans les deux sens :
  1. _(existant)_ Exclure les analyses non demandées par la DAI (catégorie "Filtre DAI").
  2. _(nouveau)_ Signaler les paramètres demandés par la DAI qui sont **absents** du
     fichier à plat final — quelle qu'en soit la cause (méthode inconnue, doublon écarté,
     paramètre absent de l'extraction Builder, etc.).
  Ces paramètres manquants apparaissent dans `_a_verifier` sous la catégorie
  **"DAI non couverte"** avec le code SANDRE concerné et le point de mesure si applicable.
  Un message de synthèse est également affiché dans le journal de génération :
  - `"DAI non couverte : N paramètre(s) absent(s) du fichier à plat"` si des manques existent
  - `"DAI entièrement couverte : tous les paramètres sont présents"` si tout est OK

---

## [4.2.12] — 2026-12-03

### Corrections (sandre_etape1_gui.py — étape 1 fichier à plat)
- **Analyses sans CdMethode exclues du fichier à plat** : lorsqu'un code méthode labo
  n'a pas de correspondance dans `Methodes.xlsx` (ou est vide/NA), `CdMethode` reste vide.
  Or `CdMethode` est un champ obligatoire XSD — l'inclure produisait une analyse sans
  `<MethodeAna>` dans le XML, entraînant une erreur XSD par analyse concernée.
  Correction : ces analyses sont désormais **exclues du fichier à plat** (et du XML),
  exactement comme les doublons. Elles restent tracées dans le rapport `_a_verifier`
  (catégorie "Methode") avec le message "analyse exclue du fichier à plat".
  - Dossier affecté : D24-11-1783 Loudun (114 analyses sans correspondance méthode
    → 110 erreurs XSD après déduction des doublons et filtre DAI).
  - Solution de fond recommandée : compléter `Methodes.xlsx` avec les codes SANDRE
    correspondant aux codes méthode labo non reconnus.

---

## [4.2.11] — 2026-12-03

### Corrections (sandre_etape1_gui.py — étape 1 fichier à plat)
- **Annulation correctif AccreAna v4.2.10** : le code `0` (INCONNU) appliqué en v4.2.10
  pour `Cofrac_analyse = "Faux"` s'est révélé aggraver les erreurs du parseur SANDRE
  (336 erreurs au lieu de 110). Restauration du code `2` (NON ACCRÉDITÉ, nomenclature
  SANDRE 299) qui était la valeur d'origine et est sémantiquement correct.
  Les 110 erreurs originales sont en cours d'investigation — elles ne proviennent pas
  de la valeur AccreAna.

---

## [4.2.10] — 2026-12-03

### Corrections (sandre_etape1_gui.py — étape 1 fichier à plat)
- **AccreAna / AccrePrlvt invalide pour analyses non-COFRAC** : lorsque `Cofrac_analyse`
  valait `"Faux"` dans le Builder, le générateur produisait le code `2` pour `AccreAna`
  et `AccrePrlvt`. Or `2` n'est pas une valeur valide dans le XSD FCT_ASSAIN v4 — cela
  rendait le fichier XML **NON CONFORME** (110 erreurs sur le parseur SANDRE) pour toute
  campagne comportant des analyses non-accrédités COFRAC.
  Correction : `Cofrac_analyse = "Faux"` → code `0` (non renseigné / sans accréditation).
  - Dossier affecté : D24-11-1783 Loudun (127 analyses avec AccreAna=2).
  - Dossiers avec toutes analyses COFRAC (`AccreAna=1`) : non affectés.

---

## [4.2.9] — 2026-12-03

### Corrections (xlsx_to_sandre_xml.py — étape 2 XML)
- **HeurePrlvt et DureePrlvt vides** : lorsque ces champs ne sont pas renseignés dans
  le fichier à plat, les balises étaient absentes du XML SANDRE. Ajout de valeurs par
  défaut : `HeurePrlvt = 10:00:00`, `DureePrlvt = 23:00:00`.

---

## [4.2.8] — 2026-12-01

### Corrections (xlsx_to_sandre_xml.py — étape 2 XML)
- **Décalage de colonnes dans la conversion XML** : depuis v4.2.7, le fichier à plat
  possède `ID_Echantillon` en première colonne. `xlsx_to_sandre_xml.py` lisait les
  colonnes par index fixe ; l'ajout de cette colonne décalait toutes les valeurs d'un
  rang (SIRET lisait ID_Echantillon, Nom_Emetteur lisait SIRET, etc.), produisant un XML
  entièrement corrompu (Frac=4, CdParametre=14:30:00, etc.).
  - `COLUMNS` : `"ID_Echantillon"` ajouté en première position.
  - `read_rows` : détection d'en-tête rendue robuste — cherche `SIRET_Emetteur` dans
    n'importe quelle colonne (pas seulement colonne A) et construit un index
    `nom → colonne` depuis les en-têtes réels du classeur. Fonctionne avec l'ancien et
    le nouveau format de fichier à plat.

---

## [4.2.7] — 2026-12-01

### Améliorations
- **Colonne « ID Echantillon » dans le fichier à plat** : première colonne du classeur
  de résultats (groupe "SOURCE", fond gris), affiche l'ID_ECHANT du Builder pour
  chaque ligne. Permet de vérifier quel échantillon a été utilisé pour chaque analyse
  et de détecter les lignes issues d'un ancien échantillon annulé.

---

## [4.2.6] — 2026-12-01

### Améliorations
- **Doublon : conservation de l'échantillon le plus récent** : en cas de lignes dupliquées
  (même point/date/paramètre/fraction), le générateur conserve désormais la ligne dont
  `ID_ECHANT` a le suffixe numérique le plus élevé (convention « annule et remplace »),
  au lieu de garder systématiquement la première occurrence.
  Exemple : E24-50512 (remplaçant) est conservé, E24-26640 (annulé) est écarté.
  Le message de doublon précise maintenant quel échantillon a été conservé.
- **Colonne « ID Echantillon » dans le rapport _a_verifier** : chaque ligne du rapport
  inclut désormais l'identifiant de l'échantillon source (`ID_ECHANT` du Builder),
  ce qui permet de vérifier et de tracer l'origine de chaque anomalie.

---

## [4.2.5] — 2026-12-01

### Corrections
- **Fraction ER_FILTRAT non reconnue** : correction du mapping `CODE_Produit → CdFractionAnalysee`.
  L'ancienne logique passait par un label texte intermédiaire
  (`"Phase aqueuse de l'eau (filtrée...)"`) dont l'apostrophe Unicode (U+2019) ne correspondait pas
  à l'apostrophe droite (U+0027) présente dans `Fractions.xlsx`, renvoyant `""` pour ER_FILTRAT.
  Remplacé par un dictionnaire direct `CODE_PRODUIT_TO_FRACTION_CODE` :
  ER → 23, ER_FILTRAT → 3, ER_MES → 156, ER_MOYEN_24H → 23, ER_ICPE → 23.
  Élimine les 51 alertes "Fraction non reconnue pour CODE_Produit=ER_FILTRAT" observées
  sur la campagne D24-03-1085 (Châtellerault Hiver 2).

---

## [4.2.4] — 2026-12-01

### Améliorations
- **Filtre DAI XML** : le champ "Filtre DAI" accepte désormais les fichiers **XML COM_LABO**
  (format SANDRE — fichiers DAI tels que transmis par l'EDV), en plus du format Excel de secours.
  - Parseur XML : extrait les `(CdLocalPrelevement, CdParametre)` de chaque `<Prelevement>`.
    CdLocalPrelevement=3 → ENTREE (PM=3), CdLocalPrelevement=4 → SORTIE (PM=4).
  - Le filtre opère désormais sur `NumeroPointMesure` × `CdParametre` :
    un paramètre absent de la DAI pour ce point de mesure est exclu même s'il existe pour l'autre.
  - Format Excel conservé en fallback (auto-détection par extension `.xml` / `.xlsx`).
  - Boîte de dialogue "Parcourir" propose les deux formats : `*.xml *.xlsx`.

---

## [4.2.3] — 2026-12-01

### Nouveautés
- **Filtre DAI** : nouvelle entrée "Filtre DAI (optionnel)" dans l'interface.
  Permet de charger un fichier Excel listant les paramètres SANDRE autorisés
  (et optionnellement les ouvrages concernés), afin de n'exporter dans le fichier
  à plat que les analyses effectivement demandées par la DAI du client.
  Format attendu : feuille "DAI" (ou première feuille) avec colonnes :
    - `CdParametre`           : code SANDRE du paramètre (obligatoire)
    - `CdOuvrageDepollution`  : code ouvrage (optionnel, vide = tous ouvrages)
  Les lignes exclues sont tracées dans le rapport _a_verifier (catégorie "Filtre DAI").
  Sans fichier DAI : comportement inchangé, tous les paramètres sont exportés.

---

## [4.2.2] — 2026-11-30

### Corrections (Parametres.xlsx)
- **Parametres.xlsx** : suppression du doublon parasite ligne 995.
  - `NP2EO_CAS_20427-84-3_156609-10-8` apparaissait deux fois : ligne 161 → SANDRE **6369**
    (correct) et ligne 995 → SANDRE **2875** (erroné, code d'un autre composé).
  - Le générateur remontait la ligne 995 (CAS renseigné), produisant CP=2875 au lieu de 6369.
  - Après correction : seule la ligne 161 subsiste → le générateur produit désormais CP=6369.
  - _Note_ : nécessite un re-run du générateur pour obtenir un XML correct avec 6369.

---

## [4.2.1] — 2026-11-30

### Corrections (XML manuel D24-01-1493 EDV, retour v2)
- **Parametres.xlsx** : vérification effectuée — aucune modification requise.
  - `4-NONYLPHENOLS_CAS_84852-15-3` → SANDRE 1958 (4-nonylphénol, correct).
  - `NP2EO_CAS_20427-84-3_156609-10-8` → SANDRE 6369 (NP2OE, déjà correct).
- **XML D24-01-1493 `_4.xml`** (version finale à soumettre à l'EDV) :
  1. `DateDebutReference` corrigé : `2024-01-30` → `2024-01-29`.
  2. Ajout param **1748** (heptachlore exo-époxyde) Frac=3 (phase dissoute) en ENTREE :
     Rs=0.02 µg/L (< LQ 0.01), Acc=2, méthode 1326.
  3. Ajout param **6369** (NP2OE / NP2EO) Frac=156, 3 et 23 en ENTREE, et Frac=156 en SORTIE.
     Valeurs issues du Builder (`NP2EO_CAS_20427-84-3_156609-10-8`) :
     - Frac=156 ENTREE : Rs=0.43 µg/L, détecté (Rem=1), Acc=1, Inc=38 %.
     - Frac=3 ENTREE : Rs=0.05 µg/L (< LQ=0.05), non-détecté (Rem=10), Acc=1.
     - Frac=23 ENTREE : Rs=705 µg/kg (Unit=162), détecté (Rem=1), Acc=0 (non COFRAC).
     - Frac=156 SORTIE : Rs=0.05 µg/L (< LQ=0.05), non-détecté (Rem=10), Acc=1.
  - _Note_ : le Builder possède `NP2EO_CAS_20427-84-3_156609-10-8` → 6369, mais cette
    entrée était absente lors de la génération initiale du XML (Builder incomplet à l'époque).
    Pour les futures campagnes, vérifier que le Builder contient bien ce code avant génération.

---

## [4.2.0] — 2026-10-23

### Nouveautés
- **DateDepot (colonne AC)** : nouvelle colonne Builder `DateDepot` (format `30/01/2024 14:30`)
  utilisée en priorité pour `DateReceptionEchantillon`, `HeureReceptionEchantillon`,
  `DateAnalyse` et `HeureAnalyse` — résout les problèmes de chronologie (réception
  avant prélèvement) et les 2 jours d'écart entre date prélèvement et date analyse.
- `HeureAnalyse` désormais renseignée (était toujours vide).
- Fallback conservé : si `DateDepot` absent → `Date_rcpt`/`heure_rcpt` puis convention 11h00.

---

## [4.1.1] — 2026-10-23

### Corrections (build)
- Recompilation avec le bon point d'entrée `rsde_app.py` (icône goutte d'eau,
  customtkinter, support xlsm — la compilation précédente utilisait
  `sandre_etape1_gui.py` par erreur).
- Ajout de `SANDRE_RSDE_App.spec`, `rsde_app.py`, `xlsx_to_sandre_xml.py`,
  `ianesco_rsde.ico` dans le repo git.

---

## [4.1.0] — 2026-10-23

### Corrections
- **A4.81 auto** : si le résultat < LQ et CdRemAnalyse = 1, correction automatique
  en code 10 (valeur < seuil, non certifiée) pour éviter le rejet SANDRE.
- **NumeroPointMesure** : valeurs par défaut corrigées — entrée = 3 (A3),
  sortie = 4 (A4) ; les valeurs 1/2 étaient incompatibles avec Neptune V4.8.x.

### Divers
- Ajout de `__version__` dans le source (`sandre_etape1_gui.py`).
- Correction manuelle du XML D24-01-1493 (EDV Châtellerault, campagne 2024-01-30) :
  NumeroPointMesure, HeureReceptionEchantillon (chronologie ENTREE), 2 × CdRemAnalyse.
- Documentation `Guide_Utilisateur_RSDE_IANESCOV4.docx` mise à jour :
  noms de fichiers référentiels, mapping complet Tetraed Builder → SANDRE.

---

## [4.0.0] — avant 2026-10-23

Version initiale mise en production (IANESCO V4).
Fonctionnalités : génération XML FCT_ASSAIN RSDE v4 depuis extraction Tetraed Builder,
gestion profils station, tables de correspondance Parametres/Methodes/Fractions/LQ.
