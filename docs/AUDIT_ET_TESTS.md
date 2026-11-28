# Audit de conformité, tests de robustesse et limites

Trois parties : (1) conformité aux bonnes pratiques VBA, (2) tests exécutés et leurs résultats,
(3) ce qui n'a **pas** pu être vérifié, (4) ce qu'il reste à faire dans Excel.

> **Deux réserves à lire d'abord.**
> 1. Le **PDF de bonnes pratiques de l'enseignant n'a pas été transmis** (ni les notes de cours).
>    L'audit ci-dessous suit la liste de points du cahier des charges, qui en reprend le contenu.
>    À relire en regard du PDF.
> 2. Le poste de restructuration **n'avait pas Excel**. Aucun test n'a été exécuté dans Excel et
>    aucune macro n'a été enregistrée. Les macros ont été exécutées par **LibreOffice** en mode de
>    compatibilité VBA, et les chiffres recoupés par une **réplique Python** indépendante.

---

## 1. Conformité aux bonnes pratiques

Mesures faites par un script sur les sources (`src/vba`), avant = classeur d'origine.

| Point | Avant | Après | Commentaire |
|---|---|---|---|
| `Option Explicit` | 24 modules sur 30 | **24 sur 24** | Y compris les modules de feuilles et `ThisWorkbook`. |
| Typage des variables | `As Integer` : 97 | **0** | Tout en `Long` / `Double` / `String` / `Date` / `Boolean`. `Variant` réservé aux tableaux lus dans une feuille et aux valeurs de cellule non encore vérifiées. |
| `Select` / `Activate` / `Selection` | 45 | **0** | La macro enregistrée laissée telle quelle a été nettoyée. |
| `ActiveSheet` / `ActiveWorkbook` / `ActiveCell` | 17 | **0** | Tout `Range` / `Cells` est précédé d'une feuille (CodeName ou variable `Worksheet`). |
| Noms d'onglets dans des constantes | 10 | **0** | CodeNames `sh…`. Les seuls noms d'onglets restants sont ceux des **fichiers source fournis** (format externe). |
| `ThisWorkbook` | oui | oui | Pour le dossier du classeur (chemins relatifs). Les CodeNames pointent par nature sur ce classeur. |
| Variables objets et blocs `With` | partiel | oui | `With shMarche … End With` pour chaque écriture mise en forme. |
| Dimensionnement dynamique | partiel (5 ssj, 6 pf, grilles 7 × 5, plages `"S:U"`, `"A1:W1"` en dur) | **oui** | `DerLigne`, `DerColonne`, `Resize`, `UBound` ; listes lues dans les données. |
| Tableaux en mémoire | lecture oui, écriture ligne par ligne | **lecture et écriture en bloc** | 1 lecture par feuille d'entrée, 1 écriture par feuille de résultats. |
| Accès répétés aux cellules | dans la boucle des séances | **hors des boucles de calcul** | Restent cellule par cellule : une ligne de log, les 3 statuts, la lecture des quelques chocs. |
| Gestion des erreurs | 5 gestionnaires différents, certains points d'entrée sans gestionnaire | **1 gestionnaire** (`LancerPipeline`) + 3 nettoyages locaux qui relancent | Voir `DOC_TECHNIQUE.md` §6. |
| `On Error Resume Next` | 9 | **1** | `FichierExiste`, justifié en commentaire, refermé par `On Error GoTo 0`. |
| Restauration d'Excel après erreur | aucun réglage coupé ni restauré | `PrepExcel` / `RemiseExcel` | Écran, événements, calcul, alertes, barre d'état. Appelé aussi en cas d'erreur, avant le message. |
| `ByVal` / `ByRef` | explicite partout | explicite partout (289 paramètres) | `ByRef` = tableaux et valeurs de sortie ; `ByVal` = tout le reste. |
| Portée des variables | 0 variable publique | 0 variable publique | État du moteur en `Private m_…`. |
| Constantes | oui, mais nombres magiques dans le code (`"B:N,P:BF"`, `35`, `14`…) | regroupées dans `modConfig`, colonnes en `Enum` | Restent en clair : quelques largeurs de colonnes et les colonnes du petit bloc récapitulatif. |
| Nommage | préfixes `Mod` / `mod`, suffixe `VBQ` partiel, `j_P_an` | une convention (voir `DOC_TECHNIQUE.md` §2) | |
| Longueur des procédures | max 112 lignes | **max 45 lignes** | 136 procédures, 17 lignes en moyenne. |
| Imbrications | max 5 niveaux | **max 3** | |
| Répétitions | titres de tableaux, formats, gestionnaires dupliqués | briques communes (`EnteteTableau`, `NombreTable`, `Exiger`, pipeline) | |
| Commentaire avant chaque procédure | 21 sur 117 | **toutes** | |
| `Type`, `CreateObject`, `RGB(…)` | 7, 3, 14 | **0, 0, 0** | Choix de simplicité, pas une règle. |

**Techniques du cours volontairement non utilisées**, faute de besoin : `ReDim Preserve` (les
tailles sont connues avant de remplir), `Optional` (aucun paramètre facultatif utile), `Static`.

---

## 2. Tests exécutés

### 2.1 Comment

- **Moteur d'exécution : LibreOffice 24.2** (mode compatibilité VBA), piloté par
  `outils/tests_lo/tests_robustesse.py`. C'est le code VBA du classeur livré qui s'exécute.
- **Référence chiffrée : `outils/audit_moteur.py`**, réécriture indépendante du moteur en Python
  (aucune ligne reprise du VBA, loi normale par `erf`).
- Chaque test part d'une copie neuve du dossier `livrable/`.

LibreOffice n'implémente pas tout le modèle objet d'Excel. La copie de test reçoit **quatre
adaptations**, listées dans `pilote_lo.py` ; le classeur livré n'est pas modifié :

| Adaptation dans la copie de test | Conséquence |
|---|---|
| `vbObjectError` remplacé par sa valeur, `xlOpenXMLWorkbook` défini | Aucune (constantes). |
| `CouleurGainPerte` neutralisée (`FormatConditions` absent) | **Le vert / rouge des scénarios n'est pas testé.** |
| `Workbooks.Add(Template:=…)` remplacé par `Workbooks.Open(…)` | **La création depuis le template n'est pas testée telle quelle.** |
| `DerLigne` / `DerColonne` réécrites (`End(xlUp)` dépend de la vue active dans LibreOffice) | **`End(xlUp)` / `End(xlToLeft)` ne sont pas testés.** |

### 2.2 Résultats

<!-- RESULTATS -->

### 2.3 Correspondance avec les tests demandés

| Test demandé | Tests | Verdict |
|---|---|---|
| Renommer un onglet | T03, T03b, T03c | OK |
| Déplacer une feuille | T04 | OK |
| Ajouter des lignes | T05a (trade), T05b (séance) | OK |
| Supprimer des lignes | T06a à T06d | OK |
| Modifier le nombre d'heures | T07a, T07b, T07c — ici le nombre de **séances** (le sujet n'a pas d'heures) | OK |
| Modifier les données d'entrée | T02, T08a, T08b, T13, T14 | OK |
| Introduire une donnée invalide | T09a à T09j | OK |
| Relancer plusieurs fois | T10 (et chaque test relance la simulation 2 à 6 fois) | OK |
| Changer la feuille active | T11 | OK |
| Provoquer une erreur | T09 (état d'Excel relu après chaque erreur), T12 | OK |

### 2.4 Cohérence financière

- Les trois stratégies, cinq périodes et deux niveaux de coût donnent la **même valeur de book au
  centime** entre le VBA et la réplique Python.
- Contrôle du sujet (somme des lignes = variation de valeur) : 0 jour en écart sur toutes les
  simulations, écart maximal 5 × 10⁻⁹ €.
- Rejouer une sous-période redonne la valeur du book de la simulation complète à la même date
  (T07b) : l'historique est bien reconstitué.
- Somme des matrices par sous-jacent = matrice du book ; P&L nul au point (0 ; 0).
- Delta résiduel nul sur chaque sous-jacent après couverture quotidienne (T01d).

---

## 3. Ce qui n'a pas été vérifié

| Non vérifié | Pourquoi | Risque |
|---|---|---|
| **Ouverture du classeur dans Excel** : chargement du projet VBA écrit sans Excel, compilation | Pas d'Excel. Le projet a été relu sans erreur par trois lecteurs indépendants (olefile, oletools, LibreOffice) | **Le point le plus important à contrôler.** Plan B au §4. |
| Les 5 boutons de la feuille Paramètres | Les macros ont été appelées par leur nom, pas par un clic | Faible : seul le nom de macro a changé dans le fichier. |
| Mise en forme conditionnelle des scénarios | `FormatConditions` absent de LibreOffice | Faible : API standard. |
| `Workbooks.Add(Template:=…)` et format réel `.xlsx` du rapport | Non implémentés par LibreOffice (qui écrit ici un fichier au format Excel 97) | Faible : appels standards. Le **contenu** du rapport est vérifié. |
| `End(xlUp)` / `End(xlToLeft)` | Émulation LibreOffice non fiable | Très faible : idiome Excel le plus courant. |
| Sélecteur de fichier quand un fichier est introuvable | Boîte de dialogue impossible sans écran | Faible. |
| Rendu du graphique de la Synthese, du template, de la Notice à l'impression | Pas d'Excel pour voir | Esthétique uniquement. |
| Temps d'exécution dans Excel | LibreOffice met ~70 s par simulation complète ; Excel devrait être bien plus rapide | À mesurer. |
| Excel Mac, versions anciennes d'Excel | Non testé | — |

---

## 4. À faire dans Excel avant de rendre (15 minutes)

1. **Ouvrir** `livrable/VBQ_Book_Options.xlsm`, activer les macros. *Alt+F11* →
   *Débogage → Compiler VBAProject* : aucune erreur attendue. Vérifier dans l'explorateur de projets
   que les feuilles s'appellent `shParam (Parametres)`, `shMarche (Marche)`…
2. **Tout exécuter.** Attendu avec les paramètres livrés : 224 séances importées (10 valeurs
   reportées), 184 trades (0 écart de prix), 125 séances simulées, **book final 178 357,39 €**,
   0 jour en écart, rapport `Rapport_Book_20260630.xlsx`.
3. **Ouvrir le rapport** : six onglets, pas de macro, vert / rouge dans Scenarios, graphique empilé
   dans Synthese.
4. **Macro `LancerTests`** (*Alt+F8*) : « Tests OK ».
5. Rejouer deux ou trois tests du §2 à la main (renommer un onglet, mettre du texte dans un spot).
6. Ajuster l'apparence du template et de la Notice si besoin, puis **enregistrer** le classeur avec
   ses résultats.

**Plan B si Excel refuse le projet VBA à l'ouverture** (message de réparation) : laisser Excel
réparer, enregistrer en `.xlsm`, puis dans l'éditeur VBA importer les 14 fichiers `src/vba/mod*.bas`
(*Fichier → Importer un fichier*) et renommer les feuilles dans la fenêtre Propriétés (`(Name)`) :
`shNotice`, `shParam`, `shMarche`, `shTrades`, `shJournal`, `shAttrib`, `shPosition`,
`shScenarios`, `shLogs`. Réaffecter les 5 boutons aux macros `Btn…`.

---

## 5. Limites connues et points non résolus

- **Financières** — voir le rapport §5 : book couvert en delta seulement, volatilité plate, pas de
  dividendes, quantités de couverture fractionnaires, coût proportionnel sans minimum.
- **Choix discutables, assumés** — valeur manquante reportée de la veille ; écart d'exécution dans
  le résiduel ; échéance sans cotation réglée à la séance suivante ; stratégie hebdomadaire qui ne
  couvre pas le dernier jour du fichier s'il n'est pas un vendredi.
- **Techniques** — recherches par boucle (quelques centaines de trades) ; la feuille Logs grossit ;
  les titres de colonnes des fichiers source sont supposés stables ; un paramètre dont on supprime
  la plage nommée donne l'erreur Excel brute (1004), tracée mais peu parlante.
- **Template** — créé par script faute d'Excel et d'original : fonctionnel, sobre, à personnaliser.
- **Sources `src/vba`** — à réexporter depuis VBE après toute modification faite dans Excel.
