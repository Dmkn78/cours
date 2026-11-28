# Audit de conformité, tests de robustesse et limites

Cinq parties : (1) conformité aux bonnes pratiques VBA, (2) tests exécutés et leurs résultats,
(3) ce qui n'a **pas** pu être vérifié, (4) ce qu'il reste à faire dans Excel, (5) limites connues.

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
| Accès répétés aux cellules | dans la boucle des séances | **hors des boucles de calcul** | Restent cellule par cellule : une ligne de log, les 4 statuts, la lecture des quelques chocs. |
| Gestion des erreurs | 5 gestionnaires différents, certains points d'entrée sans gestionnaire | **1 gestionnaire** (`LancerPipeline`) + 3 nettoyages locaux qui relancent | Voir `DOC_TECHNIQUE.md` §6. |
| `On Error Resume Next` | 9 | **1** | `FichierExiste`, justifié en commentaire, refermé par `On Error GoTo 0`. |
| Restauration d'Excel après erreur | aucun réglage coupé ni restauré | `PrepExcel` / `RemiseExcel` | Écran, événements, calcul, alertes, barre d'état. Appelé aussi en cas d'erreur, avant le message. |
| `ByVal` / `ByRef` | explicite partout | explicite partout (403 paramètres) | `ByRef` = tableaux et valeurs de sortie ; `ByVal` = tout le reste. |
| Portée des variables | 0 variable publique | **28 variables `Public`, toutes dans `modBook`** | Choix assumé pour découper le moteur en plusieurs modules : l'état du book (`g_…`) est partagé par eux seuls, remis à zéro par `InitBook`. Partout ailleurs : variables locales, 2 `Private m_…`. |
| Constantes | oui, mais nombres magiques dans le code (`"B:N,P:BF"`, `35`, `14`…) | dans `modConventions`, `modLibelles`, `modErreurs` ; colonnes en `Enum` (`modCol…`, un module par onglet) | Restent en clair : quelques largeurs de colonnes et les colonnes du petit bloc récapitulatif. |
| Nommage | préfixes `Mod` / `mod`, suffixe `VBQ` partiel, `j_P_an` | une convention (voir `DOC_TECHNIQUE.md` §2) | |
| Longueur des procédures | max 112 lignes | **max 40 lignes** | 183 procédures, 11 lignes en moyenne (la plus longue : 40) ; 72 modules, 36 lignes en moyenne, le plus long (`modMoteur`) en fait 116. |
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

**39 tests OK sur 39**, sur le classeur livré (dernière exécution : 15 minutes, LibreOffice 24.2, après le redécoupage en 72 modules et la refonte de la feuille Paramètres).
La colonne *Obtenu* est la sortie brute du banc de test.

| Test | Attendu | Obtenu | Verdict |
|---|---|---|---|
| T01a Tout executer (bouton), periode entiere, Quotidienne : valeur finale = replique Python | 178357.39 EUR, 125 seances, 0 jour en ecart, 606 ajustements | 178357.39 EUR, 125 seances, 0 jour en ecart, 606 ajustements | OK |
| T01b Rapport cree, nomme d'apres la date finale, valeurs seules | Rapport_Book_20260630.xlsx, 6 onglets, 0 formule, 1 graphique, PnL book = valeur finale | Rapport_Book_20260630.xlsx, 6 onglets, 0 formule, 1 graphique, PnL book 178357.39 | OK |
| T01c Synthese : PnL cumule par composante = replique Python | delta -798823, gamma -815967, vega 275516, theta 854274, rho -7136, resid 35072, couv 798823, frais -123526, portage -39876 | -798823, -815967, 275516, 854274, -7136, 35072, 798823, -123526, -39876 | OK |
| T01d Position finale : delta residuel nul par ssj apres couverture quotidienne, total book = valeur finale | 5 lignes de recap, /delta residuel/ < 0.01 EUR, TOTAL BOOK = valeur finale | 5 lignes, max /residuel/ = 0.000000, TOTAL BOOK = 178357.39 | OK |
| T01e Controle des prix d'exec du blotter (tolerance 1e-4) | 184 trades OK, 0 ECART | 184 OK, 0 ECART, ecart max 9.1e-13 | OK |
| T10 Relancer Tout executer une 2e fois : memes resultats, pas de lignes en double, logs conserves | valeur 178357.39, 862 evenements, 125 seances ; 8 lignes de log (2 passages x 4 etapes) | valeur 178357.39, 862 evenements, 125 seances ; 8 lignes de log | OK |
| T15 Tests internes du classeur (modTests.LancerTests : pricer + regles) | Tous les tests passent. | Tous les tests passent. | OK |
| T16 Fonction BS_Prix utilisee comme formule dans une cellule | 3.985574 | 3.985574 | OK |
| T02 Strategie Hebdomadaire (seuil 50000) : valeur finale et nb d'ajustements = replique Python | 269917.47 EUR, 125 ajustements, frais 73408.13, 0 jour en ecart | 269917.47 EUR, 125 ajustements, frais 73408.13, 0 jour en ecart | OK |
| T02 Strategie Bande de delta (seuil 50000) : valeur finale et nb d'ajustements = replique Python | 171954.63 EUR, 452 ajustements, frais 122171.63, 0 jour en ecart | 171954.63 EUR, 452 ajustements, frais 122171.63, 0 jour en ecart | OK |
| T07a Periode raccourcie (02/01 au 30/01/2026) : le nb de seances et les resultats suivent | 21 seances, valeur 18598.46 | 21 seances, valeur 18598.46 | OK |
| T03 Tous les onglets renommes puis Tout executer | memes resultats : 18598.46, 115 evenements | 18598.46, 115 evenements ; onglets = ['Lisez-moi', 'Mes reglages', 'Data marché', 'Blotter du desk', 'Evts', 'PnL explique', 'Stock final', 'Stress', 'Trace'] | OK |
| T04 + T11 Ordre des onglets inverse et feuille active = Journal, puis Tout executer | memes resultats : 18598.46 | 18598.46 ; ordre = ['Trace', 'Stress', 'Stock final']... | OK |
| T03b Le rapport garde les noms d'onglets du sujet meme si ceux du classeur ont change | Synthese, Attribution_PnL, Scenarios, Position_Finale, Journal, Portefeuilles | Synthese, Attribution_PnL, Scenarios, Position_Finale, Journal, Portefeuilles | OK |
| T03c Message d'erreur : il cite le nom ACTUEL de l'onglet renomme | ERREUR ... 'Blotter du desk ligne 6, colonne Quantite : nombre attendu.' | ['ERREUR', 'Simulation', 'Probleme de donnees : Blotter du desk ligne 6, colonne Quantite : nombre attendu.'] | OK |
| T07b Periode 02/03 au 30/04/2026 : les trades d'avant sont rejoues, on retrouve le book du run complet | valeur au 30/04 = -250666.02, PnL de la fenetre = -230860.29, 0 jour en ecart | valeur au 30/04 = -250666.02, PnL de la fenetre = -230860.29, 0 jour en ecart, 42 seances | OK |
| T07c Date de fin apres la derniere seance de marche : on s'arrete a la derniere seance, avec une alerte | 125 seances jusqu'au 30/06/2026 + ALERTE dans les logs | 125 seances, derniere = 30/06/2026, alerte = ['Date de fin apres la derniere seance de marche : simulation arretee au 30/06/2026.'] | OK |
| T05a Ajout d'une ligne dans Trades (T999, copie de T001) : prise en compte sans rien changer d'autre | 116 evenements au moins (1 ouverture de plus), 0 jour en ecart, T999 dans la position finale | 116 evenements, 0 jour en ecart, T999 present = True | OK |
| T06a Suppression de 9 lignes de Trades (T020 a T028) : les resultats se recalculent | moins de 115 evenements, 0 jour en ecart | 106 evenements, 0 jour en ecart | OK |
| T06a' Meme classeur jusqu'au 27/02 : un debouclage restant vise une ouverture supprimee | arret propre avec un message qui nomme le debouclage et l'ouverture manquante (T026) | Probleme de donnees : Trades ligne 31 (T039) : ouverture T026 introuvable. | OK |
| T06b Suppression d'une seance de Marche sans trade (09/01/2026) | 20 seances, 0 jour en ecart (le portage et le theta couvrent 1 jour de plus) | 20 seances, 0 jour en ecart | OK |
| T06c Suppression de la seance du 08/01/2026 alors que des trades sont dates de ce jour | arret propre : '... (T008) : pas de seance de marche le 08/01/2026.' | Probleme de donnees : Trades ligne 9 (T008) : pas de seance de marche le 08/01/2026. | OK |
| T06d Suppression de la seance du 20/02/2026 (jour d'echeance de 11 options, les 2 trades de ce jour retires) | les options sont reglees a la seance suivante, avec une alerte par option ; 0 jour en ecart | 40 seances (au lieu de 41), 0 jour en ecart, 7 alertes, ex : Trades ligne 2 (T001) : echeance du 20/02/2026 sans cotation, reglee le 23/02/2026. | OK |
| T05b Ajout d'une seance au bout de Marche (01/07/2026) et date de fin au 01/07 | derniere seance simulee = 01/07/2026, 0 jour en ecart | derniere = 01/07/2026, 23 seances, 0 jour en ecart | OK |
| T08a Cout de transaction passe de 5 a 10 bp : les frais doublent, la valeur suit la replique | frais 31500.80, valeur 2837.78 | frais 31500.80, valeur 2837.78 | OK |
| T13 Grilles de chocs allongees (+30 % de spot, +15 points de vol) : les matrices s'agrandissent | 6 matrices de 8 lignes x 6 colonnes, PnL nul au point (0 ; 0) | 6 matrices, entete = ['Spot \\ Vol', '-10 pts', '-5 pts', '0 pts', '+5 pts', '+10 pts', '+15 pts'], lignes de la 1re = 8, centre = 0.0 | OK |
| T08b Un spot modifie a la main dans Marche (+5 % sur AIR.PA le 15/01) | valeur finale differente, 0 jour en ecart de controle | valeur 12055.39 (avant 18598.46), 0 jour en ecart | OK |
| T09a Donnee invalide : du texte dans un spot de Marche | ERREUR dans les logs avec 'Marche ligne 110, colonne Spot AIR.PA : nombre attendu', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Probleme de donnees : Marche ligne 110, colonne Spot AIR.PA : nombre attendu. / resultats vides = True / etat = True/True/True/True | OK |
| T09b Donnee invalide : un spot negatif | ERREUR dans les logs avec 'spot et vol de AIR.PA doivent etre > 0', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Probleme de donnees : Marche ligne 110 : spot et vol de AIR.PA doivent etre > 0. / resultats vides = True / etat = True/True/True/True | OK |
| T09c Donnee invalide : type d'option 'Kall' dans Trades | ERREUR dans les logs avec 'type 'Kall' inconnu', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Probleme de donnees : Trades ligne 3 (T002) : type 'Kall' inconnu (Call ou Put). / resultats vides = True / etat = True/True/True/True | OK |
| T09d Donnee invalide : une quantite vide dans Trades | ERREUR dans les logs avec 'colonne Quantite : nombre attendu', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Probleme de donnees : Trades ligne 4, colonne Quantite : nombre attendu. / resultats vides = True / etat = True/True/True/True | OK |
| T09e Parametre invalide : strategie inconnue | ERREUR dans les logs avec 'Strategie inconnue', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Parametre a corriger : Strategie inconnue : 'Mensuelle' (choisir dans la liste). / resultats vides = True / etat = True/True/True/True | OK |
| T09f Parametre invalide : date de fin avant la date de debut | ERREUR dans les logs avec 'La date de fin doit etre apres la date de debut', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Parametre a corriger : La date de fin doit etre apres la date de debut. / resultats vides = True / etat = True/True/True/True | OK |
| T09g Parametre invalide : un choc de spot non numerique | ERREUR dans les logs avec 'P_ChocsSpot : choc no 3 non numerique', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Parametre a corriger : P_ChocsSpot : choc no 3 non numerique. / resultats vides = True / etat = True/True/True/True | OK |
| T09h Parametre invalide : cout de transaction negatif | ERREUR dans les logs avec 'P_CoutTransac : la valeur ne peut pas etre negative', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Parametre a corriger : P_CoutTransac : la valeur ne peut pas etre negative. / resultats vides = True / etat = True/True/True/True | OK |
| T09i Donnee invalide : deux trades avec le meme ID | ERREUR dans les logs avec 'ID en double', resultats vides (pas de vieux chiffres), Excel remis en etat (True/True/True/True) | ERREUR : Probleme de donnees : Trades ligne 4 (T001) : ID en double. / resultats vides = True / etat = True/True/True/True | OK |
| T12 Apres ces erreurs, une fois les donnees reparees, la simu repart normalement | INFO LancerSimu, 0 jour en ecart | INFO LancerSimu, 0 jour en ecart, valeur 18598.46 | OK |
| T09j Prix d'exec fausse de 0.01 sur T001 : ecart signale (colonne Controle + alerte), simu non bloquee | T001 en ECART, 1 alerte VerifPrixBlotter, 1 alerte Prime_cash, controle PnL toujours OK | T001 = ECART (ecart -0.0100), alertes = ['RecupTrades', 'VerifPrixBlotter'], 0 jour en ecart | OK |
| T14 Fichiers source reorganises (tickers dans un autre ordre, onglets deplaces, colonnes du blotter a l'envers) | memes resultats : valeur 18598.46, 21 seances | valeur 18598.46, 21 seances ; titres Marche = ['Spot ^STOXX50E', 'Spot MC.PA', 'Spot AIR.PA']..., Trades = ['ID', 'Portefeuille', 'Nature']... | OK |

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
| Les 5 boutons de la feuille Paramètres | Les macros ont été appelées par leur nom, pas par un clic. Les boutons ont été **déplacés et renommés par script** avec la nouvelle mise en page (ancre dans la feuille, dans le dessin et dans le VML) | Moyen : à l'ouverture, vérifier que chaque bouton est bien dans sa ligne et lance la bonne macro (clic droit → Affecter une macro). |
| **Apparence de la feuille Paramètres** (bandeau, sections, cellules jaunes, statuts à droite des boutons) | Feuille reconstruite par script, vue seulement par un rendu LibreOffice | Esthétique : couleurs, largeurs et hauteurs à ajuster dans Excel si besoin. Le code n'en dépend pas (plages nommées). |
| `Option Private Module` | Accepté par LibreOffice, mais c'est Excel qui décide de ce qui apparaît dans Alt+F8 | Très faible : instruction standard. Attendu dans Alt+F8 : les 5 `Btn…` et `LancerTests`, rien d'autre. |
| Mise en forme conditionnelle des scénarios | `FormatConditions` absent de LibreOffice | Faible : API standard. |
| `Workbooks.Add(Template:=…)` et format réel `.xlsx` du rapport | Non implémentés par LibreOffice (qui écrit ici un fichier au format Excel 97) | Faible : appels standards. Le **contenu** du rapport est vérifié. |
| `End(xlUp)` / `End(xlToLeft)` | Émulation LibreOffice non fiable | Très faible : idiome Excel le plus courant. |
| Sélecteur de fichier quand un fichier est introuvable | Boîte de dialogue impossible sans écran | Faible. |
| **Graphique de la Synthese** (`SetSourceData`) | Sous LibreOffice le graphique du rapport ressort **vide** : son émulation ne relie pas la plage (10 séries sans données). On ne peut rien en conclure pour Excel | **À regarder en premier dans le rapport.** `SetSourceData` sur une table dont le coin haut-gauche est vide est l'appel standard (celui de l'enregistreur de macros). S'il fallait le remplacer : affecter `Values`, `XValues` et `Name` de chaque `SeriesCollection(i)`. |
| Rendu du template et de la Notice à l'impression | Pas d'Excel pour voir (aperçu fait avec LibreOffice : Notice sur 2 pages A4) | Esthétique uniquement. |
| Temps d'exécution dans Excel | LibreOffice met ~70 s par simulation complète ; Excel devrait être bien plus rapide | À mesurer. |
| Excel Mac, versions anciennes d'Excel | Non testé | — |

---

## 4. À faire dans Excel avant de rendre (15 minutes)

1. **Ouvrir** `livrable/VBQ_Book_Options.xlsm`, activer les macros (si Excel les bloque parce que le
   fichier vient d'Internet : clic droit sur le fichier → Propriétés → Débloquer). *Alt+F11* →
   *Débogage → Compiler VBAProject* : aucune erreur attendue. Vérifier dans l'explorateur de projets
   que les feuilles s'appellent `shParam (Parametres)`, `shMarche (Marche)`…
2. **Tout exécuter.** Attendu avec les paramètres livrés : 224 séances importées (10 valeurs
   reportées), 184 trades (0 écart de prix), 125 séances simulées, **book final 178 357,39 €**,
   0 jour en écart, rapport `Rapport_Book_20260630.xlsx`.
3. **Ouvrir le rapport** : six onglets, pas de macro, vert / rouge dans Scenarios, graphique empilé
   dans Synthese. Sur la feuille Paramètres, les 4 statuts à droite des boutons sont remplis.
   *Alt+F8* ne doit proposer que les 5 macros `Btn…` et `LancerTests`.
4. **Macro `LancerTests`** (*Alt+F8*) : « Tests OK ».
5. Rejouer deux ou trois tests du §2 à la main (renommer un onglet, mettre du texte dans un spot).
6. Ajuster l'apparence du template et de la Notice si besoin, puis **enregistrer** le classeur avec
   ses résultats.

**Plan B si Excel refuse le projet VBA à l'ouverture** (message de réparation) : laisser Excel
réparer, enregistrer en `.xlsm`, puis dans l'éditeur VBA importer les 72 fichiers `src/vba/mod*.bas`
(on peut les sélectionner tous d'un coup en les glissant de l'explorateur Windows vers la fenêtre de projet)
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
