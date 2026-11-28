# Journal des modifications

Point de départ : `VBQ_23-11-2026_scenarios.xlsm` (22 modules standard, ~2 900 lignes).
Point d'arrivée : `livrable/VBQ_Book_Options.xlsm` (72 petits modules standard, ~2 900 lignes commentaires
compris) + `Template_Rapport.xltx`.

**Ce qui n'a pas changé : les résultats.** La logique financière d'origine était juste. Elle a été
recoupée par une réplique indépendante en Python avant toute modification : 178 357,39 € en
couverture quotidienne, 269 917,47 € en hebdomadaire. Le code restructuré retombe sur ces chiffres
au centime. La restructuration porte sur la **construction**, pas sur les calculs.

Chaque entrée suit le même plan : *problème → avant → après → pourquoi → alternatives → apport →
limite*.

---

## 1. Références aux feuilles : des noms d'onglets aux CodeNames

- **Problème** — Les feuilles étaient retrouvées par leur nom visible (`FEUILLE_MARCHE = "Marche"`,
  `Feuille(nom)`), sauf dans `modScenarios` et les tests qui utilisaient déjà `Feuil1`, `Feuil8`.
  Deux façons de faire dans le même projet, et la première casse dès qu'on renomme un onglet.
- **Avant** — 10 constantes `FEUILLE_…`, une fonction `Feuille(nomOnglet)`, une fonction
  `FeuilleResultat` qui recréait l'onglet s'il manquait.
- **Après** — CodeNames explicites partout : `shParam`, `shMarche`, `shTrades`, `shJournal`,
  `shAttrib`, `shPosition`, `shScenarios`, `shLogs`, `shNotice`.
- **Pourquoi** — L'enseignant a prévenu qu'il renommerait et déplacerait les onglets. Le CodeName ne
  dépend ni du nom ni de la position.
- **Alternatives** — Garder les constantes (exemple du PDF) : écarté, ne résiste pas au renommage.
  Passer par l'index (`Worksheets(2)`) : pire, casse au déplacement.
- **Apport** — Testé : tous les onglets renommés, ordre inversé, feuille active changée → mêmes
  résultats. Les messages d'erreur citent même le nom *actuel* de l'onglet (`shTrades.Name`).
- **Limite** — Si on *supprime* une feuille, le code ne compile plus. C'est voulu : une feuille
  manquante est un classeur cassé, pas un cas à rattraper.

## 2. Même idée pour les cellules : tout passe par des plages nommées

- **Problème** — Les paramètres étaient déjà nommés (`P_DateDebut`…), mais le rapport écrivait à des
  adresses en dur (`B4`, `B11:B17`, `A27`, ligne 35) et retrouvait les onglets du template par nom.
- **Après** — Trois familles de noms : `P_…` paramètres, `E_…` statuts d'exécution, `R_…` zones du
  template (`R_Param`, `R_PnL`, `R_Grecques`, `R_Cumul`, `R_Commentaire`, `R_Journal`…).
- **Pourquoi** — Une seule philosophie pour les deux classeurs : *ce qui compte a un nom*.
- **Apport** — On peut réorganiser le template dans Excel sans toucher au code.
- **Limite** — Si on supprime un nom, message clair pour le template (`ZoneRapport`) ; pour un
  paramètre c'est l'erreur Excel 1004, qui passe par le gestionnaire commun.

## 3. Architecture : une règle de rangement

- **Problème** — Les modules s'étaient empilés au fil du projet : `ModDelta` (1 fonction) à côté de
  `ModBlackSchole`, trois modules de tests, `ModExcel` et `modOutils` qui se recoupaient, préfixes
  `Mod`/`mod` mélangés, suffixe `VBQ` sur certains seulement. Et le fil d'exécution était inversé :
  `LancerSimulation → CalculerScenarios → CalculerMoteur` (les scénarios pilotaient le moteur).
- **Après** — Trois familles : ce qui touche Excel (imports, relecture des données, sorties,
  scénarios, rapport), ce qui calcule en mémoire (le moteur), ce qui est pur (Black-Scholes, règles).
  Plus des modules transverses et un pipeline linéaire dans `modBoutons`.
- **Pourquoi** — Pouvoir répondre en une phrase à « où est-ce que ça se passe ? », et tester les
  règles sans classeur.
- **Alternatives** — Un module de classe `clsBook` : plus élégant, mais hors de portée raisonnable
  après trois mois de VBA. Un seul gros module : illisible.
- **Apport** — Voir `DOC_TECHNIQUE.md`, schéma 1.
- **Limite** — Une première version tenait en 14 modules, avec un `modMoteur` de 580 lignes. Trop
  gros à lire d'un coup : voir l'entrée 18 pour le redécoupage.

## 4. Structures de données : des `Type` imbriqués aux tableaux simples

- **Problème** — 7 `Type` (dont certains avec tableaux dynamiques et objets), un
  `Scripting.Dictionary` en liaison tardive, des `Collection` de tableaux `Variant` pour les
  événements. Difficile à suivre au débogueur et à expliquer.
- **Après** — Des tableaux à une ou deux dimensions, alignés sur les numéros de ligne des onglets,
  et des variables regroupées dans `modBook` pour l'état du book (voir l'entrée 18).
- **Pourquoi** — La séance J est la ligne `lig` de Marche, la veille est la ligne `lig − 1` : plus
  besoin d'un type « séance ». Chercher un ID parmi 184 trades par une boucle est instantané.
- **Alternatives** — Garder le Dictionary (plus rapide sur de gros volumes) : inutile ici, et
  `CreateObject("Scripting.Dictionary")` ne marche pas sur Mac.
- **Limite** — Recherches en O(n) : à revoir au-delà de quelques milliers de trades.

## 5. Plus aucune taille écrite en dur

- **Problème** — `NB_SOUS_JACENTS = 5`, `NB_PORTEFEUILLES = 6`, les tickers et les noms de
  portefeuilles dans des `Choose(…)`, les grilles de chocs forcées à 7 et 5 valeurs, des plages
  comme `"S:U"`, `"B:N,P:BF"`, `"A1:W1"`.
- **Après** — Les sous-jacents sont lus dans l'en-tête du fichier de marché, les portefeuilles dans
  le blotter (ordre d'apparition), les grilles vont jusqu'à la dernière cellule remplie, les
  colonnes sont des `Enum`.
- **Pourquoi** — Les noms sont des **données**, pas du code. Et l'enseignant a annoncé qu'il ferait
  varier les volumes.
- **Apport** — Testé : grilles allongées à 8 × 6, lignes ajoutées et supprimées, tickers dans un
  autre ordre.
- **Limite** — L'ordre des portefeuilles suit le blotter, pas l'annexe du sujet.

## 6. Accès à Excel : une lecture, une écriture

- **Problème** — Le journal et l'attribution étaient écrits **ligne par ligne, cellule par cellule**
  dans la boucle des séances (`EcrireJour`) ; Position_Finale aussi.
- **Après** — Le moteur remplit des tableaux ; les modules de sortie les écrivent en un bloc à la fin.
- **Pourquoi** — Recommandation du cours (tableaux en mémoire, limiter les accès aux cellules), et
  surtout : si la simulation échoue en route, rien n'a été écrit.
- **Limite** — Il faut borner la taille du journal à l'avance ; la borne est calculée et expliquée
  dans `InitBook`.

## 7. Gestion des erreurs : un seul schéma

- **Problème** — `ImportDonnees` relançait ses erreurs sans que personne ne les attrape,
  `LancerSimulation` n'avait aucun gestionnaire, `GenererRapport` et `ExecuterTout` avaient chacun
  le leur. Aucun réglage d'Excel n'était coupé ni restauré.
- **Après** — `Exiger` pour tous les contrôles ; les procédures de travail lèvent ; `LancerPipeline`
  attrape, remet Excel en état (`RemiseExcel`), trace et affiche. Codes maison à partir de
  `vbObjectError + 513` (plage conseillée par Microsoft ; l'original utilisait `+ 1` à `+ 5`).
- **Pourquoi** — Un seul gestionnaire à relire et à expliquer. `On Error Resume Next` n'apparaît
  plus qu'une fois, justifié et refermé.
- **Apport** — Testé sur 10 cas d'erreur : message clair, résultats vides, Excel remis en état.

## 8. De « Controles » à « Logs »

- **Problème** — La feuille Controles (Source / Référence / Message) n'était ni datée ni
  hiérarchisée, et effacée par catégorie avec des suppressions de lignes.
- **Après** — Feuille Logs : date-heure, niveau (INFO / ALERTE / ERREUR), origine, message. Une
  ligne par étape ; les contrôles détaillés restent à côté des données (colonne `Controle` de Trades
  et d'Attribution_PnL) avec une ligne de synthèse dans Logs.
- **Pourquoi** — Feuille de logs demandée en cours ; il faut qu'elle reste lisible.
- **Limite** — L'historique s'allonge à chaque lancement ; on le vide à la main.

## 9. Le rapport relance la simulation ; plus de marqueur caché

- **Problème** — Pour savoir si les résultats étaient valides, le code écrivait
  « Simulation en cours » dans l'en-tête A1 d'Attribution et mémorisait la stratégie dans une
  cellule (`StrategieSimulee`). Les autres paramètres pouvaient avoir changé sans que le rapport le
  sache.
- **Après** — Résultats vidés au début d'une simulation et écrits à la fin ; le bouton rapport lance
  *simulation + export*.
- **Pourquoi** — Impossible d'exporter des chiffres qui ne correspondent pas aux paramètres
  affichés.
- **Alternatives** — Comparer une empreinte des paramètres : plus de code pour le même résultat.
- **Limite** — Quelques secondes de calcul en plus à chaque rapport.

## 10. Imports : repérer par le titre, raccrocher par la date

- **Problème** — Le blotter devait avoir ses 18 colonnes à la bonne place ; les lignes de Vols
  devaient être dans le même ordre que celles de Spots.
- **Après** — Chaque colonne source est retrouvée par son titre ; vols et taux sont raccrochés à la
  séance par la date. Valeur manquante = report de la veille, noté en Remarque et dans Logs.
- **Apport** — Testé avec des fichiers source réorganisés.
- **Limite** — Les **titres** et les noms d'onglets des fichiers fournis restent des conventions
  (constantes privées des deux modules d'import) : c'est le format d'un fichier externe, pas nos onglets.

## 11. Chemins des fichiers

- **Problème** — Chemins absolus `H:\CYTECHDATA\…` dans Paramètres, avec une note « solution
  temporaire ». Sur un autre poste : fichier introuvable.
- **Après** — Nom seul = fichier dans le dossier du classeur. S'il manque, sélecteur de fichier
  natif (`GetOpenFilename`) et mémorisation du choix.
- **Limite** — Le sélecteur n'a pas pu être testé hors d'Excel.

## 12. Black-Scholes : mêmes formules, écriture resserrée

- **Avant** — `Norm_S_Dist` pour N et pour la densité ; un paramètre `appel` passé partout pour les
  messages ; `ModDelta` à part ; gamma et vega avec un `typeOption` inutile.
- **Après** — `NormSDist` (natif) pour N, la densité en une ligne ; `SigneOption` (+1 / −1) pour
  n'écrire chaque formule qu'une fois ; gamma et vega sans type (identiques call/put) ; tout dans
  `modBS`.
- **Apport** — 12 valeurs de référence + parité call-put + payoff dans `modTests`.

## 13. Cas limites du moteur : choisir un comportement, et le dire

| Cas | Avant | Après | Pourquoi |
|---|---|---|---|
| Date de fin après la dernière séance | erreur | on s'arrête à la dernière séance + alerte | Ne pas bloquer pour une date trop large. |
| Échéance un jour sans cotation | erreur | réglée à la séance suivante + alerte | Dégradation propre si une ligne de marché manque. |
| Trade un jour sans cotation | erreur | erreur (inchangé), message plus précis | On ne peut pas passer un trade sans prix de marché. |
| `Prime_cash` ≠ −quantité × prix | erreur bloquante | flux recalculé, alerte | Le sujet définit la prime à partir du prix d'exécution. |
| Chocs non croissants, ou sans 0 | erreur | accepté | Contrôles sans utilité : le P&L est calculé contre le prix de base de toute façon. |
| Lien externe dans le rapport | vérifié | supprimé | Impossible par construction (valeurs seules). |

## 14. Rapport et template

- **Problème** — Le template n'était pas dans les fichiers transmis. Le code recopiait les valeurs
  puis reformatait par programme (palette RGB de 9 couleurs, axes, légende).
- **Après** — Template recréé (6 onglets du sujet, zones `R_…`, graphique empilé). Les 4 tableaux
  sont recopiés par **collage spécial** valeurs + formats + largeurs — le code que donne
  l'enregistreur de macros, sans les `Select`. Le graphique garde le style du template ; la macro
  ne fait que lui indiquer sa plage source.
- **Limite** — Template fabriqué par script faute d'Excel : **à ouvrir et à ajuster dans Excel**.

## 15. Tests

- **Avant** — ~420 lignes dans trois modules, avec des valeurs attendues liées aux fichiers fournis
  (`P126 = 178357.385920499`, 862 lignes de journal…) : justes, mais cassées dès qu'une donnée bouge.
- **Après** — `modTests` (une centaine de lignes) teste les briques pures ; le contrôle PnL quotidien sert de
  test permanent du moteur ; les scénarios de robustesse sont hors du classeur (`outils/tests_lo`).
- **Pourquoi** — « Pas d'usine à tests » : tester ce qui ne dépend pas des données.

## 16. Style : une seule voix

- **Nommage** — verbes courts (`Recup`, `Verif`, `Ecrire`, `Noter`, `Topo`, `Maj`), abréviations du
  desk (`ssj`, `pf`, `qte`, `lig`). `TopoAvantHedge` → `TopoJourJ`, `HedgerSiBesoin` →
  `AjusterCouverture`, `j_P_an` → `J_PAR_AN`.
- **Commentaires** — retirés : les fins de ligne systématiques « prive car … ». Ajoutés : une ligne
  avant chaque procédure et les explications financières là où elles servent.
- **Retirés du classeur** — `ModPerso` (notes personnelles dictées) et `Sub marche` (macro
  enregistrée brute). L'idée de la macro enregistrée (bordures d'en-tête) vit dans `EnteteTableau`.
- **Mise en forme** — `COULEUR_ENTETE = 12566463` et les `RGB(…)` remplacés par `ColorIndex`.

## 17. Feuille Paramètres

Conservée telle que construite dans Excel. Retouches : titre en A1, libellés des étapes (1 à 4),
chemins relatifs, les trois cellules de statut (idée commencée : « Statut Marche », « Statut
Blotter ») maintenant alimentées par les macros, notes de cellule mises à jour.

## 18. Second passage : écrire comme en cours, et découper plus fin

- **Problème** — La première version restructurée avait encore l'air « fabriquée » : un bandeau de
  description en tête de chaque module, des commentaires alignés en colonnes, des tournures soignées
  avec deux-points, le mot « RAZ » que je n'emploie pas. Et des modules trop gros (`modMoteur` 580
  lignes, `modBS` avec toutes les grecques).
- **Référence** — Les fichiers de séance du cours (`Session_2`, `Session3`) : pas d'en-tête de module,
  un commentaire court au-dessus du bloc, des commentaires de fin de ligne collés au code, une
  flèche `->` pour dire « donc ».
- **Après** —
  - Commentaires réécrits partout : une ligne courte avant chaque procédure, abréviations (`lg`,
    `col`, `ssj`, `pf`), `->` ou `=` à la place des deux-points, aucun bandeau, aucun alignement.
  - **Un module par grecque** : `modDelta`, `modGamma`, `modVega`, `modTheta`, `modRho` ; `modBS`
    garde la loi normale, `d1`, `d2` et le prix.
  - **Moteur éclaté** : `modMoteur` (boucle), `modInventaire`, `modCouverture`, `modAttribution`,
    `modPosition`, et `modBook` pour l'état.
  - Autres découpages : imports (marché / blotter), contrôle des prix à part, rapport (rapport /
    synthèse / portefeuilles), sorties (journal et attribution / position), outils (outils /
    fichiers / format), configuration (conventions / colonnes).
  - Procédures plus courtes : 183 au lieu de 138, 11 lignes en moyenne, la plus longue en fait 39.
    Plus aucun module au-dessus de 220 lignes.
- **Le compromis à connaître** — Pour répartir le moteur sur plusieurs modules, l'état du book est
  passé de `Private` (dans un seul module) à `Public` (variables `g_…` de `modBook`). Des variables
  globales, c'est moins protégé. Elles sont toutes au même endroit, préfixées, et remises à zéro par
  `InitBook` à chaque simulation.
- **Alternatives** — Tout passer en paramètre (signatures de dix arguments), ou un module de classe
  (hors de portée raisonnable). Garder un seul gros module : c'est ce qui a été refusé.
- **Vérification** — Mêmes chiffres au centime, 39 tests sur 39 après le redécoupage.

## 19. Troisième passage : un sujet par module, feuille Paramètres refaite

- **Problème** — 32 modules, c'était encore trop peu : `modImportMarche` (190 lignes) mélangeait
  la lecture du fichier, l'assemblage des séances, le report des valeurs manquantes et l'écriture ;
  `modSortiePosition` (215 lignes) faisait tout l'onglet ; `modOutils` et `modConfig` étaient des
  fourre-tout. Et la feuille Paramètres était une simple liste de cellules, sans repère visuel.
- **Après, côté code** —
  - **72 modules, un sujet chacun** (36 lignes en moyenne). Aucune ligne de calcul n'a changé : les
    183 procédures ont été déplacées telles quelles, avec leur commentaire.
  - Noms en `mod` + sujet + précision, pour que les familles se suivent dans VBE : `modMarche…`
    (Import, Lecture, Assemblage, Trous, Recup), `modBlotter…`, `modTrades…`, `modInventaire…`
    (Echeances, Trades, Reval), `modSortie…`, `modSynthese…`, `modParam…`, `modCol…` (un module de
    colonnes par onglet), `modTests…`.
  - `modConfig` → `modConventions`, `modLibelles`, `modErreurs` (codes + `Exiger`). `modOutils` →
    `modPlages`, `modTables`. `modRegles` → `modRebalancement`, `modFraisPortage`. `modBoutons` ne
    garde que les 5 macros ; le pipeline et l'état d'Excel ont chacun leur module.
  - Plus aucun commentaire de description en tête de module : ce qu'ils disaient d'utile est passé
    dans le commentaire de la procédure concernée (ordre d'une journée au-dessus de `JouerPeriode`).
  - **Visibilité revue procédure par procédure** : `Public` seulement si un autre module s'en sert
    (125 `Public`, 58 `Private`). **`Option Private Module`** en tête de 64 modules sur 72 : Alt+F8
    ne montre que les 5 boutons et `LancerTests`.
  - Un seul ajout fonctionnel : le statut `E_Rapport` (nom du dernier rapport créé).
- **Après, côté feuille Paramètres** — Un bandeau de titre, cinq sections (Simulation, Contrôles,
  Scénarios, Fichiers, Traitements), les cellules à saisir en jaune avec l'unité ou l'aide en gris
  à côté, et pour chaque étape : son libellé, son bouton, puis la date et le bilan de son dernier
  passage. Formats lisibles (dates `jj/mm/aaaa`, chocs signés). Quadrillage masqué.
- **Pourquoi ça ne casse rien** — Le code ne connaît que les plages nommées `P_…` et `E_…` : toutes
  les cellules ont changé de place, pas une ligne de VBA n'a été touchée pour ça. C'est exactement
  le cas « l'enseignant déplace les cellules ».
- **Le compromis à connaître** — Plus de modules = plus de procédures `Public` et des appels à
  suivre d'un module à l'autre. `Option Private Module` et les noms de famille sont là pour ça.
- **Comment ça a été fait** — Toujours sans Excel : le redécoupage par un script jetable qui
  déplace les procédures, la feuille par l'outil `construire_classeur.py` (hors projet). Les
  boutons ont été déplacés par script : **leur position et leur macro sont à vérifier dans Excel**.
- **Vérification** — Compilation des 72 modules et 39 tests sur 39 sous LibreOffice, mêmes chiffres
  au centime. Apparence de la feuille : vue par un rendu LibreOffice uniquement.

---

## Ce qui n'a pas pu être fait sur ce poste

- **Aucun Excel disponible** : ni exécution dans Excel, ni enregistreur de macros. Les macros ont
  été exécutées par LibreOffice (voir `AUDIT_ET_TESTS.md`). La seule macro enregistrée exploitée est
  celle qui était déjà dans le classeur.
- **PDF de bonnes pratiques de l'enseignant et notes de cours : non reçus.** L'audit de conformité
  s'appuie sur la liste de points du cahier des charges.
- **Template d'origine : non reçu**, donc recréé.
