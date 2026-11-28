# Documentation technique — comprendre et défendre le projet

Ce document explique **pourquoi** le code est construit comme il l'est. Il ne décrit pas chaque
instruction : le code est commenté pour ça. À lire avec le classeur ouvert sur l'éditeur VBA.

---

## 1. Le projet en une minute

Le classeur rejoue, séance par séance, la vie d'un book d'options vendu/acheté à six clients et
couvert en delta par le desk. À partir de deux fichiers (marché, blotter) il produit un journal des
événements, un P&L expliqué par les grecques, la position finale, des matrices de scénarios et un
rapport Excel.

Tout tient en une phrase d'architecture :

> **Les feuilles Excel sont les entrées et les sorties ; entre les deux, tout se calcule en mémoire
> dans des tableaux, avec des règles financières écrites en fonctions pures.**

---

## 2. Les conventions du projet (elles sont les mêmes partout)

| Sujet | Convention | Pourquoi |
|---|---|---|
| Feuilles | Toujours par **CodeName** : `shParam`, `shMarche`, `shTrades`, `shJournal`, `shAttrib`, `shPosition`, `shScenarios`, `shLogs`, `shNotice` | On peut renommer ou déplacer les onglets sans casser le code. Aucun nom d'onglet n'est écrit dans une constante. |
| Cellules importantes | Toujours par **plage nommée** : `P_xxx` = paramètre, `E_xxx` = statut d'exécution, `R_xxx` = zone du template de rapport | Même idée : on peut déplacer les cellules, et le code se lit (`ParamNombre("P_CoutTransac")`). |
| Modules | `mod` + sujet + précision : `modMarcheImport`, `modMarcheLecture`, `modSortieJournal`, `modDelta`… | Un module = un seul sujet, petit (36 lignes en moyenne, le plus long en fait une centaine). Les modules d'une même famille commencent pareil, donc ils se suivent dans l'explorateur de VBE. Pas de bandeau d'en-tête : le nom du module suffit. |
| Visibilité | `Private` par défaut ; `Public` seulement si un autre module s'en sert. `Option Private Module` en tête de tous les modules sauf ceux des boutons, des tests et du pricer | Avec autant de modules, beaucoup de procédures sont `Public`. Sans cette ligne elles apparaîtraient toutes dans Alt+F8. Avec, la liste des macros ne montre que les 5 boutons et `LancerTests`, et seules les fonctions `BS_…` sont proposées dans les cellules. |
| Procédures | Verbe court + objet : `Recup…` (lire), `Verif…` (contrôler), `Ecrire…` (restituer), `Noter…` (tracer), `Maj…`, `Topo…` | Le nom dit ce que ça fait. Les fonctions `BS_…` gardent leur préfixe car elles servent aussi dans les cellules. |
| Variables | Français court : `lig`, `col`, `nbSsj`, `qte`, `jour`, `deltaNet`. `k` = n° de sous-jacent, `p` = n° de portefeuille, `t` = ligne de trade | Les mêmes lettres veulent dire la même chose dans tous les modules. |
| État du book | Variables `Public g_…`, **toutes dans `modBook`** et nulle part ailleurs | C'est ce qui permet de découper le moteur en plusieurs modules sans passer dix tableaux en paramètre. Le préfixe `g_` signale une variable partagée. Les rares variables propres à un module sont `Private m_…`. |
| Constantes | `MAJUSCULES_AVEC_TIRETS` : conventions du sujet dans `modConventions`, libellés dans `modLibelles`, codes d'erreur dans `modErreurs` ; une constante qui ne sert qu'à un module reste `Private` dans ce module | Pas de nombre magique. Les positions de colonnes sont des `Enum` (`TR_QTE`, `AT_FRAIS`, `PO_DELTA_EUR`). |
| Tableaux | Titres en ligne 1 (`LIG_TITRES`), données à partir de la ligne 2 (`LIG_DEBUT`), en feuille comme en mémoire | Le n° de ligne en mémoire = le n° de ligne dans l'onglet → les messages d'erreur donnent la bonne ligne. |
| Dimensions | Jamais de taille écrite en dur : `DerLigne`, `DerColonne`, `UBound`, listes lues dans les données | Le nombre de séances, de trades, de sous-jacents, de portefeuilles et de chocs peut changer. |
| Excel | Lire une feuille = 1 lecture vers un tableau ; écrire = 1 écriture depuis un tableau. Jamais de `Select` / `Activate` / `ActiveSheet` | Vitesse, et indépendance vis-à-vis de la feuille active. |
| Contrôles | Une seule tournure : `Exiger condition, codeErreur, "message clair"` | On reconnaît un contrôle au premier coup d'œil, dans n'importe quel module. |
| Erreurs | Les procédures de travail **lèvent** les erreurs ; **un seul** endroit les attrape : `LancerPipeline` (modPipeline) | Un seul gestionnaire à relire, à tester et à expliquer. |
| Mise en forme | Outils natifs simples : `ColorIndex`, `Borders`, `NumberFormat`, mise en forme conditionnelle | La valeur du projet est dans sa construction, pas dans l'habillage. |
| Commentaires | Une ligne courte avant chaque procédure, puis seulement là où le raisonnement le demande. Écrits vite, avec les abréviations du desk (`lg`, `col`, `ssj`, `pf`, `qte`), une flèche `->` plutôt qu'une phrase, pas de bandeau ni d'alignement. Sans accent | Même manière d'écrire que dans les fichiers de séance du cours. Sources 100 % ASCII : aucun problème d'encodage à l'import dans VBE. |

---

## 3. L'architecture

### 3.1 Schéma 1 — les modules et qui appelle qui

![Architecture des modules](schema_architecture.png)

Lecture du schéma : les flèches descendent. Un module du haut appelle ceux du dessous, jamais
l'inverse. Les modules verts (`modBS`, `modLoiNormale`, un module par grecque, `modRebalancement`, `modFraisPortage`) ne touchent **jamais** à
Excel : ce sont les formules et les règles, on peut les tester sans classeur.

### 3.2 Rôle de chaque module

72 modules standard, rangés en 11 familles. Dans une famille, les noms commencent pareil.

| Famille | Module | Rôle | Touche aux feuilles ? |
|---|---|---|---|
| **Pilotage** | `modBoutons` | Les 5 macros des boutons, une ligne chacune. | non |
| | `modPipeline` | `LancerPipeline` : déroule *marché → blotter → simu → rapport*, attrape les erreurs. | non |
| | `modEtatExcel` | `PrepExcel` / `RemiseExcel` : coupe puis remet écran, événements, calcul. | non |
| **Paramètres** | `modParam` | Lecture typée d'une plage `P_…`, mise à jour d'un statut `E_…`. | lit / écrit `shParam` |
| | `modParamVerif` | `VerifParam` : tout est vérifié avant le moindre calcul. | lit `shParam` |
| | `modParamChocs` | Les deux grilles de chocs, de longueur libre. | lit `shParam` |
| | `modParamFichiers` | Chemin d'un fichier source (avec sélection à la main s'il est introuvable), dossier du rapport. | lit / écrit `shParam` |
| **Marché** | `modMarcheImport` | Étape 1 : enchaîne lecture, assemblage, écriture de l'onglet Marche, bilan. | écrit `shMarche` |
| | `modMarcheLecture` | Ouvre le fichier fourni, charge ses 3 onglets en mémoire, prépare les titres. | lit le fichier source |
| | `modMarcheAssemblage` | Une ligne par séance : taux, spots, vols retrouvés par date et par ticker. | non |
| | `modMarcheTrous` | Valeur manquante → report de la veille, noté dans la colonne Remarque. | non |
| | `modMarcheRecup` | Relit l'onglet Marche pour le moteur, vérifie le calendrier. | lit `shMarche` |
| **Blotter et trades** | `modBlotterImport` | Étape 2 : fichier blotter → onglet Trades, bilan. | écrit `shTrades` |
| | `modBlotterLecture` | Ouvre le fichier, vérifie les titres, range les colonnes. | lit le fichier source |
| | `modTradesRecup` | Relit l'onglet Trades pour le moteur. | lit `shTrades` |
| | `modTradesVerif` | Contrôles d'un trade : identité, puis chiffres. | non |
| | `modControlePrix` | Contrôle du sujet : le pricer doit retrouver les prix d'exécution du blotter. | écrit 3 colonnes de contrôle |
| **Pricing** | `modLoiNormale` | `N(x)` et `n(x)`. | **non — fonctions pures** |
| | `modBS` | `d1`, `d2`, prix Black-Scholes. | **non — fonctions pures** |
| | `modDelta`, `modGamma`, `modVega`, `modTheta`, `modRho` | Une grecque par module, utilisable dans une cellule. | **non — fonctions pures** |
| **Règles du desk** | `modRebalancement` | Faut-il rebalancer ? (les 3 stratégies), fin de semaine. | **non — fonctions pures** |
| | `modFraisPortage` | Frais d'un ajustement, intérêts du cash. | **non — fonctions pures** |
| **Moteur** | `modMoteur` | `LancerSimu` et la boucle jour par jour. | non |
| | `modMoteurPrepa` | Paramètres de la simulation, rattachement de chaque trade à son sous-jacent et à son portefeuille. | non |
| | `modMoteurPeriode` | Fenêtre de calcul : première séance utile, dernière séance, trades hors séance. | non |
| | `modBook` | L'état du book (variables `g_`) et `InitBook`. | non |
| | `modSeance` | Accès au marché d'une séance : date, spot, vol, maturité, prix d'une option. | non |
| | `modJournal` | `NoterJournal` : une ligne d'événement en mémoire. | non |
| | `modInventaireEcheances` | Règlement des options arrivées à échéance. | non |
| | `modInventaireTrades` | Trades du jour : ouvertures, débouclages, mise à jour du stock. | non |
| | `modInventaireReval` | Réévaluation du stock à la clôture, delta par sous-jacent. | non |
| | `modCouverture` | P&L et valeur de la couverture, ajustement selon la stratégie. | non |
| | `modAttribution` | P&L du stock de la veille expliqué par les grecques. | non |
| | `modControlePnL` | Ligne du jour dans l'attribution, contrôle *somme des lignes = variation de valeur*. | non |
| | `modPosition` | Table des options vivantes à la date finale. | non |
| **Sorties** | `modSorties` | Vide les feuilles de résultats avant une simulation. | écrit les feuilles de résultats |
| | `modSortieJournal` | Écrit l'onglet Journal. | écrit `shJournal` |
| | `modSortieAttribution` | Écrit l'onglet Attribution_PnL. | écrit `shAttrib` |
| | `modSortiePosition` | Écrit Position_Finale : enchaînement, titres, formats. | écrit `shPosition` |
| | `modSortieOptions` | Lignes d'options et sous-totaux. | non (remplit un tableau) |
| | `modSortieCouverture` | Lignes de couverture, cash, total du book. | non (remplit un tableau) |
| | `modSortieRecap` | Récapitulatif du delta résiduel par sous-jacent. | écrit `shPosition` |
| | `modScenarios` | Calcul des matrices spot × vol à partir de la position finale. | non |
| | `modSortieScenarios` | Écrit et colore les matrices. | écrit `shScenarios` |
| **Rapport** | `modRapport` | Étape 4 : crée le rapport depuis le template, l'enregistre. | écrit le rapport |
| | `modRapportCopie` | Zones nommées `R_…` du template, copie d'un onglet de résultats. | lit les résultats, écrit le rapport |
| | `modSynthese` | Onglet Synthese : paramètres, P&L, grecques. | écrit le rapport |
| | `modSyntheseCumul` | Table du P&L cumulé par composante (source du graphique). | non |
| | `modSyntheseCommentaire` | Les 5 lignes de commentaire, écrites à partir des chiffres. | non |
| | `modPortefeuilles` | Onglet Portefeuilles : comparaison des clients. | écrit le rapport |
| **Socle** | `modErreurs` | Codes d'erreur maison et `Exiger`. | non |
| | `modConventions`, `modLibelles` | Conventions du sujet (ACT/365, bp, lignes de titres) ; libellés (stratégies, événements, statuts). | non |
| | `modColMarche`, `modColTrades`, `modColAttrib`, `modColJournal`, `modColPosition` | Les colonnes de chaque onglet : un `Enum` (ou des constantes) par onglet. | non |
| | `modPlages` | `DerLigne`, `DerColonne`, colonne d'un titre. | lit la feuille passée |
| | `modTables` | Listes distinctes, lecture contrôlée d'un nombre ou d'une date dans un tableau, somme d'une colonne. | non |
| | `modChemins`, `modClasseurs` | Chemin complet, existence d'un fichier ; classeur déjà ouvert, lecture d'un onglet source. | lit les fichiers source |
| | `modFormat` | En-tête de tableau, ligne de total, vert / rouge, vidage d'une feuille. | met en forme |
| | `modLogs`, `modMessages` | Feuille Logs ; messages à l'utilisateur et trace d'une erreur. | écrit `shLogs` |
| **Tests** | `modTests` | `LancerTests` (Alt+F8) et les deux fonctions de vérification. | écrit dans `shLogs` |
| | `modTestsBS`, `modTestsRegles` | Tests du pricer ; tests des règles du desk. | non |

### 3.3 Pourquoi ce découpage

Trois familles de code qui ne changent pas pour les mêmes raisons :

1. **Ce qui dépend d'Excel** (imports, sorties, rapport) change si la présentation change.
2. **Ce qui dépend du sujet** (ordre des événements, inventaire, attribution) change si la règle du
   jeu change. C'est la famille Moteur : `modMoteur` et un module par étape de la journée.
3. **Ce qui ne dépend de rien** (Black-Scholes, règles de couverture) ne change presque jamais et se
   teste seul. C'est le pricing (`modBS`, `modLoiNormale`, les cinq grecques) et les règles du desk
   (`modRebalancement`, `modFraisPortage`).

Séparer ces trois familles, c'est ce qui permet de dire : « pour ajouter une stratégie de couverture,
je touche une fonction de `modRebalancement` et la liste déroulante, rien d'autre ».

---

## 4. La circulation des données

### 4.1 Schéma 2 — d'un fichier source jusqu'au rapport

![Circulation des données](schema_donnees.png)

### 4.2 Suivre une donnée de bout en bout (exemple : le spot d'Airbus du 15/01/2026)

1. Il est dans l'onglet `Spots` du fichier de marché, colonne `AIR.PA`.
2. `ImporterMarche` charge l'onglet en mémoire, repère la colonne par son **titre** et le range dans
   le tableau `marche`, colonne `ColSpot(k)`. Écriture en un bloc dans `shMarche`.
3. `RecupMarche` relit `shMarche` (qui a pu être modifié à la main) dans `g_marche` et lit le ticker
   dans le titre `Spot AIR.PA`.
4. Le jour J, `VerifSeance` vérifie que c'est un nombre > 0, puis `SpotSeance(lig, k)` le fournit à
   `PrixOption`, `TopoJourJ`, `AjusterCouverture`.
5. Il ressort dans le Journal (prix des ajustements de couverture), dans l'Attribution (via
   `dSpot`), et, si c'est la date finale, dans Position_Finale et dans les scénarios.

### 4.3 Les tableaux en mémoire du moteur

| Variable | Contenu | Dimension |
|---|---|---|
| `g_marche` | onglet Marche | séances × (2 + 2 × nb ssj + 1) |
| `g_trades` | onglet Trades | trades × 18 |
| `g_ssj`, `g_pf` | noms des sous-jacents / portefeuilles | lus dans les données |
| `g_qteRest` | quantité restante par trade d'ouverture | 1 par ligne de trade |
| `g_prixPrec`, `g_grecPrec` | prix et grecques à la dernière clôture | 1 par ligne de trade |
| `g_posHedge` | position de couverture en sous-jacent | 1 par ssj |
| `g_cash` | trésorerie | 1 |
| `g_journal`, `g_attrib` | résultats, écrits à la fin | bornes calculées dans `InitBook` |

Ces variables sont `Public` dans `modBook` : c'est « l'objet book » du projet, sans module de
classe. Seuls les modules de la famille Moteur y touchent. Les modules de sortie ne les lisent jamais : le moteur
leur passe ce dont ils ont besoin en argument (`ByRef` pour les tableaux, `ByVal` pour le reste).

---

## 5. Le moteur : une journée, dans l'ordre

`JouerPeriode` fait un tour de boucle par séance :

| # | Étape | Procédure | Pourquoi à cet endroit |
|---|---|---|---|
| 1 | Portage du cash au taux de J-1 | `PortageCash` | Le cash de la veille a travaillé pendant la nuit, avant tout flux du jour. |
| 2 | P&L de la couverture | `PnLCouverture` | Position de la veille × variation du spot. |
| 3 | P&L du stock de la veille | `PnLStockVeille` | Sur les quantités de la veille, **avant** les mouvements du jour : c'est la définition de « options présentes en J-1 et en J ». |
| 4 | Échéances | `ReglerEcheances` | L'option qui échoit a d'abord fait son P&L du jour (étape 3), puis elle est réglée au payoff. |
| 5 | Trades du jour | `PasserTradesDuJour` | Ouvertures et débouclages au prix du blotter. |
| 6 | Topo | `TopoJourJ` | Revalorisation du stock **après** les mouvements : valeur des options + delta par sous-jacent. On garde prix et grecques, ce seront ceux de « la veille » demain. |
| 7 | Couverture | `AjusterCouverture` | On décide sur le delta du stock réel de fin de journée. |
| 8 | Bilan | `NoterJourAttrib` | Valeur du book et contrôle. |

### Pourquoi le contrôle « somme des lignes = variation de valeur » tombe juste

Valeur du book = cash + valeur des options + valeur de la couverture. En suivant chaque flux :

- la couverture achetée ou vendue au spot du jour ne change pas la valeur (du cash devient des
  titres) : il reste *position de la veille × variation du spot* ;
- une prime encaissée contre une option vendue au même prix ne change pas la valeur non plus : il
  reste *quantité de la veille × variation de prix*, plus l'éventuel écart entre le prix d'exécution
  et notre prix (rangé dans le résiduel) ;
- les frais et le portage sont des flux de cash secs.

Donc *options + couverture − frais + portage = variation de valeur*, à l'arrondi machine près
(10⁻⁹ € constaté). Si un jour le contrôle affiche ECART, c'est qu'un flux a été oublié ou compté
deux fois : c'est un vrai test de non-régression, pas une décoration.

---

## 6. La gestion des erreurs

Trois niveaux, toujours les mêmes :

1. **Contrôle à l'entrée** — `Exiger condition, ERR_xxx, "message"`. Trois codes maison
   (`ERR_PARAM`, `ERR_FICHIER`, `ERR_DONNEES`) disent où chercher. Les messages citent l'onglet
   (son nom actuel), la ligne et la colonne.
2. **Nettoyage local** — quand une procédure a ouvert un fichier, elle le referme même en cas
   d'erreur puis **relance** l'erreur (`LireFichierMarche`, `LireFichierBlotter`,
   `ExporterRapport`).
3. **Attrapage unique** — `LancerPipeline` : remet Excel en état (`RemiseExcel`), écrit la ligne
   ERREUR dans Logs, affiche le message. Les erreurs non prévues (bug, type inattendu) passent par
   le même chemin, avec leur numéro VBA.

`On Error Resume Next` n'apparaît qu'**une fois** dans tout le projet (`FichierExiste`, parce que
`Dir` plante si le lecteur n'existe pas), refermé à la ligne suivante par `On Error GoTo 0`.

Avant chaque simulation, les feuilles de résultats sont vidées (`ViderResultats`) et ne sont réécrites
qu'à la fin : si la simulation s'arrête, il ne reste **jamais** d'anciens chiffres à l'écran.

---

## 7. Ce qui a été volontairement écarté

| Écarté | Remplacé par | Raison |
|---|---|---|
| `Scripting.Dictionary` (liaison tardive) | Boucles de recherche (`NumDansListe`, `LigTrade`) | 184 trades et 5 sous-jacents : la boucle est instantanée, lisible, et marche aussi sur Mac. |
| 7 `Type` imbriqués, `Collection` de tableaux | Tableaux simples + variables de module | Plus facile à suivre au débogueur et à expliquer. |
| Constantes de noms d'onglets (`FEUILLE_MARCHE = "Marche"`) | CodeNames | Demande explicite : l'onglet peut être renommé. |
| Palettes RGB, mise en forme poussée du graphique | `ColorIndex`, format porté par le template | Pas de valeur ajoutée pour le sujet. |
| Marqueur d'état caché en A1 (« Simulation en cours ») | Feuilles vidées au début, écrites à la fin ; rapport = simu + export | Plus simple et plus sûr. |
| Tests à valeurs figées sur les fichiers fournis (« le book vaut 178 357,39 ») | Tests des briques pures + contrôle PnL quotidien | Un test ne doit pas casser parce que les données changent. |
| Macro enregistrée laissée telle quelle (`Sub marche`) | Nettoyée et rangée dans `EnteteTableau` | L'enregistreur est un point de départ, pas du code à garder. |

### Ce qui vient des principes Clean Code / Clean Architecture… et ce qui n'a pas été transposé

Retenu, parce que ça répond à un besoin réel ici : un module = une raison de changer ; des fonctions
courtes avec un seul niveau de détail ; des noms qui disent l'intention ; des règles pures séparées
des effets (lecture/écriture Excel) ; une seule source de vérité pour chaque constante ; des gardes
en début de procédure plutôt que des `If` imbriqués.

Non transposé, parce que ce serait de la complexité gratuite en VBA à ce niveau : interfaces et
ports, injection de dépendances, une classe par concept, objets de transfert, couches obligatoires.

---

## 8. Comment modifier le projet

| Besoin | Où intervenir |
|---|---|
| Ajouter une stratégie de couverture | `DoitRebalancer` (modRebalancement) + une constante `STRAT_…` (modLibelles) + le test dans `VerifStrat` (modParamVerif) + la liste déroulante de `P_Strat`. |
| Un sous-jacent ou un portefeuille en plus | Rien : ils sont lus dans les fichiers. |
| Plus ou moins de chocs dans les scénarios | Rien : allonger la ligne dans Paramètres. |
| Changer l'apparence du rapport | Modifier `Template_Rapport.xltx` dans Excel. Seules les plages nommées `R_…` doivent rester. |
| Une colonne en plus dans Position_Finale | Ajouter un membre à `Enum ColPos`, un titre dans `TitresPosition` (modSortiePosition), une ligne dans `LigneOption` (modPosition). |
| Changer la convention de jours | `J_PAR_AN` (modConventions). |
| Un nouveau paramètre | Une cellule + une plage nommée `P_…`, lue par `ParamNombre` / `ParamTexte` / `ParamDate`. |
| Déplacer une cellule de la feuille Paramètres | Rien dans le code : il ne connaît que les noms `P_…` et `E_…`. |

---

## 9. Ce qui n'est pas dans le projet (dossier `outils/`)

Le projet a été restructuré sur un poste **sans Excel**. Trois familles d'outils Python ont donc été
écrites à côté ; aucune n'est nécessaire pour utiliser le classeur.

| Outil | Rôle |
|---|---|
| `construire_classeur.py`, `ovba.py` | Remettre les modules de `src/vba` dans le classeur sans passer par VBE. |
| `creer_template.py` | Créer `Template_Rapport.xltx` (absent des fichiers fournis). |
| `audit_moteur.py` | Réplique indépendante du moteur en Python : chiffres de référence et étude du seuil. |
| `tests_lo/` | Exécuter les macros avec LibreOffice et rejouer les tests de robustesse. |

Dans Excel, on travaille normalement : on modifie le code dans VBE. Pour garder `src/vba` à jour
(suivi Git), exporter les modules modifiés (clic droit → Exporter un fichier).

---

## 10. Questions probables, réponses courtes

**Pourquoi des variables `Public` dans `modBook` plutôt que tout passer en paramètre ?**
Le book a un état (stock, cash, couverture) que les modules du moteur lisent et modifient. Le passer en
argument donnerait des signatures de dix paramètres. Le prix à payer est connu : une variable
globale peut être modifiée de partout. D'où trois garde-fous : elles sont toutes au même endroit
(`modBook`), elles portent le préfixe `g_`, et `InitBook` les remet à zéro à chaque simulation.

**Pourquoi un module par grecque ?**
Chaque grecque a sa formule et son unité ; on ouvre `modVega` pour le vega, rien d'autre à lire.
`modBS` garde ce qui est commun : `d1`, `d2`, le prix ; la loi normale est dans `modLoiNormale`.

**72 modules, ce n'est pas trop ?**
Chaque module tient sur un écran et porte un seul sujet : quand on cherche « le report des valeurs
manquantes », on ouvre `modMarcheTrous` et il n'y a que ça. Les familles (`modMarche…`,
`modSortie…`, `modCol…`) gardent la liste lisible. Le prix à payer : plus de procédures `Public`,
d'où `Option Private Module`, et il faut suivre les appels d'un module à l'autre (Maj+F2 dans VBE).

**À quoi sert `Option Private Module` ?**
Les `Public` du module restent utilisables par tout le projet, mais ne sont plus proposés ni dans
Alt+F8 ni dans les cellules. Seuls `modBoutons`, `modTests` et les modules du pricer ne l'ont pas :
ce sont les seuls points d'entrée voulus pour l'utilisateur.

**Pourquoi `Exiger` plutôt que des `If … Then Err.Raise` ?**
Même effet, une ligne au lieu de trois, et surtout une seule façon d'écrire un contrôle dans tout
le projet.

**Pourquoi `WorksheetFunction.NormSDist` et pas une approximation maison ?**
Le sujet demande de retrouver les prix du blotter à 10⁻⁴ près : la fonction native est exacte, et
on ne réinvente pas ce qu'Excel fournit. La densité, elle, s'écrit en une ligne.

**Pourquoi le rapport relance-t-il la simulation ?**
Pour qu'il soit impossible d'exporter des résultats calculés avec d'autres paramètres que ceux
affichés. Le coût est de quelques secondes.

**Pourquoi le flux de prime est-il recalculé (−quantité × prix) au lieu de lire `Prime_cash` ?**
Le sujet dit que la prime se règle « au prix d'exécution du blotter ». Si quelqu'un modifie une
quantité dans Trades, le cash reste cohérent ; l'écart avec la colonne `Prime_cash` est signalé
dans Logs.

**Pourquoi l'écart d'exécution va-t-il dans le résiduel ?**
C'est du P&L du jour qu'aucune grecque de la veille n'explique (le trade n'existait pas la veille).
Avec les données fournies il est nul à 10⁻⁹ près.

**Que se passe-t-il si je supprime une séance du marché ?**
S'il n'y avait ni trade ni échéance ce jour-là : le moteur voit simplement un intervalle plus long
(portage et theta sur plus de jours). S'il y avait une échéance : elle est réglée à la séance
suivante, avec une alerte. S'il y avait un trade : arrêt avec un message clair.

**Pourquoi les messages et commentaires du code n'ont-ils pas d'accent ?**
VBE stocke le code en ANSI ; un fichier `.bas` réimporté dans un autre encodage abîme les accents.
Le libellé `Débouclage` du blotter est reconnu par `Like "D?bouclage"`, avec ou sans accent.
