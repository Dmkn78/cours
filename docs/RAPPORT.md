---
title: "Gestion d'un book d'options couvert en delta"
subtitle: "Projet Excel VBA — rapport de résultats et d'implémentation"
lang: fr
---

# 1. Objet

L'outil suit au jour le jour un book d'options européennes traité avec six clients sur cinq
sous-jacents de la zone euro, du 2 janvier au 30 juin 2026. Il valorise le book en Black-Scholes,
tient l'inventaire et la trésorerie, couvre le delta selon une stratégie choisie, explique le P&L
par les grecques, calcule des matrices de scénarios et produit un rapport Excel sans macro.

Ce rapport présente l'implémentation (§2), les résultats et leur lecture financière (§3), les dix
décisions qui structurent le projet (§4), puis les vérifications et les limites (§5).

# 2. Implémentation

## 2.1 Utilisation

Tout se pilote depuis la feuille Paramètres : cinq boutons (importer le marché, importer le blotter,
lancer la simulation, générer le rapport, tout exécuter) et une douzaine de cellules de saisie
(période, stratégie, coût en points de base, seuil de Delta Cash, tolérances, grilles de chocs,
fichiers). Chaque exécution laisse une trace datée dans la feuille Logs et un statut dans
Paramètres. Une feuille Notice, imprimable en A4, sert de mode d'emploi.

## 2.2 Architecture

![Schéma 1 — architecture des modules](schema_architecture.png){width=78%}

60 petits modules (un sujet par module, une cinquantaine de lignes en moyenne), regroupés en familles et rangés selon une seule règle : **séparer ce qui touche à Excel, ce qui calcule en
mémoire, et ce qui est une règle pure.**

- Les modules bleus lisent ou écrivent des feuilles. Chacun lit une feuille en une fois vers un
  tableau et écrit un tableau en une fois vers une feuille.
- Le moteur (orange) ne touche à aucune feuille : il reçoit deux tableaux (marché, trades), tient
  l'état du book dans `modBook` et rend trois tableaux de résultats. Chaque étape de la journée a
  son module (échéances, trades du jour, réévaluation, couverture, attribution, contrôle).
- `modBS`, les cinq modules de grecques, `modRebalancement` et `modFraisPortage` (vert) sont des fonctions pures : le pricer et les règles du desk (faut-il
  rebalancer, combien coûte un ajustement, que rapporte le cash). Elles se testent sans classeur et
  les fonctions `BS_…` s'utilisent aussi dans une cellule.

Deux conventions rendent le classeur insensible aux manipulations : les feuilles sont désignées par
leur **CodeName** (`shParam`, `shMarche`…), jamais par leur nom d'onglet, et les cellules qui
comptent par une **plage nommée** (`P_…` pour un paramètre, `R_…` pour une zone du template).
Aucune dimension n'est écrite en dur : le nombre de séances, de trades, de sous-jacents, de
portefeuilles et de chocs est lu dans les données.

## 2.3 Une journée du moteur

Toutes les opérations ont lieu à la clôture. L'ordre des étapes est le cœur du projet :

|  | Étape | Raison de sa place |
|---|--------------------------------------|----------------------------|
| 1 | Intérêts sur le cash au taux de la veille | Le cash de J-1 a travaillé la nuit, avant tout flux de J. |
| 2 | P&L de la couverture : position de la veille × variation du spot | |
| 3 | P&L des options **en stock la veille** : réévaluation complète avec le marché de J, expliquée par les grecques de J-1 ; le reste est le résiduel | C'est la définition du sujet : options présentes en J-1 et en J. |
| 4 | Échéances : règlement au payoff, sortie du stock | L'option échue a d'abord fait son P&L du jour. |
| 5 | Trades du jour au prix d'exécution du blotter | |
| 6 | Réévaluation du stock après mouvements : valeur et delta par sous-jacent | Ces prix et grecques seront ceux de « la veille » demain. |
| 7 | Couverture selon la stratégie, avec frais | On décide sur le delta réel de fin de journée. |
| 8 | Valeur du book et contrôle | |

**Contrôle obligatoire.** La somme *options + couverture − coûts + portage* doit égaler la variation
de valeur du book. Ce n'est pas une coïncidence numérique : acheter du sous-jacent ou encaisser une
prime échange du cash contre un actif de même valeur, donc seuls les effets de prix, les frais et
les intérêts font varier la valeur. Sur les 125 séances l'écart maximal est de 5 × 10⁻⁹ €, pour une
tolérance de 0,01 €.

## 2.4 Robustesse et erreurs

Tous les contrôles s'écrivent de la même façon (`Exiger condition, code, message`) et lèvent une
erreur maison ; un seul endroit les attrape, le pipeline des boutons, qui remet Excel dans son état
normal, écrit la ligne dans Logs et affiche un message citant l'onglet, la ligne et la colonne en
cause. Les feuilles de résultats sont vidées au début d'une simulation et écrites à la fin : une
simulation interrompue ne laisse jamais d'anciens chiffres.

# 3. Résultats

Paramètres de référence : 2 janvier – 30 juin 2026 (125 séances), coût de transaction 5 bp, 184
trades (141 ouvertures, 43 débouclages dont 28 partiels). Les 184 prix d'exécution du blotter sont
retrouvés par le pricer avec un écart maximal de 10⁻¹² (tolérance 10⁻⁴).

## 3.1 Les trois stratégies

| Stratégie | P&L du book | Ordres | Frais | Directionnel résiduel cumulé | Écart-type du directionnel / jour |
|------------------------------|-----------:|----------:|----------:|--------------:|--------------:|
| Quotidienne | **178 357 €** | 606 | 123 526 € | 0 € | 0 € |
| Bande de delta, seuil 50 000 € | 171 955 € | 452 | 122 172 € | −7 784 € | 535 € |
| Hebdomadaire | 269 917 € | 125 | 73 408 € | +42 132 € | 30 917 € |

*Directionnel résiduel = P&L delta des options + P&L de la couverture : ce que la couverture n'a pas
neutralisé.*

Le meilleur P&L est celui de la stratégie hebdomadaire, mais **ce n'est pas la meilleure
couverture** : 50 000 € viennent de frais économisés et 42 000 € d'une exposition directionnelle
qui, cette fois, a tourné du bon côté. Avec un écart-type de 31 000 € par jour sur cette
exposition, le signe du résultat aurait pu être l'inverse. Elle termine d'ailleurs avec 3,7 M€ de
delta non couvert sur Airbus.

## 3.2 D'où vient le P&L (couverture quotidienne)

*En milliers d'euros, cumul sur la période :*

| Delta | Gamma | Vega | Theta | Rho | Résid. | Couv. | Coûts | Portage | **Total** |
|--------:|--------:|--------:|--------:|--------:|--------:|--------:|--------:|--------:|--------:|
| −799 | −816 | +276 | +854 | −7 | +35 | +799 | −124 | −40 | **178** |

Lecture :

- **Delta et couverture s'annulent exactement** : c'est le but de la couverture quotidienne.
- **Le book est vendeur d'options.** Il encaisse le theta (+854 k€) et paie le gamma (−816 k€) :
  les deux se compensent presque, comme le veut Black-Scholes quand la volatilité réalisée est
  proche de la volatilité implicite. Le gain net de « portage d'options » n'est que de 38 k€.
- **Le vega (+276 k€) fait le résultat**, et aussi le risque (§3.3).
- **Les coûts mangent 41 % du résultat brut.** 247 M€ de sous-jacent ont été traités : chaque point
  de base coûte 24 700 €. Sans frais le P&L serait de 302 k€ ; le book cesse d'être gagnant
  au-dessus d'environ **12 bp**.
- **Le portage (−40 k€)** est le coût de financement : la couverture est acheteuse de titres
  (9,6 M€ en fin de période), financée par un cash négatif (−6,4 M€) à environ 2 %.
- **Le résiduel (+35 k€, 4 % du gamma)** regroupe ce que cinq grecques de premier et second ordre
  n'expliquent pas : effets croisés spot-vol et grands mouvements.

Par mois, le P&L est de +19 k€, −38 k€, **−301 k€** (mars), +70 k€, +198 k€, +231 k€.

## 3.3 Les journées qui comptent

87 séances gagnantes contre 38 perdantes, mais un écart-type quotidien de 63 000 € pour un gain
moyen de 1 400 € : c'est le profil d'un vendeur d'options, beaucoup de petits gains et quelques
grosses pertes. Huit séances perdent plus de 100 000 €.

La pire est le **8 avril 2026 : −415 184 €**. Ce jour-là les actions montent de 5 à 8 % *et* les
volatilités implicites gagnent 7 à 10 points. La couverture fait son travail (delta +254 k€,
couverture −254 k€) ; la perte vient du **vega (−389 k€)** et du gamma (−59 k€). Aucune des trois
stratégies ne change ce chiffre (−414 k€ à −416 k€) : **couvrir le delta ne protège pas d'un choc
de volatilité.**

## 3.4 Ce que chaque client laisse au desk

P&L cumulé des options par composante (hors couverture) et grecques finales, en milliers d'euros :

| Portefeuille | Ouv./Déb. | Mny. | Primes | Gamma | Vega | Theta | Résid. | Delta € | Vega € |
|----------------|-------:|-------:|-------:|-------:|-------:|-------:|-------:|-------:|-------:|
| Corporate ITM | 12/0 | 0,89 | +3 928 | −355 | +103 | +444 | −41 | −18 462 | −30,4 |
| Assureur OTM | 6/0 | 0,90 | +684 | −166 | +249 | +161 | −12 | +1 387 | −20,8 |
| Family office ATM | 9/2 | 1,00 | +324 | −209 | −27 | +192 | −26 | −620 | −1,3 |
| Arbitrage ITM | 46/19 | 0,99 | −388 | −134 | −79 | +92 | 0 | +3 612 | +1,1 |
| Hedge fund ATM | 54/22 | 1,00 | −388 | −18 | +35 | +31 | +109 | +4 465 | +1,0 |
| Gestion privée OTM | 14/0 | 1,10 | −66 | +66 | −6 | −65 | +6 | +46 | +0,2 |

*Ouv./Déb. = nombre d'ouvertures et de débouclages ; Mny. = moneyness moyenne à l'ouverture ;
Primes = primes nettes encaissées par le desk ; Delta € et Vega € = grecques en fin de période.*

- **Corporate ITM** : le desk vend des calls dans la monnaie et ne les voit jamais revenir. Il
  encaisse 3,9 M€ de primes et hérite d'un delta très lourd (−18,5 M€) : c'est ce client qui
  remplit le bilan de titres de couverture, donc qui fait l'essentiel du coût de portage.
- **Assureur OTM** : puts longs et hors de la monnaie sur l'indice. Peu de delta, peu de theta,
  mais le plus gros **vega** rapporté à la prime : c'est le portefeuille qui gagne le plus quand la
  volatilité se détend (+249 k€) et qui pèse le plus dans une journée comme le 8 avril.
- **ATM (family office, hedge fund)** : gamma et theta maximaux par euro de prime. Le hedge fund
  traite beaucoup et dans les deux sens : ses grecques se compensent, mais chaque trade déplace le
  delta et déclenche un ajustement, donc des frais. Son résiduel est le plus élevé (+109 k€) :
  options courtes à la monnaie, là où l'approximation par les grecques est la moins bonne.
- **Gestion privée OTM** : le desk est acheteur ; gamma gagné et theta payé s'équilibrent.

En résumé : la **moneyness** décide de la nature du risque (ITM = delta et financement, ATM = gamma
et theta, OTM long = vega), la **fréquence** décide du coût de couverture.

## 3.5 Position finale et scénarios

Au 30 juin, 54 options restent vivantes. Valeur des options −2,98 M€, couverture +9,57 M€, cash
−6,41 M€ : **book 178 357 €**. Grecques : delta 0 €, gamma −227 k€ pour 1 % de spot, vega −50 k€ par
point de vol, theta +1 276 € par jour, rho −22 k€ pour 1 % de taux.

Matrice du book total (P&L en k€ par rapport à la base, couverture incluse) :

| Spot / Vol | −10 pts | −5 pts | 0 | +5 pts | +10 pts |
|---|---:|---:|---:|---:|---:|
| −20 % | −979 | −1 282 | **−1 664** | −2 086 | −2 532 |
| −10 % | +440 | +149 | −239 | −680 | −1 149 |
| −5 % | +458 | +256 | −38 | −406 | −824 |
| 0 | +324 | +206 | 0 | −291 | −648 |
| +5 % | +242 | +133 | −29 | −263 | −565 |
| +10 % | +96 | +8 | −117 | −301 | −548 |
| +20 % | −315 | −346 | −404 | −503 | −655 |

La colonne centrale est une parabole tournée vers le bas (gamma négatif), **quatre fois plus
profonde à la baisse** (−1,66 M€ à −20 %) qu'à la hausse (−0,40 M€ à +20 %) : effet des puts
vendus. Chaque colonne de droite est plus basse que sa voisine (vega négatif). Le scénario de
stress du book est donc clair : *marché en forte baisse avec hausse de la volatilité*, soit −2,5 M€
dans le coin de la matrice — quatorze fois le résultat du semestre.

# 4. Dix décisions

|  | Question | Choix | Pourquoi | Limite ou alternative |
|---|------------------|--------------------|----------------------------|----------------------|
| 1 | Quel **seuil de Delta Cash** pour la bande ? | **50 000 €** par sous-jacent | Voir l'étude ci-dessous : assez bas pour que le risque ajouté soit négligeable, assez haut pour filtrer un quart des ordres. | À recalibrer si la taille du book change. |
| 2 | Quand le seuil est dépassé, jusqu'où revenir ? | À delta nul | Simple, et le récapitulatif de Position_Finale montre alors un résiduel nul lisible. | Revenir seulement au bord de la bande traiterait moins. |
| 3 | Quel **coût de transaction** ? | 5 bp (paramètre) | Ordre de grandeur d'une exécution sur grandes valeurs. Le rapport donne la sensibilité : 24 700 € par bp, seuil de rentabilité à 12 bp. | Coût proportionnel uniquement : pas de minimum par ordre. |
| 4 | Dans quel ordre traiter une journée ? | Portage, P&L du stock de la veille, échéances, trades, réévaluation, couverture | C'est ce qui rend le contrôle exact : le P&L se mesure sur les quantités de la veille, la couverture se décide sur le stock du soir. | — |
| 5 | Valeur de marché **manquante** (indice non coté 3 séances de la période) ? | Report de la dernière valeur connue, signalé en Remarque et dans Logs | Les actions cotent ces jours-là et le book doit être valorisé. | Le P&L de l'indice est décalé d'un jour. |
| 6 | Où ranger l'écart entre prix d'exécution et notre prix ? | Dans le **résiduel** du portefeuille ; le cash reçoit −quantité × prix d'exécution | Aucune grecque de la veille ne peut l'expliquer (le trade n'existait pas). Nul ici (10⁻⁹ €). | Une ligne dédiée serait plus lisible si le desk prenait une marge. |
| 7 | Date de début postérieure aux premiers trades ? | Le moteur **rejoue l'historique** depuis le premier trade et n'affiche que la période demandée | Stock, cash et couverture doivent être justes au premier jour. Vérifié : même valeur du book au 30/04 qu'en simulation complète. | Temps de calcul un peu plus long. |
| 8 | « Dernière séance de la semaine » ? | La séance suivante du calendrier de marché n'est plus dans la même semaine | Gère seul les vendredis fériés. | Sur la toute dernière ligne du fichier on ne connaît pas la suite : couverture seulement si c'est un vendredi. |
| 9 | Comment organiser le code ? | Excel / mémoire / règles pures ; CodeNames et plages nommées ; tableaux simples, pas de dictionnaire ni de classe | Lisible, testable, insensible au renommage. | Recherches par boucle : suffisant pour des centaines de trades, pas pour des dizaines de milliers. |
| 10 | Comment gérer les erreurs et les relances ? | Un seul gestionnaire ; résultats vidés puis réécrits ; **le rapport relance la simulation** | Impossible d'exporter des chiffres qui ne correspondent pas aux paramètres affichés. | Quelques secondes de plus par rapport. |

**Étude du seuil de Delta Cash (décision 1).** Le delta cash d'un sous-jacent dérive naturellement
d'environ 200 000 € par jour (gamma cash moyen de 70 à 300 k€ pour 1 %, mouvements quotidiens de
1,2 à 2,1 %). Résultats de la bande selon le seuil :

| Seuil | Ordres | Frais | Économie de frais | Bruit directionnel / jour | Directionnel cumulé réalisé |
|-----------:|---------:|----------:|----------:|-----------:|-------------:|
| 0 (quotidien) | 606 | 123 526 € | — | 0 € | 0 € |
| 25 000 € | 507 | 122 977 € | 549 € | 234 € | −6 536 € |
| **50 000 €** | **452** | **122 172 €** | **1 354 €** | **535 €** | **−7 784 €** |
| 100 000 € | 377 | 120 393 € | 3 133 € | 1 395 € | −18 416 € |
| 200 000 € | 282 | 115 194 € | 8 332 € | 2 912 € | −50 310 € |
| 400 000 € | 204 | 106 409 € | 17 117 € | 7 196 € | −71 686 € |

Deux enseignements. D'abord, **avec un coût proportionnel la bande économise très peu** : les
ordres de moins de 50 000 € représentent 27 % des ordres mais 1,4 % des montants, donc 1,4 % des
frais. L'essentiel des frais vient des gros mouvements de delta imposés par les clients (nouveaux
trades, débouclages, échéances). Ensuite, **le risque ajouté croît plus vite que l'économie** : à
100 000 € on gagne 3 k€ de frais sûrs contre un aléa d'environ ±16 k€ sur le semestre. Le seuil
n'est donc pas un levier de rentabilité mais un **filtre** : 50 000 €, un quart de la dérive d'une
journée normale, supprime un ordre sur quatre pour un bruit de 500 € par jour, moins de 1 % de
l'écart-type quotidien du book. Le seuil s'exprime en euros de delta parce que c'est l'unité du
risque : 100 titres de l'indice et 100 actions TotalEnergies ne pèsent pas la même chose.

# 5. Vérifications et limites

**Ce qui a été vérifié.** (1) Le pricer : douze valeurs de référence, parité call-put, payoff à
l'échéance, et les 184 prix du blotter. (2) Le moteur : contrôle du P&L sur chaque séance, et une
réplique indépendante écrite en Python qui retrouve les mêmes valeurs au centime pour les trois
stratégies et plusieurs périodes. (3) La robustesse : onglets renommés et déplacés, feuille active
changée, lignes ajoutées et supprimées, période modifiée, grilles de chocs allongées, fichiers
source réorganisés, dix cas de données ou de paramètres invalides, relances successives. Le détail
est dans `AUDIT_ET_TESTS.md`.

**Limites du modèle.** Volatilité plate et taux unique (imposés) ; pas de dividendes ; couverture en
quantités fractionnaires, au cours de clôture, sans impact de marché ; coût strictement
proportionnel. Le book n'est couvert qu'en delta : le gamma et surtout le vega restent ouverts, et
ce sont eux qui font les pertes (§3.3) et le scénario de stress (§3.5). Les conclusions valent pour
ce jeu de données et ce semestre.

**Limites de l'outil.** Recherches par boucle, adaptées à quelques centaines de trades. Les titres
de colonnes des fichiers fournis sont supposés stables (leur ordre peut changer). La feuille Logs
grossit tant qu'on ne la vide pas.

**Démarche et usage de l'IA.** Le classeur, ses feuilles et la logique du moteur ont été construits
dans Excel. Un assistant IA a ensuite été utilisé pour auditer le code, le restructurer selon les
conventions décrites au §2.2 et rédiger la documentation. La phase de restructuration s'est faite
sur un poste sans Excel : les macros y ont été exécutées par LibreOffice et recoupées par la
réplique Python. Quelques points dépendent d'Excel lui-même et sont à revalider dans Excel avant
le rendu ; ils sont listés dans `AUDIT_ET_TESTS.md`.
