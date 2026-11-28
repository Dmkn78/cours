# Book d'options couvert en delta — projet Excel VBA

Outil de suivi d'un book d'options européennes (6 portefeuilles clients, 5 sous-jacents) couvert en
delta : valorisation Black-Scholes, inventaire, trésorerie, P&L expliqué par les grecques, matrices
de scénarios et rapport de risque.

## Par où commencer

| Je veux… | Fichier |
|---|---|
| utiliser l'outil | `livrable/VBQ_Book_Options.xlsm` → onglet **Notice**, puis bouton **Tout exécuter** |
| lire le rapport du projet | `docs/RAPPORT.md` (version Word : `docs/RAPPORT.docx`) |
| comprendre et défendre le code | `docs/DOC_TECHNIQUE.md` |
| savoir ce qui a changé et pourquoi | `docs/JOURNAL_MODIFS.md` |
| voir l'audit de bonnes pratiques, les tests et les limites | `docs/AUDIT_ET_TESTS.md` |
| lire le code sans ouvrir Excel | `src/vba/` (les modules tels qu'ils sont dans le classeur) |

## Contenu

```
livrable/                 ce qui se rend : les 4 fichiers doivent rester dans le même dossier
  VBQ_Book_Options.xlsm     le classeur (paramètres, boutons, 60 modules VBA, notice)
  Template_Rapport.xltx     le template du rapport
  donnees_marche_delta_hedging.xlsx, blotter_commun.xlsx    les fichiers fournis avec le sujet
src/vba/                  les modules VBA exportés (.bas) et les modules de feuilles (.cls)
docs/                     rapport, documentation technique, journal, audit et tests, schémas
outils/                   HORS PROJET : scripts Python qui ont servi à restructurer sans Excel
```

## À faire dans Excel avant de rendre

La restructuration a été faite sur un poste **sans Excel**. Le code a été exécuté par LibreOffice et
recoupé par une réplique Python, mais quelques points ne peuvent être validés que dans Excel. La liste
précise, avec la marche à suivre et le plan B, est dans `docs/AUDIT_ET_TESTS.md` (§4). En résumé :

1. ouvrir `VBQ_Book_Options.xlsm`, activer les macros, vérifier que l'éditeur VBA compile
   (*Débogage → Compiler VBAProject*) ;
2. cliquer **Tout exécuter** et comparer aux chiffres de référence (book final 178 357,39 € en
   stratégie quotidienne, 0 jour en écart de contrôle) ;
3. ouvrir le rapport généré : couleurs des scénarios, graphique de la Synthese, absence de macro ;
4. ajuster l'apparence du template si besoin, puis enregistrer le classeur une fois les résultats
   affichés.

## Dossier `outils/` (hors projet)

| Script | Rôle |
|---|---|
| `construire_classeur.py`, `ovba.py` | remettre les modules de `src/vba` dans le classeur sans VBE |
| `creer_template.py` | créer `Template_Rapport.xltx` |
| `audit_moteur.py` | réplique indépendante du moteur : chiffres de référence, étude du seuil de Delta Cash |
| `tests_lo/` | exécuter les macros avec LibreOffice et rejouer les tests de robustesse |

Aucun de ces scripts n'est nécessaire pour utiliser ou modifier le classeur dans Excel.
