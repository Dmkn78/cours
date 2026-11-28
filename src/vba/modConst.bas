Attribute VB_Name = "modConst"
Option Explicit

' conventions du sujet
Public Const J_PAR_AN As Double = 365 ' ACT/365
Public Const BP_PAR_UNITE As Double = 10000 ' frais saisis en bp
Public Const PTS_PAR_UNITE As Double = 100 ' vol et taux en decimal -> points

' indice 0 des tableaux par pf ou par ssj = tout le book
Public Const BOOK_TOTAL As Long = 0

' partout pareil -> titres en lg 1 et donnees a partir de la lg 2
Public Const LIG_TITRES As Long = 1
Public Const LIG_DEBUT As Long = 2

' les 3 strats = memes libelles que la liste de Parametres
Public Const STRAT_QUOTIDIENNE As String = "Quotidienne"
Public Const STRAT_HEBDO As String = "Hebdomadaire"
Public Const STRAT_BANDE As String = "Bande de delta"

' libelles blotter + journal
Public Const NATURE_OUVERTURE As String = "Ouverture"
Public Const MOTIF_DEBOUCLAGE As String = "D?bouclage" ' le ? passe avec ou sans accent
Public Const EVT_ECHEANCE As String = "Echeance"
Public Const EVT_COUVERTURE As String = "Couverture"
Public Const STATUT_OK As String = "OK"
Public Const STATUT_ECART As String = "ECART"
Public Const LIB_SOUS_TOTAL As String = "Sous-total"
Public Const LIB_TOTAL_BOOK As String = "TOTAL BOOK"
Public Const LIB_CASH As String = "Cash"

' niveaux dans la feuille Logs
Public Const NIV_INFO As String = "INFO"
Public Const NIV_ALERTE As String = "ALERTE"
Public Const NIV_ERREUR As String = "ERREUR"

' codes erreur maison -> on sait si ca vient d'un param ou d'un fichier ou des donnees
Public Const ERR_PARAM As Long = vbObjectError + 513
Public Const ERR_FICHIER As Long = vbObjectError + 514
Public Const ERR_DONNEES As Long = vbObjectError + 515

' onglets du fichier donnees_marche_delta_hedging.xlsx (pas nos onglets a nous)
Public Const ONGLET_SPOTS As String = "Spots"
Public Const ONGLET_VOLS As String = "Vols"
Public Const ONGLET_TAUX As String = "Taux"
Public Const TITRE_TAUX_EUR As String = "EUR"
Public Const COL_DATE_SOURCE As Long = 1

' onglet du fichier blotter_commun.xlsx
Public Const ONGLET_BLOTTER As String = "Blotter"

' col onglet Marche -> Date puis Taux puis 1 spot par ssj puis 1 vol par ssj puis Remarque
' spots et vols = col calculees dans modMapping car le nb de ssj peut changer
Public Const MA_DATE As Long = 1
Public Const MA_TAUX As Long = 2
Public Const PREFIXE_SPOT As String = "Spot "
Public Const PREFIXE_VOL As String = "Vol "

' col onglet Trades -> les 18 col du blotter + 3 col de controle
Public Const TR_ID As Long = 1
Public Const TR_PF As Long = 2
Public Const TR_NATURE As Long = 3
Public Const TR_ID_ORIGINE As Long = 4
Public Const TR_DATE As Long = 5
Public Const TR_SSJ As Long = 6
Public Const TR_TYPE As Long = 7
Public Const TR_MONEYNESS As Long = 8
Public Const TR_STRIKE As Long = 9
Public Const TR_ECHEANCE As Long = 10
Public Const TR_QTE As Long = 11
Public Const TR_SPOT As Long = 12
Public Const TR_TAUX As Long = 13
Public Const TR_VOL As Long = 14
Public Const TR_MAT_JOURS As Long = 15
Public Const TR_MAT_ANNEES As Long = 16
Public Const TR_PRIX_EXEC As Long = 17
Public Const TR_PRIME As Long = 18 ' derniere col du blotter
Public Const TR_PRIX_BS As Long = 19 ' ajoute par le controle de prix
Public Const TR_ECART_PRIX As Long = 20
Public Const TR_CONTROLE As Long = 21

' composantes du PnL options. les 5 premieres = meme ordre que les grecques
Public Const CP_DELTA As Long = 1
Public Const CP_GAMMA As Long = 2
Public Const CP_VEGA As Long = 3
Public Const CP_THETA As Long = 4
Public Const CP_RHO As Long = 5
Public Const CP_RESIDUEL As Long = 6
Public Const CP_OPTIONS As Long = 7 ' PnL reel = somme des 6 au dessus

' col onglet Attribution_PnL -> partie book. ensuite 7 col par pf (modMapping)
Public Const AT_DATE As Long = 1
Public Const AT_DELTA As Long = 2
Public Const AT_GAMMA As Long = 3
Public Const AT_VEGA As Long = 4
Public Const AT_THETA As Long = 5
Public Const AT_RHO As Long = 6
Public Const AT_RESIDUEL As Long = 7
Public Const AT_OPTIONS As Long = 8
Public Const AT_COUVERTURE As Long = 9
Public Const AT_FRAIS As Long = 10
Public Const AT_PORTAGE As Long = 11
Public Const AT_TOTAL As Long = 12
Public Const AT_VARIATION As Long = 13
Public Const AT_ECART As Long = 14
Public Const AT_CONTROLE As Long = 15
Public Const AT_VALEUR_BOOK As Long = 16 ' derniere col de la partie book

' col onglet Journal
Public Const JO_DATE As Long = 1
Public Const JO_EVT As Long = 2
Public Const JO_ID As Long = 3
Public Const JO_PF As Long = 4
Public Const JO_SSJ As Long = 5
Public Const JO_QTE As Long = 6
Public Const JO_PRIX As Long = 7
Public Const JO_CASH As Long = 8
Public Const JO_FRAIS As Long = 9

' col onglet Position_Finale
Public Const PO_ID As Long = 1
Public Const PO_PF As Long = 2
Public Const PO_SSJ As Long = 3
Public Const PO_TYPE As Long = 4
Public Const PO_STRIKE As Long = 5
Public Const PO_ECHEANCE As Long = 6
Public Const PO_MAT_JOURS As Long = 7
Public Const PO_QTE As Long = 8
Public Const PO_SPOT As Long = 9
Public Const PO_VOL As Long = 10
Public Const PO_TAUX As Long = 11
Public Const PO_PRIX As Long = 12
Public Const PO_VALEUR As Long = 13
Public Const PO_DELTA As Long = 14
Public Const PO_GAMMA As Long = 15
Public Const PO_VEGA As Long = 16
Public Const PO_THETA As Long = 17
Public Const PO_RHO As Long = 18
Public Const PO_DELTA_EUR As Long = 19
Public Const PO_GAMMA_EUR As Long = 20
Public Const PO_VEGA_EUR As Long = 21
Public Const PO_THETA_EUR As Long = 22
Public Const PO_RHO_EUR As Long = 23

' col de la table du PnL cumule dans le rapport (source du graphique)
' la date puis les 6 composantes options (col = CU_DATE + composante) puis les 3 lg du book
Public Const CU_DATE As Long = 1
Public Const CU_COUVERTURE As Long = 8
Public Const CU_FRAIS As Long = 9
Public Const CU_PORTAGE As Long = 10

Public Const NB_LIG_COMMENTAIRE As Long = 5 ' le sujet demande 5 lg de commentaire
