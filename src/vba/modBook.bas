Attribute VB_Name = "modBook"
Option Explicit

' etat du book pendant une simu = partage par les modules du moteur (g_ = global)
' Public pour pouvoir decouper le moteur en plusieurs modules
' donnees d'entree en memoire
Public g_marche As Variant ' onglet Marche -> 1 lg = 1 seance + memes num de lg que la feuille
Public g_trades As Variant ' onglet Trades -> 1 lg = 1 trade
Public g_derTrade As Long ' derniere lg de trade
Public g_nbSsj As Long
Public g_ssj() As String ' tickers dans l'ordre des col de Marche
Public g_nbPf As Long
Public g_pf() As String ' portefeuilles dans l'ordre d'apparition du blotter
Public g_ssjTrade() As Long ' num de ssj de chaque trade
Public g_pfTrade() As Long ' num de pf de chaque trade

' params de la simu
Public g_dateDebut As Date
Public g_dateFin As Date
Public g_strat As String
Public g_coutBp As Double
Public g_seuilDeltaCash As Double
Public g_tolPnL As Double

' fenetre de calcul en num de lg de Marche
Public g_ligDepart As Long ' 1re seance rejouee (peut etre avant la date de debut)
Public g_ligAffichage As Long ' 1re seance ecrite dans les resultats
Public g_ligFin As Long

' le book
Public g_qteRest() As Double ' qte restante par trade d'ouverture -> 0 = pas ou plus en stock
Public g_prixPrec() As Double ' prix unitaire a la derniere cloture
Public g_grecPrec() As Double ' grecques unitaires a la derniere cloture (trade x CP_DELTA..CP_RHO)
Public g_posHedge() As Double ' qte de ssj en couverture
Public g_cash As Double

' resultats en memoire -> ecrits d'un bloc a la fin
Public g_journal() As Variant
Public g_nbJournal As Long
Public g_attrib() As Variant
Public g_nbAttrib As Long
Public g_nbEcartsPnL As Long ' nb de jours ou le controle PnL boucle pas

' book vide au depart + tableaux de resultats a la bonne taille
Public Sub InitBook()
    ReDim g_qteRest(LIG_DEBUT To g_derTrade)
    ReDim g_prixPrec(LIG_DEBUT To g_derTrade)
    ReDim g_grecPrec(LIG_DEBUT To g_derTrade, CP_DELTA To CP_RHO)
    ReDim g_posHedge(1 To g_nbSsj)
    g_cash = 0

    ' journal au pire -> chaque trade passe 1 fois et echoit 1 fois + 1 hedge par ssj et par seance
    ReDim g_journal(1 To 2 * g_derTrade + (g_ligFin - g_ligDepart + 1) * g_nbSsj, JO_DATE To JO_FRAIS)
    g_nbJournal = 0
    g_nbAttrib = g_ligFin - g_ligAffichage + 1
    ReDim g_attrib(1 To g_nbAttrib, AT_DATE To ColAttribPf(g_nbPf, CP_OPTIONS)) ' modMapping
    g_nbEcartsPnL = 0
End Sub
