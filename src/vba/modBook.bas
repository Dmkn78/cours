Attribute VB_Name = "modBook"
Option Explicit

' etat du book pendant une simu, partage par les modules du moteur (g_ = global)
' Public pour pouvoir decouper le moteur en plusieurs modules

' donnees d'entree en memoire
Public g_marche As Variant ' onglet Marche, 1 lg = 1 seance, memes num de lg que la feuille
Public g_trades As Variant ' onglet Trades, 1 lg = 1 trade
Public g_derTrade As Long ' derniere lg de trade
Public g_nbSsj As Long
Public g_ssj() As String ' tickers, ordre des col de Marche
Public g_nbPf As Long
Public g_pf() As String ' portefeuilles, ordre d'apparition dans le blotter
Public g_ssjTrade() As Long ' num de ssj de chaque trade
Public g_pfTrade() As Long ' num de pf de chaque trade

' params de la simu
Public g_dateDebut As Date
Public g_dateFin As Date
Public g_strat As String
Public g_coutBp As Double
Public g_seuilDeltaCash As Double
Public g_tolPnL As Double

' fenetre de calcul, en num de lg de Marche
Public g_ligDepart As Long ' 1re seance rejouee, peut etre avant la date de debut
Public g_ligAffichage As Long ' 1re seance ecrite dans les resultats
Public g_ligFin As Long

' le book
Public g_qteRest() As Double ' qte restante par trade d'ouverture, 0 = pas ou plus en stock
Public g_prixPrec() As Double ' prix unitaire a la derniere cloture
Public g_grecPrec() As Double ' grecques unitaires a la derniere cloture (trade, CP_DELTA..CP_RHO)
Public g_posHedge() As Double ' qte de ssj en couverture
Public g_cash As Double

' resultats en memoire, ecrits d'un bloc a la fin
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

    ' journal, au pire -> chaque trade passe 1 fois et echoit 1 fois + 1 hedge par ssj et par seance
    ReDim g_journal(1 To 2 * g_derTrade + (g_ligFin - g_ligDepart + 1) * g_nbSsj, JO_DATE To JO_FRAIS)
    g_nbJournal = 0
    g_nbAttrib = g_ligFin - g_ligAffichage + 1
    ReDim g_attrib(1 To g_nbAttrib, AT_DATE To ColAttribPf(g_nbPf, CP_OPTIONS))
    g_nbEcartsPnL = 0
End Sub

' date de la seance lig
Public Function JourSeance(ByVal lig As Long) As Date
    JourSeance = g_marche(lig, MA_DATE)
End Function

' spot du ssj k a la seance lig
Public Function SpotSeance(ByVal lig As Long, ByVal k As Long) As Double
    SpotSeance = g_marche(lig, ColSpot(k))
End Function

' vol du ssj k a la seance lig
Public Function VolSeance(ByVal lig As Long, ByVal k As Long) As Double
    VolSeance = g_marche(lig, ColVol(k, g_nbSsj))
End Function

' maturite qui reste en annees, 0 une fois l'echeance atteinte
Public Function MaturiteAns(ByVal t As Long, ByVal lig As Long) As Double
    Dim nbJours As Long

    nbJours = DateDiff("d", JourSeance(lig), g_trades(t, TR_ECHEANCE))
    If nbJours > 0 Then
        MaturiteAns = nbJours / J_PAR_AN
    End If
End Function

' prix BS de l'option du trade t avec le marche de la seance lig
Public Function PrixOption(ByVal t As Long, ByVal lig As Long) As Double
    Dim k As Long

    k = g_ssjTrade(t)
    PrixOption = BS_Prix(SpotSeance(lig, k), g_trades(t, TR_STRIKE), MaturiteAns(t, lig), _
        g_marche(lig, MA_TAUX), VolSeance(lig, k), CStr(g_trades(t, TR_TYPE)))
End Function

' ajoute un evenement au journal, seulement dans la periode affichee
Public Sub NoterJournal(ByVal jour As Date, ByVal evt As String, ByVal id As String, ByVal pf As String, _
    ByVal ssj As String, ByVal qte As Double, ByVal prix As Double, ByVal montantCash As Double, ByVal frais As Double)
    If jour < JourSeance(g_ligAffichage) Then
        Exit Sub
    End If
    g_nbJournal = g_nbJournal + 1
    g_journal(g_nbJournal, JO_DATE) = jour
    g_journal(g_nbJournal, JO_EVT) = evt
    g_journal(g_nbJournal, JO_ID) = id
    g_journal(g_nbJournal, JO_PF) = pf
    g_journal(g_nbJournal, JO_SSJ) = ssj
    g_journal(g_nbJournal, JO_QTE) = qte
    g_journal(g_nbJournal, JO_PRIX) = prix
    g_journal(g_nbJournal, JO_CASH) = montantCash
    g_journal(g_nbJournal, JO_FRAIS) = frais
End Sub
