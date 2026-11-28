Attribute VB_Name = "modMoteur"
Option Explicit

' etape 3 -> charge + verifie + rejoue la periode + ecrit les resultats. renvoie le bilan
Public Function LancerSimu() As String
    Dim nbEcartsPrix As Long

    VerifParam ' modParametres
    RecupParamSimu ' modMoteurPrepa
    g_nbSsj = RecupMarche(g_marche, g_ssj) ' modDonnees
    g_derTrade = RecupTrades(g_trades) ' modDonnees
    RattacherTrades ' modMoteurPrepa
    nbEcartsPrix = VerifPrixBlotter() ' modControlePrix
    ViderResultats ' modSorties -> comme ca jamais de vieux chiffres si ca plante
    CalerPeriode ' modMoteurPeriode
    InitBook ' modBook

    JouerPeriode
    EcrireResultats
    LancerSimu = BilanSimu(nbEcartsPrix)
End Function

' la boucle principale -> 1 tour = 1 seance et tout se passe a la cloture
' ordre d'une journee J
' 1 portage du cash au taux de J-1
' 2 PnL du stock de la veille
' 3 echeances puis trades du jour
' 4 topo -> reval du stock + delta par ssj
' 5 couverture selon la strat
' 6 valeur du book + controle PnL
Private Sub JouerPeriode()
    Dim lig As Long
    Dim pnlJour() As Double ' PnL options du jour (pf x composante) avec pf 0 = book
    Dim deltaSsj() As Double ' delta des options par ssj apres les mouvements du jour
    Dim portage As Double, pnlCouv As Double, frais As Double
    Dim valeurOptions As Double, valeurBook As Double, valeurPrec As Double

    ReDim deltaSsj(1 To g_nbSsj)
    For lig = g_ligDepart To g_ligFin
        Application.StatusBar = "Simulation : " & Format(JourSeance(lig), "dd/mm/yyyy") ' modSeance
        VerifSeance lig
        ReDim pnlJour(BOOK_TOTAL To g_nbPf, CP_DELTA To CP_OPTIONS)
        portage = 0
        pnlCouv = 0

        ' ce que le book herite de la veille (rien le 1er jour)
        If lig > g_ligDepart Then
            portage = PortageDuJour(lig)
            g_cash = g_cash + portage
            pnlCouv = PnLCouverture(lig) ' modCouverture
            PnLStockVeille lig, pnlJour ' modAttribution
        End If

        ' mouvements du jour J
        ReglerEcheances lig ' modInventaireEcheances
        PasserTradesDuJour lig, pnlJour ' modInventaireTrades
        valeurOptions = TopoJourJ(lig, deltaSsj) ' modInventaireReval
        frais = AjusterCouverture(lig, deltaSsj) ' modCouverture

        ' bilan du jour
        valeurBook = g_cash + valeurOptions + ValeurCouverture(lig) ' modCouverture
        If lig >= g_ligAffichage Then
            NoterJourAttrib lig, pnlJour, pnlCouv, frais, portage, valeurBook, valeurPrec ' modControlePnL
        End If
        valeurPrec = valeurBook
    Next lig
End Sub

' une seance rejouee doit avoir un taux + un spot et une vol > 0 pour chaque ssj
Private Sub VerifSeance(ByVal lig As Long)
    Dim k As Long, nom As String

    nom = shMarche.Name
    g_marche(lig, MA_TAUX) = NombreTable(g_marche, lig, MA_TAUX, nom) ' modOutils
    For k = 1 To g_nbSsj
        g_marche(lig, ColSpot(k)) = NombreTable(g_marche, lig, ColSpot(k), nom) ' modMapping
        g_marche(lig, ColVol(k, g_nbSsj)) = NombreTable(g_marche, lig, ColVol(k, g_nbSsj), nom) ' modMapping
        Exiger SpotSeance(lig, k) > 0 And VolSeance(lig, k) > 0, ERR_DONNEES, _
            nom & " ligne " & lig & " : spot et vol de " & g_ssj(k) & " doivent etre > 0." ' modSeance
    Next k
End Sub

' interets du cash de la veille au taux de la veille
Private Function PortageDuJour(ByVal lig As Long) As Double
    PortageDuJour = PortageCash(g_cash, g_marche(lig - 1, MA_TAUX), DateDiff("d", JourSeance(lig - 1), JourSeance(lig))) ' modFraisPortage + modSeance
End Function

' le moteur passe ses tableaux et les modules de sortie ecrivent les feuilles
Private Sub EcrireResultats()
    Dim posOptions() As Variant, nbOptions As Long, spotFin() As Double

    nbOptions = TablePosition(posOptions) ' modPosition
    SpotsFinaux spotFin ' modPosition
    EcrireJournal g_journal, g_nbJournal ' modSortieJournal
    EcrireAttribution g_attrib, g_nbAttrib, g_pf, g_nbPf ' modSortieAttribution
    EcrirePosition posOptions, nbOptions, g_ssj, g_nbSsj, g_posHedge, spotFin, g_cash ' modSortiePosition
    CalculScenarios posOptions, nbOptions, g_ssj, g_nbSsj, g_posHedge, spotFin ' modScenarios
End Sub

' phrase de bilan -> logs + statut + message de fin
Private Function BilanSimu(ByVal nbEcartsPrix As Long) As String
    Dim bilan As String

    bilan = g_nbAttrib & " seances du " & Format(JourSeance(g_ligAffichage), "dd/mm/yyyy") & " au " & _
        Format(JourSeance(g_ligFin), "dd/mm/yyyy") & ", strat " & g_strat & ", valeur finale du book " & _
        Format(g_attrib(g_nbAttrib, AT_VALEUR_BOOK), "#,##0.00") & " EUR, " & g_nbEcartsPnL & " jour(s) en ecart de controle PnL, " & _
        nbEcartsPrix & " ecart(s) de prix" ' modSeance
    If g_nbEcartsPnL > 0 Then
        NoterLog NIV_ALERTE, "LancerSimu", bilan ' modLogs
    Else
        NoterLog NIV_INFO, "LancerSimu", bilan
    End If
    MajStatut "E_Simu", bilan ' modParametres
    BilanSimu = "Simulation : " & bilan
End Function
