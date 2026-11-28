Attribute VB_Name = "modMoteur"
Option Explicit

' le moteur rejoue le book seance par seance, tout se passe a la cloture
' ordre d'une journee J
'   portage du cash au taux de J-1
'   PnL du stock de la veille (modAttribution)
'   echeances puis trades du jour (modInventaire)
'   topo -> reval du stock + delta par ssj
'   couverture selon la strat (modCouverture)
'   valeur du book + controle PnL

' etape 3 -> charge, verifie, rejoue la periode, ecrit les resultats. renvoie le bilan
Public Function LancerSimu() As String
    Dim nbEcartsPrix As Long

    VerifParam
    RecupParamSimu
    g_nbSsj = RecupMarche(g_marche, g_ssj)
    g_derTrade = RecupTrades(g_trades)
    RattacherTrades
    nbEcartsPrix = VerifPrixBlotter()
    ViderResultats ' comme ca jamais de vieux chiffres si ca plante
    CalerPeriode
    InitBook

    JouerPeriode
    EcrireResultats
    LancerSimu = BilanSimu(nbEcartsPrix)
End Function

' params de la simu lus 1 seule fois, VerifParam est passe avant
Private Sub RecupParamSimu()
    g_dateDebut = ParamDate("P_DateDebut")
    g_dateFin = ParamDate("P_DateFin")
    g_strat = ParamTexte("P_Strat")
    g_coutBp = ParamNombre("P_CoutTransac")
    g_tolPnL = ParamNombre("P_ToleranceControle")
    g_seuilDeltaCash = 0
    If g_strat = STRAT_BANDE Then
        g_seuilDeltaCash = ParamNombre("P_SeuilDeltaCash")
    End If
End Sub

' chaque trade -> son num de ssj (col de Marche) et son num de pf
Private Sub RattacherTrades()
    Dim t As Long

    ReDim g_ssjTrade(LIG_DEBUT To g_derTrade)
    ReDim g_pfTrade(LIG_DEBUT To g_derTrade)
    g_nbPf = ListeDistincte(g_trades, TR_PF, g_pf)
    For t = LIG_DEBUT To g_derTrade
        g_ssjTrade(t) = NumDansListe(CStr(g_trades(t, TR_SSJ)), g_ssj, g_nbSsj)
        Exiger g_ssjTrade(t) > 0, ERR_DONNEES, RefTrade(g_trades, t) & "sous-jacent '" & g_trades(t, TR_SSJ) & _
            "' absent de l'onglet " & shMarche.Name & "."
        g_pfTrade(t) = NumDansListe(CStr(g_trades(t, TR_PF)), g_pf, g_nbPf)
    Next t
End Sub

' fenetre de calcul -> lg de depart, 1re lg affichee, derniere lg
Private Sub CalerPeriode()
    Dim lig As Long, derLig As Long, depart As Date

    depart = PremierJourUtile()
    derLig = UBound(g_marche, 1)
    g_ligDepart = 0
    g_ligAffichage = 0
    g_ligFin = 0
    For lig = LIG_DEBUT To derLig
        If g_ligDepart = 0 And JourSeance(lig) >= depart Then
            g_ligDepart = lig
        End If
        If g_ligAffichage = 0 And JourSeance(lig) >= g_dateDebut Then
            g_ligAffichage = lig
        End If
        If JourSeance(lig) <= g_dateFin Then
            g_ligFin = lig
        End If
    Next lig
    Exiger g_ligAffichage > 0 And g_ligFin >= g_ligAffichage, ERR_PARAM, _
        "Aucune seance de marche entre le " & Format(g_dateDebut, "dd/mm/yyyy") & " et le " & Format(g_dateFin, "dd/mm/yyyy") & "."
    If g_dateFin > JourSeance(derLig) Then
        NoterLog NIV_ALERTE, "CalerPeriode", "Date de fin apres la derniere seance de marche : simulation arretee au " & _
            Format(JourSeance(derLig), "dd/mm/yyyy") & "."
    End If
    VerifTradesEnSeance
End Sub

' on part de la date de debut, ou du 1er trade s'il est plus vieux
' le book a une histoire -> stock, cash et hedge doivent deja etre justes au debut
Private Function PremierJourUtile() As Date
    Dim t As Long, depart As Date

    depart = g_dateDebut
    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) < depart Then
            depart = g_trades(t, TR_DATE)
        End If
    Next t
    PremierJourUtile = depart
End Function

' un trade de la periode doit tomber un jour cote, sinon on peut pas le passer
Private Sub VerifTradesEnSeance()
    Dim t As Long

    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) <= JourSeance(g_ligFin) Then
            Exiger LigSeance(g_trades(t, TR_DATE)) > 0, ERR_DONNEES, RefTrade(g_trades, t) & "pas de seance de marche le " & _
                Format(g_trades(t, TR_DATE), "dd/mm/yyyy") & "."
        End If
    Next t
End Sub

' lg d'une seance dans Marche, 0 si pas un jour cote
Private Function LigSeance(ByVal jour As Date) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(g_marche, 1)
        If JourSeance(lig) = jour Then
            LigSeance = lig
            Exit Function
        End If
    Next lig
End Function

' la boucle principale, 1 tour = 1 seance
Private Sub JouerPeriode()
    Dim lig As Long
    Dim pnlJour() As Double ' PnL options du jour (pf, composante), pf 0 = book
    Dim deltaSsj() As Double ' delta des options par ssj apres les mouvements du jour
    Dim portage As Double, pnlCouv As Double, frais As Double
    Dim valeurOptions As Double, valeurBook As Double, valeurPrec As Double

    ReDim deltaSsj(1 To g_nbSsj)
    For lig = g_ligDepart To g_ligFin
        Application.StatusBar = "Simulation : " & Format(JourSeance(lig), "dd/mm/yyyy")
        VerifSeance lig
        ReDim pnlJour(BOOK_TOTAL To g_nbPf, CP_DELTA To CP_OPTIONS)
        portage = 0
        pnlCouv = 0

        ' ce que le book herite de la veille, rien le 1er jour
        If lig > g_ligDepart Then
            portage = PortageDuJour(lig)
            g_cash = g_cash + portage
            pnlCouv = PnLCouverture(lig)
            PnLStockVeille lig, pnlJour
        End If

        ' mouvements du jour J
        ReglerEcheances lig
        PasserTradesDuJour lig, pnlJour
        valeurOptions = TopoJourJ(lig, deltaSsj)
        frais = AjusterCouverture(lig, deltaSsj)

        ' bilan du jour
        valeurBook = g_cash + valeurOptions + ValeurCouverture(lig)
        If lig >= g_ligAffichage Then
            NoterJourAttrib lig, pnlJour, pnlCouv, frais, portage, valeurBook, valeurPrec
        End If
        valeurPrec = valeurBook
    Next lig
End Sub

' une seance rejouee doit avoir un taux, et un spot + une vol > 0 pour chaque ssj
Private Sub VerifSeance(ByVal lig As Long)
    Dim k As Long, nom As String

    nom = shMarche.Name
    g_marche(lig, MA_TAUX) = NombreTable(g_marche, lig, MA_TAUX, nom)
    For k = 1 To g_nbSsj
        g_marche(lig, ColSpot(k)) = NombreTable(g_marche, lig, ColSpot(k), nom)
        g_marche(lig, ColVol(k, g_nbSsj)) = NombreTable(g_marche, lig, ColVol(k, g_nbSsj), nom)
        Exiger SpotSeance(lig, k) > 0 And VolSeance(lig, k) > 0, ERR_DONNEES, _
            nom & " ligne " & lig & " : spot et vol de " & g_ssj(k) & " doivent etre > 0."
    Next k
End Sub

' interets du cash de la veille, au taux de la veille
Private Function PortageDuJour(ByVal lig As Long) As Double
    PortageDuJour = PortageCash(g_cash, g_marche(lig - 1, MA_TAUX), DateDiff("d", JourSeance(lig - 1), JourSeance(lig)))
End Function

' le moteur passe ses tableaux, les modules de sortie ecrivent les feuilles
Private Sub EcrireResultats()
    Dim posOptions() As Variant, nbOptions As Long, spotFin() As Double

    nbOptions = TablePosition(posOptions)
    SpotsFinaux spotFin
    EcrireJournal g_journal, g_nbJournal
    EcrireAttribution g_attrib, g_nbAttrib, g_pf, g_nbPf
    EcrirePosition posOptions, nbOptions, g_ssj, g_nbSsj, g_posHedge, spotFin, g_cash
    CalculScenarios posOptions, nbOptions, g_ssj, g_nbSsj, g_posHedge, spotFin
End Sub

' phrase de bilan -> logs, statut et message de fin
Private Function BilanSimu(ByVal nbEcartsPrix As Long) As String
    Dim bilan As String

    bilan = g_nbAttrib & " seances du " & Format(JourSeance(g_ligAffichage), "dd/mm/yyyy") & " au " & _
        Format(JourSeance(g_ligFin), "dd/mm/yyyy") & ", strat " & g_strat & ", valeur finale du book " & _
        Format(g_attrib(g_nbAttrib, AT_VALEUR_BOOK), "#,##0.00") & " EUR, " & g_nbEcartsPnL & " jour(s) en ecart de controle PnL, " & _
        nbEcartsPrix & " ecart(s) de prix"
    If g_nbEcartsPnL > 0 Then
        NoterLog NIV_ALERTE, "LancerSimu", bilan
    Else
        NoterLog NIV_INFO, "LancerSimu", bilan
    End If
    MajStatut "E_Simu", bilan
    BilanSimu = "Simulation : " & bilan
End Function
