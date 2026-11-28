Attribute VB_Name = "modAttribution"
Option Explicit

' PnL du jour sur le stock de la veille
' on revalorise chaque option avec le marche de J (PnL reel) et on l'explique
' avec les grecques de J-1. ce que les 5 grecques expliquent pas = residuel
Public Sub PnLStockVeille(ByVal lig As Long, ByRef pnlJour() As Double)
    Dim t As Long, c As Long
    Dim comp(CP_DELTA To CP_OPTIONS) As Double

    For t = LIG_DEBUT To g_derTrade
        If g_qteRest(t) <> 0 Then
            ExpliquerOption t, lig, comp
            For c = CP_DELTA To CP_OPTIONS
                AjouterPnL pnlJour, g_pfTrade(t), c, comp(c)
            Next c
        End If
    Next t
End Sub

' les 7 composantes du PnL du jour pour 1 option en stock
Private Sub ExpliquerOption(ByVal t As Long, ByVal lig As Long, ByRef comp() As Double)
    Dim k As Long, c As Long, qte As Double, nbJours As Long
    Dim dSpot As Double, dVolPts As Double, dTauxPct As Double

    k = g_ssjTrade(t)
    qte = g_qteRest(t)
    nbJours = DateDiff("d", JourSeance(lig - 1), JourSeance(lig))
    dSpot = SpotSeance(lig, k) - SpotSeance(lig - 1, k)
    dVolPts = (VolSeance(lig, k) - VolSeance(lig - 1, k)) * PTS_PAR_UNITE
    dTauxPct = (g_marche(lig, MA_TAUX) - g_marche(lig - 1, MA_TAUX)) * PTS_PAR_UNITE

    comp(CP_DELTA) = qte * g_grecPrec(t, CP_DELTA) * dSpot
    comp(CP_GAMMA) = qte * g_grecPrec(t, CP_GAMMA) * dSpot * dSpot / 2
    comp(CP_VEGA) = qte * g_grecPrec(t, CP_VEGA) * dVolPts
    comp(CP_THETA) = qte * g_grecPrec(t, CP_THETA) * nbJours
    comp(CP_RHO) = qte * g_grecPrec(t, CP_RHO) * dTauxPct
    comp(CP_OPTIONS) = qte * (PrixOption(t, lig) - g_prixPrec(t)) ' PnL reel
    comp(CP_RESIDUEL) = comp(CP_OPTIONS)
    For c = CP_DELTA To CP_RHO
        comp(CP_RESIDUEL) = comp(CP_RESIDUEL) - comp(c)
    Next c
End Sub

' cumule un montant sur le pf et sur le book
Public Sub AjouterPnL(ByRef pnlJour() As Double, ByVal p As Long, ByVal composante As Long, ByVal montant As Double)
    pnlJour(p, composante) = pnlJour(p, composante) + montant
    pnlJour(BOOK_TOTAL, composante) = pnlJour(BOOK_TOTAL, composante) + montant
End Sub

' lg d'attribution du jour + controle du sujet
' options + couverture - frais + portage doit valoir la variation de valeur du book
Public Sub NoterJourAttrib(ByVal lig As Long, ByRef pnlJour() As Double, ByVal pnlCouv As Double, ByVal frais As Double, _
    ByVal portage As Double, ByVal valeurBook As Double, ByVal valeurPrec As Double)
    Dim n As Long, c As Long, p As Long, total As Double, variation As Double

    n = lig - g_ligAffichage + 1
    total = pnlJour(BOOK_TOTAL, CP_OPTIONS) + pnlCouv - frais + portage
    variation = valeurBook - valeurPrec

    g_attrib(n, AT_DATE) = JourSeance(lig)
    g_attrib(n, AT_COUVERTURE) = pnlCouv
    g_attrib(n, AT_FRAIS) = -frais
    g_attrib(n, AT_PORTAGE) = portage
    g_attrib(n, AT_TOTAL) = total
    g_attrib(n, AT_VARIATION) = variation
    g_attrib(n, AT_ECART) = total - variation
    g_attrib(n, AT_CONTROLE) = StatutControle(total - variation)
    g_attrib(n, AT_VALEUR_BOOK) = valeurBook
    For c = CP_DELTA To CP_OPTIONS
        g_attrib(n, AT_DATE + c) = pnlJour(BOOK_TOTAL, c)
        For p = 1 To g_nbPf
            g_attrib(n, ColAttribPf(p, c)) = pnlJour(p, c)
        Next p
    Next c
End Sub

' OK ou ECART selon la tolerance, et on compte les jours en ecart
Private Function StatutControle(ByVal ecart As Double) As String
    If Abs(ecart) > g_tolPnL Then
        StatutControle = STATUT_ECART
        g_nbEcartsPnL = g_nbEcartsPnL + 1
    Else
        StatutControle = STATUT_OK
    End If
End Function
