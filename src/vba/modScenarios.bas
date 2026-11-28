Attribute VB_Name = "modScenarios"
Option Explicit

' matrices spot x vol a la date finale
' tout le book est revalorise sous chaque couple de chocs -> PnL vs la base avec la couverture
' 1 matrice pour le book + 1 par ssj. la taille des grilles est pas figee
Public Sub CalculScenarios(ByRef pos() As Variant, ByVal nbOptions As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double)
    Dim chocsSpot As Variant, chocsVol As Variant
    Dim pnl() As Double ' (ssj x choc spot x choc vol) avec ssj 0 = book

    chocsSpot = RecupChocs("P_ChocsSpot") ' modParametresChocs
    chocsVol = RecupChocs("P_ChocsVol")
    ReDim pnl(BOOK_TOTAL To nbSsj, 1 To UBound(chocsSpot), 1 To UBound(chocsVol))

    ChoquerOptions pnl, pos, nbOptions, ssj, nbSsj, chocsSpot, chocsVol
    ChoquerCouverture pnl, nbSsj, posHedge, spotFin, chocsSpot, chocsVol
    EcrireScenarios pnl, chocsSpot, chocsVol, ssj, nbSsj ' modSortieScenarios
End Sub

' reval complete de chaque option sous chaque couple de chocs
Private Sub ChoquerOptions(ByRef pnl() As Double, ByRef pos() As Variant, ByVal nbOptions As Long, _
    ByRef ssj() As String, ByVal nbSsj As Long, ByRef chocsSpot As Variant, ByRef chocsVol As Variant)
    Dim n As Long, k As Long, i As Long, j As Long, plancherVol As Double

    plancherVol = ParamNombre("P_PlancherVol") ' modParametres
    For n = 1 To nbOptions
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj) ' modOutils
        For i = 1 To UBound(chocsSpot)
            For j = 1 To UBound(chocsVol)
                pnl(k, i, j) = pnl(k, i, j) + PnLOptionChoquee(pos, n, chocsSpot(i), chocsVol(j), plancherVol)
            Next j
        Next i
    Next n
End Sub

' la couverture reagit qu'au spot. le book = somme des ssj tous choques dans le meme sens
Private Sub ChoquerCouverture(ByRef pnl() As Double, ByVal nbSsj As Long, ByRef posHedge() As Double, _
    ByRef spotFin() As Double, ByRef chocsSpot As Variant, ByRef chocsVol As Variant)
    Dim k As Long, i As Long, j As Long

    For k = 1 To nbSsj
        For i = 1 To UBound(chocsSpot)
            For j = 1 To UBound(chocsVol)
                pnl(k, i, j) = pnl(k, i, j) + posHedge(k) * spotFin(k) * chocsSpot(i)
                pnl(BOOK_TOTAL, i, j) = pnl(BOOK_TOTAL, i, j) + pnl(k, i, j)
            Next j
        Next i
    Next k
End Sub

' PnL d'une option si le spot bouge de chocSpot (en %) et la vol de chocVolPts (en points)
' la vol choquee descend pas sous le plancher
Private Function PnLOptionChoquee(ByRef pos() As Variant, ByVal n As Long, ByVal chocSpot As Double, _
    ByVal chocVolPts As Double, ByVal plancherVol As Double) As Double
    Dim spotChoc As Double, volChoc As Double, prixChoc As Double

    spotChoc = pos(n, PO_SPOT) * (1 + chocSpot)
    volChoc = pos(n, PO_VOL) + chocVolPts / PTS_PAR_UNITE
    If volChoc < plancherVol Then
        volChoc = plancherVol
    End If
    prixChoc = BS_Prix(spotChoc, pos(n, PO_STRIKE), pos(n, PO_MAT_JOURS) / J_PAR_AN, pos(n, PO_TAUX), _
        volChoc, CStr(pos(n, PO_TYPE))) ' modBS
    PnLOptionChoquee = pos(n, PO_QTE) * (prixChoc - pos(n, PO_PRIX))
End Function
