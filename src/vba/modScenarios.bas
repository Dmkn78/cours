Attribute VB_Name = "modScenarios"
Option Explicit

' matrices spot x vol a la date finale
' tout le book est revalorise sous chaque couple de chocs, PnL vs la base, couverture incluse
' 1 matrice pour le book + 1 par ssj. la taille des grilles est pas figee
Public Sub CalculScenarios(ByRef pos() As Variant, ByVal nbOptions As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double)
    Dim chocsSpot As Variant, chocsVol As Variant
    Dim pnl() As Double ' (ssj, choc spot, choc vol), ssj 0 = book

    chocsSpot = RecupChocs("P_ChocsSpot")
    chocsVol = RecupChocs("P_ChocsVol")
    ReDim pnl(BOOK_TOTAL To nbSsj, 1 To UBound(chocsSpot), 1 To UBound(chocsVol))

    ChoquerOptions pnl, pos, nbOptions, ssj, nbSsj, chocsSpot, chocsVol
    ChoquerCouverture pnl, nbSsj, posHedge, spotFin, chocsSpot, chocsVol
    EcrireScenarios pnl, chocsSpot, chocsVol, ssj, nbSsj
End Sub

' reval complete de chaque option sous chaque couple de chocs
Private Sub ChoquerOptions(ByRef pnl() As Double, ByRef pos() As Variant, ByVal nbOptions As Long, _
    ByRef ssj() As String, ByVal nbSsj As Long, ByRef chocsSpot As Variant, ByRef chocsVol As Variant)
    Dim n As Long, k As Long, i As Long, j As Long, plancherVol As Double

    plancherVol = ParamNombre("P_PlancherVol")
    For n = 1 To nbOptions
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj)
        For i = 1 To UBound(chocsSpot)
            For j = 1 To UBound(chocsVol)
                pnl(k, i, j) = pnl(k, i, j) + PnLOptionChoquee(pos, n, chocsSpot(i), chocsVol(j), plancherVol)
            Next j
        Next i
    Next n
End Sub

' la couverture reagit qu'au spot. le book = somme des ssj, tous choques dans le meme sens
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
        volChoc, CStr(pos(n, PO_TYPE)))
    PnLOptionChoquee = pos(n, PO_QTE) * (prixChoc - pos(n, PO_PRIX))
End Function

' titre de col d'un choc de vol -> "+5 pts", "-10 pts", "0 pts"
Private Function LibelleChocVol(ByVal chocVolPts As Double) As String
    LibelleChocVol = CStr(chocVolPts) & " pts"
    If chocVolPts > 0 Then
        LibelleChocVol = "+" & LibelleChocVol
    End If
End Function

' les matrices les unes sous les autres, le book d'abord puis chaque ssj
' 1 bloc = 1 lg de titre + 1 lg de chocs de vol + 1 lg par choc de spot + 1 lg vide
Private Sub EcrireScenarios(ByRef pnl() As Double, ByRef chocsSpot As Variant, ByRef chocsVol As Variant, _
    ByRef ssj() As String, ByVal nbSsj As Long)
    Dim feuille() As Variant, nbSpot As Long, nbVol As Long, hauteurBloc As Long
    Dim k As Long, haut As Long

    nbSpot = UBound(chocsSpot)
    nbVol = UBound(chocsVol)
    hauteurBloc = nbSpot + 3
    ReDim feuille(1 To (nbSsj + 1) * hauteurBloc, 1 To nbVol + 1)
    For k = BOOK_TOTAL To nbSsj
        haut = k * hauteurBloc + 1
        If k = BOOK_TOTAL Then
            feuille(haut, 1) = "BOOK TOTAL - PnL vs base (EUR), couverture incluse"
        Else
            feuille(haut, 1) = ssj(k) & " - PnL vs base (EUR), couverture incluse"
        End If
        RemplirMatrice feuille, haut, pnl, k, chocsSpot, chocsVol
    Next k

    shScenarios.Cells(1, 1).Resize(UBound(feuille, 1), nbVol + 1).Value = feuille
    For k = BOOK_TOTAL To nbSsj
        FormatMatrice k * hauteurBloc + 1, nbSpot, nbVol
    Next k
    shScenarios.Cells(1, 1).Resize(1, nbVol + 1).EntireColumn.ColumnWidth = 14
End Sub

' 1 matrice dans le tableau de la feuille -> chocs de vol en haut, chocs de spot a gauche
Private Sub RemplirMatrice(ByRef feuille() As Variant, ByVal haut As Long, ByRef pnl() As Double, ByVal k As Long, _
    ByRef chocsSpot As Variant, ByRef chocsVol As Variant)
    Dim i As Long, j As Long

    feuille(haut + 1, 1) = "Spot \ Vol"
    For j = 1 To UBound(chocsVol)
        feuille(haut + 1, j + 1) = LibelleChocVol(chocsVol(j))
    Next j
    For i = 1 To UBound(chocsSpot)
        feuille(haut + 1 + i, 1) = chocsSpot(i)
        For j = 1 To UBound(chocsVol)
            feuille(haut + 1 + i, j + 1) = pnl(k, i, j)
        Next j
    Next i
End Sub

' titre en gras, en-tete, formats, vert / rouge
Private Sub FormatMatrice(ByVal haut As Long, ByVal nbSpot As Long, ByVal nbVol As Long)
    With shScenarios
        .Cells(haut, 1).Font.Bold = True
        EnteteTableau .Cells(haut + 1, 1).Resize(1, nbVol + 1)
        .Cells(haut + 2, 1).Resize(nbSpot, 1).NumberFormat = "+0.0%;-0.0%;0%"
        .Cells(haut + 2, 2).Resize(nbSpot, nbVol).NumberFormat = "#,##0"
        CouleurGainPerte .Cells(haut + 2, 2).Resize(nbSpot, nbVol)
    End With
End Sub
