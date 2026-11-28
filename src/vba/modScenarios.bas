Attribute VB_Name = "modScenarios"
Option Explicit

' ============================================================
' modScenarios : matrices spot x vol a la date finale
' Le book est revalorise en entier sous chaque couple de chocs (spot en %, vol en points
' avec un plancher). La matrice donne le PnL par rapport a la situation de base,
' couverture incluse : 1 matrice pour le book total + 1 par ssj
' Les grilles de chocs viennent de la feuille Parametres, leur taille n'est pas figee
' ============================================================

' Calcule les matrices a partir de la position finale du moteur, puis les ecrit
Public Sub CalculScenarios(ByRef pos() As Variant, ByVal nbOptions As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double)
    Dim chocsSpot As Variant, chocsVol As Variant, plancherVol As Double
    Dim pnl() As Double             ' (ssj, choc spot, choc vol), ssj 0 = book total
    Dim n As Long, k As Long, i As Long, j As Long

    chocsSpot = RecupChocs("P_ChocsSpot")
    chocsVol = RecupChocs("P_ChocsVol")
    plancherVol = ParamNombre("P_PlancherVol")
    ReDim pnl(BOOK_TOTAL To nbSsj, 1 To UBound(chocsSpot), 1 To UBound(chocsVol))

    ' Les options : reval complete de chaque ligne sous chaque couple de chocs
    For n = 1 To nbOptions
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj)
        For i = 1 To UBound(chocsSpot)
            For j = 1 To UBound(chocsVol)
                pnl(k, i, j) = pnl(k, i, j) + PnLOptionChoquee(pos, n, chocsSpot(i), chocsVol(j), plancherVol)
            Next j
        Next i
    Next n

    ' La couverture ne reagit qu'au spot. Le book total = somme des ssj (tous choques dans le meme sens)
    For k = 1 To nbSsj
        For i = 1 To UBound(chocsSpot)
            For j = 1 To UBound(chocsVol)
                pnl(k, i, j) = pnl(k, i, j) + posHedge(k) * spotFin(k) * chocsSpot(i)
                pnl(BOOK_TOTAL, i, j) = pnl(BOOK_TOTAL, i, j) + pnl(k, i, j)
            Next j
        Next i
    Next k

    EcrireScenarios pnl, chocsSpot, chocsVol, ssj, nbSsj
End Sub

' PnL d'une ligne d'options si le spot bouge de chocSpot (en %) et la vol de chocVolPts (en points)
' La vol choquee ne descend pas sous le plancher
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

' Titre de colonne d'un choc de vol : "+5 pts", "-10 pts", "0 pts"
Private Function LibelleChocVol(ByVal chocVolPts As Double) As String
    LibelleChocVol = CStr(chocVolPts) & " pts"
    If chocVolPts > 0 Then
        LibelleChocVol = "+" & LibelleChocVol
    End If
End Function

' Ecrit les matrices les unes sous les autres : book total d'abord, puis chaque ssj
' 1 bloc = 1 lig de titre + 1 lig de chocs de vol + 1 lig par choc de spot + 1 lig vide
Private Sub EcrireScenarios(ByRef pnl() As Double, ByRef chocsSpot As Variant, ByRef chocsVol As Variant, _
    ByRef ssj() As String, ByVal nbSsj As Long)
    Dim feuille() As Variant, nbSpot As Long, nbVol As Long, hauteurBloc As Long
    Dim k As Long, i As Long, j As Long, haut As Long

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
        feuille(haut + 1, 1) = "Spot \ Vol"
        For j = 1 To nbVol
            feuille(haut + 1, j + 1) = LibelleChocVol(chocsVol(j))
        Next j
        For i = 1 To nbSpot
            feuille(haut + 1 + i, 1) = chocsSpot(i)
            For j = 1 To nbVol
                feuille(haut + 1 + i, j + 1) = pnl(k, i, j)
            Next j
        Next i
    Next k

    With shScenarios
        .Cells(1, 1).Resize(UBound(feuille, 1), nbVol + 1).Value = feuille
        For k = BOOK_TOTAL To nbSsj
            haut = k * hauteurBloc + 1
            .Cells(haut, 1).Font.Bold = True
            EnteteTableau .Cells(haut + 1, 1).Resize(1, nbVol + 1)
            .Cells(haut + 2, 1).Resize(nbSpot, 1).NumberFormat = "+0.0%;-0.0%;0%"
            .Cells(haut + 2, 2).Resize(nbSpot, nbVol).NumberFormat = "#,##0"
            CouleurGainPerte .Cells(haut + 2, 2).Resize(nbSpot, nbVol)
        Next k
        .Cells(1, 2).Resize(1, nbVol).EntireColumn.ColumnWidth = 14
        .Columns(1).ColumnWidth = 14
    End With
End Sub
