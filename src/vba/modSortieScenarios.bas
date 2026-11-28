Attribute VB_Name = "modSortieScenarios"
Option Explicit

' les matrices les unes sous les autres -> le book d'abord puis chaque ssj
' 1 bloc = 1 lg de titre + 1 lg de chocs de vol + 1 lg par choc de spot + 1 lg vide
Public Sub EcrireScenarios(ByRef pnl() As Double, ByRef chocsSpot As Variant, ByRef chocsVol As Variant, _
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

' titre de col d'un choc de vol -> "+5 pts" ou "-10 pts" ou "0 pts"
Private Function LibelleChocVol(ByVal chocVolPts As Double) As String
    LibelleChocVol = CStr(chocVolPts) & " pts"
    If chocVolPts > 0 Then
        LibelleChocVol = "+" & LibelleChocVol
    End If
End Function

' 1 matrice dans le tableau de la feuille -> chocs de vol en haut + chocs de spot a gauche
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

' titre en gras + en-tete + formats + vert / rouge
Private Sub FormatMatrice(ByVal haut As Long, ByVal nbSpot As Long, ByVal nbVol As Long)
    With shScenarios
        .Cells(haut, 1).Font.Bold = True
        EnteteTableau .Cells(haut + 1, 1).Resize(1, nbVol + 1) ' modFormat
        .Cells(haut + 2, 1).Resize(nbSpot, 1).NumberFormat = "+0.0%;-0.0%;0%"
        .Cells(haut + 2, 2).Resize(nbSpot, nbVol).NumberFormat = "#,##0"
        CouleurGainPerte .Cells(haut + 2, 2).Resize(nbSpot, nbVol) ' modFormat
    End With
End Sub
