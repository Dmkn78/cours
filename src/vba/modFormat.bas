Attribute VB_Name = "modFormat"
Option Explicit
Option Private Module

' on efface tout sur une feuille de resultats avant de la reecrire
Public Sub ViderFeuille(ByVal ws As Worksheet)
    ws.Cells.Clear
End Sub

' en-tete de tableau -> gras, fond gris, bordures fines
' vient de l'enregistreur de macros, nettoye des Select
Public Sub EnteteTableau(ByVal zone As Range)
    With zone
        .Font.Bold = True
        .Font.ColorIndex = 1
        .Interior.ColorIndex = 15
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .HorizontalAlignment = xlCenter
    End With
End Sub

' ligne de total -> gras + trait au dessus
Public Sub LigneTotal(ByVal zone As Range)
    zone.Font.Bold = True
    zone.Borders(xlEdgeTop).LineStyle = xlContinuous
    zone.Borders(xlEdgeTop).Weight = xlThin
End Sub

' gains en vert, pertes en rouge
Public Sub CouleurGainPerte(ByVal zone As Range)
    zone.FormatConditions.Delete
    With zone.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="0")
        .Interior.ColorIndex = 35
    End With
    With zone.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="0")
        .Interior.ColorIndex = 38
    End With
End Sub
