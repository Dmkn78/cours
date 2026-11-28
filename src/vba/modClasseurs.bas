Attribute VB_Name = "modClasseurs"
Option Explicit
Option Private Module

' un classeur de ce nom est deja ouvert ?
Public Function ClasseurOuvert(ByVal nom As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase(wb.Name) = LCase(nom) Then
            ClasseurOuvert = True
            Exit Function
        End If
    Next wb
End Function

' feuille d'un fichier source par son nom d'onglet
Private Function FeuilleSource(ByVal wb As Workbook, ByVal nomOnglet As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nomOnglet Then
            Set FeuilleSource = ws
            Exit Function
        End If
    Next ws
    Err.Raise ERR_FICHIER, "VBQ", "Onglet '" & nomOnglet & "' introuvable dans " & wb.Name
End Function

' tout le tableau d'un onglet source en 1 lecture, titres compris
Public Function TableOnglet(ByVal wb As Workbook, ByVal nomOnglet As String) As Variant
    Dim ws As Worksheet, derLig As Long, derCol As Long

    Set ws = FeuilleSource(wb, nomOnglet)
    derLig = DerLigne(ws, 1)
    derCol = DerColonne(ws, LIG_TITRES)
    Exiger derLig >= LIG_DEBUT And derCol >= 2, ERR_DONNEES, "Onglet '" & nomOnglet & "' vide dans " & wb.Name
    TableOnglet = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(derLig, derCol)).Value
End Function
