Attribute VB_Name = "modRapportCopie"
Option Explicit
Option Private Module

' tout le tableau d'une feuille de resultats en 1 lecture, titres compris
Public Function TableFeuille(ByVal ws As Worksheet) As Variant
    TableFeuille = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(DerLigne(ws, 1), DerColonne(ws, LIG_TITRES))).Value
End Function

' zone nommee du template -> c'est la qu'on ecrit, peu importe le nom ou la place de l'onglet
Public Function ZoneRapport(ByVal wb As Workbook, ByVal nomZone As String) As Range
    Dim n As Name
    For Each n In wb.Names
        If n.Name = nomZone Then
            Set ZoneRapport = n.RefersToRange
            Exit Function
        End If
    Next n
    Err.Raise ERR_FICHIER, "VBQ", "Zone nommee '" & nomZone & "' absente du template de rapport."
End Function

' recopie un onglet de resultats dans le rapport -> valeurs, formats, largeurs de col
' collage special comme a la main, donc ni formule ni lien
Public Sub CopierVersRapport(ByVal feuille As Worksheet, ByVal ancre As Range)
    feuille.UsedRange.Copy
    ancre.PasteSpecial Paste:=xlPasteValues
    ancre.PasteSpecial Paste:=xlPasteFormats
    ancre.PasteSpecial Paste:=xlPasteColumnWidths
    Application.CutCopyMode = False
End Sub
