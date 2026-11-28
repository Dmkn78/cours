Attribute VB_Name = "modPlages"
Option Explicit
Option Private Module

' num de la derniere lg remplie d'une colonne
Public Function DerLigne(ByVal ws As Worksheet, ByVal col As Long) As Long
    DerLigne = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' num de la derniere col remplie d'une ligne
Public Function DerColonne(ByVal ws As Worksheet, ByVal lig As Long) As Long
    DerColonne = ws.Cells(lig, ws.Columns.Count).End(xlToLeft).Column
End Function

' col d'un titre dans la lg 1 d'un tableau, 0 si absent
Public Function ColTitre(ByRef table As Variant, ByVal titre As String) As Long
    Dim col As Long
    For col = 1 To UBound(table, 2)
        If CStr(table(LIG_TITRES, col)) = titre Then
            ColTitre = col
            Exit Function
        End If
    Next col
End Function
