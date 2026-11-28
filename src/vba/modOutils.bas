Attribute VB_Name = "modOutils"
Option Explicit

' num de la derniere lg remplie d'une colonne
Public Function DerLigne(ByVal ws As Worksheet, ByVal col As Long) As Long
    DerLigne = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' num de la derniere col remplie d'une ligne
Public Function DerColonne(ByVal ws As Worksheet, ByVal lig As Long) As Long
    DerColonne = ws.Cells(lig, ws.Columns.Count).End(xlToLeft).Column
End Function

' col d'un titre dans la lg 1 d'un tableau sinon 0
Public Function ColTitre(ByRef table As Variant, ByVal titre As String) As Long
    Dim col As Long
    For col = 1 To UBound(table, 2)
        If CStr(table(LIG_TITRES, col)) = titre Then
            ColTitre = col
            Exit Function
        End If
    Next col
End Function

' position d'un nom dans une liste sinon 0
Public Function NumDansListe(ByVal nom As String, ByRef liste() As String, ByVal nbNoms As Long) As Long
    Dim i As Long
    For i = 1 To nbNoms
        If liste(i) = nom Then
            NumDansListe = i
            Exit Function
        End If
    Next i
End Function

' valeurs distinctes d'une col dans l'ordre ou on les croise -> renvoie le nb
Public Function ListeDistincte(ByRef table As Variant, ByVal col As Long, ByRef liste() As String) As Long
    Dim lig As Long, nb As Long, nom As String
    ReDim liste(1 To UBound(table, 1)) ' au pire 1 valeur par lg
    For lig = LIG_DEBUT To UBound(table, 1)
        nom = CStr(table(lig, col))
        If NumDansListe(nom, liste, nb) = 0 Then
            nb = nb + 1
            liste(nb) = nom
        End If
    Next lig
    ListeDistincte = nb
End Function

' nombre lu dans un tableau sinon erreur qui dit onglet + lg + col
Public Function NombreTable(ByRef table As Variant, ByVal lig As Long, ByVal col As Long, ByVal nomOnglet As String) As Double
    Dim valeur As Variant
    valeur = table(lig, col)
    Exiger Not IsEmpty(valeur) And IsNumeric(valeur), ERR_DONNEES, _
        nomOnglet & " ligne " & lig & ", colonne " & table(LIG_TITRES, col) & " : nombre attendu."
    NombreTable = CDbl(valeur)
End Function

' pareil pour une date
Public Function DateTable(ByRef table As Variant, ByVal lig As Long, ByVal col As Long, ByVal nomOnglet As String) As Date
    Dim valeur As Variant
    valeur = table(lig, col)
    Exiger IsDate(valeur), ERR_DONNEES, _
        nomOnglet & " ligne " & lig & ", colonne " & table(LIG_TITRES, col) & " : date attendue."
    DateTable = DateValue(CDate(valeur))
End Function

' somme d'une col d'un tableau sans la lg de titres
Public Function SommeColonne(ByRef table As Variant, ByVal col As Long) As Double
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(table, 1)
        SommeColonne = SommeColonne + table(lig, col)
    Next lig
End Function
