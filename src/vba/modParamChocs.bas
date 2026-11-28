Attribute VB_Name = "modParamChocs"
Option Explicit
Option Private Module

' les 2 grilles de chocs, verif ici pour pas planter a la fin de la simu
Public Sub VerifChocs()
    Dim chocs As Variant, i As Long

    chocs = RecupChocs("P_ChocsSpot")
    For i = 1 To UBound(chocs)
        Exiger chocs(i) > -1, ERR_PARAM, "P_ChocsSpot : choc no " & i & " <= -100 %, le spot choque doit rester > 0."
    Next i
    chocs = RecupChocs("P_ChocsVol")
End Sub

' grille de chocs -> de la 1re cellule nommee jusqu'a la derniere remplie de la lg
' du coup on peut ajouter ou enlever des chocs
Public Function RecupChocs(ByVal nomPlage As String) As Variant
    Dim depart As Range, nb As Long, i As Long
    Dim chocs() As Double, valeur As Variant

    Set depart = shParam.Range(nomPlage).Cells(1, 1)
    nb = DerColonne(shParam, depart.Row) - depart.Column + 1
    Exiger nb >= 1, ERR_PARAM, nomPlage & " : aucun choc renseigne."
    ReDim chocs(1 To nb)
    For i = 1 To nb
        valeur = depart.Offset(0, i - 1).Value
        Exiger Not IsEmpty(valeur), ERR_PARAM, nomPlage & " : choc no " & i & " vide (pas de trou dans la grille)."
        Exiger IsNumeric(valeur), ERR_PARAM, nomPlage & " : choc no " & i & " non numerique."
        chocs(i) = CDbl(valeur)
    Next i
    RecupChocs = chocs
End Function
