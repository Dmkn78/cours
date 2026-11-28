Attribute VB_Name = "modParam"
Option Explicit
Option Private Module

' 1 param = 1 plage nommee P_xxx sur la feuille Parametres
Public Function LireParam(ByVal nomPlage As String) As Variant
    LireParam = shParam.Range(nomPlage).Value
End Function

' param date, sans l'heure
Public Function ParamDate(ByVal nomPlage As String) As Date
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger IsDate(valeur), ERR_PARAM, nomPlage & " : une date est attendue."
    ParamDate = DateValue(CDate(valeur))
End Function

' param nombre >= 0, une cellule vide n'est pas un zero
Public Function ParamNombre(ByVal nomPlage As String) As Double
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger Not IsEmpty(valeur), ERR_PARAM, nomPlage & " : valeur manquante."
    Exiger IsNumeric(valeur), ERR_PARAM, nomPlage & " : un nombre est attendu."
    Exiger CDbl(valeur) >= 0, ERR_PARAM, nomPlage & " : la valeur ne peut pas etre negative."
    ParamNombre = CDbl(valeur)
End Function

' param texte sans les espaces autour
Public Function ParamTexte(ByVal nomPlage As String) As String
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger Not IsError(valeur), ERR_PARAM, nomPlage & " : cellule en erreur."
    ParamTexte = Trim(CStr(valeur))
End Function

' maj d'une cellule de statut sur Parametres (E_Marche, E_Blotter, E_Simu, E_Rapport)
Public Sub MajStatut(ByVal nomPlage As String, ByVal texte As String)
    shParam.Range(nomPlage).Value = Format(Now, "dd/mm/yyyy hh:mm") & " - " & texte
End Sub
