Attribute VB_Name = "modParametres"
Option Explicit

' 1 param = 1 plage nommee P_xxx sur la feuille Parametres
Public Function LireParam(ByVal nomPlage As String) As Variant
    LireParam = shParam.Range(nomPlage).Value
End Function

' param date sans l'heure
Public Function ParamDate(ByVal nomPlage As String) As Date
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger IsDate(valeur), ERR_PARAM, nomPlage & " : une date est attendue."
    ParamDate = DateValue(CDate(valeur))
End Function

' param nombre >= 0 -> une cellule vide n'est pas un zero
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

' maj d'une cellule de statut sur Parametres (E_Marche / E_Blotter / E_Simu / E_Rapport)
Public Sub MajStatut(ByVal nomPlage As String, ByVal texte As String)
    shParam.Range(nomPlage).Value = Format(Now, "dd/mm/yyyy hh:mm") & " - " & texte
End Sub

' verif de tous les params avant la simu -> on s'arrete au 1er faux
Public Sub VerifParam()
    Exiger ParamDate("P_DateFin") > ParamDate("P_DateDebut"), ERR_PARAM, _
        "La date de fin doit etre apres la date de debut."
    VerifStrat
    Exiger ParamNombre("P_CoutTransac") < BP_PAR_UNITE, ERR_PARAM, "P_CoutTransac : en bp, donc < 10000."
    Exiger ParamNombre("P_TolerancePrix") > 0, ERR_PARAM, "P_TolerancePrix : la tolerance doit etre > 0."
    Exiger ParamNombre("P_ToleranceControle") > 0, ERR_PARAM, "P_ToleranceControle : la tolerance doit etre > 0."
    Exiger ParamNombre("P_PlancherVol") > 0, ERR_PARAM, "P_PlancherVol : le plancher de vol doit etre > 0."
    VerifChocs ' modParametresChocs
End Sub

' la strat doit etre une des 3 + le seuil sert que pour la bande
Private Sub VerifStrat()
    Dim strat As String

    strat = ParamTexte("P_Strat")
    Exiger strat = STRAT_QUOTIDIENNE Or strat = STRAT_HEBDO Or strat = STRAT_BANDE, ERR_PARAM, _
        "Strategie inconnue : '" & strat & "' (choisir dans la liste)."
    If strat = STRAT_BANDE Then
        Exiger ParamNombre("P_SeuilDeltaCash") > 0, ERR_PARAM, "P_SeuilDeltaCash : le seuil doit etre > 0."
    End If
End Sub
