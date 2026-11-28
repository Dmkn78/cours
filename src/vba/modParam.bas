Attribute VB_Name = "modParam"
Option Explicit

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

' verif de tous les params avant la simu, on s'arrete au 1er faux
Public Sub VerifParam()
    Exiger ParamDate("P_DateFin") > ParamDate("P_DateDebut"), ERR_PARAM, _
        "La date de fin doit etre apres la date de debut."
    VerifStrat
    Exiger ParamNombre("P_CoutTransac") < BP_PAR_UNITE, ERR_PARAM, "P_CoutTransac : en bp, donc < 10000."
    Exiger ParamNombre("P_TolerancePrix") > 0, ERR_PARAM, "P_TolerancePrix : la tolerance doit etre > 0."
    Exiger ParamNombre("P_ToleranceControle") > 0, ERR_PARAM, "P_ToleranceControle : la tolerance doit etre > 0."
    Exiger ParamNombre("P_PlancherVol") > 0, ERR_PARAM, "P_PlancherVol : le plancher de vol doit etre > 0."
    VerifChocs
End Sub

' la strat doit etre une des 3, le seuil ne sert que pour la bande
Private Sub VerifStrat()
    Dim strat As String

    strat = ParamTexte("P_Strat")
    Exiger strat = STRAT_QUOTIDIENNE Or strat = STRAT_HEBDO Or strat = STRAT_BANDE, ERR_PARAM, _
        "Strategie inconnue : '" & strat & "' (choisir dans la liste)."
    If strat = STRAT_BANDE Then
        Exiger ParamNombre("P_SeuilDeltaCash") > 0, ERR_PARAM, "P_SeuilDeltaCash : le seuil doit etre > 0."
    End If
End Sub

' les 2 grilles de chocs, verif ici pour pas planter a la fin de la simu
Private Sub VerifChocs()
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

' chemin d'un fichier param. introuvable -> on propose de le choisir et on garde le choix
' utile sur le PC du prof ou les dossiers sont pas les memes
Public Function CheminFichierParam(ByVal nomPlage As String) As String
    Dim chemin As String, choix As Variant

    chemin = ParamTexte(nomPlage)
    Exiger Len(chemin) > 0, ERR_PARAM, nomPlage & " : nom de fichier manquant."
    chemin = CheminComplet(chemin)
    If Not FichierExiste(chemin) Then
        choix = Application.GetOpenFilename("Fichiers Excel (*.xls*;*.xlt*),*.xls*;*.xlt*", , _
            "Fichier introuvable (" & nomPlage & ") : le selectionner")
        Exiger VarType(choix) = vbString, ERR_FICHIER, "Fichier introuvable : " & chemin
        chemin = CStr(choix)
        shParam.Range(nomPlage).Value = chemin
    End If
    CheminFichierParam = chemin
End Function

' dossier du rapport, vide = dossier du classeur
Public Function DossierRapport() As String
    Dim dossier As String

    dossier = ParamTexte("P_DossierRapport")
    If Len(dossier) = 0 Then
        dossier = ThisWorkbook.Path
    End If
    DossierRapport = dossier
End Function

' maj d'une cellule de statut sur Parametres (E_Marche, E_Blotter, E_Simu)
Public Sub MajStatut(ByVal nomPlage As String, ByVal texte As String)
    shParam.Range(nomPlage).Value = Format(Now, "dd/mm/yyyy hh:mm") & " - " & texte
End Sub
