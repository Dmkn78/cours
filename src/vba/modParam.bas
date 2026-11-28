Attribute VB_Name = "modParam"
Option Explicit

' ============================================================
' modParam : lecture + verif des parametres de la feuille Parametres
' 1 parametre = 1 plage nommee (P_xxx) -> on peut deplacer les cellules
' ou renommer l'onglet sans toucher au code
' ============================================================

' Valeur brute d'un parametre
Public Function LireParam(ByVal nomPlage As String) As Variant
    LireParam = shParam.Range(nomPlage).Value
End Function

' Parametre de type date (sans heure)
Public Function ParamDate(ByVal nomPlage As String) As Date
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger IsDate(valeur), ERR_PARAM, nomPlage & " : une date est attendue."
    ParamDate = DateValue(CDate(valeur))
End Function

' Parametre numerique >= 0 (une cellule vide n'est pas un zero)
Public Function ParamNombre(ByVal nomPlage As String) As Double
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger Not IsEmpty(valeur), ERR_PARAM, nomPlage & " : valeur manquante."
    Exiger IsNumeric(valeur), ERR_PARAM, nomPlage & " : un nombre est attendu."
    Exiger CDbl(valeur) >= 0, ERR_PARAM, nomPlage & " : la valeur ne peut pas etre negative."
    ParamNombre = CDbl(valeur)
End Function

' Parametre texte (espaces de bord retires)
Public Function ParamTexte(ByVal nomPlage As String) As String
    Dim valeur As Variant
    valeur = LireParam(nomPlage)
    Exiger Not IsError(valeur), ERR_PARAM, nomPlage & " : cellule en erreur."
    ParamTexte = Trim(CStr(valeur))
End Function

' Verif d'ensemble avant de lancer la simu -> on s'arrete au 1er parametre faux
Public Sub VerifParam()
    Dim strat As String
    Exiger ParamDate("P_DateFin") > ParamDate("P_DateDebut"), ERR_PARAM, _
        "La date de fin doit etre apres la date de debut."
    strat = ParamTexte("P_Strat")
    Exiger strat = STRAT_QUOTIDIENNE Or strat = STRAT_HEBDO Or strat = STRAT_BANDE, ERR_PARAM, _
        "Strategie inconnue : '" & strat & "' (choisir dans la liste)."
    If strat = STRAT_BANDE Then
        ' le seuil ne sert que pour la bande
        Exiger ParamNombre("P_SeuilDeltaCash") > 0, ERR_PARAM, "P_SeuilDeltaCash : le seuil doit etre > 0."
    End If
    Exiger ParamNombre("P_CoutTransac") < BP_PAR_UNITE, ERR_PARAM, "P_CoutTransac : en bp, donc < 10000."
    Exiger ParamNombre("P_TolerancePrix") > 0, ERR_PARAM, "P_TolerancePrix : la tolerance doit etre > 0."
    Exiger ParamNombre("P_ToleranceControle") > 0, ERR_PARAM, "P_ToleranceControle : la tolerance doit etre > 0."
    Exiger ParamNombre("P_PlancherVol") > 0, ERR_PARAM, "P_PlancherVol : le plancher de vol doit etre > 0."
    VerifChocs
End Sub

' Les 2 grilles de chocs des scenarios : verifiees ici, avant la simu, pour ne pas echouer a la fin
Private Sub VerifChocs()
    Dim chocs As Variant, i As Long
    chocs = RecupChocs("P_ChocsSpot")
    For i = 1 To UBound(chocs)
        Exiger chocs(i) > -1, ERR_PARAM, "P_ChocsSpot : choc no " & i & " <= -100 %, le spot choque doit rester > 0."
    Next i
    chocs = RecupChocs("P_ChocsVol")
End Sub

' Grille de chocs : on part de la 1re cellule de la plage nommee et on va jusqu'a la
' derniere cellule remplie de la ligne -> on peut ajouter ou enlever des chocs
Public Function RecupChocs(ByVal nomPlage As String) As Variant
    Dim depart As Range, derCol As Long, nb As Long, i As Long
    Dim chocs() As Double, valeur As Variant

    Set depart = shParam.Range(nomPlage).Cells(1, 1)
    derCol = DerColonne(shParam, depart.Row)
    nb = derCol - depart.Column + 1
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

' Chemin d'un fichier parametre. S'il est introuvable on propose de le choisir a la main
' (cas du PC du correcteur ou les dossiers ne sont pas les memes) et on memorise le choix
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

' Dossier ou ranger le rapport (vide = dossier du classeur)
Public Function DossierRapport() As String
    Dim dossier As String
    dossier = ParamTexte("P_DossierRapport")
    If Len(dossier) = 0 Then
        dossier = ThisWorkbook.Path
    End If
    DossierRapport = dossier
End Function

' Met a jour une cellule de statut de la feuille Parametres (E_Marche, E_Blotter, E_Simu)
Public Sub MajStatut(ByVal nomPlage As String, ByVal texte As String)
    shParam.Range(nomPlage).Value = Format(Now, "dd/mm/yyyy hh:mm") & " - " & texte
End Sub
