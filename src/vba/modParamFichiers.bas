Attribute VB_Name = "modParamFichiers"
Option Explicit
Option Private Module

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
