Attribute VB_Name = "modErreurs"
Option Explicit
Option Private Module

' codes erreur maison -> on sait si ca vient d'un param, d'un fichier ou des donnees
Public Const ERR_PARAM As Long = vbObjectError + 513
Public Const ERR_FICHIER As Long = vbObjectError + 514
Public Const ERR_DONNEES As Long = vbObjectError + 515

' controle -> si c'est faux on leve une erreur maison, le bouton l'attrape
Public Sub Exiger(ByVal condition As Boolean, ByVal codeErreur As Long, ByVal message As String)
    If Not condition Then
        Err.Raise codeErreur, "VBQ", message
    End If
End Sub
