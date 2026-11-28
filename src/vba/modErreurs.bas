Attribute VB_Name = "modErreurs"
Option Explicit

' controle -> si c'est faux on leve une erreur maison et c'est le bouton qui l'attrape
Public Sub Exiger(ByVal condition As Boolean, ByVal codeErreur As Long, ByVal message As String)
    If Not condition Then
        Err.Raise codeErreur, "VBQ", message
    End If
End Sub
