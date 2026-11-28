Attribute VB_Name = "modChemins"
Option Explicit
Option Private Module

' un nom seul = fichier dans le dossier du classeur -> rien a changer d'un PC a l'autre
Public Function CheminComplet(ByVal nomOuChemin As String) As String
    If Mid(nomOuChemin, 2, 1) = ":" Or Left(nomOuChemin, 2) = "\\" Or Left(nomOuChemin, 1) = "/" Then
        CheminComplet = nomOuChemin ' deja un chemin complet
    Else
        CheminComplet = ThisWorkbook.Path & Application.PathSeparator & nomOuChemin
    End If
End Function

' nom du fichier sans le dossier
Public Function NomFichier(ByVal chemin As String) As String
    NomFichier = Mid(chemin, InStrRev(chemin, Application.PathSeparator) + 1)
End Function

' le fichier existe ? Dir plante si le lecteur n'existe pas -> seul Resume Next du projet
Public Function FichierExiste(ByVal chemin As String) As Boolean
    On Error Resume Next
    FichierExiste = (Len(Dir(chemin)) > 0)
    On Error GoTo 0
End Function
