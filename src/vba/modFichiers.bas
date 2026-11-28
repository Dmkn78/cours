Attribute VB_Name = "modFichiers"
Option Explicit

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

' un classeur de ce nom est deja ouvert ?
Public Function ClasseurOuvert(ByVal nom As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase(wb.Name) = LCase(nom) Then
            ClasseurOuvert = True
            Exit Function
        End If
    Next wb
End Function

' feuille d'un fichier source par son nom d'onglet
Private Function FeuilleSource(ByVal wb As Workbook, ByVal nomOnglet As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nomOnglet Then
            Set FeuilleSource = ws
            Exit Function
        End If
    Next ws
    Err.Raise ERR_FICHIER, "VBQ", "Onglet '" & nomOnglet & "' introuvable dans " & wb.Name
End Function

' tout le tableau d'un onglet source en 1 lecture (titres compris)
Public Function TableOnglet(ByVal wb As Workbook, ByVal nomOnglet As String) As Variant
    Dim ws As Worksheet, derLig As Long, derCol As Long

    Set ws = FeuilleSource(wb, nomOnglet)
    derLig = DerLigne(ws, 1) ' modOutils
    derCol = DerColonne(ws, LIG_TITRES) ' modOutils
    Exiger derLig >= LIG_DEBUT And derCol >= 2, ERR_DONNEES, "Onglet '" & nomOnglet & "' vide dans " & wb.Name
    TableOnglet = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(derLig, derCol)).Value
End Function
