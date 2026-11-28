Attribute VB_Name = "modOutils"
Option Explicit

' ============================================================
' modOutils : petites briques reutilisees partout
' (controle, taille des tableaux, fichiers, mise en forme, etat d'Excel)
' ============================================================

Private m_calculAvant As Long       ' mode de calcul d'Excel avant qu'on y touche

' Controle : si la condition est fausse on leve une erreur maison avec un message clair
' -> c'est le bouton appelant qui l'attrape (voir modBoutons)
Public Sub Exiger(ByVal condition As Boolean, ByVal codeErreur As Long, ByVal message As String)
    If Not condition Then
        Err.Raise codeErreur, "VBQ", message
    End If
End Sub

' Num de la derniere lig remplie d'une colonne
Public Function DerLigne(ByVal ws As Worksheet, ByVal col As Long) As Long
    DerLigne = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' Num de la derniere col remplie d'une ligne
Public Function DerColonne(ByVal ws As Worksheet, ByVal lig As Long) As Long
    DerColonne = ws.Cells(lig, ws.Columns.Count).End(xlToLeft).Column
End Function

' Position d'un nom dans une liste (0 si absent) -> sert pour les ssj et les portefeuilles
Public Function NumDansListe(ByVal nom As String, ByRef liste() As String, ByVal nbNoms As Long) As Long
    Dim i As Long
    For i = 1 To nbNoms
        If liste(i) = nom Then
            NumDansListe = i
            Exit Function
        End If
    Next i
End Function

' Valeurs distinctes d'une colonne d'un tableau, dans l'ordre ou elles apparaissent
' Renvoie le nb de valeurs trouvees, la liste est remplie par reference
Public Function ListeDistincte(ByRef table As Variant, ByVal col As Long, ByRef liste() As String) As Long
    Dim lig As Long, nb As Long, nom As String
    ReDim liste(1 To UBound(table, 1))       ' borne max : 1 valeur differente par ligne
    For lig = LIG_DEBUT To UBound(table, 1)
        nom = CStr(table(lig, col))
        If NumDansListe(nom, liste, nb) = 0 Then
            nb = nb + 1
            liste(nb) = nom
        End If
    Next lig
    ListeDistincte = nb
End Function

' Chemin complet d'un fichier : s'il n'est pas deja complet (C:\..., \\serveur\... ou /...)
' on le cherche a partir du dossier du classeur -> rien a changer d'un PC a l'autre
Public Function CheminComplet(ByVal nomOuChemin As String) As String
    If Mid(nomOuChemin, 2, 1) = ":" Or Left(nomOuChemin, 2) = "\\" Or Left(nomOuChemin, 1) = "/" Then
        CheminComplet = nomOuChemin
    Else
        CheminComplet = ThisWorkbook.Path & Application.PathSeparator & nomOuChemin
    End If
End Function

' Nom du fichier sans le dossier
Public Function NomFichier(ByVal chemin As String) As String
    NomFichier = Mid(chemin, InStrRev(chemin, Application.PathSeparator) + 1)
End Function

' Le fichier existe ? Dir plante si le lecteur n'existe pas (ex H:\ sur un autre PC)
' -> seul endroit du projet avec un Resume Next, referme juste apres
Public Function FichierExiste(ByVal chemin As String) As Boolean
    On Error Resume Next
    FichierExiste = (Len(Dir(chemin)) > 0)
    On Error GoTo 0
End Function

' Un classeur de ce nom est deja ouvert dans Excel ?
Public Function ClasseurOuvert(ByVal nom As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If LCase(wb.Name) = LCase(nom) Then
            ClasseurOuvert = True
            Exit Function
        End If
    Next wb
End Function

' Feuille d'un classeur source d'apres son nom d'onglet (format des fichiers fournis)
Public Function FeuilleSource(ByVal wb As Workbook, ByVal nomOnglet As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = nomOnglet Then
            Set FeuilleSource = ws
            Exit Function
        End If
    Next ws
    Err.Raise ERR_FICHIER, "VBQ", "Onglet '" & nomOnglet & "' introuvable dans " & wb.Name
End Function

' Colonne d'un titre dans la 1re ligne d'un tableau (0 si absent)
Public Function ColTitre(ByRef table As Variant, ByVal titre As String) As Long
    Dim col As Long
    For col = 1 To UBound(table, 2)
        If CStr(table(LIG_TITRES, col)) = titre Then
            ColTitre = col
            Exit Function
        End If
    Next col
End Function

' Nombre lu dans un tableau en memoire ; message clair (onglet, ligne, colonne) si ce n'en est pas un
Public Function NombreTable(ByRef table As Variant, ByVal lig As Long, ByVal col As Long, ByVal nomOnglet As String) As Double
    Dim valeur As Variant
    valeur = table(lig, col)
    Exiger Not IsEmpty(valeur) And IsNumeric(valeur), ERR_DONNEES, _
        nomOnglet & " ligne " & lig & ", colonne " & table(LIG_TITRES, col) & " : nombre attendu."
    NombreTable = CDbl(valeur)
End Function

' Date lue dans un tableau en memoire, meme principe
Public Function DateTable(ByRef table As Variant, ByVal lig As Long, ByVal col As Long, ByVal nomOnglet As String) As Date
    Dim valeur As Variant
    valeur = table(lig, col)
    Exiger IsDate(valeur), ERR_DONNEES, _
        nomOnglet & " ligne " & lig & ", colonne " & table(LIG_TITRES, col) & " : date attendue."
    DateTable = DateValue(CDate(valeur))
End Function

' Somme d'une colonne d'un tableau en memoire (hors ligne de titres)
Public Function SommeColonne(ByRef table As Variant, ByVal col As Long) As Double
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(table, 1)
        SommeColonne = SommeColonne + table(lig, col)
    Next lig
End Function

' RAZ complete d'une feuille de resultats (valeurs + formats) avant de la reecrire
Public Sub ViderFeuille(ByVal ws As Worksheet)
    ws.Cells.Clear
End Sub

' En-tete de tableau : gras, fond gris, quadrillage fin
' Parti de l'enregistreur de macros (bordures + police), nettoye des Select
Public Sub EnteteTableau(ByVal zone As Range)
    With zone
        .Font.Bold = True
        .Font.ColorIndex = 1
        .Interior.ColorIndex = 15
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .HorizontalAlignment = xlCenter
    End With
End Sub

' Ligne de total : gras + trait fin au-dessus
Public Sub LigneTotal(ByVal zone As Range)
    zone.Font.Bold = True
    zone.Borders(xlEdgeTop).LineStyle = xlContinuous
    zone.Borders(xlEdgeTop).Weight = xlThin
End Sub

' Gains en vert, pertes en rouge (mise en forme conditionnelle native d'Excel)
Public Sub CouleurGainPerte(ByVal zone As Range)
    zone.FormatConditions.Delete
    With zone.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="0")
        .Interior.ColorIndex = 35
    End With
    With zone.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="0")
        .Interior.ColorIndex = 38
    End With
End Sub

' Avant un traitement : on coupe l'affichage, les evenements et le recalcul auto -> + rapide
Public Sub PrepExcel()
    m_calculAvant = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

' Apres un traitement, erreur ou pas : on remet Excel comme on l'a trouve
Public Sub RemiseExcel()
    If m_calculAvant <> 0 Then
        Application.Calculation = m_calculAvant
    End If
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub
