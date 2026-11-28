Attribute VB_Name = "modRapport"
Option Explicit

' Rapport_Book_AAAAMMJJ.xlsx a partir du template
' le template porte la mise en page, les titres et le graphique
' la macro y met que des valeurs, dans des zones nommees R_xxx
' pas de formule, pas de lien vers le classeur de calcul, pas de macro

' etape 4 -> cree le rapport (la simu vient d'etre relancee juste avant). renvoie son chemin
Public Function ExporterRapport() As String
    Dim wbRapport As Workbook, cheminTemplate As String, cheminRapport As String
    Dim attrib As Variant, trades As Variant, pos As Variant, pf() As String, nbPf As Long
    Dim numero As Long, descr As String

    Exiger DerLigne(shAttrib, AT_DATE) >= LIG_DEBUT, ERR_DONNEES, "Pas de resultats a exporter : lancer la simulation d'abord."
    attrib = TableFeuille(shAttrib)
    trades = TableFeuille(shTrades)
    pos = TableFeuille(shPosition)
    nbPf = ListeDistincte(trades, TR_PF, pf)
    Exiger UBound(attrib, 2) = ColAttribPf(nbPf, CP_OPTIONS), ERR_DONNEES, _
        "Les resultats ne correspondent plus a l'onglet " & shTrades.Name & " : relancer la simulation."

    cheminTemplate = CheminFichierParam("P_FichierTemplate")
    cheminRapport = CheminDuRapport(attrib(UBound(attrib, 1), AT_DATE))

    Set wbRapport = Workbooks.Add(Template:=cheminTemplate)
    On Error GoTo AbandonRapport ' si ca casse en route on laisse pas un rapport a moitie rempli
    CopierVersRapport shAttrib, ZoneRapport(wbRapport, "R_Attribution")
    CopierVersRapport shPosition, ZoneRapport(wbRapport, "R_Position")
    CopierVersRapport shScenarios, ZoneRapport(wbRapport, "R_Scenarios")
    CopierVersRapport shJournal, ZoneRapport(wbRapport, "R_Journal")
    EcrirePortefeuilles ZoneRapport(wbRapport, "R_Portefeuilles"), attrib, trades, pos, pf, nbPf
    EcrireSynthese wbRapport, attrib, pos, pf, nbPf

    Application.DisplayAlerts = False ' un rapport du meme jour est remplace sans question
    wbRapport.SaveAs Filename:=cheminRapport, FileFormat:=xlOpenXMLWorkbook
    wbRapport.Close SaveChanges:=False
    Application.DisplayAlerts = True
    NoterLog NIV_INFO, "ExporterRapport", "Rapport cree : " & cheminRapport
    ExporterRapport = "Rapport : " & cheminRapport
    Exit Function

AbandonRapport:
    numero = Err.Number
    descr = Err.Description
    wbRapport.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr ' on relance pour le bouton
End Function

' nom du rapport = date finale de la simu. il doit pas etre deja ouvert
Private Function CheminDuRapport(ByVal dateFinale As Date) As String
    Dim chemin As String

    chemin = DossierRapport() & Application.PathSeparator & "Rapport_Book_" & Format(dateFinale, "yyyymmdd") & ".xlsx"
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    CheminDuRapport = chemin
End Function

' tout le tableau d'une feuille de resultats en 1 lecture, titres compris
Private Function TableFeuille(ByVal ws As Worksheet) As Variant
    TableFeuille = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(DerLigne(ws, 1), DerColonne(ws, LIG_TITRES))).Value
End Function

' zone nommee du template -> c'est la qu'on ecrit, peu importe le nom ou la place de l'onglet
Public Function ZoneRapport(ByVal wb As Workbook, ByVal nomZone As String) As Range
    Dim n As Name
    For Each n In wb.Names
        If n.Name = nomZone Then
            Set ZoneRapport = n.RefersToRange
            Exit Function
        End If
    Next n
    Err.Raise ERR_FICHIER, "VBQ", "Zone nommee '" & nomZone & "' absente du template de rapport."
End Function

' recopie un onglet de resultats dans le rapport -> valeurs, formats, largeurs de col
' collage special comme a la main, donc ni formule ni lien
Private Sub CopierVersRapport(ByVal feuille As Worksheet, ByVal ancre As Range)
    feuille.UsedRange.Copy
    ancre.PasteSpecial Paste:=xlPasteValues
    ancre.PasteSpecial Paste:=xlPasteFormats
    ancre.PasteSpecial Paste:=xlPasteColumnWidths
    Application.CutCopyMode = False
End Sub
