Attribute VB_Name = "modRapport"
Option Explicit

' etape 4 -> cree Rapport_Book_AAAAMMJJ.xlsx a partir du template (la simu vient d'etre relancee juste avant)
' le template porte la mise en page et le graphique -> ici on y met que des valeurs dans les zones R_xxx
' renvoie le chemin du rapport
Public Function ExporterRapport() As String
    Dim wbRapport As Workbook, cheminTemplate As String, cheminRapport As String
    Dim attrib As Variant, trades As Variant, pos As Variant, pf() As String, nbPf As Long
    Dim numero As Long, descr As String

    Exiger DerLigne(shAttrib, AT_DATE) >= LIG_DEBUT, ERR_DONNEES, "Pas de resultats a exporter : lancer la simulation d'abord." ' modOutils
    attrib = TableFeuille(shAttrib) ' modRapportCopie
    trades = TableFeuille(shTrades)
    pos = TableFeuille(shPosition)
    nbPf = ListeDistincte(trades, TR_PF, pf) ' modOutils
    Exiger UBound(attrib, 2) = ColAttribPf(nbPf, CP_OPTIONS), ERR_DONNEES, _
        "Les resultats ne correspondent plus a l'onglet " & shTrades.Name & " : relancer la simulation." ' modMapping

    cheminTemplate = CheminFichierParam("P_FichierTemplate") ' modParametresFichiers
    cheminRapport = CheminDuRapport(attrib(UBound(attrib, 1), AT_DATE))

    Set wbRapport = Workbooks.Add(Template:=cheminTemplate)
    On Error GoTo AbandonRapport ' si ca casse en route on laisse pas un rapport a moitie rempli
    CopierVersRapport shAttrib, ZoneRapport(wbRapport, "R_Attribution") ' modRapportCopie
    CopierVersRapport shPosition, ZoneRapport(wbRapport, "R_Position")
    CopierVersRapport shScenarios, ZoneRapport(wbRapport, "R_Scenarios")
    CopierVersRapport shJournal, ZoneRapport(wbRapport, "R_Journal")
    EcrirePortefeuilles ZoneRapport(wbRapport, "R_Portefeuilles"), attrib, trades, pos, pf, nbPf ' modPortefeuilles
    EcrireSynthese wbRapport, attrib, pos, pf, nbPf ' modSynthese

    Application.DisplayAlerts = False ' un rapport du meme jour est remplace sans question
    wbRapport.SaveAs Filename:=cheminRapport, FileFormat:=xlOpenXMLWorkbook
    wbRapport.Close SaveChanges:=False
    Application.DisplayAlerts = True
    NoterLog NIV_INFO, "ExporterRapport", "Rapport cree : " & cheminRapport ' modLogs
    MajStatut "E_Rapport", NomFichier(cheminRapport) ' modParametres + modFichiers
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

    chemin = DossierRapport() & Application.PathSeparator & "Rapport_Book_" & Format(dateFinale, "yyyymmdd") & ".xlsx" ' modParametresFichiers
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)." ' modFichiers
    CheminDuRapport = chemin
End Function
