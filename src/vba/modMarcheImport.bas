Attribute VB_Name = "modMarcheImport"
Option Explicit

' etape 1 -> fichier de marche vers onglet Marche. renvoie le bilan en 1 phrase
Public Function ImporterMarche() As String
    Dim spots As Variant, vols As Variant, taux As Variant
    Dim marche() As Variant, nbSsj As Long, nbReports As Long, bilan As String

    LireFichierMarche spots, vols, taux
    nbSsj = UBound(spots, 2) - 1 ' toutes les col de Spots sauf la date
    TitresMarche spots, nbSsj, marche
    nbReports = RemplirMarche(spots, vols, taux, nbSsj, marche) ' modMarcheSeances
    EcrireMarche marche, nbSsj

    bilan = BilanMarche(marche, nbSsj, nbReports)
    If nbReports > 0 Then
        NoterLog NIV_ALERTE, "ImporterMarche", bilan ' modLogs
    Else
        NoterLog NIV_INFO, "ImporterMarche", bilan
    End If
    MajStatut "E_Marche", bilan ' modParametres
    ImporterMarche = "Marche : " & bilan
End Function

' ouvre le fichier -> charge les 3 onglets en memoire -> referme
Private Sub LireFichierMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant)
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierMarche") ' modParametresFichiers
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)." ' modFichiers
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource ' quoi qu'il arrive on referme le fichier
    spots = TableOnglet(wbSource, ONGLET_SPOTS) ' modFichiers
    vols = TableOnglet(wbSource, ONGLET_VOLS)
    taux = TableOnglet(wbSource, ONGLET_TAUX)
    wbSource.Close SaveChanges:=False
    Exit Sub

FermerSource:
    numero = Err.Number
    descr = Err.Description
    wbSource.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr ' on relance pour le bouton
End Sub

' dimensionne la table Marche + lg de titres. les tickers viennent de l'en-tete de Spots
Private Sub TitresMarche(ByRef spots As Variant, ByVal nbSsj As Long, ByRef marche() As Variant)
    Dim k As Long, ticker As String

    ReDim marche(1 To UBound(spots, 1), 1 To ColRemarque(nbSsj)) ' modMapping
    marche(LIG_TITRES, MA_DATE) = "Date"
    marche(LIG_TITRES, MA_TAUX) = "Taux"
    marche(LIG_TITRES, ColRemarque(nbSsj)) = "Remarque"
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        marche(LIG_TITRES, ColSpot(k)) = PREFIXE_SPOT & ticker ' modMapping
        marche(LIG_TITRES, ColVol(k, nbSsj)) = PREFIXE_VOL & ticker ' modMapping
    Next k
End Sub

' ecrit l'onglet Marche d'un bloc puis les formats
Private Sub EcrireMarche(ByRef marche() As Variant, ByVal nbSsj As Long)
    Dim k As Long, nbLig As Long, nbCol As Long

    nbLig = UBound(marche, 1)
    nbCol = UBound(marche, 2)
    ViderFeuille shMarche ' modFormat
    With shMarche
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Value = marche
        EnteteTableau .Cells(LIG_TITRES, MA_DATE).Resize(1, nbCol) ' modFormat
        .Columns(MA_DATE).NumberFormat = "dd/mm/yyyy"
        .Columns(MA_TAUX).NumberFormat = "0.000%"
        For k = 1 To nbSsj
            .Columns(ColSpot(k)).NumberFormat = "#,##0.00" ' modMapping
            .Columns(ColVol(k, nbSsj)).NumberFormat = "0.00%" ' modMapping
        Next k
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Columns.AutoFit
    End With
End Sub

' phrase de bilan de l'import
Private Function BilanMarche(ByRef marche() As Variant, ByVal nbSsj As Long, ByVal nbReports As Long) As String
    Dim derLig As Long, bilan As String

    derLig = UBound(marche, 1)
    bilan = (derLig - LIG_TITRES) & " seances du " & Format(marche(LIG_DEBUT, MA_DATE), "dd/mm/yyyy") & _
        " au " & Format(marche(derLig, MA_DATE), "dd/mm/yyyy") & ", " & nbSsj & " sous-jacents"
    If nbReports > 0 Then
        bilan = bilan & ", " & nbReports & " valeur(s) manquante(s) reportee(s) de la veille (colonne Remarque)"
    End If
    BilanMarche = bilan
End Function
