Attribute VB_Name = "modImportMarche"
Option Explicit

' onglets et titres du fichier fourni (pas nos onglets a nous)
Private Const ONGLET_SPOTS As String = "Spots"
Private Const ONGLET_VOLS As String = "Vols"
Private Const ONGLET_TAUX As String = "Taux"
Private Const TITRE_TAUX_EUR As String = "EUR"
Private Const COL_DATE_SOURCE As Long = 1

' etape 1 -> fichier de marche vers onglet Marche, renvoie le bilan en 1 phrase
Public Function ImporterMarche() As String
    Dim spots As Variant, vols As Variant, taux As Variant
    Dim marche() As Variant, nbSsj As Long, nbReports As Long, bilan As String

    LireFichierMarche spots, vols, taux
    nbSsj = UBound(spots, 2) - 1 ' toutes les col de Spots sauf la date
    TitresMarche spots, nbSsj, marche
    nbReports = RemplirMarche(spots, vols, taux, nbSsj, marche)
    EcrireMarche marche, nbSsj

    bilan = BilanMarche(marche, nbSsj, nbReports)
    If nbReports > 0 Then
        NoterLog NIV_ALERTE, "ImporterMarche", bilan
    Else
        NoterLog NIV_INFO, "ImporterMarche", bilan
    End If
    MajStatut "E_Marche", bilan
    ImporterMarche = "Marche : " & bilan
End Function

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

' ouvre le fichier, charge les 3 onglets en memoire, referme
Private Sub LireFichierMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant)
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierMarche")
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource ' quoi qu'il arrive on referme le fichier
    spots = TableOnglet(wbSource, ONGLET_SPOTS)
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

    ReDim marche(1 To UBound(spots, 1), 1 To ColRemarque(nbSsj))
    marche(LIG_TITRES, MA_DATE) = "Date"
    marche(LIG_TITRES, MA_TAUX) = "Taux"
    marche(LIG_TITRES, ColRemarque(nbSsj)) = "Remarque"
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        marche(LIG_TITRES, ColSpot(k)) = PREFIXE_SPOT & ticker
        marche(LIG_TITRES, ColVol(k, nbSsj)) = PREFIXE_VOL & ticker
    Next k
End Sub

' 1 lg par date de Spots, vols et taux raccroches par la date (pas le meme calendrier)
' renvoie le nb de valeurs reportees
Private Function RemplirMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant, _
    ByVal nbSsj As Long, ByRef marche() As Variant) As Long
    Dim lig As Long, k As Long, ligVol As Long, ligTaux As Long
    Dim colTauxEur As Long, colVolSource() As Long, nbReports As Long

    colTauxEur = ColTitre(taux, TITRE_TAUX_EUR)
    Exiger colTauxEur > 0, ERR_DONNEES, "Colonne '" & TITRE_TAUX_EUR & "' absente de l'onglet " & ONGLET_TAUX & "."
    ColonnesVol spots, vols, nbSsj, colVolSource

    For lig = LIG_DEBUT To UBound(spots, 1)
        marche(lig, MA_DATE) = DateSeance(spots, marche, lig)
        ligTaux = LigDate(taux, marche(lig, MA_DATE))
        If ligTaux > 0 Then
            marche(lig, MA_TAUX) = taux(ligTaux, colTauxEur)
        End If
        ligVol = LigDate(vols, marche(lig, MA_DATE))
        For k = 1 To nbSsj
            marche(lig, ColSpot(k)) = spots(lig, k + 1)
            If ligVol > 0 Then
                marche(lig, ColVol(k, nbSsj)) = vols(ligVol, colVolSource(k))
            End If
        Next k
        nbReports = nbReports + BoucherTrous(marche, lig, nbSsj)
    Next lig
    RemplirMarche = nbReports
End Function

' ou est la vol de chaque ticker dans l'onglet Vols
Private Sub ColonnesVol(ByRef spots As Variant, ByRef vols As Variant, ByVal nbSsj As Long, ByRef colVolSource() As Long)
    Dim k As Long, ticker As String

    ReDim colVolSource(1 To nbSsj)
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        colVolSource(k) = ColTitre(vols, ticker)
        Exiger colVolSource(k) > 0, ERR_DONNEES, "Pas de colonne de vol pour " & ticker & " dans l'onglet " & ONGLET_VOLS & "."
    Next k
End Sub

' date de la seance, doit etre apres celle de la lg d'avant
Private Function DateSeance(ByRef spots As Variant, ByRef marche() As Variant, ByVal lig As Long) As Date
    Dim jour As Date

    jour = DateTable(spots, lig, COL_DATE_SOURCE, ONGLET_SPOTS)
    If lig > LIG_DEBUT Then
        Exiger jour > marche(lig - 1, MA_DATE), ERR_DONNEES, _
            ONGLET_SPOTS & " ligne " & lig & " : dates en double ou pas dans l'ordre."
    End If
    DateSeance = jour
End Function

' lg d'une date dans un onglet source, 0 si pas la
Private Function LigDate(ByRef table As Variant, ByVal jour As Date) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(table, 1)
        If IsDate(table(lig, COL_DATE_SOURCE)) Then
            If CDate(table(lig, COL_DATE_SOURCE)) = jour Then
                LigDate = lig
                Exit Function
            End If
        End If
    Next lig
End Function

' valeur manquante (ex indice ferme un jour ferie) -> on reprend la veille et on le dit en Remarque
' pas de veille = la case reste vide, le moteur refusera cette seance
Private Function BoucherTrous(ByRef marche() As Variant, ByVal lig As Long, ByVal nbSsj As Long) As Long
    Dim col As Long, colRem As Long, nbReports As Long

    colRem = ColRemarque(nbSsj)
    For col = MA_TAUX To ColVol(nbSsj, nbSsj)
        If IsEmpty(marche(lig, col)) Then
            If lig > LIG_DEBUT And Not IsEmpty(marche(lig - 1, col)) Then
                marche(lig, col) = marche(lig - 1, col)
                marche(lig, colRem) = marche(lig, colRem) & marche(LIG_TITRES, col) & " reporte; "
                nbReports = nbReports + 1
            Else
                marche(lig, colRem) = marche(lig, colRem) & marche(LIG_TITRES, col) & " manquant; "
            End If
        Else
            Exiger IsNumeric(marche(lig, col)), ERR_DONNEES, _
                "Fichier de marche, seance du " & Format(marche(lig, MA_DATE), "dd/mm/yyyy") & ", " & _
                marche(LIG_TITRES, col) & " : nombre attendu."
        End If
    Next col
    BoucherTrous = nbReports
End Function

' ecrit l'onglet Marche d'un bloc puis les formats
Private Sub EcrireMarche(ByRef marche() As Variant, ByVal nbSsj As Long)
    Dim k As Long, nbLig As Long, nbCol As Long

    nbLig = UBound(marche, 1)
    nbCol = UBound(marche, 2)
    ViderFeuille shMarche
    With shMarche
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Value = marche
        EnteteTableau .Cells(LIG_TITRES, MA_DATE).Resize(1, nbCol)
        .Columns(MA_DATE).NumberFormat = "dd/mm/yyyy"
        .Columns(MA_TAUX).NumberFormat = "0.000%"
        For k = 1 To nbSsj
            .Columns(ColSpot(k)).NumberFormat = "#,##0.00"
            .Columns(ColVol(k, nbSsj)).NumberFormat = "0.00%"
        Next k
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Columns.AutoFit
    End With
End Sub
