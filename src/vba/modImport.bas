Attribute VB_Name = "modImport"
Option Explicit

' ============================================================
' modImport : fait entrer les donnees dans le classeur
'   fichier de marche -> onglet Marche (1 lig par seance)
'   fichier blotter   -> onglet Trades (1 lig par trade)
' Meme demarche pour les 2 : on ouvre en lecture seule, on charge tout en memoire,
' on referme, on verifie, puis on ecrit l'onglet d'un seul bloc
' ============================================================

' Format des fichiers fournis avec le sujet (onglets et titres des fichiers SOURCE, pas les notres)
Private Const ONGLET_SPOTS As String = "Spots"
Private Const ONGLET_VOLS As String = "Vols"
Private Const ONGLET_TAUX As String = "Taux"
Private Const ONGLET_BLOTTER As String = "Blotter"
Private Const TITRE_TAUX_EUR As String = "EUR"
Private Const COL_DATE_SOURCE As Long = 1       ' la date est en 1re colonne des 3 onglets de marche

' Etape 1 du pipeline : fichier de marche -> onglet Marche. Renvoie le bilan de l'import en 1 phrase
Public Function ImporterMarche() As String
    Dim spots As Variant, vols As Variant, taux As Variant
    Dim marche() As Variant, nbSsj As Long, nbReports As Long, bilan As String

    LireFichierMarche spots, vols, taux
    nbSsj = UBound(spots, 2) - 1                ' toutes les colonnes de Spots sauf la date
    nbReports = AssemblerMarche(spots, vols, taux, nbSsj, marche)
    EcrireMarche marche, nbSsj

    bilan = (UBound(marche, 1) - LIG_TITRES) & " seances du " & Format(marche(LIG_DEBUT, MA_DATE), "dd/mm/yyyy") & _
        " au " & Format(marche(UBound(marche, 1), MA_DATE), "dd/mm/yyyy") & ", " & nbSsj & " sous-jacents"
    If nbReports > 0 Then
        bilan = bilan & ", " & nbReports & " valeur(s) manquante(s) reportee(s) de la veille (colonne Remarque)"
        NoterLog NIV_ALERTE, "ImporterMarche", bilan
    Else
        NoterLog NIV_INFO, "ImporterMarche", bilan
    End If
    MajStatut "E_Marche", bilan
    ImporterMarche = "Marche : " & bilan
End Function

' Ouvre le fichier de marche, charge les 3 onglets en memoire et le referme
Private Sub LireFichierMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant)
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierMarche")
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource              ' quoi qu'il arrive on referme le fichier source
    spots = TableOnglet(wbSource, ONGLET_SPOTS)
    vols = TableOnglet(wbSource, ONGLET_VOLS)
    taux = TableOnglet(wbSource, ONGLET_TAUX)
    wbSource.Close SaveChanges:=False
    Exit Sub

FermerSource:
    numero = Err.Number
    descr = Err.Description
    wbSource.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr          ' on relance pour le gestionnaire du bouton
End Sub

' Tout le tableau d'un onglet source (titres compris), en 1 seule lecture
Private Function TableOnglet(ByVal wb As Workbook, ByVal nomOnglet As String) As Variant
    Dim ws As Worksheet, derLig As Long, derCol As Long

    Set ws = FeuilleSource(wb, nomOnglet)
    derLig = DerLigne(ws, 1)
    derCol = DerColonne(ws, LIG_TITRES)
    Exiger derLig >= LIG_DEBUT And derCol >= 2, ERR_DONNEES, "Onglet '" & nomOnglet & "' vide dans " & wb.Name
    TableOnglet = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(derLig, derCol)).Value
End Function

' Construit la table Marche : 1 lig par date de Spots, vols et taux raccroches par la date
' (les 3 onglets n'ont pas forcement le meme calendrier). Renvoie le nb de valeurs reportees
Private Function AssemblerMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant, _
    ByVal nbSsj As Long, ByRef marche() As Variant) As Long
    Dim lig As Long, k As Long, ligVol As Long, ligTaux As Long
    Dim colTauxEur As Long, colVolSource() As Long
    Dim jour As Date, ticker As String, nbReports As Long

    colTauxEur = ColTitre(taux, TITRE_TAUX_EUR)
    Exiger colTauxEur > 0, ERR_DONNEES, "Colonne '" & TITRE_TAUX_EUR & "' absente de l'onglet " & ONGLET_TAUX & "."
    ReDim marche(1 To UBound(spots, 1), 1 To ColRemarque(nbSsj))
    ReDim colVolSource(1 To nbSsj)

    ' Titres : les tickers viennent de l'en-tete de Spots, rien n'est code en dur
    marche(LIG_TITRES, MA_DATE) = "Date"
    marche(LIG_TITRES, MA_TAUX) = "Taux"
    marche(LIG_TITRES, ColRemarque(nbSsj)) = "Remarque"
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        colVolSource(k) = ColTitre(vols, ticker)
        Exiger colVolSource(k) > 0, ERR_DONNEES, "Pas de colonne de vol pour " & ticker & " dans l'onglet " & ONGLET_VOLS & "."
        marche(LIG_TITRES, ColSpot(k)) = PREFIXE_SPOT & ticker
        marche(LIG_TITRES, ColVol(k, nbSsj)) = PREFIXE_VOL & ticker
    Next k

    For lig = LIG_DEBUT To UBound(spots, 1)
        jour = DateTable(spots, lig, COL_DATE_SOURCE, ONGLET_SPOTS)
        If lig > LIG_DEBUT Then
            Exiger jour > marche(lig - 1, MA_DATE), ERR_DONNEES, _
                ONGLET_SPOTS & " ligne " & lig & " : dates en double ou pas dans l'ordre."
        End If
        marche(lig, MA_DATE) = jour
        ligTaux = LigDate(taux, jour)
        If ligTaux > 0 Then
            marche(lig, MA_TAUX) = taux(ligTaux, colTauxEur)
        End If
        ligVol = LigDate(vols, jour)
        For k = 1 To nbSsj
            marche(lig, ColSpot(k)) = spots(lig, k + 1)
            If ligVol > 0 Then
                marche(lig, ColVol(k, nbSsj)) = vols(ligVol, colVolSource(k))
            End If
        Next k
        nbReports = nbReports + BoucherTrous(marche, lig, nbSsj)
    Next lig
    AssemblerMarche = nbReports
End Function

' Ligne d'une date dans un onglet source (0 si la date n'y est pas)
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

' Valeurs manquantes d'une seance : on reprend la veille (derniere valeur connue) et on le dit
' en Remarque. S'il n'y a pas de veille la case reste vide et le moteur refusera cette seance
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

' Ecrit l'onglet Marche d'un seul bloc puis met les formats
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

' Etape 2 du pipeline : fichier blotter -> onglet Trades. Renvoie le bilan de l'import en 1 phrase
Public Function ImporterBlotter() As String
    Dim brut As Variant, trades() As Variant
    Dim nbEcarts As Long, bilan As String

    brut = LireFichierBlotter()
    RangerBlotter brut, trades
    EcrireTrades trades
    nbEcarts = VerifPrixBlotter()

    bilan = (UBound(trades, 1) - LIG_TITRES) & " trades, " & nbEcarts & " ecart(s) de prix au-dela de la tolerance"
    NoterLog NIV_INFO, "ImporterBlotter", bilan
    MajStatut "E_Blotter", bilan
    ImporterBlotter = "Blotter : " & bilan
End Function

' Ouvre le fichier blotter, charge l'onglet en memoire et le referme
Private Function LireFichierBlotter() As Variant
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierBlotter")
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource              ' quoi qu'il arrive on referme le fichier source
    LireFichierBlotter = TableOnglet(wbSource, ONGLET_BLOTTER)
    wbSource.Close SaveChanges:=False
    Exit Function

FermerSource:
    numero = Err.Number
    descr = Err.Description
    wbSource.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr          ' on relance pour le gestionnaire du bouton
End Function

' Les 18 titres du blotter, dans l'ordre des colonnes de l'onglet Trades (enum ColTrade)
Private Function TitresBlotter() As Variant
    TitresBlotter = Array("ID", "Portefeuille", "Nature", "ID_origine", "Date_trade", "Sous_jacent", _
        "Type", "Moneyness", "Strike", "Echeance", "Quantite", "Spot_trade", "Taux_trade", _
        "Vol_marche", "Maturite_jours", "Maturite_annees", "Prix_exec_unitaire", "Prime_cash")
End Function

' Range le blotter dans l'ordre fixe de l'onglet Trades. Chaque colonne est reperee par son
' titre dans le fichier source -> l'ordre des colonnes du fichier peut changer, pas les titres
Private Sub RangerBlotter(ByRef brut As Variant, ByRef trades() As Variant)
    Dim titres As Variant, col As Long, colSource As Long, lig As Long, nbLig As Long

    titres = TitresBlotter()
    nbLig = UBound(brut, 1)
    ReDim trades(1 To nbLig, TR_ID To TR_PRIME)
    For col = TR_ID To TR_PRIME
        colSource = ColTitre(brut, titres(col - TR_ID))     ' Array() commence a l'indice 0
        Exiger colSource > 0, ERR_DONNEES, "Colonne '" & titres(col - TR_ID) & "' absente du blotter."
        For lig = LIG_TITRES To nbLig
            trades(lig, col) = brut(lig, colSource)
        Next lig
    Next col
End Sub

' Ecrit l'onglet Trades d'un seul bloc puis met les formats
Private Sub EcrireTrades(ByRef trades() As Variant)
    Dim nbLig As Long

    nbLig = UBound(trades, 1)
    ViderFeuille shTrades
    With shTrades
        .Cells(LIG_TITRES, TR_ID).Resize(nbLig, TR_PRIME).Value = trades
        EnteteTableau .Cells(LIG_TITRES, TR_ID).Resize(1, TR_PRIME)
        .Columns(TR_DATE).NumberFormat = "dd/mm/yyyy"
        .Columns(TR_ECHEANCE).NumberFormat = "dd/mm/yyyy"
        .Columns(TR_MONEYNESS).NumberFormat = "0.000"
        .Columns(TR_TAUX).NumberFormat = "0.000%"
        .Columns(TR_VOL).NumberFormat = "0.00%"
        .Columns(TR_MAT_ANNEES).NumberFormat = "0.0000"
        .Columns(TR_PRIX_EXEC).NumberFormat = "0.0000"
        .Columns(TR_PRIME).NumberFormat = "#,##0.00"
        .Cells(LIG_TITRES, TR_ID).Resize(nbLig, TR_PRIME).Columns.AutoFit
    End With
End Sub
