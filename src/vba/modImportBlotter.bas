Attribute VB_Name = "modImportBlotter"
Option Explicit

Private Const ONGLET_BLOTTER As String = "Blotter" ' onglet du fichier fourni

' etape 2 -> fichier blotter vers onglet Trades, renvoie le bilan en 1 phrase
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

' ouvre le fichier, charge l'onglet en memoire, referme
Private Function LireFichierBlotter() As Variant
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierBlotter")
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource ' quoi qu'il arrive on referme le fichier
    LireFichierBlotter = TableOnglet(wbSource, ONGLET_BLOTTER)
    wbSource.Close SaveChanges:=False
    Exit Function

FermerSource:
    numero = Err.Number
    descr = Err.Description
    wbSource.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr ' on relance pour le bouton
End Function

' les 18 titres du blotter, dans l'ordre de l'enum ColTrade
Private Function TitresBlotter() As Variant
    TitresBlotter = Array("ID", "Portefeuille", "Nature", "ID_origine", "Date_trade", "Sous_jacent", _
        "Type", "Moneyness", "Strike", "Echeance", "Quantite", "Spot_trade", "Taux_trade", _
        "Vol_marche", "Maturite_jours", "Maturite_annees", "Prix_exec_unitaire", "Prime_cash")
End Function

' range le blotter dans l'ordre de l'onglet Trades
' chaque col est cherchee par son titre -> l'ordre des col du fichier peut bouger
Private Sub RangerBlotter(ByRef brut As Variant, ByRef trades() As Variant)
    Dim titres As Variant, col As Long, colSource As Long, lig As Long, nbLig As Long

    titres = TitresBlotter()
    nbLig = UBound(brut, 1)
    ReDim trades(1 To nbLig, TR_ID To TR_PRIME)
    For col = TR_ID To TR_PRIME
        colSource = ColTitre(brut, titres(col - TR_ID)) ' Array() part de 0
        Exiger colSource > 0, ERR_DONNEES, "Colonne '" & titres(col - TR_ID) & "' absente du blotter."
        For lig = LIG_TITRES To nbLig
            trades(lig, col) = brut(lig, colSource)
        Next lig
    Next col
End Sub

' ecrit l'onglet Trades d'un bloc puis les formats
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
