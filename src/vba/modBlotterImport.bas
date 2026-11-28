Attribute VB_Name = "modBlotterImport"
Option Explicit
Option Private Module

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
