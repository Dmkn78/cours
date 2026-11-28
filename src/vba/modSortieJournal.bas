Attribute VB_Name = "modSortieJournal"
Option Explicit
Option Private Module

' journal -> tous les evenements de la periode avec leur montant cash
Public Sub EcrireJournal(ByRef journal() As Variant, ByVal nbEvts As Long)
    With shJournal
        .Cells(LIG_TITRES, JO_DATE).Resize(1, JO_FRAIS).Value = Array("Date", "Evenement", "ID", "Portefeuille", _
            "Sous_jacent", "Quantite", "Prix", "Montant_cash", "Frais")
        EnteteTableau .Cells(LIG_TITRES, JO_DATE).Resize(1, JO_FRAIS)
        If nbEvts > 0 Then
            .Cells(LIG_DEBUT, JO_DATE).Resize(nbEvts, JO_FRAIS).Value = journal
        End If
        .Columns(JO_DATE).NumberFormat = "dd/mm/yyyy"
        .Columns(JO_QTE).NumberFormat = "#,##0.00"
        .Columns(JO_PRIX).NumberFormat = "#,##0.0000"
        .Columns(JO_CASH).NumberFormat = "#,##0.00"
        .Columns(JO_FRAIS).NumberFormat = "#,##0.00"
        .Cells(LIG_TITRES, JO_DATE).Resize(nbEvts + 1, JO_FRAIS).Columns.AutoFit
    End With
End Sub
