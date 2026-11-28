Attribute VB_Name = "modSorties"
Option Explicit

' ici aucun calcul, on ecrit les tableaux du moteur dans les feuilles
' 1 ecriture par tableau puis les formats

' on vide les feuilles de resultats avant une simu
Public Sub ViderResultats()
    ViderFeuille shJournal
    ViderFeuille shAttrib
    ViderFeuille shPosition
    ViderFeuille shScenarios
End Sub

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

' attribution -> 1 lg par seance. d'abord le book, ensuite les 7 composantes de chaque pf
Public Sub EcrireAttribution(ByRef attrib() As Variant, ByVal nbJours As Long, ByRef pf() As String, ByVal nbPf As Long)
    Dim titres() As Variant, nbCol As Long

    nbCol = ColAttribPf(nbPf, CP_OPTIONS)
    TitresAttribution titres, pf, nbPf
    With shAttrib
        .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol).Value = titres
        EnteteTableau .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol)
        .Cells(LIG_DEBUT, AT_DATE).Resize(nbJours, nbCol).Value = attrib
        .Cells(LIG_DEBUT, AT_DELTA).Resize(nbJours, nbCol - 1).NumberFormat = "#,##0.00"
        .Columns(AT_DATE).NumberFormat = "dd/mm/yyyy"
        .Cells(LIG_TITRES, AT_DATE).Resize(nbJours + 1, nbCol).Columns.AutoFit
    End With
End Sub

' titres d'Attribution_PnL, le nb de col depend du nb de pf
Private Sub TitresAttribution(ByRef titres() As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim p As Long, c As Long

    ReDim titres(1 To 1, 1 To ColAttribPf(nbPf, CP_OPTIONS))
    titres(1, AT_DATE) = "Date"
    titres(1, AT_COUVERTURE) = "Couverture"
    titres(1, AT_FRAIS) = "Couts"
    titres(1, AT_PORTAGE) = "Portage"
    titres(1, AT_TOTAL) = "Total_lignes"
    titres(1, AT_VARIATION) = "Variation_book"
    titres(1, AT_ECART) = "Ecart"
    titres(1, AT_CONTROLE) = "Controle"
    titres(1, AT_VALEUR_BOOK) = "Valeur_book"
    For c = CP_DELTA To CP_OPTIONS
        titres(1, AT_DATE + c) = NomComposante(c)
        For p = 1 To nbPf
            titres(1, ColAttribPf(p, c)) = pf(p) & " " & NomComposante(c)
        Next p
    Next c
End Sub
