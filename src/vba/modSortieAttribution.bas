Attribute VB_Name = "modSortieAttribution"
Option Explicit

' attribution -> 1 lg par seance. d'abord le book ensuite les 7 composantes de chaque pf
Public Sub EcrireAttribution(ByRef attrib() As Variant, ByVal nbJours As Long, ByRef pf() As String, ByVal nbPf As Long)
    Dim titres() As Variant, nbCol As Long

    nbCol = ColAttribPf(nbPf, CP_OPTIONS) ' modMapping
    TitresAttribution titres, pf, nbPf
    With shAttrib
        .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol).Value = titres
        EnteteTableau .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol) ' modFormat
        .Cells(LIG_DEBUT, AT_DATE).Resize(nbJours, nbCol).Value = attrib
        .Cells(LIG_DEBUT, AT_DELTA).Resize(nbJours, nbCol - 1).NumberFormat = "#,##0.00"
        .Columns(AT_DATE).NumberFormat = "dd/mm/yyyy"
        .Cells(LIG_TITRES, AT_DATE).Resize(nbJours + 1, nbCol).Columns.AutoFit
    End With
End Sub

' titres d'Attribution_PnL -> le nb de col depend du nb de pf
Private Sub TitresAttribution(ByRef titres() As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim p As Long, c As Long

    ReDim titres(1 To 1, 1 To ColAttribPf(nbPf, CP_OPTIONS)) ' modMapping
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
        titres(1, AT_DATE + c) = NomComposante(c) ' modMapping
        For p = 1 To nbPf
            titres(1, ColAttribPf(p, c)) = pf(p) & " " & NomComposante(c)
        Next p
    Next c
End Sub
