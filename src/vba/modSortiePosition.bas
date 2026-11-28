Attribute VB_Name = "modSortiePosition"
Option Explicit

' Position_Finale -> options vivantes par pf puis ssj avec sous-totaux
' ensuite 1 lg de couverture par ssj + le cash + le total du book
' et un recap par ssj pour voir d'un coup d'oeil le delta residuel
Public Sub EcrirePosition(ByRef pos() As Variant, ByVal nbOptions As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByVal cash As Double)
    Dim feuille() As Variant, lig As Long, ligRecap As Long
    Dim totalBook() As Double, parSsj() As Double

    ' au pire -> chaque option + 2 sous-totaux par option
    ' + couverture (nbSsj) + cash + total + 1 lg vide + titre et en-tete du recap + recap (nbSsj)
    ReDim feuille(1 To 3 * nbOptions + 2 * nbSsj + 6, PO_ID To PO_RHO_EUR)
    ReDim totalBook(PO_ID To PO_RHO_EUR)
    ReDim parSsj(1 To nbSsj, PO_ID To PO_RHO_EUR)

    TitresPosition feuille
    lig = LIG_TITRES
    LignesOptions feuille, lig, pos, nbOptions, ssj, nbSsj, totalBook, parSsj ' modSortieOptions
    LignesCouverture feuille, lig, ssj, nbSsj, posHedge, spotFin, totalBook ' modSortieCouverture
    LignesCashEtTotal feuille, lig, cash, totalBook ' modSortieCouverture
    ligRecap = lig + 2
    lig = ligRecap
    RecapParSsj feuille, lig, ssj, nbSsj, posHedge, spotFin, parSsj ' modSortieRecap

    shPosition.Cells(LIG_TITRES, PO_ID).Resize(lig, PO_RHO_EUR).Value = feuille
    FormatTableau feuille, ligRecap - 2
    FormatRecap ligRecap, nbSsj ' modSortieRecap
    shPosition.Cells(LIG_TITRES, PO_ID).Resize(lig, PO_RHO_EUR).Columns.AutoFit
End Sub

' titres des 23 col (constantes PO_)
Private Sub TitresPosition(ByRef feuille() As Variant)
    Dim titres As Variant, c As Long

    titres = Array("ID", "Portefeuille", "Sous_jacent", "Type", "Strike", "Echeance", "Maturite_jours", "Quantite", _
        "Spot", "Vol", "Taux", "Prix_unitaire", "Valeur_marche", "Delta", "Gamma", "Vega", "Theta", "Rho", _
        "Delta_EUR", "Gamma_EUR_1pct", "Vega_EUR", "Theta_EUR", "Rho_EUR")
    For c = PO_ID To PO_RHO_EUR
        feuille(LIG_TITRES, c) = titres(c - PO_ID) ' Array() part de 0
    Next c
End Sub

' formats du tableau principal par col + lg de totaux en gras
Private Sub FormatTableau(ByRef feuille() As Variant, ByVal derLig As Long)
    Dim lig As Long, nbLig As Long

    nbLig = derLig - LIG_TITRES
    With shPosition
        EnteteTableau .Cells(LIG_TITRES, PO_ID).Resize(1, PO_RHO_EUR) ' modFormat
        .Cells(LIG_DEBUT, PO_STRIKE).Resize(nbLig, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_ECHEANCE).Resize(nbLig, 1).NumberFormat = "dd/mm/yyyy"
        .Cells(LIG_DEBUT, PO_QTE).Resize(nbLig, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_SPOT).Resize(nbLig, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_VOL).Resize(nbLig, 1).NumberFormat = "0.00%"
        .Cells(LIG_DEBUT, PO_TAUX).Resize(nbLig, 1).NumberFormat = "0.000%"
        .Cells(LIG_DEBUT, PO_PRIX).Resize(nbLig, 1).NumberFormat = "#,##0.0000"
        .Cells(LIG_DEBUT, PO_VALEUR).Resize(nbLig, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_DELTA).Resize(nbLig, PO_RHO - PO_DELTA + 1).NumberFormat = "0.0000"
        .Cells(LIG_DEBUT, PO_DELTA_EUR).Resize(nbLig, PO_RHO_EUR - PO_DELTA_EUR + 1).NumberFormat = "#,##0.00"
        For lig = LIG_DEBUT To derLig
            If CStr(feuille(lig, PO_ID)) = LIB_SOUS_TOTAL Or CStr(feuille(lig, PO_ID)) = LIB_TOTAL_BOOK Then
                LigneTotal .Cells(lig, PO_ID).Resize(1, PO_RHO_EUR) ' modFormat
            End If
        Next lig
    End With
End Sub
