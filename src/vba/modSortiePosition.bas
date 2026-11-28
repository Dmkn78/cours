Attribute VB_Name = "modSortiePosition"
Option Explicit

' Position_Finale -> options vivantes par pf puis ssj avec sous-totaux
' ensuite 1 lg de couverture par ssj, le cash, le total du book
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
    LignesOptions feuille, lig, pos, nbOptions, ssj, nbSsj, totalBook, parSsj
    LignesCouverture feuille, lig, ssj, nbSsj, posHedge, spotFin, totalBook
    LignesCashEtTotal feuille, lig, cash, totalBook
    ligRecap = lig + 2
    lig = ligRecap
    RecapParSsj feuille, lig, ssj, nbSsj, posHedge, spotFin, parSsj

    shPosition.Cells(LIG_TITRES, PO_ID).Resize(lig, PO_RHO_EUR).Value = feuille
    FormatTableau feuille, ligRecap - 2
    FormatRecap ligRecap, nbSsj
    shPosition.Cells(LIG_TITRES, PO_ID).Resize(lig, PO_RHO_EUR).Columns.AutoFit
End Sub

' titres des 23 col (enum ColPos)
Private Sub TitresPosition(ByRef feuille() As Variant)
    Dim titres As Variant, c As Long

    titres = Array("ID", "Portefeuille", "Sous_jacent", "Type", "Strike", "Echeance", "Maturite_jours", "Quantite", _
        "Spot", "Vol", "Taux", "Prix_unitaire", "Valeur_marche", "Delta", "Gamma", "Vega", "Theta", "Rho", _
        "Delta_EUR", "Gamma_EUR_1pct", "Vega_EUR", "Theta_EUR", "Rho_EUR")
    For c = PO_ID To PO_RHO_EUR
        feuille(LIG_TITRES, c) = titres(c - PO_ID) ' Array() part de 0
    Next c
End Sub

' les options arrivent deja rangees par pf puis ssj
' on recopie et on glisse un sous-total a chaque fois que le ssj ou le pf change
Private Sub LignesOptions(ByRef feuille() As Variant, ByRef lig As Long, ByRef pos() As Variant, ByVal nbOptions As Long, _
    ByRef ssj() As String, ByVal nbSsj As Long, ByRef totalBook() As Double, ByRef parSsj() As Double)
    Dim n As Long, k As Long
    Dim sousTotSsj() As Double, sousTotPf() As Double

    ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
    ReDim sousTotPf(PO_ID To PO_RHO_EUR)
    For n = 1 To nbOptions
        lig = lig + 1
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj)
        CopierOption feuille, lig, pos, n, sousTotSsj, sousTotPf, totalBook, parSsj, k

        If FinGroupe(pos, n, nbOptions, PO_SSJ) Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), CStr(pos(n, PO_SSJ)), sousTotSsj
            ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
        End If
        If FinGroupe(pos, n, nbOptions, PO_PF) Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), "", sousTotPf
            ReDim sousTotPf(PO_ID To PO_RHO_EUR)
        End If
    Next n
End Sub

' recopie 1 option et cumule ses col en EUR dans les 4 sommes
Private Sub CopierOption(ByRef feuille() As Variant, ByVal lig As Long, ByRef pos() As Variant, ByVal n As Long, _
    ByRef sousTotSsj() As Double, ByRef sousTotPf() As Double, ByRef totalBook() As Double, _
    ByRef parSsj() As Double, ByVal k As Long)
    Dim c As Long

    For c = PO_ID To PO_RHO_EUR
        feuille(lig, c) = pos(n, c)
        If EstColonneEUR(c) Then
            sousTotSsj(c) = sousTotSsj(c) + pos(n, c)
            sousTotPf(c) = sousTotPf(c) + pos(n, c)
            totalBook(c) = totalBook(c) + pos(n, c)
            parSsj(k, c) = parSsj(k, c) + pos(n, c)
        End If
    Next c
End Sub

' fin du groupe ? -> plus de lg apres, ou la suivante change de pf (ou de ssj si on regarde le ssj)
Private Function FinGroupe(ByRef pos() As Variant, ByVal n As Long, ByVal nbOptions As Long, ByVal colGroupe As Long) As Boolean
    If n = nbOptions Then
        FinGroupe = True
    ElseIf pos(n + 1, PO_PF) <> pos(n, PO_PF) Then
        FinGroupe = True
    Else
        FinGroupe = (pos(n + 1, colGroupe) <> pos(n, colGroupe))
    End If
End Function

' col qui s'additionnent entre lg -> la valeur de marche et les grecques en EUR
Private Function EstColonneEUR(ByVal c As Long) As Boolean
    EstColonneEUR = (c = PO_VALEUR Or c >= PO_DELTA_EUR)
End Function

' ecrit une lg de total ou de sous-total
Private Sub LigneSomme(ByRef feuille() As Variant, ByVal lig As Long, ByVal libelle As String, ByVal pf As String, _
    ByVal ssj As String, ByRef somme() As Double)
    Dim c As Long

    feuille(lig, PO_ID) = libelle
    feuille(lig, PO_PF) = pf
    feuille(lig, PO_SSJ) = ssj
    For c = PO_ID To PO_RHO_EUR
        If EstColonneEUR(c) Then
            feuille(lig, c) = somme(c)
        End If
    Next c
End Sub

' 1 lg de couverture par ssj -> delta = 1 par titre, autres grecques a 0
Private Sub LignesCouverture(ByRef feuille() As Variant, ByRef lig As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByRef totalBook() As Double)
    Dim k As Long, c As Long, valeur As Double

    For k = 1 To nbSsj
        lig = lig + 1
        valeur = posHedge(k) * spotFin(k)
        feuille(lig, PO_ID) = EVT_COUVERTURE
        feuille(lig, PO_SSJ) = ssj(k)
        feuille(lig, PO_TYPE) = EVT_COUVERTURE
        feuille(lig, PO_QTE) = posHedge(k)
        feuille(lig, PO_SPOT) = spotFin(k)
        feuille(lig, PO_PRIX) = spotFin(k)
        feuille(lig, PO_VALEUR) = valeur
        For c = PO_DELTA To PO_RHO_EUR
            feuille(lig, c) = 0
        Next c
        feuille(lig, PO_DELTA) = 1
        feuille(lig, PO_DELTA_EUR) = valeur
        totalBook(PO_VALEUR) = totalBook(PO_VALEUR) + valeur
        totalBook(PO_DELTA_EUR) = totalBook(PO_DELTA_EUR) + valeur
    Next k
End Sub

' la lg de cash puis le total du book
Private Sub LignesCashEtTotal(ByRef feuille() As Variant, ByRef lig As Long, ByVal cash As Double, ByRef totalBook() As Double)
    lig = lig + 1
    feuille(lig, PO_ID) = LIB_CASH
    feuille(lig, PO_VALEUR) = cash
    totalBook(PO_VALEUR) = totalBook(PO_VALEUR) + cash

    lig = lig + 1
    LigneSomme feuille, lig, LIB_TOTAL_BOOK, "", "", totalBook
End Sub

' recap par ssj tous pf confondus -> delta EUR des options, de la couverture, ce qui reste
' + les autres grecques en EUR
Private Sub RecapParSsj(ByRef feuille() As Variant, ByRef lig As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByRef parSsj() As Double)
    Dim titres As Variant, c As Long, k As Long, deltaHedge As Double

    feuille(lig, 1) = "Recapitulatif par sous-jacent (tous portefeuilles)"
    lig = lig + 1
    titres = Array("Sous_jacent", "Delta_EUR_options", "Delta_EUR_couverture", "Delta_EUR_residuel", _
        "Gamma_EUR_1pct", "Vega_EUR", "Theta_EUR", "Rho_EUR")
    For c = 0 To UBound(titres)
        feuille(lig, c + 1) = titres(c)
    Next c
    For k = 1 To nbSsj
        lig = lig + 1
        deltaHedge = posHedge(k) * spotFin(k)
        feuille(lig, 1) = ssj(k)
        feuille(lig, 2) = parSsj(k, PO_DELTA_EUR)
        feuille(lig, 3) = deltaHedge
        feuille(lig, 4) = parSsj(k, PO_DELTA_EUR) + deltaHedge
        feuille(lig, 5) = parSsj(k, PO_GAMMA_EUR)
        feuille(lig, 6) = parSsj(k, PO_VEGA_EUR)
        feuille(lig, 7) = parSsj(k, PO_THETA_EUR)
        feuille(lig, 8) = parSsj(k, PO_RHO_EUR)
    Next k
End Sub

' formats du tableau principal, par col, + lg de totaux en gras
Private Sub FormatTableau(ByRef feuille() As Variant, ByVal derLig As Long)
    Dim lig As Long, nbLig As Long

    nbLig = derLig - LIG_TITRES
    With shPosition
        EnteteTableau .Cells(LIG_TITRES, PO_ID).Resize(1, PO_RHO_EUR)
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
                LigneTotal .Cells(lig, PO_ID).Resize(1, PO_RHO_EUR)
            End If
        Next lig
    End With
End Sub

' le recap n'a pas les memes col que le tableau -> formate a part
Private Sub FormatRecap(ByVal ligRecap As Long, ByVal nbSsj As Long)
    With shPosition
        .Cells(ligRecap, 1).Font.Bold = True
        EnteteTableau .Cells(ligRecap + 1, 1).Resize(1, 8)
        .Cells(ligRecap + 2, 2).Resize(nbSsj, 7).NumberFormat = "#,##0.00"
    End With
End Sub
