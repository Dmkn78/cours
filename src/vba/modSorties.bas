Attribute VB_Name = "modSorties"
Option Explicit

' ============================================================
' modSorties : ecrit les resultats du moteur dans les feuilles
' (Journal, Attribution_PnL, Position_Finale)
' Le moteur fournit des tableaux en memoire ; ici aucun calcul financier, que de la
' restitution : 1 ecriture par tableau, puis les formats
' ============================================================

' RAZ des feuilles de resultats avant une simu
Public Sub RazSorties()
    ViderFeuille shJournal
    ViderFeuille shAttrib
    ViderFeuille shPosition
    ViderFeuille shScenarios
End Sub

' Journal : tous les evenements de la periode (trades, echeances, couverture) avec leur montant cash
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

' Attribution_PnL : 1 lig par seance. D'abord le book (lignes additives + controle),
' puis les 7 composantes options de chaque portefeuille
Public Sub EcrireAttribution(ByRef attrib() As Variant, ByVal nbJours As Long, ByRef pf() As String, ByVal nbPf As Long)
    Dim titres() As Variant, nbCol As Long, p As Long, c As Long

    nbCol = ColAttribPf(nbPf, CP_OPTIONS)
    ReDim titres(1 To 1, 1 To nbCol)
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

    With shAttrib
        .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol).Value = titres
        EnteteTableau .Cells(LIG_TITRES, AT_DATE).Resize(1, nbCol)
        .Cells(LIG_DEBUT, AT_DATE).Resize(nbJours, nbCol).Value = attrib
        .Cells(LIG_DEBUT, AT_DELTA).Resize(nbJours, nbCol - 1).NumberFormat = "#,##0.00"
        .Columns(AT_DATE).NumberFormat = "dd/mm/yyyy"
        .Cells(LIG_TITRES, AT_DATE).Resize(nbJours + 1, nbCol).Columns.AutoFit
    End With
End Sub

' Position_Finale : options vivantes par portefeuille puis par ssj avec un sous-total a chaque
' niveau, puis 1 lig de couverture par ssj, le cash, le total du book, et un recap par ssj
' pour voir d'un coup d'oeil le delta residuel apres couverture
Public Sub EcrirePosition(ByRef pos() As Variant, ByVal nbOptions As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByVal cash As Double)
    Dim feuille() As Variant, lig As Long, ligRecap As Long
    Dim totalBook() As Double, parSsj() As Double

    ' Borne max du nb de lignes : chaque option + au pire 2 sous-totaux par option,
    ' puis couverture (nbSsj) + cash + total + 1 lig vide + titre et en-tete du recap + recap (nbSsj)
    ReDim feuille(1 To 3 * nbOptions + 2 * nbSsj + 6, PO_ID To PO_RHO_EUR)
    ReDim totalBook(PO_ID To PO_RHO_EUR)
    ReDim parSsj(1 To nbSsj, PO_ID To PO_RHO_EUR)

    TitresPosition feuille
    lig = LIG_TITRES
    LignesOptions feuille, lig, pos, nbOptions, ssj, nbSsj, totalBook, parSsj
    LignesCouverture feuille, lig, ssj, nbSsj, posHedge, spotFin, cash, totalBook
    ligRecap = lig + 2
    lig = ligRecap
    RecapParSsj feuille, lig, ssj, nbSsj, posHedge, spotFin, parSsj

    shPosition.Cells(LIG_TITRES, PO_ID).Resize(lig, PO_RHO_EUR).Value = feuille
    FormatPosition feuille, lig, ligRecap
End Sub

' Titres des 23 colonnes de Position_Finale (enum ColPos)
Private Sub TitresPosition(ByRef feuille() As Variant)
    Dim titres As Variant, c As Long
    titres = Array("ID", "Portefeuille", "Sous_jacent", "Type", "Strike", "Echeance", "Maturite_jours", "Quantite", _
        "Spot", "Vol", "Taux", "Prix_unitaire", "Valeur_marche", "Delta", "Gamma", "Vega", "Theta", "Rho", _
        "Delta_EUR", "Gamma_EUR_1pct", "Vega_EUR", "Theta_EUR", "Rho_EUR")
    For c = PO_ID To PO_RHO_EUR
        feuille(LIG_TITRES, c) = titres(c - PO_ID)       ' Array() commence a l'indice 0
    Next c
End Sub

' Les options, deja rangees par pf puis ssj par le moteur : on recopie et on glisse un sous-total
' chaque fois que le ssj ou le pf change. On cumule en meme temps le total book et le recap par ssj
Private Sub LignesOptions(ByRef feuille() As Variant, ByRef lig As Long, ByRef pos() As Variant, ByVal nbOptions As Long, _
    ByRef ssj() As String, ByVal nbSsj As Long, ByRef totalBook() As Double, ByRef parSsj() As Double)
    Dim n As Long, c As Long, k As Long
    Dim sousTotSsj() As Double, sousTotPf() As Double
    Dim finPf As Boolean, finSsj As Boolean

    ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
    ReDim sousTotPf(PO_ID To PO_RHO_EUR)
    For n = 1 To nbOptions
        lig = lig + 1
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj)
        For c = PO_ID To PO_RHO_EUR
            feuille(lig, c) = pos(n, c)
            If EstColonneEUR(c) Then
                sousTotSsj(c) = sousTotSsj(c) + pos(n, c)
                sousTotPf(c) = sousTotPf(c) + pos(n, c)
                totalBook(c) = totalBook(c) + pos(n, c)
                parSsj(k, c) = parSsj(k, c) + pos(n, c)
            End If
        Next c

        ' Fin de groupe ? -> plus de ligne apres, ou la suivante change de pf / de ssj
        finPf = (n = nbOptions)
        If Not finPf Then
            finPf = (pos(n + 1, PO_PF) <> pos(n, PO_PF))
        End If
        finSsj = finPf
        If Not finSsj Then
            finSsj = (pos(n + 1, PO_SSJ) <> pos(n, PO_SSJ))
        End If
        If finSsj Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), CStr(pos(n, PO_SSJ)), sousTotSsj
            ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
        End If
        If finPf Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), "", sousTotPf
            ReDim sousTotPf(PO_ID To PO_RHO_EUR)
        End If
    Next n
End Sub

' Colonnes qui s'additionnent entre lignes : la valeur de marche et les grecques en EUR
Private Function EstColonneEUR(ByVal c As Long) As Boolean
    EstColonneEUR = (c = PO_VALEUR Or c >= PO_DELTA_EUR)
End Function

' Ecrit une ligne de (sous-)total dans le tableau de la feuille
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

' Apres les options : 1 lig de couverture par ssj (delta = 1 par titre, autres grecques nulles),
' la ligne de cash, puis le total du book
Private Sub LignesCouverture(ByRef feuille() As Variant, ByRef lig As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByVal cash As Double, ByRef totalBook() As Double)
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

    lig = lig + 1
    feuille(lig, PO_ID) = LIB_CASH
    feuille(lig, PO_VALEUR) = cash
    totalBook(PO_VALEUR) = totalBook(PO_VALEUR) + cash

    lig = lig + 1
    LigneSomme feuille, lig, LIB_TOTAL_BOOK, "", "", totalBook
End Sub

' Recap par ssj, tous portefeuilles confondus : delta EUR des options, de la couverture,
' et ce qui reste (le delta residuel), + les autres grecques en EUR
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

' Formats de Position_Finale : par colonne pour le tableau principal, puis les lignes de
' totaux en gras, puis le bloc recap (ses colonnes ne sont pas les memes -> formate a part)
Private Sub FormatPosition(ByRef feuille() As Variant, ByVal derLig As Long, ByVal ligRecap As Long)
    Dim lig As Long, nbLigTableau As Long, nbLigRecap As Long

    nbLigTableau = ligRecap - 2 - LIG_TITRES            ' lignes du tableau principal, hors titres
    nbLigRecap = derLig - ligRecap - 1                  ' lignes de ssj du recap
    With shPosition
        EnteteTableau .Cells(LIG_TITRES, PO_ID).Resize(1, PO_RHO_EUR)
        .Cells(LIG_DEBUT, PO_STRIKE).Resize(nbLigTableau, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_ECHEANCE).Resize(nbLigTableau, 1).NumberFormat = "dd/mm/yyyy"
        .Cells(LIG_DEBUT, PO_QTE).Resize(nbLigTableau, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_SPOT).Resize(nbLigTableau, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_VOL).Resize(nbLigTableau, 1).NumberFormat = "0.00%"
        .Cells(LIG_DEBUT, PO_TAUX).Resize(nbLigTableau, 1).NumberFormat = "0.000%"
        .Cells(LIG_DEBUT, PO_PRIX).Resize(nbLigTableau, 1).NumberFormat = "#,##0.0000"
        .Cells(LIG_DEBUT, PO_VALEUR).Resize(nbLigTableau, 1).NumberFormat = "#,##0.00"
        .Cells(LIG_DEBUT, PO_DELTA).Resize(nbLigTableau, PO_RHO - PO_DELTA + 1).NumberFormat = "0.0000"
        .Cells(LIG_DEBUT, PO_DELTA_EUR).Resize(nbLigTableau, PO_RHO_EUR - PO_DELTA_EUR + 1).NumberFormat = "#,##0.00"
        For lig = LIG_DEBUT To ligRecap - 2
            If CStr(feuille(lig, PO_ID)) = LIB_SOUS_TOTAL Or CStr(feuille(lig, PO_ID)) = LIB_TOTAL_BOOK Then
                LigneTotal .Cells(lig, PO_ID).Resize(1, PO_RHO_EUR)
            End If
        Next lig

        .Cells(ligRecap, 1).Font.Bold = True
        EnteteTableau .Cells(ligRecap + 1, 1).Resize(1, 8)
        .Cells(ligRecap + 2, 2).Resize(nbLigRecap, 7).NumberFormat = "#,##0.00"
        .Cells(LIG_TITRES, PO_ID).Resize(derLig, PO_RHO_EUR).Columns.AutoFit
    End With
End Sub
