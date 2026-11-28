Attribute VB_Name = "modSortieRecap"
Option Explicit
Option Private Module

' recap par ssj tous pf confondus -> delta EUR des options, de la couverture, ce qui reste
' + les autres grecques en EUR
Public Sub RecapParSsj(ByRef feuille() As Variant, ByRef lig As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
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

' le recap n'a pas les memes col que le tableau -> formate a part
Public Sub FormatRecap(ByVal ligRecap As Long, ByVal nbSsj As Long)
    With shPosition
        .Cells(ligRecap, 1).Font.Bold = True
        EnteteTableau .Cells(ligRecap + 1, 1).Resize(1, 8)
        .Cells(ligRecap + 2, 2).Resize(nbSsj, 7).NumberFormat = "#,##0.00"
    End With
End Sub
