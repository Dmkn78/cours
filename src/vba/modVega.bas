Attribute VB_Name = "modVega"
Option Explicit

' vega pour 1 point de vol (formule / 100) = pareil call et put. 0 a l'echeance
Public Function BS_Vega(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    VerifEntreesBS spot, strike, maturite, vol ' modBS
    If maturite = 0 Then
        Exit Function
    End If
    BS_Vega = spot * DensiteN(BS_d1(spot, strike, maturite, taux, vol)) * Sqr(maturite) / PTS_PAR_UNITE ' modLoiNormale + modBS
End Function
