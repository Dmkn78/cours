Attribute VB_Name = "modGamma"
Option Explicit

' gamma pour 1 EUR de spot = pareil call et put. 0 a l'echeance
Public Function BS_Gamma(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    VerifEntreesBS spot, strike, maturite, vol ' modBS
    If maturite = 0 Then
        Exit Function
    End If
    BS_Gamma = DensiteN(BS_d1(spot, strike, maturite, taux, vol)) / (spot * vol * Sqr(maturite)) ' modLoiNormale + modBS
End Function
