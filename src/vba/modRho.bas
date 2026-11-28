Attribute VB_Name = "modRho"
Option Explicit

' rho pour 1 % de taux (formule / 100). 0 a l'echeance
Public Function BS_Rho(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d2 As Double

    signe = SigneOption(typeOption) ' modBS
    VerifEntreesBS spot, strike, maturite, vol ' modBS
    If maturite = 0 Then
        Exit Function
    End If
    d2 = BS_d2(spot, strike, maturite, taux, vol) ' modBS
    BS_Rho = signe * strike * maturite * Exp(-taux * maturite) * LoiN(signe * d2) / PTS_PAR_UNITE ' modLoiNormale
End Function
