Attribute VB_Name = "modTheta"
Option Explicit

' theta pour 1 jour calendaire (formule / 365). 0 a l'echeance
Public Function BS_Theta(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d1 As Double, d2 As Double
    Dim effetVol As Double, effetTaux As Double

    signe = SigneOption(typeOption) ' modBS
    VerifEntreesBS spot, strike, maturite, vol ' modBS
    If maturite = 0 Then
        Exit Function
    End If
    d1 = BS_d1(spot, strike, maturite, taux, vol) ' modBS
    d2 = BS_d2(spot, strike, maturite, taux, vol) ' modBS
    effetVol = -spot * DensiteN(d1) * vol / (2 * Sqr(maturite)) ' modLoiNormale -> usure de la valeur temps
    effetTaux = -signe * taux * strike * Exp(-taux * maturite) * LoiN(signe * d2) ' modLoiNormale -> portage du strike
    BS_Theta = (effetVol + effetTaux) / J_PAR_AN
End Function
