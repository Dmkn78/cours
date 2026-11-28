Attribute VB_Name = "modDelta"
Option Explicit

' delta par option -> N(d1) pour le call, N(d1) - 1 pour le put
Public Function BS_Delta(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        ' pente du payoff -> +1 ou -1 dans la monnaie, 0 sinon
        If signe * (spot - strike) > 0 Then
            BS_Delta = signe
        End If
        Exit Function
    End If
    BS_Delta = signe * LoiN(signe * BS_d1(spot, strike, maturite, taux, vol))
End Function
