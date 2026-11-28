Attribute VB_Name = "modBS"
Option Explicit

' ============================================================
' modBS : prix et grecques Black-Scholes (call / put europeens, sans dividende)
' Fonctions pures, utilisables aussi dans une cellule, ex :
'   =BS_Prix(100; 105; 0,5; 0,02; 0,2; "Call")
' maturite en annees (jours calendaires / 365), taux et vol en decimal
' Unites des grecques = annexe B du sujet :
'   delta par option, gamma pour 1 EUR de spot, vega pour 1 point de vol,
'   theta pour 1 jour calendaire, rho pour 1 % de taux
' A l'echeance (maturite = 0) : prix = payoff, delta = pente du payoff, le reste = 0
' ============================================================

Private Const PI As Double = 3.14159265358979

' Cumul de la loi normale centree reduite N(x) -> fonction native d'Excel
Public Function LoiN(ByVal x As Double) As Double
    LoiN = Application.WorksheetFunction.NormSDist(x)
End Function

' Densite de la loi normale n(x)
Public Function DensiteN(ByVal x As Double) As Double
    DensiteN = Exp(-x * x / 2) / Sqr(2 * PI)
End Function

' +1 pour un call, -1 pour un put (evite d'ecrire chaque formule 2 fois)
Public Function SigneOption(ByVal typeOption As String) As Long
    Select Case UCase(Trim(typeOption))
        Case "CALL"
            SigneOption = 1
        Case "PUT"
            SigneOption = -1
        Case Else
            Err.Raise ERR_DONNEES, "VBQ", "Type d'option inconnu : '" & typeOption & "' (Call ou Put attendu)."
    End Select
End Function

' Verif du domaine des formules avant de calculer
Private Sub VerifEntreesBS(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, ByVal vol As Double)
    Exiger spot > 0 And strike > 0, ERR_DONNEES, "Black-Scholes : spot et strike doivent etre > 0."
    Exiger maturite >= 0, ERR_DONNEES, "Black-Scholes : maturite negative."
    Exiger vol > 0 Or maturite = 0, ERR_DONNEES, "Black-Scholes : la vol doit etre > 0 avant l'echeance."
End Sub

' d1 (maturite > 0)
Public Function BS_d1(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    BS_d1 = (Log(spot / strike) + (taux + vol * vol / 2) * maturite) / (vol * Sqr(maturite))
End Function

' d2 = d1 - vol * racine(T)
Public Function BS_d2(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    BS_d2 = BS_d1(spot, strike, maturite, taux, vol) - vol * Sqr(maturite)
End Function

' Prix du call ou du put
Public Function BS_Prix(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d1 As Double, d2 As Double, strikeActu As Double

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        ' echeance : il ne reste que le payoff
        If signe * (spot - strike) > 0 Then
            BS_Prix = signe * (spot - strike)
        End If
        Exit Function
    End If
    d1 = BS_d1(spot, strike, maturite, taux, vol)
    d2 = BS_d2(spot, strike, maturite, taux, vol)
    strikeActu = strike * Exp(-taux * maturite)
    BS_Prix = signe * (spot * LoiN(signe * d1) - strikeActu * LoiN(signe * d2))
End Function

' Delta : N(d1) pour le call, N(d1) - 1 pour le put
Public Function BS_Delta(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        ' pente du payoff : +/-1 dans la monnaie, 0 sinon
        If signe * (spot - strike) > 0 Then
            BS_Delta = signe
        End If
        Exit Function
    End If
    BS_Delta = signe * LoiN(signe * BS_d1(spot, strike, maturite, taux, vol))
End Function

' Gamma : pareil pour le call et le put
Public Function BS_Gamma(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        Exit Function
    End If
    BS_Gamma = DensiteN(BS_d1(spot, strike, maturite, taux, vol)) / (spot * vol * Sqr(maturite))
End Function

' Vega pour 1 point de vol (formule / 100) : pareil pour le call et le put
Public Function BS_Vega(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        Exit Function
    End If
    BS_Vega = spot * DensiteN(BS_d1(spot, strike, maturite, taux, vol)) * Sqr(maturite) / PTS_PAR_UNITE
End Function

' Theta pour 1 jour calendaire (formule / 365)
Public Function BS_Theta(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d1 As Double, d2 As Double
    Dim effetVol As Double, effetTaux As Double

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        Exit Function
    End If
    d1 = BS_d1(spot, strike, maturite, taux, vol)
    d2 = BS_d2(spot, strike, maturite, taux, vol)
    effetVol = -spot * DensiteN(d1) * vol / (2 * Sqr(maturite))                  ' usure de la valeur temps
    effetTaux = -signe * taux * strike * Exp(-taux * maturite) * LoiN(signe * d2)  ' portage du strike
    BS_Theta = (effetVol + effetTaux) / J_PAR_AN
End Function

' Rho pour 1 % de taux (formule / 100)
Public Function BS_Rho(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d2 As Double

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        Exit Function
    End If
    d2 = BS_d2(spot, strike, maturite, taux, vol)
    BS_Rho = signe * strike * maturite * Exp(-taux * maturite) * LoiN(signe * d2) / PTS_PAR_UNITE
End Function
