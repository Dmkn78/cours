Attribute VB_Name = "modBS"
Option Explicit

' Black-Scholes call / put europeens sans dividende
' maturite en annees (jours calendaires / 365), taux et vol en decimal
' marche aussi dans une cellule, ex =BS_Prix(100;105;0,5;0,02;0,2;"Call")
' les grecques sont chacune dans leur module (modDelta, modGamma...)

Private Const PI As Double = 3.14159265358979

' N(x), cumul de la loi normale -> fonction native d'Excel
Public Function LoiN(ByVal x As Double) As Double
    LoiN = Application.WorksheetFunction.NormSDist(x)
End Function

' n(x), densite de la loi normale
Public Function DensiteN(ByVal x As Double) As Double
    DensiteN = Exp(-x * x / 2) / Sqr(2 * PI)
End Function

' +1 pour un call, -1 pour un put -> on ecrit chaque formule 1 seule fois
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

' verif des entrees avant de calculer
Public Sub VerifEntreesBS(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, ByVal vol As Double)
    Exiger spot > 0 And strike > 0, ERR_DONNEES, "Black-Scholes : spot et strike doivent etre > 0."
    Exiger maturite >= 0, ERR_DONNEES, "Black-Scholes : maturite negative."
    Exiger vol > 0 Or maturite = 0, ERR_DONNEES, "Black-Scholes : la vol doit etre > 0 avant l'echeance."
End Sub

' d1, seulement si maturite > 0
Public Function BS_d1(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    BS_d1 = (Log(spot / strike) + (taux + vol * vol / 2) * maturite) / (vol * Sqr(maturite))
End Function

' d2 = d1 - vol x racine(T)
Public Function BS_d2(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double) As Double
    BS_d2 = BS_d1(spot, strike, maturite, taux, vol) - vol * Sqr(maturite)
End Function

' prix du call ou du put
Public Function BS_Prix(ByVal spot As Double, ByVal strike As Double, ByVal maturite As Double, _
    ByVal taux As Double, ByVal vol As Double, ByVal typeOption As String) As Double
    Dim signe As Long, d1 As Double, d2 As Double, strikeActu As Double

    signe = SigneOption(typeOption)
    VerifEntreesBS spot, strike, maturite, vol
    If maturite = 0 Then
        ' a l'echeance il reste que le payoff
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
