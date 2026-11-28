Attribute VB_Name = "modTestsBS"
Option Explicit

' cas d'ecole -> spot 100 / strike 100 / 1 an / taux 5 % / vol 20 %
' call = 10.4506 et put = 5.5735 (valeurs des bouquins a 4 decimales)
Public Sub TestPrix()
    Dim prixCall As Double, prixPut As Double

    prixCall = BS_Prix(100, 100, 1, 0.05, 0.2, "Call") ' modBS
    prixPut = BS_Prix(100, 100, 1, 0.05, 0.2, "Put")
    Verif "prix call", prixCall, 10.4506 ' modTests
    Verif "prix put", prixPut, 5.5735
    ' parite call put -> C - P = S - K.exp(-rT)
    Verif "parite call-put", prixCall - prixPut, 100 - 100 * Exp(-0.05)
    ' a l'echeance il reste que le payoff
    Verif "payoff call dans la monnaie", BS_Prix(105, 100, 0, 0.05, 0.2, "Call"), 5
    Verif "payoff put hors la monnaie", BS_Prix(105, 100, 0, 0.05, 0.2, "Put"), 0
End Sub

' les 5 grecques sur le meme cas d'ecole
Public Sub TestGrecques()
    Dim deltaCall As Double, deltaPut As Double

    deltaCall = BS_Delta(100, 100, 1, 0.05, 0.2, "Call") ' modDelta
    deltaPut = BS_Delta(100, 100, 1, 0.05, 0.2, "Put")
    Verif "delta call", deltaCall, 0.6368 ' modTests
    Verif "delta call - delta put = 1", deltaCall - deltaPut, 1
    Verif "gamma", BS_Gamma(100, 100, 1, 0.05, 0.2), 0.0188 ' modGamma
    Verif "vega", BS_Vega(100, 100, 1, 0.05, 0.2), 0.3752 ' modVega
    Verif "theta call", BS_Theta(100, 100, 1, 0.05, 0.2, "Call"), -0.0176 ' modTheta
    Verif "theta put", BS_Theta(100, 100, 1, 0.05, 0.2, "Put"), -0.0045
    Verif "rho call", BS_Rho(100, 100, 1, 0.05, 0.2, "Call"), 0.5323 ' modRho
    Verif "rho put", BS_Rho(100, 100, 1, 0.05, 0.2, "Put"), -0.4189
    Verif "delta a l'echeance", BS_Delta(105, 100, 0, 0.05, 0.2, "Call"), 1
End Sub
