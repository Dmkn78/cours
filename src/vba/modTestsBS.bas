Attribute VB_Name = "modTestsBS"
Option Explicit
Option Private Module

' prix -> valeurs de reference calculees a part (spot 105.5, strike 102.25, 0.6 an, taux -1 %, vol 25 %)
' + parite call put + payoff a l'echeance
Public Sub TestPrix()
    Dim prixCall As Double, prixPut As Double

    prixCall = BS_Prix(105.5, 102.25, 0.6, -0.01, 0.25, "Call")
    prixPut = BS_Prix(105.5, 102.25, 0.6, -0.01, 0.25, "Put")
    Verif "prix call", prixCall, 9.42160059655
    Verif "prix put", prixPut, 6.78694478308
    ' parite call put -> C - P = S - K.exp(-rT)
    Verif "parite call-put", prixCall - prixPut, 105.5 - 102.25 * Exp(0.01 * 0.6)
    ' a l'echeance il reste que le payoff
    Verif "payoff call dans la monnaie", BS_Prix(103.5, 100, 0, 0.02, 0.2, "Call"), 3.5
    Verif "payoff put hors la monnaie", BS_Prix(103.5, 100, 0, 0.02, 0.2, "Put"), 0
End Sub

' les 5 grecques sur le meme cas de reference
Public Sub TestGrecques()
    Verif "delta call", BS_Delta(105.5, 102.25, 0.6, -0.01, 0.25, "Call"), 0.58995234726
    Verif "delta put", BS_Delta(105.5, 102.25, 0.6, -0.01, 0.25, "Put"), -0.41004765274
    Verif "gamma", BS_Gamma(105.5, 102.25, 0.6, -0.01, 0.25), 0.019028778523
    Verif "vega", BS_Vega(105.5, 102.25, 0.6, -0.01, 0.25), 0.317692593228
    Verif "theta call", BS_Theta(105.5, 102.25, 0.6, -0.01, 0.25, "Call"), -0.016686060197
    Verif "theta put", BS_Theta(105.5, 102.25, 0.6, -0.01, 0.25, "Put"), -0.019504288805
    Verif "rho call", BS_Rho(105.5, 102.25, 0.6, -0.01, 0.25, "Call"), 0.316910232236
    Verif "rho put", BS_Rho(105.5, 102.25, 0.6, -0.01, 0.25, "Put"), -0.300281832883
    Verif "delta a l'echeance", BS_Delta(103.5, 100, 0, 0.02, 0.2, "Call"), 1
End Sub
