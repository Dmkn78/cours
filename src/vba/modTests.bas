Attribute VB_Name = "modTests"
Option Explicit

' quelques verifs a lancer a la main (Alt+F8 -> LancerTests)
' on teste les briques pures -> le pricer et les regles du desk
' aucune valeur attendue depend des fichiers de donnees

Private m_nbEchecs As Long

' lance tous les tests et donne le verdict
Public Sub LancerTests()
    m_nbEchecs = 0
    TestPrix
    TestGrecques
    TestBande
    TestFinSemaine
    TestFraisEtPortage
    If m_nbEchecs = 0 Then
        NoterLog NIV_INFO, "LancerTests", "Tous les tests passent."
        Informer "Tests OK (pricer + regles de couverture)."
    Else
        Informer m_nbEchecs & " test(s) en echec : detail dans la feuille " & shLogs.Name & "."
    End If
End Sub

' compare obtenu et attendu, un ecart part dans les Logs
Private Sub Verif(ByVal nomTest As String, ByVal obtenu As Double, ByVal attendu As Double)
    Const TOLERANCE As Double = 0.000001
    If Abs(obtenu - attendu) > TOLERANCE Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : obtenu " & obtenu & ", attendu " & attendu & "."
    End If
End Sub

' pareil pour un oui / non
Private Sub VerifVrai(ByVal nomTest As String, ByVal condition As Boolean)
    If Not condition Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : faux alors qu'on attend vrai."
    End If
End Sub

' prix -> valeurs de reference calculees a part (spot 105.5, strike 102.25, 0.6 an, taux -1 %, vol 25 %)
' + parite call put + payoff a l'echeance
Private Sub TestPrix()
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
Private Sub TestGrecques()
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

' declenchement de la couverture selon la strat
Private Sub TestBande()
    Const SEUIL As Double = 50000

    ' bande -> pile au seuil on bouge pas, il faut le depasser (dans un sens ou dans l'autre)
    VerifVrai "bande au seuil", Not DoitRebalancer(STRAT_BANDE, SEUIL, SEUIL, False)
    VerifVrai "bande au-dessus", DoitRebalancer(STRAT_BANDE, SEUIL + 1, SEUIL, False)
    VerifVrai "bande delta negatif", DoitRebalancer(STRAT_BANDE, -SEUIL - 1, SEUIL, False)
    ' quotidienne -> toujours. hebdo -> seulement la derniere seance de la semaine
    VerifVrai "quotidienne", DoitRebalancer(STRAT_QUOTIDIENNE, 1, SEUIL, False)
    VerifVrai "hebdo en semaine", Not DoitRebalancer(STRAT_HEBDO, 10 * SEUIL, SEUIL, False)
    VerifVrai "hebdo fin de semaine", DoitRebalancer(STRAT_HEBDO, 1, SEUIL, True)
End Sub

' vendredi -> lundi oui, jeudi -> vendredi non, jeudi -> lundi oui (vendredi ferie)
Private Sub TestFinSemaine()
    VerifVrai "vendredi puis lundi", EstFinSemaine(DateSerial(2026, 1, 9), DateSerial(2026, 1, 12))
    VerifVrai "jeudi puis vendredi", Not EstFinSemaine(DateSerial(2026, 1, 8), DateSerial(2026, 1, 9))
    VerifVrai "jeudi puis lundi", EstFinSemaine(DateSerial(2026, 4, 2), DateSerial(2026, 4, 6))
End Sub

' frais -> 5 bp sur 1 M EUR = 500 EUR, achat comme vente
' portage -> 1 M EUR a 2 % sur 3 jours (week-end), taux continu ACT/365
Private Sub TestFraisEtPortage()
    Verif "frais achat", FraisTransac(1000000, 5), 500
    Verif "frais vente", FraisTransac(-1000000, 5), 500
    Verif "portage", PortageCash(1000000, 0.02, 3), 1000000 * (Exp(0.02 * 3 / 365) - 1)
    Verif "portage cash negatif", PortageCash(-1000000, 0.02, 3), -1000000 * (Exp(0.02 * 3 / 365) - 1)
End Sub
