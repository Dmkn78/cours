Attribute VB_Name = "modTests"
Option Explicit

' ============================================================
' modTests : quelques verifs rapides, a lancer a la main (Alt+F8 -> LancerTests)
' On teste les briques pures : le pricer (modBS) et les regles du desk (modRegles)
' Aucune valeur attendue ne depend des fichiers de donnees -> les tests restent vrais
' si le marche ou le blotter changent. Un echec est note dans la feuille Logs
' ============================================================

Private m_nbEchecs As Long

' Lance tous les tests et donne le verdict
Public Sub LancerTests()
    m_nbEchecs = 0
    TestPricer
    TestRegles
    If m_nbEchecs = 0 Then
        NoterLog NIV_INFO, "LancerTests", "Tous les tests passent."
        Informer "Tests OK (pricer + regles de couverture)."
    Else
        Informer m_nbEchecs & " test(s) en echec : detail dans la feuille " & shLogs.Name & "."
    End If
End Sub

' Compare une valeur obtenue a la valeur attendue ; l'ecart est note dans les Logs
Private Sub Verif(ByVal nomTest As String, ByVal obtenu As Double, ByVal attendu As Double)
    Const TOLERANCE As Double = 0.000001
    If Abs(obtenu - attendu) > TOLERANCE Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : obtenu " & obtenu & ", attendu " & attendu & "."
    End If
End Sub

' Meme chose pour une reponse oui / non
Private Sub VerifVrai(ByVal nomTest As String, ByVal condition As Boolean)
    If Not condition Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : faux alors qu'on attend vrai."
    End If
End Sub

' Pricer : valeurs de reference calculees a part (spot 105.5, strike 102.25, 0.6 an, taux -1 %, vol 25 %),
' puis les 2 relations qui doivent toujours tenir : parite call-put et payoff a l'echeance
Private Sub TestPricer()
    Const SPOT_REF As Double = 105.5
    Const STRIKE_REF As Double = 102.25
    Const MAT_REF As Double = 0.6
    Const TAUX_REF As Double = -0.01
    Const VOL_REF As Double = 0.25
    Dim prixCall As Double, prixPut As Double

    prixCall = BS_Prix(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Call")
    prixPut = BS_Prix(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Put")
    Verif "prix call", prixCall, 9.42160059655
    Verif "prix put", prixPut, 6.78694478308
    Verif "delta call", BS_Delta(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Call"), 0.58995234726
    Verif "delta put", BS_Delta(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Put"), -0.41004765274
    Verif "gamma", BS_Gamma(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF), 0.019028778523
    Verif "vega", BS_Vega(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF), 0.317692593228
    Verif "theta call", BS_Theta(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Call"), -0.016686060197
    Verif "theta put", BS_Theta(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Put"), -0.019504288805
    Verif "rho call", BS_Rho(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Call"), 0.316910232236
    Verif "rho put", BS_Rho(SPOT_REF, STRIKE_REF, MAT_REF, TAUX_REF, VOL_REF, "Put"), -0.300281832883

    ' Parite call-put : C - P = S - K.exp(-rT)
    Verif "parite call-put", prixCall - prixPut, SPOT_REF - STRIKE_REF * Exp(-TAUX_REF * MAT_REF)
    ' A l'echeance il ne reste que le payoff
    Verif "payoff call dans la monnaie", BS_Prix(103.5, 100, 0, 0.02, 0.2, "Call"), 3.5
    Verif "payoff put hors la monnaie", BS_Prix(103.5, 100, 0, 0.02, 0.2, "Put"), 0
    Verif "delta a l'echeance", BS_Delta(103.5, 100, 0, 0.02, 0.2, "Call"), 1
End Sub

' Regles du desk : declenchement de la couverture, frais, portage
Private Sub TestRegles()
    Const SEUIL As Double = 50000

    ' Bande : pile au seuil on ne bouge pas, il faut le depasser (dans un sens ou dans l'autre)
    VerifVrai "bande au seuil", Not DoitRebalancer(STRAT_BANDE, SEUIL, SEUIL, False)
    VerifVrai "bande au-dessus", DoitRebalancer(STRAT_BANDE, SEUIL + 1, SEUIL, False)
    VerifVrai "bande delta negatif", DoitRebalancer(STRAT_BANDE, -SEUIL - 1, SEUIL, False)
    ' Quotidienne : toujours. Hebdo : seulement la derniere seance de la semaine
    VerifVrai "quotidienne", DoitRebalancer(STRAT_QUOTIDIENNE, 1, SEUIL, False)
    VerifVrai "hebdo en semaine", Not DoitRebalancer(STRAT_HEBDO, 10 * SEUIL, SEUIL, False)
    VerifVrai "hebdo fin de semaine", DoitRebalancer(STRAT_HEBDO, 1, SEUIL, True)

    ' Fin de semaine : vendredi -> lundi oui, jeudi -> vendredi non, jeudi -> lundi oui (vendredi ferie)
    VerifVrai "vendredi puis lundi", EstFinSemaine(DateSerial(2026, 1, 9), DateSerial(2026, 1, 12))
    VerifVrai "jeudi puis vendredi", Not EstFinSemaine(DateSerial(2026, 1, 8), DateSerial(2026, 1, 9))
    VerifVrai "jeudi puis lundi", EstFinSemaine(DateSerial(2026, 4, 2), DateSerial(2026, 4, 6))

    ' Frais : 5 bp sur 1 M EUR = 500 EUR, a l'achat comme a la vente
    Verif "frais achat", FraisTransac(1000000, 5), 500
    Verif "frais vente", FraisTransac(-1000000, 5), 500
    ' Portage : 1 M EUR a 2 % sur 3 jours (week-end), taux continu ACT/365
    Verif "portage", PortageCash(1000000, 0.02, 3), 1000000 * (Exp(0.02 * 3 / 365) - 1)
    Verif "portage cash negatif", PortageCash(-1000000, 0.02, 3), -1000000 * (Exp(0.02 * 3 / 365) - 1)
End Sub
