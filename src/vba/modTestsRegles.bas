Attribute VB_Name = "modTestsRegles"
Option Explicit

' declenchement de la couverture selon la strat
Public Sub TestBande()
    Const SEUIL As Double = 50000

    ' bande -> pile au seuil on bouge pas. il faut le depasser (dans un sens ou dans l'autre)
    VerifVrai "bande au seuil", Not DoitRebalancer(STRAT_BANDE, SEUIL, SEUIL, False) ' modTests + modRebalancement
    VerifVrai "bande au-dessus", DoitRebalancer(STRAT_BANDE, SEUIL + 1, SEUIL, False)
    VerifVrai "bande delta negatif", DoitRebalancer(STRAT_BANDE, -SEUIL - 1, SEUIL, False)
    ' quotidienne -> toujours. hebdo -> seulement la derniere seance de la semaine
    VerifVrai "quotidienne", DoitRebalancer(STRAT_QUOTIDIENNE, 1, SEUIL, False)
    VerifVrai "hebdo en semaine", Not DoitRebalancer(STRAT_HEBDO, 10 * SEUIL, SEUIL, False)
    VerifVrai "hebdo fin de semaine", DoitRebalancer(STRAT_HEBDO, 1, SEUIL, True)
End Sub

' vendredi -> lundi oui / jeudi -> vendredi non / jeudi -> lundi oui (vendredi ferie)
Public Sub TestFinSemaine()
    VerifVrai "vendredi puis lundi", EstFinSemaine(DateSerial(2026, 1, 9), DateSerial(2026, 1, 12)) ' modTests + modRebalancement
    VerifVrai "jeudi puis vendredi", Not EstFinSemaine(DateSerial(2026, 1, 8), DateSerial(2026, 1, 9))
    VerifVrai "jeudi puis lundi", EstFinSemaine(DateSerial(2026, 4, 2), DateSerial(2026, 4, 6))
End Sub

' frais -> 5 bp sur 1 M EUR = 500 EUR (achat comme vente)
' portage -> 1 M EUR a 2 % sur 3 jours (week-end) en taux continu ACT/365
Public Sub TestFraisEtPortage()
    Verif "frais achat", FraisTransac(1000000, 5), 500 ' modTests + modFraisPortage
    Verif "frais vente", FraisTransac(-1000000, 5), 500
    Verif "portage", PortageCash(1000000, 0.02, 3), 1000000 * (Exp(0.02 * 3 / 365) - 1) ' modFraisPortage
    Verif "portage cash negatif", PortageCash(-1000000, 0.02, 3), -1000000 * (Exp(0.02 * 3 / 365) - 1)
End Sub
