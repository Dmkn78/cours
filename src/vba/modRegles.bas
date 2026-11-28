Attribute VB_Name = "modRegles"
Option Explicit

' regles du desk en fonctions pures, rien ici ne touche a Excel

' faut il rebalancer ce ssj aujourd'hui ?
' deltaCash = delta net (options + couverture) x spot, en EUR
Public Function DoitRebalancer(ByVal strat As String, ByVal deltaCash As Double, _
    ByVal seuilDeltaCash As Double, ByVal finSemaine As Boolean) As Boolean
    Select Case strat
        Case STRAT_QUOTIDIENNE
            DoitRebalancer = True
        Case STRAT_HEBDO
            DoitRebalancer = finSemaine
        Case STRAT_BANDE
            ' pile au seuil on touche a rien, il faut le depasser
            DoitRebalancer = (Abs(deltaCash) > seuilDeltaCash)
    End Select
End Function

' derniere seance de la semaine ? -> la seance d'apres est dans une autre semaine
' on compare les lundis, ca gere tout seul les vendredis feries
Public Function EstFinSemaine(ByVal jour As Date, ByVal jourSuivant As Date) As Boolean
    EstFinSemaine = (LundiDe(jourSuivant) > LundiDe(jour))
End Function

' lundi de la semaine d'une date
Public Function LundiDe(ByVal jour As Date) As Date
    LundiDe = jour - Weekday(jour, vbMonday) + 1
End Function

' frais d'un ajustement = x bp du montant traite, achat comme vente
Public Function FraisTransac(ByVal montant As Double, ByVal coutBp As Double) As Double
    FraisTransac = Abs(montant) * coutBp / BP_PAR_UNITE
End Function

' interets du cash entre 2 seances au taux de la veille (continu, ACT/365)
' cash > 0 on touche, cash < 0 on paie le financement
Public Function PortageCash(ByVal cashVeille As Double, ByVal tauxVeille As Double, ByVal nbJours As Long) As Double
    PortageCash = cashVeille * (Exp(tauxVeille * nbJours / J_PAR_AN) - 1)
End Function
