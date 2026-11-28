Attribute VB_Name = "modRegles"
Option Explicit

' ============================================================
' modRegles : les regles de gestion du desk, en fonctions pures
' (quand on rebalance, combien ca coute, ce que rapporte ou coute le cash)
' Rien ici ne lit ni n'ecrit dans Excel -> facile a tester a la main (voir modTests)
' ============================================================

' Faut-il rebalancer ce ssj aujourd'hui ?
' deltaCash = delta net (options + couverture) x spot, en EUR
Public Function DoitRebalancer(ByVal strat As String, ByVal deltaCash As Double, _
    ByVal seuilDeltaCash As Double, ByVal finSemaine As Boolean) As Boolean
    Select Case strat
        Case STRAT_QUOTIDIENNE
            DoitRebalancer = True
        Case STRAT_HEBDO
            DoitRebalancer = finSemaine
        Case STRAT_BANDE
            ' pile au seuil on ne touche a rien : il faut le depasser
            DoitRebalancer = (Abs(deltaCash) > seuilDeltaCash)
    End Select
End Function

' Derniere seance de la semaine ? -> la seance suivante n'est plus dans la meme semaine
' On compare les lundis des 2 dates, ca gere tout seul les vendredis feries
Public Function EstFinSemaine(ByVal jour As Date, ByVal jourSuivant As Date) As Boolean
    EstFinSemaine = (LundiDe(jourSuivant) > LundiDe(jour))
End Function

' Lundi de la semaine d'une date
Public Function LundiDe(ByVal jour As Date) As Date
    LundiDe = jour - Weekday(jour, vbMonday) + 1
End Function

' Frais d'un ajustement de couverture : x bp du montant traite (achat comme vente)
Public Function FraisTransac(ByVal montant As Double, ByVal coutBp As Double) As Double
    FraisTransac = Abs(montant) * coutBp / BP_PAR_UNITE
End Function

' Interets sur le cash entre 2 seances, au taux de la veille (taux continu, ACT/365)
' cash > 0 : remunere ; cash < 0 : on paie le financement
Public Function PortageCash(ByVal cashVeille As Double, ByVal tauxVeille As Double, ByVal nbJours As Long) As Double
    PortageCash = cashVeille * (Exp(tauxVeille * nbJours / J_PAR_AN) - 1)
End Function
