Attribute VB_Name = "modRebalancement"
Option Explicit
Option Private Module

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
Private Function LundiDe(ByVal jour As Date) As Date
    LundiDe = jour - Weekday(jour, vbMonday) + 1
End Function
