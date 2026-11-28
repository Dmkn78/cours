Attribute VB_Name = "modCouverture"
Option Explicit

' PnL de la couverture = position de la veille x variation du spot
Public Function PnLCouverture(ByVal lig As Long) As Double
    Dim k As Long
    For k = 1 To g_nbSsj
        PnLCouverture = PnLCouverture + g_posHedge(k) * (SpotSeance(lig, k) - SpotSeance(lig - 1, k)) ' modSeance
    Next k
End Function

' valeur de marche de la position en ssj
Public Function ValeurCouverture(ByVal lig As Long) As Double
    Dim k As Long
    For k = 1 To g_nbSsj
        ValeurCouverture = ValeurCouverture + g_posHedge(k) * SpotSeance(lig, k) ' modSeance
    Next k
End Function

' pour chaque ssj -> delta net (options + position en ssj)
' si la strat le demande on revient a delta nul. renvoie les frais du jour
Public Function AjusterCouverture(ByVal lig As Long, ByRef deltaSsj() As Double) As Double
    Dim k As Long, finSem As Boolean, deltaNet As Double, fraisJour As Double

    finSem = FinSemaine(lig)
    For k = 1 To g_nbSsj
        deltaNet = deltaSsj(k) + g_posHedge(k)
        If deltaNet <> 0 And DoitRebalancer(g_strat, deltaNet * SpotSeance(lig, k), g_seuilDeltaCash, finSem) Then ' modRebalancement + modSeance
            fraisJour = fraisJour + TraiterSsj(lig, k, -deltaNet)
        End If
    Next k
    AjusterCouverture = fraisJour
End Function

' achat (qte > 0) ou vente (qte < 0) de ssj au spot du jour. renvoie les frais
Private Function TraiterSsj(ByVal lig As Long, ByVal k As Long, ByVal qteTraitee As Double) As Double
    Dim montant As Double, frais As Double

    montant = qteTraitee * SpotSeance(lig, k) ' modSeance
    frais = FraisTransac(montant, g_coutBp) ' modFraisPortage
    g_posHedge(k) = g_posHedge(k) + qteTraitee
    g_cash = g_cash - montant - frais
    NoterJournal JourSeance(lig), EVT_COUVERTURE, "", "", g_ssj(k), qteTraitee, SpotSeance(lig, k), -montant - frais, frais ' modJournal + modSeance
    TraiterSsj = frais
End Function

' derniere seance de la semaine ? on regarde la seance d'apres dans Marche
' sur la toute derniere lg on connait pas la suite -> oui seulement un vendredi
Private Function FinSemaine(ByVal lig As Long) As Boolean
    If lig < UBound(g_marche, 1) Then
        FinSemaine = EstFinSemaine(JourSeance(lig), JourSeance(lig + 1)) ' modRebalancement + modSeance
    Else
        FinSemaine = (Weekday(JourSeance(lig)) = vbFriday)
    End If
End Function
