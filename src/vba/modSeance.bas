Attribute VB_Name = "modSeance"
Option Explicit

' date de la seance lig
Public Function JourSeance(ByVal lig As Long) As Date
    JourSeance = g_marche(lig, MA_DATE)
End Function

' spot du ssj k a la seance lig
Public Function SpotSeance(ByVal lig As Long, ByVal k As Long) As Double
    SpotSeance = g_marche(lig, ColSpot(k)) ' modMapping
End Function

' vol du ssj k a la seance lig
Public Function VolSeance(ByVal lig As Long, ByVal k As Long) As Double
    VolSeance = g_marche(lig, ColVol(k, g_nbSsj)) ' modMapping
End Function

' maturite qui reste en annees -> 0 une fois l'echeance atteinte
Public Function MaturiteAns(ByVal t As Long, ByVal lig As Long) As Double
    Dim nbJours As Long

    nbJours = DateDiff("d", JourSeance(lig), g_trades(t, TR_ECHEANCE))
    If nbJours > 0 Then
        MaturiteAns = nbJours / J_PAR_AN
    End If
End Function

' prix BS de l'option du trade t avec le marche de la seance lig
Public Function PrixOption(ByVal t As Long, ByVal lig As Long) As Double
    Dim k As Long

    k = g_ssjTrade(t)
    PrixOption = BS_Prix(SpotSeance(lig, k), g_trades(t, TR_STRIKE), MaturiteAns(t, lig), _
        g_marche(lig, MA_TAUX), VolSeance(lig, k), CStr(g_trades(t, TR_TYPE))) ' modBS
End Function
