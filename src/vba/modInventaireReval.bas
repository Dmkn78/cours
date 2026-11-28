Attribute VB_Name = "modInventaireReval"
Option Explicit

' topo du jour J apres les mouvements -> reval de chaque option en stock
' renvoie la valeur des options + remplit le delta par ssj
Public Function TopoJourJ(ByVal lig As Long, ByRef deltaSsj() As Double) As Double
    Dim t As Long, k As Long, valeurOptions As Double

    For k = 1 To g_nbSsj
        deltaSsj(k) = 0
    Next k
    For t = LIG_DEBUT To g_derTrade
        If g_qteRest(t) <> 0 Then
            k = g_ssjTrade(t)
            GarderPrixEtGrecques t, lig
            valeurOptions = valeurOptions + g_qteRest(t) * g_prixPrec(t)
            deltaSsj(k) = deltaSsj(k) + g_qteRest(t) * g_grecPrec(t, CP_DELTA)
        End If
    Next t
    TopoJourJ = valeurOptions
End Function

' prix + grecques du trade t a la cloture du jour -> ce seront ceux de "la veille" demain
Private Sub GarderPrixEtGrecques(ByVal t As Long, ByVal lig As Long)
    Dim k As Long, spotJ As Double, volJ As Double, tauxJ As Double
    Dim strike As Double, mat As Double, typeOption As String

    k = g_ssjTrade(t)
    spotJ = SpotSeance(lig, k) ' modSeance
    volJ = VolSeance(lig, k) ' modSeance
    tauxJ = g_marche(lig, MA_TAUX)
    strike = g_trades(t, TR_STRIKE)
    mat = MaturiteAns(t, lig) ' modSeance
    typeOption = CStr(g_trades(t, TR_TYPE))
    g_prixPrec(t) = BS_Prix(spotJ, strike, mat, tauxJ, volJ, typeOption) ' modBS
    g_grecPrec(t, CP_DELTA) = BS_Delta(spotJ, strike, mat, tauxJ, volJ, typeOption) ' modDelta
    g_grecPrec(t, CP_GAMMA) = BS_Gamma(spotJ, strike, mat, tauxJ, volJ) ' modGamma
    g_grecPrec(t, CP_VEGA) = BS_Vega(spotJ, strike, mat, tauxJ, volJ) ' modVega
    g_grecPrec(t, CP_THETA) = BS_Theta(spotJ, strike, mat, tauxJ, volJ, typeOption) ' modTheta
    g_grecPrec(t, CP_RHO) = BS_Rho(spotJ, strike, mat, tauxJ, volJ, typeOption) ' modRho
End Sub
