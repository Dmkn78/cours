Attribute VB_Name = "modPosition"
Option Explicit

' options encore en stock a la date finale -> 1 lg par trade d'ouverture
' rangees par pf puis par ssj. renvoie le nb de lg
Public Function TablePosition(ByRef pos() As Variant) As Long
    Dim p As Long, k As Long, nbLignes As Long

    ReDim pos(1 To g_derTrade, PO_ID To PO_RHO_EUR) ' au pire tous les trades encore vivants
    For p = 1 To g_nbPf
        For k = 1 To g_nbSsj
            AjouterGroupe pos, nbLignes, p, k
        Next k
    Next p
    TablePosition = nbLignes
End Function

' les options vivantes d'un pf sur un ssj
Private Sub AjouterGroupe(ByRef pos() As Variant, ByRef nbLignes As Long, ByVal p As Long, ByVal k As Long)
    Dim t As Long
    For t = LIG_DEBUT To g_derTrade
        If g_qteRest(t) <> 0 And g_pfTrade(t) = p And g_ssjTrade(t) = k Then
            nbLignes = nbLignes + 1
            LigneOption pos, nbLignes, t
            GrecquesEUR pos, nbLignes, t
        End If
    Next t
End Sub

' caracteristiques + marche + valeur + grecques unitaires
Private Sub LigneOption(ByRef pos() As Variant, ByVal n As Long, ByVal t As Long)
    Dim k As Long

    k = g_ssjTrade(t)
    pos(n, PO_ID) = g_trades(t, TR_ID)
    pos(n, PO_PF) = g_pf(g_pfTrade(t))
    pos(n, PO_SSJ) = g_ssj(k)
    pos(n, PO_TYPE) = g_trades(t, TR_TYPE)
    pos(n, PO_STRIKE) = g_trades(t, TR_STRIKE)
    pos(n, PO_ECHEANCE) = g_trades(t, TR_ECHEANCE)
    pos(n, PO_MAT_JOURS) = DateDiff("d", JourSeance(g_ligFin), g_trades(t, TR_ECHEANCE)) ' modSeance
    pos(n, PO_QTE) = g_qteRest(t)
    pos(n, PO_SPOT) = SpotSeance(g_ligFin, k) ' modSeance
    pos(n, PO_VOL) = VolSeance(g_ligFin, k) ' modSeance
    pos(n, PO_TAUX) = g_marche(g_ligFin, MA_TAUX)
    pos(n, PO_PRIX) = g_prixPrec(t)
    pos(n, PO_VALEUR) = g_qteRest(t) * g_prixPrec(t)
    pos(n, PO_DELTA) = g_grecPrec(t, CP_DELTA)
    pos(n, PO_GAMMA) = g_grecPrec(t, CP_GAMMA)
    pos(n, PO_VEGA) = g_grecPrec(t, CP_VEGA)
    pos(n, PO_THETA) = g_grecPrec(t, CP_THETA)
    pos(n, PO_RHO) = g_grecPrec(t, CP_RHO)
End Sub

' grecques de la position en EUR
Private Sub GrecquesEUR(ByRef pos() As Variant, ByVal n As Long, ByVal t As Long)
    Dim qte As Double, spotFin As Double

    qte = g_qteRest(t)
    spotFin = SpotSeance(g_ligFin, g_ssjTrade(t)) ' modSeance
    pos(n, PO_DELTA_EUR) = qte * g_grecPrec(t, CP_DELTA) * spotFin
    pos(n, PO_GAMMA_EUR) = qte * g_grecPrec(t, CP_GAMMA) * spotFin * spotFin / PTS_PAR_UNITE ' variation du delta EUR pour 1 % de spot
    pos(n, PO_VEGA_EUR) = qte * g_grecPrec(t, CP_VEGA)
    pos(n, PO_THETA_EUR) = qte * g_grecPrec(t, CP_THETA)
    pos(n, PO_RHO_EUR) = qte * g_grecPrec(t, CP_RHO)
End Sub

' spot de chaque ssj a la derniere seance
Public Sub SpotsFinaux(ByRef spotFin() As Double)
    Dim k As Long

    ReDim spotFin(1 To g_nbSsj)
    For k = 1 To g_nbSsj
        spotFin(k) = SpotSeance(g_ligFin, k) ' modSeance
    Next k
End Sub
