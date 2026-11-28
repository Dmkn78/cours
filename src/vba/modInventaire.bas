Attribute VB_Name = "modInventaire"
Option Explicit

' echeances -> l'option est reglee a son payoff et sort du stock
' echeance un jour sans cotation = reglee a la seance d'apres, avec une alerte
Public Sub ReglerEcheances(ByVal lig As Long)
    Dim t As Long, jour As Date, payoff As Double, flux As Double

    jour = JourSeance(lig)
    For t = LIG_DEBUT To g_derTrade
        If g_qteRest(t) <> 0 And g_trades(t, TR_ECHEANCE) <= jour Then
            payoff = PrixOption(t, lig) ' maturite 0 -> BS_Prix renvoie le payoff
            flux = g_qteRest(t) * payoff
            g_cash = g_cash + flux
            NoterJournal jour, EVT_ECHEANCE, CStr(g_trades(t, TR_ID)), g_pf(g_pfTrade(t)), g_ssj(g_ssjTrade(t)), _
                g_qteRest(t), payoff, flux, 0
            If g_trades(t, TR_ECHEANCE) < jour Then
                NoterLog NIV_ALERTE, "ReglerEcheances", RefTrade(g_trades, t) & "echeance du " & _
                    Format(g_trades(t, TR_ECHEANCE), "dd/mm/yyyy") & " sans cotation, reglee le " & Format(jour, "dd/mm/yyyy") & "."
            End If
            g_qteRest(t) = 0
        End If
    Next t
End Sub

' trades du jour -> la prime passe en cash au prix d'exec du blotter et le stock bouge
Public Sub PasserTradesDuJour(ByVal lig As Long, ByRef pnlJour() As Double)
    Dim t As Long, tStock As Long, jour As Date
    Dim qte As Double, prixExec As Double, prime As Double, ecartExec As Double

    jour = JourSeance(lig)
    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) = jour Then
            qte = g_trades(t, TR_QTE)
            prixExec = g_trades(t, TR_PRIX_EXEC)
            prime = -qte * prixExec ' > 0 quand le desk vend l'option
            tStock = MajStock(t, qte)
            g_cash = g_cash + prime

            ' ecart entre prix d'exec et notre prix de cloture = PnL du jour
            ' aucune grecque l'explique -> residuel du pf
            ecartExec = prime + qte * PrixOption(tStock, lig)
            AjouterPnL pnlJour, g_pfTrade(t), CP_RESIDUEL, ecartExec
            AjouterPnL pnlJour, g_pfTrade(t), CP_OPTIONS, ecartExec

            NoterJournal jour, CStr(g_trades(t, TR_NATURE)), CStr(g_trades(t, TR_ID)), g_pf(g_pfTrade(t)), _
                g_ssj(g_ssjTrade(t)), qte, prixExec, prime, 0
        End If
    Next t
End Sub

' une ouverture entre en stock, un debouclage reduit son trade d'origine
' renvoie la lg du trade en stock concerne
Private Function MajStock(ByVal t As Long, ByVal qte As Double) As Long
    Dim tStock As Long

    If g_trades(t, TR_NATURE) = NATURE_OUVERTURE Then
        tStock = t
        g_qteRest(t) = qte
    Else
        tStock = LigOuverture(t)
        g_qteRest(tStock) = g_qteRest(tStock) + qte
    End If
    MajStock = tStock
End Function

' lg du trade d'ouverture vise par le debouclage t, avec les verifs
Private Function LigOuverture(ByVal t As Long) As Long
    Dim tOrig As Long, qte As Double, ref As String

    ref = RefTrade(g_trades, t)
    tOrig = LigTrade(g_trades, CStr(g_trades(t, TR_ID_ORIGINE)))
    Exiger tOrig > 0, ERR_DONNEES, ref & "ouverture " & g_trades(t, TR_ID_ORIGINE) & " introuvable."
    Exiger g_trades(tOrig, TR_NATURE) = NATURE_OUVERTURE, ERR_DONNEES, ref & g_trades(t, TR_ID_ORIGINE) & " n'est pas une ouverture."
    ' on deboucle que ce qui reste en stock, et dans l'autre sens
    qte = g_trades(t, TR_QTE)
    Exiger qte * g_qteRest(tOrig) < 0 And Abs(qte) <= Abs(g_qteRest(tOrig)), ERR_DONNEES, _
        ref & "quantite " & qte & " incompatible avec ce qui reste sur " & g_trades(t, TR_ID_ORIGINE) & " (" & g_qteRest(tOrig) & ")."
    LigOuverture = tOrig
End Function

' topo du jour J apres les mouvements -> reval de chaque option en stock
' renvoie la valeur des options, remplit le delta par ssj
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

' prix + grecques du trade t a la cloture du jour, ce seront ceux de "la veille" demain
Private Sub GarderPrixEtGrecques(ByVal t As Long, ByVal lig As Long)
    Dim k As Long, spotJ As Double, volJ As Double, tauxJ As Double
    Dim strike As Double, mat As Double, typeOption As String

    k = g_ssjTrade(t)
    spotJ = SpotSeance(lig, k)
    volJ = VolSeance(lig, k)
    tauxJ = g_marche(lig, MA_TAUX)
    strike = g_trades(t, TR_STRIKE)
    mat = MaturiteAns(t, lig)
    typeOption = CStr(g_trades(t, TR_TYPE))
    g_prixPrec(t) = BS_Prix(spotJ, strike, mat, tauxJ, volJ, typeOption)
    g_grecPrec(t, CP_DELTA) = BS_Delta(spotJ, strike, mat, tauxJ, volJ, typeOption)
    g_grecPrec(t, CP_GAMMA) = BS_Gamma(spotJ, strike, mat, tauxJ, volJ)
    g_grecPrec(t, CP_VEGA) = BS_Vega(spotJ, strike, mat, tauxJ, volJ)
    g_grecPrec(t, CP_THETA) = BS_Theta(spotJ, strike, mat, tauxJ, volJ, typeOption)
    g_grecPrec(t, CP_RHO) = BS_Rho(spotJ, strike, mat, tauxJ, volJ, typeOption)
End Sub
