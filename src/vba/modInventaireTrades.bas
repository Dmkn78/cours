Attribute VB_Name = "modInventaireTrades"
Option Explicit

' trades du jour -> la prime passe en cash au prix d'exec du blotter et le stock bouge
Public Sub PasserTradesDuJour(ByVal lig As Long, ByRef pnlJour() As Double)
    Dim t As Long, tStock As Long, jour As Date
    Dim qte As Double, prixExec As Double, prime As Double, ecartExec As Double

    jour = JourSeance(lig) ' modSeance
    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) = jour Then
            qte = g_trades(t, TR_QTE)
            prixExec = g_trades(t, TR_PRIX_EXEC)
            prime = -qte * prixExec ' > 0 quand le desk vend l'option
            tStock = MajStock(t, qte)
            g_cash = g_cash + prime

            ' ecart entre prix d'exec et notre prix de cloture = PnL du jour
            ' aucune grecque l'explique -> residuel du pf
            ecartExec = prime + qte * PrixOption(tStock, lig) ' modSeance
            AjouterPnL pnlJour, g_pfTrade(t), CP_RESIDUEL, ecartExec ' modAttribution
            AjouterPnL pnlJour, g_pfTrade(t), CP_OPTIONS, ecartExec

            NoterJournal jour, CStr(g_trades(t, TR_NATURE)), CStr(g_trades(t, TR_ID)), g_pf(g_pfTrade(t)), _
                g_ssj(g_ssjTrade(t)), qte, prixExec, prime, 0 ' modJournal
        End If
    Next t
End Sub

' une ouverture entre en stock / un debouclage reduit son trade d'origine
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

' lg du trade d'ouverture vise par le debouclage t + les verifs
Private Function LigOuverture(ByVal t As Long) As Long
    Dim tOrig As Long, qte As Double, ref As String

    ref = RefTrade(g_trades, t) ' modDonnees
    tOrig = LigTrade(g_trades, CStr(g_trades(t, TR_ID_ORIGINE))) ' modDonnees
    Exiger tOrig > 0, ERR_DONNEES, ref & "ouverture " & g_trades(t, TR_ID_ORIGINE) & " introuvable."
    Exiger g_trades(tOrig, TR_NATURE) = NATURE_OUVERTURE, ERR_DONNEES, ref & g_trades(t, TR_ID_ORIGINE) & " n'est pas une ouverture."
    ' on deboucle que ce qui reste en stock et dans l'autre sens
    qte = g_trades(t, TR_QTE)
    Exiger qte * g_qteRest(tOrig) < 0 And Abs(qte) <= Abs(g_qteRest(tOrig)), ERR_DONNEES, _
        ref & "quantite " & qte & " incompatible avec ce qui reste sur " & g_trades(t, TR_ID_ORIGINE) & " (" & g_qteRest(tOrig) & ")."
    LigOuverture = tOrig
End Function
