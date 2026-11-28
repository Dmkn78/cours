Attribute VB_Name = "modInventaireEcheances"
Option Explicit
Option Private Module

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
