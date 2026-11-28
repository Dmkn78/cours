Attribute VB_Name = "modMoteurPrepa"
Option Explicit

' params de la simu lus 1 seule fois (VerifParam est passe avant)
Public Sub RecupParamSimu()
    g_dateDebut = ParamDate("P_DateDebut") ' modParametres
    g_dateFin = ParamDate("P_DateFin")
    g_strat = ParamTexte("P_Strat") ' modParametres
    g_coutBp = ParamNombre("P_CoutTransac") ' modParametres
    g_tolPnL = ParamNombre("P_ToleranceControle")
    g_seuilDeltaCash = 0
    If g_strat = STRAT_BANDE Then
        g_seuilDeltaCash = ParamNombre("P_SeuilDeltaCash")
    End If
End Sub

' chaque trade -> son num de ssj (col de Marche) et son num de pf
Public Sub RattacherTrades()
    Dim t As Long

    ReDim g_ssjTrade(LIG_DEBUT To g_derTrade)
    ReDim g_pfTrade(LIG_DEBUT To g_derTrade)
    g_nbPf = ListeDistincte(g_trades, TR_PF, g_pf) ' modOutils
    For t = LIG_DEBUT To g_derTrade
        g_ssjTrade(t) = NumDansListe(CStr(g_trades(t, TR_SSJ)), g_ssj, g_nbSsj) ' modOutils
        Exiger g_ssjTrade(t) > 0, ERR_DONNEES, RefTrade(g_trades, t) & "sous-jacent '" & g_trades(t, TR_SSJ) & _
            "' absent de l'onglet " & shMarche.Name & "." ' modDonnees
        g_pfTrade(t) = NumDansListe(CStr(g_trades(t, TR_PF)), g_pf, g_nbPf)
    Next t
End Sub
