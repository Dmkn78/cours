Attribute VB_Name = "modParamVerif"
Option Explicit
Option Private Module

' verif de tous les params avant la simu, on s'arrete au 1er faux
Public Sub VerifParam()
    Exiger ParamDate("P_DateFin") > ParamDate("P_DateDebut"), ERR_PARAM, _
        "La date de fin doit etre apres la date de debut."
    VerifStrat
    Exiger ParamNombre("P_CoutTransac") < BP_PAR_UNITE, ERR_PARAM, "P_CoutTransac : en bp, donc < 10000."
    Exiger ParamNombre("P_TolerancePrix") > 0, ERR_PARAM, "P_TolerancePrix : la tolerance doit etre > 0."
    Exiger ParamNombre("P_ToleranceControle") > 0, ERR_PARAM, "P_ToleranceControle : la tolerance doit etre > 0."
    Exiger ParamNombre("P_PlancherVol") > 0, ERR_PARAM, "P_PlancherVol : le plancher de vol doit etre > 0."
    VerifChocs
End Sub

' la strat doit etre une des 3, le seuil ne sert que pour la bande
Private Sub VerifStrat()
    Dim strat As String

    strat = ParamTexte("P_Strat")
    Exiger strat = STRAT_QUOTIDIENNE Or strat = STRAT_HEBDO Or strat = STRAT_BANDE, ERR_PARAM, _
        "Strategie inconnue : '" & strat & "' (choisir dans la liste)."
    If strat = STRAT_BANDE Then
        Exiger ParamNombre("P_SeuilDeltaCash") > 0, ERR_PARAM, "P_SeuilDeltaCash : le seuil doit etre > 0."
    End If
End Sub
