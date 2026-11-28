Attribute VB_Name = "modMapping"
Option Explicit

' col du spot du ssj k dans Marche
Public Function ColSpot(ByVal k As Long) As Long
    ColSpot = MA_TAUX + k
End Function

' col de la vol du ssj k -> les vols sont apres tous les spots
Public Function ColVol(ByVal k As Long, ByVal nbSsj As Long) As Long
    ColVol = MA_TAUX + nbSsj + k
End Function

' col Remarque de Marche = tout au bout
Public Function ColRemarque(ByVal nbSsj As Long) As Long
    ColRemarque = MA_TAUX + 2 * nbSsj + 1
End Function

' nom d'une composante pour les titres de col
Public Function NomComposante(ByVal composante As Long) As String
    NomComposante = Choose(composante, "Delta", "Gamma", "Vega", "Theta", "Rho", "Residuel", "PnL_options")
End Function

' col d'une composante pour le pf p dans Attribution_PnL
Public Function ColAttribPf(ByVal p As Long, ByVal composante As Long) As Long
    ColAttribPf = AT_VALEUR_BOOK + (p - 1) * CP_OPTIONS + composante
End Function
