Attribute VB_Name = "modColMarche"
Option Explicit
Option Private Module

' onglet Marche -> Date, Taux, 1 spot par ssj, 1 vol par ssj, Remarque
Public Const MA_DATE As Long = 1
Public Const MA_TAUX As Long = 2
Public Const PREFIXE_SPOT As String = "Spot "
Public Const PREFIXE_VOL As String = "Vol "

' col du spot du ssj k dans Marche
Public Function ColSpot(ByVal k As Long) As Long
    ColSpot = MA_TAUX + k
End Function

' col de la vol du ssj k, les vols sont apres tous les spots
Public Function ColVol(ByVal k As Long, ByVal nbSsj As Long) As Long
    ColVol = MA_TAUX + nbSsj + k
End Function

' col Remarque de Marche, tout au bout
Public Function ColRemarque(ByVal nbSsj As Long) As Long
    ColRemarque = MA_TAUX + 2 * nbSsj + 1
End Function
