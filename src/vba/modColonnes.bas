Attribute VB_Name = "modColonnes"
Option Explicit

' onglet Marche -> Date, Taux, 1 spot par ssj, 1 vol par ssj, Remarque
Public Const MA_DATE As Long = 1
Public Const MA_TAUX As Long = 2
Public Const PREFIXE_SPOT As String = "Spot "
Public Const PREFIXE_VOL As String = "Vol "

' onglet Trades -> les 18 col du blotter + 3 col de controle
Public Enum ColTrade
    TR_ID = 1
    TR_PF
    TR_NATURE
    TR_ID_ORIGINE
    TR_DATE
    TR_SSJ
    TR_TYPE
    TR_MONEYNESS
    TR_STRIKE
    TR_ECHEANCE
    TR_QTE
    TR_SPOT
    TR_TAUX
    TR_VOL
    TR_MAT_JOURS
    TR_MAT_ANNEES
    TR_PRIX_EXEC
    TR_PRIME ' derniere col du blotter
    TR_PRIX_BS ' ajoute par le controle de prix
    TR_ECART_PRIX
    TR_CONTROLE
End Enum

' composantes du PnL options, les 5 premieres = meme ordre que les grecques
Public Enum CompPnL
    CP_DELTA = 1
    CP_GAMMA
    CP_VEGA
    CP_THETA
    CP_RHO
    CP_RESIDUEL
    CP_OPTIONS ' PnL reel = somme des 6 au dessus
End Enum

' onglet Attribution_PnL -> partie book, ensuite 7 col par pf
Public Enum ColAttrib
    AT_DATE = 1
    AT_DELTA
    AT_GAMMA
    AT_VEGA
    AT_THETA
    AT_RHO
    AT_RESIDUEL
    AT_OPTIONS
    AT_COUVERTURE
    AT_FRAIS
    AT_PORTAGE
    AT_TOTAL
    AT_VARIATION
    AT_ECART
    AT_CONTROLE
    AT_VALEUR_BOOK ' derniere col de la partie book
End Enum

' onglet Journal
Public Enum ColJournal
    JO_DATE = 1
    JO_EVT
    JO_ID
    JO_PF
    JO_SSJ
    JO_QTE
    JO_PRIX
    JO_CASH
    JO_FRAIS
End Enum

' onglet Position_Finale
Public Enum ColPos
    PO_ID = 1
    PO_PF
    PO_SSJ
    PO_TYPE
    PO_STRIKE
    PO_ECHEANCE
    PO_MAT_JOURS
    PO_QTE
    PO_SPOT
    PO_VOL
    PO_TAUX
    PO_PRIX
    PO_VALEUR
    PO_DELTA
    PO_GAMMA
    PO_VEGA
    PO_THETA
    PO_RHO
    PO_DELTA_EUR
    PO_GAMMA_EUR
    PO_VEGA_EUR
    PO_THETA_EUR
    PO_RHO_EUR
End Enum

' nom d'une composante pour les titres de col
Public Function NomComposante(ByVal composante As Long) As String
    NomComposante = Choose(composante, "Delta", "Gamma", "Vega", "Theta", "Rho", "Residuel", "PnL_options")
End Function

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

' col d'une composante pour le pf p dans Attribution_PnL
Public Function ColAttribPf(ByVal p As Long, ByVal composante As Long) As Long
    ColAttribPf = AT_VALEUR_BOOK + (p - 1) * CP_OPTIONS + composante
End Function
