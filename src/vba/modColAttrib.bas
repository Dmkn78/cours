Attribute VB_Name = "modColAttrib"
Option Explicit
Option Private Module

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

' nom d'une composante pour les titres de col
Public Function NomComposante(ByVal composante As Long) As String
    NomComposante = Choose(composante, "Delta", "Gamma", "Vega", "Theta", "Rho", "Residuel", "PnL_options")
End Function

' col d'une composante pour le pf p dans Attribution_PnL
Public Function ColAttribPf(ByVal p As Long, ByVal composante As Long) As Long
    ColAttribPf = AT_VALEUR_BOOK + (p - 1) * CP_OPTIONS + composante
End Function
