Attribute VB_Name = "modColTrades"
Option Explicit
Option Private Module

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
