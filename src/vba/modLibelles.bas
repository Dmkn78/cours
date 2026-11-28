Attribute VB_Name = "modLibelles"
Option Explicit
Option Private Module

' les 3 strats, memes libelles que la liste de Parametres
Public Const STRAT_QUOTIDIENNE As String = "Quotidienne"
Public Const STRAT_HEBDO As String = "Hebdomadaire"
Public Const STRAT_BANDE As String = "Bande de delta"

' libelles blotter + journal
Public Const NATURE_OUVERTURE As String = "Ouverture"
Public Const MOTIF_DEBOUCLAGE As String = "D?bouclage" ' le ? passe avec ou sans accent
Public Const EVT_ECHEANCE As String = "Echeance"
Public Const EVT_COUVERTURE As String = "Couverture"
Public Const STATUT_OK As String = "OK"
Public Const STATUT_ECART As String = "ECART"
Public Const LIB_SOUS_TOTAL As String = "Sous-total"
Public Const LIB_TOTAL_BOOK As String = "TOTAL BOOK"
Public Const LIB_CASH As String = "Cash"
