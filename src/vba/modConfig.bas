Attribute VB_Name = "modConfig"
Option Explicit

' conventions du sujet
Public Const J_PAR_AN As Double = 365 ' ACT/365
Public Const BP_PAR_UNITE As Double = 10000 ' frais saisis en bp
Public Const PTS_PAR_UNITE As Double = 100 ' vol et taux, decimal -> points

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

' codes erreur maison -> on sait si ca vient d'un param, d'un fichier ou des donnees
Public Const ERR_PARAM As Long = vbObjectError + 513
Public Const ERR_FICHIER As Long = vbObjectError + 514
Public Const ERR_DONNEES As Long = vbObjectError + 515

' indice 0 des tableaux par pf ou par ssj = tout le book
Public Const BOOK_TOTAL As Long = 0

' partout pareil -> titres en lg 1, donnees a partir de la lg 2
Public Const LIG_TITRES As Long = 1
Public Const LIG_DEBUT As Long = 2
