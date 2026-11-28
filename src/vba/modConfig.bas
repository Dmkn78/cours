Attribute VB_Name = "modConfig"
Option Explicit

' ============================================================
' modConfig : tout ce qui est fixe dans le projet
' (conventions du sujet, libelles, colonnes des tableaux, codes erreur)
'
' Pas de nom d'onglet ici : les feuilles passent par leur CodeName
' (shParam, shMarche, shTrades...) -> on peut renommer / deplacer les onglets
' ============================================================

' --- Conventions du sujet ---
Public Const J_PAR_AN As Double = 365           ' base ACT/365
Public Const BP_PAR_UNITE As Double = 10000     ' frais saisis en bp du montant traite
Public Const PTS_PAR_UNITE As Double = 100      ' vol et taux : decimal -> points / %

' --- Les 3 strats de couverture (= liste deroulante de Parametres) ---
Public Const STRAT_QUOTIDIENNE As String = "Quotidienne"
Public Const STRAT_HEBDO As String = "Hebdomadaire"
Public Const STRAT_BANDE As String = "Bande de delta"

' --- Libelles du blotter et du journal ---
Public Const NATURE_OUVERTURE As String = "Ouverture"
Public Const MOTIF_DEBOUCLAGE As String = "D?bouclage"   ' ? -> passe avec ou sans accent (Like)
Public Const EVT_ECHEANCE As String = "Echeance"
Public Const EVT_COUVERTURE As String = "Couverture"
Public Const STATUT_OK As String = "OK"
Public Const STATUT_ECART As String = "ECART"
Public Const LIB_SOUS_TOTAL As String = "Sous-total"
Public Const LIB_TOTAL_BOOK As String = "TOTAL BOOK"
Public Const LIB_CASH As String = "Cash"

' --- Codes erreur maison (Err.Raise) -> on sait si le pb vient d'un parametre, d'un fichier ou des donnees ---
Public Const ERR_PARAM As Long = vbObjectError + 513
Public Const ERR_FICHIER As Long = vbObjectError + 514
Public Const ERR_DONNEES As Long = vbObjectError + 515

' --- Indice 0 des tableaux par portefeuille ou par ssj = le book entier ---
Public Const BOOK_TOTAL As Long = 0

' --- Tous les tableaux : titres en ligne 1, donnees a partir de la ligne 2 ---
Public Const LIG_TITRES As Long = 1
Public Const LIG_DEBUT As Long = 2

' --- Onglet Marche : Date | Taux | 1 spot par ssj | 1 vol par ssj | Remarque ---
' Le nb de ssj n'est pas fige -> les colonnes spot / vol se calculent (ColSpot, ColVol plus bas)
Public Const MA_DATE As Long = 1
Public Const MA_TAUX As Long = 2
Public Const PREFIXE_SPOT As String = "Spot "
Public Const PREFIXE_VOL As String = "Vol "

' --- Onglet Trades : les 18 colonnes du blotter (ordre du sujet) + 3 colonnes de controle ---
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
    TR_PRIME            ' derniere colonne du blotter
    TR_PRIX_BS          ' a partir d'ici : ajoute par notre controle de prix
    TR_ECART_PRIX
    TR_CONTROLE
End Enum

' --- Composantes du PnL des options (les 5 premieres = meme ordre que les grecques) ---
Public Enum CompPnL
    CP_DELTA = 1
    CP_GAMMA
    CP_VEGA
    CP_THETA
    CP_RHO
    CP_RESIDUEL
    CP_OPTIONS          ' PnL reel des options = somme des 6 au-dessus
End Enum

' Nom d'une composante, pour les titres de colonnes
Public Function NomComposante(ByVal composante As Long) As String
    NomComposante = Choose(composante, "Delta", "Gamma", "Vega", "Theta", "Rho", "Residuel", "PnL_options")
End Function

' --- Onglet Attribution_PnL : partie book, puis 7 colonnes (CompPnL) par portefeuille ---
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
    AT_VALEUR_BOOK      ' derniere colonne de la partie book
End Enum

' --- Onglet Journal ---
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

' --- Onglet Position_Finale (colonnes demandees par le sujet) ---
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

' Colonne du spot du ssj num k dans Marche
Public Function ColSpot(ByVal k As Long) As Long
    ColSpot = MA_TAUX + k
End Function

' Colonne de la vol du ssj num k dans Marche (les vols viennent apres tous les spots)
Public Function ColVol(ByVal k As Long, ByVal nbSsj As Long) As Long
    ColVol = MA_TAUX + nbSsj + k
End Function

' Colonne Remarque de Marche (tout au bout)
Public Function ColRemarque(ByVal nbSsj As Long) As Long
    ColRemarque = MA_TAUX + 2 * nbSsj + 1
End Function

' Colonne d'une composante de PnL pour le portefeuille num p dans Attribution_PnL
Public Function ColAttribPf(ByVal p As Long, ByVal composante As Long) As Long
    ColAttribPf = AT_VALEUR_BOOK + (p - 1) * CP_OPTIONS + composante
End Function
