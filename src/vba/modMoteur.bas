Attribute VB_Name = "modMoteur"
Option Explicit

' ============================================================
' modMoteur : rejoue le book seance par seance (tout se passe a la cloture)
'
' Deroule d'une journee J :
'   1. portage du cash au taux de J-1
'   2. PnL du stock de la veille : reval complete + explication par les grecques de J-1
'   3. echeances du jour (payoff regle en cash, l'option sort du stock)
'   4. trades du jour (ouvertures / debouclages au prix d'exec du blotter)
'   5. topo : reval du stock + delta net par ssj
'   6. couverture selon la strat choisie
'   7. valeur du book + controle (somme des lignes de PnL = variation de valeur)
'
' L'etat du book vit dans les variables m_ ci-dessous, le temps d'une simu.
' Les regles (quand couvrir, frais, portage) sont dans modRegles, les formules dans modBS,
' la relecture et la verif des onglets d'entree dans modDonnees
' ============================================================

' --- Donnees d'entree en memoire ---
Private m_marche As Variant         ' onglet Marche (1 lig = 1 seance, memes num de lig que la feuille)
Private m_trades As Variant         ' onglet Trades (1 lig = 1 trade, memes num de lig que la feuille)
Private m_derTrade As Long          ' derniere lig de trade
Private m_nbSsj As Long
Private m_ssj() As String           ' tickers, dans l'ordre des colonnes de Marche
Private m_nbPf As Long
Private m_pf() As String            ' portefeuilles, dans l'ordre ou ils apparaissent dans le blotter
Private m_ssjTrade() As Long        ' num de ssj de chaque trade
Private m_pfTrade() As Long         ' num de pf de chaque trade

' --- Parametres de la simu ---
Private m_dateDebut As Date
Private m_dateFin As Date
Private m_strat As String
Private m_coutBp As Double
Private m_seuilDeltaCash As Double
Private m_tolPnL As Double

' --- Fenetre de calcul (num de lig dans Marche) ---
Private m_ligDepart As Long         ' 1re seance rejouee (peut etre avant la date de debut)
Private m_ligAffichage As Long      ' 1re seance ecrite dans les resultats
Private m_ligFin As Long            ' derniere seance

' --- Etat du book ---
Private m_qteRest() As Double       ' qte restante par trade d'ouverture (0 = pas ou plus en stock)
Private m_prixPrec() As Double      ' prix unitaire a la derniere cloture
Private m_grecPrec() As Double      ' grecques unitaires a la derniere cloture (trade, CP_DELTA..CP_RHO)
Private m_posHedge() As Double      ' qte de ssj detenue en couverture
Private m_cash As Double

' --- Resultats en memoire, ecrits d'un bloc a la fin ---
Private m_journal() As Variant
Private m_nbJournal As Long
Private m_attrib() As Variant
Private m_nbAttrib As Long
Private m_nbEcartsPnL As Long       ' nb de jours ou le controle PnL ne boucle pas

' Etape 3 du pipeline : charge, verifie, rejoue la periode, ecrit les resultats
' Renvoie le bilan de la simu en 1 phrase
Public Function LancerSimu() As String
    Dim posOptions() As Variant, nbOptions As Long, spotFin() As Double
    Dim nbEcartsPrix As Long, k As Long, bilan As String

    VerifParam
    RecupParamSimu
    m_nbSsj = RecupMarche(m_marche, m_ssj)
    m_derTrade = RecupTrades(m_trades)
    RattacherTrades
    nbEcartsPrix = VerifPrixBlotter()
    RazSorties                          ' RAZ avant de relancer : jamais de vieux resultats a l'ecran
    CalerPeriode
    InitBook

    JouerPeriode

    ' Restitution : le moteur passe ses tableaux, modSorties et modScenarios ecrivent les feuilles
    nbOptions = TablePosition(posOptions)
    ReDim spotFin(1 To m_nbSsj)
    For k = 1 To m_nbSsj
        spotFin(k) = SpotSeance(m_ligFin, k)
    Next k
    EcrireJournal m_journal, m_nbJournal
    EcrireAttribution m_attrib, m_nbAttrib, m_pf, m_nbPf
    EcrirePosition posOptions, nbOptions, m_ssj, m_nbSsj, m_posHedge, spotFin, m_cash
    CalculScenarios posOptions, nbOptions, m_ssj, m_nbSsj, m_posHedge, spotFin

    bilan = m_nbAttrib & " seances du " & Format(m_marche(m_ligAffichage, MA_DATE), "dd/mm/yyyy") & " au " & _
        Format(m_marche(m_ligFin, MA_DATE), "dd/mm/yyyy") & ", strat " & m_strat & ", valeur finale du book " & _
        Format(m_attrib(m_nbAttrib, AT_VALEUR_BOOK), "#,##0.00") & " EUR, " & m_nbEcartsPnL & " jour(s) en ecart de controle PnL, " & _
        nbEcartsPrix & " ecart(s) de prix"
    If m_nbEcartsPnL > 0 Then
        NoterLog NIV_ALERTE, "LancerSimu", bilan
    Else
        NoterLog NIV_INFO, "LancerSimu", bilan
    End If
    MajStatut "E_Simu", bilan
    LancerSimu = "Simulation : " & bilan
End Function

' Parametres de la simu, lus 1 seule fois (VerifParam est passe avant)
Private Sub RecupParamSimu()
    m_dateDebut = ParamDate("P_DateDebut")
    m_dateFin = ParamDate("P_DateFin")
    m_strat = ParamTexte("P_Strat")
    m_coutBp = ParamNombre("P_CoutTransac")
    m_tolPnL = ParamNombre("P_ToleranceControle")
    m_seuilDeltaCash = 0
    If m_strat = STRAT_BANDE Then
        m_seuilDeltaCash = ParamNombre("P_SeuilDeltaCash")
    End If
End Sub

' Rattache chaque trade a son ssj (colonne de Marche) et a son portefeuille (liste lue dans le blotter)
Private Sub RattacherTrades()
    Dim t As Long

    ReDim m_ssjTrade(LIG_DEBUT To m_derTrade)
    ReDim m_pfTrade(LIG_DEBUT To m_derTrade)
    m_nbPf = ListeDistincte(m_trades, TR_PF, m_pf)
    For t = LIG_DEBUT To m_derTrade
        m_ssjTrade(t) = NumDansListe(CStr(m_trades(t, TR_SSJ)), m_ssj, m_nbSsj)
        Exiger m_ssjTrade(t) > 0, ERR_DONNEES, RefTrade(m_trades, t) & "sous-jacent '" & m_trades(t, TR_SSJ) & _
            "' absent de l'onglet " & shMarche.Name & "."
        m_pfTrade(t) = NumDansListe(CStr(m_trades(t, TR_PF)), m_pf, m_nbPf)
    Next t
End Sub

' Ligne d'une seance dans Marche (0 si ce n'est pas un jour de cotation)
Private Function LigSeance(ByVal jour As Date) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(m_marche, 1)
        If m_marche(lig, MA_DATE) = jour Then
            LigSeance = lig
            Exit Function
        End If
    Next lig
End Function

' Fenetre de calcul. On part de la 1re seance utile : la date de debut, ou le 1er trade s'il est plus
' ancien (le book a une histoire : stock, cash et couverture doivent deja etre justes au debut)
Private Sub CalerPeriode()
    Dim lig As Long, t As Long, derLig As Long, depart As Date

    depart = m_dateDebut
    For t = LIG_DEBUT To m_derTrade
        If m_trades(t, TR_DATE) < depart Then
            depart = m_trades(t, TR_DATE)
        End If
    Next t

    derLig = UBound(m_marche, 1)
    m_ligDepart = 0
    m_ligAffichage = 0
    m_ligFin = 0
    For lig = LIG_DEBUT To derLig
        If m_ligDepart = 0 And m_marche(lig, MA_DATE) >= depart Then
            m_ligDepart = lig
        End If
        If m_ligAffichage = 0 And m_marche(lig, MA_DATE) >= m_dateDebut Then
            m_ligAffichage = lig
        End If
        If m_marche(lig, MA_DATE) <= m_dateFin Then
            m_ligFin = lig
        End If
    Next lig
    Exiger m_ligAffichage > 0 And m_ligFin >= m_ligAffichage, ERR_PARAM, _
        "Aucune seance de marche entre le " & Format(m_dateDebut, "dd/mm/yyyy") & " et le " & Format(m_dateFin, "dd/mm/yyyy") & "."
    If m_dateFin > m_marche(derLig, MA_DATE) Then
        NoterLog NIV_ALERTE, "CalerPeriode", "Date de fin apres la derniere seance de marche : simulation arretee au " & _
            Format(m_marche(derLig, MA_DATE), "dd/mm/yyyy") & "."
    End If

    ' Un trade de la periode doit tomber un jour de cotation, sinon on ne peut pas le passer
    For t = LIG_DEBUT To m_derTrade
        If m_trades(t, TR_DATE) <= m_marche(m_ligFin, MA_DATE) Then
            Exiger LigSeance(m_trades(t, TR_DATE)) > 0, ERR_DONNEES, RefTrade(m_trades, t) & "pas de seance de marche le " & _
                Format(m_trades(t, TR_DATE), "dd/mm/yyyy") & "."
        End If
    Next t
End Sub

' Book vide au depart + tableaux de resultats dimensionnes sur les donnees
Private Sub InitBook()
    ReDim m_qteRest(LIG_DEBUT To m_derTrade)
    ReDim m_prixPrec(LIG_DEBUT To m_derTrade)
    ReDim m_grecPrec(LIG_DEBUT To m_derTrade, CP_DELTA To CP_RHO)
    ReDim m_posHedge(1 To m_nbSsj)
    m_cash = 0

    ' Journal, borne max : chaque trade passe 1 fois et echoit au plus 1 fois, + 1 ajustement
    ' de couverture par ssj et par seance
    ReDim m_journal(1 To 2 * m_derTrade + (m_ligFin - m_ligDepart + 1) * m_nbSsj, JO_DATE To JO_FRAIS)
    m_nbJournal = 0
    m_nbAttrib = m_ligFin - m_ligAffichage + 1
    ReDim m_attrib(1 To m_nbAttrib, AT_DATE To ColAttribPf(m_nbPf, CP_OPTIONS))
    m_nbEcartsPnL = 0
End Sub

' La boucle principale : 1 tour = 1 seance
Private Sub JouerPeriode()
    Dim lig As Long, jour As Date
    Dim pnlJour() As Double         ' PnL options du jour (pf, composante), pf 0 = book total
    Dim deltaSsj() As Double        ' delta des options par ssj apres les mouvements du jour
    Dim portage As Double, pnlCouv As Double, frais As Double
    Dim valeurOptions As Double, valeurBook As Double, valeurPrec As Double

    ReDim deltaSsj(1 To m_nbSsj)
    For lig = m_ligDepart To m_ligFin
        jour = m_marche(lig, MA_DATE)
        Application.StatusBar = "Simulation : " & Format(jour, "dd/mm/yyyy")
        VerifSeance lig
        ReDim pnlJour(BOOK_TOTAL To m_nbPf, CP_DELTA To CP_OPTIONS)
        portage = 0
        pnlCouv = 0

        ' Topo de la nuit : ce que le book herite de la veille (rien le 1er jour)
        If lig > m_ligDepart Then
            portage = PortageCash(m_cash, m_marche(lig - 1, MA_TAUX), DateDiff("d", m_marche(lig - 1, MA_DATE), jour))
            m_cash = m_cash + portage
            pnlCouv = PnLCouverture(lig)
            PnLStockVeille lig, pnlJour
        End If

        ' Les mouvements du jour J
        ReglerEcheances lig
        PasserTradesDuJour lig, pnlJour
        valeurOptions = TopoJourJ(lig, deltaSsj)
        frais = AjusterCouverture(lig, deltaSsj)

        ' Bilan du jour
        valeurBook = m_cash + valeurOptions + ValeurCouverture(lig)
        If lig >= m_ligAffichage Then
            NoterJourAttrib lig, pnlJour, pnlCouv, frais, portage, valeurBook, valeurPrec
        End If
        valeurPrec = valeurBook
    Next lig
End Sub

' Spot du ssj k a la seance lig
Private Function SpotSeance(ByVal lig As Long, ByVal k As Long) As Double
    SpotSeance = m_marche(lig, ColSpot(k))
End Function

' Vol du ssj k a la seance lig
Private Function VolSeance(ByVal lig As Long, ByVal k As Long) As Double
    VolSeance = m_marche(lig, ColVol(k, m_nbSsj))
End Function

' Une seance rejouee doit avoir un taux, et un spot et une vol > 0 pour chaque ssj
Private Sub VerifSeance(ByVal lig As Long)
    Dim k As Long, nom As String

    nom = shMarche.Name
    m_marche(lig, MA_TAUX) = NombreTable(m_marche, lig, MA_TAUX, nom)
    For k = 1 To m_nbSsj
        m_marche(lig, ColSpot(k)) = NombreTable(m_marche, lig, ColSpot(k), nom)
        m_marche(lig, ColVol(k, m_nbSsj)) = NombreTable(m_marche, lig, ColVol(k, m_nbSsj), nom)
        Exiger SpotSeance(lig, k) > 0 And VolSeance(lig, k) > 0, ERR_DONNEES, _
            nom & " ligne " & lig & " : spot et vol de " & m_ssj(k) & " doivent etre > 0."
    Next k
End Sub

' Maturite residuelle en annees (jours calendaires / 365), 0 une fois l'echeance atteinte
Private Function MaturiteAns(ByVal t As Long, ByVal lig As Long) As Double
    Dim nbJours As Long
    nbJours = DateDiff("d", m_marche(lig, MA_DATE), m_trades(t, TR_ECHEANCE))
    If nbJours > 0 Then
        MaturiteAns = nbJours / J_PAR_AN
    End If
End Function

' Prix BS de l'option du trade t avec le marche de la seance lig
Private Function PrixOption(ByVal t As Long, ByVal lig As Long) As Double
    Dim k As Long
    k = m_ssjTrade(t)
    PrixOption = BS_Prix(SpotSeance(lig, k), m_trades(t, TR_STRIKE), MaturiteAns(t, lig), _
        m_marche(lig, MA_TAUX), VolSeance(lig, k), CStr(m_trades(t, TR_TYPE)))
End Function

' PnL de la couverture : position de la veille x variation du spot
Private Function PnLCouverture(ByVal lig As Long) As Double
    Dim k As Long
    For k = 1 To m_nbSsj
        PnLCouverture = PnLCouverture + m_posHedge(k) * (SpotSeance(lig, k) - SpotSeance(lig - 1, k))
    Next k
End Function

' Valeur de marche de la position en ssj
Private Function ValeurCouverture(ByVal lig As Long) As Double
    Dim k As Long
    For k = 1 To m_nbSsj
        ValeurCouverture = ValeurCouverture + m_posHedge(k) * SpotSeance(lig, k)
    Next k
End Function

' PnL du jour sur le stock de la veille : on revalorise chaque option avec le marche de J (PnL reel)
' et on l'explique avec les grecques de J-1. Ce que les 5 grecques n'expliquent pas = residuel
Private Sub PnLStockVeille(ByVal lig As Long, ByRef pnlJour() As Double)
    Dim t As Long, k As Long, c As Long, p As Long, qte As Double
    Dim dSpot As Double, dVolPts As Double, dTauxPct As Double, nbJours As Long
    Dim comp(CP_DELTA To CP_OPTIONS) As Double

    nbJours = DateDiff("d", m_marche(lig - 1, MA_DATE), m_marche(lig, MA_DATE))
    dTauxPct = (m_marche(lig, MA_TAUX) - m_marche(lig - 1, MA_TAUX)) * PTS_PAR_UNITE
    For t = LIG_DEBUT To m_derTrade
        qte = m_qteRest(t)
        If qte <> 0 Then
            k = m_ssjTrade(t)
            p = m_pfTrade(t)
            dSpot = SpotSeance(lig, k) - SpotSeance(lig - 1, k)
            dVolPts = (VolSeance(lig, k) - VolSeance(lig - 1, k)) * PTS_PAR_UNITE
            comp(CP_DELTA) = qte * m_grecPrec(t, CP_DELTA) * dSpot
            comp(CP_GAMMA) = qte * m_grecPrec(t, CP_GAMMA) * dSpot * dSpot / 2
            comp(CP_VEGA) = qte * m_grecPrec(t, CP_VEGA) * dVolPts
            comp(CP_THETA) = qte * m_grecPrec(t, CP_THETA) * nbJours
            comp(CP_RHO) = qte * m_grecPrec(t, CP_RHO) * dTauxPct
            comp(CP_OPTIONS) = qte * (PrixOption(t, lig) - m_prixPrec(t))
            comp(CP_RESIDUEL) = comp(CP_OPTIONS)
            For c = CP_DELTA To CP_RHO
                comp(CP_RESIDUEL) = comp(CP_RESIDUEL) - comp(c)
            Next c
            For c = CP_DELTA To CP_OPTIONS
                AjouterPnL pnlJour, p, c, comp(c)
            Next c
        End If
    Next t
End Sub

' Cumule un montant de PnL sur le portefeuille et sur le book total
Private Sub AjouterPnL(ByRef pnlJour() As Double, ByVal p As Long, ByVal composante As Long, ByVal montant As Double)
    pnlJour(p, composante) = pnlJour(p, composante) + montant
    pnlJour(BOOK_TOTAL, composante) = pnlJour(BOOK_TOTAL, composante) + montant
End Sub

' Echeances : l'option est reglee a son payoff et sort du stock.
' Si l'echeance tombe un jour sans cotation, on regle a la 1re seance qui suit (et on le signale)
Private Sub ReglerEcheances(ByVal lig As Long)
    Dim t As Long, jour As Date, payoff As Double, flux As Double

    jour = m_marche(lig, MA_DATE)
    For t = LIG_DEBUT To m_derTrade
        If m_qteRest(t) <> 0 And m_trades(t, TR_ECHEANCE) <= jour Then
            payoff = PrixOption(t, lig)             ' maturite 0 -> BS_Prix renvoie le payoff
            flux = m_qteRest(t) * payoff
            m_cash = m_cash + flux
            NoterJournal jour, EVT_ECHEANCE, CStr(m_trades(t, TR_ID)), m_pf(m_pfTrade(t)), m_ssj(m_ssjTrade(t)), _
                m_qteRest(t), payoff, flux, 0
            If m_trades(t, TR_ECHEANCE) < jour Then
                NoterLog NIV_ALERTE, "ReglerEcheances", RefTrade(m_trades, t) & "echeance du " & _
                    Format(m_trades(t, TR_ECHEANCE), "dd/mm/yyyy") & " sans cotation, reglee le " & Format(jour, "dd/mm/yyyy") & "."
            End If
            m_qteRest(t) = 0
        End If
    Next t
End Sub

' Trades du jour : la prime passe en cash au prix d'exec du blotter et le stock bouge
Private Sub PasserTradesDuJour(ByVal lig As Long, ByRef pnlJour() As Double)
    Dim t As Long, tStock As Long, jour As Date
    Dim qte As Double, prixExec As Double, prime As Double, ecartExec As Double

    jour = m_marche(lig, MA_DATE)
    For t = LIG_DEBUT To m_derTrade
        If m_trades(t, TR_DATE) = jour Then
            qte = m_trades(t, TR_QTE)
            prixExec = m_trades(t, TR_PRIX_EXEC)
            prime = -qte * prixExec                 ' > 0 quand le desk vend l'option
            If m_trades(t, TR_NATURE) = NATURE_OUVERTURE Then
                tStock = t
                m_qteRest(t) = qte
            Else
                tStock = LigOuverture(t)            ' un debouclage reduit le trade d'origine
                m_qteRest(tStock) = m_qteRest(tStock) + qte
            End If
            m_cash = m_cash + prime

            ' Ecart entre le prix d'exec et notre prix de cloture : c'est du PnL du jour qu'aucune
            ' grecque n'explique -> on le range dans le residuel du portefeuille
            ecartExec = prime + qte * PrixOption(tStock, lig)
            AjouterPnL pnlJour, m_pfTrade(t), CP_RESIDUEL, ecartExec
            AjouterPnL pnlJour, m_pfTrade(t), CP_OPTIONS, ecartExec

            NoterJournal jour, CStr(m_trades(t, TR_NATURE)), CStr(m_trades(t, TR_ID)), m_pf(m_pfTrade(t)), _
                m_ssj(m_ssjTrade(t)), qte, prixExec, prime, 0
        End If
    Next t
End Sub

' Ligne du trade d'ouverture vise par le debouclage t, avec les verifs de coherence
Private Function LigOuverture(ByVal t As Long) As Long
    Dim tOrig As Long, qte As Double, ref As String

    ref = RefTrade(m_trades, t)
    tOrig = LigTrade(m_trades, CStr(m_trades(t, TR_ID_ORIGINE)))
    Exiger tOrig > 0, ERR_DONNEES, ref & "ouverture " & m_trades(t, TR_ID_ORIGINE) & " introuvable."
    Exiger m_trades(tOrig, TR_NATURE) = NATURE_OUVERTURE, ERR_DONNEES, ref & m_trades(t, TR_ID_ORIGINE) & " n'est pas une ouverture."
    ' on ne deboucle que ce qui reste en stock, et dans l'autre sens
    qte = m_trades(t, TR_QTE)
    Exiger qte * m_qteRest(tOrig) < 0 And Abs(qte) <= Abs(m_qteRest(tOrig)), ERR_DONNEES, _
        ref & "quantite " & qte & " incompatible avec ce qui reste sur " & m_trades(t, TR_ID_ORIGINE) & " (" & m_qteRest(tOrig) & ")."
    LigOuverture = tOrig
End Function

' Topo du jour J apres les mouvements : reval de chaque option en stock, valeur totale
' et delta par ssj. On garde prix et grecques : ce sont ceux de "la veille" pour demain
Private Function TopoJourJ(ByVal lig As Long, ByRef deltaSsj() As Double) As Double
    Dim t As Long, k As Long, valeurOptions As Double
    Dim spotJ As Double, volJ As Double, tauxJ As Double, strike As Double, mat As Double, typeOption As String

    For k = 1 To m_nbSsj
        deltaSsj(k) = 0
    Next k
    tauxJ = m_marche(lig, MA_TAUX)
    For t = LIG_DEBUT To m_derTrade
        If m_qteRest(t) <> 0 Then
            k = m_ssjTrade(t)
            spotJ = SpotSeance(lig, k)
            volJ = VolSeance(lig, k)
            strike = m_trades(t, TR_STRIKE)
            mat = MaturiteAns(t, lig)
            typeOption = CStr(m_trades(t, TR_TYPE))
            m_prixPrec(t) = BS_Prix(spotJ, strike, mat, tauxJ, volJ, typeOption)
            m_grecPrec(t, CP_DELTA) = BS_Delta(spotJ, strike, mat, tauxJ, volJ, typeOption)
            m_grecPrec(t, CP_GAMMA) = BS_Gamma(spotJ, strike, mat, tauxJ, volJ)
            m_grecPrec(t, CP_VEGA) = BS_Vega(spotJ, strike, mat, tauxJ, volJ)
            m_grecPrec(t, CP_THETA) = BS_Theta(spotJ, strike, mat, tauxJ, volJ, typeOption)
            m_grecPrec(t, CP_RHO) = BS_Rho(spotJ, strike, mat, tauxJ, volJ, typeOption)
            valeurOptions = valeurOptions + m_qteRest(t) * m_prixPrec(t)
            deltaSsj(k) = deltaSsj(k) + m_qteRest(t) * m_grecPrec(t, CP_DELTA)
        End If
    Next t
    TopoJourJ = valeurOptions
End Function

' Derniere seance de la semaine ? On regarde la seance suivante dans le calendrier de marche.
' Sur la toute derniere ligne de Marche on ne connait pas la suite : oui seulement un vendredi
Private Function FinSemaine(ByVal lig As Long) As Boolean
    If lig < UBound(m_marche, 1) Then
        FinSemaine = EstFinSemaine(m_marche(lig, MA_DATE), m_marche(lig + 1, MA_DATE))
    Else
        FinSemaine = (Weekday(m_marche(lig, MA_DATE)) = vbFriday)
    End If
End Function

' Couverture : pour chaque ssj on regarde le delta net (options + position en ssj) et, si la strat
' le demande, on revient a un delta nul. Chaque ajustement paie des frais. Renvoie les frais du jour
Private Function AjusterCouverture(ByVal lig As Long, ByRef deltaSsj() As Double) As Double
    Dim k As Long, jour As Date, finSem As Boolean
    Dim deltaNet As Double, qteTraitee As Double, montant As Double, frais As Double, fraisJour As Double

    jour = m_marche(lig, MA_DATE)
    finSem = FinSemaine(lig)
    For k = 1 To m_nbSsj
        deltaNet = deltaSsj(k) + m_posHedge(k)
        If deltaNet <> 0 And DoitRebalancer(m_strat, deltaNet * SpotSeance(lig, k), m_seuilDeltaCash, finSem) Then
            qteTraitee = -deltaNet                  ' > 0 : on achete du ssj, < 0 : on en vend
            montant = qteTraitee * SpotSeance(lig, k)
            frais = FraisTransac(montant, m_coutBp)
            m_posHedge(k) = m_posHedge(k) + qteTraitee
            m_cash = m_cash - montant - frais
            fraisJour = fraisJour + frais
            NoterJournal jour, EVT_COUVERTURE, "", "", m_ssj(k), qteTraitee, SpotSeance(lig, k), -montant - frais, frais
        End If
    Next k
    AjusterCouverture = fraisJour
End Function

' Ajoute un evenement au journal (seulement dans la periode affichee)
Private Sub NoterJournal(ByVal jour As Date, ByVal evt As String, ByVal id As String, ByVal pf As String, _
    ByVal ssj As String, ByVal qte As Double, ByVal prix As Double, ByVal montantCash As Double, ByVal frais As Double)
    If jour < m_marche(m_ligAffichage, MA_DATE) Then
        Exit Sub
    End If
    m_nbJournal = m_nbJournal + 1
    m_journal(m_nbJournal, JO_DATE) = jour
    m_journal(m_nbJournal, JO_EVT) = evt
    m_journal(m_nbJournal, JO_ID) = id
    m_journal(m_nbJournal, JO_PF) = pf
    m_journal(m_nbJournal, JO_SSJ) = ssj
    m_journal(m_nbJournal, JO_QTE) = qte
    m_journal(m_nbJournal, JO_PRIX) = prix
    m_journal(m_nbJournal, JO_CASH) = montantCash
    m_journal(m_nbJournal, JO_FRAIS) = frais
End Sub

' Ligne d'attribution du jour + controle du sujet : la somme des lignes additives
' (options, couverture, frais, portage) doit valoir la variation de valeur du book
Private Sub NoterJourAttrib(ByVal lig As Long, ByRef pnlJour() As Double, ByVal pnlCouv As Double, ByVal frais As Double, _
    ByVal portage As Double, ByVal valeurBook As Double, ByVal valeurPrec As Double)
    Dim n As Long, c As Long, p As Long, total As Double, variation As Double

    n = lig - m_ligAffichage + 1
    total = pnlJour(BOOK_TOTAL, CP_OPTIONS) + pnlCouv - frais + portage
    variation = valeurBook - valeurPrec

    m_attrib(n, AT_DATE) = m_marche(lig, MA_DATE)
    For c = CP_DELTA To CP_OPTIONS
        m_attrib(n, AT_DATE + c) = pnlJour(BOOK_TOTAL, c)
    Next c
    m_attrib(n, AT_COUVERTURE) = pnlCouv
    m_attrib(n, AT_FRAIS) = -frais
    m_attrib(n, AT_PORTAGE) = portage
    m_attrib(n, AT_TOTAL) = total
    m_attrib(n, AT_VARIATION) = variation
    m_attrib(n, AT_ECART) = total - variation
    If Abs(total - variation) > m_tolPnL Then
        m_attrib(n, AT_CONTROLE) = STATUT_ECART
        m_nbEcartsPnL = m_nbEcartsPnL + 1
    Else
        m_attrib(n, AT_CONTROLE) = STATUT_OK
    End If
    m_attrib(n, AT_VALEUR_BOOK) = valeurBook
    For p = 1 To m_nbPf
        For c = CP_DELTA To CP_OPTIONS
            m_attrib(n, ColAttribPf(p, c)) = pnlJour(p, c)
        Next c
    Next p
End Sub

' Options encore en stock a la date finale : 1 lig par trade d'ouverture, rangees par
' portefeuille puis par ssj (l'ordre attendu dans Position_Finale). Renvoie le nb de lignes
Private Function TablePosition(ByRef pos() As Variant) As Long
    Dim p As Long, k As Long, nbLignes As Long

    ReDim pos(1 To m_derTrade, PO_ID To PO_RHO_EUR)     ' borne max : tous les trades encore vivants
    For p = 1 To m_nbPf
        For k = 1 To m_nbSsj
            AjouterGroupePosition pos, nbLignes, p, k
        Next k
    Next p
    TablePosition = nbLignes
End Function

' Ajoute a la table les options vivantes d'un portefeuille sur un ssj
Private Sub AjouterGroupePosition(ByRef pos() As Variant, ByRef nbLignes As Long, ByVal p As Long, ByVal k As Long)
    Dim t As Long
    For t = LIG_DEBUT To m_derTrade
        If m_qteRest(t) <> 0 And m_pfTrade(t) = p And m_ssjTrade(t) = k Then
            nbLignes = nbLignes + 1
            RemplirLignePosition pos, nbLignes, t
        End If
    Next t
End Sub

' Une ligne de position : caracteristiques, marche, valeur, grecques unitaires puis en EUR
Private Sub RemplirLignePosition(ByRef pos() As Variant, ByVal n As Long, ByVal t As Long)
    Dim k As Long, qte As Double, spotFin As Double

    k = m_ssjTrade(t)
    qte = m_qteRest(t)
    spotFin = SpotSeance(m_ligFin, k)
    pos(n, PO_ID) = m_trades(t, TR_ID)
    pos(n, PO_PF) = m_pf(m_pfTrade(t))
    pos(n, PO_SSJ) = m_ssj(k)
    pos(n, PO_TYPE) = m_trades(t, TR_TYPE)
    pos(n, PO_STRIKE) = m_trades(t, TR_STRIKE)
    pos(n, PO_ECHEANCE) = m_trades(t, TR_ECHEANCE)
    pos(n, PO_MAT_JOURS) = DateDiff("d", m_marche(m_ligFin, MA_DATE), m_trades(t, TR_ECHEANCE))
    pos(n, PO_QTE) = qte
    pos(n, PO_SPOT) = spotFin
    pos(n, PO_VOL) = VolSeance(m_ligFin, k)
    pos(n, PO_TAUX) = m_marche(m_ligFin, MA_TAUX)
    pos(n, PO_PRIX) = m_prixPrec(t)
    pos(n, PO_VALEUR) = qte * m_prixPrec(t)
    pos(n, PO_DELTA) = m_grecPrec(t, CP_DELTA)
    pos(n, PO_GAMMA) = m_grecPrec(t, CP_GAMMA)
    pos(n, PO_VEGA) = m_grecPrec(t, CP_VEGA)
    pos(n, PO_THETA) = m_grecPrec(t, CP_THETA)
    pos(n, PO_RHO) = m_grecPrec(t, CP_RHO)
    ' Grecques de la position en EUR
    pos(n, PO_DELTA_EUR) = qte * m_grecPrec(t, CP_DELTA) * spotFin
    pos(n, PO_GAMMA_EUR) = qte * m_grecPrec(t, CP_GAMMA) * spotFin * spotFin / PTS_PAR_UNITE   ' variation du delta EUR pour 1 % de spot
    pos(n, PO_VEGA_EUR) = qte * m_grecPrec(t, CP_VEGA)
    pos(n, PO_THETA_EUR) = qte * m_grecPrec(t, CP_THETA)
    pos(n, PO_RHO_EUR) = qte * m_grecPrec(t, CP_RHO)
End Sub
