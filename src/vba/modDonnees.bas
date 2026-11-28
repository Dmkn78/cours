Attribute VB_Name = "modDonnees"
Option Explicit

' ============================================================
' modDonnees : relit les onglets Marche et Trades en memoire et verifie que le moteur
' peut travailler avec. Les onglets ont pu etre modifies a la main depuis l'import
' -> on ne fait confiance qu'a ce qu'on relit ici
' ============================================================

Private Const TOL_PRIME_EUR As Double = 0.01    ' arrondi admis entre Prime_cash et -qte x prix

' Onglet Marche -> tableau en memoire + liste des ssj lue dans les titres "Spot xxx"
' Renvoie le nb de ssj
Public Function RecupMarche(ByRef marche As Variant, ByRef ssj() As String) As Long
    Dim derLig As Long, derCol As Long, col As Long, lig As Long, k As Long
    Dim nbSsj As Long, nom As String

    nom = shMarche.Name
    derLig = DerLigne(shMarche, MA_DATE)
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & nom & " vide : importer les donnees de marche d'abord."
    derCol = DerColonne(shMarche, LIG_TITRES)
    marche = shMarche.Range(shMarche.Cells(LIG_TITRES, MA_DATE), shMarche.Cells(derLig, derCol)).Value

    ' Nb de ssj = nb de colonnes dont le titre commence par "Spot "
    For col = MA_TAUX + 1 To derCol
        If Left(CStr(marche(LIG_TITRES, col)), Len(PREFIXE_SPOT)) = PREFIXE_SPOT Then
            nbSsj = nbSsj + 1
        End If
    Next col
    Exiger nbSsj > 0 And derCol >= ColVol(nbSsj, nbSsj), ERR_DONNEES, _
        "Onglet " & nom & " : structure inattendue (Date | Taux | spots | vols), relancer l'import."
    ReDim ssj(1 To nbSsj)
    For k = 1 To nbSsj
        ssj(k) = Mid(CStr(marche(LIG_TITRES, ColSpot(k))), Len(PREFIXE_SPOT) + 1)
        Exiger CStr(marche(LIG_TITRES, ColVol(k, nbSsj))) = PREFIXE_VOL & ssj(k), ERR_DONNEES, _
            "Onglet " & nom & " : la colonne de vol de " & ssj(k) & " n'est pas a sa place, relancer l'import."
    Next k

    ' Calendrier : de vraies dates, strictement croissantes
    For lig = LIG_DEBUT To derLig
        marche(lig, MA_DATE) = DateTable(marche, lig, MA_DATE, nom)
        If lig > LIG_DEBUT Then
            Exiger marche(lig, MA_DATE) > marche(lig - 1, MA_DATE), ERR_DONNEES, _
                nom & " ligne " & lig & " : dates en double ou pas dans l'ordre."
        End If
    Next lig
    RecupMarche = nbSsj
End Function

' Onglet Trades -> tableau en memoire, chaque ligne verifiee. Renvoie le num de la derniere ligne
Public Function RecupTrades(ByRef trades As Variant) As Long
    Dim t As Long, derLig As Long, nbPrimesKO As Long, nom As String

    nom = shTrades.Name
    derLig = DerLigne(shTrades, TR_ID)
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & nom & " vide : importer le blotter d'abord."
    trades = shTrades.Range(shTrades.Cells(LIG_TITRES, TR_ID), shTrades.Cells(derLig, TR_PRIME)).Value

    For t = LIG_DEBUT To derLig
        VerifLigneTrade trades, t
        ' la prime du blotter doit valoir -qte x prix d'exec (c'est ce montant que le moteur passe en cash)
        If Abs(NombreTable(trades, t, TR_PRIME, nom) + trades(t, TR_QTE) * trades(t, TR_PRIX_EXEC)) > TOL_PRIME_EUR Then
            nbPrimesKO = nbPrimesKO + 1
        End If
    Next t
    If nbPrimesKO > 0 Then
        NoterLog NIV_ALERTE, "RecupTrades", nbPrimesKO & " trade(s) dont Prime_cash ne vaut pas -Quantite x Prix_exec : " & _
            "le moteur a utilise -Quantite x Prix_exec."
    End If
    RecupTrades = derLig
End Function

' Verif d'une ligne de trade : tout ce dont le moteur a besoin doit etre exploitable
' Les dates et les nombres sont remis au bon type dans le tableau au passage
Private Sub VerifLigneTrade(ByRef trades As Variant, ByVal t As Long)
    Dim nom As String, ref As String, nature As String, typeOption As String

    nom = shTrades.Name
    Exiger Len(Trim(CStr(trades(t, TR_ID)))) > 0, ERR_DONNEES, nom & " ligne " & t & " : ID manquant."
    ref = RefTrade(trades, t)
    Exiger LigTrade(trades, CStr(trades(t, TR_ID))) = t, ERR_DONNEES, ref & "ID en double."
    Exiger Len(Trim(CStr(trades(t, TR_PF)))) > 0, ERR_DONNEES, ref & "portefeuille manquant."

    nature = CStr(trades(t, TR_NATURE))
    Exiger nature = NATURE_OUVERTURE Or nature Like MOTIF_DEBOUCLAGE, ERR_DONNEES, ref & "nature inconnue '" & nature & "'."
    If nature <> NATURE_OUVERTURE Then
        Exiger Len(Trim(CStr(trades(t, TR_ID_ORIGINE)))) > 0, ERR_DONNEES, ref & "debouclage sans ID_origine."
    End If
    typeOption = UCase(Trim(CStr(trades(t, TR_TYPE))))
    Exiger typeOption = "CALL" Or typeOption = "PUT", ERR_DONNEES, ref & "type '" & trades(t, TR_TYPE) & "' inconnu (Call ou Put)."

    trades(t, TR_DATE) = DateTable(trades, t, TR_DATE, nom)
    trades(t, TR_ECHEANCE) = DateTable(trades, t, TR_ECHEANCE, nom)
    Exiger trades(t, TR_ECHEANCE) > trades(t, TR_DATE), ERR_DONNEES, ref & "echeance le jour du trade ou avant."

    trades(t, TR_QTE) = NombreTable(trades, t, TR_QTE, nom)
    trades(t, TR_STRIKE) = NombreTable(trades, t, TR_STRIKE, nom)
    trades(t, TR_PRIX_EXEC) = NombreTable(trades, t, TR_PRIX_EXEC, nom)
    Exiger trades(t, TR_QTE) <> 0, ERR_DONNEES, ref & "quantite nulle."
    Exiger trades(t, TR_STRIKE) > 0, ERR_DONNEES, ref & "strike <= 0."
    Exiger trades(t, TR_PRIX_EXEC) >= 0, ERR_DONNEES, ref & "prix d'exec negatif."
End Sub

' Debut de message d'erreur pour un trade : onglet (nom actuel), ligne et ID
Public Function RefTrade(ByRef trades As Variant, ByVal t As Long) As String
    RefTrade = shTrades.Name & " ligne " & t & " (" & trades(t, TR_ID) & ") : "
End Function

' Ligne du 1er trade qui porte cet ID (0 si aucun)
Public Function LigTrade(ByRef trades As Variant, ByVal id As String) As Long
    Dim t As Long
    For t = LIG_DEBUT To UBound(trades, 1)
        If CStr(trades(t, TR_ID)) = id Then
            LigTrade = t
            Exit Function
        End If
    Next t
End Function

' Controle demande par le sujet : notre pricer doit retrouver le prix d'exec du blotter a partir
' des conditions du jour du trade (spot, taux, vol, maturite du blotter), a la tolerance pres.
' Ecrit Prix_BS | Ecart | Controle a droite du blotter et renvoie le nb d'ecarts.
' Rejoue a chaque simu : l'onglet Trades a pu etre modifie a la main entre-temps
Public Function VerifPrixBlotter() As Long
    Dim trades As Variant, controle() As Variant
    Dim derLig As Long, lig As Long, nbEcarts As Long
    Dim tolerance As Double, prixBS As Double, ecart As Double, nom As String

    nom = shTrades.Name
    derLig = DerLigne(shTrades, TR_ID)
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & nom & " vide : importer le blotter d'abord."
    tolerance = ParamNombre("P_TolerancePrix")
    trades = shTrades.Range(shTrades.Cells(LIG_TITRES, TR_ID), shTrades.Cells(derLig, TR_PRIME)).Value

    ReDim controle(1 To derLig, 1 To 3)         ' Prix_BS | Ecart | Controle
    controle(LIG_TITRES, 1) = "Prix_BS"
    controle(LIG_TITRES, 2) = "Ecart"
    controle(LIG_TITRES, 3) = "Controle"
    For lig = LIG_DEBUT To derLig
        prixBS = BS_Prix(NombreTable(trades, lig, TR_SPOT, nom), NombreTable(trades, lig, TR_STRIKE, nom), _
            NombreTable(trades, lig, TR_MAT_ANNEES, nom), NombreTable(trades, lig, TR_TAUX, nom), _
            NombreTable(trades, lig, TR_VOL, nom), CStr(trades(lig, TR_TYPE)))
        ecart = prixBS - NombreTable(trades, lig, TR_PRIX_EXEC, nom)
        controle(lig, 1) = prixBS
        controle(lig, 2) = ecart
        If Abs(ecart) > tolerance Then
            controle(lig, 3) = STATUT_ECART
            nbEcarts = nbEcarts + 1
        Else
            controle(lig, 3) = STATUT_OK
        End If
    Next lig

    With shTrades.Cells(LIG_TITRES, TR_PRIX_BS).Resize(derLig, 3)
        .Value = controle
        EnteteTableau .Rows(1)
        .Columns(1).NumberFormat = "0.0000"
        .Columns(2).NumberFormat = "0.0000"
        .Columns.AutoFit
    End With
    If nbEcarts > 0 Then
        NoterLog NIV_ALERTE, "VerifPrixBlotter", nbEcarts & " trade(s) dont le prix d'exec s'ecarte du prix Black-Scholes de plus de " & _
            tolerance & " : voir la colonne Controle de l'onglet " & nom & "."
    End If
    VerifPrixBlotter = nbEcarts
End Function
