Attribute VB_Name = "modDonnees"
Option Explicit

Private Const TOL_PRIME_EUR As Double = 0.01 ' arrondi admis entre Prime_cash et -qte x prix

' onglet Marche -> tableau en memoire + liste des ssj, renvoie le nb de ssj
' on relit la feuille car elle a pu etre modifiee a la main depuis l'import
Public Function RecupMarche(ByRef marche As Variant, ByRef ssj() As String) As Long
    Dim derLig As Long, derCol As Long, nbSsj As Long

    derLig = DerLigne(shMarche, MA_DATE)
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & shMarche.Name & " vide : importer les donnees de marche d'abord."
    derCol = DerColonne(shMarche, LIG_TITRES)
    marche = shMarche.Range(shMarche.Cells(LIG_TITRES, MA_DATE), shMarche.Cells(derLig, derCol)).Value

    nbSsj = RecupSsj(marche, ssj)
    VerifCalendrier marche
    RecupMarche = nbSsj
End Function

' les ssj sont lus dans les titres "Spot xxx", renvoie leur nb
Private Function RecupSsj(ByRef marche As Variant, ByRef ssj() As String) As Long
    Dim col As Long, k As Long, nbSsj As Long, derCol As Long, nom As String

    nom = shMarche.Name
    derCol = UBound(marche, 2)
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
    RecupSsj = nbSsj
End Function

' de vraies dates, qui montent
Private Sub VerifCalendrier(ByRef marche As Variant)
    Dim lig As Long, nom As String

    nom = shMarche.Name
    For lig = LIG_DEBUT To UBound(marche, 1)
        marche(lig, MA_DATE) = DateTable(marche, lig, MA_DATE, nom)
        If lig > LIG_DEBUT Then
            Exiger marche(lig, MA_DATE) > marche(lig - 1, MA_DATE), ERR_DONNEES, _
                nom & " ligne " & lig & " : dates en double ou pas dans l'ordre."
        End If
    Next lig
End Sub

' onglet Trades -> tableau en memoire, chaque lg verifiee. renvoie le num de la derniere lg
Public Function RecupTrades(ByRef trades As Variant) As Long
    Dim t As Long, derLig As Long, nbPrimesKO As Long, nom As String

    nom = shTrades.Name
    derLig = DerLigne(shTrades, TR_ID)
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & nom & " vide : importer le blotter d'abord."
    trades = shTrades.Range(shTrades.Cells(LIG_TITRES, TR_ID), shTrades.Cells(derLig, TR_PRIME)).Value

    For t = LIG_DEBUT To derLig
        VerifIdentiteTrade trades, t
        VerifChiffresTrade trades, t
        ' la prime du blotter doit valoir -qte x prix, c'est ce montant que le moteur passe en cash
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

' qui est ce trade -> ID unique, pf, nature, type
Private Sub VerifIdentiteTrade(ByRef trades As Variant, ByVal t As Long)
    Dim ref As String, nature As String, typeOption As String

    Exiger Len(Trim(CStr(trades(t, TR_ID)))) > 0, ERR_DONNEES, shTrades.Name & " ligne " & t & " : ID manquant."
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
End Sub

' dates et nombres du trade, remis au bon type dans le tableau au passage
Private Sub VerifChiffresTrade(ByRef trades As Variant, ByVal t As Long)
    Dim nom As String, ref As String

    nom = shTrades.Name
    ref = RefTrade(trades, t)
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

' debut de message d'erreur pour un trade -> onglet (nom du moment), lg et ID
Public Function RefTrade(ByRef trades As Variant, ByVal t As Long) As String
    RefTrade = shTrades.Name & " ligne " & t & " (" & trades(t, TR_ID) & ") : "
End Function

' lg du 1er trade qui porte cet ID, 0 si aucun
Public Function LigTrade(ByRef trades As Variant, ByVal id As String) As Long
    Dim t As Long
    For t = LIG_DEBUT To UBound(trades, 1)
        If CStr(trades(t, TR_ID)) = id Then
            LigTrade = t
            Exit Function
        End If
    Next t
End Function
