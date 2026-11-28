Attribute VB_Name = "modTradesRecup"
Option Explicit
Option Private Module

Private Const TOL_PRIME_EUR As Double = 0.01 ' arrondi admis entre Prime_cash et -qte x prix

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
