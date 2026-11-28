Attribute VB_Name = "modControlePrix"
Option Explicit

' controle du sujet -> notre pricer doit retrouver le prix d'exec du blotter
' avec spot + taux + vol + maturite du jour du trade
' ecrit Prix_BS / Ecart / Controle a droite du blotter. renvoie le nb d'ecarts
' rejoue a chaque simu car l'onglet Trades a pu bouger entre temps
Public Function VerifPrixBlotter() As Long
    Dim trades As Variant, controle() As Variant
    Dim derLig As Long, lig As Long, nbEcarts As Long
    Dim tolerance As Double, ecart As Double

    derLig = DerLigne(shTrades, TR_ID) ' modOutils
    Exiger derLig >= LIG_DEBUT, ERR_DONNEES, "Onglet " & shTrades.Name & " vide : importer le blotter d'abord."
    tolerance = ParamNombre("P_TolerancePrix") ' modParametres
    trades = shTrades.Range(shTrades.Cells(LIG_TITRES, TR_ID), shTrades.Cells(derLig, TR_PRIME)).Value

    ReDim controle(1 To derLig, 1 To 3)
    controle(LIG_TITRES, 1) = "Prix_BS"
    controle(LIG_TITRES, 2) = "Ecart"
    controle(LIG_TITRES, 3) = "Controle"
    For lig = LIG_DEBUT To derLig
        controle(lig, 1) = PrixBSDuTrade(trades, lig)
        ecart = controle(lig, 1) - NombreTable(trades, lig, TR_PRIX_EXEC, shTrades.Name) ' modOutils
        controle(lig, 2) = ecart
        If Abs(ecart) > tolerance Then
            controle(lig, 3) = STATUT_ECART
            nbEcarts = nbEcarts + 1
        Else
            controle(lig, 3) = STATUT_OK
        End If
    Next lig

    EcrireControle controle, derLig
    If nbEcarts > 0 Then
        NoterLog NIV_ALERTE, "VerifPrixBlotter", nbEcarts & " trade(s) dont le prix d'exec s'ecarte du prix Black-Scholes de plus de " & _
            tolerance & " : voir la colonne Controle de l'onglet " & shTrades.Name & "." ' modLogs
    End If
    VerifPrixBlotter = nbEcarts
End Function

' prix BS d'une lg du blotter avec ses propres conditions de marche
Private Function PrixBSDuTrade(ByRef trades As Variant, ByVal lig As Long) As Double
    Dim nom As String

    nom = shTrades.Name
    PrixBSDuTrade = BS_Prix(NombreTable(trades, lig, TR_SPOT, nom), NombreTable(trades, lig, TR_STRIKE, nom), _
        NombreTable(trades, lig, TR_MAT_ANNEES, nom), NombreTable(trades, lig, TR_TAUX, nom), _
        NombreTable(trades, lig, TR_VOL, nom), CStr(trades(lig, TR_TYPE))) ' modBS + modOutils
End Function

' les 3 col de controle a droite du blotter
Private Sub EcrireControle(ByRef controle() As Variant, ByVal derLig As Long)
    With shTrades.Cells(LIG_TITRES, TR_PRIX_BS).Resize(derLig, 3)
        .Value = controle
        EnteteTableau .Rows(1) ' modFormat
        .Columns(1).NumberFormat = "0.0000"
        .Columns(2).NumberFormat = "0.0000"
        .Columns.AutoFit
    End With
End Sub
