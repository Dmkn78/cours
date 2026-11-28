Attribute VB_Name = "modTradesVerif"
Option Explicit

' qui est ce trade -> ID unique + pf + nature + type
Public Sub VerifIdentiteTrade(ByRef trades As Variant, ByVal t As Long)
    Dim ref As String, nature As String, typeOption As String

    Exiger Len(Trim(CStr(trades(t, TR_ID)))) > 0, ERR_DONNEES, shTrades.Name & " ligne " & t & " : ID manquant."
    ref = RefTrade(trades, t) ' modDonnees
    Exiger LigTrade(trades, CStr(trades(t, TR_ID))) = t, ERR_DONNEES, ref & "ID en double." ' modDonnees
    Exiger Len(Trim(CStr(trades(t, TR_PF)))) > 0, ERR_DONNEES, ref & "portefeuille manquant."

    nature = CStr(trades(t, TR_NATURE))
    Exiger nature = NATURE_OUVERTURE Or nature Like MOTIF_DEBOUCLAGE, ERR_DONNEES, ref & "nature inconnue '" & nature & "'."
    If nature <> NATURE_OUVERTURE Then
        Exiger Len(Trim(CStr(trades(t, TR_ID_ORIGINE)))) > 0, ERR_DONNEES, ref & "debouclage sans ID_origine."
    End If
    typeOption = UCase(Trim(CStr(trades(t, TR_TYPE))))
    Exiger typeOption = "CALL" Or typeOption = "PUT", ERR_DONNEES, ref & "type '" & trades(t, TR_TYPE) & "' inconnu (Call ou Put)."
End Sub

' dates et nombres du trade -> remis au bon type dans le tableau au passage
Public Sub VerifChiffresTrade(ByRef trades As Variant, ByVal t As Long)
    Dim nom As String, ref As String

    nom = shTrades.Name
    ref = RefTrade(trades, t) ' modDonnees
    trades(t, TR_DATE) = DateTable(trades, t, TR_DATE, nom) ' modOutils
    trades(t, TR_ECHEANCE) = DateTable(trades, t, TR_ECHEANCE, nom)
    Exiger trades(t, TR_ECHEANCE) > trades(t, TR_DATE), ERR_DONNEES, ref & "echeance le jour du trade ou avant."

    trades(t, TR_QTE) = NombreTable(trades, t, TR_QTE, nom) ' modOutils
    trades(t, TR_STRIKE) = NombreTable(trades, t, TR_STRIKE, nom)
    trades(t, TR_PRIX_EXEC) = NombreTable(trades, t, TR_PRIX_EXEC, nom)
    Exiger trades(t, TR_QTE) <> 0, ERR_DONNEES, ref & "quantite nulle."
    Exiger trades(t, TR_STRIKE) > 0, ERR_DONNEES, ref & "strike <= 0."
    Exiger trades(t, TR_PRIX_EXEC) >= 0, ERR_DONNEES, ref & "prix d'exec negatif."
End Sub
