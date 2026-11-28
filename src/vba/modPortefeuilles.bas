Attribute VB_Name = "modPortefeuilles"
Option Explicit
Option Private Module

' col du comparatif -> 5 col d'activite, puis les 7 composantes de PnL (PF_PNL + composante)
' puis les 5 grecques en EUR (PF_GRECQUES + composante)
Private Const PF_PNL As Long = 5
Private Const PF_GRECQUES As Long = 12

' onglet Portefeuilles du rapport -> 1 lg par client, pour comparer ce que chaque profil laisse au desk
Public Sub EcrirePortefeuilles(ByVal ancre As Range, ByRef attrib As Variant, ByRef trades As Variant, _
    ByRef pos As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim comparatif() As Variant, p As Long, c As Long

    ReDim comparatif(1 To nbPf, 1 To PF_GRECQUES + CP_RHO)
    For p = 1 To nbPf
        comparatif(p, 1) = pf(p)
        ActivitePf comparatif, p, trades, attrib(LIG_DEBUT, AT_DATE), attrib(UBound(attrib, 1), AT_DATE)
        ' PnL options cumule par composante
        For c = CP_DELTA To CP_OPTIONS
            comparatif(p, PF_PNL + c) = SommeColonne(attrib, ColAttribPf(p, c))
        Next c
        GrecquesFinalesPf comparatif, p, pos
    Next p
    ancre.Resize(nbPf, UBound(comparatif, 2)).Value = comparatif
End Sub

' activite d'un client sur la periode -> nb d'ouvertures et de debouclages
' moneyness moyenne a l'ouverture, primes nettes (+ encaissees, - payees par le desk)
Private Sub ActivitePf(ByRef comparatif() As Variant, ByVal p As Long, ByRef trades As Variant, _
    ByVal dateDeb As Date, ByVal dateFin As Date)
    Dim t As Long, nbOuv As Long, nbDeb As Long, moneyness As Double, primes As Double

    For t = LIG_DEBUT To UBound(trades, 1)
        If trades(t, TR_PF) = comparatif(p, 1) And trades(t, TR_DATE) >= dateDeb And trades(t, TR_DATE) <= dateFin Then
            primes = primes - trades(t, TR_QTE) * trades(t, TR_PRIX_EXEC)
            If trades(t, TR_NATURE) = NATURE_OUVERTURE Then
                nbOuv = nbOuv + 1
                moneyness = moneyness + trades(t, TR_MONEYNESS)
            Else
                nbDeb = nbDeb + 1
            End If
        End If
    Next t
    comparatif(p, 2) = nbOuv
    comparatif(p, 3) = nbDeb
    If nbOuv > 0 Then
        comparatif(p, 4) = moneyness / nbOuv
    End If
    comparatif(p, 5) = primes
End Sub

' grecques EUR en fin de periode = lg de sous-total du pf dans Position_Finale
' 0 partout si le client a plus rien en stock
Private Sub GrecquesFinalesPf(ByRef comparatif() As Variant, ByVal p As Long, ByRef pos As Variant)
    Dim lig As Long, c As Long

    lig = LigSousTotalPf(pos, CStr(comparatif(p, 1)))
    For c = CP_DELTA To CP_RHO
        If lig > 0 Then
            comparatif(p, PF_GRECQUES + c) = pos(lig, PO_DELTA_EUR + c - 1)
        Else
            comparatif(p, PF_GRECQUES + c) = 0
        End If
    Next c
End Sub

' lg du sous-total d'un pf dans Position_Finale (celle sans ssj), 0 si absente
Private Function LigSousTotalPf(ByRef pos As Variant, ByVal nomPf As String) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(pos, 1)
        If CStr(pos(lig, PO_ID)) = LIB_SOUS_TOTAL And CStr(pos(lig, PO_PF)) = nomPf And Len(CStr(pos(lig, PO_SSJ))) = 0 Then
            LigSousTotalPf = lig
            Exit Function
        End If
    Next lig
End Function
