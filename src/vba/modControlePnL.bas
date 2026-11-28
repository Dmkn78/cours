Attribute VB_Name = "modControlePnL"
Option Explicit

' lg d'attribution du jour + controle du sujet
' options + couverture - frais + portage doit valoir la variation de valeur du book
Public Sub NoterJourAttrib(ByVal lig As Long, ByRef pnlJour() As Double, ByVal pnlCouv As Double, ByVal frais As Double, _
    ByVal portage As Double, ByVal valeurBook As Double, ByVal valeurPrec As Double)
    Dim n As Long, c As Long, p As Long, total As Double, variation As Double

    n = lig - g_ligAffichage + 1
    total = pnlJour(BOOK_TOTAL, CP_OPTIONS) + pnlCouv - frais + portage
    variation = valeurBook - valeurPrec

    g_attrib(n, AT_DATE) = JourSeance(lig) ' modSeance
    g_attrib(n, AT_COUVERTURE) = pnlCouv
    g_attrib(n, AT_FRAIS) = -frais
    g_attrib(n, AT_PORTAGE) = portage
    g_attrib(n, AT_TOTAL) = total
    g_attrib(n, AT_VARIATION) = variation
    g_attrib(n, AT_ECART) = total - variation
    g_attrib(n, AT_CONTROLE) = StatutControle(total - variation)
    g_attrib(n, AT_VALEUR_BOOK) = valeurBook
    For c = CP_DELTA To CP_OPTIONS
        g_attrib(n, AT_DATE + c) = pnlJour(BOOK_TOTAL, c)
        For p = 1 To g_nbPf
            g_attrib(n, ColAttribPf(p, c)) = pnlJour(p, c) ' modMapping
        Next p
    Next c
End Sub

' OK ou ECART selon la tolerance + on compte les jours en ecart
Private Function StatutControle(ByVal ecart As Double) As String
    If Abs(ecart) > g_tolPnL Then
        StatutControle = STATUT_ECART
        g_nbEcartsPnL = g_nbEcartsPnL + 1
    Else
        StatutControle = STATUT_OK
    End If
End Function
