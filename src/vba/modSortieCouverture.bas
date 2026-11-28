Attribute VB_Name = "modSortieCouverture"
Option Explicit
Option Private Module

' 1 lg de couverture par ssj -> delta = 1 par titre, autres grecques a 0
Public Sub LignesCouverture(ByRef feuille() As Variant, ByRef lig As Long, ByRef ssj() As String, ByVal nbSsj As Long, _
    ByRef posHedge() As Double, ByRef spotFin() As Double, ByRef totalBook() As Double)
    Dim k As Long, c As Long, valeur As Double

    For k = 1 To nbSsj
        lig = lig + 1
        valeur = posHedge(k) * spotFin(k)
        feuille(lig, PO_ID) = EVT_COUVERTURE
        feuille(lig, PO_SSJ) = ssj(k)
        feuille(lig, PO_TYPE) = EVT_COUVERTURE
        feuille(lig, PO_QTE) = posHedge(k)
        feuille(lig, PO_SPOT) = spotFin(k)
        feuille(lig, PO_PRIX) = spotFin(k)
        feuille(lig, PO_VALEUR) = valeur
        For c = PO_DELTA To PO_RHO_EUR
            feuille(lig, c) = 0
        Next c
        feuille(lig, PO_DELTA) = 1
        feuille(lig, PO_DELTA_EUR) = valeur
        totalBook(PO_VALEUR) = totalBook(PO_VALEUR) + valeur
        totalBook(PO_DELTA_EUR) = totalBook(PO_DELTA_EUR) + valeur
    Next k
End Sub

' la lg de cash puis le total du book
Public Sub LignesCashEtTotal(ByRef feuille() As Variant, ByRef lig As Long, ByVal cash As Double, ByRef totalBook() As Double)
    lig = lig + 1
    feuille(lig, PO_ID) = LIB_CASH
    feuille(lig, PO_VALEUR) = cash
    totalBook(PO_VALEUR) = totalBook(PO_VALEUR) + cash

    lig = lig + 1
    LigneSomme feuille, lig, LIB_TOTAL_BOOK, "", "", totalBook
End Sub
