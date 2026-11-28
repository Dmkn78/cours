Attribute VB_Name = "modSortieOptions"
Option Explicit
Option Private Module

' les options arrivent deja rangees par pf puis ssj
' on recopie et on glisse un sous-total a chaque fois que le ssj ou le pf change
Public Sub LignesOptions(ByRef feuille() As Variant, ByRef lig As Long, ByRef pos() As Variant, ByVal nbOptions As Long, _
    ByRef ssj() As String, ByVal nbSsj As Long, ByRef totalBook() As Double, ByRef parSsj() As Double)
    Dim n As Long, k As Long
    Dim sousTotSsj() As Double, sousTotPf() As Double

    ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
    ReDim sousTotPf(PO_ID To PO_RHO_EUR)
    For n = 1 To nbOptions
        lig = lig + 1
        k = NumDansListe(CStr(pos(n, PO_SSJ)), ssj, nbSsj)
        CopierOption feuille, lig, pos, n, sousTotSsj, sousTotPf, totalBook, parSsj, k

        If FinGroupe(pos, n, nbOptions, PO_SSJ) Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), CStr(pos(n, PO_SSJ)), sousTotSsj
            ReDim sousTotSsj(PO_ID To PO_RHO_EUR)
        End If
        If FinGroupe(pos, n, nbOptions, PO_PF) Then
            lig = lig + 1
            LigneSomme feuille, lig, LIB_SOUS_TOTAL, CStr(pos(n, PO_PF)), "", sousTotPf
            ReDim sousTotPf(PO_ID To PO_RHO_EUR)
        End If
    Next n
End Sub

' recopie 1 option et cumule ses col en EUR dans les 4 sommes
Private Sub CopierOption(ByRef feuille() As Variant, ByVal lig As Long, ByRef pos() As Variant, ByVal n As Long, _
    ByRef sousTotSsj() As Double, ByRef sousTotPf() As Double, ByRef totalBook() As Double, _
    ByRef parSsj() As Double, ByVal k As Long)
    Dim c As Long

    For c = PO_ID To PO_RHO_EUR
        feuille(lig, c) = pos(n, c)
        If EstColonneEUR(c) Then
            sousTotSsj(c) = sousTotSsj(c) + pos(n, c)
            sousTotPf(c) = sousTotPf(c) + pos(n, c)
            totalBook(c) = totalBook(c) + pos(n, c)
            parSsj(k, c) = parSsj(k, c) + pos(n, c)
        End If
    Next c
End Sub

' fin du groupe ? -> plus de lg apres, ou la suivante change de pf (ou de ssj si on regarde le ssj)
Private Function FinGroupe(ByRef pos() As Variant, ByVal n As Long, ByVal nbOptions As Long, ByVal colGroupe As Long) As Boolean
    If n = nbOptions Then
        FinGroupe = True
    ElseIf pos(n + 1, PO_PF) <> pos(n, PO_PF) Then
        FinGroupe = True
    Else
        FinGroupe = (pos(n + 1, colGroupe) <> pos(n, colGroupe))
    End If
End Function

' col qui s'additionnent entre lg -> la valeur de marche et les grecques en EUR
Private Function EstColonneEUR(ByVal c As Long) As Boolean
    EstColonneEUR = (c = PO_VALEUR Or c >= PO_DELTA_EUR)
End Function

' ecrit une lg de total ou de sous-total
Public Sub LigneSomme(ByRef feuille() As Variant, ByVal lig As Long, ByVal libelle As String, ByVal pf As String, _
    ByVal ssj As String, ByRef somme() As Double)
    Dim c As Long

    feuille(lig, PO_ID) = libelle
    feuille(lig, PO_PF) = pf
    feuille(lig, PO_SSJ) = ssj
    For c = PO_ID To PO_RHO_EUR
        If EstColonneEUR(c) Then
            feuille(lig, c) = somme(c)
        End If
    Next c
End Sub
