Attribute VB_Name = "modMarcheRecup"
Option Explicit
Option Private Module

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
