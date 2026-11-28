Attribute VB_Name = "modMarcheImport"
Option Explicit
Option Private Module

' etape 1 -> fichier de marche vers onglet Marche, renvoie le bilan en 1 phrase
Public Function ImporterMarche() As String
    Dim spots As Variant, vols As Variant, taux As Variant
    Dim marche() As Variant, nbSsj As Long, nbReports As Long, bilan As String

    LireFichierMarche spots, vols, taux
    nbSsj = UBound(spots, 2) - 1 ' toutes les col de Spots sauf la date
    TitresMarche spots, nbSsj, marche
    nbReports = RemplirMarche(spots, vols, taux, nbSsj, marche)
    EcrireMarche marche, nbSsj

    bilan = BilanMarche(marche, nbSsj, nbReports)
    If nbReports > 0 Then
        NoterLog NIV_ALERTE, "ImporterMarche", bilan
    Else
        NoterLog NIV_INFO, "ImporterMarche", bilan
    End If
    MajStatut "E_Marche", bilan
    ImporterMarche = "Marche : " & bilan
End Function

' phrase de bilan de l'import
Private Function BilanMarche(ByRef marche() As Variant, ByVal nbSsj As Long, ByVal nbReports As Long) As String
    Dim derLig As Long, bilan As String

    derLig = UBound(marche, 1)
    bilan = (derLig - LIG_TITRES) & " seances du " & Format(marche(LIG_DEBUT, MA_DATE), "dd/mm/yyyy") & _
        " au " & Format(marche(derLig, MA_DATE), "dd/mm/yyyy") & ", " & nbSsj & " sous-jacents"
    If nbReports > 0 Then
        bilan = bilan & ", " & nbReports & " valeur(s) manquante(s) reportee(s) de la veille (colonne Remarque)"
    End If
    BilanMarche = bilan
End Function

' ecrit l'onglet Marche d'un bloc puis les formats
Private Sub EcrireMarche(ByRef marche() As Variant, ByVal nbSsj As Long)
    Dim k As Long, nbLig As Long, nbCol As Long

    nbLig = UBound(marche, 1)
    nbCol = UBound(marche, 2)
    ViderFeuille shMarche
    With shMarche
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Value = marche
        EnteteTableau .Cells(LIG_TITRES, MA_DATE).Resize(1, nbCol)
        .Columns(MA_DATE).NumberFormat = "dd/mm/yyyy"
        .Columns(MA_TAUX).NumberFormat = "0.000%"
        For k = 1 To nbSsj
            .Columns(ColSpot(k)).NumberFormat = "#,##0.00"
            .Columns(ColVol(k, nbSsj)).NumberFormat = "0.00%"
        Next k
        .Cells(LIG_TITRES, MA_DATE).Resize(nbLig, nbCol).Columns.AutoFit
    End With
End Sub
