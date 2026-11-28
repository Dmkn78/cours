Attribute VB_Name = "modMarcheAssemblage"
Option Explicit
Option Private Module

' 1 lg par date de Spots, vols et taux raccroches par la date (pas le meme calendrier)
' renvoie le nb de valeurs reportees
Public Function RemplirMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant, _
    ByVal nbSsj As Long, ByRef marche() As Variant) As Long
    Dim lig As Long, k As Long, ligVol As Long, ligTaux As Long
    Dim colTauxEur As Long, colVolSource() As Long, nbReports As Long

    colTauxEur = ColTitre(taux, TITRE_TAUX_EUR)
    Exiger colTauxEur > 0, ERR_DONNEES, "Colonne '" & TITRE_TAUX_EUR & "' absente de l'onglet " & ONGLET_TAUX & "."
    ColonnesVol spots, vols, nbSsj, colVolSource

    For lig = LIG_DEBUT To UBound(spots, 1)
        marche(lig, MA_DATE) = DateSeance(spots, marche, lig)
        ligTaux = LigDate(taux, marche(lig, MA_DATE))
        If ligTaux > 0 Then
            marche(lig, MA_TAUX) = taux(ligTaux, colTauxEur)
        End If
        ligVol = LigDate(vols, marche(lig, MA_DATE))
        For k = 1 To nbSsj
            marche(lig, ColSpot(k)) = spots(lig, k + 1)
            If ligVol > 0 Then
                marche(lig, ColVol(k, nbSsj)) = vols(ligVol, colVolSource(k))
            End If
        Next k
        nbReports = nbReports + BoucherTrous(marche, lig, nbSsj)
    Next lig
    RemplirMarche = nbReports
End Function

' ou est la vol de chaque ticker dans l'onglet Vols
Private Sub ColonnesVol(ByRef spots As Variant, ByRef vols As Variant, ByVal nbSsj As Long, ByRef colVolSource() As Long)
    Dim k As Long, ticker As String

    ReDim colVolSource(1 To nbSsj)
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        colVolSource(k) = ColTitre(vols, ticker)
        Exiger colVolSource(k) > 0, ERR_DONNEES, "Pas de colonne de vol pour " & ticker & " dans l'onglet " & ONGLET_VOLS & "."
    Next k
End Sub

' date de la seance, doit etre apres celle de la lg d'avant
Private Function DateSeance(ByRef spots As Variant, ByRef marche() As Variant, ByVal lig As Long) As Date
    Dim jour As Date

    jour = DateTable(spots, lig, COL_DATE_SOURCE, ONGLET_SPOTS)
    If lig > LIG_DEBUT Then
        Exiger jour > marche(lig - 1, MA_DATE), ERR_DONNEES, _
            ONGLET_SPOTS & " ligne " & lig & " : dates en double ou pas dans l'ordre."
    End If
    DateSeance = jour
End Function

' lg d'une date dans un onglet source, 0 si pas la
Private Function LigDate(ByRef table As Variant, ByVal jour As Date) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(table, 1)
        If IsDate(table(lig, COL_DATE_SOURCE)) Then
            If CDate(table(lig, COL_DATE_SOURCE)) = jour Then
                LigDate = lig
                Exit Function
            End If
        End If
    Next lig
End Function
