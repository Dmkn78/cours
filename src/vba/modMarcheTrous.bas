Attribute VB_Name = "modMarcheTrous"
Option Explicit
Option Private Module

' valeur manquante (ex indice ferme un jour ferie) -> on reprend la veille et on le dit en Remarque
' pas de veille = la case reste vide, le moteur refusera cette seance
Public Function BoucherTrous(ByRef marche() As Variant, ByVal lig As Long, ByVal nbSsj As Long) As Long
    Dim col As Long, colRem As Long, nbReports As Long

    colRem = ColRemarque(nbSsj)
    For col = MA_TAUX To ColVol(nbSsj, nbSsj)
        If IsEmpty(marche(lig, col)) Then
            If lig > LIG_DEBUT And Not IsEmpty(marche(lig - 1, col)) Then
                marche(lig, col) = marche(lig - 1, col)
                marche(lig, colRem) = marche(lig, colRem) & marche(LIG_TITRES, col) & " reporte; "
                nbReports = nbReports + 1
            Else
                marche(lig, colRem) = marche(lig, colRem) & marche(LIG_TITRES, col) & " manquant; "
            End If
        Else
            Exiger IsNumeric(marche(lig, col)), ERR_DONNEES, _
                "Fichier de marche, seance du " & Format(marche(lig, MA_DATE), "dd/mm/yyyy") & ", " & _
                marche(LIG_TITRES, col) & " : nombre attendu."
        End If
    Next col
    BoucherTrous = nbReports
End Function
