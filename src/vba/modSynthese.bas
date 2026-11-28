Attribute VB_Name = "modSynthese"
Option Explicit

' onglet Synthese du rapport -> params + PnL total et par pf + grecques finales
' PnL cumule par composante (table + graphique empile) et commentaire
Public Sub EcrireSynthese(ByVal wbRapport As Workbook, ByRef attrib As Variant, ByRef pos As Variant, _
    ByRef pf() As String, ByVal nbPf As Long)
    Dim cumul() As Variant, zone As Range, ligTotal As Long

    ligTotal = LigTotalBook(pos)
    BlocParam ZoneRapport(wbRapport, "R_Param"), attrib ' modRapportCopie
    BlocPnL ZoneRapport(wbRapport, "R_PnL"), attrib, pf, nbPf
    BlocGrecques ZoneRapport(wbRapport, "R_Grecques"), pos, ligTotal

    ' on ecrit la table du cumul puis le graphique du template pointe dessus
    CumulerPnL attrib, cumul ' modSyntheseCumul
    Set zone = ZoneRapport(wbRapport, "R_Cumul").Resize(UBound(cumul, 1), CU_PORTAGE)
    zone.Value = cumul
    zone.Worksheet.ChartObjects(1).Chart.SetSourceData Source:=zone, PlotBy:=xlColumns

    ZoneRapport(wbRapport, "R_Commentaire").Resize(NB_LIG_COMMENTAIRE, 1).Value = CommentaireSynthese(attrib, cumul, pos, ligTotal) ' modSyntheseCommentaire
End Sub

' params de la simu -> les dates sont celles vraiment simulees
Private Sub BlocParam(ByVal ancre As Range, ByRef attrib As Variant)
    Dim bloc(1 To 5, 1 To 1) As Variant

    bloc(1, 1) = attrib(LIG_DEBUT, AT_DATE)
    bloc(2, 1) = attrib(UBound(attrib, 1), AT_DATE)
    bloc(3, 1) = ParamTexte("P_Strat") ' modParametres
    bloc(4, 1) = ParamNombre("P_CoutTransac") ' modParametres
    bloc(5, 1) = LireParam("P_SeuilDeltaCash") ' modParametres
    ancre.Resize(5, 1).Value = bloc
End Sub

' PnL de la periode -> le book puis les options de chaque pf
Private Sub BlocPnL(ByVal ancre As Range, ByRef attrib As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim bloc() As Variant, p As Long

    ReDim bloc(1 To nbPf + 1, 1 To 2)
    bloc(1, 1) = "Book total (options + couverture + couts + portage)"
    bloc(1, 2) = SommeColonne(attrib, AT_VARIATION) ' modOutils
    For p = 1 To nbPf
        bloc(p + 1, 1) = pf(p) & " (options)"
        bloc(p + 1, 2) = SommeColonne(attrib, ColAttribPf(p, CP_OPTIONS)) ' modMapping
    Next p
    ancre.Resize(nbPf + 1, 2).Value = bloc
End Sub

' grecques du book final = lg TOTAL BOOK de Position_Finale
Private Sub BlocGrecques(ByVal ancre As Range, ByRef pos As Variant, ByVal ligTotal As Long)
    Dim bloc(CP_DELTA To CP_RHO, 1 To 1) As Variant, c As Long

    For c = CP_DELTA To CP_RHO
        bloc(c, 1) = pos(ligTotal, PO_DELTA_EUR + c - 1)
    Next c
    ancre.Resize(CP_RHO, 1).Value = bloc
End Sub

' lg TOTAL BOOK de Position_Finale
Private Function LigTotalBook(ByRef pos As Variant) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(pos, 1)
        If CStr(pos(lig, PO_ID)) = LIB_TOTAL_BOOK Then
            LigTotalBook = lig
            Exit Function
        End If
    Next lig
    Err.Raise ERR_DONNEES, "VBQ", "Ligne " & LIB_TOTAL_BOOK & " introuvable dans l'onglet " & shPosition.Name & "."
End Function
