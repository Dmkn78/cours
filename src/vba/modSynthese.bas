Attribute VB_Name = "modSynthese"
Option Explicit

Private Const NB_LIG_COMMENTAIRE As Long = 5 ' le sujet demande 5 lg de commentaire

' col de la table du PnL cumule (source du graphique)
' la date, les 6 composantes options (col = CU_DATE + composante), puis les 3 lg du book
Private Const CU_DATE As Long = 1
Private Const CU_COUVERTURE As Long = 8
Private Const CU_FRAIS As Long = 9
Private Const CU_PORTAGE As Long = 10

' onglet Synthese du rapport -> params, PnL total et par pf, grecques finales
' PnL cumule par composante (table + graphique empile) et commentaire
Public Sub EcrireSynthese(ByVal wbRapport As Workbook, ByRef attrib As Variant, ByRef pos As Variant, _
    ByRef pf() As String, ByVal nbPf As Long)
    Dim cumul() As Variant, zone As Range, ligTotal As Long

    ligTotal = LigTotalBook(pos)
    BlocParam ZoneRapport(wbRapport, "R_Param"), attrib
    BlocPnL ZoneRapport(wbRapport, "R_PnL"), attrib, pf, nbPf
    BlocGrecques ZoneRapport(wbRapport, "R_Grecques"), pos, ligTotal

    ' on ecrit la table du cumul puis le graphique du template pointe dessus
    CumulerPnL attrib, cumul
    Set zone = ZoneRapport(wbRapport, "R_Cumul").Resize(UBound(cumul, 1), CU_PORTAGE)
    zone.Value = cumul
    zone.Worksheet.ChartObjects(1).Chart.SetSourceData Source:=zone, PlotBy:=xlColumns

    ZoneRapport(wbRapport, "R_Commentaire").Resize(NB_LIG_COMMENTAIRE, 1).Value = CommentaireSynthese(attrib, cumul, pos, ligTotal)
End Sub

' params de la simu, les dates sont celles vraiment simulees
Private Sub BlocParam(ByVal ancre As Range, ByRef attrib As Variant)
    Dim bloc(1 To 5, 1 To 1) As Variant

    bloc(1, 1) = attrib(LIG_DEBUT, AT_DATE)
    bloc(2, 1) = attrib(UBound(attrib, 1), AT_DATE)
    bloc(3, 1) = ParamTexte("P_Strat")
    bloc(4, 1) = ParamNombre("P_CoutTransac")
    bloc(5, 1) = LireParam("P_SeuilDeltaCash")
    ancre.Resize(5, 1).Value = bloc
End Sub

' PnL de la periode -> le book, puis les options de chaque pf
Private Sub BlocPnL(ByVal ancre As Range, ByRef attrib As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim bloc() As Variant, p As Long

    ReDim bloc(1 To nbPf + 1, 1 To 2)
    bloc(1, 1) = "Book total (options + couverture + couts + portage)"
    bloc(1, 2) = SommeColonne(attrib, AT_VARIATION)
    For p = 1 To nbPf
        bloc(p + 1, 1) = pf(p) & " (options)"
        bloc(p + 1, 2) = SommeColonne(attrib, ColAttribPf(p, CP_OPTIONS))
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

' PnL cumule par composante -> les 9 lg additives du sujet, jour apres jour
' memes num de lg que attrib (titres en 1, puis 1 lg par seance)
Private Sub CumulerPnL(ByRef attrib As Variant, ByRef cumul() As Variant)
    Dim colonnes As Variant, colAttrib As Long, c As Long, lig As Long, derLig As Long

    derLig = UBound(attrib, 1)
    colonnes = Array(AT_DELTA, AT_GAMMA, AT_VEGA, AT_THETA, AT_RHO, AT_RESIDUEL, AT_COUVERTURE, AT_FRAIS, AT_PORTAGE)
    ReDim cumul(LIG_TITRES To derLig, CU_DATE To CU_PORTAGE)
    ' le coin haut gauche reste vide expres -> Excel comprend que la 1re col (les dates)
    ' sert d'axe et la 1re lg de noms de series
    For lig = LIG_DEBUT To derLig
        cumul(lig, CU_DATE) = attrib(lig, AT_DATE)
    Next lig
    For c = CU_DATE + 1 To CU_PORTAGE
        colAttrib = colonnes(c - CU_DATE - 1) ' Array() part de 0
        cumul(LIG_TITRES, c) = attrib(LIG_TITRES, colAttrib)
        cumul(LIG_DEBUT, c) = attrib(LIG_DEBUT, colAttrib)
        For lig = LIG_DEBUT + 1 To derLig
            cumul(lig, c) = cumul(lig - 1, c) + attrib(lig, colAttrib)
        Next lig
    Next c
End Sub

' les 5 lg de commentaire, ecrites a partir des chiffres de la simu
Private Function CommentaireSynthese(ByRef attrib As Variant, ByRef cumul() As Variant, _
    ByRef pos As Variant, ByVal ligTotal As Long) As Variant
    Dim lignes(1 To NB_LIG_COMMENTAIRE, 1 To 1) As Variant
    Dim der As Long, nbJours As Long
    Const F_EUR As String = "#,##0"

    der = UBound(cumul, 1) ' derniere lg de cumul = cumul sur toute la periode
    nbJours = der - LIG_TITRES
    lignes(1, 1) = "PnL du book sur " & nbJours & " seances : " & Format(SommeColonne(attrib, AT_VARIATION), F_EUR) & _
        " EUR, strategie " & ParamTexte("P_Strat") & "."
    lignes(2, 1) = "Options : gamma " & Format(cumul(der, CU_DATE + CP_GAMMA), F_EUR) & " EUR, theta " & _
        Format(cumul(der, CU_DATE + CP_THETA), F_EUR) & " EUR, vega " & Format(cumul(der, CU_DATE + CP_VEGA), F_EUR) & _
        " EUR (" & LectureGammaTheta(cumul(der, CU_DATE + CP_GAMMA), cumul(der, CU_DATE + CP_THETA)) & ")."
    lignes(3, 1) = "Delta des options " & Format(cumul(der, CU_DATE + CP_DELTA), F_EUR) & " EUR, couverture " & _
        Format(cumul(der, CU_COUVERTURE), F_EUR) & " EUR : directionnel residuel " & _
        Format(cumul(der, CU_DATE + CP_DELTA) + cumul(der, CU_COUVERTURE), F_EUR) & " EUR."
    lignes(4, 1) = "Couts de transaction " & Format(cumul(der, CU_FRAIS), F_EUR) & " EUR, portage du cash " & _
        Format(cumul(der, CU_PORTAGE), F_EUR) & " EUR, residuel " & Format(cumul(der, CU_DATE + CP_RESIDUEL), F_EUR) & " EUR."
    lignes(5, 1) = "Controle PnL : " & NbJoursEnEcart(attrib) & " jour(s) en ecart. Delta cash residuel du book en fin de periode : " & _
        Format(pos(ligTotal, PO_DELTA_EUR), F_EUR) & " EUR."
    CommentaireSynthese = lignes
End Function

' book vendeur ou acheteur de gamma ? ca se lit sur les signes du gamma et du theta
Private Function LectureGammaTheta(ByVal gammaCum As Double, ByVal thetaCum As Double) As String
    If gammaCum < 0 And thetaCum > 0 Then
        LectureGammaTheta = "book vendeur de gamma : le theta encaisse paie le gamma perdu"
    ElseIf gammaCum > 0 And thetaCum < 0 Then
        LectureGammaTheta = "book acheteur de gamma : le gamma gagne paie le theta"
    Else
        LectureGammaTheta = "gamma et theta de meme signe sur la periode"
    End If
End Function

' nb de jours ou le controle PnL est en ECART
Private Function NbJoursEnEcart(ByRef attrib As Variant) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(attrib, 1)
        If attrib(lig, AT_CONTROLE) = STATUT_ECART Then
            NbJoursEnEcart = NbJoursEnEcart + 1
        End If
    Next lig
End Function
