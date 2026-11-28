Attribute VB_Name = "modSyntheseCommentaire"
Option Explicit
Option Private Module

Public Const NB_LIG_COMMENTAIRE As Long = 5 ' le sujet demande 5 lg de commentaire

' les 5 lg de commentaire, ecrites a partir des chiffres de la simu
Public Function CommentaireSynthese(ByRef attrib As Variant, ByRef cumul() As Variant, _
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
