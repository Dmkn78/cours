Attribute VB_Name = "modRapport"
Option Explicit

' ============================================================
' modRapport : fabrique Rapport_Book_AAAAMMJJ.xlsx a partir du template
' Le template porte la mise en page, les titres, les formats et le graphique.
' La macro n'y depose que des valeurs (avec leurs formats pour les tableaux recopies),
' dans des zones nommees (R_xxx) :
'   - Attribution, Position, Scenarios, Journal : recopie des onglets de resultats
'   - Synthese et Portefeuilles : agregats calcules ici a partir de ces memes onglets
' Aucune formule, aucun lien vers le classeur de calcul, pas de macro (.xlsx)
' ============================================================

Private Const NB_LIG_COMMENTAIRE As Long = 5        ' le sujet demande un commentaire de 5 lignes

' Colonnes de la table du PnL cumule (source du graphique) : la date, les 6 composantes
' options dans l'ordre de CompPnL (colonne = CU_DATE + composante), puis les 3 lignes du book
Private Const CU_DATE As Long = 1
Private Const CU_COUVERTURE As Long = 8
Private Const CU_FRAIS As Long = 9
Private Const CU_PORTAGE As Long = 10

' Colonnes du comparatif des portefeuilles : 5 colonnes d'activite, puis les 7 composantes de
' PnL (PF_PNL + composante), puis les 5 grecques en EUR (PF_GRECQUES + composante)
Private Const PF_PNL As Long = 5
Private Const PF_GRECQUES As Long = 12

' Etape 4 du pipeline (la simu vient d'etre relancee juste avant) : cree le rapport
' Renvoie le chemin du rapport cree
Public Function ExporterRapport() As String
    Dim wbRapport As Workbook, cheminTemplate As String, cheminRapport As String
    Dim attrib As Variant, trades As Variant, pos As Variant, pf() As String, nbPf As Long
    Dim numero As Long, descr As String

    Exiger DerLigne(shAttrib, AT_DATE) >= LIG_DEBUT, ERR_DONNEES, "Pas de resultats a exporter : lancer la simulation d'abord."
    attrib = TableFeuille(shAttrib)
    trades = TableFeuille(shTrades)
    pos = TableFeuille(shPosition)
    nbPf = ListeDistincte(trades, TR_PF, pf)
    Exiger UBound(attrib, 2) = ColAttribPf(nbPf, CP_OPTIONS), ERR_DONNEES, _
        "Les resultats ne correspondent plus a l'onglet " & shTrades.Name & " : relancer la simulation."

    cheminTemplate = CheminFichierParam("P_FichierTemplate")
    cheminRapport = DossierRapport() & Application.PathSeparator & "Rapport_Book_" & _
        Format(attrib(UBound(attrib, 1), AT_DATE), "yyyymmdd") & ".xlsx"
    Exiger Not ClasseurOuvert(NomFichier(cheminRapport)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(cheminRapport) & " (deja ouvert dans Excel)."

    Set wbRapport = Workbooks.Add(Template:=cheminTemplate)
    On Error GoTo AbandonRapport            ' si ca casse en route on ne laisse pas un rapport a moitie rempli
    CopierVersRapport shAttrib, ZoneRapport(wbRapport, "R_Attribution")
    CopierVersRapport shPosition, ZoneRapport(wbRapport, "R_Position")
    CopierVersRapport shScenarios, ZoneRapport(wbRapport, "R_Scenarios")
    CopierVersRapport shJournal, ZoneRapport(wbRapport, "R_Journal")
    EcrirePortefeuilles ZoneRapport(wbRapport, "R_Portefeuilles"), attrib, trades, pos, pf, nbPf
    EcrireSynthese wbRapport, attrib, pos, pf, nbPf

    Application.DisplayAlerts = False       ' un rapport du meme jour est remplace sans question
    wbRapport.SaveAs Filename:=cheminRapport, FileFormat:=xlOpenXMLWorkbook
    wbRapport.Close SaveChanges:=False
    Application.DisplayAlerts = True
    NoterLog NIV_INFO, "ExporterRapport", "Rapport cree : " & cheminRapport
    ExporterRapport = "Rapport : " & cheminRapport
    Exit Function

AbandonRapport:
    numero = Err.Number
    descr = Err.Description
    wbRapport.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr          ' on relance pour le gestionnaire du bouton
End Function

' Tout le tableau d'une feuille de resultats (titres compris), en 1 seule lecture
Private Function TableFeuille(ByVal ws As Worksheet) As Variant
    TableFeuille = ws.Range(ws.Cells(LIG_TITRES, 1), ws.Cells(DerLigne(ws, 1), DerColonne(ws, LIG_TITRES))).Value
End Function

' Zone nommee du template : c'est la que la macro ecrit, peu importe le nom ou la place de l'onglet
Private Function ZoneRapport(ByVal wb As Workbook, ByVal nomZone As String) As Range
    Dim n As Name
    For Each n In wb.Names
        If n.Name = nomZone Then
            Set ZoneRapport = n.RefersToRange
            Exit Function
        End If
    Next n
    Err.Raise ERR_FICHIER, "VBQ", "Zone nommee '" & nomZone & "' absente du template de rapport."
End Function

' Recopie un onglet de resultats dans le rapport : valeurs, formats et largeurs de colonnes
' (collage special, comme a la main, donc ni formule ni lien)
Private Sub CopierVersRapport(ByVal feuille As Worksheet, ByVal ancre As Range)
    feuille.UsedRange.Copy
    ancre.PasteSpecial Paste:=xlPasteValues
    ancre.PasteSpecial Paste:=xlPasteFormats
    ancre.PasteSpecial Paste:=xlPasteColumnWidths
    Application.CutCopyMode = False
End Sub

' Onglet Portefeuilles : 1 lig par client pour comparer ce que chaque profil laisse au desk
' 5 colonnes d'activite, 7 colonnes de PnL options par composante, 5 colonnes de grecques finales
Private Sub EcrirePortefeuilles(ByVal ancre As Range, ByRef attrib As Variant, ByRef trades As Variant, _
    ByRef pos As Variant, ByRef pf() As String, ByVal nbPf As Long)
    Dim comparatif() As Variant, p As Long, c As Long, lig As Long

    ReDim comparatif(1 To nbPf, 1 To PF_GRECQUES + CP_RHO)
    For p = 1 To nbPf
        comparatif(p, 1) = pf(p)
        ActivitePf comparatif, p, trades, attrib(LIG_DEBUT, AT_DATE), attrib(UBound(attrib, 1), AT_DATE)
        ' PnL options cumule par composante
        For c = CP_DELTA To CP_OPTIONS
            comparatif(p, PF_PNL + c) = SommeColonne(attrib, ColAttribPf(p, c))
        Next c
        ' Grecques EUR en fin de periode = ligne de sous-total du portefeuille dans Position_Finale
        ' (0 partout si le client n'a plus rien en stock)
        lig = LigSousTotalPf(pos, pf(p))
        For c = CP_DELTA To CP_RHO
            If lig > 0 Then
                comparatif(p, PF_GRECQUES + c) = pos(lig, PO_DELTA_EUR + c - 1)
            Else
                comparatif(p, PF_GRECQUES + c) = 0
            End If
        Next c
    Next p
    ancre.Resize(nbPf, UBound(comparatif, 2)).Value = comparatif
End Sub

' Activite d'un client sur la periode simulee : nb d'ouvertures et de debouclages,
' moneyness moyenne a l'ouverture, primes nettes encaissees (+) ou payees (-) par le desk
Private Sub ActivitePf(ByRef comparatif() As Variant, ByVal p As Long, ByRef trades As Variant, _
    ByVal dateDeb As Date, ByVal dateFin As Date)
    Dim t As Long, nbOuv As Long, nbDeb As Long, moneyness As Double, primes As Double

    For t = LIG_DEBUT To UBound(trades, 1)
        If trades(t, TR_PF) = comparatif(p, 1) And trades(t, TR_DATE) >= dateDeb And trades(t, TR_DATE) <= dateFin Then
            primes = primes - trades(t, TR_QTE) * trades(t, TR_PRIX_EXEC)
            If trades(t, TR_NATURE) = NATURE_OUVERTURE Then
                nbOuv = nbOuv + 1
                moneyness = moneyness + trades(t, TR_MONEYNESS)
            Else
                nbDeb = nbDeb + 1
            End If
        End If
    Next t
    comparatif(p, 2) = nbOuv
    comparatif(p, 3) = nbDeb
    If nbOuv > 0 Then
        comparatif(p, 4) = moneyness / nbOuv
    End If
    comparatif(p, 5) = primes
End Sub

' Ligne du sous-total d'un portefeuille dans Position_Finale (celle sans sous-jacent), 0 si absente
Private Function LigSousTotalPf(ByRef pos As Variant, ByVal nomPf As String) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(pos, 1)
        If CStr(pos(lig, PO_ID)) = LIB_SOUS_TOTAL And CStr(pos(lig, PO_PF)) = nomPf And Len(CStr(pos(lig, PO_SSJ))) = 0 Then
            LigSousTotalPf = lig
            Exit Function
        End If
    Next lig
End Function

' Ligne TOTAL BOOK de Position_Finale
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

' Onglet Synthese : parametres, PnL total et par portefeuille, grecques du book final,
' PnL cumule par composante (table + graphique empile) et commentaire
Private Sub EcrireSynthese(ByVal wbRapport As Workbook, ByRef attrib As Variant, ByRef pos As Variant, _
    ByRef pf() As String, ByVal nbPf As Long)
    Dim bloc() As Variant, cumul() As Variant, zone As Range
    Dim p As Long, c As Long, nbJours As Long, ligTotal As Long

    ' Parametres de la simu (les dates sont celles vraiment simulees)
    nbJours = UBound(attrib, 1) - LIG_TITRES
    ReDim bloc(1 To 5, 1 To 1)
    bloc(1, 1) = attrib(LIG_DEBUT, AT_DATE)
    bloc(2, 1) = attrib(UBound(attrib, 1), AT_DATE)
    bloc(3, 1) = ParamTexte("P_Strat")
    bloc(4, 1) = ParamNombre("P_CoutTransac")
    bloc(5, 1) = LireParam("P_SeuilDeltaCash")
    ZoneRapport(wbRapport, "R_Param").Resize(5, 1).Value = bloc

    ' PnL de la periode : le book, puis les options de chaque portefeuille
    ReDim bloc(1 To nbPf + 1, 1 To 2)
    bloc(1, 1) = "Book total (options + couverture + couts + portage)"
    bloc(1, 2) = SommeColonne(attrib, AT_VARIATION)
    For p = 1 To nbPf
        bloc(p + 1, 1) = pf(p) & " (options)"
        bloc(p + 1, 2) = SommeColonne(attrib, ColAttribPf(p, CP_OPTIONS))
    Next p
    ZoneRapport(wbRapport, "R_PnL").Resize(nbPf + 1, 2).Value = bloc

    ' Grecques du book final = ligne TOTAL BOOK de Position_Finale
    ligTotal = LigTotalBook(pos)
    ReDim bloc(1 To CP_RHO, 1 To 1)
    For c = CP_DELTA To CP_RHO
        bloc(c, 1) = pos(ligTotal, PO_DELTA_EUR + c - 1)
    Next c
    ZoneRapport(wbRapport, "R_Grecques").Resize(CP_RHO, 1).Value = bloc

    ' PnL cumule : la table est ecrite puis le graphique du template pointe dessus
    CumulerPnL attrib, cumul
    Set zone = ZoneRapport(wbRapport, "R_Cumul").Resize(nbJours + 1, CU_PORTAGE)
    zone.Value = cumul
    zone.Worksheet.ChartObjects(1).Chart.SetSourceData Source:=zone, PlotBy:=xlColumns

    ZoneRapport(wbRapport, "R_Commentaire").Resize(NB_LIG_COMMENTAIRE, 1).Value = CommentaireSynthese(attrib, cumul, nbJours, pos, ligTotal)
End Sub

' PnL cumule par composante : les 9 lignes additives du sujet, jour apres jour
' (memes num de ligne que attrib : titres en 1, 1 lig par seance ensuite)
Private Sub CumulerPnL(ByRef attrib As Variant, ByRef cumul() As Variant)
    Dim colonnes As Variant, colAttrib As Long, c As Long, lig As Long, derLig As Long

    derLig = UBound(attrib, 1)
    colonnes = Array(AT_DELTA, AT_GAMMA, AT_VEGA, AT_THETA, AT_RHO, AT_RESIDUEL, AT_COUVERTURE, AT_FRAIS, AT_PORTAGE)
    ReDim cumul(LIG_TITRES To derLig, CU_DATE To CU_PORTAGE)
    ' Le coin haut-gauche reste vide expres : Excel comprend alors que la 1re colonne (les dates)
    ' sert d'axe et la 1re ligne de noms de series quand on donne la plage au graphique
    For lig = LIG_DEBUT To derLig
        cumul(lig, CU_DATE) = attrib(lig, AT_DATE)
    Next lig
    For c = CU_DATE + 1 To CU_PORTAGE
        colAttrib = colonnes(c - CU_DATE - 1)           ' Array() commence a l'indice 0
        cumul(LIG_TITRES, c) = attrib(LIG_TITRES, colAttrib)
        cumul(LIG_DEBUT, c) = attrib(LIG_DEBUT, colAttrib)
        For lig = LIG_DEBUT + 1 To derLig
            cumul(lig, c) = cumul(lig - 1, c) + attrib(lig, colAttrib)
        Next lig
    Next c
End Sub

' Les 5 lignes de commentaire de la Synthese, redigees a partir des chiffres du run
Private Function CommentaireSynthese(ByRef attrib As Variant, ByRef cumul() As Variant, ByVal nbJours As Long, _
    ByRef pos As Variant, ByVal ligTotal As Long) As Variant
    Dim lignes(1 To NB_LIG_COMMENTAIRE, 1 To 1) As Variant
    Dim gammaCum As Double, thetaCum As Double, lecture As String, nbEcarts As Long, lig As Long, der As Long
    Const F_EUR As String = "#,##0"

    der = nbJours + 1                       ' derniere ligne de cumul = cumul sur toute la periode
    gammaCum = cumul(der, CU_DATE + CP_GAMMA)
    thetaCum = cumul(der, CU_DATE + CP_THETA)
    If gammaCum < 0 And thetaCum > 0 Then
        lecture = "book vendeur de gamma : le theta encaisse paie le gamma perdu"
    ElseIf gammaCum > 0 And thetaCum < 0 Then
        lecture = "book acheteur de gamma : le gamma gagne paie le theta"
    Else
        lecture = "gamma et theta de meme signe sur la periode"
    End If
    For lig = LIG_DEBUT To UBound(attrib, 1)
        If attrib(lig, AT_CONTROLE) = STATUT_ECART Then
            nbEcarts = nbEcarts + 1
        End If
    Next lig

    lignes(1, 1) = "PnL du book sur " & nbJours & " seances : " & Format(SommeColonne(attrib, AT_VARIATION), F_EUR) & _
        " EUR, strategie " & ParamTexte("P_Strat") & "."
    lignes(2, 1) = "Options : gamma " & Format(gammaCum, F_EUR) & " EUR, theta " & Format(thetaCum, F_EUR) & _
        " EUR, vega " & Format(cumul(der, CU_DATE + CP_VEGA), F_EUR) & " EUR (" & lecture & ")."
    lignes(3, 1) = "Delta des options " & Format(cumul(der, CU_DATE + CP_DELTA), F_EUR) & " EUR, couverture " & _
        Format(cumul(der, CU_COUVERTURE), F_EUR) & " EUR : directionnel residuel " & _
        Format(cumul(der, CU_DATE + CP_DELTA) + cumul(der, CU_COUVERTURE), F_EUR) & " EUR."
    lignes(4, 1) = "Couts de transaction " & Format(cumul(der, CU_FRAIS), F_EUR) & " EUR, portage du cash " & _
        Format(cumul(der, CU_PORTAGE), F_EUR) & " EUR, residuel " & Format(cumul(der, CU_DATE + CP_RESIDUEL), F_EUR) & " EUR."
    lignes(5, 1) = "Controle PnL : " & nbEcarts & " jour(s) en ecart. Delta cash residuel du book en fin de periode : " & _
        Format(pos(ligTotal, PO_DELTA_EUR), F_EUR) & " EUR."
    CommentaireSynthese = lignes
End Function
