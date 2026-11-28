Attribute VB_Name = "modSyntheseCumul"
Option Explicit
Option Private Module

' col de la table du PnL cumule (source du graphique)
' la date, les 6 composantes options (col = CU_DATE + composante), puis les 3 lg du book
Public Const CU_DATE As Long = 1
Public Const CU_COUVERTURE As Long = 8
Public Const CU_FRAIS As Long = 9
Public Const CU_PORTAGE As Long = 10

' PnL cumule par composante -> les 9 lg additives du sujet, jour apres jour
' memes num de lg que attrib (titres en 1, puis 1 lg par seance)
Public Sub CumulerPnL(ByRef attrib As Variant, ByRef cumul() As Variant)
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
