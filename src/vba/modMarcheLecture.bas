Attribute VB_Name = "modMarcheLecture"
Option Explicit
Option Private Module

' onglets et titres du fichier fourni (pas nos onglets a nous)
Public Const ONGLET_SPOTS As String = "Spots"
Public Const ONGLET_VOLS As String = "Vols"
Public Const ONGLET_TAUX As String = "Taux"
Public Const TITRE_TAUX_EUR As String = "EUR"
Public Const COL_DATE_SOURCE As Long = 1

' ouvre le fichier, charge les 3 onglets en memoire, referme
Public Sub LireFichierMarche(ByRef spots As Variant, ByRef vols As Variant, ByRef taux As Variant)
    Dim wbSource As Workbook, chemin As String
    Dim numero As Long, descr As String

    chemin = CheminFichierParam("P_FichierMarche")
    Exiger Not ClasseurOuvert(NomFichier(chemin)), ERR_FICHIER, _
        "Fermer d'abord " & NomFichier(chemin) & " (deja ouvert dans Excel)."
    Set wbSource = Workbooks.Open(Filename:=chemin, UpdateLinks:=0, ReadOnly:=True)
    On Error GoTo FermerSource ' quoi qu'il arrive on referme le fichier
    spots = TableOnglet(wbSource, ONGLET_SPOTS)
    vols = TableOnglet(wbSource, ONGLET_VOLS)
    taux = TableOnglet(wbSource, ONGLET_TAUX)
    wbSource.Close SaveChanges:=False
    Exit Sub

FermerSource:
    numero = Err.Number
    descr = Err.Description
    wbSource.Close SaveChanges:=False
    Err.Raise numero, "VBQ", descr ' on relance pour le bouton
End Sub

' dimensionne la table Marche + lg de titres. les tickers viennent de l'en-tete de Spots
Public Sub TitresMarche(ByRef spots As Variant, ByVal nbSsj As Long, ByRef marche() As Variant)
    Dim k As Long, ticker As String

    ReDim marche(1 To UBound(spots, 1), 1 To ColRemarque(nbSsj))
    marche(LIG_TITRES, MA_DATE) = "Date"
    marche(LIG_TITRES, MA_TAUX) = "Taux"
    marche(LIG_TITRES, ColRemarque(nbSsj)) = "Remarque"
    For k = 1 To nbSsj
        ticker = CStr(spots(LIG_TITRES, k + 1))
        marche(LIG_TITRES, ColSpot(k)) = PREFIXE_SPOT & ticker
        marche(LIG_TITRES, ColVol(k, nbSsj)) = PREFIXE_VOL & ticker
    Next k
End Sub
