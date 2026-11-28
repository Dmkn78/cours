Attribute VB_Name = "modBoutons"
Option Explicit

' macros des boutons de la feuille Parametres
' le traitement = un pipeline en 4 etapes, toujours dans le meme ordre
' marche -> blotter -> simu -> rapport
' tout passe par LancerPipeline, le seul endroit ou on attrape les erreurs

Private Enum Etape
    ET_MARCHE = 1
    ET_BLOTTER
    ET_SIMU
    ET_RAPPORT
End Enum

Private m_calculAvant As Long ' mode de calcul d'Excel avant qu'on y touche

' bouton "Importer les donnees"
Public Sub BtnImporterMarche()
    LancerPipeline ET_MARCHE, ET_MARCHE
End Sub

' bouton "Importer le blotter"
Public Sub BtnImporterBlotter()
    LancerPipeline ET_BLOTTER, ET_BLOTTER
End Sub

' bouton "Lancer la simulation"
Public Sub BtnLancerSimu()
    LancerPipeline ET_SIMU, ET_SIMU
End Sub

' bouton "Generer le rapport" -> on relance la simu juste avant
' comme ca le rapport colle toujours aux params affiches
Public Sub BtnGenererRapport()
    LancerPipeline ET_SIMU, ET_RAPPORT
End Sub

' bouton "Tout executer" -> des fichiers source jusqu'au rapport
Public Sub BtnToutExecuter()
    LancerPipeline ET_MARCHE, ET_RAPPORT
End Sub

' deroule les etapes demandees, 1 seul message a la fin avec le bilan de chaque etape
Private Sub LancerPipeline(ByVal premiere As Etape, ByVal derniere As Etape)
    Dim numEtape As Long, enCours As String, bilan As String, debut As Double
    Dim numero As Long, descr As String

    On Error GoTo Erreur
    PrepExcel
    debut = Timer
    For numEtape = premiere To derniere
        enCours = NomEtape(numEtape)
        Application.StatusBar = enCours & "..."
        bilan = bilan & LancerEtape(numEtape) & vbCrLf & vbCrLf
    Next numEtape
    RemiseExcel
    Informer bilan & "Termine en " & Format(Timer - debut, "0.0") & " s. Detail dans la feuille " & shLogs.Name & "."
    Exit Sub

Erreur:
    numero = Err.Number
    descr = Err.Description
    RemiseExcel ' avant le message, sinon l'ecran reste fige derriere
    NoterErreur enCours, numero, descr
End Sub

' lance 1 etape et renvoie son bilan
Private Function LancerEtape(ByVal numEtape As Long) As String
    Select Case numEtape
        Case ET_MARCHE
            LancerEtape = ImporterMarche()
        Case ET_BLOTTER
            LancerEtape = ImporterBlotter()
        Case ET_SIMU
            LancerEtape = LancerSimu()
        Case ET_RAPPORT
            LancerEtape = ExporterRapport()
    End Select
End Function

' nom d'une etape pour la barre d'etat et les logs
Private Function NomEtape(ByVal numEtape As Long) As String
    NomEtape = Choose(numEtape, "Import du marche", "Import du blotter", "Simulation", "Generation du rapport")
End Function

' avant un traitement -> on coupe l'affichage, les evenements et le recalcul auto, ca va + vite
Private Sub PrepExcel()
    m_calculAvant = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

' apres un traitement, erreur ou pas -> on remet Excel comme on l'a trouve
Private Sub RemiseExcel()
    If m_calculAvant <> 0 Then
        Application.Calculation = m_calculAvant
    End If
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub
