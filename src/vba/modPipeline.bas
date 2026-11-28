Attribute VB_Name = "modPipeline"
Option Explicit

' les 4 etapes du traitement toujours dans cet ordre
Private Const ET_MARCHE As Long = 1
Private Const ET_BLOTTER As Long = 2
Private Const ET_SIMU As Long = 3
Private Const ET_RAPPORT As Long = 4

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

' deroule les etapes demandees dans l'ordre marche -> blotter -> simu -> rapport
' 1 seul message a la fin avec le bilan de chaque etape
' c'est le seul endroit ou on attrape les erreurs
Private Sub LancerPipeline(ByVal premiere As Long, ByVal derniere As Long)
    Dim numEtape As Long, enCours As String, bilan As String, debut As Double
    Dim numero As Long, descr As String

    On Error GoTo Erreur
    PrepExcel ' modExcel
    debut = Timer
    For numEtape = premiere To derniere
        enCours = NomEtape(numEtape)
        Application.StatusBar = enCours & "..."
        bilan = bilan & LancerEtape(numEtape) & vbCrLf & vbCrLf
    Next numEtape
    RemiseExcel ' modExcel
    Informer bilan & "Termine en " & Format(Timer - debut, "0.0") & " s. Detail dans la feuille " & shLogs.Name & "." ' modMessages
    Exit Sub

Erreur:
    numero = Err.Number
    descr = Err.Description
    RemiseExcel ' avant le message sinon l'ecran reste fige derriere
    NoterErreur enCours, numero, descr ' modMessages
End Sub

' lance 1 etape et renvoie son bilan
Private Function LancerEtape(ByVal numEtape As Long) As String
    Select Case numEtape
        Case ET_MARCHE
            LancerEtape = ImporterMarche() ' modMarcheImport
        Case ET_BLOTTER
            LancerEtape = ImporterBlotter() ' modBlotterImport
        Case ET_SIMU
            LancerEtape = LancerSimu() ' modMoteur
        Case ET_RAPPORT
            LancerEtape = ExporterRapport() ' modRapport
    End Select
End Function

' nom d'une etape pour la barre d'etat et les logs
Private Function NomEtape(ByVal numEtape As Long) As String
    NomEtape = Choose(numEtape, "Import du marche", "Import du blotter", "Simulation", "Generation du rapport")
End Function
