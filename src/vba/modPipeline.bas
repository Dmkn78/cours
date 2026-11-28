Attribute VB_Name = "modPipeline"
Option Explicit
Option Private Module

' les 4 etapes du traitement, toujours dans cet ordre
Public Enum Etape
    ET_MARCHE = 1
    ET_BLOTTER
    ET_SIMU
    ET_RAPPORT
End Enum

' deroule les etapes demandees dans l'ordre marche -> blotter -> simu -> rapport
' 1 seul message a la fin avec le bilan de chaque etape, et le seul endroit ou on attrape les erreurs
Public Sub LancerPipeline(ByVal premiere As Etape, ByVal derniere As Etape)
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
