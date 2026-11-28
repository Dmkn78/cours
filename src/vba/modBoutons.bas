Attribute VB_Name = "modBoutons"
Option Explicit

' ============================================================
' modBoutons : les macros des boutons de la feuille Parametres
' Le traitement est un pipeline en 4 etapes, toujours dans le meme ordre :
'   marche -> blotter -> simu -> rapport
' Chaque bouton lance un morceau du pipeline. Tout passe par LancerPipeline, qui est le
' SEUL endroit ou les erreurs sont attrapees : log + message + remise en etat d'Excel
' ============================================================

Private Enum Etape
    ET_MARCHE = 1
    ET_BLOTTER
    ET_SIMU
    ET_RAPPORT
End Enum

' Bouton "Importer les donnees"
Public Sub BtnImporterMarche()
    LancerPipeline ET_MARCHE, ET_MARCHE
End Sub

' Bouton "Importer le blotter"
Public Sub BtnImporterBlotter()
    LancerPipeline ET_BLOTTER, ET_BLOTTER
End Sub

' Bouton "Lancer la simulation"
Public Sub BtnLancerSimu()
    LancerPipeline ET_SIMU, ET_SIMU
End Sub

' Bouton "Generer le rapport" : on relance la simu juste avant, comme ca le rapport colle
' toujours aux parametres affiches (pas de vieux resultats exportes par erreur)
Public Sub BtnGenererRapport()
    LancerPipeline ET_SIMU, ET_RAPPORT
End Sub

' Bouton "Tout executer" : des fichiers source jusqu'au rapport
Public Sub BtnToutExecuter()
    LancerPipeline ET_MARCHE, ET_RAPPORT
End Sub

' Deroule les etapes demandees et affiche 1 seul message a la fin (le bilan de chaque etape)
Private Sub LancerPipeline(ByVal premiere As Etape, ByVal derniere As Etape)
    Dim numEtape As Long, enCours As String, bilan As String, debut As Double
    Dim numero As Long, descr As String

    On Error GoTo Erreur
    PrepExcel
    debut = Timer
    For numEtape = premiere To derniere
        enCours = NomEtape(numEtape)
        Application.StatusBar = enCours & "..."
        Select Case numEtape
            Case ET_MARCHE
                bilan = bilan & ImporterMarche() & vbCrLf & vbCrLf
            Case ET_BLOTTER
                bilan = bilan & ImporterBlotter() & vbCrLf & vbCrLf
            Case ET_SIMU
                bilan = bilan & LancerSimu() & vbCrLf & vbCrLf
            Case ET_RAPPORT
                bilan = bilan & ExporterRapport() & vbCrLf & vbCrLf
        End Select
    Next numEtape
    RemiseExcel
    Informer bilan & "Termine en " & Format(Timer - debut, "0.0") & " s. Detail dans la feuille " & shLogs.Name & "."
    Exit Sub

Erreur:
    numero = Err.Number
    descr = Err.Description
    RemiseExcel                 ' avant le message, sinon l'ecran reste fige derriere
    NoterErreur enCours, numero, descr
End Sub

' Nom d'une etape pour la barre d'etat et les logs
Private Function NomEtape(ByVal numEtape As Long) As String
    NomEtape = Choose(numEtape, "Import du marche", "Import du blotter", "Simulation", "Generation du rapport")
End Function
