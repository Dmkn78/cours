Attribute VB_Name = "modBoutons"
Option Explicit

' bouton "Importer le marche"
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
