Attribute VB_Name = "modSorties"
Option Explicit

' on vide les feuilles de resultats avant une simu
Public Sub ViderResultats()
    ViderFeuille shJournal ' modFormat
    ViderFeuille shAttrib
    ViderFeuille shPosition
    ViderFeuille shScenarios
End Sub
