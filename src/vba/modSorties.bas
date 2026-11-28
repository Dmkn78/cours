Attribute VB_Name = "modSorties"
Option Explicit
Option Private Module

' on vide les feuilles de resultats avant une simu
Public Sub ViderResultats()
    ViderFeuille shJournal
    ViderFeuille shAttrib
    ViderFeuille shPosition
    ViderFeuille shScenarios
End Sub
