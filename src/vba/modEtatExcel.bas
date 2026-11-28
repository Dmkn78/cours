Attribute VB_Name = "modEtatExcel"
Option Explicit
Option Private Module

Private m_calculAvant As Long ' mode de calcul d'Excel avant qu'on y touche

' avant un traitement -> on coupe l'affichage, les evenements et le recalcul auto, ca va + vite
Public Sub PrepExcel()
    m_calculAvant = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

' apres un traitement, erreur ou pas -> on remet Excel comme on l'a trouve
Public Sub RemiseExcel()
    If m_calculAvant <> 0 Then
        Application.Calculation = m_calculAvant
    End If
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    Application.ScreenUpdating = True
End Sub
