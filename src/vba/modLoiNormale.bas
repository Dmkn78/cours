Attribute VB_Name = "modLoiNormale"
Option Explicit
Option Private Module

Private Const PI As Double = 3.14159265358979

' N(x), cumul de la loi normale -> fonction native d'Excel
Public Function LoiN(ByVal x As Double) As Double
    LoiN = Application.WorksheetFunction.NormSDist(x)
End Function

' n(x), densite de la loi normale
Public Function DensiteN(ByVal x As Double) As Double
    DensiteN = Exp(-x * x / 2) / Sqr(2 * PI)
End Function
