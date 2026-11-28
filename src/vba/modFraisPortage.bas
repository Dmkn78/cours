Attribute VB_Name = "modFraisPortage"
Option Explicit
Option Private Module

' frais d'un ajustement = x bp du montant traite, achat comme vente
Public Function FraisTransac(ByVal montant As Double, ByVal coutBp As Double) As Double
    FraisTransac = Abs(montant) * coutBp / BP_PAR_UNITE
End Function

' interets du cash entre 2 seances au taux de la veille (continu, ACT/365)
' cash > 0 on touche, cash < 0 on paie le financement
Public Function PortageCash(ByVal cashVeille As Double, ByVal tauxVeille As Double, ByVal nbJours As Long) As Double
    PortageCash = cashVeille * (Exp(tauxVeille * nbJours / J_PAR_AN) - 1)
End Function
