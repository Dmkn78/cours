Attribute VB_Name = "modConventions"
Option Explicit
Option Private Module

' conventions du sujet
Public Const J_PAR_AN As Double = 365 ' ACT/365
Public Const BP_PAR_UNITE As Double = 10000 ' frais saisis en bp
Public Const PTS_PAR_UNITE As Double = 100 ' vol et taux, decimal -> points

' indice 0 des tableaux par pf ou par ssj = tout le book
Public Const BOOK_TOTAL As Long = 0

' partout pareil -> titres en lg 1, donnees a partir de la lg 2
Public Const LIG_TITRES As Long = 1
Public Const LIG_DEBUT As Long = 2
