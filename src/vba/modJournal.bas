Attribute VB_Name = "modJournal"
Option Explicit
Option Private Module

' ajoute un evenement au journal, seulement dans la periode affichee
Public Sub NoterJournal(ByVal jour As Date, ByVal evt As String, ByVal id As String, ByVal pf As String, _
    ByVal ssj As String, ByVal qte As Double, ByVal prix As Double, ByVal montantCash As Double, ByVal frais As Double)
    If jour < JourSeance(g_ligAffichage) Then
        Exit Sub
    End If
    g_nbJournal = g_nbJournal + 1
    g_journal(g_nbJournal, JO_DATE) = jour
    g_journal(g_nbJournal, JO_EVT) = evt
    g_journal(g_nbJournal, JO_ID) = id
    g_journal(g_nbJournal, JO_PF) = pf
    g_journal(g_nbJournal, JO_SSJ) = ssj
    g_journal(g_nbJournal, JO_QTE) = qte
    g_journal(g_nbJournal, JO_PRIX) = prix
    g_journal(g_nbJournal, JO_CASH) = montantCash
    g_journal(g_nbJournal, JO_FRAIS) = frais
End Sub
