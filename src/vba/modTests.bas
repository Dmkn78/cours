Attribute VB_Name = "modTests"
Option Explicit

Private m_nbEchecs As Long

' lance tous les tests et donne le verdict -> a lancer a la main (Alt+F8 puis LancerTests)
' on teste les briques pures = le pricer + les regles du desk. rien depend des fichiers de donnees
Public Sub LancerTests()
    m_nbEchecs = 0
    TestPrix ' modTestsBS
    TestGrecques ' modTestsBS
    TestBande ' modTestsRegles
    TestFinSemaine ' modTestsRegles
    TestFraisEtPortage ' modTestsRegles
    If m_nbEchecs = 0 Then
        NoterLog NIV_INFO, "LancerTests", "Tous les tests passent." ' modLogs
        Informer "Tests OK (pricer + regles de couverture)." ' modMessages
    Else
        Informer m_nbEchecs & " test(s) en echec : detail dans la feuille " & shLogs.Name & "."
    End If
End Sub

' compare obtenu et attendu -> un ecart part dans les Logs
Public Sub Verif(ByVal nomTest As String, ByVal obtenu As Double, ByVal attendu As Double)
    Const TOLERANCE As Double = 0.0001 ' les valeurs attendues sont donnees a 4 decimales
    If Abs(obtenu - attendu) > TOLERANCE Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : obtenu " & obtenu & ", attendu " & attendu & "." ' modLogs
    End If
End Sub

' pareil pour un oui / non
Public Sub VerifVrai(ByVal nomTest As String, ByVal condition As Boolean)
    If Not condition Then
        m_nbEchecs = m_nbEchecs + 1
        NoterLog NIV_ERREUR, "LancerTests", nomTest & " : faux alors qu'on attend vrai." ' modLogs
    End If
End Sub
