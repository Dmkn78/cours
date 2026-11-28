Attribute VB_Name = "modMessages"
Option Explicit
Option Private Module

Private Const TITRE_MSG As String = "Book d'options - VBQ"

' message d'info a l'ecran
Public Sub Informer(ByVal message As String)
    MsgBox message, vbInformation, TITRE_MSG
End Sub

' appele quand un bouton attrape une erreur -> log + message
Public Sub NoterErreur(ByVal origine As String, ByVal numero As Long, ByVal description As String)
    Dim message As String

    message = MessageErreur(numero, description)
    NoterLog NIV_ERREUR, origine, message
    MsgBox message & vbCrLf & vbCrLf & "Traitement arrete pendant : " & origine & "." & vbCrLf & _
        "Le detail est dans la feuille Logs.", vbExclamation, TITRE_MSG
End Sub

' nos erreurs ont deja un message clair, le reste = pb VBA pas prevu
Private Function MessageErreur(ByVal numero As Long, ByVal description As String) As String
    Select Case numero
        Case ERR_PARAM
            MessageErreur = "Parametre a corriger : " & description
        Case ERR_FICHIER
            MessageErreur = "Probleme de fichier : " & description
        Case ERR_DONNEES
            MessageErreur = "Probleme de donnees : " & description
        Case Else
            MessageErreur = "Erreur non prevue (no " & numero & ") : " & description
    End Select
End Function
