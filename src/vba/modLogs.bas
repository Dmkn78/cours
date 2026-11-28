Attribute VB_Name = "modLogs"
Option Explicit

' ============================================================
' modLogs : la feuille Logs + les messages a l'utilisateur
' 1 ligne par evenement : Date/heure | Niveau | Origine | Message
' On garde l'historique des lancements (vider la feuille a la main si besoin)
' ============================================================

Public Const NIV_INFO As String = "INFO"
Public Const NIV_ALERTE As String = "ALERTE"
Public Const NIV_ERREUR As String = "ERREUR"

Private Const TITRE_MSG As String = "Book d'options - VBQ"
Private Const LG_DATE As Long = 1
Private Const LG_NIVEAU As Long = 2
Private Const LG_ORIGINE As Long = 3
Private Const LG_MESSAGE As Long = 4

' Ajoute une ligne dans la feuille Logs (recree l'en-tete si la feuille a ete videe)
Public Sub NoterLog(ByVal niveau As String, ByVal origine As String, ByVal message As String)
    Dim lig As Long
    With shLogs
        If IsEmpty(.Cells(LIG_TITRES, LG_DATE).Value) Then
            .Cells(LIG_TITRES, LG_DATE).Resize(1, LG_MESSAGE).Value = Array("Date_heure", "Niveau", "Origine", "Message")
            EnteteTableau .Cells(LIG_TITRES, LG_DATE).Resize(1, LG_MESSAGE)
            .Columns(LG_DATE).NumberFormat = "dd/mm/yyyy hh:mm:ss"
            .Columns(LG_DATE).ColumnWidth = 19
            .Columns(LG_NIVEAU).ColumnWidth = 9
            .Columns(LG_ORIGINE).ColumnWidth = 22
            .Columns(LG_MESSAGE).ColumnWidth = 110
        End If
        lig = DerLigne(shLogs, LG_DATE) + 1
        .Cells(lig, LG_DATE).Resize(1, LG_MESSAGE).Value = Array(Now, niveau, origine, message)
        If niveau = NIV_ERREUR Then
            .Cells(lig, LG_NIVEAU).Font.ColorIndex = 3     ' les erreurs ressortent en rouge
        End If
    End With
End Sub

' Message d'info a l'ecran
Public Sub Informer(ByVal message As String)
    MsgBox message, vbInformation, TITRE_MSG
End Sub

' Appelee par le gestionnaire d'erreur des boutons : on trace puis on previent l'utilisateur
' Nos erreurs (Exiger) ont un message deja clair, les autres sont des pb VBA non prevus
Public Sub NoterErreur(ByVal origine As String, ByVal numero As Long, ByVal description As String)
    Dim message As String
    Select Case numero
        Case ERR_PARAM
            message = "Parametre a corriger : " & description
        Case ERR_FICHIER
            message = "Probleme de fichier : " & description
        Case ERR_DONNEES
            message = "Probleme de donnees : " & description
        Case Else
            message = "Erreur non prevue (no " & numero & ") : " & description
    End Select
    NoterLog NIV_ERREUR, origine, message
    MsgBox message & vbCrLf & vbCrLf & "Traitement arrete pendant : " & origine & "." & vbCrLf & _
        "Le detail est dans la feuille Logs.", vbExclamation, TITRE_MSG
End Sub
