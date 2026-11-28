Attribute VB_Name = "modLogs"
Option Explicit
Option Private Module

Public Const NIV_INFO As String = "INFO"
Public Const NIV_ALERTE As String = "ALERTE"
Public Const NIV_ERREUR As String = "ERREUR"

Private Const LG_DATE As Long = 1
Private Const LG_NIVEAU As Long = 2
Private Const LG_ORIGINE As Long = 3
Private Const LG_MESSAGE As Long = 4

' ajoute 1 lg dans la feuille Logs
Public Sub NoterLog(ByVal niveau As String, ByVal origine As String, ByVal message As String)
    Dim lig As Long

    If IsEmpty(shLogs.Cells(LIG_TITRES, LG_DATE).Value) Then
        EnteteLogs ' feuille videe a la main -> on remet les titres
    End If
    lig = DerLigne(shLogs, LG_DATE) + 1
    shLogs.Cells(lig, LG_DATE).Resize(1, LG_MESSAGE).Value = Array(Now, niveau, origine, message)
    If niveau = NIV_ERREUR Then
        shLogs.Cells(lig, LG_NIVEAU).Font.ColorIndex = 3 ' erreur en rouge
    End If
End Sub

' titres + largeurs de la feuille Logs
Private Sub EnteteLogs()
    With shLogs
        .Cells(LIG_TITRES, LG_DATE).Resize(1, LG_MESSAGE).Value = Array("Date_heure", "Niveau", "Origine", "Message")
        EnteteTableau .Cells(LIG_TITRES, LG_DATE).Resize(1, LG_MESSAGE)
        .Columns(LG_DATE).NumberFormat = "dd/mm/yyyy hh:mm:ss"
        .Columns(LG_DATE).ColumnWidth = 19
        .Columns(LG_NIVEAU).ColumnWidth = 9
        .Columns(LG_ORIGINE).ColumnWidth = 22
        .Columns(LG_MESSAGE).ColumnWidth = 110
    End With
End Sub
