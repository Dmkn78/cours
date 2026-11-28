Attribute VB_Name = "modMoteurPeriode"
Option Explicit

' fenetre de calcul -> lg de depart + 1re lg affichee + derniere lg
Public Sub CalerPeriode()
    Dim lig As Long, derLig As Long, depart As Date

    depart = PremierJourUtile()
    derLig = UBound(g_marche, 1)
    g_ligDepart = 0
    g_ligAffichage = 0
    g_ligFin = 0
    For lig = LIG_DEBUT To derLig
        If g_ligDepart = 0 And JourSeance(lig) >= depart Then ' modSeance
            g_ligDepart = lig
        End If
        If g_ligAffichage = 0 And JourSeance(lig) >= g_dateDebut Then
            g_ligAffichage = lig
        End If
        If JourSeance(lig) <= g_dateFin Then
            g_ligFin = lig
        End If
    Next lig
    Exiger g_ligAffichage > 0 And g_ligFin >= g_ligAffichage, ERR_PARAM, _
        "Aucune seance de marche entre le " & Format(g_dateDebut, "dd/mm/yyyy") & " et le " & Format(g_dateFin, "dd/mm/yyyy") & "."
    If g_dateFin > JourSeance(derLig) Then
        NoterLog NIV_ALERTE, "CalerPeriode", "Date de fin apres la derniere seance de marche : simulation arretee au " & _
            Format(JourSeance(derLig), "dd/mm/yyyy") & "." ' modLogs
    End If
    VerifTradesEnSeance
End Sub

' on part de la date de debut ou du 1er trade s'il est plus vieux
' le book a une histoire -> stock + cash + hedge doivent deja etre justes au debut
Private Function PremierJourUtile() As Date
    Dim t As Long, depart As Date

    depart = g_dateDebut
    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) < depart Then
            depart = g_trades(t, TR_DATE)
        End If
    Next t
    PremierJourUtile = depart
End Function

' un trade de la periode doit tomber un jour cote sinon on peut pas le passer
Private Sub VerifTradesEnSeance()
    Dim t As Long

    For t = LIG_DEBUT To g_derTrade
        If g_trades(t, TR_DATE) <= JourSeance(g_ligFin) Then ' modSeance
            Exiger LigSeance(g_trades(t, TR_DATE)) > 0, ERR_DONNEES, RefTrade(g_trades, t) & "pas de seance de marche le " & _
                Format(g_trades(t, TR_DATE), "dd/mm/yyyy") & "." ' modDonnees
        End If
    Next t
End Sub

' lg d'une seance dans Marche sinon 0 (pas un jour cote)
Private Function LigSeance(ByVal jour As Date) As Long
    Dim lig As Long
    For lig = LIG_DEBUT To UBound(g_marche, 1)
        If JourSeance(lig) = jour Then ' modSeance
            LigSeance = lig
            Exit Function
        End If
    Next lig
End Function
