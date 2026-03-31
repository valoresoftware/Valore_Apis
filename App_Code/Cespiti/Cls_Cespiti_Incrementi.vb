Imports System.Data


Public Class Cls_Cespiti_Incrementi
    Public Shared Function Torna_Importo_Incrementi_Esercizio(ByRef myDB As ClsDatabase, ByVal cespite$, ByVal tipo&, ByVal esercizio%, Optional ByVal escludi_quelli_da_non_ammortizzare As Boolean = False) As Decimal
        Dim ret As Decimal
        Dim qs As String
        qs = "SELECT SUM(Importo) AS Totale FROM " & ClsDatabase.CESPITI_INCREMENTI & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND tipo=" & tipo.ToString
        qs &= " AND Esercizio=" & esercizio.ToString
        If escludi_quelli_da_non_ammortizzare = True Then
            qs &= " AND escludi_da_ammo=false "
        End If
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Decimal(dt.Rows(0).Item("Totale"))
        Else
            ret = 0
        End If
        Return ret
    End Function

    Public Shared Function Torna_Importo_Incrementi_all_Esercizio(ByRef myDB As ClsDatabase, ByVal cespite$, ByVal tipo&, ByVal esercizio%, Optional ByVal escludi_quelli_da_non_ammortizzare As Boolean = False) As Decimal
        Dim ret As Decimal
        Dim qs As String
        qs = "SELECT SUM(Importo) AS Totale FROM " & ClsDatabase.CESPITI_INCREMENTI & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND tipo=" & tipo.ToString
        qs &= " AND Esercizio<=" & esercizio.ToString
        If escludi_quelli_da_non_ammortizzare = True Then
            qs &= " AND escludi_da_ammo=false "
        End If
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Decimal(dt.Rows(0).Item("Totale"))
        Else
            ret = 0
        End If
        Return ret
    End Function
End Class
