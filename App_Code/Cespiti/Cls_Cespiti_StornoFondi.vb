Imports System.Data


Public Class Cls_Cespiti_StornoFondi
    Public Shared Function Torna_Importo_StornoFondo_Esercizio(ByRef myDB As ClsDatabase, ByVal cespite$, ByVal tipo&, ByVal esercizio%) As Decimal
        Dim ret As Decimal
        Dim qs As String
        qs = "SELECT SUM(Importo) AS Totale FROM " & ClsDatabase.CES_STORNOFONDI & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND tipo=" & tipo.ToString
        qs &= " AND Esercizio=" & esercizio.ToString
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Decimal(dt.Rows(0).Item("Totale"))
        Else
            ret = 0
        End If
        Return ret
    End Function

    Public Shared Function Torna_Importo_StornoFondo_all_Esercizio(ByRef myDB As ClsDatabase, ByVal cespite$, ByVal tipo&, ByVal esercizio%) As Decimal
        Dim ret As Decimal
        Dim qs As String
        qs = "SELECT SUM(Importo) AS Totale FROM " & ClsDatabase.CES_STORNOFONDI & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND tipo=" & tipo.ToString
        qs &= " AND Esercizio<=" & esercizio.ToString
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
