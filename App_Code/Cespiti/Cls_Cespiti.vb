Imports System.Data


Public Class Cls_Cespiti
    Public Shared Function Ritorna_Descrizione(ByRef myDB As ClsDatabase, ByVal codice$, ByVal tipo&) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT descri FROM " & ClsDatabase.CESPITI_T & " WHERE cespite='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
        qs &= " AND tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("descri"))
        End If
        Return String.Empty
    End Function
End Class
