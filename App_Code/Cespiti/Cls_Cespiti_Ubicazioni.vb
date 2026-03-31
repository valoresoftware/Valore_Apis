
Imports System.Data

Public Class Cls_Cespiti_Ubicazioni
    Public Shared Function Ritorna_Descrizione(ByRef myDB As ClsDatabase, ByVal codice$) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT descrizione FROM " & ClsDatabase.CESUBIC & " WHERE codice='" & ClsScriviCampi.Scrivi_Text(codice) & "' "

        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("descrizione"))
        End If
        Return String.Empty
    End Function
End Class
