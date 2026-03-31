Imports System.Data

Public Class Cls_Aziende
    Public Function Ritorna_Elenco() As List(Of String)
        Dim myDB As New ClsDatabase(False)
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT dbazienda FROM GruppoPollini.dbo.Aziende WHERE disattivo=0"
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        Dim ret As New List(Of String)
        For Each dr As DataRow In dt.Rows
            ret.Add(ClsLeggiCampi.Leggi_Text(dr.Item("dbazienda")))
        Next
        Return ret
    End Function
End Class
