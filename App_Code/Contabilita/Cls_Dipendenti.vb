Imports System.Data

Public Class Cls_Dipendenti
    Public Shared Function Ritorna_Codice_Generale_Pollini(ByVal nome As String) As String

        Dim qs As String
        Dim dt As DataTable
        Dim ret As String = ""
        If Cls_GF.Vuoto(nome) Then Return String.Empty
        Dim myDB As New ClsDatabase("GruppoPollini", False)

        qs = "SELECT codice FROM GruppoPollini.dbo.VistaDipendenti WHERE UPPER(nominativo)='" & ClsScriviCampi.Scrivi_Text(nome.ToUpper) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("codice"))
        End If
        myDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function
End Class
