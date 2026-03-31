Imports System.Data

Public Class Cls_Contabilita_Infragruppo
    Private Function dtAziende_Infragruppo(ByRef myDB As ClsDatabase) As DataTable

        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT dbazienda,codice_board,partiva FROM GruppoPollini.dbo.Aziende "
        qs &= " WHERE infragruppo=1 AND isnull(partiva,'')<>'' "

        dt = myDB.Leggi_Query(qs)

        Return dt
    End Function

    Public Function CliFor_Infragruppo(ByRef myDB As ClsDatabase, ByVal dbazienda$, ByVal clifor$, ByVal tipoclifor&) As String  'ritorna cod infragruppo
        Dim ret As String = ""
        Dim qs As String
        Dim dt As DataTable
        Dim piva As String
        Dim dt_infragruppo As DataTable
        dt_infragruppo = dtAziende_Infragruppo(myDB)

        qs = "SELECT partiva FROM [" & dbazienda & "].dbo." & ClsDatabase.CFANAGRA & " WHERE clifor='" & ClsScriviCampi.Scrivi_Text(clifor) & "' "
        qs &= " AND tipoclifor=" & tipoclifor.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            piva = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("partiva"))
        Else
            Return String.Empty
        End If

        'If piva = Cls_Variabili.PARTITA_IVA Then Return String.Empty

        Dim drs() As DataRow
        Try
            'drs = dt_infragruppo.Select("partiva='" & ClsScriviCampi.Scrivi_Text(piva) & "' AND dbazienda<>'" & ClsScriviCampi.Scrivi_Text(dbazienda) & "'")

            'INCLUSI AUTOFATTURE
            drs = dt_infragruppo.Select("partiva='" & ClsScriviCampi.Scrivi_Text(piva) & "' ")
            If drs.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Text(drs(0).Item("codice_board"))
            End If
        Catch
        End Try


        Return ret
    End Function
End Class
