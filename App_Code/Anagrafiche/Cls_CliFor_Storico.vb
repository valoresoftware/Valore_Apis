Imports System.Data


Public Class Cls_CliFor_Storico
    Public Function Ritorna_Ragione_Sociale(ByVal myDB As ClsDatabase, ByVal tipoclifor&, ByVal clifor$, ByVal data_rife$) As String
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow
        If Cls_GF.Vuoto(data_rife) Or data_rife = "01/01/1900" Then Return String.Empty


        qs = "SELECT * FROM " & ClsDatabase.CFSTORICO & " WHERE TipoCliFor=" & tipoclifor.ToString & " AND CliFor='" & ClsScriviCampi.Scrivi_Text(clifor) & "' "


        qs &= " AND Data>='" & ClsScriviCampi.Scrivi_Date_SQL(data_rife) & "' "

        qs &= " ORDER BY Data ASC"

        Try
            dt = myDB.Leggi_Query(qs)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                'With mTesta
                '    .Data = ClsLeggiCampi.Leggi_DateS(dr.Item("Data"))
                '    .tipoclifor = ClsLeggiCampi.Leggi_Long(dr.Item("tipoclifor"))
                '    .Clifor = ClsLeggiCampi.Leggi_Text(dr.Item("Clifor"))
                '    .RagSoc = ClsLeggiCampi.Leggi_Text(dr.Item("RagSoc"))
                '    .Indirizzo = ClsLeggiCampi.Leggi_Text(dr.Item("Indirizzo"))
                '    .Cap = ClsLeggiCampi.Leggi_Text(dr.Item("Cap"))
                '    .Citta = ClsLeggiCampi.Leggi_Text(dr.Item("Citta"))
                '    .Provincia = ClsLeggiCampi.Leggi_Text(dr.Item("Provincia"))
                '    .Nazione = ClsLeggiCampi.Leggi_Text(dr.Item("Nazione"))
                '    .IsoStato = ClsLeggiCampi.Leggi_Text(dr.Item("ISOStato"))
                'End With
                'mTrovato = True
                Return ClsLeggiCampi.Leggi_Text(dr.Item("RagSoc"))
            Else
                Return String.Empty
            End If
        Catch
            Return String.Empty
        End Try
    End Function
End Class
