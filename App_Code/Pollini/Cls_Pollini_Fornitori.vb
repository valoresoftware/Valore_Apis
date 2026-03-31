
Imports MySql.Data.MySqlClient
Imports System.Data
Public Class Cls_Pollini_Fornitori
    Public Structure StrutturaAnagrafica
        Dim ragione_soc As String
        Dim telefono As String
        Dim email As String
        Dim indirizzo As String
        Dim cap As String
        Dim citta As String
        Dim provincia As String
        Dim piva As String
        Dim cfis As String
        Dim condpga As String
        Dim iban As String
        Dim cellulare As String
        Dim fax As String
    End Structure

    Public Function Ritorna_Anagrafica_Condivisa(ByVal partiva$) As StrutturaAnagrafica
        Dim myDBs As New ClsDBIparts(False)
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT * FROM fornitori WHERE p_iva='" & partiva & "' "
        dt = myDBs.Leggi_Query(qs)
        myDBs.Finalizza_e_Chiudi_Connessione()

        Dim ret As New StrutturaAnagrafica

        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret.ragione_soc = ClsLeggiCampi.Leggi_Text(.Item("ragione_soc"))
                ret.telefono = ClsLeggiCampi.Leggi_Text(.Item("telefono"))
                ret.email = ClsLeggiCampi.Leggi_Text(.Item("email"))
                ret.indirizzo = ClsLeggiCampi.Leggi_Text(.Item("indirizzo"))
                ret.cap = ClsLeggiCampi.Leggi_Text(.Item("cap"))
                ret.citta = ClsLeggiCampi.Leggi_Text(.Item("citta"))
                ret.provincia = ClsLeggiCampi.Leggi_Text(.Item("provincia"))
                ret.piva = ClsLeggiCampi.Leggi_Text(.Item("p_iva"))
                ret.cfis = ClsLeggiCampi.Leggi_Text(.Item("cod_fiscale"))
                ret.cellulare = ClsLeggiCampi.Leggi_Text(.Item("cellulare"))
                ret.fax = ClsLeggiCampi.Leggi_Text(.Item("fax"))
                ret.condpga = ClsLeggiCampi.Leggi_Text(.Item("id_pagamento"))
                ret.iban = ClsLeggiCampi.Leggi_Text(.Item("iban"))
            End With
        End If
        Return ret
    End Function
End Class
