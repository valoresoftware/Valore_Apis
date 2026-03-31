Imports System.Data

Imports System.Runtime.Remoting.Metadata.W3cXsd2001

Public Class Cls_Pdc


    Public Function Trasferisci_CentroMaster_in_CdcAzienda(ByRef myDB As ClsDatabase, ByVal gruppo As Integer, ByVal centro$, ByVal dbazienda$, Optional ByVal primo_upgrade As Boolean = False) As Boolean
        Dim qs As String
        Dim dt As DataTable

        'leggi conto master
        Dim dtmaster As DataTable

        qs = "SELECT * FROM GruppoPollini.dbo.Centri WHERE gruppo=" & gruppo.ToString & " AND codice='" & ClsScriviCampi.Scrivi_Text(centro) & "' "
        dtmaster = myDB.Leggi_Query(qs)

        qs = "SELECT codice,altroid FROM [" & dbazienda & "].dbo.Centri WHERE gruppo=" & gruppo.ToString & " AND  codice='" & ClsScriviCampi.Scrivi_Text(centro) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count = 0 Then
            'inserisci conto nell'azienda singola
            'esegui il replace delle colonne idgestionale1-idgestionale2
            dtmaster.Columns("descrizione").ColumnName = "descri"
            dtmaster.Columns("idgestionale2").ColumnName = "altroid"
            dtmaster.Columns("idgestionale1").ColumnName = "idbusiness"
            dtmaster.Rows(0).Item("altroid") = 90
            myDB.Inserisci_Dati_da_Datatable("[" & dbazienda & "].dbo.Centri", dtmaster)
        Else
            With dtmaster.Rows(0)
                qs = "UPDATE [" & dbazienda & "].dbo.Centri "
                qs &= " SET "
                qs &= " descri='" & ClsScriviCampi.Scrivi_Text(.Item("descrizione")) & "' "
                qs &= " ,disattivo=" & ClsLeggiCampi.Leggi_Bool(.Item("disattivo")).ToString
                qs &= ", idreparto=" & ClsLeggiCampi.Leggi_Inte(.Item("idreparto")).ToString
                qs &= ", idbusiness=" & ClsLeggiCampi.Leggi_Inte(.Item("idgestionale1")).ToString
                If primo_upgrade = True Then
                    qs &= ", altroid=0 "
                Else
                    qs &= ", altroid=" & ClsLeggiCampi.Leggi_InteS(dt.Rows(0).Item("altroid"))  'serve x  mantenere la traccia se  (0=c'era nella vecchia codifica - 90 = da nuova codifica)  
                End If

                qs &= ", idgestionale3=" & ClsLeggiCampi.Leggi_Inte(.Item("idgestionale3")).ToString
                qs &= ", parametro1='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("parametro1"))) & "'"
                qs &= ", parametro2='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("parametro2"))) & "'"
                qs &= ", parametro3='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("parametro3"))) & "'"
                qs &= " WHERE gruppo=" & gruppo.ToString & " AND codice='" & ClsScriviCampi.Scrivi_Text(centro) & "' "
            End With
            myDB.Scrivi_Query(qs)
        End If

        Return myDB.Esito
    End Function
    Public Function Trasferisci_ContoMaster_in_PdcAzienda(ByRef myDB As ClsDatabase, ByVal conto$, ByVal dbazienda$) As Boolean
        Dim qs As String
        Dim dt As DataTable

        'leggi conto master
        Dim dtmaster As DataTable

        qs = "SELECT * FROM GruppoPollini.dbo.Pdc WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dtmaster = myDB.Leggi_Query(qs)

        If dtmaster.Rows.Count = 0 Then Return True


        qs = "SELECT conto FROM [" & dbazienda & "].dbo.Pdc WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count = 0 Then
            'inserisci conto nell'azienda singola
            myDB.Inserisci_Dati_da_Datatable("[" & dbazienda & "].dbo.Pdc", dtmaster)
        Else
            With dtmaster.Rows(0)
                qs = "UPDATE [" & dbazienda & "].dbo.Pdc "
                qs &= " SET "
                qs &= " descri='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("descri"))) & "' "
                qs &= " ,centro=" & ClsLeggiCampi.Leggi_Bool(.Item("centro")).ToString
                qs &= " ,disattivo=" & ClsLeggiCampi.Leggi_Bool(.Item("disattivo")).ToString
                qs &= ", cc1='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("cc1"))) & "'"
                qs &= ", cc2='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("cc2"))) & "'"
                qs &= ", cc3='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("cc3"))) & "'"
                qs &= ", cc4='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("cc4"))) & "'"
                qs &= ", cc5='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(.Item("cc5"))) & "'"
                qs &= " WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
            End With
        End If
        myDB.Scrivi_Query(qs)
        Return myDB.Esito
    End Function
End Class
