Imports DocumentFormat.OpenXml.Office2013.Excel
Imports DocumentFormat.OpenXml.Wordprocessing
Imports iTextSharp.text
Imports System.ComponentModel.Design
Imports System.Data.SqlTypes
Imports System.Runtime.InteropServices
Imports System.Runtime.InteropServices.WindowsRuntime
Imports System.Web.DynamicData
Imports System.Web.Services.Description
Imports System.Data
Public Class Cls_Ricavi_Utenti

    Dim dtricavi As DataTable

    Public Sub New()
        InizializzaDT()
    End Sub

    Private Sub InizializzaDT()
        dtricavi = New DataTable
        dtricavi.Columns.Add("iddoc", Type.GetType("System.Int32"))
        dtricavi.Columns.Add("tipodoc", Type.GetType("System.String"))
        dtricavi.Columns.Add("nrdoc", Type.GetType("System.String"))
        dtricavi.Columns.Add("registro", Type.GetType("System.String"))
        dtricavi.Columns.Add("sede", Type.GetType("System.String"))
        dtricavi.Columns.Add("dtadoc", Type.GetType("System.DateTime"))
        dtricavi.Columns.Add("clifor", Type.GetType("System.String"))
        dtricavi.Columns.Add("ragsoc", Type.GetType("System.String"))
        dtricavi.Columns.Add("articolo", Type.GetType("System.String"))
        dtricavi.Columns.Add("descri", Type.GetType("System.String"))
        dtricavi.Columns.Add("cntprt", Type.GetType("System.String"))
        dtricavi.Columns.Add("unmis", Type.GetType("System.String"))
        dtricavi.Columns.Add("quantita", Type.GetType("System.Double"))
        dtricavi.Columns.Add("valunit", Type.GetType("System.Double"))
        dtricavi.Columns.Add("codiva", Type.GetType("System.String"))
        dtricavi.Columns.Add("aliquota", Type.GetType("System.Double"))
        dtricavi.Columns.Add("imponibile", Type.GetType("System.Double"))
        dtricavi.Columns.Add("lordo", Type.GetType("System.Double"))
        dtricavi.Columns.Add("imponibile_netto", Type.GetType("System.Double"))
        dtricavi.Columns.Add("ordine", Type.GetType("System.String"))
        dtricavi.Columns.Add("sconto_voucher", Type.GetType("System.Double"))
        dtricavi.Columns.Add("utente_gestione", Type.GetType("System.String"))
        dtricavi.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))
        dtricavi.Columns.Add("reso_ann", Type.GetType("System.Boolean"))
        dtricavi.Columns.Add("origine", Type.GetType("System.String"))
        dtricavi.Columns.Add("sede_gestione", Type.GetType("System.String"))
        dtricavi.Columns.Add("utente_emissione", Type.GetType("System.String"))
        dtricavi.Columns.Add("idutente_emissione", Type.GetType("System.Int32"))
    End Sub

    Public Function Gestisci_Origine(ByVal da_data$, ByVal a_data$) As Boolean

    End Function


    Public Function Acquisisci_Sede_Riferimento_Utente_Gestione(ByVal da_data$, ByVal a_data$) As Boolean
        'ricava utenti giorno
        Dim dtutentigg As DataTable
        Dim myDBg As New ClsDatabase("GruppoPollini", False)
        Dim qs As String
        qs = "SELECT data,codfiscale,sede FROM VistaUtentiGiorno "
        qs &= " WHERE data<=" & Cls_GF.Scrivi_Data_Query(myDBg, a_data)
        qs &= " AND data>=" & Cls_GF.Scrivi_Data_Query(myDBg, Cls_GF.Data_Stringa(Date.Parse(da_data).AddMonths(-6)))
        dtutentigg = myDBg.Leggi_Query(qs)

        Dim dtutentiiparts As DataTable
        qs = "SELECT iduser,cod_fiscale,username,name FROM Iparts_Users "
        dtutentiiparts = myDBg.Leggi_Query(qs)

        myDBg.Finalizza_e_Chiudi_Connessione()

        myDBg = Nothing
        myDBg = New ClsDatabase("GruppoPollini", True)

        qs = "SELECT S.iddoc,S.tipodoc,S.dtadoc,S.idutente_gestione,S.utente_gestione,isnull(U.cod_fiscale,'') AS cod_fiscale FROM StatisticaRicaviUtenti AS S "
        qs &= " LEFT JOIN Iparts_Users AS U ON U.iduser = S.idutente_gestione "
        qs &= " WHERE S.idutente_gestione>0 "
        qs &= " And " & Cls_GF.Scrivi_Intervallo_Date_Query(myDBg, "S.dtadoc", da_data, a_data)
        qs &= " ORDER BY S.dtadoc "
        Dim dtapp As DataTable
        dtapp = myDBg.Leggi_Query(qs)

        Dim cfis As String
        Dim tdoc As String
        Dim idoc As Long
        Dim tabella As String
        Dim utente As String
        Dim idutente As Integer
        Dim data As String
        Dim sede As String

        Dim drs() As DataRow
        For Each dr As DataRow In dtapp.Rows
            tdoc = dr.Item("tipodoc").ToString
            idoc = ClsLeggiCampi.Leggi_Long(dr.Item("iddoc"))
            idutente = ClsLeggiCampi.Leggi_Inte(dr.Item("idutente_gestione"))
            data = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadoc"))
            utente = ClsLeggiCampi.Leggi_Text(dr.Item("utente_gestione"))
            sede = ""
            'speciali
            Select Case utente.ToLower
                Case "e-commerce"
                    sede = "ECOMMERCE"
                Case "gommista", "gommista spedizioni"
                    sede = "GOMMISTA"
                Case "marketplaces"
                    sede = "ECOMMERCE"
                Case "officina pronti"
                    sede = utente.ToUpper
                Case "piano grossisti"
                    sede = utente.ToUpper
                Case "vendite autocarri"
                    sede = utente.ToUpper
                Case "vendite piano terra"
                    sede = utente.ToUpper
                Case "vendite secondo piano"
                    sede = utente.ToUpper
                Case "operatore"
                    sede = "PARTNER"
                Case Else

                    If utente.ToLower.EndsWith(" rico") Or utente.ToLower.StartsWith("rico ") Or utente.ToLower = "rossetti carlo" Then
                        sede = "RICO"
                    Else

                        cfis = ClsLeggiCampi.Leggi_Text(dr.Item("cod_fiscale"))
                        If Not Cls_GF.Vuoto(cfis) Then
                            drs = dtutentigg.Select("codfiscale='" & cfis & "' AND data<=#" & ClsQuery.ConvertiDataQuery_MDB(data) & "#", "data desc")
                            If drs.Count > 0 Then
                                sede = ClsLeggiCampi.Leggi_Text(drs(0).Item("sede"))
                            End If
                        End If


                    End If
            End Select

            If Cls_GF.Vuoto(sede) Then Continue For
            qs = "UPDATE StatisticaRicaviUtenti SET sede_gestione='" & ClsScriviCampi.Scrivi_Text(sede) & "'"
            qs &= " WHERE iddoc=" & idoc.ToString
            qs &= " AND tipodoc='" & tdoc & "'"
            qs &= " AND idutente_gestione=" & idutente.ToString
            myDBg.Scrivi_Query(qs)
            If myDBg.Esito = False Then Exit For
        Next

        If myDBg.Esito = True Then
            'assegna ecommerce a CORON
            qs = "UPDATE StatisticaRicaviUtenti SET sede_gestione='ECOMMERCE'"
            qs &= " WHERE sede='ECOMMERCE' "
            qs &= " AND idutente_gestione=0 "
            qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDBg, "dtadoc", da_data, a_data)
            myDBg.Scrivi_Query(qs)
        End If

        Return myDBg.Finalizza_e_Chiudi_Connessione

    End Function

    Public Function Integra_Utente_Emissione(ByVal da_data$, ByVal a_data$) As Boolean
        Dim myDB As New ClsDatabase("Pollini", False)
        Dim dtuserFt As DataTable
        Dim qs As String
        qs = "SELECT U.*,T.tipodoc FROM DocUser AS U INNER JOIN Doc AS T ON T.iddoc=U.iddoc "
        qs &= " WHERE T.tipodoc IN (1100,1200,1300,1800) "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "t.dtadoc", da_data, a_data)
        dtuserFt = myDB.Leggi_Query(qs)
        dtuserFt.Columns.Add("id", Type.GetType("System.Int32"))
        Dim dtuserSc As DataTable
        qs = "SELECT idscontrino,utente FROM ScontriniTesta "
        dtuserSc = myDB.Leggi_Query(qs)
        dtuserSc.Columns.Add("id", Type.GetType("System.Int32"))
        myDB.Finalizza_e_Chiudi_Connessione()

        'tab interscambio
        Dim dtuserIp As DataTable
        Dim myDBw As New ClsDBIparts(False)
        qs = "SELECT user_valore,id_iparts FROM valoresync.utenti WHERE id_iparts<>0 "
        dtuserIp = myDBw.Leggi_Query(qs)
        myDBw.Finalizza_e_Chiudi_Connessione()

        Dim drs() As DataRow
        For Each dr As DataRow In dtuserFt.Rows
            drs = dtuserIp.Select("user_valore='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dr.Item("utente"))) & "'")
            If drs.Count > 0 Then
                dr.Item("id") = drs(0).Item("id_iparts")
            Else
                dr.Item("id") = 0
            End If
        Next
        For Each dr As DataRow In dtuserSc.Rows
            drs = dtuserIp.Select("user_valore='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dr.Item("utente"))) & "'")
            If drs.Count > 0 Then
                dr.Item("id") = drs(0).Item("id_iparts")
            Else
                dr.Item("id") = 0
            End If
        Next

        myDB = Nothing
        myDB = New ClsDatabase("GruppoPollini", True)
        qs = "SELECT iddoc,tipodoc FROM StatisticaRicaviUtenti WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        Dim dtapp As DataTable
        dtapp = myDB.Leggi_Query(qs)
        Dim tdoc As String
        Dim idoc As Long
        Dim tabella As String
        Dim utente As String
        Dim idutente As Integer
        For Each dr As DataRow In dtapp.Rows
            tdoc = dr.Item("tipodoc").ToString
            idoc = ClsLeggiCampi.Leggi_Long(dr.Item("iddoc"))
            tabella = ""
            utente = ""
            idutente = 0
            Select Case tdoc
                Case "FT", "NC"
                    tabella = "dtUserFt"
                    drs = dtuserFt.Select("iddoc=" & idoc.ToString)
                    If drs.Count > 0 Then
                        With drs(0)
                            utente = ClsLeggiCampi.Leggi_Text(.Item("utente"))
                            idutente = ClsLeggiCampi.Leggi_Inte(.Item("id"))
                        End With
                    End If

                Case "ANN", "SC", "RESO"
                    tabella = "dtUserSc"
                    drs = dtuserSc.Select("idscontrino=" & idoc.ToString)
                    If drs.Count > 0 Then
                        With drs(0)
                            utente = ClsLeggiCampi.Leggi_Text(.Item("utente"))
                            idutente = ClsLeggiCampi.Leggi_Inte(.Item("id"))
                        End With
                    End If

                Case "CORR"
                    utente = "E-Commerce"
                    idutente = 608
            End Select
            If tabella = "" Then Continue For
            If Not Cls_GF.Vuoto(utente) Then
                qs = "UPDATE StatisticaRicaviUtenti SET utente_emissione='" & ClsScriviCampi.Scrivi_Text(utente) & "'"
                qs &= ", idutente_emissione=" & idutente.ToString
                qs &= " WHERE iddoc=" & idoc.ToString
                qs &= " AND tipodoc='" & tdoc & "'"
                myDB.Scrivi_Query(qs)
                If myDB.Esito = False Then Exit For
            End If
        Next


        Return myDB.Finalizza_e_Chiudi_Connessione()
    End Function

    Public Function Integra_Utente_Emissione_New(ByVal da_data$, ByVal a_data$) As Boolean
        Dim myDB As New ClsDatabase(False)
        Dim dtuserFt As DataTable
        Dim qs As String
        qs = "SELECT U.*,T.tipodoc,isnull(I.iduser,0) AS id FROM Pollini.dbo.DocUser AS U INNER JOIN Pollini.dbo.Doc AS T ON T.iddoc=U.iddoc "
        qs &= " LEFT JOIN GruppoPollini.dbo.Iparts_Users AS I ON U.utente = I.user_valore "
        qs &= " WHERE T.tipodoc IN (1100,1200,1300,1800) "

        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "t.dtadoc", da_data, a_data)
        dtuserFt = myDB.Leggi_Query(qs)
        'dtuserFt.Columns.Add("id", Type.GetType("System.Int32"))
        Dim dtuserSc As DataTable
        qs = "SELECT T.idscontrino,T.utente,isnull(I.iduser,0) AS id FROM Pollini.dbo.ScontriniTesta AS T "
        qs &= " LEFT JOIN GruppoPollini.dbo.Iparts_Users AS I ON T.utente = I.user_valore "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.data_emissione", da_data, a_data)
        dtuserSc = myDB.Leggi_Query(qs)
        'dtuserSc.Columns.Add("id", Type.GetType("System.Int32"))
        myDB.Finalizza_e_Chiudi_Connessione()

        'tab interscambio
        'Dim dtuserIp As DataTable
        'Dim myDBw As New ClsDBIparts(False)
        'qs = "SELECT user_valore,id_iparts FROM valoresync.utenti WHERE id_iparts<>0 "
        'dtuserIp = myDBw.Leggi_Query(qs)
        'myDBw.Finalizza_e_Chiudi_Connessione()

        Dim drs() As DataRow
        'For Each dr As DataRow In dtuserFt.Rows
        '    drs = dtuserIp.Select("user_valore='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dr.Item("utente"))) & "'")
        '    If drs.Count > 0 Then
        '        dr.Item("id") = drs(0).Item("id_iparts")
        '    Else
        '        dr.Item("id") = 0
        '    End If
        'Next
        'For Each dr As DataRow In dtuserSc.Rows
        '    drs = dtuserIp.Select("user_valore='" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dr.Item("utente"))) & "'")
        '    If drs.Count > 0 Then
        '        dr.Item("id") = drs(0).Item("id_iparts")
        '    Else
        '        dr.Item("id") = 0
        '    End If
        'Next

        myDB = Nothing

        Dim almeno_uno As Boolean = False

        myDB = New ClsDatabase("GruppoPollini", True)
        qs = "SELECT iddoc,tipodoc FROM StatisticaRicaviUtenti WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        Dim dtapp As DataTable
        dtapp = myDB.Leggi_Query(qs)
        Dim tdoc As String
        Dim idoc As Long
        Dim tabella As String
        Dim utente As String
        Dim idutente As Integer
        For Each dr As DataRow In dtapp.Rows
            tdoc = dr.Item("tipodoc").ToString
            idoc = ClsLeggiCampi.Leggi_Long(dr.Item("iddoc"))
            tabella = ""
            utente = ""
            idutente = 0
            Select Case tdoc
                Case "FT", "NC"
                    tabella = "dtUserFt"
                    drs = dtuserFt.Select("iddoc=" & idoc.ToString)
                    If drs.Count > 0 Then
                        With drs(0)
                            utente = ClsLeggiCampi.Leggi_Text(.Item("utente"))
                            idutente = ClsLeggiCampi.Leggi_Inte(.Item("id"))
                        End With
                    End If

                Case "ANN", "SC", "RESO"
                    tabella = "dtUserSc"
                    drs = dtuserSc.Select("idscontrino=" & idoc.ToString)
                    If drs.Count > 0 Then
                        With drs(0)
                            utente = ClsLeggiCampi.Leggi_Text(.Item("utente"))
                            idutente = ClsLeggiCampi.Leggi_Inte(.Item("id"))
                        End With
                    End If

                Case "CORR"
                    utente = "E-Commerce"
                    idutente = 608
            End Select
            If tabella = "" Then Continue For
            If Not Cls_GF.Vuoto(utente) Then
                qs = "UPDATE StatisticaRicaviUtenti SET utente_emissione='" & ClsScriviCampi.Scrivi_Text(utente) & "'"
                qs &= ", idutente_emissione=" & idutente.ToString
                qs &= " WHERE iddoc=" & idoc.ToString
                qs &= " AND tipodoc='" & tdoc & "'"
                myDB.Scrivi_Query(qs)
                If myDB.Esito = False Then Exit For
                almeno_uno = True
            End If
        Next

        If almeno_uno = False Then
            myDB.Finalizza_e_Chiudi_Connessione()
            Return True
        End If

        Return myDB.Finalizza_e_Chiudi_Connessione()
    End Function

    Public Function Manutenzione_Ordini_Articolo_a_Zero(ByVal da_data$, ByVal a_data$) As Boolean
        Dim qs As String
        Dim myDB As New ClsDatabase("GruppoPollini", False)
        qs = "SELECT distinct articolo,ordine "
        qs &= " From [StatisticaRicaviUtenti] where articolo='0' and utente_gestione='-'"
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        If dt.Rows.Count = 0 Then Return True

        myDB = Nothing
        myDB = New ClsDatabase("GruppoPollini", True)
        Dim trova As Boolean
        Dim articolo As String
        Dim ordine As Integer
        Dim dtx As DataTable
        Dim nordine As Integer
        For Each dr As DataRow In dt.Rows
            trova = False

            ordine = ClsLeggiCampi.Leggi_Text(dr.Item("ordine"))
            Integer.TryParse(ordine, nordine)


            If trova = False Then
                'cerca in tab Iparts
                qs = "SELECT TOP(1) utente_creazione as idutente_gestione, nome_utente as utente_gestione FROM [export_csv_iparts_ordini] "
                qs &= " WHERE id_ordine=" & nordine.ToString & " AND cartellino='0'"

                dtx = myDB.Leggi_Query(qs)
                If dtx.Rows.Count > 0 Then
                    With dtx.Rows(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] Set "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='0' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            End If
            If trova = False Then
                qs = "SELECT TOP(1) utente_creazione as idutente_gestione, nome_utente as utente_gestione FROM [export_corrispettivi] "
                qs &= " WHERE id_ordine=" & nordine.ToString & " AND cartellino='0'"

                dtx = myDB.Leggi_Query(qs)
                If dtx.Rows.Count > 0 Then
                    With dtx.Rows(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] Set "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='0' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            End If
        Next
        If myDB.Finalizza_e_Chiudi_Connessione = True Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Function Fatture_con_Importi_a_Storno(ByRef myDB As ClsDatabase, ByVal da_data$, ByVal a_data$) As DataTable
        Dim qs As String
        qs = "SELECT r.iddoc,r.riga, r.articolo,r.descri,r.imponibile,r.codiva,t.nrdoc,t.dtadoc,t.regiva "
        qs &= " FROM [Pollini].[dbo].[DocRighe] as r inner join [Pollini].[dbo].doc as t on t.iddoc=r.iddoc where r.cntprt like '55%' and r.imponibile<0 and t.tipodoc in (1100,1200,1300) "
        qs &= " and " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "t.dtadoc", da_data, a_data)
        qs &= " and r.descri not like 'Sconto%' and r.articolo<>'SC' and r.descri<>'PFU' and r.articolo in ('','-') "
        Dim dt As DataTable

        dt = myDB.Leggi_Query(qs)
        Return dt
    End Function

    Public Function Scontrini_con_Importi_a_Storno(ByRef myDB As ClsDatabase, ByVal da_data$, ByVal a_data$) As DataTable
        Dim qs As String
        Dim dt As DataTable
        qs = "select r.descri, r.lordo,r.aliquota,r.reparto,r.riga,r.idScontrino from [Pollini].dbo.scontrinirighe as r inner join [Pollini].dbo.scontrinitesta as t "
        qs &=" on t.idScontrino=r.idScontrino  where t.totale_doc=0 and r.lordo<0 and "
        qs &= Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "t.data_emissione", da_data, a_data)
        qs &= " and r.Cntprt like '55%'"
        dt = myDB.Leggi_Query(qs)
        Return dt

    End Function

    Public Function Manutenzione_Ordini_Sostituzione(ByVal da_data$, ByVal a_data$) As Boolean
        Dim qs As String
        Dim myDB As New ClsDatabase(False)
        qs = "SELECT * FROM Pollini.dbo.DocRif WHERE tipodocrif=25058 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadocrif", da_data, a_data)
        Dim dts As DataTable
        dts = myDB.Leggi_Query(qs)

        Dim dtregsedi As DataTable
        qs = "SELECT sede,registro FROM GruppoPollini.dbo.RegistriSedi"
        dtregsedi = myDB.Leggi_Query(qs)

        Dim dtfatture As DataTable
        Dim dtscontrini As DataTable

        dtfatture = Fatture_con_Importi_a_Storno(myDB, da_data, a_data)
        dtscontrini = Scontrini_con_Importi_a_Storno(myDB, da_data, a_data)

        'struttura
        Dim dt_aggiungere As DataTable
        Dim drs() As DataRow

        qs = "SELECT TOP(1) * FROM GruppoPollini.dbo.StatisticaRicaviUtenti ORDER BY dtadoc DESC "
        dt_aggiungere = myDB.Leggi_Query(qs)
        dt_aggiungere.Rows.Clear()

        Dim dtapp As DataTable
        Dim iddoc As Long
        Dim dtadoc As String
        Dim tipodoc As Integer
        Dim tipodesc As String
        Dim nrdoc As String
        Dim regiva As String
        Dim sede As String
        Dim cartellino_sostituito As String
        For Each dr As DataRow In dts.Rows
            cartellino_sostituito = ClsLeggiCampi.Leggi_Text(dr.Item("nrdocrif"))
            iddoc = ClsLeggiCampi.Leggi_Long(dr.Item("iddoc"))
            dtadoc = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadocrif"))
            tipodoc = ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc"))

            sede = ""
            regiva = ""
            Select Case tipodoc
                Case 2000
                    tipodesc = "FT"
                    qs = "SELECT regiva,nrdoc FROM [Pollini].dbo.Doc WHERE iddoc=" & iddoc.ToString
                    dtapp = myDB.Leggi_Query(qs)
                    If dtapp.Rows.Count > 0 Then
                        regiva = ClsLeggiCampi.Leggi_Text(dtapp.Rows(0).Item("regiva"))
                        If regiva = "VEN-ECO" Then
                            sede = "ECOMMERCE"
                        Else
                            drs = dtregsedi.Select("registro='" & regiva & "'")
                            If drs.Count > 0 Then
                                sede = drs(0).Item("sede")
                            End If
                        End If
                        nrdoc = ClsLeggiCampi.Leggi_Text(dtapp.Rows(0).Item("nrdoc"))
                    End If
                Case 11000
                    tipodesc = "SC"
                    regiva = "CORS"
                    qs = "SELECT sede,numero FROM [Pollini].dbo.ScontriniFisca WHERE idscontrino=" & iddoc.ToString
                    qs &= " AND scontrino_annullamento=0 "
                    dtapp = myDB.Leggi_Query(qs)
                    If dtapp.Rows.Count > 0 Then
                        sede = ClsLeggiCampi.Leggi_Text(dtapp.Rows(0).Item("sede"))
                        nrdoc = ClsLeggiCampi.Leggi_Text(dtapp.Rows(0).Item("numero"))
                    End If
                Case Else
                    tipodesc = ""
                    regiva = ""
                    sede = ""
                    nrdoc = ""
            End Select


            qs = "SELECT * FROM GruppoPollini.dbo.StatisticaRicaviUtenti WHERE articolo='" & cartellino_sostituito & "' "
            qs &= " AND dtadoc<=" & Cls_GF.Scrivi_Data_Query(myDB, dtadoc)
            qs &= " ORDER BY dtadoc DESC "
            dtapp = myDB.Leggi_Query(qs)
            If dtapp.Rows.Count > 0 Then
                With dt_aggiungere.Rows.Add(dtapp.Rows(0).ItemArray)
                    .Item("iddoc") = iddoc
                    .Item("tipodoc") = tipodesc
                    .Item("nrdoc") = nrdoc
                    .Item("dtadoc") = Date.Parse(dtadoc)
                    .Item("valunit") = -ClsLeggiCampi.Leggi_Decimal(.Item("valunit"))
                    .Item("imponibile") = -ClsLeggiCampi.Leggi_Decimal(.Item("imponibile"))
                    .Item("lordo") = -ClsLeggiCampi.Leggi_Decimal(.Item("lordo"))
                    .Item("imponibile_netto") = -ClsLeggiCampi.Leggi_Decimal(.Item("imponibile_netto"))
                    .Item("sconto_voucher") = -ClsLeggiCampi.Leggi_Decimal(.Item("sconto_voucher"))
                    .Item("sost") = True
                    .Item("registro") = regiva
                    .Item("sede") = sede

                End With
            End If

        Next

        myDB.Finalizza_e_Chiudi_Connessione()

        myDB = Nothing

        myDB = New ClsDatabase(True)
        qs = "DELETE FROM GruppoPollini.dbo.StatisticaRicaviUtenti WHERE sost=1 "
        qs &= " AND "
        qs &= Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        myDB.Scrivi_Query(qs)


        If myDB.Esito = True Then
            If dt_aggiungere IsNot Nothing Then
                If dt_aggiungere.Rows.Count > 0 Then
                    myDB.Inserisci_Dati_da_Datatable("GruppoPollini.dbo.StatisticaRicaviUtenti", dt_aggiungere)
                Else
                    myDB.Finalizza_e_Chiudi_Connessione()
                    Return True
                End If
            Else
                myDB.Finalizza_e_Chiudi_Connessione()
                Return True
            End If
        End If

        Return myDB.Finalizza_e_Chiudi_Connessione
    End Function



    Public Function Manutenzione_Ordini(ByVal da_data$, ByVal a_data$) As Boolean
        Dim qs As String

        Dim myDBP As New ClsDatabase("Pollini", False)
        Dim dttv As DataTable
        Dim filtro_da$
        Dim filtro_a$
        filtro_da = Cls_GF.Data_Stringa(Date.Parse(da_data).AddYears(-1))
        filtro_a = a_data
        qs = "SELECT R.codice,R.idordcli,R.utente_gestione,R.idutente_gestione,R.rif_sostituzione FROM DocTvRighe AS R "
        qs &= " INNER JOIN DocTvTesta AS T ON T.iddoc = R.iddoc "
        qs &= " WHERE R.idutente_gestione<>0"
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDBP, "T.dtadoc", "01/06/2025", filtro_a)
        dttv = myDBP.Leggi_Query(qs)
        myDBP.Finalizza_e_Chiudi_Connessione()


        Dim myDB As New ClsDatabase("GruppoPollini", False)
        qs = "SELECT distinct articolo,ordine "
        qs &= " From [StatisticaRicaviUtenti] where ordine<>0 and articolo not in ('','-') and utente_gestione='-'"
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        If dt.Rows.Count = 0 Then Return True

        myDB = Nothing
        myDB = New ClsDatabase("GruppoPollini", True)
        Dim trova As Boolean
        Dim articolo As String
        Dim ordine As String
        Dim dtx As DataTable
        Dim nordine As Integer
        Dim drs() As DataRow
        For Each dr As DataRow In dt.Rows
            trova = False
            articolo = ClsLeggiCampi.Leggi_Text(dr.Item("articolo"))
            ordine = ClsLeggiCampi.Leggi_Text(dr.Item("ordine"))
            Integer.TryParse(ordine, nordine)
            If articolo = "0" Or Cls_GF.Vuoto(articolo) Then Continue For

            Try
                drs = dttv.Select("idordcli=" & ordine & " AND codice='" & ClsScriviCampi.Scrivi_Text(articolo) & "'")
                If drs.Count > 0 Then
                    With drs(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] SET "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='" & articolo & "' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            Catch
            End Try



            If trova = False Then
                qs = "SELECT TOP(1) idutente_gestione,utente_gestione FROM [StatisticaRicaviUtenti] "
                qs &= " WHERE articolo='" & ClsScriviCampi.Scrivi_Text(articolo) & "'"
                qs &= " AND ordine='" & ClsScriviCampi.Scrivi_Text(ordine) & "'"
                qs &= " AND idutente_gestione<>0 "
                dtx = myDB.Leggi_Query(qs)
                If dtx.Rows.Count > 0 Then
                    With dtx.Rows(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] SET "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='" & articolo & "' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            End If

            If trova = False Then
                'cerca in tab Iparts
                qs = "SELECT TOP(1) utente_creazione as idutente_gestione, nome_utente as utente_gestione FROM [export_csv_iparts_ordini] "
                qs &= " WHERE (cartellino='" & ClsScriviCampi.Scrivi_Text(articolo) & "' or cartellino_originale='" & ClsScriviCampi.Scrivi_Text(articolo) & "')"
                'qs &= " And id_ordine=" & nordine.ToString

                dtx = myDB.Leggi_Query(qs)
                If dtx.Rows.Count > 0 Then
                    With dtx.Rows(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] Set "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='" & articolo & "' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            End If
            If trova = False Then
                qs = "SELECT TOP(1) utente_creazione as idutente_gestione, nome_utente as utente_gestione FROM [export_corrispettivi] "
                qs &= " WHERE (cartellino='" & ClsScriviCampi.Scrivi_Text(articolo) & "' or cartellino_originale='" & ClsScriviCampi.Scrivi_Text(articolo) & "')"
                'qs &= " And id_ordine=" & nordine.ToString

                dtx = myDB.Leggi_Query(qs)
                If dtx.Rows.Count > 0 Then
                    With dtx.Rows(0)
                        trova = True
                        qs = "UPDATE [StatisticaRicaviUtenti] Set "
                        qs &= " idutente_gestione=" & .Item("idutente_gestione").ToString
                        qs &= ", utente_gestione='" & ClsScriviCampi.Scrivi_Text(.Item("utente_gestione")) & "'"
                        qs &= " WHERE articolo='" & articolo & "' AND ordine='" & ordine & "' "
                        qs &= " AND idutente_gestione=0 "
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then Exit For
                    End With
                End If
            End If
        Next
        If myDB.Finalizza_e_Chiudi_Connessione = True Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function Ricava_Dettaglio_Utenti_Ricavi(ByVal azienda As String, ByVal da_data$, ByVal a_data$, ByVal filtro_clifor$) As DataTable
        Dim qs As String
        Dim dt As DataTable

        Dim tabSc As DataTable
        Dim tabFt As DataTable
        Dim tabCo As DataTable

        Dim tabSconti As DataTable

        Dim dtSto As DataTable

        Dim tipiDocVendita As String = Iparts_Tipi_Vendita()

        Dim myDB As New ClsDatabase(False)

        Dim dtmarketp As DataTable
        Dim dtregsedi As DataTable
        qs = "SELECT sede,registro FROM GruppoPollini.dbo.RegistriSedi"
        dtregsedi = myDB.Leggi_Query(qs)

        qs = "SELECT id,tipo_pagamento,id_pagamento,metodo_pagamento FROM Webs.dbo._Marketplace"
        dtmarketp = myDB.Leggi_Query(qs)

        qs = "SELECT idordine,tipodoc,dtadoc,cartellino,cartellino_r,nomeutente_iparts,utente as utente_emissione,iddoc,idutente_iparts FROM GruppoPollini.dbo.DocDettaglioUtenti "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "dtadoc", da_data, a_data)
        qs &= " ORDER BY id "
        dt = myDB.Leggi_Query(qs)

        qs = "SELECT * FROM GruppoPollini.dbo.[export_csv_iparts_ordini]  "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "data_emissione", Cls_GF.Data_Stringa(Date.Parse(da_data).AddMonths(-4)), a_data)
        qs &= " ORDER BY id_riga "
        dtSto = myDB.Leggi_Query(qs)


        dt.Columns.Add("numdoc", Type.GetType("System.String"))
        dt.Columns.Add("datadoc", Type.GetType("System.String"))
        dt.Columns.Add("clifor", Type.GetType("System.String"))
        dt.Columns.Add("ragsoc", Type.GetType("System.String"))

        dt.Columns.Add("importo", Type.GetType("System.Double"))

        Dim suffissoDB$ = "[" & azienda & "].dbo."

        qs = "SELECT T.condpag, T.iddoc,T.nrdoc,T.regiva, T.dtadoc,T.clifor,C.ragsoc,R.articolo,R.descri,R.cntprt,R.unmis,R.quantita,R.valunit,R.imponibile,R.codiva,isnull(I.aliquota,0) as aliquota,T.tipodoc,R.idordcli "
        qs &= " FROM " & suffissoDB & ClsDatabase.DOCTESTA & " AS T INNER JOIN " & suffissoDB & ClsDatabase.DOCRIGHE & " AS R ON T.iddoc = R.iddoc "
        qs &= " LEFT JOIN " & suffissoDB & ClsDatabase.CFANAGRA & " AS C ON C.clifor = T.clifor AND C.tipoclifor=3211264 "
        qs &= " left join " & suffissoDB & ClsDatabase.IVA & " as i on i.CodIVA=r.CodIVA "

        qs &= " WHERE R.imponibile<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.dtadoc", da_data, a_data)
        qs &= " and r.Articolo not in ('AC','','-','acconto') "
        qs &= " AND T.tipodoc IN (1100,1200,1300,1800) "
        qs &= " AND R.cntprt LIKE '55%' "
        tabFt = myDB.Leggi_Query(qs)
        tabFt.Columns.Add("sconto_voucher", Type.GetType("System.Double"))
        tabFt.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabFt.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))
        tabFt.Columns.Add("sede", Type.GetType("System.String"))

        qs = "SELECT P.idMarketplace, T.idscontrino as iddoc,T.nr_prog as nrdoc, F.sede, T.data_emissione as dtadoc,'' AS clifor,'' AS ragsoc,R.articolo,R.descri,R.cntprt,'NR' AS unmis,R.quantita,R.valunit,R.lordo,R.codiva,R.aliquota,T.annullato,T.per_reso,R.idordcli,R.reparto,T.dta_storno,T.rif_storno "
        qs &= " FROM " & suffissoDB & ClsDatabase.SCONTRINI_TESTA & " AS T INNER JOIN " & suffissoDB & ClsDatabase.SCONTRINI_RIGHE & " AS R ON T.idscontrino = R.idscontrino "
        qs &= " LEFT JOIN " & suffissoDB & ClsDatabase.SCONTRINI_FISCA & " AS F ON F.idscontrino = T.idscontrino AND F.scontrino_annullamento=0 "
        qs &= " INNER JOIN " & suffissoDB & ClsDatabase.SCONTRINI_PAGAMENTO & " AS P ON P.idscontrino = T.idscontrino "
        qs &= " WHERE R.lordo<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.data_emissione", da_data, a_data)
        qs &= " and r.Articolo not in ('SC','AC','','-','acconto') "
        qs &= " AND R.cntprt LIKE '55%' "
        tabSc = myDB.Leggi_Query(qs)
        tabSc.Columns.Add("sconto_voucher", Type.GetType("System.Double"))
        tabSc.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabSc.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))

        qs = "SELECT cartellino,prezzo,netto,sconto_totale,tipodoc,iddoc FROM " & suffissoDB & "PromozioniSconti "
        tabSconti = myDB.Leggi_Query(qs)

        'l'importo del Co è già al netto del voucher
        qs = "SELECT T.id AS iddoc,D.riferimento as nrdoc,D.tipo_altro AS tipodoc_storno, T.data as dtadoc, R.codice as articolo, R.descrizione as descri, R.qta as quantita, R.importo, R.iva, R.idordine, R.lordo_voucher, R.sconto_totale_voucher,R.nuovo "
        qs &= " FROM " & suffissoDB & "CorrOnLineTesta AS T INNER JOIN " & suffissoDB & "CorrOnLineRighe AS R ON T.id = R.id "
        qs &= " LEFT JOIN " & suffissoDB & "CorrOnLineDocum AS D ON D.id = T.id "
        qs &= " WHERE R.importo<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.data", da_data, a_data)
        qs &= " AND R.codice NOT IN ('','-') "
        tabCo = myDB.Leggi_Query(qs)
        tabCo.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabCo.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))
        myDB.Finalizza_e_Chiudi_Connessione()

        Dim dttt As DataTable
        Dim trova As Boolean
        Dim drs() As DataRow
        Dim carte As String
        Dim iddoc As Long
        Dim idord As Integer
        For Each dr As DataRow In tabFt.Rows
            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordcli"), Integer)
            drs = tabSconti.Select("iddoc=" & iddoc.ToString & " AND cartellino='" & carte & "' AND tipodoc<>11000")
            If drs.Count > 0 Then
                dr.Item("sconto_voucher") = drs(0).Item("sconto_totale")
            End If

            If dr.Item("regiva").ToString = "VEN-ECO" Then
                dr.Item("sede") = "ECOMMERCE"
            Else
                drs = dtregsedi.Select("registro='" & dr.Item("regiva").ToString & "'")
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("sede")
                End If
            End If



            trova = False

            If ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")) = 1800 Then
                drs = dt.Select("(cartellino='" & carte & "' OR cartellino_r='" & carte & "') AND iddoc IN (" & iddoc.ToString & "," & (iddoc - 1).ToString & ")  AND tipodoc<>3200 AND tipodoc<>5100")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("idordine=" & idord.ToString & " AND iddoc IN (" & iddoc.ToString & "," & (iddoc - 1).ToString & ") AND tipodoc<>3200 AND tipodoc<>5100")
                    If drs.Count > 0 Then
                        dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                        dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                        trova = True
                    End If
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("idordine=" & idord.ToString & " AND tipodoc<>3200 AND tipodoc<>5100")
                    If drs.Count > 0 Then
                        dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                        dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                        trova = True
                    End If
                End If
            Else
                drs = dt.Select("(cartellino='" & carte & "' OR cartellino_r='" & carte & "') AND iddoc=" & iddoc.ToString & " AND tipodoc<>3200 AND tipodoc<>5100")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("idordine=" & idord.ToString & " AND iddoc=" & iddoc.ToString & " AND tipodoc<>3200 AND tipodoc<>5100")
                    If drs.Count > 0 Then
                        dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                        dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                        trova = True
                    End If
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("idordine=" & idord.ToString & " AND tipodoc<>3200 AND tipodoc<>5100")
                    If drs.Count > 0 Then
                        dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                        dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                        trova = True
                    End If
                End If
            End If
            If trova = False Then
                'ricerca nello storico
                If ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")) = 1800 Then
                    drs = dtSto.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                    If trova = False Then
                        'ricerca x ordine
                        drs = dtSto.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                        If drs.Count > 0 Then
                            dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                            dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                            trova = True
                        End If
                    End If

                Else
                    drs = dtSto.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                    If trova = False Then
                        'ricerca x ordine
                        drs = dtSto.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                        If drs.Count > 0 Then
                            dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                            dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                            trova = True
                        End If
                    End If

                End If
            End If
            If trova = True And dr.Item("utente_gestione").ToString.ToLower = "marketplaces" Then
                drs = dtmarketp.Select("id_pagamento='" & dr.Item("condpag").ToString & "'")
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("tipo_pagamento")
                End If

            End If
        Next
        For Each dr As DataRow In tabSc.Rows
            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordcli"), Integer)
            drs = tabSconti.Select("iddoc=" & iddoc.ToString & " AND cartellino='" & carte & "' AND tipodoc=11000")
            If drs.Count > 0 Then
                dr.Item("sconto_voucher") = drs(0).Item("sconto_totale")
            End If
            trova = False
            drs = dt.Select("(cartellino='" & carte & "' OR cartellino_r='" & carte & "') AND iddoc=" & iddoc.ToString & " AND tipodoc=3200")
            If drs.Count > 0 Then
                trova = True
                dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
            End If
            If trova = False Then
                'ricerca x ordine e doc
                drs = dt.Select("idordine=" & idord.ToString & " AND iddoc=" & iddoc.ToString & " AND tipodoc=3200")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
            End If
            If trova = False Then
                'ricerca x  doc
                drs = dt.Select("idordine=" & idord.ToString & " AND tipodoc=3200")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
            End If

            If trova = False Then
                'ricerca nello storico
                drs = dtSto.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    trova = True
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                End If
                If trova = False Then
                    'ricerca x ordine e doc
                    drs = dtSto.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                End If

            End If
            If trova = True And dr.Item("utente_gestione").ToString.ToLower = "marketplaces" Then
                drs = dtmarketp.Select("id=" & dr.Item("idmarketplace").ToString)
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("tipo_pagamento")
                End If
            End If
        Next
        For Each dr As DataRow In tabCo.Rows
            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordine"), Integer)
            trova = False
            drs = dt.Select("(cartellino='" & carte & "' OR cartellino_r='" & carte & "') AND iddoc=" & iddoc.ToString & " AND tipodoc=5100")
            If drs.Count > 0 Then
                trova = True
                dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
            End If
            If trova = False Then
                'ricerca x ordine
                drs = dt.Select("idordine=" & idord.ToString & " AND iddoc=" & iddoc.ToString & " AND tipodoc=5100")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
            End If
            If trova = False Then
                'ricerca x ordine
                drs = dt.Select("idordine=" & idord.ToString & " AND tipodoc=5100")
                If drs.Count > 0 Then
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                    trova = True
                End If
            End If
            If trova = False Then
                drs = dtSto.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    trova = True
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dtSto.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                End If
            End If
        Next

        Esegui_Elaborazione_Tabella_Statistica(tabFt, tabSc, tabCo)


        Return dtricavi
    End Function

    Private Function Iparts_Tipi_Vendita() As String
        Dim ret As String = ""
        Dim tipi As New List(Of String)
        tipi.Add("DDT+Fattura")
        tipi.Add("DDT+Scontrino")
        tipi.Add("Fattura")
        tipi.Add("Fattura giornaliera riepilogativa")
        tipi.Add("Fattura proforma")
        tipi.Add("Nota di credito")
        tipi.Add("Scontrino")
        tipi.Add("Scontrino reso")
        tipi.Add("DDT tentata vendita")

        For Each t As String In tipi
            If Not Cls_GF.Vuoto(ret) Then ret &= ","
            ret &= "'" & t & "'"
        Next
        Return ret
    End Function


    Public Function Ricava_Dettaglio_Utenti_Ricavi_da_Tab_Storico(ByVal azienda As String, ByVal da_data$, ByVal a_data$, ByVal filtro_clifor$) As DataTable
        Dim qs As String
        Dim dt As DataTable

        Dim tabSc As DataTable
        Dim tabFt As DataTable
        Dim tabCo As DataTable

        Dim tabSconti As DataTable

        Dim da_data_prec As String

        da_data_prec = Cls_GF.Data_Stringa(Date.Parse(da_data).AddMonths(-4))

        Dim tipiDocVendita As String = Iparts_Tipi_Vendita()

        Dim dtfull As DataTable

        Dim myDB As New ClsDatabase(False)

        Dim dtregsedi As DataTable
        Dim dtmarketp As DataTable
        qs = "SELECT sede,registro FROM GruppoPollini.dbo.RegistriSedi"
        dtregsedi = myDB.Leggi_Query(qs)

        qs = "SELECT id,tipo_pagamento,id_pagamento,metodo_pagamento FROM Webs.dbo._Marketplace"
        dtmarketp = myDB.Leggi_Query(qs)

        qs = "SELECT * FROM GruppoPollini.dbo.[export_csv_iparts_ordini]  "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "data_emissione", da_data, a_data)
        qs &= " ORDER BY id_riga "
        dt = myDB.Leggi_Query(qs)

        qs = "SELECT * FROM GruppoPollini.dbo.[export_csv_iparts_ordini]  "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "data_emissione", da_data_prec, a_data)
        qs &= " ORDER BY id_riga "

        dtfull = myDB.Leggi_Query(qs)

        Dim dtuffi As DataTable
        qs = "SELECT idordine,tipodoc,dtadoc,cartellino,cartellino_r,nomeutente_iparts,utente as utente_emissione,iddoc,idutente_iparts FROM GruppoPollini.dbo.DocDettaglioUtenti "
        qs &= " WHERE dtadoc>" & Cls_GF.Scrivi_Data_Query(myDB, a_data)
        qs &= " ORDER BY id "
        dtuffi = myDB.Leggi_Query(qs)


        'dt.Columns.Add("numdoc", Type.GetType("System.String"))
        'dt.Columns.Add("datadoc", Type.GetType("System.String"))
        'dt.Columns.Add("clifor", Type.GetType("System.String"))
        'dt.Columns.Add("ragsoc", Type.GetType("System.String"))

        'dt.Columns.Add("importo", Type.GetType("System.Double"))

        Dim suffissoDB$ = "[" & azienda & "].dbo."

        qs = "SELECT T.condpag, isnull(H.metodo,0) AS metodopag, T.iddoc,T.nrdoc,T.regiva, T.dtadoc,T.clifor,C.ragsoc,R.articolo,R.descri,R.cntprt,R.unmis,R.quantita,R.valunit,R.imponibile,R.codiva,isnull(I.aliquota,0) as aliquota,T.tipodoc,R.idordcli "
        qs &= " FROM " & suffissoDB & ClsDatabase.DOCTESTA & " AS T INNER JOIN " & suffissoDB & ClsDatabase.DOCRIGHE & " AS R ON T.iddoc = R.iddoc "
        qs &= " LEFT JOIN " & suffissoDB & ClsDatabase.CFANAGRA & " AS C ON C.clifor = T.clifor AND C.tipoclifor=3211264 "
        qs &= " left join " & suffissoDB & ClsDatabase.IVA & " as i on i.CodIVA=r.CodIVA "
        qs &= " LEFT JOIN " & suffissoDB & ClsDatabase.CONDPAG & " AS H ON H.condpag = T.condpag "
        qs &= " WHERE R.imponibile<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.dtadoc", da_data, a_data)
        qs &= " and r.Articolo not in ('AC','','-','acconto') "
        qs &= " AND T.tipodoc IN (1100,1200,1300,1800) "
        qs &= " AND R.cntprt LIKE '55%' "
        tabFt = myDB.Leggi_Query(qs)
        tabFt.Columns.Add("sconto_voucher", Type.GetType("System.Double"))
        tabFt.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabFt.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))
        tabFt.Columns.Add("sede", Type.GetType("System.String"))

        qs = "SELECT P.idMarketplace, T.idscontrino as iddoc,T.nr_prog as nrdoc, F.sede, T.data_emissione as dtadoc,'' AS clifor,'' AS ragsoc,R.articolo,R.descri,R.cntprt,'NR' AS unmis,R.quantita,R.valunit,R.lordo,R.codiva,R.aliquota,T.annullato,T.per_reso,R.idordcli,R.reparto,T.rif_storno,T.dta_storno "
        qs &= " FROM " & suffissoDB & ClsDatabase.SCONTRINI_TESTA & " AS T INNER JOIN " & suffissoDB & ClsDatabase.SCONTRINI_RIGHE & " AS R ON T.idscontrino = R.idscontrino "
        qs &= " LEFT JOIN " & suffissoDB & ClsDatabase.SCONTRINI_FISCA & " AS F ON F.idscontrino = T.idscontrino AND F.scontrino_annullamento=0 "
        qs &= " INNER JOIN " & suffissoDB & ClsDatabase.SCONTRINI_PAGAMENTO & " AS P ON P.idscontrino = T.idscontrino "

        qs &= " WHERE R.lordo<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.data_emissione", da_data, a_data)
        qs &= " and r.Articolo not in ('SC','AC','','-','acconto') "
        qs &= " AND R.cntprt LIKE '55%' "
        tabSc = myDB.Leggi_Query(qs)
        tabSc.Columns.Add("sconto_voucher", Type.GetType("System.Double"))
        tabSc.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabSc.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))


        qs = "SELECT cartellino,prezzo,netto,sconto_totale,tipodoc,iddoc FROM " & suffissoDB & "PromozioniSconti "
        tabSconti = myDB.Leggi_Query(qs)

        'l'importo del Co è già al netto del voucher
        qs = "SELECT T.id AS iddoc,D.riferimento as nrdoc,D.tipo_altro AS tipodoc_storno, T.data as dtadoc, R.codice as articolo, R.descrizione as descri, R.qta as quantita, R.importo, R.iva, R.idordine, R.lordo_voucher, R.sconto_totale_voucher,R.nuovo "
        qs &= " FROM " & suffissoDB & "CorrOnLineTesta AS T INNER JOIN " & suffissoDB & "CorrOnLineRighe AS R ON T.id = R.id "
        qs &= " LEFT JOIN " & suffissoDB & "CorrOnLineDocum AS D ON D.id = T.id "
        qs &= " WHERE R.importo<>0 "
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.data", da_data, a_data)
        qs &= " AND R.codice NOT IN ('','-') "
        tabCo = myDB.Leggi_Query(qs)
        tabCo.Columns.Add("utente_gestione", Type.GetType("System.String"))
        tabCo.Columns.Add("idutente_gestione", Type.GetType("System.Int32"))
        myDB.Finalizza_e_Chiudi_Connessione()

        Dim trova As Boolean
        Dim drs() As DataRow
        Dim carte As String
        Dim iddoc As Long
        Dim idord As Integer

        Dim dttt As DataTable

        For Each dr As DataRow In tabFt.Rows
            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordcli"), Integer)
            drs = tabSconti.Select("iddoc=" & iddoc.ToString & " AND cartellino='" & carte & "' AND tipodoc<>11000")
            If drs.Count > 0 Then
                dr.Item("sconto_voucher") = drs(0).Item("sconto_totale")
            End If

            If dr.Item("regiva").ToString = "VEN-ECO" Then
                dr.Item("sede") = "ECOMMERCE"
            Else
                drs = dtregsedi.Select("registro='" & dr.Item("regiva").ToString & "'")
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("sede")
                End If
            End If


            trova = False

            If ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")) = 1800 Then
                drs = dt.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                    trova = True
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                End If

            Else
                drs = dt.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                    trova = True
                End If
                If trova = False Then
                    'ricerca x ordine
                    drs = dt.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                End If

            End If
            If trova = False Then
                If ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")) = 1800 Then
                    drs = dtfull.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                    If trova = False Then
                        'ricerca x ordine
                        drs = dtfull.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                        If drs.Count > 0 Then
                            dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                            dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                            trova = True
                        End If
                    End If
                End If
            End If
            If trova = True And dr.Item("utente_gestione").ToString.ToLower = "marketplaces" Then
                drs = dtmarketp.Select("id_pagamento='" & dr.Item("condpag").ToString & "'")
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("tipo_pagamento")
                Else
                    'cerca per metodo
                    drs = dtmarketp.Select("metodo_pagamento=" & dr.Item("metodopag").ToString)
                    If drs.Count = 1 Then
                        dr.Item("sede") = drs(0).Item("tipo_pagamento")
                    Else
                        If drs.Count > 1 Then
                            'marketplace generico
                            dr.Item("sede") = "Altro"
                            'qs = "select top(1) sede from StatisticaRicaviUtenti where articolo='" & ClsScriviCampi.Scrivi_Text(carte) & "' and imponibile_netto>0 "
                            'qs &= " ORDER BY dtadoc "
                            'dttt = myDB.Leggi_Query(qs)
                            'If dttt.Rows.Count > 0 Then
                            '    dr.Item("sede") = dttt.Rows(0).Item("sede")
                            'End If
                        End If
                    End If
                End If
            End If

        Next
        For Each dr As DataRow In tabSc.Rows

            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordcli"), Integer)
            drs = tabSconti.Select("iddoc=" & iddoc.ToString & " AND cartellino='" & carte & "' AND tipodoc=11000")
            If drs.Count > 0 Then
                dr.Item("sconto_voucher") = drs(0).Item("sconto_totale")
            End If
            trova = False
            drs = dt.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
            If drs.Count > 0 Then
                trova = True
                dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                dr.Item("utente_gestione") = drs(0).Item("nome_utente")
            End If
            If trova = False Then
                'ricerca x ordine e doc
                drs = dt.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                    trova = True
                End If
            End If
            If trova = False Then
                If ClsLeggiCampi.Leggi_Inte(dr.Item("per_reso")) = True Then
                    drs = dtfull.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
                    If drs.Count > 0 Then
                        dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                        dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                        trova = True
                    End If
                    If trova = False Then
                        'ricerca x ordine
                        drs = dtfull.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                        If drs.Count > 0 Then
                            dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                            dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                            trova = True
                        End If
                    End If
                End If
            End If
            If trova = True And dr.Item("utente_gestione").ToString.ToLower = "marketplaces" Then
                drs = dtmarketp.Select("id=" & dr.Item("idmarketplace").ToString)
                If drs.Count > 0 Then
                    dr.Item("sede") = drs(0).Item("tipo_pagamento")
                End If
            End If

        Next
        For Each dr As DataRow In tabCo.Rows
            carte = dr.Item("articolo").ToString
            iddoc = CType(dr.Item("iddoc"), Long)
            idord = CType(dr.Item("idordine"), Integer)
            trova = False
            drs = dt.Select("(cartellino='" & carte & "' OR cartellino_originale='" & carte & "') AND tipo_documento IN (" & tipiDocVendita & ")")
            If drs.Count > 0 Then
                trova = True
                dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                dr.Item("utente_gestione") = drs(0).Item("nome_utente")
            End If
            If trova = False Then
                'ricerca x ordine
                drs = dt.Select("id_ordine=" & idord.ToString & " AND tipo_documento IN (" & tipiDocVendita & ")")
                If drs.Count > 0 Then
                    dr.Item("idutente_gestione") = drs(0).Item("utente_creazione")
                    dr.Item("utente_gestione") = drs(0).Item("nome_utente")
                    trova = True
                End If
            End If
            If trova = False Then
                'cerca in tabella dati successivi

                drs = dtuffi.Select("(cartellino='" & carte & "' OR cartellino_r='" & carte & "') ")
                If drs.Count > 0 Then
                    trova = True
                    dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                    dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                End If

                If trova = False Then
                    'ricerca x ordine
                    drs = dtuffi.Select("idordine=" & idord.ToString)
                    If drs.Count > 0 Then
                        dr.Item("utente_gestione") = drs(0).Item("nomeutente_iparts")
                        dr.Item("idutente_gestione") = drs(0).Item("idutente_iparts")
                        trova = True
                    End If
                End If
            End If
        Next



        Esegui_Elaborazione_Tabella_Statistica(tabFt, tabSc, tabCo)


        Return dtricavi
    End Function

    Private Sub Esegui_Elaborazione_Tabella_Statistica(ByRef tabFt As DataTable, ByRef tabSc As DataTable, ByRef tabCo As DataTable)

        Dim sconto_voucher As Decimal
        Dim sconto_voucher_imponibile As Decimal
        Dim imponibile_contabile As Decimal
        Dim aliquota As Decimal
        Dim negativo As Boolean
        For Each dr As DataRow In tabFt.Rows
            With dtricavi.Rows.Add
                .Item("iddoc") = dr.Item("iddoc")
                If ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")) = 1800 Then
                    .Item("tipodoc") = "NC"
                    .Item("reso_ann") = True
                    negativo = True
                Else
                    .Item("tipodoc") = "FT"
                    .Item("reso_ann") = False
                    negativo = False
                End If
                .Item("nrdoc") = dr.Item("nrdoc")
                .Item("registro") = dr.Item("regiva")
                .Item("dtadoc") = dr.Item("dtadoc")
                .Item("clifor") = dr.Item("clifor")
                .Item("ragsoc") = dr.Item("ragsoc")
                .Item("articolo") = dr.Item("articolo")
                .Item("descri") = dr.Item("descri")
                .Item("cntprt") = dr.Item("cntprt")
                .Item("unmis") = dr.Item("unmis")
                .Item("quantita") = dr.Item("quantita")
                .Item("valunit") = dr.Item("valunit")
                .Item("codiva") = dr.Item("codiva")
                .Item("aliquota") = dr.Item("aliquota")
                .Item("imponibile") = dr.Item("imponibile")
                .Item("sede") = dr.Item("sede")
                .Item("lordo") = 0
                imponibile_contabile = ClsLeggiCampi.Leggi_Decimal(dr.Item("imponibile"))
                sconto_voucher = ClsLeggiCampi.Leggi_Decimal(dr.Item("sconto_voucher"))
                .Item("sconto_voucher") = sconto_voucher
                aliquota = ClsLeggiCampi.Leggi_Decimal(dr.Item("aliquota"))
                If aliquota > 0 Then

                    sconto_voucher = Math.Round(sconto_voucher / (1 + (aliquota / 100)), 2, MidpointRounding.AwayFromZero)
                    imponibile_contabile = imponibile_contabile - sconto_voucher
                Else
                    If ClsLeggiCampi.Leggi_Text(dr.Item("codiva")) = "RMG" Then
                        'iva margine scorpora imponibile
                        imponibile_contabile = Cls_Calcoli_Importi.Scorpora_Iva_Margine(imponibile_contabile - sconto_voucher, Cls_Variabili.ALIQUOTA_DEFAULT)
                    Else
                        imponibile_contabile -= sconto_voucher
                    End If
                End If

                If negativo = True Then imponibile_contabile = -imponibile_contabile

                .Item("imponibile_netto") = Math.Round(imponibile_contabile, 2, MidpointRounding.AwayFromZero)
                .Item("ordine") = dr.Item("idordcli")
                .Item("utente_gestione") = dr.Item("utente_gestione")
                .Item("idutente_gestione") = dr.Item("idutente_gestione")

            End With
        Next


        Dim reparto As Integer
        For Each dr As DataRow In tabSc.Rows
            With dtricavi.Rows.Add
                .Item("iddoc") = dr.Item("iddoc")
                If ClsLeggiCampi.Leggi_Bool(dr.Item("per_reso")) = True Then
                    .Item("tipodoc") = "RESO"
                    .Item("reso_ann") = True
                    negativo = True
                Else
                    .Item("tipodoc") = "SC"
                    .Item("reso_ann") = False
                    negativo = False
                End If
                .Item("nrdoc") = dr.Item("nrdoc")
                .Item("sede") = dr.Item("sede")
                .Item("registro") = "CORS"
                .Item("dtadoc") = dr.Item("dtadoc")
                .Item("clifor") = dr.Item("clifor")
                .Item("ragsoc") = dr.Item("ragsoc")
                .Item("articolo") = dr.Item("articolo")
                .Item("descri") = dr.Item("descri")
                .Item("cntprt") = dr.Item("cntprt")
                .Item("unmis") = dr.Item("unmis")
                .Item("quantita") = dr.Item("quantita")
                .Item("valunit") = dr.Item("valunit")
                .Item("codiva") = dr.Item("codiva")
                .Item("aliquota") = dr.Item("aliquota")
                .Item("imponibile") = 0
                .Item("lordo") = dr.Item("lordo")
                reparto = ClsLeggiCampi.Leggi_Inte(dr.Item("reparto"))
                imponibile_contabile = ClsLeggiCampi.Leggi_Decimal(dr.Item("lordo"))
                sconto_voucher = ClsLeggiCampi.Leggi_Decimal(dr.Item("sconto_voucher"))
                .Item("sconto_voucher") = sconto_voucher
                aliquota = ClsLeggiCampi.Leggi_Decimal(dr.Item("aliquota"))
                If aliquota > 0 Then
                    imponibile_contabile -= sconto_voucher
                    imponibile_contabile = Math.Round(imponibile_contabile / (1 + (aliquota / 100)), 2, MidpointRounding.AwayFromZero)

                Else
                    If reparto = 1 Or reparto = 3 Then
                        'iva margine scorpora imponibile
                        imponibile_contabile = Cls_Calcoli_Importi.Scorpora_Iva_Margine(imponibile_contabile - sconto_voucher, Cls_Variabili.ALIQUOTA_DEFAULT)
                    Else
                        imponibile_contabile -= sconto_voucher
                    End If
                End If

                If negativo = True Then imponibile_contabile = -imponibile_contabile

                .Item("imponibile_netto") = Math.Round(imponibile_contabile, 2, MidpointRounding.AwayFromZero)
                .Item("ordine") = dr.Item("idordcli")
                .Item("utente_gestione") = dr.Item("utente_gestione")
                .Item("idutente_gestione") = dr.Item("idutente_gestione")
            End With
            If ClsLeggiCampi.Leggi_Bool(dr.Item("annullato")) = True Then
                With dtricavi.Rows.Add
                    .Item("iddoc") = dr.Item("iddoc")
                    .Item("tipodoc") = "ANN"
                    .Item("reso_ann") = True
                    negativo = True
                    .Item("nrdoc") = dr.Item("rif_storno")
                    .Item("registro") = "CORS"
                    .Item("sede") = dr.Item("sede")
                    .Item("dtadoc") = dr.Item("dta_storno")
                    .Item("clifor") = dr.Item("clifor")
                    .Item("ragsoc") = dr.Item("ragsoc")
                    .Item("articolo") = dr.Item("articolo")
                    .Item("descri") = dr.Item("descri")
                    .Item("cntprt") = dr.Item("cntprt")
                    .Item("unmis") = dr.Item("unmis")
                    .Item("quantita") = dr.Item("quantita")
                    .Item("valunit") = dr.Item("valunit")
                    .Item("codiva") = dr.Item("codiva")
                    .Item("aliquota") = dr.Item("aliquota")
                    .Item("imponibile") = 0
                    .Item("lordo") = ClsLeggiCampi.Leggi_Decimal(dr.Item("lordo"))
                    reparto = ClsLeggiCampi.Leggi_Inte(dr.Item("reparto"))
                    imponibile_contabile = ClsLeggiCampi.Leggi_Decimal(dr.Item("lordo"))
                    sconto_voucher = ClsLeggiCampi.Leggi_Decimal(dr.Item("sconto_voucher"))
                    .Item("sconto_voucher") = sconto_voucher
                    aliquota = ClsLeggiCampi.Leggi_Decimal(dr.Item("aliquota"))
                    If aliquota > 0 Then
                        imponibile_contabile -= sconto_voucher
                        imponibile_contabile = Math.Round(imponibile_contabile / (1 + (aliquota / 100)), 2, MidpointRounding.AwayFromZero)

                    Else
                        If reparto = 1 Or reparto = 3 Then
                            'iva margine scorpora imponibile
                            imponibile_contabile = Cls_Calcoli_Importi.Scorpora_Iva_Margine(imponibile_contabile - sconto_voucher, Cls_Variabili.ALIQUOTA_DEFAULT)
                        Else
                            imponibile_contabile -= sconto_voucher
                        End If
                    End If

                    If negativo = True Then imponibile_contabile = -imponibile_contabile

                    .Item("imponibile_netto") = Math.Round(imponibile_contabile, 2, MidpointRounding.AwayFromZero)
                    .Item("ordine") = dr.Item("idordcli")
                    .Item("utente_gestione") = dr.Item("utente_gestione")
                    .Item("idutente_gestione") = dr.Item("idutente_gestione")
                End With
            End If
        Next

        Dim nuovo As Integer

        For Each dr As DataRow In tabCo.Rows
            With dtricavi.Rows.Add
                .Item("iddoc") = dr.Item("iddoc")
                .Item("tipodoc") = "CORR"
                .Item("nrdoc") = dr.Item("nrdoc")
                .Item("registro") = "CORON"
                .Item("dtadoc") = dr.Item("dtadoc")
                .Item("clifor") = ""
                .Item("ragsoc") = ""
                .Item("sede") = "ECOMMERCE"
                .Item("articolo") = dr.Item("articolo")
                .Item("descri") = dr.Item("descri")
                If nuovo = 0 Or nuovo = 2 Then
                    .Item("cntprt") = "5500000100"
                Else
                    .Item("cntprt") = "5510000100"
                End If

                .Item("unmis") = "NR"
                .Item("quantita") = dr.Item("quantita")
                .Item("valunit") = 0
                .Item("codiva") = ""
                .Item("aliquota") = dr.Item("iva")
                .Item("imponibile") = 0
                If ClsLeggiCampi.Leggi_Decimal(dr.Item("lordo_voucher")) > 0 Then
                    .Item("lordo") = dr.Item("lordo_voucher")
                Else
                    .Item("lordo") = dr.Item("importo")
                End If
                nuovo = ClsLeggiCampi.Leggi_Inte(dr.Item("nuovo"))
                imponibile_contabile = ClsLeggiCampi.Leggi_Decimal(dr.Item("importo"))
                sconto_voucher = ClsLeggiCampi.Leggi_Decimal(dr.Item("sconto_totale_voucher"))
                .Item("sconto_voucher") = sconto_voucher
                aliquota = ClsLeggiCampi.Leggi_Decimal(dr.Item("iva"))
                If aliquota > 0 Then

                    imponibile_contabile = Math.Round(imponibile_contabile / (1 + (aliquota / 100)), 2, MidpointRounding.AwayFromZero)

                Else
                    If nuovo = 0 Then
                        'iva margine scorpora imponibile
                        imponibile_contabile = Cls_Calcoli_Importi.Scorpora_Iva_Margine(imponibile_contabile, Cls_Variabili.ALIQUOTA_DEFAULT)
                    End If
                End If



                .Item("imponibile_netto") = Math.Round(imponibile_contabile, 2, MidpointRounding.AwayFromZero)
                .Item("ordine") = dr.Item("idordine")
                .Item("utente_gestione") = dr.Item("utente_gestione")
                .Item("idutente_gestione") = dr.Item("idutente_gestione")

            End With
        Next


    End Sub



End Class
