Imports DocumentFormat.OpenXml.EMMA
Imports DocumentFormat.OpenXml.Office2010.PowerPoint
Imports DocumentFormat.OpenXml.Office2013.PowerPoint
Imports System.Globalization

Imports System.Data

Public Class Cls_Analisi_Statistica_Ordini_Aree_Competenza
    Public Const Doc_OCL% = 10000
    Public Const Doc_OFO% = 11000
    Public Const Doc_OFC% = 12000
    Public Const Doc_OFF% = 13000

    Public Const TipoPNota% = 3000
    Public Const RifeDDT% = 25009
    Public Const RifeORD% = 25005

    Private Function Ritorna_dTipologia_Ordine(ByVal idtipologia%) As String
        Select Case idtipologia
            Case 1
                Return "Contratto"
            Case Else
                Return "Ord.di Acquisto"
        End Select
    End Function

    Public Function Ritorna_Tabella_Analisi_Statistica(ByVal azienda$, ByVal fornitore$, ByVal area$, ByVal da_data$, ByVal a_data$, ByVal tipodoc As Integer) As DataTable

        Dim dt As New DataTable

        Dim colonne As New List(Of String) From
            {"Azienda,String",
            "IdOrdine,Int32",
            "Numero,String",
            "Tipologia,String",
            "Fornitore,String",
            "RagSociale,String",
            "DataConf,DateTime",
            "Area,String",
            "Approvatore,String",
            "ValoreOrdine,Double",
            "IdDdt,Int32",
            "NrDdt,String",
            "DataDdt,DateTime",
            "ValoreDDT,Double",
            "idFattura,Int32",
            "NrFattura,String",
            "DataFattura,DateTime",
            "ValoreFattura,Double"}


        Cls_GF.Crea_Struttura_Dt_da_ListaColonne(dt, colonne)

        'dati ordini

        Dim filtroDaData As String
        Dim filtroAData As String

        filtroAData = Cls_GF.Data_Stringa(Date.Now.Date)
        filtroDaData = "01/01/2025"

        Dim aziende As New List(Of String)

        If Cls_GF.Vuoto(azienda) Then
            'tutte le aziende
            Dim myFun As New Cls_Aziende
            aziende = myFun.Ritorna_Elenco
        Else
            aziende.Add(azienda)
        End If

        Dim myDB As New ClsDatabase(False)
        Dim qs As String
        Dim dto As DataTable
        Dim dtd As DataTable
        Dim dtf As DataTable
        Dim dtfGen As DataTable
        Dim dtapp As DataTable
        Dim dtriford_ddt As DataTable = Nothing
        Dim dtriford_fat As DataTable = Nothing
        Dim dtrifddt_fat As DataTable = Nothing
        Dim idddt As Integer
        Dim drs() As DataRow
        Dim trova As Boolean
        Dim passa_valore As Boolean
        Dim riga_valore As Integer
        Dim dtanag As DataTable = Nothing

        For Each az As String In aziende

            dtriford_ddt = Nothing
            dtriford_fat = Nothing
            dtrifddt_fat = Nothing

            'anag fornitori
            qs = "SELECT '" & az & "' AS azienda,clifor,ragsoc FROM [" & az & "].dbo.CFAnagra WHERE tipoclifor=3211265 "
            If dtanag Is Nothing Then
                dtanag = myDB.Leggi_Query(qs)
            Else
                dtanag.Merge(myDB.Leggi_Query(qs))
            End If

            'ordini
            qs = "SELECT t.idordfor,t.dtaordfor,t.fornitore,t.tipologia,t.nsrif,t.utente_approvatore,t.nrorfoest,t.esaurita "
            qs &= ", ROUND(SUM(r.imponibile),2) AS valoreordine "
            qs &= " FROM [" & az & "].dbo.OfoTesta AS T INNER JOIN [" & az & "].dbo.OfoRighe AS R ON T.idordfor = R.idordfor "
            qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.dtaordfor", filtroDaData, filtroAData)
            qs &= " GROUP BY t.idordfor,t.dtaordfor,t.fornitore,t.tipologia,t.nsrif,t.utente_approvatore,t.nrorfoest,t.esaurita "
            dto = myDB.Leggi_Query(qs)


            'ricerca ddt
            qs = "SELECT t.iddoc,t.dataDDT,t.clifor,t.numDDT "
            qs &= ", ROUND(SUM(r.imponibile),2) AS valoreddt "
            qs &= " FROM [" & az & "].dbo.DocAcq AS T INNER JOIN [" & az & "].dbo.DocAcqRighe AS R ON T.iddoc = R.iddoc "
            qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.dataDDT", filtroDaData, filtroAData)
            qs &= " GROUP BY t.iddoc,t.dataDDT,t.clifor,t.numDDT "
            dtd = myDB.Leggi_Query(qs)


            'ricerca fatture 
            'con aree associate
            qs = "SELECT i.nrdoc,i.dtadoc,t.dtacomp,i.clifor,i.idpnota,isnull(a.area,'') As area,round(sum(a.importo),2) AS valorefattura "
            qs &= " FROM [" & az & "].dbo.PNIva AS I "
            qs &= " INNER JOIN [" & az & "].dbo.PNota AS T ON T.idpnota = I.idpnota "
            qs &= " INNER JOIN [" & az & "].dbo.PNAree AS A ON A.idpnota = I.idpnota "
            qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "I.dtadoc", filtroDaData, filtroAData)
            qs &= " GROUP BY i.nrdoc,i.dtadoc,t.dtacomp,i.clifor,i.idpnota,a.area "
            dtf = myDB.Leggi_Query(qs)

            'generale
            qs = "SELECT i.nrdoc,i.dtadoc,t.dtacomp,i.clifor,i.idpnota,round(sum(i.totimpon),2) AS valorefattura "
            qs &= " FROM [" & az & "].dbo.PNIva AS I "
            qs &= " INNER JOIN [" & az & "].dbo.PNota AS T ON T.idpnota = I.idpnota "
            qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "I.dtadoc", filtroDaData, filtroAData)
            qs &= " GROUP BY i.nrdoc,i.dtadoc,t.dtacomp,i.clifor,i.idpnota "
            dtfGen = myDB.Leggi_Query(qs)

            'gestione riferimenti

            Dim riga As Integer
            Dim idordine As Integer
            Dim idfattura As Integer


            qs = "SELECT idordine,iddocrif,nrdocrif,dtadocrif,sum(qtarif) as totqta FROM [" & az & "].dbo.OrdRif WHERE tipodoc=" & Doc_OFO.ToString
            qs &= " AND TipoDocRif=1600 "
            qs &= " group by idordine,iddocrif,nrdocrif,dtadocrif "
            dtapp = myDB.Leggi_Query(qs)
            dtriford_ddt = dtapp.Clone
            'ddt associati ad ordini
            For Each dr As DataRow In dto.Rows
                idordine = ClsLeggiCampi.Leggi_Inte(dr.Item("idordfor"))
                drs = dtapp.Select("idordine=" & idordine.ToString)
                For Each drr As DataRow In drs
                    dtriford_ddt.Rows.Add(drr.ItemArray)
                Next
            Next



            'ddt associati ad ordini
            'For Each dr As DataRow In dto.Rows
            '    idordine = ClsLeggiCampi.Leggi_Inte(dr.Item("idordfor"))
            '    qs = "SELECT * FROM [" & az & "].dbo.OrdRif WHERE tipodoc=" & Doc_OFO.ToString
            '    qs &= " AND TipoDocRif=1600 "
            '    qs &= " AND idordine=" & idordine.ToString
            '    If dtriford_ddt Is Nothing Then
            '        dtriford_ddt = myDB.Leggi_Query(qs)
            '    Else
            '        dtriford_ddt.Merge(myDB.Leggi_Query(qs))
            '    End If

            'Next

            'fatture associate a ddt
            qs = "SELECT * FROM [" & az & "].dbo.DocRif WHERE tipodoc=" & TipoPNota.ToString
            qs &= " AND TipoDocRif=" & RifeDDT
            dtapp = myDB.Leggi_Query(qs)
            dtrifddt_fat = dtapp.Clone
            For Each dr As DataRow In dtfGen.Rows
                idfattura = ClsLeggiCampi.Leggi_Inte(dr.Item("idpnota"))
                drs = dtapp.Select("iddoc=" & idfattura.ToString)
                For Each drr As DataRow In drs
                    dtrifddt_fat.Rows.Add(drr.ItemArray)
                Next
            Next

            'fatture associate a ddt
            'For Each dr As DataRow In dtf2.Rows
            '    idfattura = ClsLeggiCampi.Leggi_Inte(dr.Item("idpnota"))
            '    qs = "SELECT * FROM [" & az & "].dbo.DocRif WHERE tipodoc=" & TipoPNota.ToString
            '    qs &= " AND TipoDocRif=" & RifeDDT
            '    qs &= " AND iddoc=" & idfattura.ToString
            '    If dtrifddt_fat Is Nothing Then
            '        dtrifddt_fat = myDB.Leggi_Query(qs)
            '    Else
            '        dtrifddt_fat.Merge(myDB.Leggi_Query(qs))
            '    End If

            'Next

            'fatture associate a ordini
            qs = "SELECT * FROM [" & az & "].dbo.DocRif WHERE tipodoc=" & TipoPNota.ToString
            qs &= " AND TipoDocRif=" & RifeORD
            dtapp = myDB.Leggi_Query(qs)
            dtriford_fat = dtapp.Clone
            For Each dr As DataRow In dtfGen.Rows
                idfattura = ClsLeggiCampi.Leggi_Inte(dr.Item("idpnota"))
                drs = dtapp.Select("iddoc=" & idfattura.ToString)
                For Each drr As DataRow In drs
                    dtriford_fat.Rows.Add(drr.ItemArray)
                Next
            Next

            'fatture associate a ordini
            'For Each dr As DataRow In dtf2.Rows
            '    idfattura = ClsLeggiCampi.Leggi_Inte(dr.Item("idpnota"))
            '    qs = "SELECT * FROM [" & az & "].dbo.DocRif WHERE tipodoc=" & TipoPNota.ToString
            '    qs &= " AND TipoDocRif=" & RifeORD
            '    qs &= " AND iddoc=" & idfattura.ToString
            '    If dtriford_fat Is Nothing Then
            '        dtriford_fat = myDB.Leggi_Query(qs)
            '    Else
            '        dtriford_fat.Merge(myDB.Leggi_Query(qs))
            '    End If

            'Next


            'CREAZIONE DELLA TABELLA GENERALE
            Dim rifddt() As DataRow
            Dim riford() As DataRow

            'ordini
            For Each dr As DataRow In dto.Rows
                With dt.Rows.Add
                    .Item("azienda") = az
                    .Item("idordine") = dr.Item("idordfor")
                    .Item("numero") = dr.Item("nrorfoest")
                    .Item("tipologia") = Ritorna_dTipologia_Ordine(ClsLeggiCampi.Leggi_Inte(dr.Item("tipologia")))
                    .Item("fornitore") = dr.Item("fornitore")
                    .Item("area") = dr.Item("nsrif")
                    .Item("dataconf") = dr.Item("dtaordfor")
                    .Item("area") = dr.Item("nsrif")
                    .Item("approvatore") = dr.Item("utente_approvatore")
                    .Item("valoreordine") = dr.Item("valoreordine")
                    .Item("idddt") = 0
                    .Item("idfattura") = 0

                End With
            Next

            'ddt
            For Each dr As DataRow In dtd.Rows
                idddt = ClsLeggiCampi.Leggi_Inte(dr.Item("iddoc"))

                If idddt = 482348 Then
                    Dim debug As Integer
                    debug = 1
                End If

                'ricerca ordini riferimento
                If dtriford_ddt IsNot Nothing Then
                    drs = dtriford_ddt.Select("iddocrif=" & idddt.ToString)
                    If drs.Count = 0 Then
                        'aggiungi riga DDT
                        With dt.Rows.Add
                            .Item("azienda") = az
                            .Item("idddt") = dr.Item("iddoc")
                            .Item("dataddt") = dr.Item("dataDDT")
                            .Item("fornitore") = dr.Item("clifor")
                            .Item("nrddt") = dr.Item("numDDT")
                            .Item("valoreddt") = dr.Item("valoreDDT")
                            .Item("idfattura") = 0
                        End With
                    Else
                        For i% = 0 To drs.Count - 1
                            If i = 0 Then
                                'aggiungi sulla riga dell'ordine
                                rifddt = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idddt=0 AND azienda='" & az & "'")
                                If rifddt.Count > 0 Then
                                    With rifddt(0)
                                        .Item("idddt") = dr.Item("iddoc")
                                        .Item("dataddt") = dr.Item("dataDDT")
                                        .Item("fornitore") = dr.Item("clifor")
                                        .Item("nrddt") = dr.Item("numDDT")
                                        .Item("valoreddt") = dr.Item("valoreDDT")

                                    End With
                                Else
                                    rifddt = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idddt<>" & drs(i).Item("iddocrif").ToString & " AND azienda='" & az & "'")
                                    If rifddt.Count > 0 Then
                                        With dt.Rows.Add(rifddt(0).ItemArray)
                                            .Item("valoreordine") = 0
                                            .Item("idddt") = dr.Item("iddoc")
                                            .Item("dataddt") = dr.Item("dataDDT")
                                            .Item("fornitore") = dr.Item("clifor")
                                            .Item("nrddt") = dr.Item("numDDT")
                                            .Item("valoreddt") = dr.Item("valoreDDT")

                                        End With
                                    End If

                                End If
                            Else
                                'aggiungi nuova riga con rif. ordine 
                                rifddt = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idddt=0 AND azienda='" & az & "'")
                                If rifddt.Count > 0 Then
                                    With rifddt(0)
                                        .Item("idddt") = dr.Item("iddoc")
                                        .Item("dataddt") = dr.Item("dataDDT")
                                        .Item("fornitore") = dr.Item("clifor")
                                        .Item("nrddt") = dr.Item("numDDT")
                                        .Item("valoreddt") = 0

                                    End With
                                Else
                                    rifddt = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idddt<>" & drs(i).Item("iddocrif").ToString & " AND azienda='" & az & "'")
                                    If rifddt.Count > 0 Then
                                        If rifddt.Count = 1 Then
                                            passa_valore = True
                                        Else
                                            passa_valore = True

                                            For j% = 1 To rifddt.Count - 1
                                                If ClsLeggiCampi.Leggi_Decimal(rifddt(j).Item("valoreordine")) > 0 Then
                                                    passa_valore = False
                                                    Exit For
                                                End If
                                            Next
                                        End If


                                        With dt.Rows.Add(rifddt(0).ItemArray)
                                            .Item("valoreordine") = 0
                                            .Item("idddt") = dr.Item("iddoc")
                                            .Item("dataddt") = dr.Item("dataDDT")
                                            .Item("fornitore") = dr.Item("clifor")
                                            .Item("nrddt") = dr.Item("numDDT")
                                            '.Item("valoreddt") = dr.Item("valoreDDT")
                                            .Item("valoreddt") = 0 'passato sul record 0
                                        End With
                                    End If
                                End If



                            End If
                        Next
                    End If
                Else
                    'aggiungi riga DDT
                    With dt.Rows.Add
                        .Item("azienda") = az
                        .Item("idddt") = dr.Item("iddoc")
                        .Item("dataddt") = dr.Item("dataDDT")
                        .Item("fornitore") = dr.Item("clifor")
                        .Item("nrddt") = dr.Item("numDDT")
                        .Item("valoreddt") = dr.Item("valoreDDT")
                        .Item("idfattura") = 0
                        .Item("idordine") = 0
                    End With
                End If
            Next

            Dim rigaFt As Integer
            Dim drsa() As DataRow

            Dim dtnewRows As DataTable

            'fatture
            For Each dr As DataRow In dtfGen.Rows

                dtnewRows = Nothing

                idfattura = ClsLeggiCampi.Leggi_Inte(dr.Item("idpnota"))

                If idfattura = 1127601 And az = "Pollini" Then
                    Dim debug As Integer
                    debug = 1
                End If

                'ricerca associazione ddt
                If dtrifddt_fat IsNot Nothing Then
                    rifddt = dtrifddt_fat.Select("iddoc=" & idfattura.ToString)

                    If rifddt.Count = 0 Then

                        'cerca se c'è un rif. diretto all'ordine
                        riford = dtriford_fat.Select("iddoc=" & idfattura.ToString)
                        If riford.Count = 0 Then
                            'aggiungi riga fattura (solo se c'è un'associazione di un area pnota)
                            If dtf.Select("idpnota=" & idfattura.ToString).Count > 0 Then
                                With dt.Rows.Add
                                    .Item("azienda") = az
                                    .Item("idfattura") = dr.Item("idpnota")
                                    .Item("datafattura") = dr.Item("dtadoc")
                                    .Item("fornitore") = dr.Item("clifor")
                                    .Item("nrfattura") = dr.Item("nrdoc")
                                    .Item("valorefattura") = dr.Item("valorefattura")
                                    .Item("idddt") = 0
                                    .Item("idordine") = 0
                                End With
                            End If

                        Else
                            drs = dt.Select("idordine=" & riford(0).Item("iddocrif").ToString & " AND azienda='" & az & "'")

                            If drs.Count = 0 Then
                                'aggiungi riga fattura
                                If dtf.Select("idpnota=" & idfattura.ToString).Count > 0 Then
                                    With dt.Rows.Add
                                        .Item("azienda") = az
                                        .Item("idfattura") = dr.Item("idpnota")
                                        .Item("datafattura") = dr.Item("dtadoc")
                                        .Item("fornitore") = dr.Item("clifor")
                                        .Item("nrfattura") = dr.Item("nrdoc")
                                        .Item("valorefattura") = dr.Item("valorefattura")
                                        .Item("idddt") = 0
                                        .Item("idordine") = 0
                                    End With
                                End If

                            Else
                                For i% = 0 To drs.Count - 1
                                    If i = 0 Then
                                        riford = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idfattura=0 AND azienda='" & az & "'")
                                        If riford.Count > 0 Then
                                            With riford(0)
                                                .Item("idfattura") = dr.Item("idpnota")
                                                .Item("datafattura") = dr.Item("dtadoc")
                                                .Item("fornitore") = dr.Item("clifor")
                                                .Item("nrfattura") = dr.Item("nrdoc")
                                                .Item("valorefattura") = dr.Item("valorefattura")
                                            End With

                                        End If
                                    Else
                                        'aggiungi nuova riga con rif. ordine (senza valore)
                                        riford = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idfattura<>0 AND azienda='" & az & "'")
                                        If riford.Count > 0 Then
                                            With dt.Rows.Add(riford(0).ItemArray)
                                                .Item("idfattura") = dr.Item("idpnota")
                                                .Item("datafattura") = dr.Item("dtadoc")
                                                .Item("fornitore") = dr.Item("clifor")
                                                .Item("nrfattura") = dr.Item("nrdoc")
                                                .Item("valorefattura") = dr.Item("valorefattura")
                                            End With
                                        End If
                                    End If
                                Next
                            End If

                        End If
                    Else
                        rigaFt = 0
                        For Each drr As DataRow In rifddt

                            'debug
                            If drr.Item("iddocrif").ToString = "488586" Then
                                Dim debugx As Integer
                                debugx = 1
                            End If

                            drs = dt.Select("idddt=" & drr.Item("iddocrif").ToString & " AND azienda='" & az & "'")
                            If drs.Count > 0 Then
                                dtnewRows = dt.Clone
                                rigaFt += 1
                                For i% = 0 To drs.Count - 1
                                    With drs(i)

                                        'verifica se è associata l'area alla fattura
                                        If Cls_GF.Vuoto(.Item("area")) Then
                                            drsa = dtf.Select("idpnota=" & idfattura.ToString)
                                            If drsa.Count = 0 Then
                                                'non c'è area associata alla fattura (ne all'ordine)
                                                .Item("idfattura") = dr.Item("idpnota")
                                                .Item("datafattura") = dr.Item("dtadoc")
                                                .Item("fornitore") = dr.Item("clifor")
                                                .Item("nrfattura") = dr.Item("nrdoc")
                                                If rigaFt = 1 Then .Item("valorefattura") = dr.Item("valorefattura")

                                            Else
                                                If drsa.Count = 1 Then
                                                    .Item("idfattura") = dr.Item("idpnota")
                                                    .Item("datafattura") = dr.Item("dtadoc")
                                                    .Item("fornitore") = dr.Item("clifor")
                                                    .Item("nrfattura") = dr.Item("nrdoc")
                                                    .Item("area") = drsa(0).Item("area")
                                                    If rigaFt = 1 Then .Item("valorefattura") = drsa(0).Item("valorefattura")
                                                Else
                                                    For j% = 0 To drsa.Count - 1
                                                        If j > 0 Then
                                                            With dtnewRows.Rows.Add(.ItemArray)
                                                                .Item("valoreddt") = 0
                                                                .Item("idfattura") = dr.Item("idpnota")
                                                                .Item("datafattura") = dr.Item("dtadoc")
                                                                .Item("fornitore") = dr.Item("clifor")
                                                                .Item("nrfattura") = dr.Item("nrdoc")
                                                                .Item("area") = drsa(j).Item("area")
                                                                .Item("valorefattura") = drsa(j).Item("valorefattura")
                                                            End With
                                                        Else
                                                            .Item("idfattura") = dr.Item("idpnota")
                                                            .Item("datafattura") = dr.Item("dtadoc")
                                                            .Item("fornitore") = dr.Item("clifor")
                                                            .Item("nrfattura") = dr.Item("nrdoc")
                                                            .Item("area") = drsa(j).Item("area")
                                                            .Item("valorefattura") = drsa(j).Item("valorefattura")

                                                        End If

                                                    Next
                                                End If
                                            End If

                                        Else
                                            .Item("idfattura") = dr.Item("idpnota")
                                            .Item("datafattura") = dr.Item("dtadoc")
                                            .Item("fornitore") = dr.Item("clifor")
                                            .Item("nrfattura") = dr.Item("nrdoc")
                                            If rigaFt = 1 Then .Item("valorefattura") = dr.Item("valorefattura")
                                        End If

                                    End With
                                Next
                            Else
                                'aggiungi riga rif ddt-fattura (senza ordine)
                                'With dtnewRows.Rows.Add

                                '    .Item("azienda") = az
                                '    .Item("idddt") = dr.Item("iddoc")
                                '    .Item("dataddt") = dr.Item("dataDDT")
                                '    .Item("fornitore") = dr.Item("clifor")
                                '    .Item("nrddt") = dr.Item("numDDT")
                                '    .Item("valoreddt") = dr.Item("valoreDDT")
                                '    .Item("idfattura") = 0
                                '    .Item("idordine") = 0
                                'End With
                            End If
                        Next

                        'aggiungi le eventuali nuove righe x gestione associazione multipla aree fattura
                        Try
                            If dtnewRows IsNot Nothing Then
                                For Each drr As DataRow In dtnewRows.Rows
                                    dt.Rows.Add(drr.ItemArray)
                                Next
                            End If

                        Catch exx As Exception


                        End Try

                    End If

                Else
                    ''aggiungi riga fattura
                    'With dt.Rows.Add
                    '    .Item("azienda") = az
                    '    .Item("idfattura") = dr.Item("idpnota")
                    '    .Item("datafattura") = dr.Item("dtadoc")
                    '    .Item("fornitore") = dr.Item("clifor")
                    '    .Item("nrfattura") = dr.Item("nrdoc")
                    '    .Item("valorefattura") = dr.Item("valorefattura")
                    '    .Item("idddt") = 0
                    'End With
                End If
                'ricerca ass diretta ordini
                If dtriford_fat IsNot Nothing Then
                    drs = dtriford_fat.Select("iddoc=" & idfattura.ToString)

                    If drs.Count > 0 Then

                        drs = dt.Select("idordine=" & drs(0).Item("iddocrif").ToString & " AND azienda='" & az & "'")

                        If drs.Count > 0 Then
                            For i% = 0 To drs.Count - 1
                                If i = 0 Then
                                    riford = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idfattura=0 AND azienda='" & az & "'")
                                    If riford.Count > 0 Then
                                        With riford(0)
                                            .Item("idfattura") = dr.Item("idpnota")
                                            .Item("datafattura") = dr.Item("dtadoc")
                                            .Item("fornitore") = dr.Item("clifor")
                                            .Item("nrfattura") = dr.Item("nrdoc")
                                            .Item("valorefattura") = dr.Item("valorefattura")
                                        End With

                                    End If
                                Else
                                    'aggiungi nuova riga con rif. ordine (senza valore)
                                    riford = dt.Select("idordine=" & drs(i).Item("idordine").ToString & " AND idfattura<>0 AND azienda='" & az & "'")
                                    If riford.Count > 0 Then
                                        With dt.Rows.Add(riford(0).ItemArray)
                                            .Item("valoreordine") = 0
                                            .Item("idfattura") = dr.Item("idpnota")
                                            .Item("datafattura") = dr.Item("dtadoc")
                                            .Item("fornitore") = dr.Item("clifor")
                                            .Item("nrfattura") = dr.Item("nrdoc")
                                            .Item("valorefattura") = dr.Item("valorefattura")
                                        End With
                                    End If
                                End If
                            Next
                        End If

                        For i% = 0 To drs.Count - 1
                            With drs(i)
                                .Item("idfattura") = dr.Item("idpnota")
                                .Item("datafattura") = dr.Item("dtadoc")
                                .Item("fornitore") = dr.Item("clifor")
                                .Item("nrfattura") = dr.Item("nrdoc")
                                If i = 0 Then .Item("valorefattura") = dr.Item("valorefattura")
                            End With
                        Next
                    End If
                Else
                    'aggiungi riga fattura
                    'With dt.Rows.Add
                    '    .Item("azienda") = az
                    '    .Item("idfattura") = dr.Item("idpnota")
                    '    .Item("datafattura") = dr.Item("dtadoc")
                    '    .Item("fornitore") = dr.Item("clifor")
                    '    .Item("nrfattura") = dr.Item("nrdoc")
                    '    .Item("valorefattura") = dr.Item("valorefattura")
                    'End With
                End If
            Next
        Next
        myDB.Finalizza_e_Chiudi_Connessione()

        For Each dr As DataRow In dt.Rows
            drs = dtanag.Select("azienda='" & dr.Item("azienda").ToString & "' AND clifor='" & dr.Item("fornitore").ToString & "'")
            If drs.Count > 0 Then
                dr.Item("ragsociale") = drs(0).Item("ragsoc")
            End If

        Next

        'ordinamento
        Try
            dt = dt.Select("", "azienda,dataconf,idordine,dataddt,datafattura").CopyToDataTable
        Catch
        End Try

        Return dt

    End Function


End Class
