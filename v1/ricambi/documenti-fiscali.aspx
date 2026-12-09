<%@ Page Language="VB" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="Newtonsoft.Json" %>

<script runat="server">

    '=====================================================================================
    ' documenti-fiscali.aspx
    ' Elenco dei documenti fiscali collegati a ordine e/o cartellino, letti dalle righe dei
    ' documenti di Valore (compresi quelli emessi manualmente, fuori dal ciclo iParts):
    ' - scontrini: ScontriniRighe (articolo = cartellino, idordcli = ordine)
    '              + ScontriniRigheUtenti (rif_cartellino / cartellini_multiplo / ordine)
    ' - fatture/NC: DocRighe (Articolo = cartellino, IdOrdCli = ordine)
    '              + rif_seriale2 per le righe raggruppate
    ' - corrispettivi online: CorrOnLineRighe (codice = cartellino, idordine = ordine)
    '              + CorrOnLineOrdin (ordine); numero = CorrOnLineDocum.riferimento con tipo_altro=0
    '              corrispettivo trasformato: si aggiunge anche il documento fisico
    '              (CorrOnLineRighe.altro_doc / tipo_altro 1=scontrino, 3=fattura / id_altro)
    ' - ricerca per cartellino: si cercano il cartellino richiesto e i codici collegati
    '   (coppie cartellino / cartellino_r di GruppoPollini.dbo.DocDettaglioUtenti: nei resi
    '   in articolo c'è il codice temporaneo)
    ' Per ogni documento: iddoc, tipoDocumento, numeroDoc ("/" -> "-"), dataDoc, regiva/cassa,
    ' ordine/cartellini
    ' - scontrino annullato: "Scontrino di Vendita (Ann)" + "Scontrino di Annullamento"
    '   (numero/data = rif_storno/dta_storno, stesso iddoc)
    ' - scontrino fatturato in Valore: si aggiunge la fattura (DocRif 2000/25026)
    ' - regiva/cassa: registro IVA (fatture/NC) o CassaAnag.matricola (scontrini, da ScontriniFisca)
    ' - ordine/cartellini: richiesta con ordine (anche + cartellino) -> cartellini dell'ordine sul
    '   documento (codici temporanei dei resi convertiti nell'originale); richiesta per solo
    '   cartellino -> numero d'ordine della riga (univoco). I documenti collegati (annullamento, fattura da scontrino,
    '   documento da corrispettivo) ereditano i riferimenti del documento di origine.
    '=====================================================================================

    Private Const DOCRIF_TIPODOC_FATT As Integer = 2000          'Cls_Documenti_Riferimenti.TipoDoc_DOCRIF_Fatt
    Private Const DOCRIF_SCONTRINO_FATTURATO As Integer = 25026   'Cls_Documenti_Riferimenti.VRIFERIMENTI26
    Private Const TIPI_DOC_FISCALI As String = "1100,1200,1300,1800"   'fatture accompagnatorie/immediate/differite, NC
    Private Const CORR_ALTRO_SCONTRINO As Integer = 1            'CorrOnLineRighe.tipo_altro: chiuso da scontrino
    Private Const CORR_ALTRO_FATTURA As Integer = 3              'CorrOnLineRighe.tipo_altro: chiuso da fattura
    Private Const ANNI_RICERCA_RAGGRUPPATI As Integer = 2        'solo cartellino: righe raggruppate cercate negli ultimi N anni

    'prefissi chiave documento (scontrino / Doc / corrispettivo) per i riferimenti ordine/cartellini
    Private Const PRE_SCONTRINO As String = "S"
    Private Const PRE_DOC As String = "D"
    Private Const PRE_CORR As String = "C"

    'riferimenti ordine/cartellini per documento (chiave = prefisso + id)
    Private RIFERIMENTI As New Dictionary(Of String, List(Of String))

    Protected Structure FiltroRichiesta
        Dim apiKey As String
        Dim dbAzienda As String
        Dim ordine As Integer
        Dim cartellino As String
    End Structure

    Protected Structure StrutturaResponse
        Dim esito As Integer
        Dim documenti As List(Of DocumentoFiscale)
        Dim errori As String
    End Structure

    Protected Class DocumentoFiscale
        Public iddoc As Integer
        Public tipoDocumento As String
        Public numeroDoc As String
        Public dataDoc As String
        <JsonProperty("regiva/cassa")> Public regiva As String
        <JsonProperty("ordine/cartellini")> Public riferimenti As String
        <JsonIgnore> Public chiave As String
    End Class

    'documento "radice" (scontrino, fattura/NC, corrispettivo) con gli eventuali documenti collegati, per l'ordinamento
    Protected Class GruppoDocumenti
        Public data As Date
        Public id As Integer
        Public documenti As New List(Of DocumentoFiscale)
    End Class

    Protected Sub Page_Load(ByVal sender As Object, e As EventArgs)
        Response.Clear()
        Response.AppendHeader("Access-Control-Allow-Origin", "*")
        Response.AppendHeader("Access-Control-Allow-Methods", "GET, POST, PUT")

        Cls_GF.Carica_Variabili_Globali()

        Dim debug As Boolean = False

        Dim richiesta As String = ""
        Dim jsonFiltro As String = ""

        Try

            Using receiveStream As System.IO.Stream = Request.InputStream

                Using readStream As System.IO.StreamReader = New System.IO.StreamReader(receiveStream, Encoding.UTF8)

                    richiesta = readStream.ReadToEnd()
                End Using
            End Using
        Catch ex As Exception

        End Try

        jsonFiltro = richiesta

        If debug = True Then

            Dim xx As New FiltroRichiesta
            xx.apiKey = Cls_Costanti.ApiKey
            xx.ordine = 5033957
            xx.cartellino = ""
            jsonFiltro = Newtonsoft.Json.JsonConvert.SerializeObject(xx)

        End If

        If Cls_GF.Vuoto(jsonFiltro) Then
            EsitoKO("Richiesta non valida - filtro ricerca non acquisito", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim req As New FiltroRichiesta
        Try
            req = Newtonsoft.Json.JsonConvert.DeserializeObject(Of FiltroRichiesta)(jsonFiltro)
        Catch ex As Newtonsoft.Json.JsonException
            EsitoKO("Richiesta non valida - filtro ricerca non valido - " & ex.Message.ToString, Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End Try

        If req.apiKey <> Cls_Costanti.ApiKey Then
            EsitoKO("Autorizzazione negata", Net.HttpStatusCode.Unauthorized)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        If req.ordine = 0 And Cls_GF.Vuoto(req.cartellino) Then
            EsitoKO("Indicare almeno ordine o cartellino", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        If Cls_GF.Vuoto(req.dbAzienda) Then req.dbAzienda = "Pollini"
        If Not Cls_GF.Vuoto(req.cartellino) Then req.cartellino = req.cartellino.Trim

        Dim suff As String = "[" & req.dbAzienda & "].dbo."
        Dim myDB As New ClsDatabase(req.dbAzienda, False)

        Dim gruppi As New List(Of GruppoDocumenti)
        Dim id_fatture_da_scontrino As New List(Of Integer)

        Try
            '1) righe collegate a ordine/cartellino -> id documenti + riferimenti ordine/cartellini
            Dim codici As List(Of String) = Espandi_Cartellino(myDB, req.cartellino)

            Dim id_scontrini As List(Of Integer) = Elabora_Righe(Cerca_Scontrini(myDB, suff, req.ordine, codici), PRE_SCONTRINO, req.ordine, codici)
            Dim id_doc As List(Of Integer) = Elabora_Righe(Cerca_Documenti(myDB, suff, req.ordine, codici), PRE_DOC, req.ordine, codici)
            Dim id_corr As List(Of Integer) = Elabora_Righe(Cerca_Corrispettivi(myDB, suff, req.ordine, codici), PRE_CORR, req.ordine, codici)

            'ricerca per ordine: codici temporanei dei resi -> cartellino originale
            If req.ordine <> 0 Then
                Converti_Codici_Temporanei(myDB)
            End If

            'corrispettivi trasformati in documento fisico: anche il documento collegato
            If id_corr.Count > 0 Then
                Aggiungi_Documenti_da_Corrispettivi(myDB, suff, id_corr, id_scontrini, id_doc)
            End If

            '2) scontrini (+ annullamento + fattura da scontrino)
            If id_scontrini.Count > 0 Then
                Aggiungi_Scontrini(myDB, suff, id_scontrini, gruppi, id_fatture_da_scontrino)
            End If

            '3) fatture / NC (quelle già collegate a uno scontrino sono già nel suo gruppo)
            id_doc.RemoveAll(Function(x) id_fatture_da_scontrino.Contains(x))
            If id_doc.Count > 0 Then
                Aggiungi_Documenti(myDB, suff, id_doc, gruppi)
            End If

            '4) corrispettivi online
            If id_corr.Count > 0 Then
                Aggiungi_Corrispettivi(myDB, suff, id_corr, gruppi)
            End If

        Catch ex As Exception
            myDB.Finalizza_e_Chiudi_Connessione()
            EsitoKO("Errore lettura documenti - " & ex.Message.ToString, Net.HttpStatusCode.InternalServerError)
            Cls_GF.ResponseEnd()
            Exit Sub
        End Try

        myDB.Finalizza_e_Chiudi_Connessione()

        'ordine cronologico di emissione
        gruppi.Sort(Function(a, b)
                        Dim c As Integer = a.data.CompareTo(b.data)
                        If c = 0 Then c = a.id.CompareTo(b.id)
                        Return c
                    End Function)

        Dim resp As New StrutturaResponse
        resp.esito = 1
        resp.documenti = New List(Of DocumentoFiscale)
        For Each g As GruppoDocumenti In gruppi
            For Each d As DocumentoFiscale In g.documenti
                If RIFERIMENTI.ContainsKey(d.chiave) Then
                    d.riferimenti = String.Join(",", RIFERIMENTI(d.chiave).ToArray)
                Else
                    d.riferimenti = ""
                End If
                resp.documenti.Add(d)
            Next
        Next

        Scrivi_Risposta(resp)
        Cls_GF.ResponseEnd()

    End Sub

    '--- ricerca --------------------------------------------------------------------------
    ' Le query restituiscono una riga per riga documento: id, cart (codice in riga),
    ' elenco (cartellini raggruppati separati da virgola), ord (ordine).
    ' Con ordine in richiesta si filtra per ordine; l'eventuale cartellino è verificato in
    ' Elabora_Righe (così ordine/cartellini riporta tutti i cartellini dell'ordine sul documento).

    'codici da cercare: il cartellino richiesto + le coppie cartellino / cartellino_r di DocDettaglioUtenti
    '(resi: in articolo c'è il codice temporaneo, l'originale è in cartellino_r; i riferimenti
    'documentali di DocDettaglioUtenti non si usano: fanno fede Doc e Scontrini)
    Protected Function Espandi_Cartellino(ByRef myDB As ClsDatabase, ByVal cartellino As String) As List(Of String)
        Dim codici As New List(Of String)
        If Cls_GF.Vuoto(cartellino) Then Return codici
        codici.Add(cartellino)

        Dim qs As String
        Dim dt As DataTable
        Dim cart As String = ClsScriviCampi.Scrivi_Text(cartellino)
        'solo righe di reso (cartellino_r valorizzato): il filtro coincide con quello dell'indice
        'filtrato IX_DDU_resi, così la ricerca legge solo le righe di reso
        qs = "SELECT DISTINCT cartellino, cartellino_r FROM GruppoPollini.dbo.DocDettaglioUtenti "
        qs &= " WHERE cartellino_r IS NOT NULL AND cartellino_r<>'' AND cartellino_r<>'-' "
        qs &= " AND (cartellino='" & cart & "' OR cartellino_r='" & cart & "')"
        dt = myDB.Leggi_Query(qs)
        If dt IsNot Nothing Then
            For Each dr As DataRow In dt.Rows
                Aggiungi_Codice(codici, ClsLeggiCampi.Leggi_Text(dr.Item("cartellino")))
                Aggiungi_Codice(codici, ClsLeggiCampi.Leggi_Text(dr.Item("cartellino_r")))
            Next
        End If
        Return codici
    End Function

    Protected Function Cerca_Scontrini(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal ordine As Integer, ByVal codici As List(Of String)) As DataTable
        Dim qs As String

        'righe singole (indici su idordcli / articolo)
        qs = "SELECT idScontrino AS id, ISNULL(articolo,'') AS cart, '' AS elenco, ISNULL(idordcli,0) AS ord "
        qs &= " FROM " & suff & "ScontriniRighe WHERE 1=1 "
        If ordine <> 0 Then
            qs &= " AND idordcli=" & ordine.ToString
        Else
            qs &= " AND articolo IN (" & Lista_Testo_IN(codici) & ")"
        End If

        'righe raggruppate / riferimenti utente
        qs &= " UNION ALL SELECT idscontrino AS id, ISNULL(rif_cartellino,'') AS cart, ISNULL(cartellini_multiplo,'') AS elenco, ISNULL(ordine,0) AS ord "
        qs &= " FROM " & suff & "ScontriniRigheUtenti WHERE 1=1 "
        If ordine <> 0 Then
            qs &= " AND ordine=" & ordine.ToString
        Else
            qs &= " AND (rif_cartellino IN (" & Lista_Testo_IN(codici) & ") OR " & Condizione_Elenco("cartellini_multiplo", codici) & ")"
        End If

        Return myDB.Leggi_Query(qs)
    End Function

    Protected Function Cerca_Documenti(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal ordine As Integer, ByVal codici As List(Of String)) As DataTable
        Dim qs As String
        Dim campi As String = "SELECT R.IdDoc AS id, ISNULL(R.Articolo,'') AS cart, ISNULL(R.rif_seriale2,'') AS elenco, ISNULL(R.IdOrdCli,0) AS ord "

        If ordine <> 0 Then
            'indice su IdOrdCli
            qs = campi & " FROM " & suff & "DocRighe AS R "
            qs &= " INNER JOIN " & suff & "Doc AS T ON T.IdDoc = R.IdDoc "
            qs &= " WHERE R.IdOrdCli=" & ordine.ToString
            qs &= " AND T.TipoDoc IN (" & TIPI_DOC_FISCALI & ") "
        Else
            'solo cartellino: righe singole (indice su Articolo)
            qs = campi & " FROM " & suff & "DocRighe AS R "
            qs &= " INNER JOIN " & suff & "Doc AS T ON T.IdDoc = R.IdDoc "
            qs &= " WHERE R.Articolo IN (" & Lista_Testo_IN(codici) & ")"
            qs &= " AND T.TipoDoc IN (" & TIPI_DOC_FISCALI & ") "
            'righe raggruppate: ricerca testuale limitata agli ultimi anni (DocRighe non indicizzabile su rif_seriale2)
            qs &= " UNION ALL " & campi & " FROM " & suff & "Doc AS T "
            qs &= " INNER JOIN " & suff & "DocRighe AS R ON R.IdDoc = T.IdDoc "
            qs &= " WHERE T.DtaDoc>='" & Date.Today.AddYears(-ANNI_RICERCA_RAGGRUPPATI).ToString("yyyyMMdd") & "'"
            qs &= " AND T.TipoDoc IN (" & TIPI_DOC_FISCALI & ") "
            qs &= " AND R.rif_seriale2 LIKE '%,%' "
            qs &= " AND " & Condizione_Elenco("R.rif_seriale2", codici)
        End If

        Return myDB.Leggi_Query(qs)
    End Function

    Protected Function Cerca_Corrispettivi(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal ordine As Integer, ByVal codici As List(Of String)) As DataTable
        Dim qs As String

        qs = "SELECT id, ISNULL(codice,'') AS cart, '' AS elenco, ISNULL(idordine,0) AS ord FROM " & suff & "CorrOnLineRighe WHERE 1=1 "
        If ordine <> 0 Then
            qs &= " AND idordine=" & ordine.ToString
            'ordini collegati al corrispettivo
            qs &= " UNION ALL SELECT id, '' AS cart, '' AS elenco, ordine AS ord FROM " & suff & "CorrOnLineOrdin WHERE ordine=" & ordine.ToString
        Else
            qs &= " AND codice IN (" & Lista_Testo_IN(codici) & ")"
        End If

        Return myDB.Leggi_Query(qs)
    End Function

    'da righe (id, cart, elenco, ord) a elenco id documenti + riferimenti ordine/cartellini
    Protected Function Elabora_Righe(ByVal dt As DataTable, ByVal prefisso As String, ByVal ordine As Integer, ByVal codici As List(Of String)) As List(Of Integer)
        Dim lista As New List(Of Integer)
        If dt Is Nothing Then Return lista

        Dim cart_per_id As New Dictionary(Of Integer, List(Of String))
        Dim ord_per_id As New Dictionary(Of Integer, List(Of String))
        Dim id As Integer
        Dim ord As Integer

        For Each dr As DataRow In dt.Rows
            id = ClsLeggiCampi.Leggi_Inte(dr.Item("id"))
            If id <= 0 Then Continue For
            If cart_per_id.ContainsKey(id) = False Then
                cart_per_id.Add(id, New List(Of String))
                ord_per_id.Add(id, New List(Of String))
            End If

            Aggiungi_Codice(cart_per_id(id), ClsLeggiCampi.Leggi_Text(dr.Item("cart")))
            For Each c As String In ClsLeggiCampi.Leggi_Text(dr.Item("elenco")).Split(","c)
                Aggiungi_Codice(cart_per_id(id), c)
            Next

            ord = ClsLeggiCampi.Leggi_Inte(dr.Item("ord"))
            If ord > 0 Then Aggiungi_Codice(ord_per_id(id), ord.ToString)
        Next

        For Each kv As KeyValuePair(Of Integer, List(Of String)) In cart_per_id
            'ordine + cartellino: il documento deve contenere il cartellino (o un suo codice collegato)
            If ordine <> 0 AndAlso codici.Count > 0 Then
                If kv.Value.Exists(Function(c) codici.Contains(c)) = False Then Continue For
            End If

            lista.Add(kv.Key)
            If ordine <> 0 Then
                Aggiungi_Riferimenti(prefisso & kv.Key.ToString, kv.Value)
            ElseIf ord_per_id(kv.Key).Count > 0 Then
                'ricerca per cartellino: l'ordine è quello della riga (univoco per cartellino/documento)
                Aggiungi_Riferimenti(prefisso & kv.Key.ToString, ord_per_id(kv.Key).GetRange(0, 1))
            End If
        Next

        Return lista
    End Function

    'ricerca per ordine: nei resi in riga c'è il codice temporaneo -> cartellino originale (cartellino_r)
    Protected Sub Converti_Codici_Temporanei(ByRef myDB As ClsDatabase)
        Dim tutti As New List(Of String)
        For Each lst As List(Of String) In RIFERIMENTI.Values
            For Each c As String In lst
                If tutti.Contains(c) = False Then tutti.Add(c)
            Next
        Next
        If tutti.Count = 0 Then Exit Sub

        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT DISTINCT cartellino, cartellino_r FROM GruppoPollini.dbo.DocDettaglioUtenti "
        qs &= " WHERE cartellino_r IS NOT NULL AND cartellino_r<>'' AND cartellino_r<>'-' "
        qs &= " AND cartellino IN (" & Lista_Testo_IN(tutti) & ")"
        dt = myDB.Leggi_Query(qs)
        If dt Is Nothing OrElse dt.Rows.Count = 0 Then Exit Sub

        Dim originale As New Dictionary(Of String, String)
        For Each dr As DataRow In dt.Rows
            Dim temp As String = ClsLeggiCampi.Leggi_Text(dr.Item("cartellino")).Trim
            Dim orig As String = ClsLeggiCampi.Leggi_Text(dr.Item("cartellino_r")).Trim
            If temp <> orig AndAlso originale.ContainsKey(temp) = False Then originale.Add(temp, orig)
        Next

        For Each k As String In New List(Of String)(RIFERIMENTI.Keys)
            Dim convertiti As New List(Of String)
            For Each c As String In RIFERIMENTI(k)
                Aggiungi_Codice(convertiti, If(originale.ContainsKey(c), originale(c), c))
            Next
            RIFERIMENTI(k) = convertiti
        Next
    End Sub

    'righe del corrispettivo chiuse da un documento fisico (Cls_Corrispettivi_Online: altro_doc / tipo_altro / id_altro)
    Protected Sub Aggiungi_Documenti_da_Corrispettivi(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal id_corr As List(Of Integer),
                                                      ByRef id_scontrini As List(Of Integer), ByRef id_doc As List(Of Integer))
        Dim qs As String
        Dim dt As DataTable
        Dim id As Integer
        Dim idc As Integer

        qs = "SELECT DISTINCT id, tipo_altro, id_altro FROM " & suff & "CorrOnLineRighe "
        qs &= " WHERE id IN (" & Lista_IN(id_corr) & ") AND altro_doc=1 AND id_altro>0 "
        qs &= " AND tipo_altro IN (" & CORR_ALTRO_SCONTRINO.ToString & "," & CORR_ALTRO_FATTURA.ToString & ")"
        dt = myDB.Leggi_Query(qs)
        If dt Is Nothing Then Exit Sub

        For Each dr As DataRow In dt.Rows
            id = ClsLeggiCampi.Leggi_Inte(dr.Item("id_altro"))
            idc = ClsLeggiCampi.Leggi_Inte(dr.Item("id"))
            If ClsLeggiCampi.Leggi_Inte(dr.Item("tipo_altro")) = CORR_ALTRO_SCONTRINO Then
                If id_scontrini.Contains(id) = False Then id_scontrini.Add(id)
                Unisci_Riferimenti(PRE_CORR & idc.ToString, PRE_SCONTRINO & id.ToString)
            Else
                If id_doc.Contains(id) = False Then id_doc.Add(id)
                Unisci_Riferimenti(PRE_CORR & idc.ToString, PRE_DOC & id.ToString)
            End If
        Next
    End Sub

    '--- lettura documenti ----------------------------------------------------------------

    Protected Sub Aggiungi_Scontrini(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal id_scontrini As List(Of Integer),
                                     ByRef gruppi As List(Of GruppoDocumenti), ByRef id_fatture_da_scontrino As List(Of Integer))
        Dim qs As String
        Dim dt As DataTable
        Dim elenco_in As String = Lista_IN(id_scontrini)

        'casse di emissione (vendita/reso e annullamento): una sola lettura per tutti gli scontrini
        Dim cassa_vendita As New Dictionary(Of Integer, String)
        Dim cassa_annullo As New Dictionary(Of Integer, String)
        qs = "SELECT F.idscontrino, F.scontrino_annullamento, ISNULL(C.matricola,'') AS matricola "
        qs &= " FROM " & suff & "ScontriniFisca AS F LEFT JOIN " & suff & "CassaAnag AS C ON C.id = F.idcassa "
        qs &= " WHERE F.idscontrino IN (" & elenco_in & ")"
        dt = myDB.Leggi_Query(qs)
        If dt IsNot Nothing Then
            For Each dr As DataRow In dt.Rows
                Dim ids As Integer = ClsLeggiCampi.Leggi_Inte(dr.Item("idscontrino"))
                If ClsLeggiCampi.Leggi_Bool(dr.Item("scontrino_annullamento")) = True Then
                    cassa_annullo(ids) = ClsLeggiCampi.Leggi_Text(dr.Item("matricola"))
                Else
                    cassa_vendita(ids) = ClsLeggiCampi.Leggi_Text(dr.Item("matricola"))
                End If
            Next
        End If

        'scontrini fatturati in Valore (Cls_Scontrini.Ritorna_Se_Scontrino_Fatturato)
        Dim fatture As New Dictionary(Of Integer, DocumentoFiscale)
        qs = "SELECT R.iddocrif, D.iddoc, D.nrdoc, D.regiva, D.dtadoc, D.tipodoc "
        qs &= " FROM " & suff & "DocRif AS R INNER JOIN " & suff & "Doc AS D ON D.iddoc = R.iddoc "
        qs &= " WHERE R.iddocrif IN (" & elenco_in & ")"
        qs &= " AND R.tipodoc=" & DOCRIF_TIPODOC_FATT.ToString
        qs &= " AND R.tipodocrif=" & DOCRIF_SCONTRINO_FATTURATO.ToString
        qs &= " ORDER BY D.iddoc DESC "
        dt = myDB.Leggi_Query(qs)
        If dt IsNot Nothing Then
            For Each dr As DataRow In dt.Rows
                Dim ids As Integer = ClsLeggiCampi.Leggi_Inte(dr.Item("iddocrif"))
                If fatture.ContainsKey(ids) Then Continue For
                fatture.Add(ids, Nuovo_Documento_da_Doc(dr))
            Next
        End If

        'testate scontrini
        qs = "SELECT idScontrino, nr_prog, data_emissione, annullato, per_reso, rif_storno, dta_storno "
        qs &= " FROM " & suff & "ScontriniTesta WHERE idScontrino IN (" & elenco_in & ")"
        dt = myDB.Leggi_Query(qs)
        If dt Is Nothing Then Exit Sub

        For Each dr As DataRow In dt.Rows
            Dim g As New GruppoDocumenti
            Dim doc As New DocumentoFiscale

            doc.iddoc = ClsLeggiCampi.Leggi_Inte(dr.Item("idScontrino"))
            doc.chiave = PRE_SCONTRINO & doc.iddoc.ToString
            doc.tipoDocumento = "Scontrino di Vendita"
            doc.numeroDoc = Formatta_Numero(ClsLeggiCampi.Leggi_Text(dr.Item("nr_prog")))
            doc.dataDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("data_emissione"))
            doc.regiva = If(cassa_vendita.ContainsKey(doc.iddoc), cassa_vendita(doc.iddoc), "")

            g.id = doc.iddoc
            g.data = Leggi_Data(dr.Item("data_emissione"))
            g.documenti.Add(doc)

            If ClsLeggiCampi.Leggi_Bool(dr.Item("per_reso")) = True Then
                doc.tipoDocumento = "Scontrino di Reso"
            ElseIf ClsLeggiCampi.Leggi_Bool(dr.Item("annullato")) = True Then
                doc.tipoDocumento = "Scontrino di Vendita (Ann)"
                g.documenti.Add(New DocumentoFiscale With {
                    .iddoc = doc.iddoc,
                    .chiave = doc.chiave,
                    .tipoDocumento = "Scontrino di Annullamento",
                    .numeroDoc = Formatta_Numero(ClsLeggiCampi.Leggi_Text(dr.Item("rif_storno"))),
                    .dataDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("dta_storno")),
                    .regiva = If(cassa_annullo.ContainsKey(doc.iddoc), cassa_annullo(doc.iddoc), "")})
            End If

            If fatture.ContainsKey(doc.iddoc) Then
                Dim fatt As DocumentoFiscale = fatture(doc.iddoc)
                'la fattura eredita i riferimenti dello scontrino
                Unisci_Riferimenti(doc.chiave, fatt.chiave)
                'la stessa fattura può raccogliere più scontrini: la riporto una sola volta
                If id_fatture_da_scontrino.Contains(fatt.iddoc) = False Then
                    g.documenti.Add(fatt)
                    id_fatture_da_scontrino.Add(fatt.iddoc)
                End If
            End If

            gruppi.Add(g)
        Next
    End Sub

    Protected Sub Aggiungi_Documenti(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal id_doc As List(Of Integer), ByRef gruppi As List(Of GruppoDocumenti))
        Dim qs As String
        Dim dt As DataTable

        qs = "SELECT iddoc, nrdoc, regiva, dtadoc, tipodoc FROM " & suff & "Doc "
        qs &= " WHERE iddoc IN (" & Lista_IN(id_doc) & ") AND TipoDoc IN (" & TIPI_DOC_FISCALI & ")"
        dt = myDB.Leggi_Query(qs)
        If dt Is Nothing Then Exit Sub

        For Each dr As DataRow In dt.Rows
            Dim g As New GruppoDocumenti
            g.id = ClsLeggiCampi.Leggi_Inte(dr.Item("iddoc"))
            g.data = Leggi_Data(dr.Item("dtadoc"))
            g.documenti.Add(Nuovo_Documento_da_Doc(dr))
            gruppi.Add(g)
        Next
    End Sub

    Protected Sub Aggiungi_Corrispettivi(ByRef myDB As ClsDatabase, ByVal suff As String, ByVal id_corr As List(Of Integer), ByRef gruppi As List(Of GruppoDocumenti))
        Dim qs As String
        Dim dt As DataTable

        'tipo_altro=0: corrispettivo vero e proprio (numero in riferimento);
        'tipo_altro<>0: riferimento punta a un altro documento (fattura/scontrino), già trovato da Doc/Scontrini
        qs = "SELECT T.id, T.data, D.riferimento "
        qs &= " FROM " & suff & "CorrOnLineTesta AS T INNER JOIN " & suff & "CorrOnLineDocum AS D ON D.id = T.id AND D.tipo_altro=0 "
        qs &= " WHERE T.id IN (" & Lista_IN(id_corr) & ") AND ISNULL(T.eliminato,0)=0 "
        dt = myDB.Leggi_Query(qs)
        If dt Is Nothing Then Exit Sub

        For Each dr As DataRow In dt.Rows
            Dim g As New GruppoDocumenti
            Dim doc As New DocumentoFiscale
            doc.iddoc = ClsLeggiCampi.Leggi_Inte(dr.Item("id"))
            doc.chiave = PRE_CORR & doc.iddoc.ToString
            doc.tipoDocumento = "Corrispettivo"
            doc.numeroDoc = Formatta_Numero(ClsLeggiCampi.Leggi_Text(dr.Item("riferimento")))
            doc.dataDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("data"))
            doc.regiva = ""
            g.id = doc.iddoc
            g.data = Leggi_Data(dr.Item("data")).Date
            g.documenti.Add(doc)
            gruppi.Add(g)
        Next
    End Sub

    Protected Function Nuovo_Documento_da_Doc(ByVal dr As DataRow) As DocumentoFiscale
        Dim doc As New DocumentoFiscale
        doc.iddoc = ClsLeggiCampi.Leggi_Inte(dr.Item("iddoc"))
        doc.chiave = PRE_DOC & doc.iddoc.ToString
        doc.tipoDocumento = Descrizione_Tipo(ClsLeggiCampi.Leggi_Inte(dr.Item("tipodoc")))
        doc.numeroDoc = Formatta_Numero(ClsLeggiCampi.Leggi_Text(dr.Item("nrdoc")))
        doc.dataDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadoc"))
        doc.regiva = ClsLeggiCampi.Leggi_Text(dr.Item("regiva"))
        Return doc
    End Function

    '--- riferimenti ordine/cartellini ----------------------------------------------------

    Protected Sub Aggiungi_Riferimenti(ByVal chiave As String, ByVal valori As List(Of String))
        If RIFERIMENTI.ContainsKey(chiave) = False Then RIFERIMENTI.Add(chiave, New List(Of String))
        For Each v As String In valori
            Aggiungi_Codice(RIFERIMENTI(chiave), v)
        Next
    End Sub

    'il documento collegato eredita i riferimenti del documento di origine
    Protected Sub Unisci_Riferimenti(ByVal da_chiave As String, ByVal a_chiave As String)
        If RIFERIMENTI.ContainsKey(da_chiave) = False Then Exit Sub
        Aggiungi_Riferimenti(a_chiave, RIFERIMENTI(da_chiave))
    End Sub

    '--- utilità --------------------------------------------------------------------------

    Protected Sub Aggiungi_Codice(ByRef codici As List(Of String), ByVal codice As String)
        If codice Is Nothing Then Exit Sub
        codice = codice.Trim
        If Cls_GF.Vuoto(codice) OrElse codice = "-" Then Exit Sub
        If codici.Contains(codice) = False Then codici.Add(codice)
    End Sub

    'campo con elenco di cartellini separati da virgola: corrispondenza esatta su uno dei codici
    Protected Function Condizione_Elenco(ByVal campo As String, ByVal codici As List(Of String)) As String
        Dim parti As New List(Of String)
        For Each c As String In codici
            parti.Add("(',' + ISNULL(" & campo & ",'') + ',') LIKE '%," & ClsScriviCampi.Scrivi_Text(c) & ",%'")
        Next
        Return "(" & String.Join(" OR ", parti.ToArray) & ")"
    End Function

    Protected Function Lista_Testo_IN(ByVal codici As List(Of String)) As String
        Return String.Join(",", codici.ConvertAll(Function(c) "'" & ClsScriviCampi.Scrivi_Text(c) & "'").ToArray)
    End Function

    Protected Function Descrizione_Tipo(ByVal tipodoc As Integer) As String
        Select Case tipodoc
            Case 1100, 1200, 1300
                Return "Fattura"
            Case 1800
                Return "Nota Credito"
            Case Else
                Return "Altro"
        End Select
    End Function

    Protected Function Lista_IN(ByVal lista As List(Of Integer)) As String
        Return String.Join(",", lista.ConvertAll(Function(x) x.ToString).ToArray)
    End Function

    Protected Function Leggi_Data(ByVal valore As Object) As Date
        If valore Is Nothing OrElse IsDBNull(valore) Then Return Date.MinValue
        Return CDate(valore)
    End Function

    Protected Function Formatta_Numero(ByVal numero As String) As String
        If Cls_GF.Vuoto(numero) OrElse numero = "-" Then Return ""
        Return numero.Replace("/", "-")
    End Function

    Protected Sub Scrivi_Risposta(ByVal resp As StrutturaResponse)
        Dim settings As New JsonSerializerSettings With {
.NullValueHandling = NullValueHandling.Ignore,
.Formatting = Formatting.Indented
}
        Response.ContentType = "application/json"
        Response.Write(Newtonsoft.Json.JsonConvert.SerializeObject(resp, settings))
    End Sub

    Protected Sub EsitoKO(ByVal errori As String, ByVal code As System.Net.HttpStatusCode)
        Dim resp As New StrutturaResponse
        Dim settings As New JsonSerializerSettings With {
.NullValueHandling = NullValueHandling.Ignore,
.Formatting = Formatting.Indented
}
        resp.esito = 0
        resp.errori = errori
        Response.StatusCode = code
        Response.ContentType = "application/json"
        Response.Write(Newtonsoft.Json.JsonConvert.SerializeObject(resp, settings))
    End Sub
</script>
