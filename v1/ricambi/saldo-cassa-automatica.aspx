<%@ Page Language="VB" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="Newtonsoft.Json" %>

<script runat="server">
    Protected Structure FiltroRichiesta
        Dim apiKey As String
        Dim idCassa As Integer
        Dim data As String 'YYYY-MM-DD
    End Structure

    Protected Structure StrutturaResponse
        Dim esito As Integer
        Dim orario As String
        Dim totale As Decimal
        Dim saldo_recycler As Decimal
        Dim dettaglio_recycler As String
        Dim saldo_stacker As Decimal
        Dim dettaglio_stacker As String
        Dim errori As String
    End Structure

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
            xx.idCassa = 1
            xx.data = "2026-12-18"
            jsonFiltro = Newtonsoft.Json.JsonConvert.SerializeObject(xx)

        End If

        If Cls_GF.Vuoto(jsonFiltro) Then
            EsitoKO("Richiesta non valida - filtro richiesta non acquisito", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim dta_rif As String


        Dim req As New FiltroRichiesta
        Try
            req = Newtonsoft.Json.JsonConvert.DeserializeObject(Of FiltroRichiesta)(jsonFiltro)
        Catch ex As Newtonsoft.Json.JsonException
            EsitoKO("Richiesta non valida - filtro richiesta non valido - " & ex.Message.ToString, Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub

        End Try

        If req.apiKey <> Cls_Costanti.ApiKey Then
            EsitoKO("Autorizzazione negata", Net.HttpStatusCode.Unauthorized)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        If req.idCassa = 0 Then
            EsitoKO("idCassa non presente o non valido", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        dta_rif = If(Not Cls_GF.Vuoto(req.data), Cls_GF.Converti_Data_AAAAMMGG_a_DataITA(req.data), Cls_GF.Data_Stringa(Date.Today))
        If Cls_GF.Vuoto(dta_rif) Then
            EsitoKO("Data riferimento non valido", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim qs As String
        Dim dt As DataTable

        Dim piva$ = ""
        Dim cfis$ = ""


        Dim myDB As New ClsDatabase(False)

        qs = "SELECT saldo, total_stacker, total_recycler, detail_recycler, detail_stacker, ora FROM Webs.dbo._CasseLog "
        qs &= " WHERE idcassa=" & req.idCassa.ToString
        qs &= " AND " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "data", dta_rif, dta_rif)
        qs &= " ORDER BY data DESC, ora DESC "
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()


        Dim resp As New StrutturaResponse
        If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
            resp.esito = 1
            With dt.Rows(0)
                resp.orario = ClsLeggiCampi.Leggi_Text(.Item("ora"))
                resp.totale = ClsLeggiCampi.Leggi_Decimal(.Item("saldo"))
                resp.saldo_stacker = ClsLeggiCampi.Leggi_Decimal(.Item("total_stacker"))
                resp.saldo_recycler = ClsLeggiCampi.Leggi_Decimal(.Item("total_recycler"))
                resp.dettaglio_stacker = ClsLeggiCampi.Leggi_Text(.Item("detail_stacker"))
                resp.dettaglio_recycler = ClsLeggiCampi.Leggi_Text(.Item("detail_recycler"))
            End With

        Else
            resp.esito = 0
            resp.totale = 0
            resp.orario = "nessun dato presente per la richiesta"
            resp.saldo_recycler = 0
            resp.saldo_stacker = 0
            resp.dettaglio_recycler = ""
            resp.dettaglio_stacker = ""
        End If

        resp.errori = ""


        Dim settings As New JsonSerializerSettings With {
.NullValueHandling = NullValueHandling.Ignore,
.Formatting = Formatting.Indented
}
        Response.ContentType = "application/json"

        Response.Write(Newtonsoft.Json.JsonConvert.SerializeObject(resp, settings))
        Cls_GF.ResponseEnd()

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
        Response.Write(Newtonsoft.Json.JsonConvert.SerializeObject(resp, settings))
    End Sub

</script>
