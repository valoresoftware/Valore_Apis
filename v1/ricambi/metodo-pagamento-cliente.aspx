<%@ Page Language="VB" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="Newtonsoft.Json" %>

<script runat="server">
    Protected Structure FiltroRichiesta
        Dim apiKey As String
        Dim idCliente As Integer
    End Structure

    Protected Structure StrutturaResponse
        Dim esito As Integer
        Dim idPagamento As String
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
            xx.idCliente = 173218
            jsonFiltro = Newtonsoft.Json.JsonConvert.SerializeObject(xx)

        End If

        If Cls_GF.Vuoto(jsonFiltro) Then
            EsitoKO("Richiesta non valida - filtro richiesta non acquisito", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If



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

        If req.idCliente = 0 Then
            EsitoKO("idCliente non presente o non valido", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim qs As String
        Dim dt As DataTable

        Dim piva$ = ""
        Dim cfis$ = ""

        Dim myDBs As New ClsDBIparts(False)
        qs = "SELECT p_iva,cod_fiscale FROM valoresync.clienti WHERE id=" & req.idCliente.ToString
        dt = myDBs.Leggi_Query(qs)
        myDBs.Finalizza_e_Chiudi_Connessione()
        If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
            With dt.Rows(0)
                piva = ClsLeggiCampi.Leggi_Text(.Item("p_iva"))
                cfis = ClsLeggiCampi.Leggi_Text(.Item("cod_fiscale"))
            End With
        Else
            EsitoKO("Riferimento cliente non presente in tabella sync", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim myDB As New ClsDatabase("Pollini", False)

        If Not Cls_GF.Vuoto(piva) Then
            qs = "SELECT clifor,condpag FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(piva) & "' AND disattivo=0 AND tipoclifor=3211264 "
            dt = myDB.Leggi_Query(qs)
        Else
            qs = "SELECT clifor,condpag FROM CFAnagra WHERE partiva IN ('','-') AND codfisc='" & ClsScriviCampi.Scrivi_Text(cfis) & "' AND disattivo=0 AND tipoclifor=3211264 "
            dt = myDB.Leggi_Query(qs)
        End If

        Dim resp As New StrutturaResponse
        If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
            resp.esito = 1
            resp.idPagamento = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("condpag"))

        Else
            resp.esito = 1
            resp.idPagamento = ""
        End If

        resp.errori = ""


        Dim settings As New JsonSerializerSettings With {
.NullValueHandling = NullValueHandling.Ignore,
.Formatting = Formatting.Indented
}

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

