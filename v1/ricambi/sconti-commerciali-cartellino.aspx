<%@ Page Language="VB" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="Newtonsoft.Json" %>

<script runat="server">

    Protected Structure FiltroRichiesta
        Dim apiKey As String
        Dim cartellino As String
    End Structure

    Protected Structure StrutturaResponse
        Dim esito As Integer
        Dim scontoPresente As Integer
        Dim elencoSconti As List(Of RiferimentoSconto)
        Dim errori As String
    End Structure

    Protected Structure RiferimentoSconto
        Dim scontoLordo As Double
        Dim codiceIva As String
        Dim nrDocumento As String
        Dim dataDocumento As String
        Dim eUnReso As Integer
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
            xx.cartellino = "AAA999BB"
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

        If Cls_GF.Vuoto(req.cartellino) Then
            EsitoKO("Codice cartellino non presente", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim qs As String
        Dim dt As DataTable
        Dim myDB As New ClsDatabase("GruppoPollini", False)
        qs = "SELECT codiva,sconto_lordo,nrdoc,regiva,dtadoc,e_un_reso,suffisso "
        qs &= " From GruppoPollini.dbo.VistaScontiCommercialiSuCartellini "
        qs &= " WHERE cartellino='" & ClsScriviCampi.Scrivi_Text(req.cartellino) & "'"
        qs &= " ORDER By dtadoc DESC "
        dt = myDB.Leggi_Query(qs)

        myDB.Finalizza_e_Chiudi_Connessione()

        Dim resp As New StrutturaResponse

        If dt.Rows.Count = 0 Then
            resp.esito = 1
            resp.scontoPresente = 0
            resp.elencoSconti = New List(Of RiferimentoSconto)
        Else
            Dim nrdoc As String = ""
            resp.esito = 1
            resp.scontoPresente = 1
            resp.elencoSconti = New List(Of RiferimentoSconto)
            For Each dr As DataRow In dt.Rows
                nrdoc = ClsLeggiCampi.Leggi_Text(dr.Item("nrdoc"))
                If Not Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("suffisso"))) Then
                    nrdoc &= "/" & ClsLeggiCampi.Leggi_Text(dr.Item("suffisso"))
                End If

                resp.elencoSconti.Add(New RiferimentoSconto With
                          {.codiceIva = ClsLeggiCampi.Leggi_Text(dr.Item("codiva")),
                          .dataDocumento = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadoc")),
                          .scontoLordo = ClsLeggiCampi.Leggi_Decimal(dr.Item("sconto_lordo")),
                          .eUnReso = If(ClsLeggiCampi.Leggi_Bool(dr.Item("e_un_reso")) = True, 1, 0),
                          .nrDocumento = nrdoc})

            Next
        End If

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