<%@ Page Language="VB" AutoEventWireup="true" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="Newtonsoft.Json" %>

<script runat="server">

    Protected Structure FiltroRichiesta
        Dim apiKey As String
        Dim dbAzienda As String
        Dim nrCorrispettivo As Integer
        Dim pesoPreventivato As Double?
        Dim dettaglioPesi As StrutturaImballo

    End Structure

    Protected Structure StrutturaImballo
        Dim carta As Double?
        Dim plastica As Double?
        Dim ferro As Double?
        Dim legno As Double?
        Dim spugna As Double?
    End Structure

    Protected Structure StrutturaRisposta
        Dim esito As Integer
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
            xx.nrCorrispettivo = "92829"
            xx.pesoPreventivato = 100
            xx.dettaglioPesi = New StrutturaImballo With
                {.carta = 0.1, .legno = 0}
            jsonFiltro = Newtonsoft.Json.JsonConvert.SerializeObject(xx)

        End If

        If Cls_GF.Vuoto(jsonFiltro) Then

            Esito(0, "Richiesta non valida - parametri non acquisiti", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim req As New FiltroRichiesta
        Try
            req = Newtonsoft.Json.JsonConvert.DeserializeObject(Of FiltroRichiesta)(jsonFiltro)
        Catch ex As Newtonsoft.Json.JsonException

            Esito(0, "Richiesta non valida - parametri non validi", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End Try

        If req.apiKey <> Cls_Costanti.ApiKey Then
            Esito(0, "Autorizzazione negata", Net.HttpStatusCode.Unauthorized)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        If req.nrCorrispettivo = 0 Then

            Esito(0, "numero corrispettivo non valorizzato", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        Dim somma_pesi As Double
        If req.dettaglioPesi.carta.HasValue Then somma_pesi += req.dettaglioPesi.carta.Value
        If req.dettaglioPesi.legno.HasValue Then somma_pesi += req.dettaglioPesi.legno.Value
        If req.dettaglioPesi.plastica.HasValue Then somma_pesi += req.dettaglioPesi.plastica.Value
        If req.dettaglioPesi.spugna.HasValue Then somma_pesi += req.dettaglioPesi.spugna.Value
        If req.dettaglioPesi.ferro.HasValue Then somma_pesi += req.dettaglioPesi.ferro.Value

        somma_pesi = Math.Round(somma_pesi, 2)

        If somma_pesi = 0 Then
            Esito(0, "nessun peso imballo presente", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        If Cls_GF.Vuoto(req.dbAzienda) Then req.dbAzienda = "Pollini"

        Dim myDB As New ClsDatabase(req.dbAzienda, False)
        'ricerca nr corrispettivo
        Dim qs As String
        Dim dt As DataTable
        Dim idcorrispettivo As Integer = 0
        qs = "SELECT id FROM [" & req.dbAzienda & "].dbo.CorrOnLineDocum "
        qs &= " WHERE riferimento='" & req.nrCorrispettivo.ToString & "'"
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
            idcorrispettivo = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("id"))
        End If

        If idcorrispettivo = 0 Then
            Esito(0, "numero corrispettivo non trovato", Net.HttpStatusCode.BadRequest)
            Cls_GF.ResponseEnd()
            Exit Sub
        End If

        'registra pesi

        myDB = Nothing
        myDB = New ClsDatabase("GruppoPollini", True)

        'se c'è già elimina il dato
        qs = "DELETE FROM DocImballaggi WHERE iddoc=" & idcorrispettivo.ToString
        myDB.Scrivi_Query(qs)
        If myDB.Esito = True Then

            qs = "INSERT INTO DocImballaggi (iddoc,tipodoc,nomefile,peso,carta,plastica,spugna,ferro,legno) "
            qs &= " VALUES ("
            qs &= idcorrispettivo.ToString & ","
            qs &= "5100,"
            qs &= "'-',"
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.pesoPreventivato.GetValueOrDefault(0)) & ","
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.dettaglioPesi.carta.GetValueOrDefault(0)) & ","
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.dettaglioPesi.plastica.GetValueOrDefault(0)) & ","
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.dettaglioPesi.spugna.GetValueOrDefault(0)) & ","
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.dettaglioPesi.ferro.GetValueOrDefault(0)) & ","
            qs &= Cls_GF.Scrivi_Double_Query(myDB, req.dettaglioPesi.legno.GetValueOrDefault(0))
            qs &= ")"
            myDB.Scrivi_Query(qs)
        End If

        If myDB.Finalizza_e_Chiudi_Connessione = True Then
            Esito(1, "", Net.HttpStatusCode.OK)
        Else
            Esito(0, "errore salvataggio - " & Cls_Variabili.ERRORE_QUERY, Net.HttpStatusCode.InternalServerError)
        End If

        Cls_GF.ResponseEnd()

    End Sub

    Protected Sub Esito(ByVal esito As Integer, ByVal errori As String, ByVal code As System.Net.HttpStatusCode)
        If esito = 1 Then
            code = Net.HttpStatusCode.OK
        End If

        Dim settings As New JsonSerializerSettings With {
.NullValueHandling = NullValueHandling.Ignore,
.Formatting = Formatting.Indented
}

        Dim resp As New StrutturaRisposta
        resp.esito = esito
        resp.errori = errori
        Response.StatusCode = code
        Response.Write(Newtonsoft.Json.JsonConvert.SerializeObject(resp, settings))
    End Sub


</script>