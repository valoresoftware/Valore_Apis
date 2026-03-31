Imports System.Data

Imports DocumentFormat.OpenXml.Office2010.PowerPoint
Imports DocumentFormat.OpenXml.Presentation
Imports DocumentFormat.OpenXml.Wordprocessing
Imports Org.BouncyCastle.Crypto
Imports sharpPDF.Collections
Imports System.CodeDom
Imports System.Runtime.InteropServices
Imports System.Security.Permissions
Imports System.Security.Policy
Imports System.Web.Services.Discovery

Public Class Cls_DocIA

    Public Const tipodoc_ddt$ = "ddt"
    Public Const tipodoc_ddtcterzi$ = "ddt_ct"
    Public Const tipodoc_officina$ = "ddt_officine"

    Private doc As Documento
    Private docct As DocumentoContoTerzi
    Public Class Trasporto
        Public Property numero_colli_totali As Integer?
        Public Property peso_totale As Double?
        Public Property trasportato_da As String
        Public Property targa_bisarca As String
    End Class

    Public Class Mittente
        Public Property ragione_sociale As String
        Public Property indirizzo As String
        Public Property partita_iva As String
    End Class

    Public Class Destinatario
        Public Property ragione_sociale As String
        Public Property indirizzo As String
        Public Property partita_iva As String
    End Class

    Public Class Intestazione
        Public Property numero_documento As String
        Public Property data_documento As String
        Public Property causale_trasporto As String
        Public Property trasporto As Trasporto
        Public Property mittente As Mittente
        Public Property destinatario As Destinatario
    End Class

    Public Class Articoli
        Public Property codice_prodotto As String
        Public Property descrizione_merce As String
        Public Property colli As Integer?
        Public Property quantita As Double?
        Public Property unita_misura As String
        Public Property peso As Integer?
        Public Property prezzo As Double?

        Public Property sconto As String

        Public Property importo As Double? 'è l'imponibile che noi calcoliamo a sistema
    End Class

    Public Class Documento
        Public Property id As Integer
        Public Property intestazione As Intestazione
        Public Property user_id As Integer
        Public Property user_email As String
        Public Property articoli As Articoli()
    End Class

    Public Class DocumentoContoTerzi
        Public Property id As Integer
        Public Property intestazione As IntestazioneContoTerzi
        Public Property user_id As Integer
        Public Property user_email As String
        Public Property veicoli As Veicoli()
    End Class

    Public Class IntestazioneContoTerzi
        Public Property numero_documento As String
        Public Property data_documento As String
        Public Property vettore As Soggetto
        Public Property mittente As Mittente
        Public Property destinatario As Destinatario
        Public Property committente As Soggetto
        Public Property proprietario As Soggetto
        Public Property caricatore As Soggetto

        Public Property cliente As Soggetto

        Public Property luogo_partenza As String
        Public Property luogo_arrivo As String
        Public Property data_trasporto As String
        Public Property ora_trasporto As String
        Public Property targa_bisarca As String
        Public Property conducente As String

    End Class

    Public Class Soggetto
        Public Property ragione_sociale As String
        Public Property indirizzo As String
        Public Property partita_iva As String
    End Class



    Public Class Veicoli
        Public Property targa As String
        Public Property telaio As String
        Public Property marca_modello As String

        Public Property prezzo As Double?

    End Class

    Public Class FiltroFattureRicevute
        Public Property partita_iva_mittente As String
        Public Property partita_iva_destinatario As String
        Public Property ragione_sociale_mittente As String
        Public Property data_inizio As String 'AAAAMMGG
        Public Property data_fine As String 'AAAAMMGG



    End Class

    Public Class FiltroFattureEmesse
        Public Property partita_iva_mittente As String
        Public Property partita_iva_destinatario As String
        Public Property ragione_sociale_destinatario As String
        Public Property data_inizio As String 'AAAAMMGG
        Public Property data_fine As String 'AAAAMMGG



    End Class

    Public Class FatturaRicevuta

        Public Property ID As Long

        Public Property NotaCredito As Boolean
        Public Property Numero As String
        Public Property Data As String
        Public Property Ragione_Sociale As String

        Public Property Partita_Iva As String

        Public Property Importo As Decimal
        Public Property NomeFile As String
        Public Property TracciatoXML As String

        Public Property Contabilizzazione As List(Of StrutturaContabilizzazione)

        Public Property AreeCompetenza As List(Of StrutturaAreeCompetenza)

    End Class

    Public Class FatturaEmessa
        Public Property ID As Long

        Public Property NotaCredito As Boolean
        Public Property Numero As String
        Public Property Data As String
        Public Property Ragione_Sociale As String
        Public Property Partita_Iva As String
        Public Property Importo As Decimal

        Public Property DettaglioRighe As List(Of StrutturaRigaFtEmessa)


        Public Property Contabilizzazione As List(Of StrutturaContabilizzazione)

    End Class

    Public Class StrutturaRigaFtEmessa
        Public Property TipoRiga As String
        Public Property Riga As String
        Public Property Codice As String
        Public Property Descrizione As String
        Public Property UnMis As String
        Public Property Contropartita As String
        Public Property ValUnit As Decimal
        Public Property ScontoFormula As String
        Public Property Imponibile As Decimal
        Public Property CodIva As String
        Public Property IdOrdine As Integer




    End Class

    Public Class StrutturaAreeCompetenza
        Public Property Area As String
        Public Property Descrizione As String
        Public Property Importo As Decimal
    End Class

    Public Class StrutturaContabilizzazione
        Public Property RigaRegistrazione As Integer
        Public Property Conto As String
        Public Property Descrizione As String
        Public Property Importo As Decimal
        Public Property DareAvere As String

        Public Property Nota As String

        Public Property CC1 As String
        Public Property CC2 As String
        Public Property CC3 As String
        Public Property CC4 As String

        Public Property CC5 As String

        Public Property Cespite As Boolean
    End Class

    Public Structure StrutturaCompetenze
        Public Property Conto As String
        Public Property Importo As Decimal
        Public Property CompetenzaDa As Date
        Public Property CompetenzaA As Date
    End Structure


    Public Structure DatiEmissione
        Dim iddoc As Long
        Dim dbazienda As String
        Dim fornitore As String
        Dim nrdoc As String
        Dim nrdoc_fornitore As String
        Dim dtadoc_fornitore As String
        Dim cliente As String
    End Structure
    Public ReadOnly Property Emissione As DatiEmissione
        Get
            Return mEmissione
        End Get
    End Property
    Private mEmissione As DatiEmissione

    Private num_creato As String

    Protected Function Ritorna_Tipo_Riga_Descrizione(ByVal tiporiga%) As String
        Select Case tiporiga



            Case Else
                Return "nd"

        End Select
    End Function

    Public Shared Function Test_Documento_di_Acquisto_gia_Importato(ByVal dbazienda$, ByVal fornitore As String, ByVal nrdoc$, ByVal dtadoc$, ByVal tipo_documento As String, Optional ByVal cliente As String = "") As Boolean
        Dim ret As Boolean = False

        Dim myDB As New ClsDatabase("GruppoPollini", False)
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT id FROM DocIA_Data "
        qs &= " WHERE acquisito=1 "
        qs &= " AND dbazienda='" & ClsScriviCampi.Scrivi_Text(dbazienda) & "' "
        qs &= " AND nrdoc_fornitore='" & ClsScriviCampi.Scrivi_Text(nrdoc) & "' "
        qs &= " AND clifor='" & ClsScriviCampi.Scrivi_Text(fornitore) & "' "
        qs &= " AND dtadoc_fornitore=" & Cls_GF.Scrivi_Data_Query(myDB, dtadoc)

        Select Case tipo_documento
            Case "ddt"
                qs &= " AND nrdoc<>'-' AND nrdoc<>'' "
            Case Else

        End Select

        If Not Cls_GF.Vuoto(cliente) Then
            qs &= " AND cliente='" & cliente & "' "
        End If
        qs &= " AND tipodoc='" & tipo_documento & "'"
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then ret = True

        Return ret
    End Function

    Public Shared Function Leggi_JsonData(ByVal id As Integer) As String
        Dim myDB As New ClsDatabase("GruppoPollini", False)
        Dim dt As DataTable
        Dim qs As String
        Dim ret As String = ""
        qs = "SELECT jsonData FROM DocIA_Data WHERE id=" & id.ToString
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("jsonData"))
        End If
        Return ret
    End Function

    Public Function Importa_DDTContoTerzi(ByVal iddocumento As Integer, ByVal tipodocumento As String, ByVal datafile As String, ByRef tracciato_valido As Boolean, ByRef dati_validi As Boolean, ByRef motivo As String, ByRef gia_importato As Boolean, ByVal forza_importazione As Boolean, Optional ByVal jsonTest As String = "")

        'inizializza
        tracciato_valido = True
        dati_validi = True
        gia_importato = False
        motivo = ""
        '============
        Dim json As String = ""
        Dim dt As DataTable
        Dim qs As String
        If Cls_GF.Vuoto(jsonTest) Then
            Dim myDB As New ClsDatabase("GruppoPollini", False)
            qs = "SELECT jsondata FROM DocIA_Data WHERE id=" & iddocumento.ToString
            dt = myDB.Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                json = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("jsondata"))
                If Cls_GF.Vuoto(datafile) Then
                    qs = "SELECT data64 FROM DocIA_File WHERE id=" & iddocumento.ToString
                    dt = myDB.Leggi_Query(qs)
                    If dt.Rows.Count > 0 Then
                        datafile = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("data64"))
                    End If
                End If
            End If
            myDB.Finalizza_e_Chiudi_Connessione()
        Else
            json = jsonTest
        End If

        If Cls_GF.Vuoto(json) Then
            Return False
        End If

        Try
            docct = Newtonsoft.Json.JsonConvert.DeserializeObject(Of DocumentoContoTerzi)(json)
        Catch ex As Exception

            tracciato_valido = False

            motivo = ex.Message.ToString
            Return False
        End Try

        tracciato_valido = True

        mEmissione = New DatiEmissione

        mEmissione.nrdoc_fornitore = docct.intestazione.numero_documento
        mEmissione.dtadoc_fornitore = docct.intestazione.data_documento

        Dim dbazienda As String = "Pollini Trasporti"
        Dim cliente As String = ""
        Dim luogo_arrivo As String = ""

        Dim codemessoDa As String = ""
        Dim luogo_partenza As String = ""



        'check mittente - sostituito da check cliente
        'If Test_MittenteCT(dbazienda, codemessoDa) = False Then
        '    dati_validi = False
        '    motivo = "soggetto emittente/cliente del DDT non identificato"
        '    Return False
        'End If

        'check cliente
        If Test_ClienteCT(dbazienda, codemessoDa) = False Then
            dati_validi = False
            motivo = "cliente del DDT non identificato"
            Return False
        End If

        cliente = codemessoDa
        Try
            luogo_partenza = docct.intestazione.mittente.indirizzo
        Catch
        End Try

        If Cls_GF.Vuoto(luogo_partenza) Then
            dati_validi = False
            motivo = "luogo di partenza non identificato"
            Return False
        End If

        'check destinatario
        If Test_DestinatarioCT(dbazienda, cliente) = False Then
            dati_validi = False
            motivo = "destinatario non identificato"
            Return False
        End If
        Try
            luogo_arrivo = docct.intestazione.destinatario.indirizzo
        Catch
        End Try



        If Cls_GF.Vuoto(luogo_partenza) Then
            dati_validi = False
            motivo = "luogo di arrivo non identificato"
            Return False
        End If

        docct.intestazione.luogo_partenza = luogo_partenza
        docct.intestazione.luogo_arrivo = luogo_arrivo

        If dbazienda.ToLower <> "pollini trasporti" Then
            dati_validi = False
            motivo = "azienda e tipo documento non congrui"
            Return False
        End If

        'check intestazione
        Dim motivo_intestazione As String = ""
        If Test_IntestazioneCT(motivo_intestazione) = False Then
            dati_validi = False
            motivo = "dati intestazione non validi: " & motivo_intestazione
            Return False
        End If

        If Test_Documento_di_Acquisto_gia_Importato(dbazienda, codemessoDa, docct.intestazione.numero_documento, docct.intestazione.data_documento, tipodocumento, cliente) = True Then
            gia_importato = True
            Return False
        End If

        'check articoli
        If Test_Presenza_Veicoli() = False Then
            dati_validi = False
            motivo = "nessun veicolo rilevato"
            Return False
        End If
        motivo = ""
        If Test_Validita_Veicoli(motivo) = False Then
            dati_validi = False
            Return False
        End If

        Dim username$ = ""
        Try
            username = docct.user_email
        Catch
        End Try

        Dim deposito$
        deposito = Decodifica_Deposito(username, tipodoc_ddtcterzi)

        Dim idcreato As Long
        Dim esito As Boolean
        num_creato = ""

        Dim cod_autista As String = ""

        If Not Cls_GF.Vuoto(docct.intestazione.conducente) Then
            cod_autista = Cls_Dipendenti.Ritorna_Codice_Generale_Pollini(docct.intestazione.conducente)
        End If

        esito = Crea_DDT_ContoTerzi(dbazienda, codemessoDa, cliente, cod_autista, motivo, idcreato)
        If esito = True Then
            Dim myCls As New Cls_Documenti
            myCls.Associa_Documento(dbazienda, idcreato, datafile)
        End If



        mEmissione.dbazienda = dbazienda
        mEmissione.fornitore = codemessoDa
        mEmissione.cliente = cliente

        If esito = True Then
            mEmissione.iddoc = idcreato
            mEmissione.nrdoc = num_creato
        Else
            mEmissione.iddoc = 0
            mEmissione.nrdoc = ""
        End If

        Return esito
    End Function



    Public Function Importa_DDT(ByVal iddocumento As Integer, ByVal tipodocumento As String, ByVal datafile As String, ByRef tracciato_valido As Boolean, ByRef dati_validi As Boolean, ByRef motivo As String, ByRef gia_importato As Boolean, ByVal forza_importazione As Boolean, Optional ByVal jsonTest As String = "", Optional ByVal user_id$ = "", Optional ByVal user_email$ = "") As Boolean

        Select Case tipodocumento
            Case tipodoc_ddtcterzi
                Return Importa_DDTContoTerzi(iddocumento, tipodocumento, datafile, tracciato_valido, dati_validi, motivo, gia_importato, forza_importazione, jsonTest)
        End Select


        'inizializza
        tracciato_valido = True
        dati_validi = True
        gia_importato = False
        motivo = ""
        Dim json As String = ""
        Dim dt As DataTable
        Dim qs As String
        '============
        If Cls_GF.Vuoto(jsonTest) Then
            Dim myDB As New ClsDatabase("GruppoPollini", False)

            qs = "SELECT jsondata FROM DocIA_Data WHERE id=" & iddocumento.ToString
            dt = myDB.Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                json = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("jsondata"))
                If Cls_GF.Vuoto(datafile) Then
                    qs = "SELECT data64 FROM DocIA_File WHERE id=" & iddocumento.ToString
                    dt = myDB.Leggi_Query(qs)
                    If dt.Rows.Count > 0 Then
                        datafile = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("data64"))
                    End If
                End If
            End If
            myDB.Finalizza_e_Chiudi_Connessione()
        Else
            json = jsonTest
        End If

        If Cls_GF.Vuoto(json) Then
            Return False
        End If

        Try
            doc = Newtonsoft.Json.JsonConvert.DeserializeObject(Of Documento)(json)
        Catch ex As Exception
            tracciato_valido = False
            motivo = ex.Message.ToString
            Return False
        End Try

        tracciato_valido = True

        mEmissione = New DatiEmissione

        mEmissione.nrdoc_fornitore = doc.intestazione.numero_documento
        mEmissione.dtadoc_fornitore = doc.intestazione.data_documento

        Dim dbazienda As String = ""
        'check destinatario

        'se il tipo documento è officina forza azienda 'Pollini'
        If tipodocumento = tipodoc_officina Then
            dbazienda = "Pollini"
        Else
            If Test_Destinatario(dbazienda) = False Then
                dati_validi = False
                motivo = "azienda di destinazione non identificata"
                Return False
            End If
        End If



        Dim codforn As String = ""

        'check mittente
        If Test_Mittente(dbazienda, codforn) = False Then
            dati_validi = False
            motivo = "mittente/fornitore non identificato"
            Return False
        End If

        'check intestazione
        Dim motivo_intestazione As String = ""
        If Test_Intestazione(motivo_intestazione) = False Then
            dati_validi = False
            motivo = "dati intestazione non validi: " & motivo_intestazione
            Return False
        End If

        If Test_Documento_di_Acquisto_gia_Importato(dbazienda, codforn, doc.intestazione.numero_documento, doc.intestazione.data_documento, tipodocumento) = True Then
            gia_importato = True
            Return False
        End If

        'check articoli
        If Test_Presenza_Articoli() = False Then
            dati_validi = False
            motivo = "nessun articolo rilevato"
            Return False
        End If

        Dim username$ = ""
        'username = doc.user_email

        username = user_email.ToLower

        Dim deposito$
        deposito = Decodifica_Deposito(username, tipodocumento)

        Dim idcreato As Long
        Dim esito As Boolean
        num_creato = ""




        esito = Crea_DDT_Acquisto(dbazienda, codforn, deposito, tipodocumento, motivo, idcreato, username)
        If esito = True Then
            Dim myCls As New Cls_Documenti_Acquisto_Testa
            myCls.Associa_Documento(dbazienda, idcreato, datafile)
        End If



        mEmissione.dbazienda = dbazienda
        mEmissione.fornitore = codforn
        mEmissione.cliente = ""

        If esito = True Then
            mEmissione.iddoc = idcreato
            mEmissione.nrdoc = num_creato
        Else
            mEmissione.iddoc = 0
            mEmissione.nrdoc = ""
        End If

        Return esito

    End Function

    Private Function Decodifica_Deposito(ByVal username$, ByVal tipodoc$)
        Dim ret As String
        ret = "BEDI"
        Select Case username
            Case Else


        End Select
        Select Case tipodoc
            Case tipodoc_officina
                ret = "GOMM"
            Case Else

        End Select
        Return ret
    End Function

    Private Function RitornaUMBase_Articolo(ByRef myDB As ClsDatabase, ByVal articolo$) As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT UmBase FROM Articoli WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(articolo) & "'"
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("UmBase"))
        End If
        Return String.Empty
    End Function

    Private Function Crea_DDT_Acquisto(ByVal dbazienda As String, ByVal fornitore As String, ByVal deposito As String, ByVal tipodocumento As String, ByRef motivo As String, ByRef idcreato As Long, ByVal user_email As String) As Boolean
        Dim qs As String
        Dim iva_default As String = ""

        Dim myLog As New Cls_Log(dbazienda)
        If myLog.Posso_Salvare(ClsDatabase.DOCACQTESTA, "", 30, False) = False Then
            motivo = "Attendere per salvataggio in contemporanea di altro DDT"
            Return False
        End If

        myLog.Aggiorna_Log_Per_Inserimento(ClsDatabase.DOCACQTESTA)
        'riserva IdDoc
        Dim iddoc As Long
        iddoc = Cls_Numerazioni.Prenota_Campo_IDS(dbazienda, Cls_Numerazioni.VIdDocAcq)
        myLog.Cancella_Log_Per_Inserimento(ClsDatabase.DOCACQTESTA)
        If iddoc = -1 Then
            motivo = "Problemi con il recupero dell'id documento per l'inserimento."
            Return False
        End If
        myLog.Aggiorna_Log_Per_Inserimento(ClsDatabase.MOVMAG)


        'riserva IdMovMag
        Dim idmov As Long
        idmov = Cls_Numerazioni.Prenota_Campo_IDS(dbazienda, Cls_Numerazioni.VIdMovmag)
        myLog.Cancella_Log_Per_Inserimento(ClsDatabase.MOVMAG)
        If iddoc = -1 Then
            motivo = "Problemi con il recupero dell'id documento per l'inserimento."
            Return False
        End If


        Dim myCls As New Cls_Documenti_Acquisto_Testa
        Dim myTesta As New Cls_Documenti_Acquisto_Testa.Struttura


        Dim myClsR As New Cls_Documenti_Acquisto_Righe
        Dim myRiga As Cls_Documenti_Acquisto_Righe.Struttura
        Dim myRighe As New List(Of Cls_Documenti_Acquisto_Righe.Struttura)

        Dim riga_vuota As Cls_Documenti_Acquisto_Righe.Struttura
        riga_vuota = myClsR.Riga

        myTesta = myCls.Testa
        myTesta.IdDoc = iddoc
        myTesta.NumDDT = doc.intestazione.numero_documento.Replace(".", "")
        myTesta.dataDDT = doc.intestazione.data_documento
        myTesta.CauDesc = ClsLeggiCampi.Leggi_Text(doc.intestazione.causale_trasporto)
        myTesta.EUnDDT = True   'serve per indicare quelli da importazione
        myTesta.TipoDoc = 1600
        myTesta.Tipologia = 234000
        myTesta.TipoCliFor = Cls_Clienti_Fornitori.CONST_FORNITO

        If doc.intestazione.trasporto.numero_colli_totali.HasValue Then
            myTesta.Colli = doc.intestazione.trasporto.numero_colli_totali
        End If
        If doc.intestazione.trasporto.peso_totale.HasValue Then
            myTesta.Peso = doc.intestazione.trasporto.peso_totale
        End If

        myTesta.Vettore = ClsLeggiCampi.Leggi_Text(doc.intestazione.trasporto.trasportato_da)
        myTesta.Targa = ClsLeggiCampi.Leggi_Text(doc.intestazione.trasporto.targa_bisarca)

        myTesta.CauMov = "ACQ"

        myTesta.CliFor = fornitore
        myTesta.Divisa = "EUR"

        myTesta.NsRif = Cls_GF.Sinistra(doc.user_email, 32)


        myTesta.DtaDoc = Cls_GF.Data_Stringa(Date.Now.Date)
        myTesta.DtaReg = Cls_GF.Data_Stringa(Date.Now.Date)

        myTesta.DepoFase1 = deposito
        myTesta.Lingua = "ITA"
        myTesta.RegIVA = ""


        Dim reg_user As String = ""

        reg_user = Decodifica_Registro(user_email)


        If Not Cls_GF.Vuoto(reg_user) Then myTesta.RegIVA = reg_user

        If tipodocumento = "ddt_officine" Then
            myTesta.RegIVA = "OF"

        End If



        Dim art_letto As String
        Dim riga As Integer = 0
        Dim umbase As String

        Dim myDBx As New ClsDatabase(dbazienda, False)

        For Each articolo As Articoli In doc.articoli
            riga += 1
            myRiga = New Cls_Documenti_Acquisto_Righe.Struttura
            myRiga = riga_vuota
            myRiga.IdDoc = iddoc
            myRiga.Riga = riga
            myRiga.TipoRiga = 3538947
            art_letto = ClsLeggiCampi.Leggi_Text(articolo.codice_prodotto)
            myRiga.Descri = ClsLeggiCampi.Leggi_Text(articolo.descrizione_merce)
            If art_letto.Length <= 21 Then
                myRiga.Articolo = art_letto
            Else
                myRiga.Articolo = Cls_GF.Sinistra(art_letto, 21)
                myRiga.Descri &= " #" & art_letto & "#"
            End If

            If Cls_GF.Vuoto(art_letto) Then
                myRiga.TipoRiga = 3538946

            End If



            myRiga.CliFor = fornitore


            If articolo.colli.HasValue Then myRiga.NrColli = articolo.colli
            If articolo.quantita.HasValue Then myRiga.Quantita = articolo.quantita Else myRiga.Quantita = 1

            myRiga.TipoCliFor = Cls_Clienti_Fornitori.CONST_FORNITO

            Try
                If Not Cls_GF.Vuoto(articolo.unita_misura) Then
                    myRiga.UnMis = articolo.unita_misura
                End If
            Catch ex As Exception
            End Try

            If Cls_GF.Vuoto(myRiga.UnMis) Then
                'ricerca se presente in anagrafica
                umbase = RitornaUMBase_Articolo(myDBx, myRiga.Articolo)
                If Not Cls_GF.Vuoto(umbase) Then
                    myRiga.UnMis = umbase
                Else
                    myRiga.UnMis = "PZ"
                End If
            End If

            If articolo.prezzo.HasValue Then myRiga.ValUnit = articolo.prezzo
            If articolo.peso.HasValue Then myRiga.PesoNetto = articolo.peso

            If Not Cls_GF.Vuoto(articolo.sconto) Then myRiga.ScontoFormula = articolo.sconto.Replace(".", ",")

            'myRiga.Imponibile = Math.Round(myRiga.Quantita * myRiga.ValUnit, 2, MidpointRounding.AwayFromZero)

            myRiga.Imponibile = Math.Round(Cls_Calcoli_Importi.Calcola_Imponibile(myRiga.Quantita, myRiga.ValUnit, myRiga.ScontoFormula, ""), 2)

            myRighe.Add(myRiga)
            myRiga = Nothing
        Next
        myDBx.Finalizza_e_Chiudi_Connessione()


        Dim myDB As New ClsDatabase(dbazienda, True)

        iva_default = Cls_Contabilita.Ritorna_IVA_Default(myDB)

        Dim numero_nuovo&
        Dim num_protocollo$

        numero_nuovo = Cls_Numerazioni.Ritorna_Campo_Num(myDB, Cls_Numerazioni.VBolleA, myTesta.RegIVA) + 1
        num_protocollo = Date.Now.Year.ToString & "/" & Cls_GF.Metti_Zeri(numero_nuovo)

        num_creato = num_protocollo

        myTesta.NrDoc = num_protocollo
        myTesta.CondPag = Cls_Clienti_Fornitori.Ritorna_CondPag(myDB, Cls_Clienti_Fornitori.CONST_FORNITO, fornitore)
        myCls.Testa = myTesta
        myCls.Inizializza_Scrittura(myDB, iddoc, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)
        If myDB.Esito = True Then
            For Each myRiga In myRighe
                'ricava aliquota default
                If Cls_GF.Vuoto(myRiga.CodIVA) Then myRiga.CodIVA = iva_default
                myClsR.Riga = myRiga
                myClsR.Inizializza_Scrittura(myDB, iddoc, myRiga.Riga, TipoOperazione.Inserimento, qs)
                myDB.Scrivi_Query(qs)
                If myDB.Esito = False Then Exit For
            Next
        End If

        If myDB.Esito = True Then
            If tipodocumento = tipodoc_officina And doc.articoli.Count > 0 Then
                Dim myFun As New Cls_Magazzino
                Dim idmovmag As Long
                If myFun.Aggiungi_Articoli_da_Documento_Pollini(myDB, doc.articoli.ToList) = True Then
                    'crea movimento di magazzino
                    idmovmag = myFun.Crea_Movimento_Magazzino_da_Documento_di_Acquisto(myDB, iddoc, True, idmov)
                    'aggiorna saldi magazzino
                    If idmovmag > 0 Then
                        Dim myClsS As New Cls_Magazzino_Aggiorna_Saldi
                        myClsS.Aggiorna_Saldi_Movimento_Magazzino(myDB, idmovmag, Cls_Magazzino_Aggiorna_Saldi.DIRITTO)
                    End If

                End If

            End If
        End If


        If myDB.Esito = True Then Cls_Numerazioni.Aggiorna_Campo_Num(myDB, Cls_Numerazioni.VBolleA, numero_nuovo, myTesta.RegIVA)

        'salva movimento di magazzino
        'si fa in proc background con valore azienda


        'esegui scarico dell'ordine
        'gestito manualmente

        myTesta = Nothing
        myRighe.Clear()
        myRighe = Nothing

        myCls = Nothing
        myClsR = Nothing

        idcreato = iddoc

        Return myDB.Finalizza_e_Chiudi_Connessione
    End Function

    Private Function Decodifica_Registro(ByVal user_email$) As String
        Dim reg_user As String = ""
        Select Case user_email

            Case "amministrazione@pollinisrl.it"
                reg_user = "AM"
            Case "c.floreancigh@datimedia.it"
                reg_user = "XX"
            Case Else
        End Select
        Return reg_user
    End Function
    Private Function Crea_DDT_ContoTerzi(ByVal dbazienda As String, ByVal emessoDa As String, ByVal cliente As String, ByVal cod_autista As String, ByRef motivo As String, ByRef idcreato As Long) As Boolean

        'motivo = "Funzione in fase di implementazione"
        'Return False

        Dim qs As String

        Dim myLog As New Cls_Log(dbazienda)
        If myLog.Posso_Salvare(ClsDatabase.DOCTESTA, "", 5, False) = False Then
            motivo = "Attendere per salvataggio in contemporanea di altro DDT"
            Return False
        End If
        myLog.Aggiorna_Log_Per_Inserimento(ClsDatabase.DOCTESTA)
        'riserva Id
        Dim iddoc As Long
        iddoc = Cls_Numerazioni.Prenota_Campo_IDS(dbazienda, Cls_Numerazioni.VIdDocume)
        myLog.Cancella_Log_Per_Inserimento(ClsDatabase.DOCTESTA)
        If iddoc = -1 Then
            motivo = "Problemi con il recupero dell'id documento per l'inserimento."
            Return False
        End If

        Dim myCls As New Cls_Documenti
        Dim myTesta As New Cls_Documenti.StrutturaTesta

        Dim myClsR As New Cls_Documenti_Righe
        Dim myRiga As Cls_Documenti_Righe.StrutturaRiga
        Dim myRighe As New List(Of Cls_Documenti_Righe.StrutturaRiga)

        Dim myClsS As New Cls_Documenti_Spedizioni
        Dim mySped As New Cls_Documenti_Spedizioni.Struttura

        Dim riga_vuota As Cls_Documenti_Righe.StrutturaRiga
        riga_vuota = myClsR.Riga

        myTesta = myCls.Testa
        myTesta.IdDoc = iddoc
        myTesta.VsRif = docct.intestazione.numero_documento
        myTesta.DtaDoc = docct.intestazione.data_documento
        myTesta.SpecFase1 = emessoDa
        myTesta.Bollett = "01"
        myTesta.EUnDDT = True   'serve per indicare quelli da importazione
        myTesta.TipoDoc = 1500
        myTesta.RegIVA = "VEN-BEB"
        myTesta.SegueFtt = True
        myTesta.TipoCliFor = Cls_Clienti_Fornitori.CONST_CLIENTE

        myTesta.CliFor = cliente
        myTesta.Divisa = "EUR"

        myTesta.NsRif = Cls_GF.Sinistra(docct.user_email, 32)

        Dim iva_default As String = ""

        Dim art_letto As String
        Dim riga As Integer = 0
        For Each veicolo As Veicoli In docct.veicoli
            riga += 1
            myRiga = New Cls_Documenti_Righe.StrutturaRiga
            myRiga = riga_vuota
            myRiga.IdDoc = iddoc
            myRiga.Riga = riga
            myRiga.TipoRiga = 3538947
            art_letto = ("VEICOLO " & veicolo.telaio & " " & veicolo.marca_modello & " " & veicolo.targa).Trim
            myRiga.Articolo = veicolo.telaio
            myRiga.rif_seriale2 = veicolo.telaio

            myRiga.Descri = art_letto

            myRiga.CliFor = cliente
            myRiga.Cntprt = "5500000100"

            myRiga.Quantita = 1

            myRiga.TipoCliFor = Cls_Clienti_Fornitori.CONST_CLIENTE
            myRiga.UnMis = "NR"

            If veicolo.prezzo.HasValue = True Then
                myRiga.ValUnit = veicolo.prezzo
            Else
                myRiga.ValUnit = 0
            End If

            myRiga.ScontoFormula = ""

            myRiga.Imponibile = Math.Round(Cls_Calcoli_Importi.Calcola_Imponibile(myRiga.Quantita, myRiga.ValUnit, myRiga.ScontoFormula, ""), 2)

            myRighe.Add(myRiga)
            myRiga = Nothing
        Next

        mySped = myClsS.Testa

        Dim dta_part$ = ""
        Dim ora_part% = 0
        Dim min_part% = 0
        test_Data_Ora_Partenza(dta_part, ora_part, min_part)

        mySped.DtaPartnza = dta_part
        mySped.OraPartnza = ora_part
        mySped.MinPartnza = min_part
        mySped.IdDoc = iddoc
        mySped.luogo_part = Cls_GF.Destra(docct.intestazione.luogo_partenza, 120)
        mySped.luogo_arri = Cls_GF.Destra(docct.intestazione.luogo_arrivo, 120)
        mySped.nr_veicoli = docct.veicoli.Count
        Try
            mySped.targa = docct.intestazione.targa_bisarca
        Catch
        End Try
        Try
            mySped.autista = docct.intestazione.conducente
        Catch
        End Try
        Try
            mySped.cod_autista = cod_autista
        Catch ex As Exception
        End Try

        Dim myDB As New ClsDatabase(dbazienda, True)
        iva_default = Cls_Contabilita.Ritorna_IVA_Default(myDB)
        myTesta.CondPag = Cls_Clienti_Fornitori.Ritorna_CondPag(myDB, Cls_Clienti_Fornitori.CONST_CLIENTE, cliente)
        myCls.Testa = myTesta
        myCls.Inizializza_Scrittura(myDB, iddoc, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)
        If myDB.Esito = True Then
            For Each myRiga In myRighe
                'ricava aliquota default
                If Cls_GF.Vuoto(myRiga.CodIVA) Then myRiga.CodIVA = iva_default
                myClsR.Riga = myRiga
                myClsR.Inizializza_Scrittura(myDB, iddoc, myRiga.Riga, TipoOperazione.Inserimento, qs)
                myDB.Scrivi_Query(qs)
                If myDB.Esito = False Then Exit For
            Next
            If myDB.Esito = True Then
                myClsS.Testa = mySped
                myClsS.Inizializza_Scrittura(myDB, iddoc, TipoOperazione.Inserimento, qs)
                myDB.Scrivi_Query(qs)
            End If
        End If


        myTesta = Nothing
        myRighe.Clear()
        myRighe = Nothing
        mySped = Nothing

        myCls = Nothing
        myClsR = Nothing
        myClsS = Nothing

        idcreato = iddoc

        Return myDB.Finalizza_e_Chiudi_Connessione


    End Function

    Private Function test_Data_Ora_Partenza(ByRef dta_part$, ByRef ora_part%, ByRef min_part%) As Boolean
        dta_part = ""
        ora_part = 0
        min_part = 0

        Dim app As String
        Try



            app = docct.intestazione.data_trasporto
            If Not Cls_GF.Vuoto(app) Then
                Try
                    Dim gg%, mm%, aa%

                    gg = CType(app.Split("/"c)(0), Integer)
                    mm = CType(app.Split("/"c)(1), Integer)
                    aa = CType(app.Split("/"c)(2), Integer)

                    If aa < 100 Then aa = aa + (CType(Math.Truncate(Date.Now.Year / 100), Integer) * 100)

                    dta_part = gg.ToString.PadLeft(2, "0"c) & "/" & mm.ToString.PadLeft(2, "0"c) & "/" & aa.ToString
                    If Date.TryParse(dta_part, Nothing) = False Then
                        dta_part = ""
                    End If
                Catch
                End Try
            End If

        Catch
        End Try
        Try
            app = docct.intestazione.ora_trasporto
            If Not Cls_GF.Vuoto(app) Then
                Try
                    Dim parts() As String = app.Split(":"c)
                    Integer.TryParse(parts(0), ora_part)
                    Integer.TryParse(parts(1), min_part)
                Catch
                    Try
                        Dim parts() As String = app.Split(","c)
                        Integer.TryParse(parts(0), ora_part)
                        Integer.TryParse(parts(1), min_part)
                    Catch
                        Try
                            Dim parts() As String = app.Split("."c)
                            Integer.TryParse(parts(0), ora_part)
                            Integer.TryParse(parts(1), min_part)
                        Catch
                        End Try
                    End Try
                End Try

            End If

        Catch
        End Try

        If Cls_GF.Vuoto(dta_part) Then Return False

        Return True
    End Function

    Private Function Test_Destinatario(ByRef dbazienda As String) As Boolean
        dbazienda = ""
        Try
            With doc.intestazione.destinatario
                If Cls_GF.Vuoto(.partita_iva) Then
                    Return False
                End If
            End With
        Catch
            Return False
        End Try

        'cerca l'identificazione del dbazienda dalla p.iva
        Dim myDB As New ClsDatabase("GruppoPollini", False)
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT dbazienda FROM Aziende WHERE partiva='" & ClsScriviCampi.Scrivi_Text(doc.intestazione.destinatario.partita_iva) & "'"
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then Return False

        dbazienda = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("dbazienda"))

        Return True
    End Function

    Private Function Test_Mittente(ByVal dbazienda As String, ByRef fornitore As String) As Boolean
        fornitore = ""
        Try
            With doc.intestazione.mittente
                If Cls_GF.Vuoto(.partita_iva) Then
                    Return False
                End If
            End With
        Catch
            Return False
        End Try

        Dim myDB As New ClsDatabase(dbazienda, False)
        Dim dt As DataTable
        Dim qs As String

        qs = "SELECT clifor FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(doc.intestazione.mittente.partita_iva) & "'"
        qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_FORNITO.ToString
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        'If dt.Rows.Count = 0 Then Return False
        If dt.Rows.Count > 0 Then
            fornitore = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))
        Else
            Try
                'ricerca anagrafica condivisa
                Dim myFun As New Cls_Pollini_Fornitori
                Dim anag As New Cls_Pollini_Fornitori.StrutturaAnagrafica
                anag = myFun.Ritorna_Anagrafica_Condivisa(doc.intestazione.mittente.partita_iva)

                Dim myLog As New Cls_Log(dbazienda)
                If myLog.Posso_Salvare(ClsDatabase.CFANAGRA, "", 15, False) = False Then
                    Cls_FileLog.Scrivi("errore creazione automatica fornitore da condivisa: Tabella impegnata")
                    GoTo fine
                End If
                myLog.Aggiorna_Log_Per_Inserimento(ClsDatabase.CFANAGRA)
                fornitore = Cls_Clienti_Fornitori.Ritorna_Nuovo_Codice(myDB, Cls_Clienti_Fornitori.CONST_FORNITO)
                myLog.Cancella_Log_Per_Inserimento(ClsDatabase.CFANAGRA)

                If anag.ragione_soc IsNot Nothing Then

                    If Not Cls_GF.Vuoto(anag.ragione_soc) Then

                        Dim myForn As New Cls_Clienti_Fornitori.StrutturaAnagrafica
                        Dim myCls As New Cls_Clienti_Fornitori
                        myForn = myCls.Anagrafica
                        With myForn
                            .TipoCliFor = Cls_Clienti_Fornitori.CONST_FORNITO
                            .CliFor = fornitore
                            .RagSoc = anag.ragione_soc
                            .PartIVA = doc.intestazione.mittente.partita_iva
                            .Telefono1 = anag.telefono
                            .Email = anag.email
                            .Indirizzo = anag.indirizzo
                            .Cap = anag.cap
                            .Citta = anag.citta
                            .Provincia = anag.provincia
                            .CodFisc = anag.cfis
                            .Telex = anag.cellulare
                            .Fax = anag.fax
                            .CondPag = anag.condpga
                            .IBAN = anag.iban
                        End With
                        myCls.Anagrafica = myForn
                        myCls.Inizializza_Scrittura(myDB, fornitore, Cls_Clienti_Fornitori.CONST_FORNITO, TipoOperazione.Inserimento, qs)
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then
                            myDB.Finalizza_e_Chiudi_Connessione()
                            fornitore = ""
                            GoTo fine
                        End If
                        Dim myClsA As New Cls_Fornitori_DatiAccessori
                        Dim myAcc As New Cls_Fornitori_DatiAccessori.Struttura
                        myAcc = myClsA.Testa
                        With myAcc


                        End With
                        myClsA.Testa = myAcc
                        myClsA.Inizializza_Scrittura(myDB, fornitore, TipoOperazione.Inserimento, qs)
                        myDB.Scrivi_Query(qs)
                        If myDB.Esito = False Then
                            myDB.Finalizza_e_Chiudi_Connessione()
                            fornitore = ""
                            GoTo fine
                        End If

                    End If
                End If
            Catch ex As Exception
                Cls_FileLog.Scrivi("errore creazione automatica fornitore da condivisa: " & ex.Message.ToString)
            End Try

        End If
fine:
        If Not Cls_GF.Vuoto(fornitore) Then Return True Else Return False
    End Function


    Private Function Test_Intestazione(ByRef motivo As String) As Boolean
        Try
            With doc.intestazione
                If Cls_GF.Vuoto(.numero_documento) Then
                    motivo = "manca numero documento"
                    Return False
                End If
                If Cls_GF.Vuoto(.data_documento) Then
                    motivo = "manca data documento"
                    Return False
                End If
                Try
                    If Cls_GF.Vuoto(.causale_trasporto) Then
                        'non significativa
                    End If
                Catch
                End Try
            End With
        Catch
            Return False
        End Try




        Return True
    End Function

    Private Function Test_Presenza_Articoli() As Boolean
        Try
            If doc.articoli.Count = 0 Then Return False
        Catch
            Return False
        End Try
        Return True
    End Function




    Private Function Test_DestinatarioCT(ByVal dbazienda As String, ByVal cliente As String) As Boolean
        Return True
    End Function

    'Private Function Test_MittenteCT(ByVal dbazienda As String, ByRef emessoDa As String) As Boolean
    '    emessoDa = ""

    '    Try
    '        With docct.intestazione.mittente
    '            If Cls_GF.Vuoto(.partita_iva) Then
    '                Return False
    '            End If
    '        End With
    '    Catch
    '        Return False
    '    End Try

    '    'campo EmessoDa

    '    Dim myDB As New ClsDatabase(dbazienda, False)
    '    Dim dt As DataTable
    '    Dim qs As String
    '    Dim citta As New List(Of String)
    '    qs = "SELECT clifor,citta FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(docct.intestazione.mittente.partita_iva) & "'"
    '    qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_CLIENTE.ToString
    '    dt = myDB.Leggi_Query(qs)
    '    myDB.Finalizza_e_Chiudi_Connessione()
    '    If dt.Rows.Count = 0 Then Return False

    '    'emessoDa = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))

    '    Return True
    'End Function

    Private Function Test_ClienteCT(ByVal dbazienda As String, ByRef emessoDa As String) As Boolean
        emessoDa = ""

        Try
            With docct.intestazione.cliente
                If Cls_GF.Vuoto(.partita_iva) Then
                    Return False
                End If
            End With
        Catch
            Return False
        End Try

        'campo EmessoDa

        Dim myDB As New ClsDatabase(dbazienda, False)
        Dim dt As DataTable
        Dim qs As String
        Dim citta As New List(Of String)
        qs = "SELECT clifor,citta FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(docct.intestazione.mittente.partita_iva) & "'"
        qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_CLIENTE.ToString
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then Return False

        emessoDa = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))

        Return True
    End Function


    Private Function Test_IntestazioneCT(ByRef motivo As String) As Boolean
        Try
            With docct.intestazione
                If Cls_GF.Vuoto(.numero_documento) Then
                    motivo = "manca numero documento"
                    Return False
                End If
                If Cls_GF.Vuoto(.data_documento) Then
                    motivo = "manca data documento"
                    Return False
                End If
                If Cls_GF.Vuoto(.targa_bisarca) Then
                    motivo = "targa bisarca non presente"
                    Return False
                End If
                If Cls_GF.Vuoto(.conducente) Then
                    motivo = "conducente non presente"
                    Return False
                End If
            End With

            If test_Data_Ora_Partenza("", 0, 0) = False Then
                motivo = "data trasporto non corretta o non identificata"
                Return False
            End If

        Catch
            Return False
        End Try




        Return True
    End Function

    Private Function Test_Presenza_Veicoli() As Boolean
        Try
            If docct.veicoli.Count = 0 Then Return False
        Catch
            Return False
        End Try
        Return True
    End Function

    Private Function Test_Validita_Veicoli(ByRef motivo As String) As Boolean
        motivo = ""
        Try
            For Each v As Veicoli In docct.veicoli
                If Cls_GF.Vuoto(v.telaio) Then
                    motivo = "telaio assente su uno o più veicoli"
                    Return False
                End If
                If Cls_GF.Vuoto(v.marca_modello) Then
                    motivo = "marca/modello assente su uno o più veicoli"
                    Return False
                End If

            Next
        Catch ex As Exception
            motivo = "errore validità veicoli: " & ex.Message.ToString
            Return False
        End Try
        Return True
    End Function

    Public Function Ricava_Fatture_Emesse(ByVal datiFiltro As FiltroFattureEmesse, ByVal dbazienda As String, ByVal dini As String, ByVal dfin As String, ByRef anomalia As String) As List(Of FatturaEmessa)
        Dim ret As New List(Of FatturaEmessa)
        Dim tracciato As String
        Dim qs As String
        Dim dt As DataTable = Nothing




        Dim myDB As New ClsDatabase(dbazienda, False)
        Try
            anomalia = ""

            Dim cliente As String = ""

            'ricava cod fornitore

            If Not Cls_GF.Vuoto(datiFiltro.partita_iva_destinatario) Then
                qs = "SELECT clifor FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(datiFiltro.partita_iva_destinatario) & "'"
                qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_CLIENTE.ToString
                dt = myDB.Leggi_Query(qs)
                If dt.Rows.Count > 0 Then
                    cliente = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))
                End If
            End If

            qs = "SELECT i.dtadoc,i.segnoiva,i.regiva, isnull(r.suffisso,'') as suffisso, i.nrdoc, isnull(c.ragsoc,'') as ragsoc, isnull(c.partiva,'') as partiva ,round(i.TotImpon+i.TotImposta,2) as importo, i.idpnota  "
            qs &= " from pniva as i  "
            qs &= " left join cfanagra as c on i.clifor=c.clifor and i.tipoclifor=c.tipoclifor "
            qs &= " left join regiva AS R ON r.regiva = i.regiva "
            qs &= " WHERE i.tipoclifor=3211264 AND "
            qs &= Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "i.dtadoc", dini, dfin)
            If Not Cls_GF.Vuoto(cliente) Then
                qs &= " AND i.clifor='" & cliente & "' "
            Else
                If Not Cls_GF.Vuoto(datiFiltro.ragione_sociale_destinatario) Then
                    qs &= " AND isnull(C.ragsoc,'') like '" & ClsScriviCampi.Scrivi_Text(datiFiltro.ragione_sociale_destinatario) & "%' "
                End If
            End If

            qs &= " AND i.regiva NOT LIKE 'COR%'"
            qs &= " ORDER BY i.dtadoc, i.nrdoc "
            dt = myDB.Leggi_Query(qs)



        Catch ex As Exception
            anomalia = ex.Message.ToString
        End Try
        Dim dtrighe As DataTable

        Dim dtconta As DataTable
        Dim dtaree As DataTable
        Dim dtcesp As DataTable
        Dim strId As String = ""
        Dim idpnota As Long
        For Each dr As DataRow In dt.Rows
            idpnota = ClsLeggiCampi.Leggi_Long(dr.Item("idpnota"))
            If Not Cls_GF.Vuoto(strId) Then strId &= ","
            strId &= idpnota.ToString
        Next

        qs = "SELECT R.idpnota,R.riga,R.causale, R.conto,isnull(C.descri,'') AS descri,R.importo,CASE WHEN R.dareavere=4980736 then 'Dare' else 'Avere' END AS DareAvere, r.nota, r.cc1,r.cc2,r.cc3,r.cc4,r.cc5 "
        qs &= " FROM PNotaR AS R LEFT JOIN Pdc AS C ON R.conto = C.conto "
        qs &= " WHERE R.idpnota IN (" & strId & ")"
        dtconta = myDB.Leggi_Query(qs)
        dtconta.Columns.Add("cespite", Type.GetType("System.Boolean"))

        qs = "SELECT cespite,iddocdism FROM Cespiti WHERE iddocdism IN (" & strId & ")"
        dtcesp = myDB.Leggi_Query(qs)


        qs = "SELECT T.idpnota, R.tiporiga,R.riga,R.articolo,R.rif_seriale2,R.articolo,R.descri,R.unmis,R.quantita,R.valunit,R.scontoformula,R.imponibile,R.codiva,R.idordcli,R.cntprt "
        qs &= " FROM DocRighe AS R INNER JOIN Doc AS T ON T.iddoc = R.iddoc WHERE T.idpnota IN (" & strId & ") "
        qs &= " ORDER BY R.iddoc,R.riga"
        dtrighe = myDB.Leggi_Query(qs)

        myDB.Finalizza_e_Chiudi_Connessione()


        Dim drs() As DataRow

        Dim myDBg As New ClsDatabase("GruppoPollini", False)
        Try
            If dt IsNot Nothing Then
                Dim datiFt As FatturaEmessa

                Dim datiRighe As List(Of StrutturaRigaFtEmessa)
                Dim datiConta As List(Of StrutturaContabilizzazione)
                Dim codice As String
                Dim cespite As Boolean
                For Each dr As DataRow In dt.Rows
                    tracciato = ""
                    cespite = False
                    datiConta = New List(Of StrutturaContabilizzazione)
                    datiRighe = New List(Of StrutturaRigaFtEmessa)
                    datiFt = New FatturaEmessa
                    With datiFt
                        .Data = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadoc"))
                        .Numero = ClsLeggiCampi.Leggi_Text(dr.Item("nrdoc"))
                        If Not Cls_GF.Vuoto(dr.Item("suffisso")) Then
                            .Numero &= "/" & ClsLeggiCampi.Leggi_Text(dr.Item("suffisso"))
                        End If

                        .ID = ClsLeggiCampi.Leggi_Long(dr.Item("idpnota"))
                        .Importo = ClsLeggiCampi.Leggi_Decimal(dr.Item("importo"))
                        .Ragione_Sociale = ClsLeggiCampi.Leggi_Text(dr.Item("ragsoc"))
                        .Partita_Iva = ClsLeggiCampi.Leggi_Text(dr.Item("partiva"))

                        For Each drd As DataRow In dtrighe.Select("idpnota=" & .ID.ToString)
                            If Not Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(drd.Item("rif_seriale2"))) Then
                                codice = ClsLeggiCampi.Leggi_Text(drd.Item("rif_seriale2"))
                            Else
                                codice = ClsLeggiCampi.Leggi_Text(drd.Item("articolo"))
                            End If

                            datiRighe.Add(New StrutturaRigaFtEmessa With
                                          {.TipoRiga = Cls_Documenti.Ritorna_TipoRiga_Descrizione(ClsLeggiCampi.Leggi_Inte(drd.Item("tiporiga"))),
                                          .Riga = ClsLeggiCampi.Leggi_Inte(drd.Item("riga")),
                                          .Codice = codice,
                                          .Descrizione = ClsLeggiCampi.Leggi_Text(drd.Item("descri")),
                                          .Contropartita = ClsLeggiCampi.Leggi_Text(drd.Item("cntprt")),
                                          .UnMis = ClsLeggiCampi.Leggi_Text(drd.Item("unmis")),
                                          .ValUnit = ClsLeggiCampi.Leggi_Decimal(drd.Item("valunit")),
                                          .ScontoFormula = ClsLeggiCampi.Leggi_Text(drd.Item("scontoformula")),
                                          .Imponibile = ClsLeggiCampi.Leggi_Decimal(drd.Item("imponibile")),
                                          .CodIva = ClsLeggiCampi.Leggi_Text(drd.Item("codiva")),
                                          .IdOrdine = ClsLeggiCampi.Leggi_Inte(drd.Item("idordcli"))})
                        Next


                        For Each drr As DataRow In dtconta.Select("idpnota=" & .ID.ToString)
                            cespite = False
                            drs = dtcesp.Select("iddocdism=" & .ID.ToString)
                            If drs.Count > 0 Then
                                cespite = True

                            End If


                            datiConta.Add(New StrutturaContabilizzazione With
                                          {.RigaRegistrazione = ClsLeggiCampi.Leggi_Inte(drr.Item("riga")),
                                           .Conto = ClsLeggiCampi.Leggi_Text(drr.Item("conto")),
                                          .Descrizione = ClsLeggiCampi.Leggi_Text(drr.Item("descri")),
                                          .Importo = ClsLeggiCampi.Leggi_Decimal(drr.Item("importo")),
                                          .DareAvere = ClsLeggiCampi.Leggi_Text(drr.Item("dareavere")),
                                          .Nota = ClsLeggiCampi.Leggi_Text(drr.Item("nota")),
                                          .CC1 = ClsLeggiCampi.Leggi_Text(drr.Item("cc1")),
                                          .CC2 = ClsLeggiCampi.Leggi_Text(drr.Item("cc2")),
                                          .CC3 = ClsLeggiCampi.Leggi_Text(drr.Item("cc3")),
                                          .CC4 = ClsLeggiCampi.Leggi_Text(drr.Item("cc4")),
                                          .CC5 = ClsLeggiCampi.Leggi_Text(drr.Item("cc5")),
                                          .Cespite = cespite})

                        Next


                        .Contabilizzazione = datiConta
                        .DettaglioRighe = datiRighe

                        datiConta = Nothing
                        datiRighe = Nothing
                    End With


                    ret.Add(datiFt)
                    datiFt = Nothing
                Next

            End If
        Catch
        End Try
        myDBg.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function


    Public Function Ricava_Fatture_Ricevute(ByVal datiFiltro As FiltroFattureRicevute, ByVal dbazienda As String, ByVal dini As String, ByVal dfin As String, ByRef anomalia As String) As List(Of FatturaRicevuta)
        Dim ret As New List(Of FatturaRicevuta)
        Dim tracciato As String
        Dim qs As String
        Dim dt As DataTable = Nothing

        Dim dtanagaree As DataTable
        Dim myDBx As New ClsDatabase("GruppoPollini", False)
        qs = "SELECT codice,descrizione FROM PdcAree "
        dtanagaree = myDBx.Leggi_Query(qs)
        myDBx.Finalizza_e_Chiudi_Connessione()

        Dim myDB As New ClsDatabase(dbazienda, False)
        Try
            anomalia = ""

            Dim fornitore As String = ""

            'ricava cod fornitore

            If Not Cls_GF.Vuoto(datiFiltro.partita_iva_mittente) Then
                qs = "SELECT clifor FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(datiFiltro.partita_iva_mittente) & "'"
                qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_FORNITO.ToString
                dt = myDB.Leggi_Query(qs)
                If dt.Rows.Count > 0 Then
                    fornitore = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))
                End If
            End If

            qs = "SELECT p.nomefile,i.dtadoc,i.segnoiva, i.nrdoc, isnull(c.ragsoc,'') as ragsoc, isnull(c.partiva,'') as partiva ,round(i.TotImpon+i.TotImposta,2) as importo, i.idpnota  "
            qs &= " from pniva as i inner join pnotaxml as p on i.idpnota=p.idpnota "
            qs &= " left join cfanagra as c on i.clifor=c.clifor and i.tipoclifor=c.tipoclifor "
            ' qs &= " WHERE i.segnoiva = 327680 AND i.tipoclifor=3211265 AND "
            qs &= " WHERE i.tipoclifor=3211265 AND "
            qs &= Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "i.dtadoc", dini, dfin)
            If Not Cls_GF.Vuoto(fornitore) Then
                qs &= " AND i.clifor='" & fornitore & "' "
            Else
                qs &= " AND isnull(C.ragsoc,'') like '" & ClsScriviCampi.Scrivi_Text(datiFiltro.ragione_sociale_mittente) & "%' "
            End If
            qs &= " ORDER BY i.dtadoc, i.nrdoc "
            dt = myDB.Leggi_Query(qs)



        Catch ex As Exception
            anomalia = ex.Message.ToString
        End Try

        Dim dtconta As DataTable
        Dim dtaree As DataTable
        Dim dtcesp As DataTable
        Dim strId As String = ""
        Dim idpnota As Long
        For Each dr As DataRow In dt.Rows
            idpnota = ClsLeggiCampi.Leggi_Long(dr.Item("idpnota"))
            If Not Cls_GF.Vuoto(strId) Then strId &= ","
            strId &= idpnota.ToString
        Next

        qs = "SELECT R.idpnota,R.riga,R.causale, R.conto,isnull(C.descri,'') AS descri,R.importo,CASE WHEN R.dareavere=4980736 then 'Dare' else 'Avere' END AS DareAvere, r.nota, r.cc1,r.cc2,r.cc3,r.cc4,r.cc5 "
        qs &= " FROM PNotaR AS R LEFT JOIN Pdc AS C ON R.conto = C.conto "
        qs &= " WHERE R.idpnota IN (" & strId & ")"
        dtconta = myDB.Leggi_Query(qs)
        dtconta.Columns.Add("cespite", Type.GetType("System.Boolean"))

        qs = "SELECT R.idpnota,R.area,R.importo FROM PNAree AS R "
        qs &= " WHERE R.idpnota In (" & strId & ")"
        dtaree = myDB.Leggi_Query(qs)
        dtaree.Columns.Add("descri", Type.GetType("System.String"))

        qs = "SELECT cespite,iddocacq,iddocrigaacq FROM Cespiti WHERE iddocacq IN (" & strId & ")"
        dtcesp = myDB.Leggi_Query(qs)

        Dim dtincr As DataTable
        qs = "SELECT cespite,iddoc,iddocriga FROM CesIncr WHERE iddoc IN (" & strId & ")"
        dtincr = myDB.Leggi_Query(qs)

        myDB.Finalizza_e_Chiudi_Connessione()

        Dim drs() As DataRow
        For Each dra As DataRow In dtaree.Rows
            drs = dtanagaree.Select("codice='" & ClsScriviCampi.Scrivi_Text(dra.Item("area")) & "'")
            If drs.Count > 0 Then
                dra.Item("descri") = drs(0).Item("descrizione")
            Else
                dra.Item("descri") = ""
            End If
        Next

        For Each drr As DataRow In dtconta.Rows

        Next


        Dim myDBg As New ClsDatabase("GruppoPollini", False)
        Try
            If dt IsNot Nothing Then
                Dim datiFt As FatturaRicevuta

                Dim datiConta As List(Of StrutturaContabilizzazione)
                Dim datiAree As List(Of StrutturaAreeCompetenza)
                Dim cespite As Boolean
                For Each dr As DataRow In dt.Rows
                    tracciato = ""

                    datiConta = New List(Of StrutturaContabilizzazione)
                    datiAree = New List(Of StrutturaAreeCompetenza)
                    datiFt = New FatturaRicevuta
                    With datiFt
                        .Data = ClsLeggiCampi.Leggi_DateS(dr.Item("dtadoc"))
                        .Numero = ClsLeggiCampi.Leggi_Text(dr.Item("nrdoc"))

                        If ClsLeggiCampi.Leggi_Inte(dr.Item("segnoiva")) = 327681 Then
                            .NotaCredito = True
                        Else
                            .NotaCredito = False
                        End If

                        .ID = ClsLeggiCampi.Leggi_Long(dr.Item("idpnota"))
                        .Importo = ClsLeggiCampi.Leggi_Decimal(dr.Item("importo"))
                        .Ragione_Sociale = ClsLeggiCampi.Leggi_Text(dr.Item("ragsoc"))
                        .Partita_Iva = ClsLeggiCampi.Leggi_Text(dr.Item("partiva"))
                        .NomeFile = ClsLeggiCampi.Leggi_Text(dr.Item("nomefile"))

                        'ricava tracciato XML della fattura
                        tracciato = RitornaJsonXmlFatturaRicevuta(myDBg, .ID, dbazienda)

                        .TracciatoXML = tracciato


                        For Each drr As DataRow In dtconta.Select("idpnota=" & .ID.ToString)
                            cespite = False
                            drs = dtcesp.Select("iddocacq=" & .ID.ToString & " AND iddocrigaacq=" & ClsLeggiCampi.Leggi_Inte(drr.Item("riga")))
                            If drs.Count > 0 Then
                                cespite = True
                            Else
                                drs = dtincr.Select("iddoc=" & .ID.ToString & " AND iddocriga=" & ClsLeggiCampi.Leggi_Inte(drr.Item("riga")))
                                If drs.Count > 0 Then
                                    cespite = True
                                End If
                            End If


                            datiConta.Add(New StrutturaContabilizzazione With
                                          {.RigaRegistrazione = ClsLeggiCampi.Leggi_Inte(drr.Item("riga")),
                                           .Conto = ClsLeggiCampi.Leggi_Text(drr.Item("conto")),
                                          .Descrizione = ClsLeggiCampi.Leggi_Text(drr.Item("descri")),
                                          .Importo = ClsLeggiCampi.Leggi_Decimal(drr.Item("importo")),
                                          .DareAvere = ClsLeggiCampi.Leggi_Text(drr.Item("dareavere")),
                                          .Nota = ClsLeggiCampi.Leggi_Text(drr.Item("nota")),
                                          .CC1 = ClsLeggiCampi.Leggi_Text(drr.Item("cc1")),
                                          .CC2 = ClsLeggiCampi.Leggi_Text(drr.Item("cc2")),
                                          .CC3 = ClsLeggiCampi.Leggi_Text(drr.Item("cc3")),
                                          .CC4 = ClsLeggiCampi.Leggi_Text(drr.Item("cc4")),
                                          .CC5 = ClsLeggiCampi.Leggi_Text(drr.Item("cc5")),
                                          .Cespite = cespite})

                        Next

                        For Each dra As DataRow In dtaree.Select("idpnota=" & .ID.ToString)
                            datiAree.Add(New StrutturaAreeCompetenza With {
                                         .Area = ClsLeggiCampi.Leggi_Text(dra.Item("area")),
                                         .Descrizione = ClsLeggiCampi.Leggi_Text(dra.Item("descri")),
                                         .Importo = ClsLeggiCampi.Leggi_Decimal(dra.Item("importo"))})
                        Next

                        .Contabilizzazione = datiConta
                        .AreeCompetenza = datiAree

                        datiConta = Nothing
                        datiAree = Nothing

                    End With


                    ret.Add(datiFt)
                    datiFt = Nothing
                Next

            End If
        Catch
        End Try
        myDBg.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function

    Protected Function RitornaJsonXmlFatturaRicevuta(ByRef myDB As ClsDatabase, ByVal idpnota&, ByVal dbazienda$) As String
        Dim ret As String = ""
        Try
            Dim qs As String
            Dim dt As DataTable
            qs = "Select jsonXml FROM DataXml_DocRicevuti  "
            qs &= " WHERE dbazienda='" & dbazienda & "' AND idpnota=" & idpnota.ToString
            dt = myDB.Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("jsonXml"))
            End If
        Catch ex As Exception
        End Try
        Return ret
    End Function
End Class
