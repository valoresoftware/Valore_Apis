Imports System.Data

Imports DocumentFormat.OpenXml.Office2013.Excel

Public Class Cls_DocAcq_API
    Private doc As Documento


    Public Structure Intestazione
        Public numero_documento As String
        Public data_documento As String
        Public piva_fornitore As String
        Public azienda_destinazione As String
    End Structure

    Public Structure Articoli
        Public codice_prodotto As String
        Public descrizione_merce As String
        Public colli As Integer?
        Public quantita As Double?
        Public peso As Integer?
        Public prezzo As Double?

        Public sconto As String


    End Structure

    Public Structure Documento

        Public intestazione As Intestazione
        Public articoli As List(Of Articoli)
    End Structure
    Private num_creato As String
    Public Shared Function Test_Documento_di_Acquisto_gia_Importato(ByVal dbazienda$, ByVal piva_fornitore As String, ByVal nrdoc$, ByVal dtadoc$) As Boolean
        Dim ret As Boolean = False



        Return ret
    End Function

    Public Function Importa_DDT(ByVal jsonData As String, ByVal datafile As String, ByRef tracciato_valido As Boolean, ByRef dati_validi As Boolean, ByRef motivo As String, ByRef gia_importato As Boolean, ByVal forza_importazione As Boolean, ByVal sezionale As String) As Boolean


        'inizializza
        tracciato_valido = True
        dati_validi = True
        gia_importato = False
        motivo = ""
        '============


        Try
            doc = Newtonsoft.Json.JsonConvert.DeserializeObject(Of Documento)(jsonData)
        Catch ex As Exception
            tracciato_valido = False
            motivo = ex.Message.ToString
            Return False
        End Try

        tracciato_valido = True



        Dim dbazienda As String = doc.intestazione.azienda_destinazione
        'check destinatario
        If Test_Destinatario(dbazienda) = False Then
            dati_validi = False
            motivo = "azienda di destinazione non identificata"
            Return False
        End If

        Dim codforn As String = ""

        'check mittente
        If Test_Mittente(dbazienda, codforn) = False Then
            dati_validi = False
            motivo = "fornitore non identificato"
            Return False
        End If

        'check intestazione
        Dim motivo_intestazione As String = ""
        If Test_Intestazione(motivo_intestazione) = False Then
            dati_validi = False
            motivo = "dati intestazione non validi: " & motivo_intestazione
            Return False
        End If

        If Test_Documento_di_Acquisto_gia_Importato(dbazienda, codforn, doc.intestazione.numero_documento, doc.intestazione.data_documento) = True Then
            gia_importato = True
            Return False
        End If

        'check articoli
        If Test_Presenza_Articoli() = False Then
            dati_validi = False
            motivo = "nessun articolo rilevato"
            Return False
        End If

        Dim deposito$
        deposito = Decodifica_Deposito()

        Dim idcreato As Long
        Dim esito As Boolean

        num_creato = ""

        esito = Crea_DDT_Acquisto(dbazienda, codforn, deposito, sezionale, motivo, idcreato)
        If esito = True And Not Cls_GF.Vuoto(datafile) Then
            Dim myCls As New Cls_Documenti_Acquisto_Testa
            myCls.Associa_Documento(dbazienda, idcreato, datafile)
        End If


        Return esito

    End Function

    Private Function Decodifica_Deposito()
        Return "BEDI"
    End Function

    Private Function Crea_DDT_Acquisto(ByVal dbazienda As String, ByVal fornitore As String, ByVal deposito As String, ByVal sezionale As String, ByRef motivo As String, ByRef idcreato As Long) As Boolean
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
        myTesta.NumDDT = doc.intestazione.numero_documento
        myTesta.dataDDT = doc.intestazione.data_documento
        myTesta.CauDesc = "ACQUISTO"
        myTesta.EUnDDT = True   'serve per indicare quelli da importazione
        myTesta.TipoDoc = 1600
        myTesta.Tipologia = 234000
        myTesta.TipoCliFor = Cls_Clienti_Fornitori.CONST_FORNITO


        myTesta.Colli = doc.articoli.Count

        myTesta.CauMov = "ACQ"

        myTesta.CliFor = fornitore
        myTesta.Divisa = "EUR"

        myTesta.NsRif = ""


        myTesta.DtaDoc = Cls_GF.Data_Stringa(Date.Now.Date)
        myTesta.DtaReg = Cls_GF.Data_Stringa(Date.Now.Date)

        myTesta.RegIVA = Cls_GF.Sinistra(sezionale, 2)

        myTesta.DepoFase1 = deposito
        myTesta.Lingua = "ITA"
        Dim art_letto As String
        Dim riga As Integer = 0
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


            myRiga.CliFor = fornitore


            If articolo.colli.HasValue Then myRiga.NrColli = articolo.colli
            If articolo.quantita.HasValue Then myRiga.Quantita = articolo.quantita Else myRiga.Quantita = 1

            myRiga.TipoCliFor = Cls_Clienti_Fornitori.CONST_FORNITO
            myRiga.UnMis = "NR"

            If articolo.prezzo.HasValue Then myRiga.ValUnit = articolo.prezzo
            If articolo.peso.HasValue Then myRiga.PesoNetto = articolo.peso

            If Not Cls_GF.Vuoto(articolo.sconto) Then myRiga.ScontoFormula = articolo.sconto



            'myRiga.Imponibile = Math.Round(myRiga.Quantita * myRiga.ValUnit, 2, MidpointRounding.AwayFromZero)

            myRiga.Imponibile = Math.Round(Cls_Calcoli_Importi.Calcola_Imponibile(myRiga.Quantita, myRiga.ValUnit, myRiga.ScontoFormula, ""), 2)

            myRighe.Add(myRiga)
            myRiga = Nothing
        Next

        Dim myDB As New ClsDatabase(dbazienda, True)

        iva_default = Cls_Contabilita.Ritorna_IVA_Default(myDB)

        Dim numero_nuovo&
        Dim num_protocollo$

        numero_nuovo = Cls_Numerazioni.Ritorna_Campo_Num(myDB, Cls_Numerazioni.VBolleA, sezionale) + 1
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

        If myDB.Esito = True Then Cls_Numerazioni.Aggiorna_Campo_Num(myDB, Cls_Numerazioni.VBolleA, numero_nuovo, sezionale)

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
    Private Function Test_Destinatario(ByRef dbazienda As String) As Boolean

        'cerca l'identificazione del dbazienda dalla p.iva
        Dim myDB As New ClsDatabase("GruppoPollini", False)
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT dbazienda FROM Aziende WHERE dbazienda='" & ClsScriviCampi.Scrivi_Text(dbazienda) & "'"
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then Return False

        dbazienda = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("dbazienda"))

        Return True
    End Function

    Private Function Test_Mittente(ByVal dbazienda As String, ByRef fornitore As String) As Boolean
        fornitore = ""


        Dim myDB As New ClsDatabase(dbazienda, False)
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT clifor FROM CFAnagra WHERE partiva='" & ClsScriviCampi.Scrivi_Text(doc.intestazione.piva_fornitore) & "'"
        qs &= " AND disattivo=0 AND tipoclifor=" & Cls_Clienti_Fornitori.CONST_FORNITO.ToString
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then Return False

        fornitore = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("clifor"))

        Return True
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
End Class
