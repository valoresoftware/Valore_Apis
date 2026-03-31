Imports DocumentFormat.OpenXml.Drawing
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Net.Mail
Imports System.Net.Mime

Imports System.Data
Public Class Cls_Iban
    Public Structure StrutturaRichiesta
        Dim dbazienda As String
        Dim tipodoc As Integer
        Dim iddoc As Long
        Dim riferimento As String
        Dim importo As Double
        Dim nota As String
        Dim privato_azienda As String
        Dim clifor As String
        Dim tipoclifor As Integer
        Dim soggetto As String
        Dim cognome As String
        Dim nome As String
        Dim ragsoc As String
        Dim indirizzo As String
        Dim cap As String
        Dim comune As String
        Dim iban As String 'predefinito se codificato
        Dim cellulare As String
        Dim indirizzo_mail As String
    End Structure

    Public Structure StrutturaReinoltro
        Dim idmodulo As Integer
    End Structure



    Private NomeTabella As String = "iban_appoggio" 'inserire il nome o la costante della tabella del DB	

    Public Structure Struttura
        Dim id As Long
        Dim data_creazione As String
        Dim dbazienda As String
        Dim tipodoc As Integer
        Dim iddoc As Integer
        Dim riferimento As String
        Dim importo As Double
        Dim nota As String
        Dim privato_azienda As String
        Dim clifor As String
        Dim tipoclifor As Integer
        Dim token As String
        Dim soggetto As String
        Dim cognome As String
        Dim nome As String
        Dim ragsoc As String
        Dim indirizzo As String
        Dim cap As String
        Dim comune As String
        Dim iban As String
        Dim beneficiario As String
        Dim acquisito As Boolean
        Dim data_acquisizione As String
        Dim data_sblocco As String
        Dim sbloccato As Boolean
        Dim utente_sblocco As String
        Dim cellulare As String
        Dim indirizzo_mail As String
    End Structure

    Private mTesta As Struttura


    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        With mTesta
            .id = 0
            .data_creazione = ClsDatabase.VUOTO
            .dbazienda = ClsDatabase.VUOTO
            .tipodoc = 0
            .iddoc = 0
            .riferimento = ClsDatabase.VUOTO
            .importo = 0
            .nota = ClsDatabase.VUOTO
            .privato_azienda = ClsDatabase.VUOTO
            .clifor = ClsDatabase.VUOTO
            .tipoclifor = 0
            .token = ClsDatabase.VUOTO
            .soggetto = ClsDatabase.VUOTO
            .cognome = ClsDatabase.VUOTO
            .nome = ClsDatabase.VUOTO
            .ragsoc = ClsDatabase.VUOTO
            .indirizzo = ClsDatabase.VUOTO
            .cap = ClsDatabase.VUOTO
            .comune = ClsDatabase.VUOTO
            .iban = ClsDatabase.VUOTO
            .beneficiario = ClsDatabase.VUOTO
            .acquisito = False
            .data_acquisizione = ClsDatabase.VUOTO
            .data_sblocco = ClsDatabase.VUOTO
            .sbloccato = False
            .utente_sblocco = ClsDatabase.VUOTO
            .cellulare = ClsDatabase.VUOTO
            .indirizzo_mail = ClsDatabase.VUOTO
        End With

    End Sub



    Public Sub Inizializza_Lettura(ByRef myDB As Cls_DBCentroServizi, ByVal codice As String)
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow
        Dim NB As Struttura

        qs = "SELECT * FROM " & NomeTabella & " WHERE token='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
        dt = myDB.Leggi_Query(qs)


        If dt.Rows.Count > 0 Then

            dr = dt.Rows(0)
            With mTesta
                .id = ClsLeggiCampi.Leggi_Long(dr("id"))
                .data_creazione = ClsLeggiCampi.Leggi_DateS(dr("data_creazione"))
                .dbazienda = ClsLeggiCampi.Leggi_Text(dr("dbazienda"))
                .tipodoc = ClsLeggiCampi.Leggi_Inte(dr("tipodoc"))
                .iddoc = ClsLeggiCampi.Leggi_Inte(dr("iddoc"))
                .riferimento = ClsLeggiCampi.Leggi_Text(dr("riferimento"))
                .importo = ClsLeggiCampi.Leggi_Ddouble(dr("importo"))
                .nota = ClsLeggiCampi.Leggi_Text(dr("nota"))
                .privato_azienda = ClsLeggiCampi.Leggi_Text(dr("privato_azienda"))
                .clifor = ClsLeggiCampi.Leggi_Text(dr("clifor"))
                .tipoclifor = ClsLeggiCampi.Leggi_Inte(dr("tipoclifor"))
                .token = ClsLeggiCampi.Leggi_Text(dr("token"))
                .soggetto = ClsLeggiCampi.Leggi_Text(dr("soggetto"))
                .cognome = ClsLeggiCampi.Leggi_Text(dr("cognome"))
                .nome = ClsLeggiCampi.Leggi_Text(dr("nome"))
                .ragsoc = ClsLeggiCampi.Leggi_Text(dr("ragsoc"))
                .indirizzo = ClsLeggiCampi.Leggi_Text(dr("indirizzo"))
                .cap = ClsLeggiCampi.Leggi_Text(dr("cap"))
                .comune = ClsLeggiCampi.Leggi_Text(dr("comune"))
                .iban = ClsLeggiCampi.Leggi_Text(dr("iban"))
                .beneficiario = ClsLeggiCampi.Leggi_Text(dr("beneficiario"))
                .acquisito = ClsLeggiCampi.Leggi_Bool(dr("acquisito"))
                .data_acquisizione = ClsLeggiCampi.Leggi_DateS(dr("data_acquisizione"))
                .data_sblocco = ClsLeggiCampi.Leggi_DateS(dr("data_sblocco"))
                .sbloccato = ClsLeggiCampi.Leggi_Bool(dr("sbloccato"))
                .utente_sblocco = ClsLeggiCampi.Leggi_Text(dr("utente_sblocco"))
                .cellulare = ClsLeggiCampi.Leggi_Text(dr("cellulare"))
                .indirizzo_mail = ClsLeggiCampi.Leggi_Text(dr("indirizzo_mail"))

            End With
        End If
    End Sub

    Public Sub Inizializza_Lettura(ByRef myDB As Cls_DBCentroServizi, ByVal id As Long)
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow
        Dim NB As Struttura

        qs = "SELECT * FROM " & NomeTabella & " WHERE id=" & id.ToString
        dt = myDB.Leggi_Query(qs)


        If dt.Rows.Count > 0 Then

            dr = dt.Rows(0)
            With mTesta
                .id = ClsLeggiCampi.Leggi_Long(dr("id"))
                .data_creazione = ClsLeggiCampi.Leggi_DateS(dr("data_creazione"))
                .dbazienda = ClsLeggiCampi.Leggi_Text(dr("dbazienda"))
                .tipodoc = ClsLeggiCampi.Leggi_Inte(dr("tipodoc"))
                .iddoc = ClsLeggiCampi.Leggi_Inte(dr("iddoc"))
                .riferimento = ClsLeggiCampi.Leggi_Text(dr("riferimento"))
                .importo = ClsLeggiCampi.Leggi_Ddouble(dr("importo"))
                .nota = ClsLeggiCampi.Leggi_Text(dr("nota"))
                .privato_azienda = ClsLeggiCampi.Leggi_Text(dr("privato_azienda"))
                .clifor = ClsLeggiCampi.Leggi_Text(dr("clifor"))
                .tipoclifor = ClsLeggiCampi.Leggi_Inte(dr("tipoclifor"))
                .token = ClsLeggiCampi.Leggi_Text(dr("token"))
                .soggetto = ClsLeggiCampi.Leggi_Text(dr("soggetto"))
                .cognome = ClsLeggiCampi.Leggi_Text(dr("cognome"))
                .nome = ClsLeggiCampi.Leggi_Text(dr("nome"))
                .ragsoc = ClsLeggiCampi.Leggi_Text(dr("ragsoc"))
                .indirizzo = ClsLeggiCampi.Leggi_Text(dr("indirizzo"))
                .cap = ClsLeggiCampi.Leggi_Text(dr("cap"))
                .comune = ClsLeggiCampi.Leggi_Text(dr("comune"))
                .iban = ClsLeggiCampi.Leggi_Text(dr("iban"))
                .beneficiario = ClsLeggiCampi.Leggi_Text(dr("beneficiario"))
                .acquisito = ClsLeggiCampi.Leggi_Bool(dr("acquisito"))
                .data_acquisizione = ClsLeggiCampi.Leggi_DateS(dr("data_acquisizione"))
                .data_sblocco = ClsLeggiCampi.Leggi_DateS(dr("data_sblocco"))
                .sbloccato = ClsLeggiCampi.Leggi_Bool(dr("sbloccato"))
                .utente_sblocco = ClsLeggiCampi.Leggi_Text(dr("utente_sblocco"))
                .cellulare = ClsLeggiCampi.Leggi_Text(dr("cellulare"))
                .indirizzo_mail = ClsLeggiCampi.Leggi_Text(dr("indirizzo_mail"))

            End With
        End If
    End Sub


    Public Function Salva_Dati(ByRef myDB As Cls_DBCentroServizi, ByVal tipo_salvataggio As TipoOperazione, ByRef dati As Struttura) As Boolean
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 28
        numero_campo_id = 0
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "id"
        campi(1) = "data_creazione"
        campi(2) = "dbazienda"
        campi(3) = "tipodoc"
        campi(4) = "iddoc"
        campi(5) = "riferimento"
        campi(6) = "importo"
        campi(7) = "nota"
        campi(8) = "privato_azienda"
        campi(9) = "clifor"
        campi(10) = "tipoclifor"
        campi(11) = "token"
        campi(12) = "cognome"
        campi(13) = "nome"
        campi(14) = "ragsoc"
        campi(15) = "indirizzo"
        campi(16) = "cap"
        campi(17) = "comune"
        campi(18) = "iban"
        campi(19) = "beneficiario"
        campi(20) = "acquisito"
        campi(21) = "data_acquisizione"
        campi(22) = "data_sblocco"
        campi(23) = "sbloccato"
        campi(24) = "utente_sblocco"
        campi(25) = "cellulare"
        campi(26) = "indirizzo_mail"
        campi(27) = "soggetto"

        'scrivi valori
        With mTesta
            valori(0).v_l = .id : valori(0).quale = ClsDatabase.v_long
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.data_creazione) 'viene passata la stringa cod x mysql
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.dbazienda)
            valori(3).v_i = .tipodoc : valori(3).quale = ClsDatabase.v_integer
            valori(4).v_i = .iddoc : valori(4).quale = ClsDatabase.v_integer
            valori(5).v_s = ClsScriviCampi.Scrivi_Text(.riferimento)
            valori(6).v_s = ClsScriviCampi.Scrivi_Double_SQL(.importo)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.nota)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.privato_azienda)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.clifor)
            valori(10).v_i = .tipoclifor : valori(10).quale = ClsDatabase.v_integer
            valori(11).v_s = ClsScriviCampi.Scrivi_Text(.token)
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.cognome)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.nome)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.ragsoc)
            valori(15).v_s = ClsScriviCampi.Scrivi_Text(.indirizzo)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.cap)
            valori(17).v_s = ClsScriviCampi.Scrivi_Text(.comune)
            valori(18).v_s = ClsScriviCampi.Scrivi_Text(.iban)
            valori(19).v_s = ClsScriviCampi.Scrivi_Text(.beneficiario)
            valori(20).v_b = .acquisito : valori(20).quale = ClsDatabase.v_boolean
            valori(21).v_s = ClsScriviCampi.Scrivi_Date_mySQL(.data_acquisizione)
            valori(22).v_s = ClsScriviCampi.Scrivi_Date_mySQL(.data_sblocco)
            valori(23).v_b = .sbloccato : valori(23).quale = ClsDatabase.v_boolean
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.utente_sblocco)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.cellulare)
            valori(26).v_s = ClsScriviCampi.Scrivi_Text(.indirizzo_mail)
            valori(27).v_s = ClsScriviCampi.Scrivi_Text(.soggetto)
            'autoincrementale
            If tipo_salvataggio = TipoOperazione.Inserimento Then
                For i% = 0 To numero_campi - 2
                    campi(i) = campi(i + 1)
                    valori(i) = valori(i + 1)
                Next
                numero_campi -= 1
            End If
        End With

        Dim qs As String
        qs = Cls_DBCentroServizi.Prepara_Querystring_SQL(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

        myDB.Scrivi_Query(qs)
        Return myDB.Esito
    End Function


    Public Function Crea_Token_Richiesta() As String
        Dim nuovoGuid As String = ""
        Dim trovato As Boolean = False

        Dim myDB As New Cls_DBCentroServizi(False, "ammi")
        Dim qs As String
        Dim dt As DataTable
        Do

            trovato = False
            Try
                nuovoGuid = Guid.NewGuid.ToString
            Catch
                nuovoGuid = ""
            End Try
            If Cls_GF.Vuoto(nuovoGuid) Then Exit Do
            qs = "SELECT id FROM iban_appoggio WHERE token='" & ClsScriviCampi.Scrivi_Text(nuovoGuid) & "'"
            dt = myDB.Leggi_Query(qs)

            If dt.Rows.Count > 0 Then
                trovato = True
            End If

        Loop Until trovato <> True
        myDB.Finalizza_e_Chiudi_Connessione()
        Return nuovoGuid
    End Function

    Private Function Test_Dati(ByRef dati As StrutturaRichiesta, ByRef errori As String) As Boolean
        errori = ""

        With dati
            If Cls_GF.Vuoto(.dbazienda) Then
                errori = "riferimento dbazienda mancante"
                Return False
            End If

            If .tipodoc = 0 Or .iddoc = 0 Then
                errori = "riferimento documento mancante"
                Return False
            End If

            'If .importo = 0 Then
            '    errori = "importo non presente"
            '    Return False
            'End If

            If Cls_GF.Vuoto(.privato_azienda) Then
                errori = "tipologia soggetto (privato/azienda) non presente"
                Return False
            End If


            If Cls_GF.Vuoto(.indirizzo_mail) And Cls_GF.Vuoto(.cellulare) Then
                errori = "indirizzo mail e numero cellulare non presenti"
                Return False
            End If




        End With



        Return True
    End Function

    Public Function Esegui_Reinvio_Richiesta(ByVal idmodulo%, ByRef errori As String) As Boolean
        Dim myDB As New Cls_DBCentroServizi(False, "ammi")
        Inizializza_Lettura(myDB, idmodulo)
        myDB.Finalizza_e_Chiudi_Connessione()

        Dim dati As New Struttura
        dati = mTesta

        Dim esito As Boolean = False

        Try
            If Not Cls_GF.Vuoto(dati.indirizzo_mail) Then
                Dim errore_mail As String = ""
                Try
                    esito = Genera_Mail(errore_mail)
                    errori = errore_mail
                Catch ex As Exception
                    Cls_FileLog.Scrivi("errore generazione mail iban token=" & mTesta.token & ": " & errore_mail)
                End Try
            End If
        Catch
        End Try

        Return esito

    End Function

    Public Function Esegui_Creazione_Richiesta(ByRef dati As StrutturaRichiesta, ByRef errori As String, Optional ByVal fittizia As Boolean = False) As Boolean
        Dim ret As Boolean
        errori = ""
        Dim new_token As String = ""
        new_token = Crea_Token_Richiesta()

        If fittizia = False Then
            If Cls_GF.Vuoto(new_token) Then
                errori = "problemi con la generazione del token univoco per la richiesta"
                Return False
            End If
        End If

        If fittizia = False Then
            If Test_Dati(dati, errori) = False Then
                Return False
            End If
        End If

        With mTesta
            .data_creazione = Date.Now.ToString("yyyy-MM-dd HH:mm:ss")
            .dbazienda = dati.dbazienda
            .tipodoc = dati.tipodoc
            .iddoc = dati.iddoc
            .riferimento = dati.riferimento
            .importo = dati.importo
            .nota = dati.nota
            .privato_azienda = dati.privato_azienda
            .clifor = dati.clifor
            .tipoclifor = dati.tipoclifor
            .token = new_token
            .soggetto = dati.soggetto
            .cognome = dati.cognome
            .nome = dati.nome
            .ragsoc = dati.ragsoc
            .indirizzo = dati.indirizzo
            .cap = dati.cap
            .comune = dati.comune
            .iban = dati.iban
            .cellulare = dati.cellulare
            .indirizzo_mail = dati.indirizzo_mail
        End With

        Dim myDB As New Cls_DBCentroServizi(True, "ammi")
        Salva_Dati(myDB, TipoOperazione.Inserimento, mTesta)
        ret = myDB.Finalizza_e_Chiudi_Connessione

        If fittizia = True Then Return ret

        If ret = True Then

            If Not Cls_GF.Vuoto(dati.indirizzo_mail) Then
                Dim errore_mail As String = ""
                Try
                    Genera_Mail(errore_mail)
                Catch ex As Exception
                    Cls_FileLog.Scrivi("errore generazione mail iban token=" & mTesta.token & ": " & errore_mail)
                End Try
            End If
            If Cls_GF.Vuoto(dati.indirizzo_mail) And Not Cls_GF.Vuoto(dati.cellulare) Then
                Try
                    Crea_e_Invia_SMS()
                Catch ex As Exception
                    Cls_FileLog.Scrivi("errore generazione/invio sms iban token=" & mTesta.token)
                End Try
            End If
        Else
            errori = Cls_Variabili.ERRORE_QUERY
        End If

        Return ret

    End Function

    Private Function Converti_Maiuscolo_Prima_Lettera(ByVal testo As String) As String
        Dim ret As String
        ret = testo
        ret = ret.ToLower

        Dim parole() As String
        parole = ret.Split(" "c)

        ret = ""

        Dim conv As String
        For Each p As String In parole
            conv = ""
            For c% = 0 To p.Length - 1
                If c = 0 Then conv &= p.Substring(c, 1).ToUpper Else conv &= p.Substring(c, 1).ToLower
            Next
            If Not Cls_GF.Vuoto(ret) Then ret &= " "
            ret &= conv
        Next
        Return ret
    End Function

    Private Function Componi_Messaggio() As String
        Dim testo As String = ""
        Dim nominativo As String = ""
        If Not Cls_GF.Vuoto(mTesta.ragsoc) Then
            nominativo = "Spett.le " & Converti_Maiuscolo_Prima_Lettera(mTesta.ragsoc)
        Else
            If Not Cls_GF.Vuoto(mTesta.soggetto) Then
                nominativo = "Gentile " & Converti_Maiuscolo_Prima_Lettera(mTesta.soggetto)
            Else
                nominativo = "Gentile Utente"
            End If
        End If

        testo &= "<div style='font-size: 1.3em; line-height: 1.2em'>"
        testo &= nominativo & ", <br /><br />"
        testo &= "con la presente, Le inviamo il link per accedere al modulo online da compilare <br />"
        testo &= "<br /><br />"
        testo &= "<a href='https://www.polliniservizi.it/modules/online/iban/mod.aspx?id=" & mTesta.token & "' title='Clicca per accedere al modulo'>"
        testo &= "Clicca qui per accedere al modulo</a>"
        testo &= "<br /><br />"
        If mTesta.importo = 0 Then
            'non mostrare testo importo
            testo &= "con i Suoi riferimenti bancari, necessari per poter procedere al pagamento <br />"
        Else
            testo &= "con i Suoi riferimenti bancari, necessari per poter procedere al pagamento dell'importo di &euro; " & Formattazione.Formatta(mTesta.importo, 2) & "<br />"
        End If
        testo &= "relativo a: " & mTesta.riferimento

        testo &= "<br /><br /><br />"
        testo &= "<img src='https://www.polliniservizi.it/modules/img/pollini_logo.jpg' style='width: 350px' alt='Logo Pollini' title='Logo Pollini' />"
        testo &= "<div style='clear: both; height: 1em'></div>"
        testo &= "<div style='font-size: medium'>"
        testo &= "<span>Pollini Lorenzo & Figli Srl</span>"
        testo &= "<div style='clear: both; height: 0.1em'></div>"
        testo &= "<span>Via Gavardina, 18</span>"
        testo &= "<div style='clear: both; height: 0.1em'></div>"
        testo &= "<span>25080 Bedizzole (BS)</span>"
        testo &= "<div style='clear: both; height: 0.1em'></div>"
        testo &= "</div>"
        testo &= "</div>"

        Return testo

    End Function



    Private Function Genera_Mail(ByRef errore As String) As Boolean
        Dim _mail As New ClsDBMail.Struttura
        Dim oggetto As String = "Modulo di comunicazione dell'Iban"
        Dim testo As String = Componi_Messaggio()
        Dim destinatario As String = mTesta.indirizzo_mail
        With _mail
            .nome_visualizzato = "Autodemolizione Pollini"
            .indi_mittente = "serviziweb@autodemolizionepollini.it"
            .destinatari = destinatario
            .oggetto = oggetto
            .messaggio = testo
            .allegato1 = ""
            .allegato2 = ""
            .allegato3 = ""
            .srv = "mail.autodemolizionepollini.it"
            .user = "serviziweb@autodemolizionepollini.it"
            .pswd = "!Gp!E05n63"
            .ssl = False
            .identificativo = "mail per modulo comunicazione iban rif. " & mTesta.token
            .porta = "0"
        End With

        Dim myCls As New ClsDBMail
        myCls.DatiMail = _mail

        myCls.Apri_Connessione(True)
        Try
            myCls.Genera_Mail_da_Inviare()
        Catch ex As Exception
            errore = ex.Message.ToString
        End Try
        Return myCls.Finalizza_e_Chiudi_Connessione()
    End Function

    Private Function Crea_e_Invia_SMS() As Boolean


    End Function
End Class
