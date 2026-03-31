Imports MySql.Data.MySqlClient
Imports System.Data


Public Class ClsDBMail


    Public Shared DBSERVER As String
    Public Shared USSERVER As String
    Public Shared PSSERVER As String
    Public Shared NOMEDB As String


    Public Shared debug As Boolean = False
    '--------------------------------------------------
    Public Const TipoDB As Integer = TipoMYSQL

    Public Const TipoMDB As Integer = 1
    Public Const TipoMYSQL As Integer = 2
    Public Const TipoOLESQL As Integer = 3


    Private mConnessione As MySqlConnection
    Private mTransazione As MySqlTransaction

    Private mEsito As Boolean
    Private mTestConnessione As Boolean

    Private mDati As Struttura

    Public Shared SRV_DEFAULT$ = "smtp.office365.com"
    Public Shared USR_DEFAULT$ = "fatture@pollinisrl.it"
    Public Shared PSW_DEFAULT$ = "2cpBLjEK"
    Public Shared POR_DEFAULT% = 587
    Public Const SSL_DEFAULT As Boolean = True
    Public Const CFL_DEFAULT As Boolean = False 'rich conf. lettura


    Public ReadOnly Property TestConnessione As Boolean
        Get
            Return mTestConnessione
        End Get
    End Property

    Public Structure Struttura
        Dim indi_mittente As String
        Dim nome_visualizzato As String
        Dim destinatari As String
        Dim ccn As String
        Dim cc As String
        Dim oggetto As String
        Dim messaggio As String
        Dim tenta_reinvio As Boolean
        Dim allegato1 As String
        Dim allegato2 As String
        Dim allegato3 As String
        Dim nomefile1 As String
        Dim nomefile2 As String
        Dim nomefile3 As String
        Dim srv As String
        Dim user As String
        Dim pswd As String
        Dim ssl As Boolean
        Dim conflettura As Boolean
        Dim identificativo As String
        Dim invia_dal As String
        Dim porta As String

    End Structure

    Public Property Connessione_MySQL As MySqlConnection
        Get
            Return mConnessione
        End Get
        Set(ByVal value As MySqlConnection)
            mConnessione = value
        End Set
    End Property

    Public Property DatiMail As Struttura
        Get
            Return mDati
        End Get
        Set(value As Struttura)
            mDati = value
        End Set
    End Property

    Public Property transazione_MySQL As MySqlTransaction
        Get
            Return mTransazione
        End Get
        Set(ByVal value As MySqlTransaction)
            mTransazione = value
        End Set
    End Property

    Public ReadOnly Property Esito As Boolean
        Get
            Return mEsito
        End Get
    End Property


    Private Function Stringa_Connessione_Sql() As String

        DBSERVER = "195.231.18.130"
        NOMEDB = "dbmail"
        USSERVER = "valore"
        PSSERVER = "Valore2022*"


        Return "Server=" & DBSERVER & ";Database=" & NOMEDB & ";User id=" & USSERVER & ";Pwd=" & PSSERVER & ";Port=3306;CharSet=utf8;"



    End Function


    Public Sub New()
        If mConnessione IsNot Nothing Then
            If mConnessione.State = ConnectionState.Open Then
                Finalizza_e_Chiudi_Connessione()
                mConnessione.Dispose()

            End If
        End If
        mConnessione = Nothing
        mConnessione = New MySqlConnection(Stringa_Connessione_Sql)
        Inizializza_Record()
    End Sub

    Public Sub New(apri_con_transazione As Boolean)
        If mConnessione IsNot Nothing Then
            If mConnessione.State = ConnectionState.Open Then
                Finalizza_e_Chiudi_Connessione()
                mConnessione.Dispose()

            End If
        End If
        mConnessione = Nothing
        mConnessione = New MySqlConnection(Stringa_Connessione_Sql)
        Apri_Connessione(apri_con_transazione)
        Inizializza_Record()
    End Sub

    Private Sub Inizializza_Record()
        mDati = New Struttura
        With mDati
            .indi_mittente = ""
            .nome_visualizzato = ""
            .destinatari = ""
            .ccn = ""
            .oggetto = ""
            .messaggio = ""
            .allegato1 = ""
            .allegato2 = ""
            .allegato3 = ""
            .nomefile1 = ""
            .nomefile2 = ""
            .nomefile3 = ""
            .srv = SRV_DEFAULT
            .user = USR_DEFAULT
            .pswd = PSW_DEFAULT
            .tenta_reinvio = False
            .ssl = SSL_DEFAULT
            .conflettura = CFL_DEFAULT
            .cc=""
            .invia_dal = ""
            .porta = POR_DEFAULT.ToString

            If debug = True Then
                .indi_mittente = "c.floreancigh@datimedia.it"
                .srv = "smtps.aruba.it"
                .user = "c.floreancigh@datimedia.it"
                .pswd = "26041977"
                .porta = "465"
            End If
        End With
    End Sub

    Private Sub Connettiti()
        Dim passato As Boolean
        Dim conta%

        conta = 0
        passato = False
        Do While passato = False
            If conta > 10 Then mTestConnessione = False : Exit Sub
            Try
                mConnessione.Open()
                passato = True
                mTestConnessione = True
            Catch
                conta += 1
                passato = False
                System.Threading.Thread.Sleep(100)
            End Try
        Loop
    End Sub

    Public Sub Genera_Mail_da_Inviare()
        Dim qs As String

        With mDati
            qs = "INSERT INTO dbmail.testa(mittente,nomemittente,destinatario,cc,ccn,oggetto,messaggio,allegato1,allegato2,allegato3,nomefile1,nomefile2,nomefile3,srv,usern,pswd,usa_ssl,richiedi_conf_lettura,datacreazione,identificativo,invia_dal,porta)"
            qs &= " VALUES("
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.indi_mittente) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.nome_visualizzato) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.destinatari) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.cc) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.ccn) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.oggetto) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.messaggio) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.allegato1) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.allegato2) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.allegato3) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.nomefile1) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.nomefile2) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.nomefile3) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.srv) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.user) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.pswd) & "',"
            qs &= mDati.ssl.ToString & ","
            qs &= mDati.conflettura.ToString & ","
            qs &= "Now(),"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.identificativo) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Date_MySQL(mDati.invia_dal) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(mDati.porta) & "'"
            qs &= ")"

        End With

        Scrivi_Query(qs)
    End Sub


    Public Function Apri_Connessione(ByVal con_transazione As Boolean) As Boolean
        Connettiti()
        Return mTestConnessione
    End Function

    Public Function Leggi_Query(ByVal qs As String) As DataTable
        If mConnessione Is Nothing Then Return Nothing
        Dim dt As New DataTable
        Dim ds As New DataSet
        Dim da As MySqlDataAdapter
        Dim cmd As MySqlCommand
        If mConnessione.State = ConnectionState.Open Then
            Try
                cmd = New MySqlCommand(qs, mConnessione)
                If mTransazione Is Nothing = False Then cmd.Transaction = mTransazione
                da = New MySqlDataAdapter(cmd)
                da.Fill(ds, "Tabella")
                dt = ds.Tables(0)

            Catch e As MySqlException
                dt = Nothing

            Catch eg As Exception
                dt = Nothing
            End Try



        End If
        Return dt
    End Function

    Public Sub Scrivi_Query(ByVal qs As String)
        If mConnessione Is Nothing Then Exit Sub
        If mConnessione.State = ConnectionState.Open Then
            Dim command As New MySqlCommand(qs, mConnessione)
            command.Transaction = mTransazione
            Try
                command.ExecuteNonQuery()
                command = Nothing
                mEsito = True
            Catch e As Exception
                mEsito = False
                If mTransazione Is Nothing = False Then Annulla_Transazione_MySQL()
            End Try
        End If
    End Sub

    Private Sub Annulla_Transazione_MySQL()
        Try
            mTransazione.Rollback()
        Catch ex As MySqlException
        End Try
    End Sub

    Public Function Finalizza_e_Chiudi_Connessione() As Boolean
        Dim ret As Boolean = False
        If mConnessione Is Nothing Then Return True
        If mConnessione.State = ConnectionState.Open Then
            If mTransazione Is Nothing = False Then
                If mEsito = True Then
                    Try
                        mTransazione.Commit()
                        ret = True
                    Catch
                        Annulla_Transazione_MySQL()
                        ret = False
                    Finally
                        mConnessione.Close()
                    End Try
                Else
                    ret = False
                    mConnessione.Close()
                End If
            Else
                ret = mEsito
                mConnessione.Close()
            End If
        End If
        Return ret
    End Function




End Class
