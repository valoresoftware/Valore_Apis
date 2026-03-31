Option Explicit On
Imports System.Data
Imports System.Data.OleDb
Imports System.Data.SqlClient
Imports System.Security.Permissions
Imports MySql.Data.MySqlClient

Public Class Cls_Log

    Public Structure Struttura
        Dim Nome_DB As String
        Dim Tabella As String
        Dim Valore1 As String
        Dim Valore2 As String
        Dim Stato As Integer
        Dim Data_Ultima_Modifica As String
        Dim Utente_Ultima_Modifica As String
    End Structure

    Private Const TabellaLog As String = "Log"
    Private myLog As Struttura

    Private mmyDB As ClsLogDatabase
    Private mDatabase_log As Integer
    Private nomeDBforzato As String = ""

    Public Const STATO_MODIFICABILE% = 0
    Public Const STATO_INSERIMENTO% = 1
    Public Const STATO_MODIFICA% = 2
    Public Const STATO_NESSUNO% = -1

    Public Const Tentativi_Salvataggio% = 30

    Public Property myDB As ClsLogDatabase
        Get
            Return mmyDB
        End Get
        Set(value As ClsLogDatabase)
            mmyDB = value
        End Set
    End Property

    Public Property quale_db_log As Integer
        Get
            Return mDatabase_log
        End Get
        Set(value As Integer)
            mDatabase_log = value
        End Set
    End Property

    Public Property StrutturaLog As Struttura
        Get
            Return myLog
        End Get
        Set(value As Struttura)
            myLog = value
        End Set
    End Property

    Private mDBLog As String = ""

    Public Sub New(Optional ByVal dblog As String = "")
        mDBLog = dblog
        SvuotaStruttura()
    End Sub

    Private Sub SvuotaStruttura()
        myLog.Nome_DB = ClsDatabase.VUOTO
        myLog.Tabella = ClsDatabase.VUOTO
        myLog.Valore1 = ClsDatabase.VUOTO
        myLog.Valore2 = ClsDatabase.VUOTO
        myLog.Stato = 0
        myLog.Data_Ultima_Modifica = ClsDatabase.VUOTO
        myLog.Utente_Ultima_Modifica = ClsDatabase.VUOTO
    End Sub

    Private Function NomeDBLog() As String

        If Not Cls_GF.Vuoto(mDBLog) Then
            Return mDBLog
        Else
            Return "pollini"
        End If

    End Function

    Public Sub Leggi_Stato(ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "")
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        Inizializza_Lettura(NomeDBLog, tabella, valore1, valore2, mmyDB)
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Sub Aggiorna_Stato(ByVal stato%, ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "")
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadCommitted)

        Inizializza_Scrittura(stato, Cls_Variabili.UTENTE_ATTIVO, DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"), tabella, valore1, valore2)
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Sub Ripristina_Stato(ByVal stato%, ByVal utente$, ByVal data$, ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "")
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadCommitted)

        If utente = String.Empty Then
            Inizializza_Cancellazione_Log_Vuoto(tabella, valore1, valore2)
        Else
            Inizializza_Scrittura(stato, utente, data, tabella, valore1, valore2)
        End If
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Sub Cancella_Log_Inserimento(ByVal utente$, ByVal tabella$)
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadCommitted)

        Inizializza_Cancella_Log_Inserimento(utente, tabella)
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Sub Cancella_Log_Eliminazione(ByVal tabella$, ByVal valore1$, ByVal valore2$)
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadCommitted)

        Inizializza_Cancella_Log_Eliminazione(tabella, valore1, valore2)
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Sub Pulisci_Log(ByVal utente$, Optional ByVal tabella$ = Nothing)
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadCommitted)

        Inizializza_Pulitura_Log(utente, tabella)
        mmyDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Function Record_Modificabile(ByRef utente_ultima_modifica As String, ByVal utente_che_sta_salvando$, ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "") As Boolean
        Dim ret As Boolean
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        ret = Record_Modificabile(utente_ultima_modifica, utente_che_sta_salvando, tabella, valore1, valore2, mmyDB)
        mmyDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function

    Public Function Tabella_In_Fase_di_Inserimento(ByRef utente_in_salvataggio As String, ByVal tabella$) As Boolean
        Dim ret As Boolean
        mmyDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        ret = Tabella_In_Fase_di_Inserimento(utente_in_salvataggio, tabella, mmyDB)
        mmyDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function



    Private Sub Inizializza_Lettura(ByVal qualedb$, ByVal tabella$, ByVal valore1$, ByVal valore2$, ByRef myDB As ClsLogDatabase)
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String

        Try
            queryString = "SELECT * FROM " & TabellaLog & " WHERE "
            queryString &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
            queryString &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
            If String.IsNullOrEmpty(valore2) = False Then queryString &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                myLog.Nome_DB = ClsLeggiCampi.Leggi_Text(dr("Nome_DB"))
                myLog.Tabella = ClsLeggiCampi.Leggi_Text(dr("Tabella"))
                myLog.Valore1 = ClsLeggiCampi.Leggi_Text(dr("Valore1"))
                myLog.Valore2 = ClsLeggiCampi.Leggi_Text(dr("Valore2"))
                myLog.Stato = ClsLeggiCampi.Leggi_Inte(dr("Stato"))
                myLog.Data_Ultima_Modifica = ClsLeggiCampi.Leggi_DateTimeS(dr("Data_Ultima_Modifica"))
                myLog.Utente_Ultima_Modifica = ClsLeggiCampi.Leggi_Text(dr("Utente_Ultima_Modifica"))
            Else
                myLog.Stato = STATO_NESSUNO
            End If

        Catch
            myLog.Stato = STATO_NESSUNO
        Finally
        End Try
    End Sub



    Private Function Record_Modificabile(ByRef utente_in_modifica As String, ByVal utente_che_sta_salvando$, ByVal tabella$, ByVal valore1$, ByVal valore2$, ByRef myDB As ClsLogDatabase) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim ret As Boolean
        Dim stato_ultimo As Integer
        Dim utente_ultimo As String = ""
        Dim qualedb As String = NomeDBLog()

        Try
            queryString = "SELECT Stato, Utente_Ultima_Modifica FROM " & TabellaLog & " WHERE "
            queryString &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
            queryString &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
            If String.IsNullOrEmpty(valore2) = False Then queryString &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                stato_ultimo = ClsLeggiCampi.Leggi_Inte(dr("Stato"))
                utente_ultimo = ClsLeggiCampi.Leggi_Text(dr("Utente_Ultima_Modifica"))
                If stato_ultimo = STATO_MODIFICA Then ret = False Else ret = True
            Else
                ret = True
            End If
        Catch
            ret = True
        Finally
        End Try
        utente_in_modifica = utente_ultimo
        Return ret
    End Function


    'End Function

    Private Function Tabella_in_Fase_di_Inserimento(ByRef utente_in_salvataggio As String, ByVal tabella$, ByRef myDB As ClsLogDatabase) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable
        Dim conn_da_chiudere As Boolean = False
        Dim queryString As String
        Dim ret As Boolean
        Dim qualedb As String = NomeDBLog()

        Try

            queryString = "SELECT Stato, Utente_Ultima_Modifica FROM " & TabellaLog & " WHERE "
            queryString &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
            queryString &= "stato=" & STATO_INSERIMENTO
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = True
                utente_in_salvataggio = ClsLeggiCampi.Leggi_Text(dr("utente_ultima_modifica"))
            Else
                ret = False
                utente_in_salvataggio = String.Empty
            End If
        Catch
            ret = False
        Finally
        End Try
        Return ret
    End Function



    Private Function LogGiaPresente(ByVal tabella$, ByVal valore1$, ByVal valore2$, ByRef myDB As ClsLogDatabase) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable
        Dim conn_da_chiudere As Boolean = False
        Dim queryString As String
        Dim ret As Boolean
        Dim qualedb As String = NomeDBLog()

        Try

            queryString = "SELECT Stato FROM " & TabellaLog & " WHERE "
            queryString &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
            queryString &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
            If String.IsNullOrEmpty(valore2) = False Then queryString &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then ret = True Else ret = False

        Catch
            ret = False
        Finally
        End Try

        Return ret
    End Function

    Private Sub Inizializza_Scrittura(ByVal stato%, ByVal utente$, ByVal data$, ByVal tabella$, ByVal valore1$, ByVal valore2$)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim numero_campo_id3%
        Dim numero_campo_id4%
        Dim j%
        Dim qs$
        qs = ""
        'Try
        numero_campi = 7
        numero_campo_id = 0
        numero_campo_id2 = 1
        numero_campo_id3 = 2
        numero_campo_id4 = 3

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        campi(0) = "Nome_DB"
        campi(1) = "Tabella"
        campi(2) = "Valore1"
        campi(3) = "Valore2"
        campi(4) = "Stato"
        campi(5) = "Data_Ultima_Modifica"
        campi(6) = "Utente_Ultima_Modifica"

        valori(0).v_s = NomeDBLog()
        valori(1).v_s = tabella
        valori(2).v_s = valore1
        valori(3).v_s = valore2
        valori(4).v_i = stato : valori(4).quale = ClsDatabase.v_integer


        valori(5).v_s = ClsScriviCampi.Scrivi_DateTime_SQL(data)

        valori(6).v_s = ClsScriviCampi.Scrivi_Text(utente)

        If LogGiaPresente(tabella, valore1, valore2, mmyDB) = False Then
            qs = ClsLogDatabase.Prepara_Querystring_SQL(TabellaLog, TipoOperazione.Inserimento, numero_campi, valori, campi, numero_campo_id, -1)
        Else
            qs = ClsLogDatabase.Prepara_Querystring_SQL(TabellaLog, TipoOperazione.Modifica, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3, numero_campo_id4)
        End If

        If qs <> "" Then mmyDB.Scrivi_Query(qs)

    End Sub

    Private Sub Inizializza_Cancellazione_Log_Vuoto(ByVal tabella$, ByVal valore1$, ByVal valore2$)
        Dim qs$
        Dim qualedb As String = NomeDBLog()

        qs = "DELETE FROM " & TabellaLog & " WHERE "
        qs &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
        qs &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
        If String.IsNullOrEmpty(valore2) = False Then qs &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
        mmyDB.Scrivi_Query(qs)

    End Sub

    Private Sub Inizializza_Pulitura_Log(ByVal utente$, ByVal tabella$)
        Dim qs$
        Dim qualedb As String = NomeDBLog()

        qs = "UPDATE " & TabellaLog & " SET Stato=" & STATO_MODIFICABILE & " WHERE "
        qs &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "'"
        If tabella <> Nothing Then qs &= " AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "'"
        If Not Cls_GF.Vuoto(utente) Then qs &= " AND utente_ultima_modifica='" & ClsScriviCampi.Scrivi_Text(utente) & "'"
        mmyDB.Scrivi_Query(qs)

        qs = "DELETE FROM " & TabellaLog & " WHERE "
        qs &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "'"
        qs &= " AND valore1='' AND valore2=''"
        If Not Cls_GF.Vuoto(utente) Then qs &= " AND utente_ultima_modifica='" & ClsScriviCampi.Scrivi_Text(utente) & "'"
        mmyDB.Scrivi_Query(qs)

    End Sub

    Private Sub Inizializza_Cancella_Log_Inserimento(ByVal utente$, ByVal tabella$)
        Dim qs$
        Dim qualedb As String = NomeDBLog()

        qs = "DELETE FROM " & TabellaLog & " WHERE "
        qs &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
        qs &= "utente_ultima_modifica='" & ClsScriviCampi.Scrivi_Text(utente) & "' AND Stato=" & STATO_INSERIMENTO
        mmyDB.Scrivi_Query(qs)
    End Sub

    Private Sub Inizializza_Cancella_Log_Eliminazione(ByVal tabella$, ByVal valore1$, ByVal valore2$)
        Dim qs$
        Dim qualedb As String = NomeDBLog()

        qs = "DELETE FROM " & TabellaLog & " WHERE "
        qs &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
        qs &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
        If String.IsNullOrEmpty(valore2) = False Then qs &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
        mmyDB.Scrivi_Query(qs)

    End Sub


    Private Function Salvataggio_in_Corso_Altro_Utente(ByRef utente_che_sta_salvando As String, ByVal tabella1$, ByVal tabella2$) As Boolean
        Dim utente_salva_1$, utente_salva_2$
        Dim ins_salva_1 As Boolean, ins_salva_2 As Boolean

        If Not Cls_GF.Vuoto(tabella1) Then ins_salva_1 = Tabella_In_Fase_di_Inserimento(utente_salva_1, tabella1) Else ins_salva_1 = False
            If Not Cls_GF.Vuoto(tabella2) Then ins_salva_2 = Tabella_In_Fase_di_Inserimento(utente_salva_2, tabella2) Else ins_salva_2 = False

            If ins_salva_1 = True Then
                utente_che_sta_salvando = utente_salva_1
                Return True
            End If
            If ins_salva_2 = True Then
                utente_che_sta_salvando = utente_salva_2
                Return True
            End If

        Return False
    End Function

    
    Public Function Posso_Salvare(ByVal tabella1$, ByVal tabella2$, ByVal tentativi%, ByVal torna_messaggio As Boolean) As Boolean
        Dim utente_in_salvataggio As String
        Dim ret As Boolean = False
        Dim conta% = 1


        Do While conta < tentativi And ret = False
            If Salvataggio_in_Corso_Altro_Utente(utente_in_salvataggio, tabella1, tabella2) = False Then
                ret = True
                Exit Do
            Else
                ret = False

            End If
            conta += 1
            System.Threading.Thread.Sleep(500)
        Loop

        Return ret
    End Function

    Public Sub Aggiorna_Log_Per_Inserimento(ByVal tabella$)

        Aggiorna_Stato(Cls_Log.STATO_INSERIMENTO, tabella, "")

    End Sub

    Public Sub Aggiorna_Log_Per_Inserimento(ByVal tabella$, ByVal tabella2$)

        Aggiorna_Stato(Cls_Log.STATO_INSERIMENTO, tabella, tabella2)

    End Sub

    Public Sub Cancella_Log_Per_Inserimento(ByVal tabella$)

        Cancella_Log_Inserimento(Cls_Variabili.UTENTE_ATTIVO, tabella)

    End Sub

    Public Sub Cancella_Log_Per_Inserimento(ByVal tabella$, ByVal tabella2$)

        Cancella_Log_Inserimento(Cls_Variabili.UTENTE_ATTIVO, tabella)
        If Not Cls_GF.Vuoto(tabella2) Then
            Cancella_Log_Inserimento(Cls_Variabili.UTENTE_ATTIVO, tabella2)
        End If
    End Sub

    Public Function Posso_Modificare(ByVal utente_che_sta_modificando$, ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "") As Boolean
        Dim utente_attualmente_in_modifica As String
        If Record_Modificabile(utente_attualmente_in_modifica, utente_che_sta_modificando, tabella, valore1, valore2) = False Then

            Return False
        End If
        Return True
    End Function

    Public Function Posso_Cancellare(ByVal utente_che_sta_cancellando$, ByVal tabella$, ByVal valore1$, Optional ByVal valore2$ = "") As Boolean
        Dim utente_attualmente_in_modifica As String
        If Record_Modificabile(utente_attualmente_in_modifica, utente_che_sta_cancellando, tabella, valore1, valore2) = False Then

            Return False
        End If
        Return True
    End Function

    Public Function Qualcuno_Sta_Inserendo() As Boolean
        Dim dr As DataRow
        Dim dt As DataTable

        Dim queryString As String
        Dim ret As Boolean
        Dim qualedb As String = NomeDBLog()
        Dim myDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        Try

            queryString = "SELECT Tabella FROM " & TabellaLog & " WHERE nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "'"
            queryString &= " AND Stato=" & STATO_INSERIMENTO
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then ret = True Else ret = False
        Catch
            ret = True
        Finally
        End Try
        myDB.Finalizza_e_Chiudi_Connessione()

        Return ret
    End Function

    Public Function Qualcuno_Sta_Inserendo_o_Modificando(ByVal tabella As String) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable

        Dim queryString As String
        Dim ret As Boolean
        Dim qualedb As String = NomeDBLog()
        Dim myDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        Try

            queryString = "SELECT Tabella FROM " & TabellaLog & " WHERE nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "'"
            queryString &= " AND Tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' "
            queryString &= " AND Stato IN(" & STATO_INSERIMENTO.ToString & "," & STATO_MODIFICA.ToString & ")"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then ret = True Else ret = False
        Catch
            ret = True
        Finally
        End Try
        myDB.Finalizza_e_Chiudi_Connessione()

        Return ret
    End Function

    Public Function Qualcuno_Sta_Modificando(ByVal tabella$, ByVal valore1$, ByVal valore2$) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim ret As Boolean
        Dim stato_ultimo As Integer
        Dim utente_ultimo As String = ""
        Dim qualedb As String = NomeDBLog()
        Dim myDB = New ClsLogDatabase(IsolationLevel.ReadUncommitted)
        Try
            queryString = "SELECT Utente_Ultima_Modifica FROM " & TabellaLog & " WHERE "
            queryString &= "nome_db='" & ClsScriviCampi.Scrivi_Text(qualedb) & "' AND tabella='" & ClsScriviCampi.Scrivi_Text(tabella) & "' AND "
            queryString &= "valore1='" & ClsScriviCampi.Scrivi_Text(valore1) & "' "
            If String.IsNullOrEmpty(valore2) = False Then queryString &= "AND valore2='" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
            queryString &= " AND Stato=" & STATO_MODIFICA
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                utente_ultimo = ClsLeggiCampi.Leggi_Text(dr("Utente_Ultima_Modifica"))
                If utente_ultimo <> Cls_Variabili.UTENTE_ATTIVO Then ret = True Else ret = False
            Else
                ret = False
            End If
        Catch
            ret = False
        Finally
        End Try
        myDB.Finalizza_e_Chiudi_Connessione()

        Return ret
    End Function





End Class
