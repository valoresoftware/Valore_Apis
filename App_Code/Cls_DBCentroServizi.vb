Imports System.Data

Imports MySql.Data.MySqlClient

Public Class Cls_DBCentroServizi
    Public Const VUOTO$ = ""

    Public versione_debug As Boolean = ClsDatabase.versione_debug

    Public Const v_stringa% = 1
    Public Const v_boolean% = 2
    Public Const v_long% = 3
    Public Const v_integer% = 4
    Public Const v_date% = 5

    Public Const TipoCampo_Inte% = 1
    Public Const TipoCampo_Long% = 2
    Public Const TipoCampo_Doub% = 3
    Public Const TipoCampo_Stri% = 4
    Public Const TipoCampo_Data% = 5
    Public Const TipoCampo_Bool% = 6
    Public Const TipoCampo_Cont% = 10

    Private maxTentativiConnessione% = 5

    Private mConnessione_MySQL As MySqlConnection
    Private mTransazione_MySQL As MySqlTransaction
    Private mEsito As Boolean

    Public Const TipoDB As Integer = TipoMYSQL

    Public Const TipoMDB As Integer = 1
    Public Const TipoMYSQL As Integer = 2
    Public Const TipoOLESQL As Integer = 3



    'Public Shared DBSERVER As String = "62.97.45.202"
    'Public Shared USSERVER As String = "root"
    'Public Shared PSSERVER As String = "nessuna&2012"
    'Public Shared NOMEDB As String = "pollini"
    'Public Shared PORTADB As String = "8336"
    Public Shared DBSERVER As String = "192.168.70.100"
    Public Shared USSERVER As String = "root"
    Public Shared PSSERVER As String = "nessuna&2012"
    Public Shared NOMEDB As String = "pollini"
    Public Shared PORTADB As String = "3306"

    Public Enum TipoConnessione
        ReteInterna
        Pubblica
    End Enum

    Public Shared QualeTipoConnessione As TipoConnessione = Nothing


    Public Property Connessione_MySQL As MySqlConnection
        Get
            Return mConnessione_MySQL
        End Get
        Set(ByVal value As MySqlConnection)
            mConnessione_MySQL = value
        End Set
    End Property

    Public Property transazione_MySQL As MySqlTransaction
        Get
            Return mTransazione_MySQL
        End Get
        Set(ByVal value As MySqlTransaction)
            mTransazione_MySQL = value
        End Set
    End Property

    Public ReadOnly Property Esito As Boolean
        Get
            Return mEsito
        End Get
    End Property


    Private Function Stringa_Connessione() As String

        If versione_debug = True Then
            'Return "Server=127.0.0.1;Database=valoresync;User id=root;Pwd=hkrt2b;Port=3306;CharSet=utf8;"
            Return "Server=" & DBSERVER & ";Database=" & NOMEDB & ";User id=" & USSERVER & ";Pwd=" & PSSERVER & ";Port=" & PORTADB & ";CharSet=utf8;"

        Else


            'DBSERVER = "62.97.45.202"
            'PORTADB = "8336"
            DBSERVER = "192.168.70.100"
            PORTADB = "3306"

            'If QualeTipoConnessione <> Nothing Then
            '    Select Case QualeTipoConnessione
            '        Case TipoConnessione.ReteInterna
            '            DBSERVER = "192.168.70.100"
            '            PORTADB = "3306"
            '        Case TipoConnessione.Pubblica
            '            DBSERVER = "62.97.45.202"
            '            PORTADB = "8336"
            '    End Select
            'End If

            Return "Server=" & DBSERVER & ";Database=" & NOMEDB & ";User id=" & USSERVER & ";Pwd=" & PSSERVER & ";Port=" & PORTADB & ";CharSet=utf8;"
        End If



    End Function



    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%) As String
        Dim queryString As String
        Dim j%

        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO " & tabella & " ("

            For j = 0 To numero_campi - 1
                queryString = queryString & "" & campi(j) & " "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " " & valori(j).v_b & " "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE " & tabella & " SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " =" & valori(j).v_b & " " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_b & " " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_b & " " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%) As String
        Dim queryString As String
        Dim j%

        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO `" & tabella & "` ("

            For j = 0 To numero_campi - 1
                queryString = queryString & "`" & campi(j) & "` "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " " & valori(j).v_b & " "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE `" & tabella & "` SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 And j <> numero_campo_id4 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & " `" & campi(j) & "` ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " `" & campi(j) & "` =" & valori(j).v_b & " " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " `" & campi(j) & "` =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " `" & campi(j) & "` =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " `" & campi(j) & "` ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE `" & campi(numero_campo_id) & "`='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE `" & campi(numero_campo_id) & "`=" & valori(numero_campo_id).v_b & " " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE `" & campi(numero_campo_id) & "`=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE `" & campi(numero_campo_id) & "`=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND `" & campi(numero_campo_id2) & "`='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND `" & campi(numero_campo_id2) & "`=" & valori(numero_campo_id2).v_b & " " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND `" & campi(numero_campo_id2) & "`=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND `" & campi(numero_campo_id2) & "`=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND `" & campi(numero_campo_id3) & "`='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND `" & campi(numero_campo_id3) & "`=" & valori(numero_campo_id3).v_b & " " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND `" & campi(numero_campo_id3) & "`=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND `" & campi(numero_campo_id3) & "`=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id4 <> -1 Then
                Select Case valori(numero_campo_id4).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND `" & campi(numero_campo_id4) & "`='" & valori(numero_campo_id4).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND `" & campi(numero_campo_id4) & "`=" & valori(numero_campo_id4).v_b & " " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND `" & campi(numero_campo_id4) & "`=" & valori(numero_campo_id4).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND `" & campi(numero_campo_id4) & "`=" & valori(numero_campo_id4).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Private Function Connettiti() As Boolean
        Dim passato As Boolean
        Dim conta%
        Dim tentativi%
        tentativi = maxTentativiConnessione
        conta = 0
        passato = False
        Do While passato = False
            If conta >= tentativi Then Return False
            Try
                mConnessione_MySQL.Open()
                passato = True
            Catch
                conta += 1
                passato = False
                System.Threading.Thread.Sleep(100)
            End Try
        Loop
        Return True
    End Function

    Public Function Leggi_Query(ByVal qs As String, Optional ByVal mostra_errori As Boolean = False) As DataTable
        Dim dt As New DataTable
        Dim ds As New DataSet
        Dim da As MySqlDataAdapter
        Dim cmd As MySqlCommand
        If versione_debug = True Then mostra_errori = True

        If mConnessione_MySQL.State = ConnectionState.Open Then
            Try
                cmd = New MySqlCommand(qs, mConnessione_MySQL)
                If mTransazione_MySQL Is Nothing = False Then cmd.Transaction = mTransazione_MySQL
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

    Public Sub Scrivi_Query(ByVal qs As String, Optional ByVal mostra_errore As Boolean = False)
        If versione_debug = True Then mostra_errore = True

        Cls_Variabili.ERRORE_QUERY = ""

        mEsito = True
        If mConnessione_MySQL.State = Data.ConnectionState.Open Then
            Dim command As New MySqlCommand(qs, mConnessione_MySQL)
            If mTransazione_MySQL Is Nothing = False Then command.Transaction = mTransazione_MySQL
            Try
                command.ExecuteNonQuery()
                command = Nothing

            Catch e As MySqlException
                mEsito = False
                Cls_Variabili.ERRORE_QUERY = e.Message.ToString

                If mTransazione_MySQL Is Nothing = False Then Annulla_Transazione_MySQL()

            Catch eg As Exception
                mEsito = False

            End Try
        End If
    End Sub



    Public Sub New(ByVal gestisci_transaction As Boolean, Optional ByVal dbname As String = "")
        If Not Cls_GF.Vuoto(dbname) Then NOMEDB = dbname
        If gestisci_transaction = True Then Apri_Connessione() Else Apri_Connessione(Nothing)
    End Sub

    Private Sub Apri_Connessione(Optional ByVal TransIsolationLevel As Data.IsolationLevel = Data.IsolationLevel.ReadCommitted)
        Dim connessione_aperta As Boolean
        mConnessione_MySQL = New MySqlConnection
        mConnessione_MySQL.ConnectionString = Stringa_Connessione()
        If mConnessione_MySQL.State <> Data.ConnectionState.Open Then
            connessione_aperta = Connettiti()
        Else
            If mConnessione_MySQL.State = Data.ConnectionState.Open Then connessione_aperta = True
        End If

        If connessione_aperta = True Then
            If mConnessione_MySQL.State = Data.ConnectionState.Open And TransIsolationLevel <> Nothing Then
                mTransazione_MySQL = mConnessione_MySQL.BeginTransaction(TransIsolationLevel)
            Else
                mTransazione_MySQL = Nothing
            End If
        Else

        End If

    End Sub

    Public Function Finalizza_e_Chiudi_Connessione() As Boolean
        If Me Is Nothing Then Return False
        Return Finalizza_e_Chiudi_Connessione_MySQL()

    End Function

    Private Sub Annulla_Transazione_MySQL()
        mEsito = False
        Try
            If mTransazione_MySQL Is Nothing = False Then mTransazione_MySQL.Rollback()
        Catch ex As Exception
            If Not mTransazione_MySQL.Connection Is Nothing Then

            End If
        End Try
    End Sub

    Private Function Finalizza_e_Chiudi_Connessione_MySQL() As Boolean
        Dim ret As Boolean = False
        If mConnessione_MySQL.State = Data.ConnectionState.Open Then
            If mTransazione_MySQL Is Nothing = False Then
                If mEsito = True Then
                    Try
                        mTransazione_MySQL.Commit()
                        ret = True
                    Catch
                        Annulla_Transazione_MySQL()
                        ret = False
                    Finally
                        mConnessione_MySQL.Close()
                    End Try
                Else
                    ret = False
                    mConnessione_MySQL.Close()
                End If
            Else
                ret = mEsito
                mConnessione_MySQL.Close()
            End If
        End If
        Return ret
    End Function

    Public Function Ritorna_Ultimo_ID_intero(ByVal tabella As String, ByVal campo As String) As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella
        Try
            dt = Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item(0))
            Else
                ret = 0
            End If
        Catch
            ret = -1
        End Try
        Return ret
    End Function







    Public Shared Function Componi_Str_Query_Filtro(ByVal campi_filtro() As String, ByVal testo_filtro$) As String
        Dim parole() As String
        Dim ret As String
        Dim numero_campi_in_cui_cercare As Integer
        parole = testo_filtro.Split(" "c)

        numero_campi_in_cui_cercare = campi_filtro.Length
        If parole.Length = 0 Then Return String.Empty
        ret = String.Empty
        For i% = 0 To parole.Length - 1
            parole(i) = parole(i).Replace("'", "''")
            If i = 0 Then ret &= " (" Else ret &= " AND ("
            For k% = 0 To campi_filtro.Length - 1
                ret &= campi_filtro(k) & " like '%" & parole(i) & "%'"
                If k < (numero_campi_in_cui_cercare - 1) Then ret &= " OR " Else ret &= ") "
            Next k
        Next i
        Return ret
    End Function
End Class
