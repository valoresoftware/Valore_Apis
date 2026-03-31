Option Explicit On
Imports System.Data


Imports MySql.Data.MySqlClient




Public Class ClsDBWeb

    Public Const dTIPOMDB As String = "MDB"
    Public Const dTIPOMYSQL As String = "MYSQL"
    Public Const dTIPOSQL As String = "SQL"

    Public Shared versione_database As String
    Public Shared mTracar As Boolean = False

    Public WriteOnly Property CollegaTracar As Boolean
        Set(value As Boolean)
            mTracar = value
        End Set
    End Property

    Public Enum QualeDB As Integer
        'Albo = 1
        ' Formazione = 2
        Licenze = 3
        Produzione = 4
        'Iscrizioni = 4
    End Enum

    Public Shared mQualeDB As QualeDB


    Public mConnessione_MySQL As MySqlConnection


    Public mTransazione_MySQL As MySqlTransaction

    Private mEsito As Boolean
    Private mTestConnessione As Boolean



    Public Shared quale_tipo_database As TipoDB = TipoDB.MySQL
    Public Shared tipo_database_locale As TipoDB = TipoDB.MySQL

    Public ReadOnly Property TestConnessione As Boolean
        Get
            Return mTestConnessione
        End Get
    End Property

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


    Public Shared PATH_ARCHIVI As String = ""

    Public Const TipoCampo_Inte% = 1
    Public Const TipoCampo_Long% = 2
    Public Const TipoCampo_Doub% = 3
    Public Const TipoCampo_Stri% = 4
    Public Const TipoCampo_Data% = 5
    Public Const TipoCampo_Bool% = 6
    Public Const TipoCampo_Cont% = 10

    Public Const v_stringa% = 1
    Public Const v_boolean% = 2
    Public Const v_long% = 3
    Public Const v_integer% = 4
    Public Const v_date% = 5
    Public Const v_now% = 6

    Public Const VUOTO = ""

    Public Enum TipoCampo
        Intero = 1
        InteroLungo = 2
        DoppiaPrecisione = 3
        Stringa = 4
        Data = 5
        Booleano = 6
        Contatore = 10
        Decimale = 11
    End Enum

    Public Enum ValoreCampo
        Stringa = 1
        Booleano = 2
        InteroLungo = 3
        Intero = 4
        Data = 5
    End Enum


    Enum TipoDB
        MDB = 1
        MySQL = 2
        OLESQL = 3
    End Enum

    Public Shared SQL_User As String = "pollinitv"
    Public Shared SQL_Pass As String = "P0llini2022!"
    Public Shared SQL_Serv As String = "185.149.190.207"
    Public Shared MDB_Pass As String
    Public Shared DB_Name As String = "pollini_tv"
    Public Shared DB_Alias As String

    Public Const Sconosciuto As String = "*** SCONOSCIUTO ***"
    Public Const DIVISA_EURO As String = "EUR"
    Public Const DATAVUOTA As String = "01/01/1900"


    Public Shared corrado_debug As Boolean = False




    Public Shared Function Stringa_Connessione_mySQL() As String


        If ClsDatabase.versione_debug = True Then
            Return "Server=127.0.0.1;Database=" & DB_Name & ";User id=root;Pwd=hkrt2b;Port=3306;CharSet=utf8;default command timeout=60;"
        End If

        Return "Server=" & SQL_Serv & ";Database=" & DB_Name & ";User id=" & SQL_User & ";Pwd=" & SQL_Pass & ";Port=3306;CharSet=utf8;default command timeout=60;"


    End Function



    Private Sub ConnettitiMySQL()
        Dim passato As Boolean
        Dim conta%

        conta = 0
        passato = False
        Do While passato = False
            If conta > 5 Then Exit Sub
            Try
                mConnessione_MySQL.Open()
                passato = True
                mTestConnessione = True
            Catch ex As Exception
                conta += 1
                passato = False
                System.Threading.Thread.Sleep(100)
                Cls_FileLog.Scrivi("err connessione: " & ex.Message.ToString)
            End Try
        Loop

    End Sub

    Public Sub Apri_Connessione(ByVal con_transazione As Boolean)
        Dim Transazione As IsolationLevel
        If con_transazione = True Then
            Transazione = IsolationLevel.ReadCommitted
        Else
            Transazione = Nothing
        End If
        mEsito = True
        Select Case quale_tipo_database

            Case TipoDB.MySQL
                If mConnessione_MySQL.State <> ConnectionState.Open Then ConnettitiMySQL()
                If mConnessione_MySQL.State = ConnectionState.Open Then
                    If Transazione <> Nothing Then mTransazione_MySQL = mConnessione_MySQL.BeginTransaction(Transazione) Else mTransazione_MySQL = Nothing
                End If
        End Select
    End Sub






    Public Function Finalizza_e_Chiudi_Connessione() As Boolean
        If Me Is Nothing Then Return False
        If mTestConnessione = False Then Return True
        Select Case quale_tipo_database

            Case TipoDB.MySQL
                Return Finalizza_e_Chiudi_Connessione_MySQL()
        End Select
        Return True
    End Function

    Public Function Correggi_QS_per_Valori_Boolean(ByVal qstr As String) As String
        Dim ret As String
        ret = qstr
        ret = ret.Replace("=false", "='False'")
        ret = ret.Replace("=true", "='True'")
        ret = ret.Replace("= false", "= 'False'")
        ret = ret.Replace("= true", "= 'True'")
        ret = ret.Replace("<>false", "<>'False'")
        ret = ret.Replace("<>true", "<>'True'")
        ret = ret.Replace("<> false", "<>'False'")
        ret = ret.Replace("<> true", "<>'True'")
        '...
        ret = ret.Replace("=False", "='False'")
        ret = ret.Replace("=True", "='True'")
        ret = ret.Replace("= False", "= 'False'")
        ret = ret.Replace("= True", "= 'True'")
        ret = ret.Replace("<>False", "<>'False'")
        ret = ret.Replace("<>True", "<>'True'")
        ret = ret.Replace("<> False", "<>'False'")
        ret = ret.Replace("<> True", "<>'True'")
        '...
        ret = ret.Replace("=FALSE", "='False'")
        ret = ret.Replace("=TRUE", "='True'")
        ret = ret.Replace("= FALSE", "= 'False'")
        ret = ret.Replace("= TRUE", "= 'True'")
        ret = ret.Replace("<>FALSE", "<>'False'")
        ret = ret.Replace("<>TRUE", "<>'True'")
        ret = ret.Replace("<> FALSE", "<>'False'")
        ret = ret.Replace("<> TRUE", "<>'True'")

        ret = ret.Replace("True,", "'True',")
        ret = ret.Replace("False,", "'False',")
        ret = ret.Replace(",true", ",'True'")
        ret = ret.Replace(",false", ",'False'")
        Return ret
    End Function

    Public Shared Function Correggi_Query_x_mySQL(ByVal qstr As String) As String
        Dim ret As String
        ret = qstr
        ret = ret.Replace("[", "`")
        ret = ret.Replace("]", "`")
        Return ret
    End Function



    Public Sub Salva_Trans(ByVal qs As String)
        mEsito = True

        If quale_tipo_database = TipoDB.MySQL Then
            qs = Correggi_Query_x_mySQL(qs)
        End If
        Select Case quale_tipo_database

            Case TipoDB.MySQL
                Salva_Trans_MySQL(qs)
        End Select


    End Sub


    Private Sub Apri_Connessione_mySQL(Optional ByVal TransIsolationLevel As IsolationLevel = IsolationLevel.ReadCommitted)
        mConnessione_MySQL = New MySqlConnection
        mConnessione_MySQL.ConnectionString = Stringa_Connessione_mySQL()
        If mConnessione_MySQL.State <> ConnectionState.Open Then ConnettitiMySQL()

        If mConnessione_MySQL.State = ConnectionState.Open Then
            If TransIsolationLevel <> Nothing Then mTransazione_MySQL = mConnessione_MySQL.BeginTransaction(TransIsolationLevel) Else mTransazione_MySQL = Nothing
        End If
    End Sub



    Private Sub Annulla_Transazione_MySQL()
        Try
            mTransazione_MySQL.Rollback()
        Catch ex As MySqlException
        End Try
    End Sub

    Public Function Finalizza_e_Chiudi_Connessione_MySQL() As Boolean
        Dim ret As Boolean = False
        If mConnessione_MySQL.State = ConnectionState.Open Then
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



    Private Sub Salva_Trans_MySQL(ByVal qs As String)
        If mConnessione_MySQL.State = ConnectionState.Open Then
            Dim command As New MySqlCommand(qs, mConnessione_MySQL)
            command.Transaction = mTransazione_MySQL
            Try
                command.ExecuteNonQuery()
                command = Nothing

            Catch e As Exception
                mEsito = False
                If mTransazione_MySQL Is Nothing = False Then Annulla_Transazione_MySQL()
            End Try
        End If
    End Sub

    Public Shared Function Genera_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%) As String
        Select Case quale_tipo_database

            Case TipoDB.MySQL
                Return Prepara_Querystring_MySQL(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, -1, -1)
            Case Else
                Return Nothing
        End Select
    End Function

    Public Shared Function Genera_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%) As String
        Select Case quale_tipo_database

            Case TipoDB.MySQL
                Return Prepara_Querystring_MySQL(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3, numero_campo_id4)
            Case Else
                Return Nothing
        End Select
    End Function

    Public Shared Function Prepara_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%) As String

        Return Prepara_Querystring(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, -1)


    End Function

    Public Shared Function Prepara_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%) As String
        Dim queryString As String
        Dim j%

        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO [" & tabella & "] ("

            For j = 0 To numero_campi - 1
                queryString = queryString & "[" & campi(j) & "] "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                        'x SQL boolean tra apici
                    Case ClsDatabase.v_boolean : queryString = queryString & "'" & valori(j).v_b & "'"  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & " CONVERT(datetime,'" & valori(j).v_s & "',120) " ' date

                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE [" & tabella & "] SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & "[" & campi(j) & "]='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & "[" & campi(j) & "]='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & "[" & campi(j) & "]=" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & "[" & campi(j) & "]=" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & "[" & campi(j) & "]=CONVERT(datetime,'" & valori(j).v_s & "',120) " ' date

                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%) As String
        Dim queryString As String
        Dim j%

        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO [" & tabella & "] ("

            For j = 0 To numero_campi - 1
                queryString = queryString & "[" & campi(j) & "] "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                        'Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                    Case ClsDatabase.v_date : queryString = queryString & " CONVERT(datetime,'" & valori(j).v_s & "',120) " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE [" & tabella & "] SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 And j <> numero_campo_id4 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & " [" & campi(j) & "] ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " [" & campi(j) & "] ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " [" & campi(j) & "] =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " [" & campi(j) & "] =" & valori(j).v_i & " "  ' integer
                            'Case ClsDatabase.v_date : queryString = queryString & " [" & campi(j) & "] ='" & valori(j).v_d & "' "  ' date
                        Case ClsDatabase.v_date : queryString = queryString & "[" & campi(j) & "]=CONVERT(datetime,'" & valori(j).v_s & "',120) " ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE [" & campi(numero_campo_id) & "]=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND [" & campi(numero_campo_id2) & "]=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND [" & campi(numero_campo_id3) & "]='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND [" & campi(numero_campo_id3) & "]='" & valori(numero_campo_id3).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND [" & campi(numero_campo_id3) & "]=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND [" & campi(numero_campo_id3) & "]=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id4 <> -1 Then
                Select Case valori(numero_campo_id4).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND [" & campi(numero_campo_id4) & "]='" & valori(numero_campo_id4).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND [" & campi(numero_campo_id4) & "]='" & valori(numero_campo_id4).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND [" & campi(numero_campo_id4) & "]=" & valori(numero_campo_id4).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND [" & campi(numero_campo_id4) & "]=" & valori(numero_campo_id4).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_MySQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%) As String
        Dim queryString As String
        Dim j%

        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            'queryString = "INSERT INTO `" & tabella & "` ("
            queryString = "INSERT INTO " & tabella & " ("  'modificata per consentire salvataggi intra-database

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
            'queryString = "UPDATE `" & tabella & "` SET "
            queryString = "UPDATE " & tabella & " SET "    'modificata per consentire salvataggi intra-database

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

        End If

        Return queryString
    End Function




    Public Sub New(ByVal con_transazione As Boolean, Optional ByVal LivelloProtezioneTransazione As IsolationLevel = IsolationLevel.ReadCommitted)
        If con_transazione = False Then LivelloProtezioneTransazione = Nothing
        mEsito = True

        Select Case quale_tipo_database
            Case TipoDB.MySQL
                Apri_Connessione_mySQL(LivelloProtezioneTransazione)

        End Select

    End Sub






    Public Function Leggi_Query(ByVal qs As String, Optional ByVal non_mostrare_messaggio_errore As Boolean = False) As DataTable

        If quale_tipo_database = TipoDB.MySQL Then
            qs = Correggi_Query_x_mySQL(qs)
        End If

        Select Case quale_tipo_database

            Case TipoDB.MySQL
                Return Leggi_Query_MySQL(qs)
            Case Else
                Return Nothing
        End Select
    End Function

    Public Sub Svuota_Tabella_Trans(ByVal tabella$)
        Dim qs As String
        Try
            qs = "DELETE FROM [" & tabella & "]"
            Salva_Trans(qs)
        Catch
        End Try
    End Sub


    Private Function Leggi_Query_MySQL(ByVal qs As String) As DataTable
        Dim dt As New DataTable
        Dim ds As New DataSet
        Dim da As MySqlDataAdapter
        Dim cmd As MySqlCommand
        If mConnessione_MySQL.State = ConnectionState.Open Then
            Try
                cmd = New MySqlCommand(qs, mConnessione_MySQL)
                If mTransazione_MySQL Is Nothing = False Then cmd.Transaction = mTransazione_MySQL
                da = New MySqlDataAdapter(cmd)
                da.Fill(ds, "Tabella")
                dt = ds.Tables(0)

            Catch e As MySqlException
                Cls_FileLog.Scrivi(e.Message.ToString)
                dt = Nothing

            Catch eg As Exception
                Cls_FileLog.Scrivi(eg.Message.ToString)
                dt = Nothing
            End Try
        End If
        Return dt
    End Function

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' "

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo&)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "=" & valore_campo & " "

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$, ByVal campo2$, ByVal valore_campo2%)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' AND " & campo2 & "=" & valore_campo2.ToString

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$, ByVal campo2$, ByVal valore_campo2&)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' AND " & campo2 & "=" & valore_campo2.ToString

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo&, ByVal campo2$, ByVal valore_campo2%)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "=" & valore_campo & " AND " & campo2 & "=" & valore_campo2.ToString

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo&, ByVal campo2$, ByVal valore_campo2&)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "=" & valore_campo & " AND " & campo2 & "=" & valore_campo2.ToString

            Salva_Trans(qs)
        Catch
        End Try
    End Sub

    Public Function Ritorna_ID_AutoIncrementale() As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        qs = "SELECT SCOPE_IDENTITY() AS ultimoID"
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



    Public Function Ritorna_Ultimo_ID_int(ByVal tabella As String, ByVal campo As String) As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        'x SQL
        If campo.Contains(" ") Then campo = "[" & campo & "]"
        'x MYSQL
        'If campo.Contains(" ") Then campo = "`" & campo & "`"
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

    Public Function Ritorna_Ultimo_ID_int(ByVal tabella As String, ByVal campo As String, campo_id2 As String, valore_campoid2 As Integer) As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella & " WHERE " & campo_id2 & "=" & valore_campoid2.ToString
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

    Public Function Ritorna_Ultimo_ID_long(ByVal tabella As String, ByVal campo As String) As Long
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Long
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella
        Try
            dt = Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Long(dt.Rows(0).Item(0))
            Else
                ret = 0
            End If
        Catch
            ret = -1
        End Try
        Return ret
    End Function






    Public Function Ritorna_Descri_da_Id(ByVal tabella$, ByVal id%) As String
        Dim campo_descri As String
        If tabella = "fornitori" Then campo_descri = "ragsoc" Else campo_descri = "descrizione"
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT " & campo_descri & " FROM " & tabella & " WHERE id=" & id.ToString
        dt = Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item(campo_descri))
        Else
            Return String.Empty
        End If
    End Function



    Public Sub Inserisci_Dati_da_Datatable(ByVal tabella$, ByVal dt As DataTable)
        If String.IsNullOrEmpty(tabella) Then Exit Sub
        If dt.Rows.Count = 0 Then Exit Sub

        Dim qs As String
        For j% = 0 To dt.Rows.Count - 1
            qs = "INSERT INTO [" & tabella & "] ("
            For i% = 0 To dt.Columns.Count - 1
                With dt.Columns(i)
                    If i > 0 Then qs &= ","
                    qs &= "[" & .ColumnName & "] "
                End With
            Next
            qs &= ")"
            qs &= " VALUES("
            For i% = 0 To dt.Columns.Count - 1
                If i > 0 Then qs &= ","
                With dt.Columns(i)
                    If .DataType Is Type.GetType("System.String") Then
                        qs &= "'" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dt.Rows(j).Item(i))) & "'"
                    Else
                        If .DataType Is Type.GetType("System.Int16") Or .DataType Is Type.GetType("System.Int32") Then
                            qs &= "" & ClsLeggiCampi.Leggi_InteS(dt.Rows(j).Item(i)) & ""
                        Else
                            If .DataType Is Type.GetType("System.Boolean") Then
                                qs &= "'" & ClsLeggiCampi.Leggi_Bool(dt.Rows(j).Item(i)).ToString & "'"
                            Else
                                If .DataType Is Type.GetType("System.Double") Then
                                    qs &= "'" & ClsScriviCampi.Scrivi_Double_SQL(ClsLeggiCampi.Leggi_Ddouble(dt.Rows(j).Item(i))) & "'"
                                Else
                                    If .DataType Is Type.GetType("System.DateTime") Then
                                        qs &= "'" & ClsScriviCampi.Scrivi_Date_mySQL(ClsLeggiCampi.Leggi_DateS(dt.Rows(j).Item(i))) & "'"
                                    Else
                                        qs &= "'" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dt.Rows(j).Item(i))) & "'"
                                    End If
                                End If
                            End If

                        End If


                    End If

                End With
            Next
            qs &= ")"
            Salva_Trans(qs)
            If mEsito = False Then Exit Sub
        Next j
    End Sub

    Public Sub Inserisci_CSV_in_Datatable(ByVal righe As List(Of String), ByRef dt As DataTable, ByVal con_riga_di_intestazione As Boolean, ByVal indice_chiave_primaria As Integer)
        Dim minr As Integer
        If con_riga_di_intestazione = True Then minr = 2 Else minr = 1
        If righe.Count < minr Then Exit Sub
        Dim dati() As String
        Dim listachiavi As New List(Of String)
        Dim dr As DataRow
        Dim appI As Integer
        Dim appD As Double
        Dim appData As DateTime
        For j% = 0 To righe.Count - 1
            If j = 0 And con_riga_di_intestazione = True Then Continue For
            dr = dt.Rows.Add
            dati = righe(j).Split(";"c)
            If dati.Count <> dt.Columns.Count Then Continue For
            Dim datiStr As String
            Try
                For i% = 0 To dt.Columns.Count - 1
                    'test per evitare duplicazioni sull'eventuale chiave primaria
                    If i = indice_chiave_primaria Then
                        Try
                            datiStr = ClsScriviCampi.Scrivi_Text(dati(i))
                            If datiStr = "0" Then Continue For 'salta indici 'vuoti'
                            If listachiavi.Contains(datiStr) Then
                                Continue For
                            Else
                                listachiavi.Add(datiStr)
                            End If
                        Catch ex As Exception

                        End Try
                    End If

                    With dt.Columns(i)
                        If .DataType Is Type.GetType("System.String") Then
                            dr.Item(i) = ClsScriviCampi.Scrivi_Text(dati(i))
                        Else
                            If .DataType Is Type.GetType("System.Int16") Or .DataType Is Type.GetType("System.Int32") Then
                                Integer.TryParse(dati(i), appI)
                                dr.Item(i) = appI
                            Else
                                If .DataType Is Type.GetType("System.Boolean") Then
                                    If dati(i) = "1" Or dati(i) = "Si" Or dati(i) = "Sì" Or dati(i) = "si" Or dati(i) = "sì" Or dati(i) = "true" Or dati(i) = "True" Or dati(i) = "TRUE" Then
                                        dr.Item(i) = True
                                    Else
                                        dr.Item(i) = False
                                    End If

                                Else
                                    If .DataType Is Type.GetType("System.Double") Then
                                        Double.TryParse(dati(i), appD)
                                        dr.Item(i) = appD
                                    Else
                                        If .DataType Is Type.GetType("System.DateTime") Then
                                            If Not Cls_GF.Vuoto(dati(i)) Then
                                                Date.TryParse(dati(i), appData)
                                            Else
                                                appData = Cls_GF.Crea_Data(1, 1, 1900)
                                            End If

                                            dr.Item(i) = appData
                                        Else

                                            dr.Item(i) = ClsScriviCampi.Scrivi_Text(dati(i))

                                        End If
                                    End If
                                End If

                            End If


                        End If

                    End With
                Next
            Catch ex As Exception
                Dim errore As Integer
                errore = 1
            End Try

        Next


    End Sub


End Class

