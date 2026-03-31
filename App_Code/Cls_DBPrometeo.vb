Imports System.Data
Imports System.Data.SqlClient

Public Class Cls_DBPrometeo
    Public Const VUOTO$ = ""

    'Public Const versione_debug As Boolean = True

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

    Private mConnessione_MDB As SqlConnection
    Private mTransazione_MDB As SqlTransaction
    Private mEsito As Boolean

    Public Const TipoDB As Integer = TipoOLESQL

    Public Const TipoMDB As Integer = 1
    Public Const TipoMYSQL As Integer = 2
    Public Const TipoOLESQL As Integer = 3

    Public Shared DBSERVER As String = "192.168.0.64\SQLEXPRESS"
    Public Shared USSERVER As String = "datimedia"
    Public Shared PSSERVER As String = "Datimedia19"
    Public Shared NOMEDB As String = "prometeorifiuti"

    Private mQualeDB As QualeDB

    Public Enum QualeDB As Integer
        Rifiuti = 1
        Manutenzioni = 2
    End Enum

    Public Property Connessione_MDB As SqlConnection
        Get
            Return mConnessione_MDB
        End Get
        Set(ByVal value As SqlConnection)
            mConnessione_MDB = value
        End Set
    End Property

    Public Property transazione_MDB As SqlTransaction
        Get
            Return mTransazione_MDB
        End Get
        Set(ByVal value As SqlTransaction)
            mTransazione_MDB = value
        End Set
    End Property

    Public ReadOnly Property Esito As Boolean
        Get
            Return mEsito
        End Get
    End Property


    Private Function Stringa_Connessione() As String

        Return "Server=" & DBSERVER &
                               ";Database=" & NOMEDB &
                               ";User ID=" & USSERVER &
                               ";Password=" & PSSERVER & ";TrustServerCertificate=True"
        'Return "Provider=SQLOLEDB.1;Password=" & PSSERVER & ";Persist Security Info=True;User ID=" & USSERVER & ";Initial Catalog=" & NOMEDB & ";Data Source=" & DBSERVER

    End Function

    Public Shared Function Correggi_Query_per_Valori_Boolean(ByVal qstr As String) As String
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
        ret = ret.Replace(",True", ",'True'")
        ret = ret.Replace(",False", ",'False'")
        ret = ret.Replace(",true", ",'true'")
        ret = ret.Replace(",false", ",'false'")
        Return ret
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%) As String
        Dim queryString As String
        Dim j%
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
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
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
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
                        'Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & ClsScriviCampi.Scrivi_Text(valori(j).v_s) & "' " ' stringa
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%) As String
        Dim queryString As String
        Dim j%
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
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
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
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
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 Then
                    Select Case valori(j).quale
                        'Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & ClsScriviCampi.Scrivi_Text(valori(j).v_s) & "' " ' stringa
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%) As String
        Dim queryString As String
        Dim j%
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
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
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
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
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 And j <> numero_campo_id4 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id4 <> -1 Then
                Select Case valori(numero_campo_id4).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id4) & "='" & valori(numero_campo_id4).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id4) & "='" & valori(numero_campo_id4).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id4) & "=" & valori(numero_campo_id4).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id4) & "=" & valori(numero_campo_id4).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Sub Correggi_Campi_Nomi_Riservati_SQL(ByVal numero_campi As Integer, ByRef campi() As String)

        If numero_campi > 0 Then
            For i% = 0 To numero_campi - 1
                Try
                    If campi(i).ToLower = "file" Then campi(i) = "[" & campi(i) & "]"
                Catch
                End Try
            Next

        End If
    End Sub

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
                mConnessione_MDB.Open()
                passato = True
            Catch
                conta += 1
                passato = False
                System.Threading.Thread.Sleep(100)
            End Try
        Loop
        Return True
    End Function

    Public Function Leggi_Query(ByVal qs As String) As DataTable
        Dim dt As New DataTable
        Dim ds As New DataSet
        Dim da As SqlDataAdapter
        Dim cmd As SqlCommand
        qs = Correggi_Query_per_Valori_Boolean(qs)
        If mConnessione_MDB.State = ConnectionState.Open Then
            Try
                cmd = New SqlCommand(qs, mConnessione_MDB)
                If mTransazione_MDB Is Nothing = False Then cmd.Transaction = mTransazione_MDB
                da = New SqlDataAdapter(cmd)
                da.Fill(ds, "Tabella")
                dt = ds.Tables(0)

            Catch e As SqlException

                dt = Nothing



            Catch eg As Exception

                dt = Nothing

            End Try
        End If
        Return dt

    End Function

    Public Sub Scrivi_Query(ByVal qs As String)
        qs = Correggi_Query_per_Valori_Boolean(qs)
        If mConnessione_MDB.State = ConnectionState.Open Then
            Dim command As New SqlCommand(qs, mConnessione_MDB)
            If mTransazione_MDB Is Nothing = False Then command.Transaction = mTransazione_MDB
            Try
                command.ExecuteNonQuery()
                command = Nothing
                mEsito = True
            Catch e As SqlException
                mEsito = False

                If mTransazione_MDB Is Nothing = False Then Annulla_Transazione_Mdb()

            Catch eg As Exception
                mEsito = False

                If mTransazione_MDB Is Nothing = False Then Annulla_Transazione_Mdb()
            End Try


        End If
    End Sub



    Public Sub New(ByVal con_transazione As Boolean, ByVal qualedb As Integer)
        mQualeDB = qualedb
        Select Case mQualeDB
            Case Cls_DBPrometeo.QualeDB.Rifiuti
                DBSERVER = "192.168.0.64\SQLEXPRESS"
                USSERVER = "datimedia"
                PSSERVER = "Datimedia19"
                NOMEDB = "prometeorifiuti"
            Case Cls_DBPrometeo.QualeDB.Manutenzioni
                DBSERVER = "192.168.0.106"
                USSERVER = "sa"
                PSSERVER = "362vat78na"
                NOMEDB = "Prometeo_Appoggio"
        End Select
        Apri_Connessione(con_transazione)
    End Sub

    Private Sub Apri_Connessione(ByVal con_transazione As Boolean)
        Dim connessione_aperta As Boolean
        mConnessione_MDB = New SqlConnection
        mConnessione_MDB.ConnectionString = Stringa_Connessione()
        If mConnessione_MDB.State <> Data.ConnectionState.Open Then
            connessione_aperta = Connettiti()
        Else
            If mConnessione_MDB.State = Data.ConnectionState.Open Then connessione_aperta = True
        End If

        If connessione_aperta = True Then
            If mConnessione_MDB.State = Data.ConnectionState.Open And con_transazione = True Then
                mTransazione_MDB = mConnessione_MDB.BeginTransaction(IsolationLevel.ReadCommitted)
            Else
                mTransazione_MDB = Nothing
            End If
        Else

        End If

    End Sub

    Public Function Finalizza_e_Chiudi_Connessione() As Boolean
        If Me Is Nothing Then Return False
        Return Finalizza_e_Chiudi_Connessione_Mdb()

    End Function

    Private Sub Annulla_Transazione_Mdb()
        mEsito = False
        Try
            If mTransazione_MDB Is Nothing = False Then mTransazione_MDB.Rollback()
        Catch ex As Exception
            If Not mTransazione_MDB.Connection Is Nothing Then

            End If
        End Try
    End Sub

    Private Function Finalizza_e_Chiudi_Connessione_Mdb() As Boolean
        Dim ret As Boolean = False
        If mConnessione_MDB.State = Data.ConnectionState.Open Then
            If mTransazione_MDB Is Nothing = False Then
                If mEsito = True Then
                    Try
                        mTransazione_MDB.Commit()
                        ret = True
                    Catch
                        Annulla_Transazione_Mdb()
                        ret = False
                    Finally
                        mConnessione_MDB.Close()
                    End Try
                Else
                    ret = False
                    mConnessione_MDB.Close()
                End If
            Else
                ret = mEsito
                mConnessione_MDB.Close()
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






End Class
