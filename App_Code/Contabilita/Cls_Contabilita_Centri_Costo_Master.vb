Imports System.Data

Public Class Cls_Contabilita_Centri_Costo_Master

    Private NomeTabella As String = "GruppoPollini.dbo." & ClsDatabase.PIANOCONTI_CENTRI_COSTO 'inserire il nome o la costante della tabella del DB	
    Public Structure Struttura
        Dim Codice As String
        Dim Descri As String
        Dim gruppo As Integer
        Dim idreparto As Integer
        Dim idbusiness As Integer
        Dim altroid As Integer

        Dim idgestionale1 As Integer
        Dim idgestionale2 As Integer
        Dim idgestionale3 As Integer

        Dim parametro1 As String
        Dim parametro2 As String
        Dim parametro3 As String

        Dim disattivo As Boolean

    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
    Private mGruppo As List(Of Integer)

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

    Public Property Elenco_per_Gruppo As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(ByVal value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public Property Elenco_Gruppi As List(Of Integer)
        Get
            Return mGruppo
        End Get
        Set(value As List(Of Integer))
            mGruppo = value
        End Set
    End Property

    Public Sub Inizializza_Lettura(ByRef myDB As ClsDatabase, ByVal codice$, ByVal gruppo%)

        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String

        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Codice='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Gruppo=" & gruppo.ToString
            dt = myDB.Leggi_Query(queryString)



            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Codice = codice
                mTesta.Descri = ClsLeggiCampi.Leggi_Text(dr("Descrizione"))
                mTesta.gruppo = gruppo
                mTesta.idreparto = ClsLeggiCampi.Leggi_Inte(dr("idreparto"))
                Try
                    mTesta.idbusiness = ClsLeggiCampi.Leggi_Inte(dr("idbusiness"))
                    mTesta.altroid = ClsLeggiCampi.Leggi_Inte(dr("altroid"))
                Catch
                End Try
                mTesta.idgestionale1 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale1"))
                mTesta.idgestionale2 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale2"))
                mTesta.idgestionale3 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale3"))
                mTesta.parametro1 = ClsLeggiCampi.Leggi_Text(dr("parametro1"))
                mTesta.parametro2 = ClsLeggiCampi.Leggi_Text(dr("parametro2"))
                mTesta.parametro3 = ClsLeggiCampi.Leggi_Text(dr("parametro3"))
                mTesta.disattivo = ClsLeggiCampi.Leggi_Bool(dr("disattivo"))
            End If

        Catch

        Finally

        End Try

    End Sub


    Public Sub Inizializza_Lettura_RigheGruppo(ByRef myDB As ClsDatabase, ByVal gruppo%, ByVal escludi_disattivi As Boolean)

        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False
        Dim NR As Struttura
        mElenco = New List(Of Struttura)
        dr = Nothing

        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Gruppo=" & gruppo.ToString
            If escludi_disattivi = True Then
                queryString &= " AND disattivo = 0 "
            End If
            queryString &= " ORDER BY Descrizione"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    NR = New Struttura
                    NR.Codice = ClsLeggiCampi.Leggi_Text(dr("Codice"))
                    NR.Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                    NR.gruppo = gruppo
                    NR.idreparto = ClsLeggiCampi.Leggi_Inte(dr("idreparto"))
                    Try
                        NR.idbusiness = ClsLeggiCampi.Leggi_Inte(dr("idbusiness"))
                        NR.altroid = ClsLeggiCampi.Leggi_Inte(dr("altroid"))
                    Catch
                    End Try
                    NR.idgestionale1 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale1"))
                    NR.idgestionale2 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale2"))
                    NR.idgestionale3 = ClsLeggiCampi.Leggi_Inte(dr("idgestionale3"))
                    NR.parametro1 = ClsLeggiCampi.Leggi_Text(dr("parametro1"))
                    NR.parametro2 = ClsLeggiCampi.Leggi_Text(dr("parametro2"))
                    NR.parametro3 = ClsLeggiCampi.Leggi_Text(dr("parametro3"))
                    NR.disattivo = ClsLeggiCampi.Leggi_Bool(dr("disattivo"))
                    mElenco.Add(NR)
                    NR = Nothing
                Next
            End If

        Catch

        Finally

        End Try
    End Sub

    Public Sub Inizializza_Lettura_Gruppi(ByRef myDB As ClsDatabase)

        Dim dr As DataRow
        Dim queryString As String

        Dim NR As Integer
        mGruppo = New List(Of Integer)
        dr = Nothing
        Dim dt As DataTable
        Try

            queryString = "SELECT DISTINCT Gruppo FROM " & NomeTabella & " ORDER BY Gruppo"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    NR = ClsLeggiCampi.Leggi_Inte(dr("gruppo"))
                    mGruppo.Add(NR)
                Next
            End If

        Catch

        Finally

        End Try
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal gruppo%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 11
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Codice"
        campi(1) = "gruppo"
        campi(2) = "Descrizione"
        campi(3) = "idreparto"
        campi(4) = "idgestionale1"
        campi(5) = "idgestionale2"
        campi(6) = "idgestionale3"
        campi(7) = "parametro1"
        campi(8) = "parametro2"
        campi(9) = "parametro3"
        campi(10) = "disattivo"

        With mTesta
            valori(0).v_s = codice
            valori(1).v_i = gruppo : valori(1).quale = ClsDatabase.v_integer
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.Descri)

            valori(3).v_i = .idreparto : valori(3).quale = ClsDatabase.v_integer
            valori(4).v_i = .idgestionale1 : valori(4).quale = ClsDatabase.v_integer
            valori(5).v_i = .idgestionale2 : valori(5).quale = ClsDatabase.v_integer
            valori(6).v_i = .idgestionale3 : valori(6).quale = ClsDatabase.v_integer

            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.parametro1)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.parametro2)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.parametro3)

            valori(10).v_b = .disattivo : valori(10).quale = ClsDatabase.v_boolean
        End With

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Codice = ClsDatabase.VUOTO
        mTesta.Descri = ClsDatabase.VUOTO
        mTesta.gruppo = 0
        mTesta.idreparto = 0
        mTesta.idbusiness = 0
        mTesta.altroid = 0
        mTesta.idgestionale1 = 0
        mTesta.idgestionale2 = 0
        mTesta.idgestionale3 = 0
        mTesta.parametro1 = ClsDatabase.VUOTO
        mTesta.parametro2 = ClsDatabase.VUOTO
        mTesta.parametro3 = ClsDatabase.VUOTO
        mTesta.disattivo = False
    End Sub

    Public Shared Function Ritorna_Codice(ByRef myDB As ClsDatabase, ByVal descri$, ByVal gruppo%) As String
        Dim ret As String = ""

        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        dr = Nothing
        Try

            queryString = "SELECT codice FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE Descrizione='" & ClsScriviCampi.Scrivi_Text(descri) & "' AND Gruppo=" & gruppo.ToString
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(dr("codice"))
            Else
                ret = String.Empty
            End If

        Catch

        Finally

        End Try
        Return ret
    End Function

    Public Shared Function Ritorna_Reparto(ByRef myDB As ClsDatabase, ByVal descri$, ByVal gruppo%) As Integer
        Dim ret As Integer = 0
        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        dr = Nothing
        Try
            queryString = "SELECT idreparto FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE Descrizione='" & ClsScriviCampi.Scrivi_Text(descri) & "' AND Gruppo=" & gruppo.ToString
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Inte(dr("idreparto"))
            Else
                ret = 0
            End If
        Catch
        Finally

        End Try
        Return ret
    End Function

    Public Shared Function Ritorna_Business(ByRef myDB As ClsDatabase, ByVal descri$, ByVal gruppo%) As Integer
        Dim ret As Integer = 0
        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        dr = Nothing
        Try
            queryString = "SELECT idbusiness FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE Descrizione='" & ClsScriviCampi.Scrivi_Text(descri) & "' AND Gruppo=" & gruppo.ToString
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Inte(dr("idbusiness"))
            Else
                ret = 0
            End If
        Catch
        Finally

        End Try
        Return ret
    End Function



End Class
