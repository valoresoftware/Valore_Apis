Option Explicit On

#Region "Dichiarazione degli imports"
Imports System.Data
#End Region

Public Class Cls_Magazzino_Depositi
    Private NomeTabella As String = ClsDatabase.ARTQTA 'inserire il nome o la costante della tabella del DB
    Private mCodicePresente As Boolean

    Public Structure Struttura
        Dim Esercizio As Integer
        Dim Articolo As String
        Dim Deposito As String
        Dim Specific As String
        Dim QtaIniz As Double
        Dim QtaEntrata As Double
        Dim QtaUscita As Double
        Dim ScortaMin As Double
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
    Private mElencoCodici As List(Of String)

    Public ReadOnly Property CodicePresente As Boolean
        Get
            Return mCodicePresente
        End Get
    End Property

    Public Property Elenco As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Property ElencoCodici As List(Of String)
        Get
            Return mElencoCodici
        End Get
        Set(value As List(Of String))
            mElencoCodici = value
        End Set
    End Property

    Public Function Deposito_Gia_Presente(ByVal myDB As ClsDatabase, ByVal codice$, ByVal esercizio%, ByVal deposito$) As Boolean
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim ret As Boolean

        dr = Nothing
        Try

            queryString = "SELECT Deposito FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Esercizio=" & esercizio.ToString & " AND Deposito='" & ClsScriviCampi.Scrivi_Text(deposito) & "'"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then ret = True Else ret = False

        Catch

            ret = False
        Finally

        End Try
        Return ret
    End Function

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal esercizio%, ByVal deposito$)
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String

        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Esercizio=" & esercizio.ToString & " AND Deposito='" & ClsScriviCampi.Scrivi_Text(deposito) & "'"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then mCodicePresente = True
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Esercizio = esercizio
                mTesta.Articolo = codice
                mTesta.Deposito = deposito
                mTesta.Specific = ClsLeggiCampi.Leggi_Text(dr("Specific"))
                mTesta.QtaIniz = ClsLeggiCampi.Leggi_Ddouble(dr("QtaIniz"))
                mTesta.QtaEntrata = ClsLeggiCampi.Leggi_Ddouble(dr("QtaEntrata"))
                mTesta.QtaUscita = ClsLeggiCampi.Leggi_Ddouble(dr("QtaUscita"))
                mTesta.ScortaMin = ClsLeggiCampi.Leggi_Ddouble(dr("ScortaMin"))
            End If

        Catch

        Finally

        End Try
    End Sub



    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal deposito$, ByVal esercizio%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim numero_campo_id3%
        Dim j%

        'inserire numero campi e id
        numero_campi = 8
        numero_campo_id = 0
        numero_campo_id2 = 1
        numero_campo_id3 = 2

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Esercizio"
        campi(1) = "Articolo"
        campi(2) = "Deposito"
        campi(3) = "Specific"
        campi(4) = "QtaIniz"
        campi(5) = "QtaEntrata"
        campi(6) = "QtaUscita"
        campi(7) = "ScortaMin"

        
                With mTesta
                    valori(0).v_i = esercizio : valori(0).quale = ClsDatabase.v_integer
                    valori(1).v_s = ClsScriviCampi.Scrivi_Text(codice)
                    valori(2).v_s = ClsScriviCampi.Scrivi_Text(deposito)
                    valori(3).v_s = ClsScriviCampi.Scrivi_Text(.Specific)
            valori(4).v_s = ClsScriviCampi.Scrivi_Double(.QtaIniz)
            valori(5).v_s = ClsScriviCampi.Scrivi_Double(.QtaEntrata)
            valori(6).v_s = ClsScriviCampi.Scrivi_Double(.QtaUscita)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.ScortaMin)

        End With


        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3)

    End Sub

    Public Sub Rimuovi_Deposito_Vuoto(ByVal myDB As ClsDatabase, ByVal codice$, ByVal deposito$, ByVal esercizio%, ByRef qs As String)
        Dim ret As String
        ret = "DELETE FROM " & NomeTabella & " WHERE esercizio=" & esercizio.ToString & " AND articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND deposito='" & ClsScriviCampi.Scrivi_Text(deposito) & "'"
        qs = ret
    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Esercizio = 0
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.Deposito = ClsDatabase.VUOTO
        mTesta.Specific = ClsDatabase.VUOTO
        mTesta.QtaIniz = 0
        mTesta.QtaEntrata = 0
        mTesta.QtaUscita = 0
        mTesta.ScortaMin = 0
        mCodicePresente = False
    End Sub

End Class
