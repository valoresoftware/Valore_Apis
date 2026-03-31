Option Explicit On

#Region "Dichiarazione degli imports"

Imports System.Data
Imports System.Data.OleDb
#End Region


Public Class Cls_Magazzino_Ubicazioni
    Private NomeTabella As String = ClsDatabase.ARTQTAUBI 'inserire il nome o la costante della tabella del DB
    Private mCodicePresente As Boolean

    Public Structure Struttura
        Dim Articolo As String
        Dim Qta As Double
        Dim Ubicazione As String
        Dim Deposito As String
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)

    Public ReadOnly Property CodicePresente As Boolean
        Get
            Return mCodicePresente
        End Get
    End Property

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Property Elenco As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal ubicazione$, ByVal deposito$)
        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        Dim conn_da_chiudere As Boolean = False
        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Ubicazione='" & ClsScriviCampi.Scrivi_Text(ubicazione) & "' AND Deposito='" & ClsScriviCampi.Scrivi_Text(deposito) & "'"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then mCodicePresente = True
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Articolo = codice
                mTesta.Qta = ClsLeggiCampi.Leggi_Ddouble(dr("Qta"))
                mTesta.Ubicazione = ubicazione
                mTesta.Deposito = deposito
            End If

        Catch

        Finally

        End Try

    End Sub



    Public Function Ubicazione_Gia_Presente(ByVal myDB As ClsDatabase, ByVal codice$, ByVal ubicazione$, ByVal deposito$) As Boolean
        Dim dr As OleDbDataReader
        Dim dt As DataTable
        Dim queryString As String
        Dim ret As Boolean = False

        dr = Nothing
        Try

            queryString = "SELECT Ubicazione FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Ubicazione='" & ClsScriviCampi.Scrivi_Text(ubicazione) & "' AND Deposito='" & ClsScriviCampi.Scrivi_Text(deposito) & "'"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then ret = True Else ret = False

        Catch

            ret = False
        Finally

        End Try
        Return ret
    End Function





    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal ubicazione$, ByVal deposito$, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim numero_campo_id3%
        Dim j%

        'inserire numero campi e id
        numero_campi = 4
        numero_campo_id = 0
        numero_campo_id2 = 1
        numero_campo_id3 = 2

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Articolo"
        campi(1) = "Ubicazione"
        campi(2) = "Deposito"
        campi(3) = "Qta"

        
                valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
                valori(1).v_s = ClsScriviCampi.Scrivi_Text(ubicazione)
                valori(2).v_s = ClsScriviCampi.Scrivi_Text(deposito)
        valori(3).v_s = ClsScriviCampi.Scrivi_Double(mTesta.Qta)

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3)

    End Sub




    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Articolo=clsdatabase.vuoto
        mTesta.Qta = 0
        mTesta.Ubicazione = ClsDatabase.VUOTO
        mTesta.Deposito = ClsDatabase.VUOTO

        mCodicePresente = False
    End Sub

    Public Shared Function Verifica_Se_Ubicazione_Movimentata(ByRef myDB As ClsDatabase, ByVal codice$) As Boolean
        Dim ret As Boolean
        ret = ClsDatabase.Valore_Gia_Presente_in_DB(myDB, ClsDatabase.MOVMAGR, "Ubicazione1", codice)
        If ret = False Then
            ret = ClsDatabase.Valore_Gia_Presente_in_DB(myDB, ClsDatabase.MOVMAGR, "Ubicazione2", codice)
        End If
        Return ret
    End Function
End Class
