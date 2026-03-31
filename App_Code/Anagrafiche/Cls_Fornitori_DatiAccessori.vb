Imports System.Data
Public Class Cls_Fornitori_DatiAccessori
    Private NomeTabella As String = ClsDatabase.CFACCFOR 'inserire il nome o la costante della tabella del DB

    Public Structure Struttura
        Dim Fornitore As String
        Dim NrUltFtt As String
        Dim DtaUltFtt As String
        Dim TotUltFtt As Double
        Dim UltCondPag As String
        Dim CntpMerce As String
        Dim CntpServiz As String
        Dim Porto As String
        Dim Imballo As String
        Dim Area As String
        Dim Agente As String
        Dim TipoFor As Long
        Dim ModoTrasp As String
        Dim Categoria As String
        Dim Esen As Boolean
        Dim CodIvaEsen As String
        Dim Bic As String
        Dim Dogana As Boolean
        Dim Nomenclatura As String
        Dim Escludi_CU As Boolean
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

    Public Sub Inizializza_Lettura(ByRef myDB As ClsDatabase, ByVal codice$)

        Dim dt As DataTable
        Dim dr As DataRow
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False
        dr = Nothing
        Try
            If myDB Is Nothing = True Then
                myDB = New ClsDatabase(False)
                conn_da_chiudere = True
            End If

            queryString = "SELECT * FROM " & NomeTabella & " WHERE Fornitore='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Fornitore = codice
                mTesta.NrUltFtt = ClsLeggiCampi.Leggi_Text(dr("NrUltFtt"))
                mTesta.DtaUltFtt = ClsLeggiCampi.Leggi_DateS(dr("DtaUltFtt"))
                mTesta.TotUltFtt = ClsLeggiCampi.Leggi_Ddouble(dr("TotUltFtt"))
                mTesta.UltCondPag = ClsLeggiCampi.Leggi_Text(dr("UltCondPag"))
                mTesta.CntpMerce = ClsLeggiCampi.Leggi_Text(dr("CntpMerce"))
                mTesta.CntpServiz = ClsLeggiCampi.Leggi_Text(dr("CntpServiz"))
                mTesta.Porto = ClsLeggiCampi.Leggi_Text(dr("Porto"))
                mTesta.Imballo = ClsLeggiCampi.Leggi_Text(dr("Imballo"))
                mTesta.Area = ClsLeggiCampi.Leggi_Text(dr("Area"))
                mTesta.Agente = ClsLeggiCampi.Leggi_Text(dr("Agente"))
                mTesta.TipoFor = ClsLeggiCampi.Leggi_Long(dr("TipoFor"))
                mTesta.ModoTrasp = ClsLeggiCampi.Leggi_Text(dr("ModoTrasp"))
                mTesta.Categoria = ClsLeggiCampi.Leggi_Text(dr("Categoria"))
                mTesta.Esen = ClsLeggiCampi.Leggi_Bool(dr("Esen"))
                mTesta.CodIvaEsen = ClsLeggiCampi.Leggi_Text(dr("CodIvaEsen"))
                mTesta.Bic = ClsLeggiCampi.Leggi_Text(dr("Bic"))
                mTesta.Dogana = ClsLeggiCampi.Leggi_Bool(dr("dogana"))
                mTesta.Nomenclatura = ClsLeggiCampi.Leggi_Text(dr("Nomenclatura"))
                mTesta.Escludi_CU = ClsLeggiCampi.Leggi_Bool(dr("Escludi_CU"))
            End If

        Catch

        Finally
            If conn_da_chiudere = True Then myDB.Finalizza_e_Chiudi_Connessione()
        End Try


    End Sub
    Public Sub Inizializza_Scrittura(ByRef myDB As ClsDatabase, ByVal codice$, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%

        Dim j%

        'inserire numero campi e id
        numero_campi = 20
        numero_campo_id = 0


        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Fornitore"
        campi(1) = "NrUltFtt"
        campi(2) = "DtaUltFtt"
        campi(3) = "TotUltFtt"
        campi(4) = "UltCondPag"
        campi(5) = "CntpMerce"
        campi(6) = "CntpServiz"
        campi(7) = "Porto"
        campi(8) = "Imballo"
        campi(9) = "Area"
        campi(10) = "Agente"
        campi(11) = "TipoFor"
        campi(12) = "ModoTrasp"
        campi(13) = "Categoria"
        campi(14) = "Esen"
        campi(15) = "CodIvaEsen"
        campi(16) = "Bic"
        campi(17) = "dogana"
        campi(18) = "nomenclatura"
        campi(19) = "escludi_cu"

        With mTesta
            valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.NrUltFtt)
            valori(2).v_s = ClsScriviCampi.Scrivi_Date(.DtaUltFtt)
            valori(3).v_s = ClsScriviCampi.Scrivi_Double(.TotUltFtt)
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(.UltCondPag)
            valori(5).v_s = ClsScriviCampi.Scrivi_Text(.CntpMerce)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.CntpServiz)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.Porto)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.Imballo)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.Area)
            valori(10).v_s = ClsScriviCampi.Scrivi_Text(.Agente)
            valori(11).v_l = .TipoFor : valori(11).quale = ClsDatabase.v_long
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.ModoTrasp)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.Categoria)
            valori(14).v_b = .Esen : valori(14).quale = ClsDatabase.v_boolean
            valori(15).v_s = ClsScriviCampi.Scrivi_Text(.CodIvaEsen)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.Bic)
            valori(17).v_b = .Dogana : valori(17).quale = ClsDatabase.v_boolean
            valori(18).v_s = ClsScriviCampi.Scrivi_Text(.Nomenclatura)
            valori(19).v_b = .Escludi_CU : valori(19).quale = ClsDatabase.v_boolean
        End With


        qs = ClsDatabase.Prepara_Querystring_SQL(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, -1)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Fornitore = ClsDatabase.VUOTO
        mTesta.NrUltFtt = ClsDatabase.VUOTO
        mTesta.DtaUltFtt = ClsDatabase.VUOTO
        mTesta.TotUltFtt = 0
        mTesta.UltCondPag = ClsDatabase.VUOTO
        mTesta.CntpMerce = ClsDatabase.VUOTO
        mTesta.CntpServiz = ClsDatabase.VUOTO
        mTesta.Porto = ClsDatabase.VUOTO
        mTesta.Imballo = ClsDatabase.VUOTO
        mTesta.Area = ClsDatabase.VUOTO
        mTesta.Agente = ClsDatabase.VUOTO
        mTesta.TipoFor = 0
        mTesta.ModoTrasp = ClsDatabase.VUOTO
        mTesta.Categoria = ClsDatabase.VUOTO
        mTesta.Esen = False
        mTesta.CodIvaEsen = ClsDatabase.VUOTO
        mTesta.Bic = ClsDatabase.VUOTO
        mTesta.Dogana = False
        mTesta.Nomenclatura = ClsDatabase.VUOTO
        mTesta.Escludi_CU = False
    End Sub
End Class
