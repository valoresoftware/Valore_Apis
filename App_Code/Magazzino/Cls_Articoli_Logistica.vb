Imports System.Data

Public Class Cls_Articoli_Logistica
    Private NomeTabella As String = ClsDatabase.ARTICOLI_LOGISTICA
    Public Structure Struttura
        Dim Articolo As String
        Dim BarCodeVen As String
        Dim Fornitore As String
        Dim PesoNetto As Double
        Dim PesoLordo As Double
        Dim Cubaggio As Double
        Dim UMLogistica As String
        Dim UMPesoNetto As String
        Dim UMPesoLordo As String
        Dim UMCubaggio As String
        Dim ScortaMin As Double
        Dim Lotto As Double
        Dim UltCostoAcq As Double
        Dim CostoBaseProd As Double
        Dim Altezza As Double
        Dim Larghezza As Double
        Dim Profondita As Double
        Dim UMAltezza As String
        Dim UMLarghezza As String
        Dim UMProfondita As String
        Dim Tempo As Double
        Dim Ubicazione As String
        Dim NonGestireScorta As Boolean
    End Structure

    Private mTesta As Struttura
    Private mCodicePresente As Boolean

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public Property CodicePresente As Boolean
        Get
            Return mCodicePresente
        End Get
        Set(value As Boolean)
            mCodicePresente = value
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

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.BarCodeVen = ClsDatabase.VUOTO
        mTesta.Fornitore = ClsDatabase.VUOTO
        mTesta.PesoNetto = 0
        mTesta.PesoLordo = 0
        mTesta.Cubaggio = 0
        mTesta.UMLogistica = ClsDatabase.VUOTO
        mTesta.UMPesoNetto = ClsDatabase.VUOTO
        mTesta.UMPesoLordo = ClsDatabase.VUOTO
        mTesta.UMCubaggio = ClsDatabase.VUOTO
        mTesta.ScortaMin = 0
        mTesta.Lotto = 0
        mTesta.UltCostoAcq = 0
        mTesta.CostoBaseProd = 0
        mTesta.Altezza = 0
        mTesta.Larghezza = 0
        mTesta.Profondita = 0
        mTesta.UMAltezza = ClsDatabase.VUOTO
        mTesta.UMLarghezza = ClsDatabase.VUOTO
        mTesta.UMProfondita = ClsDatabase.VUOTO
        mTesta.Tempo = 0
        mTesta.Ubicazione = ClsDatabase.VUOTO
        mTesta.NonGestireScorta = False
        mCodicePresente = False
    End Sub

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$, Optional ByVal tabella_imposta$ = "")
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False
        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then mCodicePresente = True
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Articolo = codice
                mTesta.BarCodeVen = ClsLeggiCampi.Leggi_Text(dr("BarCodeVen"))
                mTesta.Fornitore = ClsLeggiCampi.Leggi_Text(dr("Fornitore"))
                mTesta.PesoNetto = ClsLeggiCampi.Leggi_Ddouble(dr("PesoNetto"))
                mTesta.PesoLordo = ClsLeggiCampi.Leggi_Ddouble(dr("PesoLordo"))
                mTesta.Cubaggio = ClsLeggiCampi.Leggi_Ddouble(dr("Cubaggio"))
                mTesta.UMLogistica = ClsLeggiCampi.Leggi_Text(dr("UMLogistica"))
                mTesta.UMPesoNetto = ClsLeggiCampi.Leggi_Text(dr("UMPesoNetto"))
                mTesta.UMPesoLordo = ClsLeggiCampi.Leggi_Text(dr("UMPesoLordo"))
                mTesta.UMCubaggio = ClsLeggiCampi.Leggi_Text(dr("UMCubaggio"))
                mTesta.ScortaMin = ClsLeggiCampi.Leggi_Ddouble(dr("ScortaMin"))
                mTesta.Lotto = ClsLeggiCampi.Leggi_Ddouble(dr("Lotto"))
                mTesta.UltCostoAcq = ClsLeggiCampi.Leggi_Ddouble(dr("UltCostoAcq"))
                mTesta.CostoBaseProd = ClsLeggiCampi.Leggi_Ddouble(dr("CostoBaseProd"))
                mTesta.Altezza = ClsLeggiCampi.Leggi_Ddouble(dr("Altezza"))
                mTesta.Larghezza = ClsLeggiCampi.Leggi_Ddouble(dr("Larghezza"))
                mTesta.Profondita = ClsLeggiCampi.Leggi_Ddouble(dr("Profondita"))
                mTesta.UMAltezza = ClsLeggiCampi.Leggi_Text(dr("UMAltezza"))
                mTesta.UMLarghezza = ClsLeggiCampi.Leggi_Text(dr("UMLarghezza"))
                mTesta.UMProfondita = ClsLeggiCampi.Leggi_Text(dr("UMProfondita"))
                mTesta.Tempo = ClsLeggiCampi.Leggi_Ddouble(dr("Tempo"))
                mTesta.Ubicazione = ClsLeggiCampi.Leggi_Text(dr("Ubicazione"))
                mTesta.NonGestireScorta = ClsLeggiCampi.Leggi_Bool(dr("NonGestireScorta"))
            End If

        Catch

        Finally

        End Try
    End Sub


    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 23
        numero_campo_id = 0
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Articolo"
        campi(1) = "BarCodeVen"
        campi(2) = "Fornitore"
        campi(3) = "PesoNetto"
        campi(4) = "PesoLordo"
        campi(5) = "Cubaggio"
        campi(6) = "UMLogistica"
        campi(7) = "UMPesoNetto"
        campi(8) = "UMPesoLordo"
        campi(9) = "UMCubaggio"
        campi(10) = "ScortaMin"
        campi(11) = "Lotto"
        campi(12) = "UltCostoAcq"
        campi(13) = "CostoBaseProd"
        campi(14) = "Altezza"
        campi(15) = "Larghezza"
        campi(16) = "Profondita"
        campi(17) = "UMAltezza"
        campi(18) = "UMLarghezza"
        campi(19) = "UMProfondita"
        campi(20) = "Tempo"
        campi(21) = "Ubicazione"
        campi(22) = "NonGestireScorta"


        With mTesta
            valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.BarCodeVen)
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.Fornitore)
            valori(3).v_s = ClsScriviCampi.Scrivi_Double(.PesoNetto)
            valori(4).v_s = ClsScriviCampi.Scrivi_Double(.PesoLordo)
            valori(5).v_s = ClsScriviCampi.Scrivi_Double(.Cubaggio)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.UMLogistica)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.UMPesoNetto)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.UMPesoLordo)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.UMCubaggio)
            valori(10).v_s = ClsScriviCampi.Scrivi_Double(.ScortaMin)
            valori(11).v_s = ClsScriviCampi.Scrivi_Double(.Lotto)
            valori(12).v_s = ClsScriviCampi.Scrivi_Double(.UltCostoAcq)
            valori(13).v_s = ClsScriviCampi.Scrivi_Double(.CostoBaseProd)
            valori(14).v_s = ClsScriviCampi.Scrivi_Double(.Altezza)
            valori(15).v_s = ClsScriviCampi.Scrivi_Double(.Larghezza)
            valori(16).v_s = ClsScriviCampi.Scrivi_Double(.Profondita)
            valori(17).v_s = ClsScriviCampi.Scrivi_Text(.UMAltezza)
            valori(18).v_s = ClsScriviCampi.Scrivi_Text(.UMLarghezza)
            valori(19).v_s = ClsScriviCampi.Scrivi_Text(.UMProfondita)
            valori(20).v_s = ClsScriviCampi.Scrivi_Double(.Tempo)
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.Ubicazione)
            valori(22).v_b = .NonGestireScorta : valori(22).quale = ClsDatabase.v_boolean

        End With


        qs = ClsDatabase.Genera_Querystring("ArtLogistica", tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

    Public Sub Aggiorna_Ultimo_Costo(ByVal myDB As ClsDatabase, ByVal codice$, ByVal ultimo_costo#, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 2
        numero_campo_id = 0
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Articolo"
        campi(1) = "UltCostoAcq"


        valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
        valori(1).v_s = ClsScriviCampi.Scrivi_Double(ultimo_costo)


        qs = ClsDatabase.Genera_Querystring(NomeTabella, TipoOperazione.Modifica, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub
End Class
