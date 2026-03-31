Imports System.Data

Public Class Cls_Magazzino_Saldi
    Private mTesta As Struttura
    Private NomeTabella As String = ClsDatabase.ARTFISCA_T 'inserire il nome o la costante della tabella del DB
    Private mCodicePresente As Boolean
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

    Public ReadOnly Property CodicePresente As Boolean
        Get
            Return mCodicePresente
        End Get
    End Property

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Esercizio = 0
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.EsisteIQ = 0
        mTesta.EsisteIV = 0
        mTesta.EsisteFQ = 0
        mTesta.EsisteFV = 0
        mTesta.OrdCliIQ = 0
        mTesta.OrdCliIV = 0
        mTesta.OrdCliFQ = 0
        mTesta.OrdCliFV = 0
        mTesta.OrdForIQ = 0
        mTesta.OrdForIV = 0
        mTesta.OrdForFQ = 0
        mTesta.OrdForFV = 0
        mTesta.EntratoQ = 0
        mTesta.EntratoV = 0
        mTesta.UscitoQ = 0
        mTesta.UscitoV = 0
        mTesta.ResoCliQ = 0
        mTesta.ResoCliV = 0
        mTesta.ResoForQ = 0
        mTesta.ResoForV = 0
        mTesta.AcquistQ = 0
        mTesta.AcquistV = 0
        mTesta.VendutoQ = 0
        mTesta.VendutoV = 0
        mTesta.CommesseIQ = 0
        mTesta.CommesseEQ = 0
        mTesta.ImpegnoCin = 0
        mTesta.ImpegnoCes = 0
        mTesta.ScartiQ = 0
        mTesta.ScartiV = 0
        mTesta.CostoMedio = 0
        mCodicePresente = False
    End Sub

    Public Structure Struttura
        Dim Esercizio As Integer
        Dim Articolo As String
        Dim EsisteIQ As Double
        Dim EsisteIV As Double
        Dim EsisteFQ As Double
        Dim EsisteFV As Double
        Dim OrdCliIQ As Double
        Dim OrdCliIV As Double
        Dim OrdCliFQ As Double
        Dim OrdCliFV As Double
        Dim OrdForIQ As Double
        Dim OrdForIV As Double
        Dim OrdForFQ As Double
        Dim OrdForFV As Double
        Dim EntratoQ As Double
        Dim EntratoV As Double
        Dim UscitoQ As Double
        Dim UscitoV As Double
        Dim ResoCliQ As Double
        Dim ResoCliV As Double
        Dim ResoForQ As Double
        Dim ResoForV As Double
        Dim AcquistQ As Double
        Dim AcquistV As Double
        Dim VendutoQ As Double
        Dim VendutoV As Double
        Dim CommesseIQ As Double
        Dim CommesseEQ As Double
        Dim ImpegnoCin As Double
        Dim ImpegnoCes As Double
        Dim ScartiQ As Double
        Dim ScartiV As Double
        Dim CostoMedio As Double
    End Structure


    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal esercizio%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 33
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Esercizio"
        campi(1) = "Articolo"
        campi(2) = "EsisteIQ"
        campi(3) = "EsisteIV"
        campi(4) = "EsisteFQ"
        campi(5) = "EsisteFV"
        campi(6) = "OrdCliIQ"
        campi(7) = "OrdCliIV"
        campi(8) = "OrdCliFQ"
        campi(9) = "OrdCliFV"
        campi(10) = "OrdForIQ"
        campi(11) = "OrdForIV"
        campi(12) = "OrdForFQ"
        campi(13) = "OrdForFV"
        campi(14) = "EntratoQ"
        campi(15) = "EntratoV"
        campi(16) = "UscitoQ"
        campi(17) = "UscitoV"
        campi(18) = "ResoCliQ"
        campi(19) = "ResoCliV"
        campi(20) = "ResoForQ"
        campi(21) = "ResoForV"
        campi(22) = "AcquistQ"
        campi(23) = "AcquistV"
        campi(24) = "VendutoQ"
        campi(25) = "VendutoV"
        campi(26) = "CommesseIQ"
        campi(27) = "CommesseEQ"
        campi(28) = "ImpegnoCin"
        campi(29) = "ImpegnoCes"
        campi(30) = "ScartiQ"
        campi(31) = "ScartiV"
        campi(32) = "CostoMedio"


        With mTesta
            valori(0).v_i = esercizio : valori(0).quale = ClsDatabase.v_integer
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(codice)
            valori(2).v_s = ClsScriviCampi.Scrivi_Double(.EsisteIQ)
            valori(3).v_s = ClsScriviCampi.Scrivi_Double(.EsisteIV)
            valori(4).v_s = ClsScriviCampi.Scrivi_Double(.EsisteFQ)
            valori(5).v_s = ClsScriviCampi.Scrivi_Double(.EsisteFV)
            valori(6).v_s = ClsScriviCampi.Scrivi_Double(.OrdCliIQ)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.OrdCliIV)
            valori(8).v_s = ClsScriviCampi.Scrivi_Double(.OrdCliFQ)
            valori(9).v_s = ClsScriviCampi.Scrivi_Double(.OrdCliFV)
            valori(10).v_s = ClsScriviCampi.Scrivi_Double(.OrdForIQ)
            valori(11).v_s = ClsScriviCampi.Scrivi_Double(.OrdForIV)
            valori(12).v_s = ClsScriviCampi.Scrivi_Double(.OrdForFQ)
            valori(13).v_s = ClsScriviCampi.Scrivi_Double(.OrdForFV)
            valori(14).v_s = ClsScriviCampi.Scrivi_Double(.EntratoQ)
            valori(15).v_s = ClsScriviCampi.Scrivi_Double(.EntratoV)
            valori(16).v_s = ClsScriviCampi.Scrivi_Double(.UscitoQ)
            valori(17).v_s = ClsScriviCampi.Scrivi_Double(.UscitoV)
            valori(18).v_s = ClsScriviCampi.Scrivi_Double(.ResoCliQ)
            valori(19).v_s = ClsScriviCampi.Scrivi_Double(.ResoCliV)
            valori(20).v_s = ClsScriviCampi.Scrivi_Double(.ResoForQ)
            valori(21).v_s = ClsScriviCampi.Scrivi_Double(.ResoForV)
            valori(22).v_s = ClsScriviCampi.Scrivi_Double(.AcquistQ)
            valori(23).v_s = ClsScriviCampi.Scrivi_Double(.AcquistV)
            valori(24).v_s = ClsScriviCampi.Scrivi_Double(.VendutoQ)
            valori(25).v_s = ClsScriviCampi.Scrivi_Double(.VendutoV)
            valori(26).v_s = ClsScriviCampi.Scrivi_Double(.CommesseIQ)
            valori(27).v_s = ClsScriviCampi.Scrivi_Double(.CommesseEQ)
            valori(28).v_s = ClsScriviCampi.Scrivi_Double(.ImpegnoCin)
            valori(29).v_s = ClsScriviCampi.Scrivi_Double(.ImpegnoCes)
            valori(30).v_s = ClsScriviCampi.Scrivi_Double(.ScartiQ)
            valori(31).v_s = ClsScriviCampi.Scrivi_Double(.ScartiV)
            valori(32).v_s = ClsScriviCampi.Scrivi_Double(.CostoMedio)

        End With

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal esercizio%)
        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Esercizio=" & esercizio.ToString
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then mCodicePresente = True Else mCodicePresente = False
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Esercizio = esercizio
                mTesta.Articolo = codice
                mTesta.EsisteIQ = ClsLeggiCampi.Leggi_Ddouble(dr("EsisteIQ"))
                mTesta.EsisteIV = ClsLeggiCampi.Leggi_Ddouble(dr("EsisteIV"))
                mTesta.EsisteFQ = ClsLeggiCampi.Leggi_Ddouble(dr("EsisteFQ"))
                mTesta.EsisteFV = ClsLeggiCampi.Leggi_Ddouble(dr("EsisteFV"))
                mTesta.OrdCliIQ = ClsLeggiCampi.Leggi_Ddouble(dr("OrdCliIQ"))
                mTesta.OrdCliIV = ClsLeggiCampi.Leggi_Ddouble(dr("OrdCliIV"))
                mTesta.OrdCliFQ = ClsLeggiCampi.Leggi_Ddouble(dr("OrdCliFQ"))
                mTesta.OrdCliFV = ClsLeggiCampi.Leggi_Ddouble(dr("OrdCliFV"))
                mTesta.OrdForIQ = ClsLeggiCampi.Leggi_Ddouble(dr("OrdForIQ"))
                mTesta.OrdForIV = ClsLeggiCampi.Leggi_Ddouble(dr("OrdForIV"))
                mTesta.OrdForFQ = ClsLeggiCampi.Leggi_Ddouble(dr("OrdForFQ"))
                mTesta.OrdForFV = ClsLeggiCampi.Leggi_Ddouble(dr("OrdForFV"))
                mTesta.EntratoQ = ClsLeggiCampi.Leggi_Ddouble(dr("EntratoQ"))
                mTesta.EntratoV = ClsLeggiCampi.Leggi_Ddouble(dr("EntratoV"))
                mTesta.UscitoQ = ClsLeggiCampi.Leggi_Ddouble(dr("UscitoQ"))
                mTesta.UscitoV = ClsLeggiCampi.Leggi_Ddouble(dr("UscitoV"))
                mTesta.ResoCliQ = ClsLeggiCampi.Leggi_Ddouble(dr("ResoCliQ"))
                mTesta.ResoCliV = ClsLeggiCampi.Leggi_Ddouble(dr("ResoCliV"))
                mTesta.ResoForQ = ClsLeggiCampi.Leggi_Ddouble(dr("ResoForQ"))
                mTesta.ResoForV = ClsLeggiCampi.Leggi_Ddouble(dr("ResoForV"))
                mTesta.AcquistQ = ClsLeggiCampi.Leggi_Ddouble(dr("AcquistQ"))
                mTesta.AcquistV = ClsLeggiCampi.Leggi_Ddouble(dr("AcquistV"))
                mTesta.VendutoQ = ClsLeggiCampi.Leggi_Ddouble(dr("VendutoQ"))
                mTesta.VendutoV = ClsLeggiCampi.Leggi_Ddouble(dr("VendutoV"))
                mTesta.CommesseIQ = ClsLeggiCampi.Leggi_Ddouble(dr("CommesseIQ"))
                mTesta.CommesseEQ = ClsLeggiCampi.Leggi_Ddouble(dr("CommesseEQ"))
                mTesta.ImpegnoCin = ClsLeggiCampi.Leggi_Ddouble(dr("ImpegnoCin"))
                mTesta.ImpegnoCes = ClsLeggiCampi.Leggi_Ddouble(dr("ImpegnoCes"))
                mTesta.ScartiQ = ClsLeggiCampi.Leggi_Ddouble(dr("ScartiQ"))
                mTesta.ScartiV = ClsLeggiCampi.Leggi_Ddouble(dr("ScartiV"))
                mTesta.CostoMedio = ClsLeggiCampi.Leggi_Ddouble(dr("CostoMedio"))
            End If

        Catch

        Finally

        End Try

    End Sub
End Class
