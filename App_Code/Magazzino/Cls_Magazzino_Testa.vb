Option Explicit On

Imports System.Data

Public Class Cls_Magazzino_Testa
    Private NomeTabella As String = ClsDatabase.MOVMAG 'inserire il nome o la costante della tabella del DB	

    Public Structure Struttura
        Dim Causale As String
        Dim Bollett As String
        Dim DtaReg As String
        Dim TipoCliFor As Long
        Dim CliFor As String
        Dim XAB As String
        Dim NrDoc As String
        Dim DtaDoc As String
        Dim DepoFase1 As String
        Dim TSpecFase1 As Long
        Dim SpecFase1 As String
        Dim DepoFase2 As String
        Dim TSpecFase2 As Long
        Dim SpecFase2 As String
        Dim Divisa As String
        Dim DtaFixing As String
        Dim Nota As String
        Dim IDMovMag As Long
        Dim NrDoc2 As String
        Dim DtaDoc2 As String
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
    Private mFiltroElenco As String

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public WriteOnly Property NometabellaDBForzata As String
        Set(value As String)
            NomeTabella = value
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

    Public Property ElencoTesta As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(ByVal value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public WriteOnly Property FiltroElenco As String
        Set(value As String)
            mFiltroElenco = value
        End Set
    End Property


    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal idmov&, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 20
        numero_campo_id = 17
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Causale"
        campi(1) = "Bollett"
        campi(2) = "DtaReg"
        campi(3) = "TipoCliFor"
        campi(4) = "CliFor"
        campi(5) = "XAB"
        campi(6) = "NrDoc"
        campi(7) = "DtaDoc"
        campi(8) = "DepoFase1"
        campi(9) = "TSpecFase1"
        campi(10) = "SpecFase1"
        campi(11) = "DepoFase2"
        campi(12) = "TSpecFase2"
        campi(13) = "SpecFase2"
        campi(14) = "Divisa"
        campi(15) = "DtaFixing"
        campi(16) = "Nota"
        campi(17) = "IDMovMag"
        campi(18) = "NrDoc2"
        campi(19) = "DtaDoc2"

        
                With mTesta
                    valori(0).v_s = ClsScriviCampi.Scrivi_Text(.Causale)
                    valori(1).v_s = ClsScriviCampi.Scrivi_Text(.Bollett)
            valori(2).v_s = ClsScriviCampi.Scrivi_Date(.DtaReg)
            valori(3).v_l = .TipoCliFor : valori(3).quale = ClsDatabase.v_long
                    valori(4).v_s = ClsScriviCampi.Scrivi_Text(.CliFor)
                    valori(5).v_s = ClsScriviCampi.Scrivi_Text(.XAB)
                    valori(6).v_s = ClsScriviCampi.Scrivi_Text(.NrDoc)
            valori(7).v_s = ClsScriviCampi.Scrivi_Date(.DtaDoc)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase1)
                    valori(9).v_l = .TSpecFase1 : valori(9).quale = ClsDatabase.v_long
                    valori(10).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase1)
                    valori(11).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase2)
                    valori(12).v_l = .TSpecFase2 : valori(12).quale = ClsDatabase.v_long
                    valori(13).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase2)
                    valori(14).v_s = ClsScriviCampi.Scrivi_Text(.Divisa)
            valori(15).v_s = ClsScriviCampi.Scrivi_Date(.DtaFixing)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
                    valori(17).v_l = idmov : valori(17).quale = ClsDatabase.v_long
                    valori(18).v_s = ClsScriviCampi.Scrivi_Text(.NrDoc2)
            valori(19).v_s = ClsScriviCampi.Scrivi_Date(.DtaDoc2)
        End With

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Causale = ClsDatabase.VUOTO
        mTesta.Bollett = ClsDatabase.VUOTO
        mTesta.DtaReg = ClsDatabase.VUOTO
        mTesta.TipoCliFor = 0
        mTesta.CliFor = ClsDatabase.VUOTO
        mTesta.XAB = ClsDatabase.VUOTO
        mTesta.NrDoc = ClsDatabase.VUOTO
        mTesta.DtaDoc = ClsDatabase.VUOTO
        mTesta.DepoFase1 = ClsDatabase.VUOTO
        mTesta.TSpecFase1 = 0
        mTesta.SpecFase1 = ClsDatabase.VUOTO
        mTesta.DepoFase2 = ClsDatabase.VUOTO
        mTesta.TSpecFase2 = 0
        mTesta.SpecFase2 = ClsDatabase.VUOTO
        mTesta.Divisa = ClsDatabase.VUOTO
        mTesta.DtaFixing = ClsDatabase.VUOTO
        mTesta.Nota = ClsDatabase.VUOTO
        mTesta.IDMovMag = 0
        mTesta.NrDoc2 = ClsDatabase.VUOTO
        mTesta.DtaDoc2 = ClsDatabase.VUOTO
        mFiltroElenco = ""
    End Sub
End Class
