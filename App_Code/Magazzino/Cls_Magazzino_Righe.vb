Option Explicit On

Imports System.Data
Public Class Cls_Magazzino_Righe
    Private NomeTabella As String = ClsDatabase.MOVMAGR 'inserire il nome o la costante della tabella del DB

    Public Structure Struttura
        Dim IDMovMag As Long
        Dim Riga As Integer
        Dim DtaReg As String
        Dim Articolo As String
        Dim Descri As String
        Dim Reparto As String
        Dim UnMis As String
        Dim Quantita As Double
        Dim QtaAcc1 As Double
        Dim QtaAcc2 As Double
        Dim QtaAcc3 As Double
        Dim ValUnit As Double
        Dim Sconto1 As Double
        Dim Sconto2 As Double
        Dim ScontoFormula As String
        Dim ImpSconto As Double
        Dim ImpRiga As Double
        Dim IDOrdine As Long
        Dim RigaOrdine As Integer
        Dim IDBolla As Long
        Dim RigaBolla As Integer
        Dim QtaAcc4 As Double
        Dim Ubicazione1 As String
        Dim Ubicazione2 As String
        Dim Nota As String
        Dim Seriale As String
        Dim Scadenza As String
        Dim Deposito As String

    End Structure

    Public Structure StrutturaMovimentoGenerale
        Dim Causale As String
        Dim DtaReg As String
        Dim TipoCliFor As Long
        Dim CliFor As String
        Dim NrDoc As String
        Dim DtaDoc As String
        Dim DepoFase1 As String
        Dim DepoFase2 As String
        Dim Nota As String
        Dim IDMovMag As Long
        Dim Riga As Integer
        Dim Articolo As String
        Dim Descri As String
        Dim UnMis As String
        Dim Quantita As Double
        Dim ValUnit As Double
        Dim ScontoFormula As String
        Dim ImpRiga As Double
        Dim Ubicazione1 As String
        Dim Ubicazione2 As String
        Dim NotaRiga As String
        Dim DescriCausale As String
        Dim Azione As String
        Dim AzioneProduzione As String
        Dim TipoCausale As Long
        Dim TipoCF As Long 'tipo cliente-fornitore x anagrafiche
        Dim Scadenza As String
    End Structure

    Private mRiga As Struttura
    Private mElenco As List(Of Struttura)
    Private mFiltroElenco As String
    Private mMovimenti As List(Of StrutturaMovimentoGenerale)

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public WriteOnly Property NometabellaDBForzata As String
        Set(value As String)
            NomeTabella = value
        End Set
    End Property

    Public Property Riga As Struttura
        Get
            Return mRiga
        End Get
        Set(ByVal value As Struttura)
            mRiga = value
        End Set
    End Property

    Public Property Elenco As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(ByVal value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public Property Movimenti As List(Of StrutturaMovimentoGenerale)
        Get
            Return mMovimenti
        End Get
        Set(value As List(Of StrutturaMovimentoGenerale))
            mMovimenti = value
        End Set
    End Property

    Public WriteOnly Property FiltroElenco As String
        Set(value As String)
            mFiltroElenco = value
        End Set
    End Property

    Public Sub Inizializza_Lettura_Movimento_Completo(ByRef myDB As ClsDatabase, ByVal idmovmag&)

        Dim dr As DataRow
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False
        Dim NR As StrutturaMovimentoGenerale
        Dim dt As DataTable
        mMovimenti = New List(Of StrutturaMovimentoGenerale)
        dr = Nothing
        Try

            queryString = "SELECT R.Riga, R.Articolo, R.Descri, R.UnMis, R.Quantita, R.ValUnit, R.Scontoformula, R.ImpRiga, R.Ubicazione1, R.Ubicazione2, R.Nota AS NotaRiga, R.Scadenza,"
            queryString &= " T.Causale, T.DtaReg, T.TipoCliFor, T.CliFor, T.NrDoc, T.DtaDoc, T.DepoFase1, T.DepoFase2, T.Nota, T.IdMovMag, "
            queryString &= "C.Descri AS DescriCausale FROM ((" & ClsDatabase.MOVMAGR & " R "
            queryString &= " INNER JOIN " & ClsDatabase.MOVMAG & " T ON R.IdMovMag=T.IdMovMag)"
            queryString &= " INNER JOIN " & ClsDatabase.CAUMAG & " C ON T.Causale=C.Causale)"
            queryString &= " WHERE T.IdMovMag=" & idmovmag.ToString
            queryString &= " ORDER BY R.Articolo"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    NR = New StrutturaMovimentoGenerale
                    NR.Causale = ClsLeggiCampi.Leggi_Text(dr("Causale"))
                    NR.DtaReg = ClsLeggiCampi.Leggi_DateS(dr("DtaReg"))
                    NR.TipoCliFor = ClsLeggiCampi.Leggi_Long(dr("TipoCliFor"))
                    NR.CliFor = ClsLeggiCampi.Leggi_Text(dr("CliFor"))
                    NR.NrDoc = ClsLeggiCampi.Leggi_Text(dr("NrDoc"))
                    NR.DtaDoc = ClsLeggiCampi.Leggi_DateS(dr("DtaDoc"))
                    NR.DepoFase1 = ClsLeggiCampi.Leggi_Text(dr("DepoFase1"))
                    NR.DepoFase2 = ClsLeggiCampi.Leggi_Text(dr("DepoFase2"))
                    NR.Nota = ClsLeggiCampi.Leggi_Text(dr("Nota"))
                    NR.IDMovMag = ClsLeggiCampi.Leggi_Long(dr("IDMovMag"))
                    NR.Riga = ClsLeggiCampi.Leggi_Inte(dr("Riga"))
                    NR.Articolo = ClsLeggiCampi.Leggi_Text(dr("Articolo"))
                    NR.Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                    NR.UnMis = ClsLeggiCampi.Leggi_Text(dr("UnMis"))
                    NR.Quantita = ClsLeggiCampi.Leggi_Ddouble(dr("Quantita"))
                    NR.ValUnit = ClsLeggiCampi.Leggi_Ddouble(dr("ValUnit"))
                    NR.ScontoFormula = ClsLeggiCampi.Leggi_Text(dr("ScontoFormula"))
                    NR.ImpRiga = ClsLeggiCampi.Leggi_Ddouble(dr("ImpRiga"))
                    NR.Ubicazione1 = ClsLeggiCampi.Leggi_Text(dr("Ubicazione1"))
                    NR.Ubicazione2 = ClsLeggiCampi.Leggi_Text(dr("Ubicazione2"))
                    NR.NotaRiga = ClsLeggiCampi.Leggi_Text(dr("NotaRiga"))
                    NR.DescriCausale = ClsLeggiCampi.Leggi_Text(dr("DescriCausale"))
                    NR.Scadenza = ClsLeggiCampi.Leggi_DateS(dr("Scadenza"))
                    mMovimenti.Add(NR)
                    NR = Nothing
                Next
            End If

        Catch
        End Try
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal idmov&, ByVal Riga%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 27
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next


        'definizione array campi
        campi(0) = "IDMovMag"
        campi(1) = "Riga"
        campi(2) = "DtaReg"
        campi(3) = "Articolo"
        campi(4) = "Descri"
        campi(5) = "Reparto"
        campi(6) = "UnMis"
        campi(7) = "Quantita"
        campi(8) = "QtaAcc1"
        campi(9) = "QtaAcc2"
        campi(10) = "QtaAcc3"
        campi(11) = "ValUnit"
        campi(12) = "Sconto1"
        campi(13) = "Sconto2"
        campi(14) = "ScontoFormula"
        campi(15) = "ImpSconto"
        campi(16) = "ImpRiga"
        campi(17) = "IDOrdine"
        campi(18) = "RigaOrdine"
        campi(19) = "IDBolla"
        campi(20) = "RigaBolla"
        campi(21) = "QtaAcc4"
        campi(22) = "Ubicazione1"
        campi(23) = "Ubicazione2"
        campi(24) = "Nota"
        campi(25) = "Seriale"
        campi(26) = "Scadenza"
        With mRiga
            valori(0).v_l = idmov : valori(0).quale = ClsDatabase.v_long
            valori(1).v_i = Riga : valori(1).quale = ClsDatabase.v_integer
            valori(2).v_s = ClsScriviCampi.Scrivi_Date(.DtaReg)
            valori(3).v_s = ClsScriviCampi.Scrivi_Text(.Articolo)
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(Cls_GF.Sinistra(.Descri, 200))
            valori(5).v_s = ClsScriviCampi.Scrivi_Text(.Reparto)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.UnMis)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.Quantita)
            valori(8).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc1)
            valori(9).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc2)
            valori(10).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc3)
            valori(11).v_s = ClsScriviCampi.Scrivi_Double(.ValUnit)
            valori(12).v_s = ClsScriviCampi.Scrivi_Double(.Sconto1)
            valori(13).v_s = ClsScriviCampi.Scrivi_Double(.Sconto2)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula)
            valori(15).v_s = ClsScriviCampi.Scrivi_Double(.ImpSconto)
            valori(16).v_s = ClsScriviCampi.Scrivi_Double(.ImpRiga)
            valori(17).v_l = .IDOrdine : valori(17).quale = ClsDatabase.v_long
            valori(18).v_i = .RigaOrdine : valori(18).quale = ClsDatabase.v_integer
            valori(19).v_l = .IDBolla : valori(19).quale = ClsDatabase.v_long
            valori(20).v_i = .RigaBolla : valori(20).quale = ClsDatabase.v_integer
            valori(21).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc4)
            valori(22).v_s = ClsScriviCampi.Scrivi_Text(.Ubicazione1)
            valori(23).v_s = ClsScriviCampi.Scrivi_Text(.Ubicazione2)
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.Seriale)
            valori(26).v_s = ClsScriviCampi.Scrivi_Date(.Scadenza)
        End With


        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mRiga.IDMovMag = 0
        mRiga.Riga = 0
        mRiga.DtaReg = ClsDatabase.VUOTO
        mRiga.Articolo = ClsDatabase.VUOTO
        mRiga.Descri = ClsDatabase.VUOTO
        mRiga.Reparto = ClsDatabase.VUOTO
        mRiga.UnMis = ClsDatabase.VUOTO
        mRiga.Quantita = 0
        mRiga.QtaAcc1 = 0
        mRiga.QtaAcc2 = 0
        mRiga.QtaAcc3 = 0
        mRiga.ValUnit = 0
        mRiga.Sconto1 = 0
        mRiga.Sconto2 = 0
        mRiga.ScontoFormula = ClsDatabase.VUOTO
        mRiga.ImpSconto = 0
        mRiga.ImpRiga = 0
        mRiga.IDOrdine = 0
        mRiga.RigaOrdine = 0
        mRiga.IDBolla = 0
        mRiga.RigaBolla = 0
        mRiga.QtaAcc4 = 0
        mRiga.Ubicazione1 = ClsDatabase.VUOTO
        mRiga.Ubicazione2 = ClsDatabase.VUOTO
        mRiga.Nota = ClsDatabase.VUOTO
        mRiga.Seriale = ClsDatabase.VUOTO
        mRiga.Scadenza = ClsDatabase.VUOTO
        mFiltroElenco = ""
    End Sub
End Class
