

Option Explicit On

#Region "Dichiarazione degli imports"
Imports System.Data
#End Region

Public Class Cls_Magazzino_Causali
    Private NomeTabella As String = ClsDatabase.CAUMAG 'inserire il nome o la costante della tabella del DB
    Public Const CAUMAGCHICHIEDEv01& = 3866625
    Public Const CAUMAGCHICHIEDEv02& = 3866626
    Public Const CAUMAGCHICHIEDEv03& = 3866624
    Public Const CAUMAGCHICHIEDEd01$ = "Cliente"
    Public Const CAUMAGCHICHIEDEd02$ = "Fornitore"
    Public Const CAUMAGCHICHIEDEd03$ = "Nessuno"

    Public Const CAUPRODCHICHIEDEd01$ = "Operatore"
    Public Const CAUPRODCHICHIEDEd02$ = ""
    Public Const CAUPRODCHICHIEDEd03$ = "Nessuno"
    Public Const CAUPRODCHICHIEDEv01& = 3666625
    Public Const CAUPRODCHICHIEDEv02& = 3666626
    Public Const CAUPRODCHICHIEDEv03& = 3666624
    'è in classe 1 perché nella funz interpreta azione viene passato il valore -1
    Public Const POS_ESI_INIZIALE_qta% = 1
    Public Const POS_ESI_INIZIALE_val% = 2
    Public Const POS_ESI_ATTUALEE_qta% = 3
    Public Const POS_ESI_ATTUALEE_val% = 4
    Public Const POS_OFO_INIZIALE_qta% = 5
    Public Const POS_OFO_INIZIALE_val% = 6
    Public Const POS_OFO_ATTUALEE_qta% = 7
    Public Const POS_OFO_ATTUALEE_val% = 8
    Public Const POS_RES_CLIENTII_qta% = 9
    Public Const POS_RES_CLIENTII_val% = 10
    Public Const POS_ENTRATO_qta% = 11
    Public Const POS_ENTRATO_val% = 12
    Public Const POS_USCITOO_qta% = 13
    Public Const POS_USCITOO_val% = 14
    Public Const POS_OCL_INIZIALE_qta% = 15
    Public Const POS_OCL_INIZIALE_val% = 16
    Public Const POS_OCL_ATTUALEE_qta% = 17
    Public Const POS_OCL_ATTUALEE_val% = 18
    Public Const POS_RES_FORNITOO_qta% = 19
    Public Const POS_RES_FORNITOO_val% = 20
    Public Const POS_ACQUIST_qta% = 21
    Public Const POS_ACQUIST_val% = 22
    Public Const POS_VENDUTO_qta% = 23
    Public Const POS_VENDUTO_val% = 24




    Public Structure Struttura
        Dim Causale As String
        Dim Descri As String
        Dim NumFiscale As Boolean
        Dim Bollett As String
        Dim ValPropsto As Long
        Dim SiFiscale As Boolean
        Dim SiDatiMrce As Boolean
        Dim SiCliArt As Boolean
        Dim SiForArt As Boolean
        Dim SiCliCMerc As Boolean
        Dim SiForCMerc As Boolean
        Dim SiCustom As Boolean
        Dim SiLotti As Boolean
        Dim Azione As String
        Dim AzioneLotti As String
        Dim SiDepoFse1 As Boolean
        Dim DepoFase1 As String
        Dim SiSpecFse1 As Boolean
        Dim TSpecFase1 As Long
        Dim SpecFase1 As String
        Dim ObSpecFse1 As Boolean
        Dim SiFse2 As Boolean
        Dim SiDepoFse2 As Boolean
        Dim DepoFase2 As String
        Dim SiSpecFse2 As Boolean
        Dim TSpecFase2 As Long
        Dim SpecFase2 As String
        Dim ObSpecFse2 As Boolean
        Dim Predefnita As Boolean
        Dim InUso As Boolean
        Dim NonFiscale As Boolean
        Dim DatiDocNO As Boolean
        Dim QtaNO As Boolean
        Dim ValNO As Boolean
        Dim ChiChiede As Long
        Dim Disattiva As Boolean
        Dim GenLotto As Boolean
        Dim Analitica As Long
        Dim Segno As Long
        Dim SiGenMatricola As Boolean
        Dim AzioneProduzione As String
        Dim GenPro As Long
        Dim CausaleFase2 As String
        Dim SiOrdCli As Boolean
        Dim SiOrdFor As Boolean
        Dim SiComEst As Boolean
        Dim SiComInt As Boolean
        Dim TipoValoreUnitario As Long
        Dim SegueFattura As Boolean
        Dim AzioneUbi As String
        Dim Ubicazione1 As String
        Dim Ubicazione2 As String
        Dim SiUbi1 As Boolean
        Dim SiUbi2 As Boolean
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
    Private mFiltroElenco As String

    Public Const CAUSALE_GENE& = 1000
    Public Const CAUSALE_PROD& = 2000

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

    Public Property Elenco As List(Of Struttura)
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

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$)
        'Dim myTipo As ClsDatabase.TipoDB = ClsDatabase.Ritorna_Tipo_Database(myDB.Tipo_Database)
        'Select Case myTipo
        '    Case ClsDatabase.TipoDB.MDB, ClsDatabase.TipoDB.OLESQL
        '        Inizializza_Lettura_MDB(codice, myDB.Connessione_MDB, myDB.Tipo_Database)
        '    Case ClsDatabase.TipoDB.MySQL
        '        Inizializza_Lettura_MySQL(codice, myDB.Connessione_MySQL, myDB.Tipo_Database)
        '    Case ClsDatabase.TipoDB.SQL
        '        Inizializza_Lettura_SQL(codice, myDB.Connessione_SQL, myDB.Tipo_Database)
        'End Select
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow

        qs = "SELECT * FROM " & NomeTabella & " WHERE Causale='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
        dt = myDB.Leggi_Query(qs)

        If dt.Rows.Count > 0 Then
            dr = dt.Rows(0)
            With mTesta
                .Causale = codice
                .Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                .NumFiscale = ClsLeggiCampi.Leggi_Bool(dr("NumFiscale"))
                .Bollett = ClsLeggiCampi.Leggi_Text(dr("Bollett"))
                .ValPropsto = ClsLeggiCampi.Leggi_Long(dr("ValPropsto"))
                .SiFiscale = ClsLeggiCampi.Leggi_Bool(dr("SiFiscale"))
                .SiDatiMrce = ClsLeggiCampi.Leggi_Bool(dr("SiDatiMrce"))
                .SiCliArt = ClsLeggiCampi.Leggi_Bool(dr("SiCliArt"))
                .SiForArt = ClsLeggiCampi.Leggi_Bool(dr("SiForArt"))
                .SiCliCMerc = ClsLeggiCampi.Leggi_Bool(dr("SiCliCMerc"))
                .SiForCMerc = ClsLeggiCampi.Leggi_Bool(dr("SiForCMerc"))
                .SiCustom = ClsLeggiCampi.Leggi_Bool(dr("SiCustom"))
                .SiLotti = ClsLeggiCampi.Leggi_Bool(dr("SiLotti"))
                .Azione = ClsLeggiCampi.Leggi_Text(dr("Azione"))
                .AzioneLotti = ClsLeggiCampi.Leggi_Text(dr("AzioneLotti"))
                .SiDepoFse1 = ClsLeggiCampi.Leggi_Bool(dr("SiDepoFse1"))
                .DepoFase1 = ClsLeggiCampi.Leggi_Text(dr("DepoFase1"))
                .SiSpecFse1 = ClsLeggiCampi.Leggi_Bool(dr("SiSpecFse1"))
                .TSpecFase1 = ClsLeggiCampi.Leggi_Long(dr("TSpecFase1"))
                .SpecFase1 = ClsLeggiCampi.Leggi_Text(dr("SpecFase1"))
                .ObSpecFse1 = ClsLeggiCampi.Leggi_Bool(dr("ObSpecFse1"))
                .SiFse2 = ClsLeggiCampi.Leggi_Bool(dr("SiFse2"))
                .SiDepoFse2 = ClsLeggiCampi.Leggi_Bool(dr("SiDepoFse2"))
                .DepoFase2 = ClsLeggiCampi.Leggi_Text(dr("DepoFase2"))
                .SiSpecFse2 = ClsLeggiCampi.Leggi_Bool(dr("SiSpecFse2"))
                .TSpecFase2 = ClsLeggiCampi.Leggi_Long(dr("TSpecFase2"))
                .SpecFase2 = ClsLeggiCampi.Leggi_Text(dr("SpecFase2"))
                .ObSpecFse2 = ClsLeggiCampi.Leggi_Bool(dr("ObSpecFse2"))
                .Predefnita = ClsLeggiCampi.Leggi_Bool(dr("Predefnita"))
                .InUso = ClsLeggiCampi.Leggi_Bool(dr("InUso"))
                .NonFiscale = ClsLeggiCampi.Leggi_Bool(dr("NonFiscale"))
                .DatiDocNO = ClsLeggiCampi.Leggi_Bool(dr("DatiDocNO"))
                .QtaNO = ClsLeggiCampi.Leggi_Bool(dr("QtaNO"))
                .ValNO = ClsLeggiCampi.Leggi_Bool(dr("ValNO"))
                .ChiChiede = ClsLeggiCampi.Leggi_Long(dr("ChiChiede"))
                .Disattiva = ClsLeggiCampi.Leggi_Bool(dr("Disattiva"))
                .GenLotto = ClsLeggiCampi.Leggi_Bool(dr("GenLotto"))
                .Analitica = ClsLeggiCampi.Leggi_Long(dr("Analitica"))
                .Segno = ClsLeggiCampi.Leggi_Long(dr("Segno"))
                .SiGenMatricola = ClsLeggiCampi.Leggi_Bool(dr("SiGenMatricola"))
                .AzioneProduzione = ClsLeggiCampi.Leggi_Text(dr("AzioneProduzione"))
                .GenPro = ClsLeggiCampi.Leggi_Long(dr("GenPro"))
                .CausaleFase2 = ClsLeggiCampi.Leggi_Text(dr("CausaleFase2"))
                .SiOrdCli = ClsLeggiCampi.Leggi_Bool(dr("SiOrdCli"))
                .SiOrdFor = ClsLeggiCampi.Leggi_Bool(dr("SiOrdFor"))
                .SiComEst = ClsLeggiCampi.Leggi_Bool(dr("SiComEst"))
                .SiComInt = ClsLeggiCampi.Leggi_Bool(dr("SiComInt"))
                .TipoValoreUnitario = ClsLeggiCampi.Leggi_Long(dr("TipoValoreUnitario"))
                .SegueFattura = ClsLeggiCampi.Leggi_Bool(dr("SegueFattura"))
                .AzioneUbi = ClsLeggiCampi.Leggi_Text(dr("AzioneUbi"))
                .Ubicazione1 = ClsLeggiCampi.Leggi_Text(dr("Ubicazione1"))
                .Ubicazione2 = ClsLeggiCampi.Leggi_Text(dr("Ubicazione2"))
                .SiUbi1 = ClsLeggiCampi.Leggi_Bool(dr("SiUbi1"))
                .SiUbi2 = ClsLeggiCampi.Leggi_Bool(dr("SiUbi2"))
            End With
        End If
    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Causale = ClsDatabase.VUOTO
        mTesta.Descri = ClsDatabase.VUOTO
        mTesta.NumFiscale = False
        mTesta.Bollett = ClsDatabase.VUOTO
        mTesta.ValPropsto = 0
        mTesta.SiFiscale = False
        mTesta.SiDatiMrce = False
        mTesta.SiCliArt = False
        mTesta.SiForArt = False
        mTesta.SiCliCMerc = False
        mTesta.SiForCMerc = False
        mTesta.SiCustom = False
        mTesta.SiLotti = False
        mTesta.Azione = ClsDatabase.VUOTO
        mTesta.AzioneLotti = ClsDatabase.VUOTO
        mTesta.SiDepoFse1 = False
        mTesta.DepoFase1 = ClsDatabase.VUOTO
        mTesta.SiSpecFse1 = False
        mTesta.TSpecFase1 = 0
        mTesta.SpecFase1 = ClsDatabase.VUOTO
        mTesta.ObSpecFse1 = False
        mTesta.SiFse2 = False
        mTesta.SiDepoFse2 = False
        mTesta.DepoFase2 = ClsDatabase.VUOTO
        mTesta.SiSpecFse2 = False
        mTesta.TSpecFase2 = 0
        mTesta.SpecFase2 = ClsDatabase.VUOTO
        mTesta.ObSpecFse2 = False
        mTesta.Predefnita = False
        mTesta.InUso = False
        mTesta.NonFiscale = False
        mTesta.DatiDocNO = False
        mTesta.QtaNO = False
        mTesta.ValNO = False
        mTesta.ChiChiede = 0
        mTesta.Disattiva = False
        mTesta.GenLotto = False
        mTesta.Analitica = 0
        mTesta.Segno = 0
        mTesta.SiGenMatricola = False
        mTesta.AzioneProduzione = ClsDatabase.VUOTO
        mTesta.GenPro = 0
        mTesta.CausaleFase2 = ClsDatabase.VUOTO
        mTesta.SiOrdCli = False
        mTesta.SiOrdFor = False
        mTesta.SiComEst = False
        mTesta.SiComInt = False
        mTesta.TipoValoreUnitario = 0
        mTesta.SegueFattura = False
        mTesta.AzioneUbi = ClsDatabase.VUOTO
        mTesta.Ubicazione1 = ClsDatabase.VUOTO
        mTesta.Ubicazione2 = ClsDatabase.VUOTO
        mTesta.SiUbi1 = False
        mTesta.SiUbi2 = False

        mFiltroElenco = ""
    End Sub

    Public Shared Function RitornaValoreCauGenChiChiede(ByVal descri$) As Long
        Select Case descri
            Case CAUMAGCHICHIEDEd01 : Return CAUMAGCHICHIEDEv01
            Case CAUMAGCHICHIEDEd02 : Return CAUMAGCHICHIEDEv02
            Case CAUMAGCHICHIEDEd03 : Return CAUMAGCHICHIEDEv03
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function RitornaDescriCauGenChiChiede(ByVal valore&) As String
        Select Case valore
            Case CAUMAGCHICHIEDEv01 : Return CAUMAGCHICHIEDEd01
            Case CAUMAGCHICHIEDEv02 : Return CAUMAGCHICHIEDEd02
            Case CAUMAGCHICHIEDEv03 : Return CAUMAGCHICHIEDEd03
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function RitornaValoreCauProdChiChiede(ByVal descri$) As Long
        Select Case descri
            Case CAUPRODCHICHIEDEd01 : Return CAUPRODCHICHIEDEv01
            Case CAUPRODCHICHIEDEd02 : Return CAUPRODCHICHIEDEv02
            Case CAUPRODCHICHIEDEd03 : Return CAUPRODCHICHIEDEv03
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function RitornaDescriCauProdChiChiede(ByVal valore&) As String
        Select Case valore
            Case CAUPRODCHICHIEDEv01 : Return CAUPRODCHICHIEDEd01
            Case CAUPRODCHICHIEDEv02 : Return CAUPRODCHICHIEDEd02
            Case CAUPRODCHICHIEDEv03 : Return CAUPRODCHICHIEDEd03
            Case Else : Return String.Empty
        End Select
    End Function


    Public Shared Function Ritorna_Descri_Causale(ByVal myDB As ClsDatabase, ByVal codice$) As String
        Return myDB.Recupera_Valore_da_DB(ClsDatabase.CAUMAG, "Causale", codice, ClsDatabase.TipoCampo.Stringa, "Descri")
    End Function


    Public Shared Function Ritorna_Codice_Causale(ByVal myDB As ClsDatabase, ByVal descri$) As String
        Return myDB.Recupera_Valore_da_DB(ClsDatabase.CAUMAG, "Descri", descri, ClsDatabase.TipoCampo.Stringa, "Causale")
    End Function

    Public Shared Function Ritorna_ChiChiede_Causale(ByVal myDB As ClsDatabase, ByVal codice$) As Long
        Dim ret As Long
        Long.TryParse(myDB.Recupera_Valore_da_DB(ClsDatabase.CAUMAG, "Causale", codice, ClsDatabase.TipoCampo.Stringa, "ChiChiede"), ret)
        Return ret
    End Function

    Public Shared Function Ritorna_Tipo_Valore_da_Usare(ByVal myDB As ClsDatabase, ByVal codice$) As Long
        Dim ret As Long
        Long.TryParse(myDB.Recupera_Valore_da_DB(ClsDatabase.CAUMAG, "Causale", codice, ClsDatabase.TipoCampo.Stringa, "TipoValoreUnitario"), ret)
        Return ret
    End Function

End Class
