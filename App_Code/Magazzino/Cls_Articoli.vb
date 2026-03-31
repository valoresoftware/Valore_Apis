Imports System.Data

Public Class Cls_Articoli
    Private NomeTabella As String = ClsDatabase.ARTICOLI_T
    Public Structure Struttura
        Dim Codice2 As String
        Dim Descri As String
        Dim Merce As Boolean
        Dim CodIVA As String
        Dim UMBase As String
        Dim PrzBase As Double
        Dim Sconto1 As Double
        Dim Sconto2 As Double
        Dim ScontoFormula As String
        Dim TipoArt As String
        Dim Categoria1 As String
        Dim Categoria2 As String
        Dim Categoria3 As String
        Dim CatProvv As String
        Dim CatProd As String
        Dim CntrprtAcq As String
        Dim CntrprtVen As String
        Dim CntrprtCon As String
        Dim Vendita As Long
        Dim SiCli As Boolean
        Dim SiFor As Boolean
        Dim Immagine As String
        Dim Produttore As String
        Dim ValorizPr As Long
        Dim Imballaggio As String
        Dim Package As String
        Dim CostoBase1 As Double
        Dim Tipologia As Long
        Dim Costobase2 As Double
        Dim Attivazione As String
        Dim Gestito As Boolean
        Dim Listino1 As String
        Dim Listino2 As String
        Dim NRcostoattivo As Integer
        Dim ArtAcq As Boolean
        Dim ArtVen As Boolean
        Dim ArtFis As Boolean
        Dim Escludi As Boolean
        Dim Disattivo As Boolean
        Dim Tecnico1 As String
        Dim Tecnico2 As String
        Dim Tecnico3 As String
        Dim Articolo As String
        Dim disegno As String
        Dim codicesede2 As String
        Dim cliente As String
        Dim livello1 As String
        Dim aggregazione1 As String
        Dim aggregazione2 As String
        Dim oaggregazione1 As String
        Dim oaggregazione2 As String
        Dim filtro1 As String
        Dim DescriInglese As String
        Dim NumRigheDesc As Integer
        Dim DescriAbbr As String
        Dim EsplKit As Boolean
    End Structure

    Private mTesta As Struttura

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Sub New()
        AzzeraVariabili()
    End Sub
    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Codice2 = ClsDatabase.VUOTO
        mTesta.Descri = ClsDatabase.VUOTO
        mTesta.Merce = False
        mTesta.CodIVA = ClsDatabase.VUOTO
        mTesta.UMBase = ClsDatabase.VUOTO
        mTesta.PrzBase = 0
        mTesta.Sconto1 = 0
        mTesta.Sconto2 = 0
        mTesta.ScontoFormula = ClsDatabase.VUOTO
        mTesta.TipoArt = ClsDatabase.VUOTO
        mTesta.Categoria1 = ClsDatabase.VUOTO
        mTesta.Categoria2 = ClsDatabase.VUOTO
        mTesta.Categoria3 = ClsDatabase.VUOTO
        mTesta.CatProvv = ClsDatabase.VUOTO
        mTesta.CatProd = ClsDatabase.VUOTO
        mTesta.CntrprtAcq = ClsDatabase.VUOTO
        mTesta.CntrprtVen = ClsDatabase.VUOTO
        mTesta.CntrprtCon = ClsDatabase.VUOTO
        mTesta.Vendita = 0
        mTesta.SiCli = False
        mTesta.SiFor = False
        mTesta.Immagine = ClsDatabase.VUOTO
        mTesta.Produttore = ClsDatabase.VUOTO
        mTesta.ValorizPr = 0
        mTesta.Imballaggio = ClsDatabase.VUOTO
        mTesta.Package = ClsDatabase.VUOTO
        mTesta.CostoBase1 = 0
        mTesta.Tipologia = 0
        mTesta.Costobase2 = 0
        mTesta.Attivazione = ClsDatabase.VUOTO
        mTesta.Gestito = False
        mTesta.Listino1 = ClsDatabase.VUOTO
        mTesta.Listino2 = ClsDatabase.VUOTO
        mTesta.NRcostoattivo = 0
        mTesta.ArtAcq = False
        mTesta.ArtVen = False
        mTesta.ArtFis = False
        mTesta.Escludi = False
        mTesta.Disattivo = False
        mTesta.Tecnico1 = ClsDatabase.VUOTO
        mTesta.Tecnico2 = ClsDatabase.VUOTO
        mTesta.Tecnico3 = ClsDatabase.VUOTO
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.disegno = ClsDatabase.VUOTO
        mTesta.codicesede2 = ClsDatabase.VUOTO
        mTesta.cliente = ClsDatabase.VUOTO
        mTesta.livello1 = ClsDatabase.VUOTO
        mTesta.aggregazione1 = ClsDatabase.VUOTO
        mTesta.aggregazione2 = ClsDatabase.VUOTO
        mTesta.oaggregazione1 = ClsDatabase.VUOTO
        mTesta.oaggregazione2 = ClsDatabase.VUOTO
        mTesta.filtro1 = ClsDatabase.VUOTO
        mTesta.DescriInglese = ClsDatabase.VUOTO
        mTesta.NumRigheDesc = 0
        mTesta.DescriAbbr = ClsDatabase.VUOTO
        mTesta.EsplKit = False

    End Sub

    Public Sub Inizializza_Lettura(ByRef myDB As ClsDatabase, ByVal codice$)

        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False

        Dim qualeTabella As String
        qualeTabella = NomeTabella

        dr = Nothing
        Try


            queryString = "SELECT * FROM " & qualeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Articolo = codice
                mTesta.Codice2 = ClsLeggiCampi.Leggi_Text(dr("Codice2"))
                mTesta.Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                mTesta.Merce = ClsLeggiCampi.Leggi_Bool(dr("Merce"))
                mTesta.CodIVA = ClsLeggiCampi.Leggi_Text(dr("CodIVA"))
                mTesta.UMBase = ClsLeggiCampi.Leggi_Text(dr("UMBase"))
                mTesta.PrzBase = ClsLeggiCampi.Leggi_Ddouble(dr("PrzBase"))
                mTesta.Sconto1 = ClsLeggiCampi.Leggi_Ddouble(dr("Sconto1"))
                mTesta.Sconto2 = ClsLeggiCampi.Leggi_Ddouble(dr("Sconto2"))
                mTesta.ScontoFormula = ClsLeggiCampi.Leggi_Text(dr("ScontoFormula"))
                mTesta.TipoArt = ClsLeggiCampi.Leggi_Text(dr("TipoArt"))
                mTesta.Categoria1 = ClsLeggiCampi.Leggi_Text(dr("Categoria1"))
                mTesta.Categoria2 = ClsLeggiCampi.Leggi_Text(dr("Categoria2"))
                mTesta.Categoria3 = ClsLeggiCampi.Leggi_Text(dr("Categoria3"))
                mTesta.CatProvv = ClsLeggiCampi.Leggi_Text(dr("CatProvv"))
                mTesta.CatProd = ClsLeggiCampi.Leggi_Text(dr("CatProd"))
                mTesta.CntrprtAcq = ClsLeggiCampi.Leggi_Text(dr("CntrprtAcq"))
                mTesta.CntrprtVen = ClsLeggiCampi.Leggi_Text(dr("CntrprtVen"))
                mTesta.CntrprtCon = ClsLeggiCampi.Leggi_Text(dr("CntrprtCon"))
                mTesta.Vendita = ClsLeggiCampi.Leggi_Long(dr("Vendita"))
                mTesta.SiCli = ClsLeggiCampi.Leggi_Bool(dr("SiCli"))
                mTesta.SiFor = ClsLeggiCampi.Leggi_Bool(dr("SiFor"))
                mTesta.Immagine = ClsLeggiCampi.Leggi_Text(dr("Immagine"))
                mTesta.Produttore = ClsLeggiCampi.Leggi_Text(dr("Produttore"))
                mTesta.ValorizPr = ClsLeggiCampi.Leggi_Long(dr("ValorizPr"))
                mTesta.Imballaggio = ClsLeggiCampi.Leggi_Text(dr("Imballaggio"))
                mTesta.Package = ClsLeggiCampi.Leggi_Text(dr("Package"))
                mTesta.CostoBase1 = ClsLeggiCampi.Leggi_Ddouble(dr("CostoBase1"))
                mTesta.Tipologia = ClsLeggiCampi.Leggi_Long(dr("Tipologia"))
                mTesta.Costobase2 = ClsLeggiCampi.Leggi_Ddouble(dr("Costobase2"))
                mTesta.Attivazione = ClsLeggiCampi.Leggi_DateS(dr("Attivazione"))
                mTesta.Gestito = ClsLeggiCampi.Leggi_Bool(dr("Gestito"))
                mTesta.Listino1 = ClsLeggiCampi.Leggi_Text(dr("Listino1"))
                mTesta.Listino2 = ClsLeggiCampi.Leggi_Text(dr("Listino2"))
                mTesta.NRcostoattivo = ClsLeggiCampi.Leggi_Inte(dr("NRcostoattivo"))
                mTesta.ArtAcq = ClsLeggiCampi.Leggi_Bool(dr("ArtAcq"))
                mTesta.ArtVen = ClsLeggiCampi.Leggi_Bool(dr("ArtVen"))
                mTesta.ArtFis = ClsLeggiCampi.Leggi_Bool(dr("ArtFis"))
                mTesta.Escludi = ClsLeggiCampi.Leggi_Bool(dr("Escludi"))
                mTesta.Disattivo = ClsLeggiCampi.Leggi_Bool(dr("Disattivo"))
                mTesta.Tecnico1 = ClsLeggiCampi.Leggi_Text(dr("Tecnico1"))
                mTesta.Tecnico2 = ClsLeggiCampi.Leggi_Text(dr("Tecnico2"))
                mTesta.Tecnico3 = ClsLeggiCampi.Leggi_Text(dr("Tecnico3"))
                mTesta.disegno = ClsLeggiCampi.Leggi_Text(dr("disegno"))
                mTesta.codicesede2 = ClsLeggiCampi.Leggi_Text(dr("codicesede2"))
                mTesta.cliente = ClsLeggiCampi.Leggi_Text(dr("cliente"))
                mTesta.livello1 = ClsLeggiCampi.Leggi_Text(dr("livello1"))
                mTesta.aggregazione1 = ClsLeggiCampi.Leggi_Text(dr("aggregazione1"))
                mTesta.aggregazione2 = ClsLeggiCampi.Leggi_Text(dr("aggregazione2"))
                mTesta.oaggregazione1 = ClsLeggiCampi.Leggi_Text(dr("oaggregazione1"))
                mTesta.oaggregazione2 = ClsLeggiCampi.Leggi_Text(dr("oaggregazione2"))
                mTesta.filtro1 = ClsLeggiCampi.Leggi_Text(dr("filtro1"))
                mTesta.DescriInglese = ClsLeggiCampi.Leggi_Text(dr("DescriInglese"))
                mTesta.NumRigheDesc = ClsLeggiCampi.Leggi_Inte(dr("NumRigheDesc"))
                mTesta.DescriAbbr = ClsLeggiCampi.Leggi_Text(dr("DescriAbbr"))
                mTesta.EsplKit = ClsLeggiCampi.Leggi_Bool(dr("EsplKit"))
            Else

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
        numero_campi = 54
        numero_campo_id = 42
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Codice2"
        campi(1) = "Descri"
        campi(2) = "Merce"
        campi(3) = "CodIVA"
        campi(4) = "UMBase"
        campi(5) = "PrzBase"
        campi(6) = "Sconto1"
        campi(7) = "Sconto2"
        campi(8) = "ScontoFormula"
        campi(9) = "TipoArt"
        campi(10) = "Categoria1"
        campi(11) = "Categoria2"
        campi(12) = "Categoria3"
        campi(13) = "CatProvv"
        campi(14) = "CatProd"
        campi(15) = "CntrprtAcq"
        campi(16) = "CntrprtVen"
        campi(17) = "CntrprtCon"
        campi(18) = "Vendita"
        campi(19) = "SiCli"
        campi(20) = "SiFor"
        campi(21) = "Immagine"
        campi(22) = "Produttore"
        campi(23) = "ValorizPr"
        campi(24) = "Imballaggio"
        campi(25) = "Package"
        campi(26) = "CostoBase1"
        campi(27) = "Tipologia"
        campi(28) = "Costobase2"
        campi(29) = "Attivazione"
        campi(30) = "Gestito"
        campi(31) = "Listino1"
        campi(32) = "Listino2"
        campi(33) = "NRcostoattivo"
        campi(34) = "ArtAcq"
        campi(35) = "ArtVen"
        campi(36) = "ArtFis"
        campi(37) = "Escludi"
        campi(38) = "Disattivo"
        campi(39) = "Tecnico1"
        campi(40) = "Tecnico2"
        campi(41) = "Tecnico3"
        campi(42) = "Articolo"
        campi(43) = "disegno"
        campi(44) = "codicesede2"
        campi(45) = "cliente"
        campi(46) = "livello1"
        campi(47) = "aggregazione1"
        campi(48) = "aggregazione2"
        'campi(49) = "oaggregazione1" 'non si salvano xè x nn usati e in tipi diversi di DB sono tipi campi diversi
        'campi(50) = "oaggregazione2"' non si salvano xè x nn usati e in tipi diversi di DB sono tipi campi diversi
        campi(49) = "filtro1"
        campi(50) = "DescriInglese"
        campi(51) = "NumRigheDesc"
        campi(52) = "DescriAbbr"
        campi(53) = "EsplKit"
        With mTesta
            valori(0).v_s = ClsScriviCampi.Scrivi_Text(.Codice2)
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.Descri)
            valori(2).v_b = .Merce : valori(2).quale = ClsDatabase.v_boolean
            valori(3).v_s = ClsScriviCampi.Scrivi_Text(.CodIVA)
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(.UMBase)
            valori(5).v_s = ClsScriviCampi.Scrivi_Double(.PrzBase)
            valori(6).v_s = ClsScriviCampi.Scrivi_Double(.Sconto1)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.Sconto2)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.TipoArt)
            valori(10).v_s = ClsScriviCampi.Scrivi_Text(.Categoria1)
            valori(11).v_s = ClsScriviCampi.Scrivi_Text(.Categoria2)
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.Categoria3)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.CatProvv)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.CatProd)
            valori(15).v_s = ClsScriviCampi.Scrivi_Text(.CntrprtAcq)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.CntrprtVen)
            valori(17).v_s = ClsScriviCampi.Scrivi_Text(.CntrprtCon)
            valori(18).v_l = .Vendita : valori(18).quale = ClsDatabase.v_long
            valori(19).v_b = .SiCli : valori(19).quale = ClsDatabase.v_boolean
            valori(20).v_b = .SiFor : valori(20).quale = ClsDatabase.v_boolean
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.Immagine)
            valori(22).v_s = ClsScriviCampi.Scrivi_Text(.Produttore)
            valori(23).v_l = .ValorizPr : valori(23).quale = ClsDatabase.v_long
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.Imballaggio)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.Package)
            valori(26).v_s = ClsScriviCampi.Scrivi_Double(.CostoBase1)
            valori(27).v_l = .Tipologia : valori(27).quale = ClsDatabase.v_long
            valori(28).v_s = ClsScriviCampi.Scrivi_Double(.Costobase2)
            valori(29).v_s = ClsScriviCampi.Scrivi_Date(.Attivazione)
            valori(30).v_b = .Gestito : valori(30).quale = ClsDatabase.v_boolean
            valori(31).v_s = ClsScriviCampi.Scrivi_Text(.Listino1)
            valori(32).v_s = ClsScriviCampi.Scrivi_Text(.Listino2)
            valori(33).v_i = .NRcostoattivo : valori(33).quale = ClsDatabase.v_integer
            valori(34).v_b = .ArtAcq : valori(34).quale = ClsDatabase.v_boolean
            valori(35).v_b = .ArtVen : valori(35).quale = ClsDatabase.v_boolean
            valori(36).v_b = .ArtFis : valori(36).quale = ClsDatabase.v_boolean
            valori(37).v_b = .Escludi : valori(37).quale = ClsDatabase.v_boolean
            valori(38).v_b = .Disattivo : valori(38).quale = ClsDatabase.v_boolean
            valori(39).v_s = ClsScriviCampi.Scrivi_Text(.Tecnico1)
            valori(40).v_s = ClsScriviCampi.Scrivi_Text(.Tecnico2)
            valori(41).v_s = ClsScriviCampi.Scrivi_Text(.Tecnico3)
            valori(42).v_s = codice
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.disegno)
            valori(44).v_s = ClsScriviCampi.Scrivi_Text(.codicesede2)
            valori(45).v_s = ClsScriviCampi.Scrivi_Text(.cliente)
            valori(46).v_s = ClsScriviCampi.Scrivi_Text(.livello1)
            valori(47).v_s = ClsScriviCampi.Scrivi_Text(.aggregazione1)
            valori(48).v_s = ClsScriviCampi.Scrivi_Text(.aggregazione2)
            'valori(49).v_s = ClsScriviCampi.Scrivi_Text(.oaggregazione1)
            'valori(50).v_s = ClsScriviCampi.Scrivi_Text(.oaggregazione2)
            valori(49).v_s = ClsScriviCampi.Scrivi_Text(.filtro1)
            valori(50).v_s = ClsScriviCampi.Scrivi_Text(.DescriInglese)
            valori(51).v_i = .NumRigheDesc : valori(51).quale = ClsDatabase.v_integer
            valori(52).v_s = ClsScriviCampi.Scrivi_Text(.DescriAbbr)
            valori(53).v_b = .EsplKit : valori(53).quale = ClsDatabase.v_boolean
        End With


        qs = ClsDatabase.Genera_Querystring("Articoli", tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub
End Class
