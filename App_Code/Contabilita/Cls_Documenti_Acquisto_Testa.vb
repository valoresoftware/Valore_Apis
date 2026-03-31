Imports System.Data

Public Class Cls_Documenti_Acquisto_Testa
    Private NomeTabella As String = ClsDatabase.DOCACQTESTA 'inserire il nome o la costante della tabella del DB	

    Public Const TIPODOCACQ% = 1600
    Public Const TIPODOCCL% = 2000

    Public Structure Struttura
        Dim TipoDoc As Long
        Dim NrDoc As String
        Dim DtaDoc As String
        Dim TipoCliFor As Long
        Dim CliFor As String
        Dim Lingua As String
        Dim NsRif As String
        Dim VsRif As String
        Dim CondPag As String
        Dim RateDa As String
        Dim Listino As String
        Dim DtaReg As String
        Dim BancaCli As String
        Dim BancaDitta As String
        Dim SedeDoc As String
        Dim NettoIVA As Boolean
        Dim GiaRiep As Boolean
        Dim SegueFtt As Boolean
        Dim GiaStampa As Boolean
        Dim ModConRiep As String
        Dim RegDocRiep As String
        Dim Divisa As String
        Dim DtaFixing As String
        Dim Area As String
        Dim Agente As String
        Dim CalcProvv As Long
        Dim Maturaz As Long
        Dim PrcMatADF As Double
        Dim CapoArea As String
        Dim ModCon As String
        Dim RegIVA As String
        Dim VlrzBolla As Boolean
        Dim GiaCont As Boolean
        Dim GiaProvv As Boolean
        Dim GiaMov As Boolean
        Dim GiaEmessa As Boolean
        Dim Nota As String
        Dim IdDoc As Long
        Dim CauMov As String
        Dim Bollett As String
        Dim DepoFase1 As String
        Dim SpecFase1 As String
        Dim DepoFase2 As String
        Dim SpecFase2 As String
        Dim NrXABBolla As String
        Dim IDPartita As Long
        Dim IdPNota As Long
        Dim IDIntrstat As Long
        Dim NaturaTran As Long
        Dim Regime As Long
        Dim Trasporto As Long
        Dim StatoDest As String
        Dim Operazione As Long
        Dim IntraAutom As Boolean
        Dim InFatturat As Boolean
        Dim EUnDDT As Boolean
        Dim Commessa As String
        Dim GiaCoAn As Boolean
        Dim Centro As String
        Dim Tipologia As Long
        Dim PercRit1 As Double
        Dim PercRit2 As Double
        Dim ConRitenuta As Boolean
        Dim Valorizzato As Boolean
        Dim NumDDT As String
        Dim dataDDT As String
        Dim NumFat As String
        Dim DataFat As String
        Dim CauDesc As String 'causale del fornitore (descrittiva)
        Dim Colli As Integer
        Dim Peso As Double
        Dim Vettore As String
        Dim Targa As String
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)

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

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal id&)
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow

        qs = "SELECT * FROM " & NomeTabella & " WHERE IdDoc=" & id.ToString
        dt = myDB.Leggi_Query(qs)

        If dt.Rows.Count > 0 Then
            dr = dt.Rows(0)
            With mTesta
                .TipoDoc = ClsLeggiCampi.Leggi_Long(dr.Item("TipoDoc"))
                .NrDoc = ClsLeggiCampi.Leggi_Text(dr.Item("NrDoc"))
                .DtaDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("DtaDoc"))
                .TipoCliFor = ClsLeggiCampi.Leggi_Long(dr.Item("TipoCliFor"))
                .CliFor = ClsLeggiCampi.Leggi_Text(dr.Item("CliFor"))
                .Lingua = ClsLeggiCampi.Leggi_Text(dr.Item("Lingua"))
                .NsRif = ClsLeggiCampi.Leggi_Text(dr.Item("NsRif"))
                .VsRif = ClsLeggiCampi.Leggi_Text(dr.Item("VsRif"))
                .CondPag = ClsLeggiCampi.Leggi_Text(dr.Item("CondPag"))
                .RateDa = ClsLeggiCampi.Leggi_DateS(dr.Item("RateDa"))
                .Listino = ClsLeggiCampi.Leggi_Text(dr.Item("Listino"))
                .DtaReg = ClsLeggiCampi.Leggi_DateS(dr.Item("DtaReg"))
                .BancaCli = ClsLeggiCampi.Leggi_Text(dr.Item("BancaCli"))
                .BancaDitta = ClsLeggiCampi.Leggi_Text(dr.Item("BancaDitta"))
                .SedeDoc = ClsLeggiCampi.Leggi_Text(dr.Item("SedeDoc"))
                .NettoIVA = ClsLeggiCampi.Leggi_Bool(dr.Item("NettoIVA"))
                .GiaRiep = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaRiep"))
                .SegueFtt = ClsLeggiCampi.Leggi_Bool(dr.Item("SegueFtt"))
                .GiaStampa = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaStampa"))
                .ModConRiep = ClsLeggiCampi.Leggi_Text(dr.Item("ModConRiep"))
                .RegDocRiep = ClsLeggiCampi.Leggi_Text(dr.Item("RegDocRiep"))
                .Divisa = ClsLeggiCampi.Leggi_Text(dr.Item("Divisa"))
                .DtaFixing = ClsLeggiCampi.Leggi_DateS(dr.Item("DtaFixing"))
                .Area = ClsLeggiCampi.Leggi_Text(dr.Item("Area"))
                .Agente = ClsLeggiCampi.Leggi_Text(dr.Item("Agente"))
                .CalcProvv = ClsLeggiCampi.Leggi_Long(dr.Item("CalcProvv"))
                .Maturaz = ClsLeggiCampi.Leggi_Long(dr.Item("Maturaz"))
                .PrcMatADF = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PrcMatADF"))
                .CapoArea = ClsLeggiCampi.Leggi_Text(dr.Item("CapoArea"))
                .ModCon = ClsLeggiCampi.Leggi_Text(dr.Item("ModCon"))
                .RegIVA = ClsLeggiCampi.Leggi_Text(dr.Item("RegIVA"))
                .VlrzBolla = ClsLeggiCampi.Leggi_Bool(dr.Item("VlrzBolla"))
                .GiaCont = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaCont"))
                .GiaProvv = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaProvv"))
                .GiaMov = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaMov"))
                .GiaEmessa = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaEmessa"))
                .Nota = ClsLeggiCampi.Leggi_Text(dr.Item("Nota"))
                .IdDoc = ClsLeggiCampi.Leggi_Long(dr.Item("IdDoc"))
                .CauMov = ClsLeggiCampi.Leggi_Text(dr.Item("CauMov"))
                .Bollett = ClsLeggiCampi.Leggi_Text(dr.Item("Bollett"))
                .DepoFase1 = ClsLeggiCampi.Leggi_Text(dr.Item("DepoFase1"))
                .SpecFase1 = ClsLeggiCampi.Leggi_Text(dr.Item("SpecFase1"))
                .DepoFase2 = ClsLeggiCampi.Leggi_Text(dr.Item("DepoFase2"))
                .SpecFase2 = ClsLeggiCampi.Leggi_Text(dr.Item("SpecFase2"))
                .NrXABBolla = ClsLeggiCampi.Leggi_Text(dr.Item("NrXABBolla"))
                .IDPartita = ClsLeggiCampi.Leggi_Long(dr.Item("IDPartita"))
                .IdPNota = ClsLeggiCampi.Leggi_Long(dr.Item("IdPNota"))
                .IDIntrstat = ClsLeggiCampi.Leggi_Long(dr.Item("IDIntrstat"))
                .NaturaTran = ClsLeggiCampi.Leggi_Long(dr.Item("NaturaTran"))
                .Regime = ClsLeggiCampi.Leggi_Long(dr.Item("Regime"))
                .Trasporto = ClsLeggiCampi.Leggi_Long(dr.Item("Trasporto"))
                .StatoDest = ClsLeggiCampi.Leggi_Text(dr.Item("StatoDest"))
                .Operazione = ClsLeggiCampi.Leggi_Long(dr.Item("Operazione"))
                .IntraAutom = ClsLeggiCampi.Leggi_Bool(dr.Item("IntraAutom"))
                .InFatturat = ClsLeggiCampi.Leggi_Bool(dr.Item("InFatturat"))
                .EUnDDT = ClsLeggiCampi.Leggi_Bool(dr.Item("EUnDDT"))
                .Commessa = ClsLeggiCampi.Leggi_Text(dr.Item("Commessa"))
                .GiaCoAn = ClsLeggiCampi.Leggi_Bool(dr.Item("GiaCoAn"))
                .Centro = ClsLeggiCampi.Leggi_Text(dr.Item("Centro"))
                .Tipologia = ClsLeggiCampi.Leggi_Long(dr.Item("Tipologia"))
                .PercRit1 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PercRit1"))
                .PercRit2 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PercRit2"))
                .ConRitenuta = ClsLeggiCampi.Leggi_Bool(dr.Item("ConRitenuta"))
                .Valorizzato = ClsLeggiCampi.Leggi_Bool(dr.Item("Valorizzato"))
                .NumDDT = ClsLeggiCampi.Leggi_Text(dr.Item("NumDDT"))
                .dataDDT = ClsLeggiCampi.Leggi_DateS(dr.Item("dataDDT"))
                .NumFat = ClsLeggiCampi.Leggi_Text(dr.Item("NumFat"))
                .DataFat = ClsLeggiCampi.Leggi_DateS(dr.Item("DataFat"))
                .CauDesc = ClsLeggiCampi.Leggi_Text(dr.Item("CauDesc"))
                .Colli = ClsLeggiCampi.Leggi_Inte(dr.Item("Colli"))
                .Peso = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Peso"))
                .Vettore = ClsLeggiCampi.Leggi_Text(dr.Item("Vettore"))
                .Targa = ClsLeggiCampi.Leggi_Text(dr.Item("Targa"))
            End With
        End If
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal id&, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 73
        numero_campo_id = 37
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "TipoDoc"
        campi(1) = "NrDoc"
        campi(2) = "DtaDoc"
        campi(3) = "TipoCliFor"
        campi(4) = "CliFor"
        campi(5) = "Lingua"
        campi(6) = "NsRif"
        campi(7) = "VsRif"
        campi(8) = "CondPag"
        campi(9) = "RateDa"
        campi(10) = "Listino"
        campi(11) = "DtaReg"
        campi(12) = "BancaCli"
        campi(13) = "BancaDitta"
        campi(14) = "SedeDoc"
        campi(15) = "NettoIVA"
        campi(16) = "GiaRiep"
        campi(17) = "SegueFtt"
        campi(18) = "GiaStampa"
        campi(19) = "ModConRiep"
        campi(20) = "RegDocRiep"
        campi(21) = "Divisa"
        campi(22) = "DtaFixing"
        campi(23) = "Area"
        campi(24) = "Agente"
        campi(25) = "CalcProvv"
        campi(26) = "Maturaz"
        campi(27) = "PrcMatADF"
        campi(28) = "CapoArea"
        campi(29) = "ModCon"
        campi(30) = "RegIVA"
        campi(31) = "VlrzBolla"
        campi(32) = "GiaCont"
        campi(33) = "GiaProvv"
        campi(34) = "GiaMov"
        campi(35) = "GiaEmessa"
        campi(36) = "Nota"
        campi(37) = "IdDoc"
        campi(38) = "CauMov"
        campi(39) = "Bollett"
        campi(40) = "DepoFase1"
        campi(41) = "SpecFase1"
        campi(42) = "DepoFase2"
        campi(43) = "SpecFase2"
        campi(44) = "NrXABBolla"
        campi(45) = "IDPartita"
        campi(46) = "IdPNota"
        campi(47) = "IDIntrstat"
        campi(48) = "NaturaTran"
        campi(49) = "Regime"
        campi(50) = "Trasporto"
        campi(51) = "StatoDest"
        campi(52) = "Operazione"
        campi(53) = "IntraAutom"
        campi(54) = "InFatturat"
        campi(55) = "EUnDDT"
        campi(56) = "Commessa"
        campi(57) = "GiaCoAn"
        campi(58) = "Centro"
        campi(59) = "Tipologia"
        campi(60) = "PercRit1"
        campi(61) = "PercRit2"
        campi(62) = "ConRitenuta"
        campi(63) = "Valorizzato"
        campi(64) = "NumDDT"
        campi(65) = "dataDDT"
        campi(66) = "NumFat"
        campi(67) = "DataFat"
        campi(68) = "CauDesc"
        campi(69) = "Colli"
        campi(70) = "Peso"
        campi(71) = "Vettore"
        campi(72) = "Targa"

        'Select Case ClsDatabase.Ritorna_Tipo_Database(myDB.Tipo_Database)
        '    'impostare valore campi x ogni tipo database
        '    Case ClsDatabase.TipoDB.MySQL

        '    Case ClsDatabase.TipoDB.MDB
        With mTesta
            valori(0).v_l = .TipoDoc : valori(0).quale = ClsDatabase.v_long
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.NrDoc)
            valori(2).v_s = ClsScriviCampi.Scrivi_Date(.DtaDoc)
            valori(3).v_l = .TipoCliFor : valori(3).quale = ClsDatabase.v_long
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(.CliFor)
            valori(5).v_s = ClsScriviCampi.Scrivi_Text(.Lingua)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.NsRif)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.VsRif)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.CondPag)
            valori(9).v_s = ClsScriviCampi.Scrivi_Date(.RateDa)
            valori(10).v_s = ClsScriviCampi.Scrivi_Text(.Listino)
            valori(11).v_s = ClsScriviCampi.Scrivi_Date(.DtaReg)
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.BancaCli)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.BancaDitta)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.SedeDoc)
            valori(15).v_b = .NettoIVA : valori(15).quale = ClsDatabase.v_boolean
            valori(16).v_b = .GiaRiep : valori(16).quale = ClsDatabase.v_boolean
            valori(17).v_b = .SegueFtt : valori(17).quale = ClsDatabase.v_boolean
            valori(18).v_b = .GiaStampa : valori(18).quale = ClsDatabase.v_boolean
            valori(19).v_s = ClsScriviCampi.Scrivi_Text(.ModConRiep)
            valori(20).v_s = ClsScriviCampi.Scrivi_Text(.RegDocRiep)
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.Divisa)
            valori(22).v_s = ClsScriviCampi.Scrivi_Date(.DtaFixing)
            valori(23).v_s = ClsScriviCampi.Scrivi_Text(.Area)
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.Agente)
            valori(25).v_l = .CalcProvv : valori(25).quale = ClsDatabase.v_long
            valori(26).v_l = .Maturaz : valori(26).quale = ClsDatabase.v_long
            valori(27).v_s = ClsScriviCampi.Scrivi_Double(.PrcMatADF)
            valori(28).v_s = ClsScriviCampi.Scrivi_Text(.CapoArea)
            valori(29).v_s = ClsScriviCampi.Scrivi_Text(.ModCon)
            valori(30).v_s = ClsScriviCampi.Scrivi_Text(.RegIVA)
            valori(31).v_b = .VlrzBolla : valori(31).quale = ClsDatabase.v_boolean
            valori(32).v_b = .GiaCont : valori(32).quale = ClsDatabase.v_boolean
            valori(33).v_b = .GiaProvv : valori(33).quale = ClsDatabase.v_boolean
            valori(34).v_b = .GiaMov : valori(34).quale = ClsDatabase.v_boolean
            valori(35).v_b = .GiaEmessa : valori(35).quale = ClsDatabase.v_boolean
            valori(36).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
            valori(37).v_l = id : valori(37).quale = ClsDatabase.v_long
            valori(38).v_s = ClsScriviCampi.Scrivi_Text(.CauMov)
            valori(39).v_s = ClsScriviCampi.Scrivi_Text(.Bollett)
            valori(40).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase1)
            valori(41).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase1)
            valori(42).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase2)
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase2)
            valori(44).v_s = ClsScriviCampi.Scrivi_Text(.NrXABBolla)
            valori(45).v_l = .IDPartita : valori(45).quale = ClsDatabase.v_long
            valori(46).v_l = .IdPNota : valori(46).quale = ClsDatabase.v_long
            valori(47).v_l = .IDIntrstat : valori(47).quale = ClsDatabase.v_long
            valori(48).v_l = .NaturaTran : valori(48).quale = ClsDatabase.v_long
            valori(49).v_l = .Regime : valori(49).quale = ClsDatabase.v_long
            valori(50).v_l = .Trasporto : valori(50).quale = ClsDatabase.v_long
            valori(51).v_s = ClsScriviCampi.Scrivi_Text(.StatoDest)
            valori(52).v_l = .Operazione : valori(52).quale = ClsDatabase.v_long
            valori(53).v_b = .IntraAutom : valori(53).quale = ClsDatabase.v_boolean
            valori(54).v_b = .InFatturat : valori(54).quale = ClsDatabase.v_boolean
            valori(55).v_b = .EUnDDT : valori(55).quale = ClsDatabase.v_boolean
            valori(56).v_s = ClsScriviCampi.Scrivi_Text(.Commessa)
            valori(57).v_b = .GiaCoAn : valori(57).quale = ClsDatabase.v_boolean
            valori(58).v_s = ClsScriviCampi.Scrivi_Text(.Centro)
            valori(59).v_l = .Tipologia : valori(59).quale = ClsDatabase.v_long
            valori(60).v_s = ClsScriviCampi.Scrivi_Double(.PercRit1)
            valori(61).v_s = ClsScriviCampi.Scrivi_Double(.PercRit2)
            valori(62).v_b = .ConRitenuta : valori(62).quale = ClsDatabase.v_boolean
            valori(63).v_b = .Valorizzato : valori(63).quale = ClsDatabase.v_boolean
            valori(64).v_s = ClsScriviCampi.Scrivi_Text(.NumDDT)
            valori(65).v_s = ClsScriviCampi.Scrivi_Date(.dataDDT)
            valori(66).v_s = ClsScriviCampi.Scrivi_Text(.NumFat)
            valori(67).v_s = ClsScriviCampi.Scrivi_Date(.DataFat)
            valori(68).v_s = ClsScriviCampi.Scrivi_Text(.CauDesc)
            valori(69).v_i = .Colli : valori(69).quale = ClsDatabase.v_integer
            valori(70).v_s = ClsScriviCampi.Scrivi_Double(.Peso)
            valori(71).v_s = ClsScriviCampi.Scrivi_Text(.Vettore)
            valori(72).v_s = ClsScriviCampi.Scrivi_Text(.Targa)
        End With
        '    Case ClsDatabase.TipoDB.SQL

        'End Select

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        With mTesta
            .TipoDoc = 0
            .NrDoc = ClsDatabase.VUOTO
            .DtaDoc = ClsDatabase.VUOTO
            .TipoCliFor = 0
            .CliFor = ClsDatabase.VUOTO
            .Lingua = ClsDatabase.VUOTO
            .NsRif = ClsDatabase.VUOTO
            .VsRif = ClsDatabase.VUOTO
            .CondPag = ClsDatabase.VUOTO
            .RateDa = ClsDatabase.VUOTO
            .Listino = ClsDatabase.VUOTO
            .DtaReg = ClsDatabase.VUOTO
            .BancaCli = ClsDatabase.VUOTO
            .BancaDitta = ClsDatabase.VUOTO
            .SedeDoc = ClsDatabase.VUOTO
            .NettoIVA = False
            .GiaRiep = False
            .SegueFtt = False
            .GiaStampa = False
            .ModConRiep = ClsDatabase.VUOTO
            .RegDocRiep = ClsDatabase.VUOTO
            .Divisa = ClsDatabase.VUOTO
            .DtaFixing = ClsDatabase.VUOTO
            .Area = ClsDatabase.VUOTO
            .Agente = ClsDatabase.VUOTO
            .CalcProvv = 0
            .Maturaz = 0
            .PrcMatADF = 0
            .CapoArea = ClsDatabase.VUOTO
            .ModCon = ClsDatabase.VUOTO
            .RegIVA = ClsDatabase.VUOTO
            .VlrzBolla = False
            .GiaCont = False
            .GiaProvv = False
            .GiaMov = False
            .GiaEmessa = False
            .Nota = ClsDatabase.VUOTO
            .IdDoc = 0
            .CauMov = ClsDatabase.VUOTO
            .Bollett = ClsDatabase.VUOTO
            .DepoFase1 = ClsDatabase.VUOTO
            .SpecFase1 = ClsDatabase.VUOTO
            .DepoFase2 = ClsDatabase.VUOTO
            .SpecFase2 = ClsDatabase.VUOTO
            .NrXABBolla = ClsDatabase.VUOTO
            .IDPartita = 0
            .IdPNota = 0
            .IDIntrstat = 0
            .NaturaTran = 0
            .Regime = 0
            .Trasporto = 0
            .StatoDest = ClsDatabase.VUOTO
            .Operazione = 0
            .IntraAutom = False
            .InFatturat = False
            .EUnDDT = False
            .Commessa = ClsDatabase.VUOTO
            .GiaCoAn = False
            .Centro = ClsDatabase.VUOTO
            .Tipologia = 0
            .PercRit1 = 0
            .PercRit2 = 0
            .ConRitenuta = False
            .Valorizzato = False
            .NumDDT = ClsDatabase.VUOTO
            .dataDDT = ClsDatabase.VUOTO
            .NumFat = ClsDatabase.VUOTO
            .DataFat = ClsDatabase.VUOTO
            .CauDesc = ClsDatabase.VUOTO
            .Colli = 0
            .Peso = 0
            .Vettore = ClsDatabase.VUOTO
            .Targa = ClsDatabase.VUOTO
        End With

    End Sub

    Public Function Associa_Documento(ByVal azienda$, ByVal iddoc&, ByVal data64$) As Boolean

        Dim qs As String

        Dim riga As Integer
        data64 = data64.Replace("data:application/pdf;base64,", "")

        qs = "SELECT MAX(riga) AS ultriga FROM DocAcqFiles "
        qs &= " WHERE iddoc=" & iddoc.ToString
        Dim dt As DataTable
        Dim myDB As New ClsDatabase(azienda, True)
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            riga = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("ultriga")) + 1
        Else
            riga = 1
        End If


        qs = "INSERT INTO DocAcqFiles (iddoc,riga,data,descrizione,nomefile,data64,dimensione) "
        qs &= " VALUES("
        qs &= iddoc.ToString & ","
        qs &= riga.ToString & ","
        qs &= Cls_GF.Scrivi_Data_Query(myDB, Cls_GF.Data_Stringa(Date.Now.Date)) & ","
        qs &= "'scansione documento', "
        qs &= "'documento.pdf', "
        qs &= "'" & ClsScriviCampi.Scrivi_Text(data64) & "',"
        qs &= "0"
        qs &= ")"
        myDB.Scrivi_Query(qs)
        Return myDB.Finalizza_e_Chiudi_Connessione


    End Function

End Class
