Imports System.Data

Public Class Cls_Documenti_Acquisto_Righe
    Private NomeTabella As String = ClsDatabase.DOCACQRIGHE 'inserire il nome o la costante della tabella del DB	

    Public Structure Struttura
        Dim IdDoc As Long
        Dim Riga As Integer
        Dim TipoRiga As Long
        Dim Descri As String
        Dim NonRiporta As Boolean
        Dim NoInDocRie As Boolean
        Dim Articolo As String
        Dim UnMis As String
        Dim Quantita As Double
        Dim QtaAcc1 As Double
        Dim QtaAcc2 As Double
        Dim QtaAcc3 As Double
        Dim ValUnit As Double
        Dim Imponibile As Double
        Dim CodIVA As String
        Dim Totale As Double
        Dim Sconto1 As Double
        Dim Sconto2 As Double
        Dim ScontoFormula As String
        Dim ImpSconto As Double
        Dim Cntprt As String
        Dim TipoDocSca As Long
        Dim IdDocSca As Long
        Dim RgDocSca As Integer
        Dim TipoVend As Long
        Dim NrColli As Integer
        Dim UnMisColli As String
        Dim PesoLordo As Double
        Dim PesoNetto As Double
        Dim Cubaggio As Double
        Dim InFatturat As Boolean
        Dim TipoDoc As Long
        Dim DtaDoc As String
        Dim TipoCliFor As Long
        Dim CliFor As String
        Dim QtaAcc4 As Double
        Dim IdOrdCli As Long
        Dim NrOrdCli As String
        Dim PosOrdCli As Integer
        Dim ChiuOrdCli As Boolean
        Dim NrKitDoc As Integer
        Dim QtaKit As Double
        Dim PercProvv As Double
        Dim ProvCapoarea As Double
        Dim ScontoAge As Double
        Dim CatProvv As String
        Dim ScontoRip As Double
        Dim Imballo As String
        Dim DataConsegna As String
        Dim Commessa As String
        Dim CatProd As String

    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public Property Riga As Struttura
        Get
            Return mTesta
        End Get
        Set(value As Struttura)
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



    Public Sub Inizializza_Lettura_Righe(ByVal myDB As ClsDatabase, ByVal id&)
        Dim dt As DataTable
        Dim qs As String
        Dim dr As DataRow
        Dim NB As Struttura

        qs = "SELECT * FROM " & NomeTabella & " WHERE IdDoc=" & id.ToString & " ORDER BY Riga"
        dt = myDB.Leggi_Query(qs)

        mElenco = New List(Of Struttura)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                dr = dt.Rows(i)
                NB = New Struttura
                With NB
                    .IdDoc = ClsLeggiCampi.Leggi_Long(dr.Item("IdDoc"))
                    .Riga = ClsLeggiCampi.Leggi_Inte(dr.Item("Riga"))
                    .TipoRiga = ClsLeggiCampi.Leggi_Long(dr.Item("TipoRiga"))
                    .Descri = ClsLeggiCampi.Leggi_Text(dr.Item("Descri"))
                    .NonRiporta = ClsLeggiCampi.Leggi_Bool(dr.Item("NonRiporta"))
                    .NoInDocRie = ClsLeggiCampi.Leggi_Bool(dr.Item("NoInDocRie"))
                    .Articolo = ClsLeggiCampi.Leggi_Text(dr.Item("Articolo"))
                    .UnMis = ClsLeggiCampi.Leggi_Text(dr.Item("UnMis"))
                    .Quantita = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Quantita"))
                    .QtaAcc1 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("QtaAcc1"))
                    .QtaAcc2 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("QtaAcc2"))
                    .QtaAcc3 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("QtaAcc3"))
                    .ValUnit = ClsLeggiCampi.Leggi_Ddouble(dr.Item("ValUnit"))
                    .Imponibile = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Imponibile"))
                    .CodIVA = ClsLeggiCampi.Leggi_Text(dr.Item("CodIVA"))
                    .Totale = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Totale"))
                    .Sconto1 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Sconto1"))
                    .Sconto2 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Sconto2"))
                    .ScontoFormula = ClsLeggiCampi.Leggi_Text(dr.Item("ScontoFormula"))
                    .ImpSconto = ClsLeggiCampi.Leggi_Ddouble(dr.Item("ImpSconto"))
                    .Cntprt = ClsLeggiCampi.Leggi_Text(dr.Item("Cntprt"))
                    .TipoDocSca = ClsLeggiCampi.Leggi_Long(dr.Item("TipoDocSca"))
                    .IdDocSca = ClsLeggiCampi.Leggi_Long(dr.Item("IdDocSca"))
                    .RgDocSca = ClsLeggiCampi.Leggi_Inte(dr.Item("RgDocSca"))
                    .TipoVend = ClsLeggiCampi.Leggi_Long(dr.Item("TipoVend"))
                    .NrColli = ClsLeggiCampi.Leggi_Inte(dr.Item("NrColli"))
                    .UnMisColli = ClsLeggiCampi.Leggi_Text(dr.Item("UnMisColli"))
                    .PesoLordo = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PesoLordo"))
                    .PesoNetto = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PesoNetto"))
                    .Cubaggio = ClsLeggiCampi.Leggi_Ddouble(dr.Item("Cubaggio"))
                    .InFatturat = ClsLeggiCampi.Leggi_Bool(dr.Item("InFatturat"))
                    .TipoDoc = ClsLeggiCampi.Leggi_Long(dr.Item("TipoDoc"))
                    .DtaDoc = ClsLeggiCampi.Leggi_DateS(dr.Item("DtaDoc"))
                    .TipoCliFor = ClsLeggiCampi.Leggi_Long(dr.Item("TipoCliFor"))
                    .CliFor = ClsLeggiCampi.Leggi_Text(dr.Item("CliFor"))
                    .QtaAcc4 = ClsLeggiCampi.Leggi_Ddouble(dr.Item("QtaAcc4"))
                    .IdOrdCli = ClsLeggiCampi.Leggi_Long(dr.Item("IdOrdCli"))
                    .NrOrdCli = ClsLeggiCampi.Leggi_Text(dr.Item("NrOrdCli"))
                    .PosOrdCli = ClsLeggiCampi.Leggi_Inte(dr.Item("PosOrdCli"))
                    .ChiuOrdCli = ClsLeggiCampi.Leggi_Bool(dr.Item("ChiuOrdCli"))
                    .NrKitDoc = ClsLeggiCampi.Leggi_Inte(dr.Item("NrKitDoc"))
                    .QtaKit = ClsLeggiCampi.Leggi_Ddouble(dr.Item("QtaKit"))
                    .PercProvv = ClsLeggiCampi.Leggi_Ddouble(dr.Item("PercProvv"))
                    .ProvCapoarea = ClsLeggiCampi.Leggi_Ddouble(dr.Item("ProvCapoarea"))
                    .ScontoAge = ClsLeggiCampi.Leggi_Ddouble(dr.Item("ScontoAge"))
                    .CatProvv = ClsLeggiCampi.Leggi_Text(dr.Item("CatProvv"))
                    .ScontoRip = ClsLeggiCampi.Leggi_Ddouble(dr.Item("ScontoRip"))
                    .Imballo = ClsLeggiCampi.Leggi_Text(dr.Item("Imballo"))
                    .DataConsegna = ClsLeggiCampi.Leggi_DateS(dr.Item("DataConsegna"))
                    .Commessa = ClsLeggiCampi.Leggi_Text(dr.Item("Commessa"))
                    .CatProd = ClsLeggiCampi.Leggi_Text(dr.Item("CatProd"))

                End With
                mElenco.Add(NB)
                NB = Nothing
            Next i
        End If
    End Sub


    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal id&, ByVal riga%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 51
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "IdDoc"
        campi(1) = "Riga"
        campi(2) = "TipoRiga"
        campi(3) = "Descri"
        campi(4) = "NonRiporta"
        campi(5) = "NoInDocRie"
        campi(6) = "Articolo"
        campi(7) = "UnMis"
        campi(8) = "Quantita"
        campi(9) = "QtaAcc1"
        campi(10) = "QtaAcc2"
        campi(11) = "QtaAcc3"
        campi(12) = "ValUnit"
        campi(13) = "Imponibile"
        campi(14) = "CodIVA"
        campi(15) = "Totale"
        campi(16) = "Sconto1"
        campi(17) = "Sconto2"
        campi(18) = "ScontoFormula"
        campi(19) = "ImpSconto"
        campi(20) = "Cntprt"
        campi(21) = "TipoDocSca"
        campi(22) = "IdDocSca"
        campi(23) = "RgDocSca"
        campi(24) = "TipoVend"
        campi(25) = "NrColli"
        campi(26) = "UnMisColli"
        campi(27) = "PesoLordo"
        campi(28) = "PesoNetto"
        campi(29) = "Cubaggio"
        campi(30) = "InFatturat"
        campi(31) = "TipoDoc"
        campi(32) = "DtaDoc"
        campi(33) = "TipoCliFor"
        campi(34) = "CliFor"
        campi(35) = "QtaAcc4"
        campi(36) = "IdOrdCli"
        campi(37) = "NrOrdCli"
        campi(38) = "PosOrdCli"
        campi(39) = "ChiuOrdCli"
        campi(40) = "NrKitDoc"
        campi(41) = "QtaKit"
        campi(42) = "PercProvv"
        campi(43) = "ProvCapoarea"
        campi(44) = "ScontoAge"
        campi(45) = "CatProvv"
        campi(46) = "ScontoRip"
        campi(47) = "Imballo"
        campi(48) = "DataConsegna"
        campi(49) = "Commessa"
        campi(50) = "CatProd"


        'Select Case ClsDatabase.Ritorna_Tipo_Database(myDB.Tipo_Database)
        '    'impostare valore campi x ogni tipo database
        '    Case ClsDatabase.TipoDB.MySQL

        '    Case ClsDatabase.TipoDB.MDB
        With mTesta
            valori(0).v_l = id : valori(0).quale = ClsDatabase.v_long
            valori(1).v_i = riga : valori(1).quale = ClsDatabase.v_integer
            valori(2).v_l = .TipoRiga : valori(2).quale = ClsDatabase.v_long
            valori(3).v_s = ClsScriviCampi.Scrivi_Text(.Descri)
            valori(4).v_b = .NonRiporta : valori(4).quale = ClsDatabase.v_boolean
            valori(5).v_b = .NoInDocRie : valori(5).quale = ClsDatabase.v_boolean
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.Articolo)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.UnMis)
            valori(8).v_s = ClsScriviCampi.Scrivi_Double(.Quantita)
            valori(9).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc1)
            valori(10).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc2)
            valori(11).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc3)
            valori(12).v_s = ClsScriviCampi.Scrivi_Double(.ValUnit)
            valori(13).v_s = ClsScriviCampi.Scrivi_Double(.Imponibile)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.CodIVA)
            valori(15).v_s = ClsScriviCampi.Scrivi_Double(.Totale)
            valori(16).v_s = ClsScriviCampi.Scrivi_Double(.Sconto1)
            valori(17).v_s = ClsScriviCampi.Scrivi_Double(.Sconto2)
            valori(18).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula)
            valori(19).v_s = ClsScriviCampi.Scrivi_Double(.ImpSconto)
            valori(20).v_s = ClsScriviCampi.Scrivi_Text(.Cntprt)
            valori(21).v_l = .TipoDocSca : valori(21).quale = ClsDatabase.v_long
            valori(22).v_l = .IdDocSca : valori(22).quale = ClsDatabase.v_long
            valori(23).v_i = .RgDocSca : valori(23).quale = ClsDatabase.v_integer
            valori(24).v_l = .TipoVend : valori(24).quale = ClsDatabase.v_long
            valori(25).v_i = .NrColli : valori(25).quale = ClsDatabase.v_integer
            valori(26).v_s = ClsScriviCampi.Scrivi_Text(.UnMisColli)
            valori(27).v_s = ClsScriviCampi.Scrivi_Double(.PesoLordo)
            valori(28).v_s = ClsScriviCampi.Scrivi_Double(.PesoNetto)
            valori(29).v_s = ClsScriviCampi.Scrivi_Double(.Cubaggio)
            valori(30).v_b = .InFatturat : valori(30).quale = ClsDatabase.v_boolean
            valori(31).v_l = .TipoDoc : valori(31).quale = ClsDatabase.v_long
            valori(32).v_s = ClsScriviCampi.Scrivi_Date(.DtaDoc)
            valori(33).v_l = .TipoCliFor : valori(33).quale = ClsDatabase.v_long
            valori(34).v_s = ClsScriviCampi.Scrivi_Text(.CliFor)
            valori(35).v_s = ClsScriviCampi.Scrivi_Double(.QtaAcc4)
            valori(36).v_l = .IdOrdCli : valori(36).quale = ClsDatabase.v_long
            valori(37).v_s = ClsScriviCampi.Scrivi_Text(.NrOrdCli)
            valori(38).v_i = .PosOrdCli : valori(38).quale = ClsDatabase.v_integer
            valori(39).v_b = .ChiuOrdCli : valori(39).quale = ClsDatabase.v_boolean
            valori(40).v_i = .NrKitDoc : valori(40).quale = ClsDatabase.v_integer
            valori(41).v_s = ClsScriviCampi.Scrivi_Double(.QtaKit)
            valori(42).v_s = ClsScriviCampi.Scrivi_Double(.PercProvv)
            valori(43).v_s = ClsScriviCampi.Scrivi_Double(.ProvCapoarea)
            valori(44).v_s = ClsScriviCampi.Scrivi_Double(.ScontoAge)
            valori(45).v_s = ClsScriviCampi.Scrivi_Text(.CatProvv)
            valori(46).v_s = ClsScriviCampi.Scrivi_Double(.ScontoRip)
            valori(47).v_s = ClsScriviCampi.Scrivi_Text(.Imballo)
            valori(48).v_s = ClsScriviCampi.Scrivi_Date(.DataConsegna)
            valori(49).v_s = ClsScriviCampi.Scrivi_Text(.Commessa)
            valori(50).v_s = ClsScriviCampi.Scrivi_Text(.CatProd)


        End With
        '    Case ClsDatabase.TipoDB.SQL

        'End Select

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        With mTesta
            .IdDoc = 0
            .Riga = 0
            .TipoRiga = 0
            .Descri = ClsDatabase.VUOTO
            .NonRiporta = False
            .NoInDocRie = False
            .Articolo = ClsDatabase.VUOTO
            .UnMis = ClsDatabase.VUOTO
            .Quantita = 0
            .QtaAcc1 = 0
            .QtaAcc2 = 0
            .QtaAcc3 = 0
            .ValUnit = 0
            .Imponibile = 0
            .CodIVA = ClsDatabase.VUOTO
            .Totale = 0
            .Sconto1 = 0
            .Sconto2 = 0
            .ScontoFormula = ClsDatabase.VUOTO
            .ImpSconto = 0
            .Cntprt = ClsDatabase.VUOTO
            .TipoDocSca = 0
            .IdDocSca = 0
            .RgDocSca = 0
            .TipoVend = 0
            .NrColli = 0
            .UnMisColli = ClsDatabase.VUOTO
            .PesoLordo = 0
            .PesoNetto = 0
            .Cubaggio = 0
            .InFatturat = False
            .TipoDoc = 0
            .DtaDoc = ClsDatabase.VUOTO
            .TipoCliFor = 0
            .CliFor = ClsDatabase.VUOTO
            .QtaAcc4 = 0
            .IdOrdCli = 0
            .NrOrdCli = ClsDatabase.VUOTO
            .PosOrdCli = 0
            .ChiuOrdCli = False
            .NrKitDoc = 0
            .QtaKit = 0
            .PercProvv = 0
            .ProvCapoarea = 0
            .ScontoAge = 0
            .CatProvv = ClsDatabase.VUOTO
            .ScontoRip = 0
            .Imballo = ClsDatabase.VUOTO
            .DataConsegna = ClsDatabase.VUOTO
            .Commessa = ClsDatabase.VUOTO
            .CatProd = ClsDatabase.VUOTO

        End With

    End Sub
End Class
