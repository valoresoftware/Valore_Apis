Imports System.Data

Public Class Cls_Documenti_Righe
    Public Structure StrutturaRiga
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
        Dim PercProvv As Double
        Dim ProvCapoarea As Double
        Dim ScontoAge As Double
        Dim CatProvv As String
        Dim ScontoRip As Double
        Dim Imballo As String
        Dim DataConsegna As String
        Dim PercProv2 As Double
        Dim rif_seriale2 As String
        Dim InizPeriodo As String
        Dim FinePeriodo As String
        Dim EscludiRite As Boolean
        Dim TipoRif As Integer
        Dim IdRif As Long
    End Structure

    Private mRiga As StrutturaRiga
    Private mElenco As List(Of StrutturaRiga)

    Public Property Riga As StrutturaRiga
        Get
            Return mRiga
        End Get
        Set(value As StrutturaRiga)
            mRiga = value
        End Set
    End Property

    Public Property Elenco As List(Of StrutturaRiga)
        Get
            Return mElenco
        End Get
        Set(value As List(Of StrutturaRiga))
            mElenco = value
        End Set
    End Property

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mRiga.IdDoc = 0
        mRiga.Riga = 0
        mRiga.TipoRiga = 0
        mRiga.Descri = ClsDatabase.VUOTO
        mRiga.NonRiporta = False
        mRiga.NoInDocRie = False
        mRiga.Articolo = ClsDatabase.VUOTO
        mRiga.UnMis = ClsDatabase.VUOTO
        mRiga.Quantita = 0
        mRiga.QtaAcc1 = 0
        mRiga.QtaAcc2 = 0
        mRiga.QtaAcc3 = 0
        mRiga.ValUnit = 0
        mRiga.Imponibile = 0
        mRiga.CodIVA = ClsDatabase.VUOTO
        mRiga.Totale = 0
        mRiga.Sconto1 = 0
        mRiga.Sconto2 = 0
        mRiga.ScontoFormula = ClsDatabase.VUOTO
        mRiga.ImpSconto = 0
        mRiga.Cntprt = ClsDatabase.VUOTO
        mRiga.TipoDocSca = 0
        mRiga.IdDocSca = 0
        mRiga.RgDocSca = 0
        mRiga.TipoVend = 0
        mRiga.NrColli = 0
        mRiga.UnMisColli = ClsDatabase.VUOTO
        mRiga.PesoLordo = 0
        mRiga.PesoNetto = 0
        mRiga.Cubaggio = 0
        mRiga.InFatturat = False
        mRiga.TipoDoc = 0
        mRiga.DtaDoc = ClsDatabase.VUOTO
        mRiga.TipoCliFor = 0
        mRiga.CliFor = ClsDatabase.VUOTO
        mRiga.QtaAcc4 = 0
        mRiga.IdOrdCli = 0
        mRiga.NrOrdCli = ClsDatabase.VUOTO
        mRiga.PosOrdCli = 0
        mRiga.ChiuOrdCli = False
        mRiga.PercProvv = 0
        mRiga.ProvCapoarea = 0
        mRiga.ScontoAge = 0
        mRiga.CatProvv = ClsDatabase.VUOTO
        mRiga.ScontoRip = 0
        mRiga.Imballo = ClsDatabase.VUOTO
        mRiga.DataConsegna = ClsDatabase.VUOTO
        mRiga.PercProv2 = 0
        mRiga.rif_seriale2 = ClsDatabase.VUOTO
        mRiga.InizPeriodo = ClsDatabase.VUOTO
        mRiga.FinePeriodo = ClsDatabase.VUOTO
        mRiga.EscludiRite = False
        mRiga.TipoRif = 0
        mRiga.IdRif = 0
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal id&, ByVal riga%, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 54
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
        campi(40) = "PercProvv"
        campi(41) = "ProvCapoarea"
        campi(42) = "ScontoAge"
        campi(43) = "CatProvv"
        campi(44) = "ScontoRip"
        campi(45) = "Imballo"
        campi(46) = "DataConsegna"
        campi(47) = "PercProv2"
        campi(48) = "rif_seriale2"
        campi(49) = "InizPeriodo"
        campi(50) = "FinePeriodo"
        campi(51) = "EscludiRite"
        campi(52) = "TipoRif"
        campi(53) = "IdRif"
        With mRiga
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
            valori(40).v_s = ClsScriviCampi.Scrivi_Double(.PercProvv)
            valori(41).v_s = ClsScriviCampi.Scrivi_Double(.ProvCapoarea)
            valori(42).v_s = ClsScriviCampi.Scrivi_Double(.ScontoAge)
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.CatProvv)
            valori(44).v_s = ClsScriviCampi.Scrivi_Double(.ScontoRip)
            valori(45).v_s = ClsScriviCampi.Scrivi_Text(.Imballo)
            valori(46).v_s = ClsScriviCampi.Scrivi_Date(.DataConsegna)
            valori(47).v_s = ClsScriviCampi.Scrivi_Double(.PercProv2)
            valori(48).v_s = ClsScriviCampi.Scrivi_Text(.rif_seriale2)
            valori(49).v_s = ClsScriviCampi.Scrivi_Date(.InizPeriodo)
            valori(50).v_s = ClsScriviCampi.Scrivi_Date(.FinePeriodo)
            valori(51).v_b = .EscludiRite : valori(51).quale = ClsDatabase.v_boolean
            valori(52).v_i = .TipoRif : valori(52).quale = ClsDatabase.v_integer
            valori(53).v_l = .IdRif : valori(53).quale = ClsDatabase.v_long
        End With


        qs = ClsDatabase.Genera_Querystring(ClsDatabase.DOCRIGHE, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

End Class
