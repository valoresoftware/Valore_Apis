Imports System.Data

Imports System.Drawing

Public Class Cls_Documenti

    Public Shared DTIPORIGA01$ = "Nota"
    Public Shared DTIPORIGA02$ = "Canoni"
    Public Shared DTIPORIGA03$ = "Rigo Libero"
    Public Shared DTIPORIGA04$ = "Merce"
    Public Shared DTIPORIGA05$ = "Servizio"
    Public Shared DTIPORIGA06$ = "Tipologia"
    Public Shared DTIPORIGA07$ = "Merce" 'sarebbe subtotale
    Public Shared DTIPORIGA08$ = "Omaggi"
    Public Shared DTIPORIGA09$ = "Nota Libera" 'nota passata nell'xml fattura a qta e valore zero
    Public Const VTIPORIGA01& = 3538944
    Public Const VTIPORIGA02& = 3538943
    Public Const VTIPORIGA03& = 3538946
    Public Const VTIPORIGA04& = 3538947
    Public Const VTIPORIGA05& = 3538942
    Public Const VTIPORIGA06& = 3538945
    Public Const VTIPORIGA07& = 3538948
    Public Const VTIPORIGA08& = 3538949
    Public Const VTIPORIGA09& = 3538950
    Public Structure StrutturaTesta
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
        Dim CondPagDesc As String
        Dim CauMovDesc As String
        Dim Agente2 As String
        Dim Intesta As Boolean
        Dim Causale As String
        Dim Nota As String
        Dim Pubblicare As Boolean
        Dim DataInvio As String
        Dim CausaleRitenuta As String
        Dim Art73 As Boolean
        Dim Split_Payment As Boolean
        Dim Garanzia As Boolean
        Dim Acconto As Boolean
        Dim IdStornoAcc As Long
        Dim SaldoAcc As Boolean
        Dim tecnico As String
        Dim DI1Numero As String
        Dim DI1Data As String
        Dim DI1Prot As String
        Dim DI2Numero As String
        Dim DI2Data As String
        Dim DI2Prot As String
        Dim ModPagamento As String
        Dim scontoformula As String
        Dim soloIva As Boolean
    End Structure

    Private mTesta As StrutturaTesta

    Public Property Testa As StrutturaTesta
        Get
            Return mTesta
        End Get
        Set(value As StrutturaTesta)
            mTesta = value
        End Set
    End Property

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.TipoDoc = 0
        mTesta.NrDoc = ClsDatabase.VUOTO
        mTesta.DtaDoc = ClsDatabase.VUOTO
        mTesta.TipoCliFor = 0
        mTesta.CliFor = ClsDatabase.VUOTO
        mTesta.Lingua = ClsDatabase.VUOTO
        mTesta.NsRif = ClsDatabase.VUOTO
        mTesta.VsRif = ClsDatabase.VUOTO
        mTesta.CondPag = ClsDatabase.VUOTO
        mTesta.RateDa = ClsDatabase.VUOTO
        mTesta.Listino = ClsDatabase.VUOTO
        mTesta.DtaReg = ClsDatabase.VUOTO
        mTesta.BancaCli = ClsDatabase.VUOTO
        mTesta.BancaDitta = ClsDatabase.VUOTO
        mTesta.SedeDoc = ClsDatabase.VUOTO
        mTesta.NettoIVA = False
        mTesta.GiaRiep = False
        mTesta.SegueFtt = False
        mTesta.GiaStampa = False
        mTesta.ModConRiep = ClsDatabase.VUOTO
        mTesta.RegDocRiep = ClsDatabase.VUOTO
        mTesta.Divisa = ClsDatabase.VUOTO
        mTesta.DtaFixing = ClsDatabase.VUOTO
        mTesta.Area = ClsDatabase.VUOTO
        mTesta.Agente = ClsDatabase.VUOTO
        mTesta.CalcProvv = 0
        mTesta.Maturaz = 0
        mTesta.PrcMatADF = 0
        mTesta.CapoArea = ClsDatabase.VUOTO
        mTesta.ModCon = ClsDatabase.VUOTO
        mTesta.RegIVA = ClsDatabase.VUOTO
        mTesta.VlrzBolla = False
        mTesta.GiaCont = False
        mTesta.GiaProvv = False
        mTesta.GiaMov = False
        mTesta.GiaEmessa = False
        mTesta.IdDoc = 0
        mTesta.CauMov = ClsDatabase.VUOTO
        mTesta.Bollett = ClsDatabase.VUOTO
        mTesta.DepoFase1 = ClsDatabase.VUOTO
        mTesta.SpecFase1 = ClsDatabase.VUOTO
        mTesta.DepoFase2 = ClsDatabase.VUOTO
        mTesta.SpecFase2 = ClsDatabase.VUOTO
        mTesta.NrXABBolla = ClsDatabase.VUOTO
        mTesta.IDPartita = 0
        mTesta.IdPNota = 0
        mTesta.IDIntrstat = 0
        mTesta.NaturaTran = 0
        mTesta.Regime = 0
        mTesta.Trasporto = 0
        mTesta.StatoDest = ClsDatabase.VUOTO
        mTesta.Operazione = 0
        mTesta.IntraAutom = False
        mTesta.InFatturat = False
        mTesta.EUnDDT = False
        mTesta.Commessa = ClsDatabase.VUOTO
        mTesta.GiaCoAn = False
        mTesta.Centro = ClsDatabase.VUOTO
        mTesta.Tipologia = 0
        mTesta.PercRit1 = 0
        mTesta.PercRit2 = 0
        mTesta.ConRitenuta = False
        mTesta.CondPagDesc = ClsDatabase.VUOTO
        mTesta.CauMovDesc = ClsDatabase.VUOTO
        mTesta.Agente2 = ClsDatabase.VUOTO
        mTesta.Intesta = False
        mTesta.Causale = ClsDatabase.VUOTO
        mTesta.Nota = ClsDatabase.VUOTO
        mTesta.Pubblicare = False
        mTesta.DataInvio = ClsDatabase.VUOTO
        mTesta.CausaleRitenuta = ClsDatabase.VUOTO
        mTesta.Art73 = False
        mTesta.Split_Payment = False
        mTesta.Garanzia = False
        mTesta.Acconto = False
        mTesta.IdStornoAcc = 0
        mTesta.SaldoAcc = False
        mTesta.tecnico = ClsDatabase.VUOTO
        mTesta.DI1Numero = ClsDatabase.VUOTO
        mTesta.DI1Data = ClsDatabase.VUOTO
        mTesta.DI1Prot = ClsDatabase.VUOTO
        mTesta.DI2Numero = ClsDatabase.VUOTO
        mTesta.DI2Data = ClsDatabase.VUOTO
        mTesta.DI2Prot = ClsDatabase.VUOTO
        mTesta.ModPagamento = ClsDatabase.VUOTO
        mTesta.scontoformula = ClsDatabase.VUOTO
        mTesta.soloIva = False
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal id&, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 87
        numero_campo_id = 36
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
        campi(36) = "IdDoc"
        campi(37) = "CauMov"
        campi(38) = "Bollett"
        campi(39) = "DepoFase1"
        campi(40) = "SpecFase1"
        campi(41) = "DepoFase2"
        campi(42) = "SpecFase2"
        campi(43) = "NrXABBolla"
        campi(44) = "IDPartita"
        campi(45) = "IdPNota"
        campi(46) = "IDIntrstat"
        campi(47) = "NaturaTran"
        campi(48) = "Regime"
        campi(49) = "Trasporto"
        campi(50) = "StatoDest"
        campi(51) = "Operazione"
        campi(52) = "IntraAutom"
        campi(53) = "InFatturat"
        campi(54) = "EUnDDT"
        campi(55) = "Commessa"
        campi(56) = "GiaCoAn"
        campi(57) = "Centro"
        campi(58) = "Tipologia"
        campi(59) = "PercRit1"
        campi(60) = "PercRit2"
        campi(61) = "ConRitenuta"
        campi(62) = "CondPagDesc"
        campi(63) = "CauMovDesc"
        campi(64) = "Agente2"
        campi(65) = "Intesta"
        campi(66) = "Causale"
        campi(67) = "Nota"
        campi(68) = "Pubblicare"
        campi(69) = "DataInvio"
        campi(70) = "CausaleRitenuta"
        campi(71) = "Art73"
        campi(72) = "Split_Payment"
        campi(73) = "Garanzia"
        campi(74) = "Acconto"
        campi(75) = "IdStornoAcc"
        campi(76) = "SaldoAcc"
        campi(77) = "tecnico"
        campi(78) = "DI1Numero"
        campi(79) = "DI1Data"
        campi(80) = "DI1Prot"
        campi(81) = "DI2Numero"
        campi(82) = "DI2Data"
        campi(83) = "DI2Prot"
        campi(84) = "ModPaga"
        campi(85) = "scontoformula"
        campi(86) = "soloIva"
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
            valori(36).v_l = id : valori(36).quale = ClsDatabase.v_long
            valori(37).v_s = ClsScriviCampi.Scrivi_Text(.CauMov)
            valori(38).v_s = ClsScriviCampi.Scrivi_Text(.Bollett)
            valori(39).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase1)
            valori(40).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase1)
            valori(41).v_s = ClsScriviCampi.Scrivi_Text(.DepoFase2)
            valori(42).v_s = ClsScriviCampi.Scrivi_Text(.SpecFase2)
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.NrXABBolla)
            valori(44).v_l = .IDPartita : valori(44).quale = ClsDatabase.v_long
            valori(45).v_l = .IdPNota : valori(45).quale = ClsDatabase.v_long
            valori(46).v_l = .IDIntrstat : valori(46).quale = ClsDatabase.v_long
            valori(47).v_l = .NaturaTran : valori(47).quale = ClsDatabase.v_long
            valori(48).v_l = .Regime : valori(48).quale = ClsDatabase.v_long
            valori(49).v_l = .Trasporto : valori(49).quale = ClsDatabase.v_long
            valori(50).v_s = ClsScriviCampi.Scrivi_Text(.StatoDest)
            valori(51).v_l = .Operazione : valori(51).quale = ClsDatabase.v_long
            valori(52).v_b = .IntraAutom : valori(52).quale = ClsDatabase.v_boolean
            valori(53).v_b = .InFatturat : valori(53).quale = ClsDatabase.v_boolean
            valori(54).v_b = .EUnDDT : valori(54).quale = ClsDatabase.v_boolean
            valori(55).v_s = ClsScriviCampi.Scrivi_Text(.Commessa)
            valori(56).v_b = .GiaCoAn : valori(56).quale = ClsDatabase.v_boolean
            valori(57).v_s = ClsScriviCampi.Scrivi_Text(.Centro)
            valori(58).v_l = .Tipologia : valori(58).quale = ClsDatabase.v_long
            valori(59).v_s = ClsScriviCampi.Scrivi_Double(.PercRit1)
            valori(60).v_s = ClsScriviCampi.Scrivi_Double(.PercRit2)
            valori(61).v_b = .ConRitenuta : valori(61).quale = ClsDatabase.v_boolean
            valori(62).v_s = ClsScriviCampi.Scrivi_Text(.CondPagDesc)
            valori(63).v_s = ClsScriviCampi.Scrivi_Text(.CauMovDesc)
            valori(64).v_s = ClsScriviCampi.Scrivi_Text(.Agente2)
            valori(65).v_b = .Intesta : valori(65).quale = ClsDatabase.v_boolean
            valori(66).v_s = ClsScriviCampi.Scrivi_Text(.Causale)
            valori(67).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
            valori(68).v_b = .Pubblicare : valori(68).quale = ClsDatabase.v_boolean
            valori(69).v_s = ClsScriviCampi.Scrivi_Date(.DataInvio)
            valori(70).v_s = ClsScriviCampi.Scrivi_Text(.CausaleRitenuta)
            valori(71).v_b = .Art73 : valori(71).quale = ClsDatabase.v_boolean
            valori(72).v_b = .Split_Payment : valori(72).quale = ClsDatabase.v_boolean
            valori(73).v_b = .Garanzia : valori(73).quale = ClsDatabase.v_boolean
            valori(74).v_b = .Acconto : valori(74).quale = ClsDatabase.v_boolean
            valori(75).v_l = .IdStornoAcc : valori(75).quale = ClsDatabase.v_long
            valori(76).v_b = .SaldoAcc : valori(76).quale = ClsDatabase.v_boolean
            valori(77).v_s = ClsScriviCampi.Scrivi_Text(.tecnico)
            valori(78).v_s = ClsScriviCampi.Scrivi_Text(.DI1Numero)
            valori(79).v_s = ClsScriviCampi.Scrivi_Date(.DI1Data)
            valori(80).v_s = ClsScriviCampi.Scrivi_Text(.DI1Prot)
            valori(81).v_s = ClsScriviCampi.Scrivi_Text(.DI2Numero)
            valori(82).v_s = ClsScriviCampi.Scrivi_Date(.DI2Data)
            valori(83).v_s = ClsScriviCampi.Scrivi_Text(.DI2Prot)
            valori(84).v_s = ClsScriviCampi.Scrivi_Text(.ModPagamento)
            valori(85).v_s = ClsScriviCampi.Scrivi_Text(.scontoformula)
            valori(86).v_b = .soloIva : valori(86).quale = ClsDatabase.v_boolean
        End With

        qs = ClsDatabase.Genera_Querystring(ClsDatabase.DOCTESTA, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, -1)

    End Sub

    Public Function Associa_Documento(ByVal azienda$, ByVal iddoc&, ByVal data64$) As Boolean

        Dim qs As String
        Dim nomefile As String
        Dim riga As Integer = 1
        data64 = data64.Replace("data:application/pdf;base64,", "")
        nomefile = "foto_ddt.pdf"
        Dim myDB As New ClsDatabase(azienda, True)
        Dim dimensione As Long = 0
        Try
            Dim mc As System.Text.RegularExpressions.MatchCollection
            mc = System.Text.RegularExpressions.Regex.Matches(data64, "=")
            dimensione = CType(Math.Truncate((3 * (data64.Length / 4)) - (mc.Count)), Long)
        Catch
        End Try


        qs = "INSERT INTO DocFiles (iddoc,riga,nomefile,data64,data,descrizione,dimensione) "
        qs &= " VALUES("
        qs &= iddoc.ToString & ","
        qs &= riga.ToString & ","
        qs &= "'" & ClsScriviCampi.Scrivi_Text(nomefile) & "',"
        qs &= "'" & ClsScriviCampi.Scrivi_Text(data64) & "',"
        qs &= Cls_GF.Scrivi_Data_Query(myDB, Cls_GF.Data_Stringa(Date.Now.Date)) & ","
        qs &= "'DDT',"
        qs &= dimensione.ToString
        qs &= ")"
        myDB.Scrivi_Query(qs)

        Return myDB.Finalizza_e_Chiudi_Connessione


    End Function

    Public Shared Function Ritorna_TipoRiga_Descrizione(ByVal parametro%) As String
        Dim ritorno As String
        ritorno = ""
        Select Case parametro
            Case VTIPORIGA01 : ritorno = DTIPORIGA01
            Case VTIPORIGA02 : ritorno = DTIPORIGA02
            Case VTIPORIGA03 : ritorno = DTIPORIGA03
            Case VTIPORIGA04 : ritorno = DTIPORIGA04
            Case VTIPORIGA05 : ritorno = DTIPORIGA05
            Case VTIPORIGA06 : ritorno = DTIPORIGA06
            Case VTIPORIGA07 : ritorno = DTIPORIGA07
            Case VTIPORIGA08 : ritorno = DTIPORIGA08
            Case VTIPORIGA09 : ritorno = DTIPORIGA09
        End Select
        Return ritorno
    End Function
End Class
