Imports System.Data

Public Class Cls_Clienti_Fornitori

    ' COSTANTE DI DEFINIZIONE CLIENTE e o FORNITORE
    Public Const CONST_CLIENTE = 3211264
    Public Const CONST_FORNITO = 3211265
    Public Const CONST_CONTATT = 3211266

    Public Const d_CONST_CLIENTE = "Cliente"
    Public Const d_CONST_FORNITO = "Fornitore"
    Public Const d_CONST_CONTATT = "Contatto"

    Public Structure StrutturaAnagrafica
        Dim TipoCliFor As Long
        Dim CliFor As String
        Dim RagSoc As String
        Dim PartIVA As String
        Dim CodFisc As String
        Dim Indirizzo As String
        Dim Cap As String
        Dim Citta As String
        Dim Provincia As String
        Dim Stato As String
        Dim Telefono1 As String
        Dim Telefono2 As String
        Dim Telex As String
        Dim Fax As String
        Dim Internet As String
        Dim ISOStato As String
        Dim CodiceSIA As String
        Dim PersFisica As Boolean
        Dim SoggCEE As Boolean
        Dim Listino As String
        Dim BancaApp As String
        Dim CondPag As String
        Dim CC As String
        Dim CIN As String
        Dim Divisa As String
        Dim SedeDoc As String
        Dim SedeMerce As String
        Dim Disattivo As Boolean
        Dim Nota As String
        Dim Orario As String
        Dim BancaAzz As String
        Dim Sconto1 As Double
        Dim Sconto2 As Double
        Dim ScontoFormula As String
        Dim CodExt As String
        Dim Pvendita As Boolean
        Dim PFattura As Boolean
        Dim Psede As Boolean
        Dim Canale As String
        Dim Catena As String
        Dim Gruppo As String
        Dim Sgruppo As String
        Dim Descri As String
        Dim DisPerche As String
        Dim Eanchecf As Boolean
        Dim Codicecf As String
        Dim CodFattura As String
        Dim OldCode As String
        Dim NewCode As String
        Dim Indestesa As String
        Dim RadiceCnt As String
        Dim ConRitenuta As Boolean
        Dim Ritenuta1 As Double
        Dim Ritenuta2 As Double
        Dim DataNascita As String
        Dim ScontoFormula2 As String
        Dim ScontoFormula3 As String
        Dim ScontoDescrizione1 As String
        Dim ScontoDescrizione2 As String
        Dim ScontoDescrizione3 As String
        Dim ContattoSede As String
        Dim ContattoFunzione As String
        Dim ContattoServizio As String
        Dim ContattoPersona As String
        Dim ContattoRuolo As String
        Dim ContattoTramite As String
        Dim ContattoArgomento As String
        Dim ContattoNota As String
        Dim ContattoData As String
        Dim ContattoUtente As String
        Dim ScontoFormula4 As String
        Dim ScontoFormula5 As String
        Dim ScontoDescrizione4 As String
        Dim ScontoDescrizione5 As String
        Dim PrivacyII As Boolean
        Dim PrivacyDII As String
        Dim PrivacyRI As Boolean
        Dim PrivacyDRI As String
        Dim IBAN As String
        Dim Indirizzi1 As String
        Dim Indirizzi2 As String
        Dim Indirizzi3 As String
        Dim Indirizzi4 As String
        Dim Indirizzi5 As String
        Dim Indirizzi6 As String
        Dim IndirizziOPZ As Boolean
        Dim Escludi As Boolean
        Dim Email As String
        Dim Legale As Boolean
        Dim ListinoP As String
        Dim Autorizzo As Boolean
        Dim MailFattura As String
        Dim MailOrdine As String
        Dim CodiceRID As String
        Dim Riepilogativo As Boolean
        Dim Beni As Boolean
        Dim Servizi As Boolean
        Dim Estero As Boolean
        Dim Notacontatto As String
        Dim LegaleRappresentante As String
        Dim MailPec As String
        Dim InviaConPec As Boolean
        Dim Infragruppo As Boolean
        Dim Fidato As Boolean
        Dim codRitenuta As String
        Dim stabile As Boolean
        Dim sede_stabile As String
        Dim rappresentante_fiscale_ita As Boolean
        Dim titolo As String
        Dim codeori As String
        Dim rf_idpaese As String
        Dim rf_idfiscale As String
        Dim rf_ragsoc As String
        Dim rf_cognome As String
        Dim rf_nome As String
        Dim MdContPers As String 'modello contabile personalizzato per registrazioni
        Dim PecGenerica As String
    End Structure
    Private mAnagrafica As StrutturaAnagrafica

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public Property Anagrafica As StrutturaAnagrafica
        Get
            Return mAnagrafica
        End Get
        Set(value As StrutturaAnagrafica)
            mAnagrafica = value
        End Set
    End Property

    Public Shared Function Ritorna_RagioneSociale(ByVal myDB As ClsDatabase, ByVal tipoclifor As Long, ByVal codice_clifor$, ByVal data_rife$) As String
        Dim storico As String = ""
        If Not Cls_GF.Vuoto(data_rife) Then
            Dim myStorico As New Cls_CliFor_Storico
            storico = myStorico.Ritorna_Ragione_Sociale(myDB, tipoclifor, codice_clifor, data_rife)
        End If
        If Not Cls_GF.Vuoto(storico) Then Return storico

        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT ragsoc FROM " & ClsDatabase.CFANAGRA
        qs &= " WHERE tipoclifor=" & tipoclifor.ToString
        qs &= " AND clifor='" & ClsScriviCampi.Scrivi_Text(codice_clifor) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("ragsoc"))
        Else
            Return String.Empty
        End If




    End Function

    Public Shared Function Ritorna_CondPag(ByVal myDB As ClsDatabase, ByVal tipoclifor As Long, ByVal codice_clifor$) As String

        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT condpag FROM " & ClsDatabase.CFANAGRA
        qs &= " WHERE tipoclifor=" & tipoclifor.ToString
        qs &= " AND clifor='" & ClsScriviCampi.Scrivi_Text(codice_clifor) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("condpag"))
        Else
            Return String.Empty
        End If




    End Function

    Public Shared Function Ritorna_Descrizione(ByVal valore&) As String
        Select Case valore
            Case CONST_CLIENTE : Return d_CONST_CLIENTE
            Case CONST_FORNITO : Return d_CONST_FORNITO
            Case CONST_CONTATT : Return d_CONST_CONTATT
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Leggi_Nuovo_Id_Codice(ByVal myDB As ClsDatabase, ByVal qs$) As Integer
        Dim dt As DataTable
        Dim num As Integer
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            num = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("CLIFOR"))
        Else
            num = 0
        End If
        num += 1
        Return num
    End Function
    Public Shared Function Ritorna_Nuovo_Codice(ByRef myDB As ClsDatabase, ByVal tipoclifor&) As String
        Dim qs As String
        Dim num As Integer
        Dim ret As String
        qs = "SELECT MAX(clifor) AS CLIFOR FROM " & ClsDatabase.CFANAGRA & " WHERE tipoclifor=" & tipoclifor.ToString & " and clifor<>'99999' AND clifor<'H' AND len(clifor)>=5;"
        num = Leggi_Nuovo_Id_Codice(myDB, qs)

        Dim fixed_car As Integer = 5
        If num.ToString.Length > fixed_car Then fixed_car = num.ToString.Length
        ret = Cls_GF.Metti_Zeri(num.ToString, fixed_car)
        Return ret
    End Function

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal tipoclifor&, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 117
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "TipoCliFor"
        campi(1) = "CliFor"
        campi(2) = "RagSoc"
        campi(3) = "PartIVA"
        campi(4) = "CodFisc"
        campi(5) = "Indirizzo"
        campi(6) = "Cap"
        campi(7) = "Citta"
        campi(8) = "Provincia"
        campi(9) = "Stato"
        campi(10) = "Telefono1"
        campi(11) = "Telefono2"
        campi(12) = "Telex"
        campi(13) = "Fax"
        campi(14) = "Internet"
        campi(15) = "ISOStato"
        campi(16) = "CodiceSIA"
        campi(17) = "PersFisica"
        campi(18) = "SoggCEE"
        campi(19) = "Listino"
        campi(20) = "BancaApp"
        campi(21) = "CondPag"
        campi(22) = "CC"
        campi(23) = "CIN"
        campi(24) = "Divisa"
        campi(25) = "SedeDoc"
        campi(26) = "SedeMerce"
        campi(27) = "Disattivo"
        campi(28) = "Nota"
        campi(29) = "Orario"
        campi(30) = "BancaAzz"
        campi(31) = "Sconto1"
        campi(32) = "Sconto2"
        campi(33) = "ScontoFormula"
        campi(34) = "CodExt"
        campi(35) = "Pvendita"
        campi(36) = "PFattura"
        campi(37) = "Psede"
        campi(38) = "Canale"
        campi(39) = "Catena"
        campi(40) = "Gruppo"
        campi(41) = "Sgruppo"
        campi(42) = "Descri"
        campi(43) = "DisPerche"
        campi(44) = "Eanchecf"
        campi(45) = "Codicecf"
        campi(46) = "CodFattura"
        campi(47) = "OldCode"
        campi(48) = "NewCode"
        campi(49) = "Indestesa"
        campi(50) = "RadiceCnt"
        campi(51) = "ConRitenuta"
        campi(52) = "Ritenuta1"
        campi(53) = "Ritenuta2"
        campi(54) = "DataNascita"
        campi(55) = "ScontoFormula2"
        campi(56) = "ScontoFormula3"
        campi(57) = "ScontoDescrizione1"
        campi(58) = "ScontoDescrizione2"
        campi(59) = "ScontoDescrizione3"
        campi(60) = "ContattoSede"
        campi(61) = "ContattoFunzione"
        campi(62) = "ContattoServizio"
        campi(63) = "ContattoPersona"
        campi(64) = "ContattoRuolo"
        campi(65) = "ContattoTramite"
        campi(66) = "ContattoArgomento"
        campi(67) = "ContattoNota"
        campi(68) = "ContattoData"
        campi(69) = "ContattoUtente"
        campi(70) = "ScontoFormula4"
        campi(71) = "ScontoFormula5"
        campi(72) = "ScontoDescrizione4"
        campi(73) = "ScontoDescrizione5"
        campi(74) = "PrivacyII"
        campi(75) = "PrivacyDII"
        campi(76) = "PrivacyRI"
        campi(77) = "PrivacyDRI"
        campi(78) = "IBAN"
        campi(79) = "Indirizzi1"
        campi(80) = "Indirizzi2"
        campi(81) = "Indirizzi3"
        campi(82) = "Indirizzi4"
        campi(83) = "Indirizzi5"
        campi(84) = "Indirizzi6"
        campi(85) = "IndirizziOPZ"
        campi(86) = "Escludi"
        campi(87) = "Email"
        campi(88) = "Legale"
        campi(89) = "ListinoP"
        campi(90) = "Autorizzo"
        campi(91) = "MailFattura"
        campi(92) = "MailOrdine"
        campi(93) = "CodiceRID"
        campi(94) = "Riepilogativo"
        campi(95) = "Beni"
        campi(96) = "Servizi"
        campi(97) = "Estero"
        campi(98) = "Notacontatto"
        campi(99) = "LegaleRappresentante"
        campi(100) = "MailPec"
        campi(101) = "InviaConPec"
        campi(102) = "Infragruppo"
        campi(103) = "Fidato"
        campi(104) = "codRitenuta"
        campi(105) = "stabile"
        campi(106) = "sede_stabile"
        campi(107) = "rappresentante_fiscale_ita"
        campi(108) = "titolo"
        campi(109) = "codeori"
        campi(110) = "rapfisc_idpaese"
        campi(111) = "rapfisc_idfiscale"
        campi(112) = "rapfisc_ragsoc"
        campi(113) = "rapfisc_cognome"
        campi(114) = "rapfisc_nome"
        campi(115) = "mdcontpers"
        campi(116) = "PecGenerica"
        With mAnagrafica
            valori(0).v_l = tipoclifor : valori(0).quale = ClsDatabase.v_long
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(codice)
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.RagSoc)
            valori(3).v_s = ClsScriviCampi.Scrivi_Text(.PartIVA)
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(.CodFisc)
            valori(5).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzo)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.Cap)
            valori(7).v_s = ClsScriviCampi.Scrivi_Text(.Citta)
            valori(8).v_s = ClsScriviCampi.Scrivi_Text(.Provincia)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.Stato)
            valori(10).v_s = ClsScriviCampi.Scrivi_Text(.Telefono1)
            valori(11).v_s = ClsScriviCampi.Scrivi_Text(.Telefono2)
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.Telex)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.Fax)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.Internet)
            valori(15).v_s = ClsScriviCampi.Scrivi_Text(.ISOStato)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.CodiceSIA)
            valori(17).v_b = .PersFisica : valori(17).quale = ClsDatabase.v_boolean
            valori(18).v_b = .SoggCEE : valori(18).quale = ClsDatabase.v_boolean
            valori(19).v_s = ClsScriviCampi.Scrivi_Text(.Listino)
            valori(20).v_s = ClsScriviCampi.Scrivi_Text(.BancaApp)
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.CondPag)
            valori(22).v_s = ClsScriviCampi.Scrivi_Text(.CC)
            valori(23).v_s = ClsScriviCampi.Scrivi_Text(.CIN)
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.Divisa)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.SedeDoc)
            valori(26).v_s = ClsScriviCampi.Scrivi_Text(.SedeMerce)
            valori(27).v_b = .Disattivo : valori(27).quale = ClsDatabase.v_boolean
            valori(28).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
            valori(29).v_s = ClsScriviCampi.Scrivi_Text(.Orario)
            valori(30).v_s = ClsScriviCampi.Scrivi_Text(.BancaAzz)
            valori(31).v_s = ClsScriviCampi.Scrivi_Double(.Sconto1)
            valori(32).v_s = ClsScriviCampi.Scrivi_Double(.Sconto2)
            valori(33).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula)
            valori(34).v_s = ClsScriviCampi.Scrivi_Text(.CodExt)
            valori(35).v_b = .Pvendita : valori(35).quale = ClsDatabase.v_boolean
            valori(36).v_b = .PFattura : valori(36).quale = ClsDatabase.v_boolean
            valori(37).v_b = .Psede : valori(37).quale = ClsDatabase.v_boolean
            valori(38).v_s = ClsScriviCampi.Scrivi_Text(.Canale)
            valori(39).v_s = ClsScriviCampi.Scrivi_Text(.Catena)
            valori(40).v_s = ClsScriviCampi.Scrivi_Text(.Gruppo)
            valori(41).v_s = ClsScriviCampi.Scrivi_Text(.Sgruppo)
            valori(42).v_s = ClsScriviCampi.Scrivi_Text(.Descri)
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.DisPerche)
            valori(44).v_b = .Eanchecf : valori(44).quale = ClsDatabase.v_boolean
            valori(45).v_s = ClsScriviCampi.Scrivi_Text(.Codicecf)
            valori(46).v_s = ClsScriviCampi.Scrivi_Text(.CodFattura)
            valori(47).v_s = ClsScriviCampi.Scrivi_Text(.OldCode)
            valori(48).v_s = ClsScriviCampi.Scrivi_Text(.NewCode)
            valori(49).v_s = ClsScriviCampi.Scrivi_Text(.Indestesa)
            valori(50).v_s = ClsScriviCampi.Scrivi_Text(.RadiceCnt)
            valori(51).v_b = .ConRitenuta : valori(51).quale = ClsDatabase.v_boolean
            valori(52).v_s = ClsScriviCampi.Scrivi_Double(.Ritenuta1)
            valori(53).v_s = ClsScriviCampi.Scrivi_Double(.Ritenuta2)
            valori(54).v_s = ClsScriviCampi.Scrivi_Date(.DataNascita)
            valori(55).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula2)
            valori(56).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula3)
            valori(57).v_s = ClsScriviCampi.Scrivi_Text(.ScontoDescrizione1)
            valori(58).v_s = ClsScriviCampi.Scrivi_Text(.ScontoDescrizione2)
            valori(59).v_s = ClsScriviCampi.Scrivi_Text(.ScontoDescrizione3)
            valori(60).v_s = ClsScriviCampi.Scrivi_Text(.ContattoSede)
            valori(61).v_s = ClsScriviCampi.Scrivi_Text(.ContattoFunzione)
            valori(62).v_s = ClsScriviCampi.Scrivi_Text(.ContattoServizio)
            valori(63).v_s = ClsScriviCampi.Scrivi_Text(.ContattoPersona)
            valori(64).v_s = ClsScriviCampi.Scrivi_Text(.ContattoRuolo)
            valori(65).v_s = ClsScriviCampi.Scrivi_Text(.ContattoTramite)
            valori(66).v_s = ClsScriviCampi.Scrivi_Text(.ContattoArgomento)
            valori(67).v_s = ClsScriviCampi.Scrivi_Text(.ContattoNota)
            valori(68).v_s = ClsScriviCampi.Scrivi_Date(.ContattoData)
            valori(69).v_s = ClsScriviCampi.Scrivi_Text(.ContattoUtente)
            valori(70).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula4)
            valori(71).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula5)
            valori(72).v_s = ClsScriviCampi.Scrivi_Text(.ScontoDescrizione4)
            valori(73).v_s = ClsScriviCampi.Scrivi_Text(.ScontoDescrizione5)
            valori(74).v_b = .PrivacyII : valori(74).quale = ClsDatabase.v_boolean
            valori(75).v_s = ClsScriviCampi.Scrivi_Date(.PrivacyDII)
            valori(76).v_b = .PrivacyRI : valori(76).quale = ClsDatabase.v_boolean
            valori(77).v_s = ClsScriviCampi.Scrivi_Date(.PrivacyDRI)
            valori(78).v_s = ClsScriviCampi.Scrivi_Text(.IBAN)
            valori(79).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi1)
            valori(80).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi2)
            valori(81).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi3)
            valori(82).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi4)
            valori(83).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi5)
            valori(84).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzi6)
            valori(85).v_b = .IndirizziOPZ : valori(85).quale = ClsDatabase.v_boolean
            valori(86).v_b = .Escludi : valori(86).quale = ClsDatabase.v_boolean
            valori(87).v_s = ClsScriviCampi.Scrivi_Text(.Email)
            valori(88).v_b = .Legale : valori(88).quale = ClsDatabase.v_boolean
            valori(89).v_s = ClsScriviCampi.Scrivi_Text(.ListinoP)
            valori(90).v_b = .Autorizzo : valori(90).quale = ClsDatabase.v_boolean
            valori(91).v_s = ClsScriviCampi.Scrivi_Text(.MailFattura)
            valori(92).v_s = ClsScriviCampi.Scrivi_Text(.MailOrdine)
            valori(93).v_s = ClsScriviCampi.Scrivi_Text(.CodiceRID)
            valori(94).v_b = .Riepilogativo : valori(94).quale = ClsDatabase.v_boolean
            valori(95).v_b = .Beni : valori(95).quale = ClsDatabase.v_boolean
            valori(96).v_b = .Servizi : valori(96).quale = ClsDatabase.v_boolean
            valori(97).v_b = .Estero : valori(97).quale = ClsDatabase.v_boolean
            valori(98).v_s = ClsScriviCampi.Scrivi_Text(.Notacontatto)
            valori(99).v_s = ClsScriviCampi.Scrivi_Text(.LegaleRappresentante)
            valori(100).v_s = ClsScriviCampi.Scrivi_Text(.MailPec)
            valori(101).v_b = .InviaConPec : valori(101).quale = ClsDatabase.v_boolean
            valori(102).v_b = .Infragruppo : valori(102).quale = ClsDatabase.v_boolean
            valori(103).v_b = .Fidato : valori(103).quale = ClsDatabase.v_boolean
            valori(104).v_s = ClsScriviCampi.Scrivi_Text(.codRitenuta)
            valori(105).v_b = .stabile : valori(105).quale = ClsDatabase.v_boolean
            valori(106).v_s = ClsScriviCampi.Scrivi_Text(.sede_stabile)
            valori(107).v_b = .rappresentante_fiscale_ita : valori(107).quale = ClsDatabase.v_boolean
            valori(108).v_s = ClsScriviCampi.Scrivi_Text(.titolo)
            valori(109).v_s = ClsScriviCampi.Scrivi_Text(.codeori)
            valori(110).v_s = ClsScriviCampi.Scrivi_Text(.rf_idpaese)
            valori(111).v_s = ClsScriviCampi.Scrivi_Text(.rf_idfiscale)
            valori(112).v_s = ClsScriviCampi.Scrivi_Text(.rf_ragsoc)
            valori(113).v_s = ClsScriviCampi.Scrivi_Text(.rf_cognome)
            valori(114).v_s = ClsScriviCampi.Scrivi_Text(.rf_nome)
            valori(115).v_s = ClsScriviCampi.Scrivi_Text(.MdContPers)
            valori(116).v_s = ClsScriviCampi.Scrivi_Text(.PecGenerica)
        End With


        qs = ClsDatabase.Prepara_Querystring_SQL("CFAnagra", tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mAnagrafica.TipoCliFor = 0
        mAnagrafica.CliFor = ClsDatabase.VUOTO
        mAnagrafica.RagSoc = ClsDatabase.VUOTO
        mAnagrafica.PartIVA = ClsDatabase.VUOTO
        mAnagrafica.CodFisc = ClsDatabase.VUOTO
        mAnagrafica.Indirizzo = ClsDatabase.VUOTO
        mAnagrafica.Cap = ClsDatabase.VUOTO
        mAnagrafica.Citta = ClsDatabase.VUOTO
        mAnagrafica.Provincia = ClsDatabase.VUOTO
        mAnagrafica.Stato = ClsDatabase.VUOTO
        mAnagrafica.Telefono1 = ClsDatabase.VUOTO
        mAnagrafica.Telefono2 = ClsDatabase.VUOTO
        mAnagrafica.Telex = ClsDatabase.VUOTO
        mAnagrafica.Fax = ClsDatabase.VUOTO
        mAnagrafica.Internet = ClsDatabase.VUOTO
        mAnagrafica.ISOStato = ClsDatabase.VUOTO
        mAnagrafica.CodiceSIA = ClsDatabase.VUOTO
        mAnagrafica.PersFisica = False
        mAnagrafica.SoggCEE = False
        mAnagrafica.Listino = ClsDatabase.VUOTO
        mAnagrafica.BancaApp = ClsDatabase.VUOTO
        mAnagrafica.CondPag = ClsDatabase.VUOTO
        mAnagrafica.CC = ClsDatabase.VUOTO
        mAnagrafica.CIN = ClsDatabase.VUOTO
        mAnagrafica.Divisa = ClsDatabase.VUOTO
        mAnagrafica.SedeDoc = ClsDatabase.VUOTO
        mAnagrafica.SedeMerce = ClsDatabase.VUOTO
        mAnagrafica.Disattivo = False
        mAnagrafica.Nota = ClsDatabase.VUOTO
        mAnagrafica.Orario = ClsDatabase.VUOTO
        mAnagrafica.BancaAzz = ClsDatabase.VUOTO
        mAnagrafica.Sconto1 = 0
        mAnagrafica.Sconto2 = 0
        mAnagrafica.ScontoFormula = ClsDatabase.VUOTO
        mAnagrafica.CodExt = ClsDatabase.VUOTO
        mAnagrafica.Pvendita = False
        mAnagrafica.PFattura = False
        mAnagrafica.Psede = False
        mAnagrafica.Canale = ClsDatabase.VUOTO
        mAnagrafica.Catena = ClsDatabase.VUOTO
        mAnagrafica.Gruppo = ClsDatabase.VUOTO
        mAnagrafica.Sgruppo = ClsDatabase.VUOTO
        mAnagrafica.Descri = ClsDatabase.VUOTO
        mAnagrafica.DisPerche = ClsDatabase.VUOTO
        mAnagrafica.Eanchecf = False
        mAnagrafica.Codicecf = ClsDatabase.VUOTO
        mAnagrafica.CodFattura = ClsDatabase.VUOTO
        mAnagrafica.OldCode = ClsDatabase.VUOTO
        mAnagrafica.NewCode = ClsDatabase.VUOTO
        mAnagrafica.Indestesa = ClsDatabase.VUOTO
        mAnagrafica.RadiceCnt = ClsDatabase.VUOTO
        mAnagrafica.ConRitenuta = False
        mAnagrafica.Ritenuta1 = 0
        mAnagrafica.Ritenuta2 = 0
        mAnagrafica.DataNascita = ClsDatabase.VUOTO
        mAnagrafica.ScontoFormula2 = ClsDatabase.VUOTO
        mAnagrafica.ScontoFormula3 = ClsDatabase.VUOTO
        mAnagrafica.ScontoDescrizione1 = ClsDatabase.VUOTO
        mAnagrafica.ScontoDescrizione2 = ClsDatabase.VUOTO
        mAnagrafica.ScontoDescrizione3 = ClsDatabase.VUOTO
        mAnagrafica.ContattoSede = ClsDatabase.VUOTO
        mAnagrafica.ContattoFunzione = ClsDatabase.VUOTO
        mAnagrafica.ContattoServizio = ClsDatabase.VUOTO
        mAnagrafica.ContattoPersona = ClsDatabase.VUOTO
        mAnagrafica.ContattoRuolo = ClsDatabase.VUOTO
        mAnagrafica.ContattoTramite = ClsDatabase.VUOTO
        mAnagrafica.ContattoArgomento = ClsDatabase.VUOTO
        mAnagrafica.ContattoNota = ClsDatabase.VUOTO
        mAnagrafica.ContattoData = ClsDatabase.VUOTO
        mAnagrafica.ContattoUtente = ClsDatabase.VUOTO
        mAnagrafica.ScontoFormula4 = ClsDatabase.VUOTO
        mAnagrafica.ScontoFormula5 = ClsDatabase.VUOTO
        mAnagrafica.ScontoDescrizione4 = ClsDatabase.VUOTO
        mAnagrafica.ScontoDescrizione5 = ClsDatabase.VUOTO
        mAnagrafica.PrivacyII = False
        mAnagrafica.PrivacyDII = ClsDatabase.VUOTO
        mAnagrafica.PrivacyRI = False
        mAnagrafica.PrivacyDRI = ClsDatabase.VUOTO
        mAnagrafica.IBAN = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi1 = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi2 = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi3 = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi4 = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi5 = ClsDatabase.VUOTO
        mAnagrafica.Indirizzi6 = ClsDatabase.VUOTO
        mAnagrafica.IndirizziOPZ = False
        mAnagrafica.Escludi = False
        mAnagrafica.Email = ClsDatabase.VUOTO
        mAnagrafica.Legale = False
        mAnagrafica.ListinoP = ClsDatabase.VUOTO
        mAnagrafica.Autorizzo = False
        mAnagrafica.MailFattura = ClsDatabase.VUOTO
        mAnagrafica.MailOrdine = ClsDatabase.VUOTO
        mAnagrafica.CodiceRID = ClsDatabase.VUOTO
        mAnagrafica.Riepilogativo = False
        mAnagrafica.Beni = False
        mAnagrafica.Servizi = False
        mAnagrafica.Estero = False
        mAnagrafica.Notacontatto = ClsDatabase.VUOTO
        mAnagrafica.LegaleRappresentante = ClsDatabase.VUOTO
        mAnagrafica.MailPec = ClsDatabase.VUOTO
        mAnagrafica.InviaConPec = False
        mAnagrafica.Infragruppo = False
        mAnagrafica.Fidato = False
        mAnagrafica.codRitenuta = ClsDatabase.VUOTO
        mAnagrafica.stabile = False
        mAnagrafica.sede_stabile = ClsDatabase.VUOTO
        mAnagrafica.rappresentante_fiscale_ita = False
        mAnagrafica.titolo = ClsDatabase.VUOTO
        mAnagrafica.codeori = ClsDatabase.VUOTO
        mAnagrafica.rf_idpaese = ClsDatabase.VUOTO
        mAnagrafica.rf_idfiscale = ClsDatabase.VUOTO
        mAnagrafica.rf_ragsoc = ClsDatabase.VUOTO
        mAnagrafica.rf_cognome = ClsDatabase.VUOTO
        mAnagrafica.rf_nome = ClsDatabase.VUOTO
        mAnagrafica.MdContPers = ClsDatabase.VUOTO
        mAnagrafica.PecGenerica = ClsDatabase.VUOTO
    End Sub
End Class
