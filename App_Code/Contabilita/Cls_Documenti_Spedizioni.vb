Imports System.Data

Public Class Cls_Documenti_Spedizioni
    Public Structure Struttura
        Dim IdDoc As Long
        Dim Porto As String
        Dim Imballo As String
        Dim Spedizione As String
        Dim Aspetto As String
        Dim TotNrColli As Integer
        Dim TotPNetto As Double
        Dim TotPLordo As Double
        Dim TotCbaggio As Double
        Dim DtaPartnza As String
        Dim OraPartnza As Integer
        Dim MinPartnza As Integer
        Dim Vettore1 As String
        Dim Vettore2 As String
        Dim Vettore3 As String
        Dim SedeMerce As String
        Dim ModoTrasp As String
        Dim Attenzione As String
        Dim Nome As String
        Dim Indirizzo As String
        Dim cap As String
        Dim citta As String
        Dim provincia As String
        Dim VetRag As String
        Dim VetInd As String
        Dim VetCap As String
        Dim VetCit As String
        Dim VetPro As String
        Dim Altezza As Double
        Dim Larghezza As Double
        Dim Profondita As Double
        Dim Unitamis As String
        Dim UMAltezza As String
        Dim UMLarghezza As String
        Dim UMProfondita As String
        Dim UMTotNrColli As String
        Dim UMTotCbaggio As String
        Dim UMTotPNetto As String
        Dim UMTotPLordo As String
        Dim Committente As String
        Dim Comrag As String
        Dim Comind As String
        Dim Comcap As String
        Dim Comcit As String
        Dim Compro As String
        Dim Compiv As String
        Dim Comcfi As String
        Dim Comtel As String
        Dim Commai As String
        Dim MezzoTrasporto As String
        Dim IncoTerms As String
        Dim VetIsostato As String
        Dim DataPrimaImm As String
        Dim TotalePercorso As String
        Dim container As Boolean
        Dim container_matricola As String
        Dim container_sigillo As String
        Dim container_dogana As String
        Dim luogo_part As String
        Dim luogo_arri As String
        Dim nr_veicoli As Integer
        Dim km_percorsi As Integer
        Dim rottame As Boolean
        Dim targa As String
        Dim nrprogbolla As Integer
        Dim autista As String
        Dim cod_autista As String
        Dim isoStato As String
        Dim condizioni As String
    End Structure

    Private mTesta As Struttura


    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Sub New()
        AzzeraVariabili()
    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.IdDoc = 0
        mTesta.Porto = ClsDatabase.VUOTO
        mTesta.Imballo = ClsDatabase.VUOTO
        mTesta.Spedizione = ClsDatabase.VUOTO
        mTesta.Aspetto = ClsDatabase.VUOTO
        mTesta.TotNrColli = 0
        mTesta.TotPNetto = 0
        mTesta.TotPLordo = 0
        mTesta.TotCbaggio = 0
        mTesta.DtaPartnza = ClsDatabase.VUOTO
        mTesta.OraPartnza = 0
        mTesta.MinPartnza = 0
        mTesta.Vettore1 = ClsDatabase.VUOTO
        mTesta.Vettore2 = ClsDatabase.VUOTO
        mTesta.Vettore3 = ClsDatabase.VUOTO
        mTesta.SedeMerce = ClsDatabase.VUOTO
        mTesta.ModoTrasp = ClsDatabase.VUOTO
        mTesta.Attenzione = ClsDatabase.VUOTO
        mTesta.Nome = ClsDatabase.VUOTO
        mTesta.Indirizzo = ClsDatabase.VUOTO
        mTesta.cap = ClsDatabase.VUOTO
        mTesta.citta = ClsDatabase.VUOTO
        mTesta.provincia = ClsDatabase.VUOTO
        mTesta.VetRag = ClsDatabase.VUOTO
        mTesta.VetInd = ClsDatabase.VUOTO
        mTesta.VetCap = ClsDatabase.VUOTO
        mTesta.VetCit = ClsDatabase.VUOTO
        mTesta.VetPro = ClsDatabase.VUOTO
        mTesta.Altezza = 0
        mTesta.Larghezza = 0
        mTesta.Profondita = 0
        mTesta.Unitamis = ClsDatabase.VUOTO
        mTesta.UMAltezza = ClsDatabase.VUOTO
        mTesta.UMLarghezza = ClsDatabase.VUOTO
        mTesta.UMProfondita = ClsDatabase.VUOTO
        mTesta.UMTotNrColli = ClsDatabase.VUOTO
        mTesta.UMTotCbaggio = ClsDatabase.VUOTO
        mTesta.UMTotPNetto = ClsDatabase.VUOTO
        mTesta.UMTotPLordo = ClsDatabase.VUOTO
        mTesta.Committente = ClsDatabase.VUOTO
        mTesta.Comrag = ClsDatabase.VUOTO
        mTesta.Comind = ClsDatabase.VUOTO
        mTesta.Comcap = ClsDatabase.VUOTO
        mTesta.Comcit = ClsDatabase.VUOTO
        mTesta.Compro = ClsDatabase.VUOTO
        mTesta.Compiv = ClsDatabase.VUOTO
        mTesta.Comcfi = ClsDatabase.VUOTO
        mTesta.Comtel = ClsDatabase.VUOTO
        mTesta.Commai = ClsDatabase.VUOTO
        mTesta.MezzoTrasporto = ClsDatabase.VUOTO
        mTesta.IncoTerms = ClsDatabase.VUOTO
        mTesta.VetIsostato = ClsDatabase.VUOTO
        mTesta.DataPrimaImm = ClsDatabase.VUOTO
        mTesta.TotalePercorso = ClsDatabase.VUOTO
        mTesta.container = False
        mTesta.container_matricola = ClsDatabase.VUOTO
        mTesta.container_dogana = ClsDatabase.VUOTO
        mTesta.container_sigillo = ClsDatabase.VUOTO
        mTesta.luogo_arri = ClsDatabase.VUOTO
        mTesta.luogo_part = ClsDatabase.VUOTO
        mTesta.km_percorsi = 0
        mTesta.nr_veicoli = 0
        mTesta.rottame = False
        mTesta.targa = ClsDatabase.VUOTO
        mTesta.nrprogbolla = 0
        mTesta.autista = ClsDatabase.VUOTO
        mTesta.cod_autista = ClsDatabase.VUOTO
        mTesta.isoStato = ClsDatabase.VUOTO
        mTesta.condizioni = ClsDatabase.VUOTO
    End Sub

    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal id&, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 69
        numero_campo_id = 0
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next



        'definizione array campi
        campi(0) = "IdDoc"
        campi(1) = "Porto"
        campi(2) = "Imballo"
        campi(3) = "Spedizione"
        campi(4) = "Aspetto"
        campi(5) = "TotNrColli"
        campi(6) = "TotPNetto"
        campi(7) = "TotPLordo"
        campi(8) = "TotCbaggio"
        campi(9) = "DtaPartnza"
        campi(10) = "OraPartnza"
        campi(11) = "MinPartnza"
        campi(12) = "Vettore1"
        campi(13) = "Vettore2"
        campi(14) = "Vettore3"
        campi(15) = "SedeMerce"
        campi(16) = "ModoTrasp"
        campi(17) = "Attenzione"
        campi(18) = "Nome"
        campi(19) = "Indirizzo"
        campi(20) = "cap"
        campi(21) = "citta"
        campi(22) = "provincia"
        campi(23) = "VetRag"
        campi(24) = "VetInd"
        campi(25) = "VetCap"
        campi(26) = "VetCit"
        campi(27) = "VetPro"
        campi(28) = "Altezza"
        campi(29) = "Larghezza"
        campi(30) = "Profondita"
        campi(31) = "Unitamis"
        campi(32) = "UMAltezza"
        campi(33) = "UMLarghezza"
        campi(34) = "UMProfondita"
        campi(35) = "UMTotNrColli"
        campi(36) = "UMTotCbaggio"
        campi(37) = "UMTotPNetto"
        campi(38) = "UMTotPLordo"
        campi(39) = "Committente"
        campi(40) = "Comrag"
        campi(41) = "Comind"
        campi(42) = "Comcap"
        campi(43) = "Comcit"
        campi(44) = "Compro"
        campi(45) = "Compiv"
        campi(46) = "Comcfi"
        campi(47) = "Comtel"
        campi(48) = "Commai"
        campi(49) = "MezzoTrasporto"
        campi(50) = "IncoTerms"
        campi(51) = "VetNaz"
        campi(52) = "DataPrimaImm"
        campi(53) = "TotPercorso"
        campi(54) = "container"
        campi(55) = "container_matricola"
        campi(56) = "container_sigillo"
        campi(57) = "container_dogana"
        campi(58) = "luogo_part"
        campi(59) = "luogo_arri"
        campi(60) = "nr_veicoli"
        campi(61) = "km_percorsi"
        campi(62) = "rottame"
        campi(63) = "targa"
        campi(64) = "nrprogbolla"
        campi(65) = "autista"
        campi(66) = "cod_autista"
        campi(67) = "isoStato"
        campi(68) = "condizioni"
        With mTesta
            valori(0).v_l = id : valori(0).quale = ClsDatabase.v_long
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(.Porto)
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.Imballo)
            valori(3).v_s = ClsScriviCampi.Scrivi_Text(.Spedizione)
            valori(4).v_s = ClsScriviCampi.Scrivi_Text(.Aspetto)
            valori(5).v_i = .TotNrColli : valori(5).quale = ClsDatabase.v_integer
            valori(6).v_s = ClsScriviCampi.Scrivi_Double(.TotPNetto)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.TotPLordo)
            valori(8).v_s = ClsScriviCampi.Scrivi_Double(.TotCbaggio)
            valori(9).v_s = ClsScriviCampi.Scrivi_Date(.DtaPartnza)
            valori(10).v_i = .OraPartnza : valori(10).quale = ClsDatabase.v_integer
            valori(11).v_i = .MinPartnza : valori(11).quale = ClsDatabase.v_integer
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.Vettore1)
            valori(13).v_s = ClsScriviCampi.Scrivi_Text(.Vettore2)
            valori(14).v_s = ClsScriviCampi.Scrivi_Text(.Vettore3)
            valori(15).v_s = ClsScriviCampi.Scrivi_Text(.SedeMerce)
            valori(16).v_s = ClsScriviCampi.Scrivi_Text(.ModoTrasp)
            valori(17).v_s = ClsScriviCampi.Scrivi_Text(.Attenzione)
            valori(18).v_s = ClsScriviCampi.Scrivi_Text(.Nome)
            valori(19).v_s = ClsScriviCampi.Scrivi_Text(.Indirizzo)
            valori(20).v_s = ClsScriviCampi.Scrivi_Text(.cap)
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.citta)
            valori(22).v_s = ClsScriviCampi.Scrivi_Text(.provincia)
            valori(23).v_s = ClsScriviCampi.Scrivi_Text(.VetRag)
            valori(24).v_s = ClsScriviCampi.Scrivi_Text(.VetInd)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.VetCap)
            valori(26).v_s = ClsScriviCampi.Scrivi_Text(.VetCit)
            valori(27).v_s = ClsScriviCampi.Scrivi_Text(.VetPro)
            valori(28).v_s = ClsScriviCampi.Scrivi_Double(.Altezza)
            valori(29).v_s = ClsScriviCampi.Scrivi_Double(.Larghezza)
            valori(30).v_s = ClsScriviCampi.Scrivi_Double(.Profondita)
            valori(31).v_s = ClsScriviCampi.Scrivi_Text(.Unitamis)
            valori(32).v_s = ClsScriviCampi.Scrivi_Text(.UMAltezza)
            valori(33).v_s = ClsScriviCampi.Scrivi_Text(.UMLarghezza)
            valori(34).v_s = ClsScriviCampi.Scrivi_Text(.UMProfondita)
            valori(35).v_s = ClsScriviCampi.Scrivi_Text(.UMTotNrColli)
            valori(36).v_s = ClsScriviCampi.Scrivi_Text(.UMTotCbaggio)
            valori(37).v_s = ClsScriviCampi.Scrivi_Text(.UMTotPNetto)
            valori(38).v_s = ClsScriviCampi.Scrivi_Text(.UMTotPLordo)
            valori(39).v_s = ClsScriviCampi.Scrivi_Text(.Committente)
            valori(40).v_s = ClsScriviCampi.Scrivi_Text(.Comrag)
            valori(41).v_s = ClsScriviCampi.Scrivi_Text(.Comind)
            valori(42).v_s = ClsScriviCampi.Scrivi_Text(.Comcap)
            valori(43).v_s = ClsScriviCampi.Scrivi_Text(.Comcit)
            valori(44).v_s = ClsScriviCampi.Scrivi_Text(.Compro)
            valori(45).v_s = ClsScriviCampi.Scrivi_Text(.Compiv)
            valori(46).v_s = ClsScriviCampi.Scrivi_Text(.Comcfi)
            valori(47).v_s = ClsScriviCampi.Scrivi_Text(.Comtel)
            valori(48).v_s = ClsScriviCampi.Scrivi_Text(.Commai)
            valori(49).v_s = ClsScriviCampi.Scrivi_Text(.MezzoTrasporto)
            valori(50).v_s = ClsScriviCampi.Scrivi_Text(.IncoTerms)
            valori(51).v_s = ClsScriviCampi.Scrivi_Text(.VetIsostato)
            valori(52).v_s = ClsScriviCampi.Scrivi_Date(.DataPrimaImm)
            valori(53).v_s = ClsScriviCampi.Scrivi_Text(.TotalePercorso)
            valori(54).v_b = .container : valori(54).quale = ClsDatabase.v_boolean
            valori(55).v_s = ClsScriviCampi.Scrivi_Text(.container_matricola)
            valori(56).v_s = ClsScriviCampi.Scrivi_Text(.container_sigillo)
            valori(57).v_s = ClsScriviCampi.Scrivi_Text(.container_dogana)
            valori(58).v_s = ClsScriviCampi.Scrivi_Text(.luogo_part)
            valori(59).v_s = ClsScriviCampi.Scrivi_Text(.luogo_arri)
            valori(60).v_i = .nr_veicoli : valori(60).quale = ClsDatabase.v_integer
            valori(61).v_i = .km_percorsi : valori(61).quale = ClsDatabase.v_integer
            valori(62).v_b = .rottame : valori(62).quale = ClsDatabase.v_boolean
            valori(63).v_s = ClsScriviCampi.Scrivi_Text(.targa)
            valori(64).v_i = .nrprogbolla : valori(64).quale = ClsDatabase.v_integer
            valori(65).v_s = ClsScriviCampi.Scrivi_Text(.autista)
            valori(66).v_s = ClsScriviCampi.Scrivi_Text(.cod_autista)
            valori(67).v_s = ClsScriviCampi.Scrivi_Text(.isoStato)
            valori(68).v_s = ClsScriviCampi.Scrivi_Text(.condizioni)
        End With

        qs = ClsDatabase.Genera_Querystring(ClsDatabase.DOCSPED, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub
End Class
