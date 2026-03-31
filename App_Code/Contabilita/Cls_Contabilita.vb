Imports System.Data

Public Class Cls_Contabilita
    Public Shared STR_SI$ = "Sì"
    Public Shared STR_NO$ = "No"

    Public Shared TIPO_CLI$ = "Cliente"
    Public Shared TIPO_FOR$ = "Fornitore"
    Public Shared TIPO_CON$ = "Contabile"

    Public Const TipoCnt_cli& = 3080192
    Public Const TipoCnt_for& = 3080193
    Public Const TipoCnt_con& = 3080194

    Public Const Tiposaldo_iniziale& = 3145728
    Public Const Tiposaldo_progress& = 3145730
    Public Const Tiposaldo_chiusura& = 3145732

    Public Const TipoImportoV_ignora& = 6356992
    Public Const TipoImportoV_imponi& = 6356993
    Public Const TipoImportoV_impost& = 6356994
    Public Const TipoImportoV_totale& = 6356995

    Public Shared TipoImportoD_ignora$ = "Ignora"
    Public Shared TipoImportoD_imponi$ = "Imponibile"
    Public Shared TipoImportoD_impost$ = "Imposta"
    Public Shared TipoImportoD_totale$ = "Totale"

    Public Const DareAvere_Dare& = 4980736
    Public Const DareAvere_Avere& = 4980737
    Public Shared SEGNO_DARE$ = "Dare"
    Public Shared SEGNO_AVER$ = "Avere"

    Public Const TIPO_PNOTA_GENE& = 5077345
    Public Const TIPO_PNOTA_CHIU& = 5177346
    Public Const TIPO_PNOTA_DOCU& = 5177344
    Public Const TIPO_PNOTA_APER& = 5177347
    Public Shared DESC_PNOTA_GENE$ = "Assestamento"
    Public Shared DESC_PNOTA_CHIU$ = "Chiusura"
    Public Shared DESC_PNOTA_DOCU$ = "Normale"
    Public Shared DESC_PNOTA_APER$ = "Apertura"

    Public Const TipoMov_Genera& = 6225920
    Public Const TipoMov_Emesso& = 6225921
    Public Const TipoMov_Ricevu& = 6225922

    Public Const SegnoIVA_positivo& = 327680
    Public Const SegnoIVA_negativo& = 327681
    Public Shared SegnoIVA_positivo_D$ = "Positivo"
    Public Shared SegnoIVA_negativo_D$ = "Negativo"

    Public Const Addizionale_Iva_Omaggio_V01& = 3276802
    Public Const Addizionale_Iva_Omaggio_D01$ = "In base all'articolo"
    Public Const Addizionale_Iva_Omaggio_V02& = 3276803
    Public Const Addizionale_Iva_Omaggio_D02$ = "Mai"
    Public Const Addizionale_Iva_Omaggio_V03& = 3276804
    Public Const Addizionale_Iva_Omaggio_D03$ = "Sempre"

    Public Const Doperazione_intra$ = "OPERAZIONE INTRA CEE"
    Public Const Doperazione_rever$ = "OPERAZIONE REVERSE CHARGE"
    Public Const Doperazione_autof$ = "OPERAZIONE AUTOFATTURA"

    ' PRIMA NOTA
    Public Const MaxCol_PNota% = 19
    Public Const MaxCol_DocCont% = 22


    ' REGISTRI IVA

    Public Const VRegistri_IVA_Tipo1& = 131072
    Public Const VRegistri_IVA_Tipo2& = 131073
    Public Const VRegistri_IVA_Tipo3& = 131074
    Public Const VRegistri_IVA_Tipo4& = 131075
    Public Const VRegistri_IVA_Tipo5& = 131077
    Public Const VRegistri_IVA_Tipo6& = 131078
    Public Const VRegistri_IVA_Tipo7& = 131079
    Public Const VRegistri_IVA_Tipo8& = 131080
    Public Const VRegistri_IVA_Tipo9& = 131081
    Public Const VRegistri_IVA_Tipo10& = 131082

    Public Const DRegistri_IVA_Tipo1$ = "Acquisto"
    Public Const DRegistri_IVA_Tipo2$ = "Vendita"
    'Public Const DRegistri_IVA_Tipo3$ = "Corrispettivo a scorporo"
    Public Const DRegistri_IVA_Tipo3$ = "Corrispettivo"
    Public Const DRegistri_IVA_Tipo4$ = "Corrispettivo da ventilare"

    'Public Const DRegistri_IVA_Tipo5$ = "Acquisti reverse charge"
    Public Const DRegistri_IVA_Tipo5$ = "Acquisti REV"
    'Public Const DRegistri_IVA_Tipo6$ = "Vendite reverse charge"
    Public Const DRegistri_IVA_Tipo6$ = "Vendite REV"
    Public Const DRegistri_IVA_Tipo7$ = "Acquisti CEE"
    Public Const DRegistri_IVA_Tipo8$ = "Vendite CEE"
    'Public Const DRegistri_IVA_Tipo9$ = "Acquisti Autofattura"
    'Public Const DRegistri_IVA_Tipo10$ = "Vendite Autofattura"
    Public Const DRegistri_IVA_Tipo9$ = "Acq Autofattura"
    Public Const DRegistri_IVA_Tipo10$ = "Ven Autofattura"

    ' PIANO DEI CONTI
    Public Shared Pdc_Attivita$ = "Attività"
    Public Shared Pdc_Costi$ = "Costi"
    Public Shared Pdc_Ordine$ = "Ordine"
    Public Shared Pdc_Passivita$ = "Passività"
    Public Shared Pdc_Ricavi$ = "Ricavi"
    Public Shared Pdc_Transitori$ = "Transitori"
    Public Const Pdc_V_Attivita& = 3014656
    Public Const Pdc_V_Costi& = 3014659
    Public Const Pdc_V_Ordine& = 3014658
    Public Const Pdc_V_Passivita& = 3014657
    Public Const Pdc_V_Ricavi& = 3014660
    Public Const Pdc_V_Transitori& = 3014661

    ' PIANO DEI CONTI - TIPO CONTO
    Public Shared PdC_Tipo_Conto_Contabi_Desc$ = "Contabile"
    Public Shared PdC_Tipo_Conto_Cliente_Desc$ = "Cliente"
    Public Shared PdC_Tipo_Conto_Fornito_Desc$ = "Fornitore"
    Public Const PdC_Tipo_Conto_Contabi_Long& = 3080194
    Public Const PdC_Tipo_Conto_Cliente_Long& = 3080192
    Public Const PdC_Tipo_Conto_Fornito_Long& = 3080193


    'CESPITI
    Public Const CESPITE_MATERIALE$ = "Materiale"
    Public Const CESPITE_IMMATERIALE$ = "Immateriale"
    Public Const CESPITE_MATERIALE_V& = 7012352
    Public Const CESPITE_IMMATERIALE_V& = 7012353

    Public Const TIPO_ACQUISTO_NUOVO$ = "Acquisto Nuovo"
    Public Const TIPO_ACQUISTO_USATO$ = "Acquisto Usato"
    Public Const TIPO_ACQUISTO_NOLEGGIO$ = "Noleggio"
    Public Const TIPO_ACQUISTO_LEASING$ = "Leasing"
    Public Const TIPO_ACQUISTO_NUOVO_V& = 100
    Public Const TIPO_ACQUISTO_USATO_V& = 200
    Public Const TIPO_ACQUISTO_NOLEGGIO_V& = 300
    Public Const TIPO_ACQUISTO_LEASING_V& = 400

    Public Const TIPO_DISMISSIONE_VENDITA$ = "Vendita"
    Public Const TIPO_DISMISSIONE_ELIMINA$ = "Eliminazione"
    Public Const TIPO_DISMISSIONE_FINENOLEGGIO$ = "Fine Noleggio"
    Public Const TIPO_DISMISSIONE_VENDITA_V& = 100
    Public Const TIPO_DISMISSIONE_ELIMINA_V& = 200
    Public Const TIPO_DISMISSIONE_FINENOLEGGIO_V& = 300

    'DEFINIZIONI PIANO DEI CONTI
    Public Const PDCDEF_RadCntCli& = 40001
    Public Const PDCDEF_RadCntFor& = 40002
    Public Const PDCDEF_Cassa& = 40003
    Public Const PDCDEF_ContoCli& = 40004
    Public Const PDCDEF_ContoFor& = 40005
    Public Const PDCDEF_EffPorta& = 40006
    Public Const PDCDEF_CntpSpes& = 40007
    Public Const PDCDEF_CntpArti& = 40008
    Public Const PDCDEF_CntpAbAt& = 40009
    Public Const PDCDEF_CntpAbPa& = 40010

    Public Const PDCDEF_CntpClie& = 40901
    Public Const PDCDEF_CntpForn& = 40902

    Public Const PDCDEF_CntpPlus& = 40905
    Public Const PDCDEF_CntpMinu& = 40906

    Public Const PDCDEF_CntpRisA& = 48094
    Public Const PDCDEF_CntpRisP& = 48095

    Public Const PDCDEF_CntpRatP& = 48098
    Public Const PDCDEF_CntpRatA& = 48099

    Public Const PDCDEF_CntpRatNP& = 49007
    Public Const PDCDEF_CntpRatNA& = 49008


    Public Const PDCDEF_CntpRatGA& = 48088
    Public Const PDCDEF_CntpRatGP& = 48089


    Public Const PDCDEF_ModFR& = 40011
    Public Const PDCDEF_ModFRCEE& = 40012
    Public Const PDCDEF_ModFREsen& = 40013
    Public Const PDCDEF_ModNR& = 40014
    Public Const PDCDEF_ModNRCEE& = 40015
    Public Const PDCDEF_ModNREsen& = 40016
    Public Const PDCDEF_ModFE& = 40017
    Public Const PDCDEF_ModFECEE& = 40018
    Public Const PDCDEF_ModFEEsen& = 40019
    Public Const PDCDEF_ModNE& = 40020
    Public Const PDCDEF_ModNECEE& = 40021
    Public Const PDCDEF_ModNEEsen& = 40022

    Public Const PDCDEF_ModBCE& = 40030
    Public Const PDCDEF_ModBIC& = 40031
    Public Const PDCDEF_ModBIA& = 40032
    Public Const PDCDEF_ModASS& = 40033

    Public Const PDCDEF_GirocRIBA& = 40040
    Public Const PDCDEF_ModRitAcc& = 40050 ' verificare se equiv. GirocRIBA su valore vecchio 40040 è mod. rit. acconto! - 07/04/2015 impostata a 40050 e gestito doppia opz
    Public Const PDCDEF_ModAmmort& = 40060

    Public Const PDCDEF_ModSPLITPAYMENT& = 40070

    Public Const PDCDEF_CntpSpInc& = 42001
    Public Const PDCDEF_CntpSpTra& = 42002
    Public Const PDCDEF_CntpSpInv& = 42003

    Public Const PDCDEF_ModINCBANK& = 40035
    Public Const PDCDEF_ModPAGBANK& = 40036
    Public Const PDCDEF_CntpHOMEBK& = 40037

    Public Const PDCDEF_GirocRID& = 61040
    Public Const PDCDEF_GirocRIM& = 61050
    Public Const PDCDEF_GirocEFF& = 61060
    Public Const PDCDEF_GirocBON& = 61090
    Public Const PDCDEF_GirocCAU& = 61095

    Public Const PDCDEF_GirocGEN& = 61099

    Public Const PDCDEF_Venditaa& = 74945

    Public Const PARAME_GGAvvisoDoc& = 76591  'gg per alert report scritture da verificare  (Pollini)

    Public Const PDCDEF_UtileEconomico& = 40100
    Public Const PDCDEF_UtilePA& = 40101
    Public Const PDCDEF_PerditaPA& = 40102
    'Public Const PDCDEF_UtilePAPrec& = 40103
    'Public Const PDCDEF_PerditaPAPrec& = 40104
    Public Const PDCDEF_PerditeEconomico& = 40105
    Public Const PDCDEF_BilChiu& = 40110
    Public Const PDCDEF_BilAper& = 40111

    Public Const SPEDIZ_Porto& = 50002
    Public Const SPEDIZ_Imballo& = 50003
    Public Const SPEDIZ_Aspetto& = 50004
    Public Const SPEDIZ_Causale& = 50005
    Public Const BOLFOR_Causale& = 50006
    Public Const ACQUIS_Causale& = 50007
    Public Const SCARTI_Causale& = 50008
    Public Const MAGAZZ_DepPrin& = 50100

    Public Const LISTINO_DEFAULT_DEF& = 50010
    Public Const DECIMALI_ESISTENZE& = 50020
    Public Const DECIMALI_VALUNITAR& = 50030

    Public Const STAMPANTE_FAT& = 60010
    Public Const STAMPANTE_DDT& = 60020
    Public Const STAMPARE_DDT& = 60030
    Public Const STAMPARE_FAT& = 60040
    Public Const ATTSTA_FINCATO& = 60050
    Public Const ATTSTA_FINCATO_LOGO& = 60060
    Public Const ATTSTA_FINCATO_FINC& = 60070
    Public Const LOGO_PER_SFONDO_DEF& = 60061

    Public Const FAIDOPO_VEDIID& = 70000
    Public Const FAIDOPO_STAMPA& = 70001
    Public Const REGISTRAZ_ZERO& = 70002
    Public Const ACCENDI_PARTIT& = 70003
    Public Const FAT_NUM_MAN& = 70010
    Public Const FAT_NUM_AUT& = 70011
    Public Const DDT_NUM_MAN& = 70012
    Public Const DDT_NUM_AUT& = 70013

    Public Const COMPLETA_CODICI_ARTICOLO& = 71001
    Public Const COMPLETA_CODICI_CLIENTE& = 71002
    Public Const COMPLETA_CODICI_ARTICOLO_NUM& = 71003
    Public Const COMPLETA_CODICI_CLIENTE_NUM& = 71004
    Public Const COMPLETA_CODICI_CLIENTE_TIPO& = 71090
    Public Const COMPLETA_CODICI_CLIENTE_PARTE_NUM& = 71091
    Public Const COMPLETA_CODICI_CLIENTE_SUFF_CLI% = 71092
    Public Const COMPLETA_CODICI_CLIENTE_SUFF_FOR% = 71093
    Public Const COMPLETA_CODICI_CLIENTE_SUFF_CON% = 71094
    Public Const BLOCCA_DUPLICATO_CLIENTE& = 71005

    Public Const MESI_GARANZIA_COMPONENTI& = 85398

    Public Const RADAR_ARTICOLO& = 75001

    Public Const DDT_CONTROLLI_IMPORTI& = 76001
    Public Const DDT_CONTROLLI_DATAORA& = 76002
    Public Const DDT_CONTROLLI_DISPONI& = 76003
    Public Const DDT_CONTROLLI_SCORTA& = 76004

    Public Const FAT_CONTABILIZZAZIONE& = 78001

    Public Const INTESTAZIONE_DOCUMENTI_FILE& = 79001
    Public Const INTESTAZIONE_DOCUMENTI_ALTE& = 79002
    Public Const INTESTAZIONE_DOCUMENTI_LARG& = 79003
    Public Const PATH_PRIVACY_FILE& = 79009
    Public Const INTESTAZIONE_LOGO_FILE& = 79101
    Public Const INTESTAZIONE_LOGO_ALTE& = 79102
    Public Const INTESTAZIONE_LOGO_LARG& = 79103

    Public Const PARGEN_UNITA_MISURA& = 80000
    Public Const PARGEN_CAUSALE_INVENTARIO& = 80010

    Public Const DOCACQ_OBBLIGO_COMMESSA& = 81001
    Public Const DOCACQ_OBBLIGO_COLLCONT& = 81002

    Public Const GIORNI_VALIDITA_BUONI_ACQ& = 82000
    Public Const ADDEBITO_SPESE_SPED_CLIE& = 82001
    Public Const IMPORTO_SPESE_SPED_CLIE& = 82002
    Public Const IMPORTO_SPESE_RIBA_CLIE& = 82003

    Public Const BANCA_DEFAULT& = 85000
    Public Const BANCA_FORN_DEFAULT& = 85001

    Public Const CHIEDI_SEMPRE_NUMERO_COPIE& = 83000

    Public Const CHIEDI_CONFERMA_LETTURA_MAIL& = 83100

    Public Shared DIVISA_DEFAULT$ = DIVISA_EURO
    Public Const DIVISA_EURO$ = "EUR"
    Public Const DIVISA_EURO_DESCRI$ = "EURO"
    Public Const DIVISA_LIRE$ = "LIT"
    Public Const DIVISA_LIRE_DESCRI$ = "LIRE"

    Public Shared LUNGHEZZA_MASTRO% = 2
    Public Const CAMBIO_AUT_VALORI_CAMBIO_CAUSALE& = 84000
    Public Const MANTIENI_VALORI_ORIGINARI_OFFERTA& = 84001
    Public Const PROPONI_ULTIMO_DOC_IN_IMPORTAZIONI& = 84002

    Public Const MODELLO_DDT_CLIENTE& = 84010
    Public Const MODELLO_DDT_FORNITORE& = 84011

    Public Const ORDINAMENTO_DATI_FATTURE_CANONI% = 84121

    'cespiti - costi multiprotexion
    Public Const CNTP_ASSEMBLAGGIO& = 95001
    Public Const CNTP_IMBALLAGGIO& = 95002
    Public Const CNTP_SPEDIZIONE& = 95003
    Public Const CNTP_INSTALLAZIONE& = 95004
    Public Const CNTP_TRASFERTA& = 95005
    Public Const CAT_CESPITE_CENTRALINA& = 95006
    Public Const GRU_CESPITE_CENTRALINA& = 95007
    Public Const MOD_GIROCONTO_COSTI_CENTRALINA& = 95008
    Public Const CONTO_TRANS_CESPITE_CENTRALINA& = 95009
    Public Const CONTO_CESPITE_CENTRALINA& = 95010

    Public Const CONTO_RICAVO_DA_CESPITE& = 95015
    Public Const CONTO_MAGAZZINO_CESPITE& = 95016

    Public Const CNTP_INSTALLAZIONE_ESTERNA& = 95022
    Public Const CNTP_TRASFERTA_ESTERNA& = 95023

    Public Const CREA_LISTINO_PER_CLIENTE& = 96105

    Public Const CONTROLLA_CORRISPONDENZA_PROTOCOLLO_REGREV& = 97120

    Public Const COND_PAG_DEFAULT_NOTE_CREDITO& = 96585

    Public Const ESCLUDI_POSSIBILITA_CONTI_VENDITA_IN_REG_DOC_RICEVUTI& = 97565
    Public Const ESCLUDI_POSSIBILITA_CONTI_ACQUISTO_IN_REG_DOC_EMESSI& = 97566

    Public Const STAMPA_ETICHETTE_PNOTA& = 98010
    Public Const ARCHIVIA_PDF_PNOTA& = 98011
    Public Const TIPO_SCANSIONE_PNOTA& = 98012

    Public Const OPERAZIONI_DEFAULT_EFFETTI& = 92564

    Public Const RIMUOVI_BLOCCO_MODIFICA_DATI_FISCALI_CLIFOR_PER_DOCUMENTI& = 91945
    Public Const RIMUOVI_BLOCCO_MODIFICA_DATI_FISCALI_CLIFOR_PER_PRIMANOTA& = 91946

    Public Const SCANSIONE_DA_VALORE$ = "1"
    Public Const SCANSIONE_ESTERNA$ = "2"

    'MODALITA' APPLICAZIONE REGIMI MARGINE
    Public Const vREGIME_MARGINE_ANALITICO% = 1
    Public Const vREGIME_MARGINE_FORFETTARIO% = 2
    Public Const vREGIME_MARGINE_GLOBALE% = 3

    Public Const dREGIME_MARGINE_ANALITICO$ = "Analitico"
    Public Const dREGIME_MARGINE_FORFETTARIO$ = "Forfettario"
    Public Const dREGIME_MARGINE_GLOBALE$ = "Globale"

    Public Shared CONTO_MINUSVALENZA$ = ""
    Public Shared CONTO_PLUSVALENZA$ = ""

    Public Const vGIROCONTO_PRESENTAZIONE_EFFETTI& = 912341
    Public Const vGIROCONTO_INCASSO_EFFETTI& = 912342
    Public Const vGIROCONTO_PRESENTAZIONE_ANTICIPI& = 912343
    Public Const vGIROCONTO_INCASSO_ANTICIPI& = 912344

    Public Const dGIROCONTO_PRESENTAZIONE_EFFETTI$ = "Giroconto presentazione effetti SBF"
    Public Const dGIROCONTO_INCASSO_EFFETTI$ = "Giroconto incasso effettivo da clienti effetti SBP"
    Public Const dGIROCONTO_PRESENTAZIONE_ANTICIPI$ = "Giroconto anticipi su fatture"
    Public Const dGIROCONTO_INCASSO_ANTICIPI$ = "Giroconto incasso effettivo da clienti fatture anticipate"

    Public Const vPROGRESSIVOINVIOSPESOMETRO& = 98765

    Public Const vBDGSULTDATA& = 20001
    Public Const vBDGSIMPMANU% = 20002
    Public Const vBDGSIMPNUOV& = 20003

    Public Const LIMITE_VEICOLI_IN_FATTURA_PA_per_CS& = 990011

    Public Const SCADENZIARIO_DA_FATTURE& = 990056

    Public Const PDCDEF_CntpProvvi& = 91547

    Public Const NUOVO_TRACCIATO_FE& = 68256

    Public Const PDCDEF_CONTOCLIENTE_x_AUTOFT& = 75296
    Public Const PDCDEF_AUTOFT_MODELLO_VEN& = 75297
    Public Const PDCDEF_AUTOFT_MODELLO_ACQ& = 75298
    Public Const PDCDEF_AUTOFT_REGISTRO_VEN& = 75299
    Public Const PDCDEF_AUTOFT_REGISTRO_ACQ& = 75300
    Public Const PDCDEF_AUTOFT_CONTO_TRANS& = 75301

    Public Const PDCDEF_RICAVO_DEPO_PL& = 91532
    Public Const PDCDEF_RICAVO_TRAS_PL& = 91533
    Public Const PDCDEF_RICAVO_SOCC_PL& = 91534

    Public Const PDCDEF_COSTO_DEPO_CS_PL& = 91637
    Public Const PDCDEF_COSTO_TRAS_CS_PL& = 91638
    Public Const PDCDEF_COSTO_SOCC_CS_PL& = 91639

    Public Const PDCDEF_SOPRAVV_ATTIVE& = 91538
    Public Const PDCDEF_SOPRAVV_PASSIV& = 91539


    Public Const PERC_AUMENTO_ISTAT& = 67246
    Public Const AUMENTO_ISTAT_ATTIVO& = 67247
    Public Const AUMENTO_ISTAT_CNTP& = 67248

    Public Const REGISTRA_RITENUTA_DA_VERSARE_IN_CHIUSURA_AUTOMATICA_PARTITE& = 72534

    Public Const ULTIMA_DATA_ACQUISIZIONE_PRATICHE_DI_RESO_DA_PAGARE_CON_BONIFICO& = 69834

    Public Const VETTORE_DEFAULT_DDT_SCONTRINO& = 31982

    Public Const BOLLETTARIO_DEFAULT_DDT_SCONTRINO& = 31983

    Public Const NUMERO_GIORNI_OFFSET_PER_INSOLUTI& = 38532

    Public Const CODICE_NOMENCLATURA_MERCE& = 47658
    Public Const TIPOLOGIA_FORNITURA_AZIENDA& = 65412

    Public Structure GrigliaImporti
        Dim Conto As String
        Dim Importo As Double
        Dim DareAvere As Long
        Dim TipoConto As Long
        Dim CliFor As String
        Dim Nota As String
        Dim riferimento1 As String
        Dim riferimento2 As String
        Dim riferimento3 As String
        Dim cc1 As String
        Dim cc2 As String
        Dim cc3 As String
        Dim cc4 As String
        Dim cc5 As String
        Dim cc9 As String
    End Structure



    Public Const IDENTIFICATIVO_UE As Integer = 9786

    Public Enum TipoRicercaConti As Integer
        Tutti = 0
        SoloCosti = 1
        SoloRicavi = 2
        EscludiCosti = 3
        EscludiRicavi = 4
        SoloEconomici = 5
        SoloPatrimoniali = 6
        FiltraCosti = 7
        FiltraRicavi = 8
    End Enum

    Public Enum QualeData As Integer
        DataRegistrazione = 1
        DataCompetenza = 2
        DataCompetenzaMista = 3
    End Enum

    Public Shared Function Ritorna_Valore_Giroconto_Modelli_Banca(ByVal descri$) As Long
        Select Case descri
            Case dGIROCONTO_INCASSO_ANTICIPI : Return vGIROCONTO_INCASSO_ANTICIPI
            Case dGIROCONTO_INCASSO_EFFETTI : Return vGIROCONTO_INCASSO_EFFETTI
            Case dGIROCONTO_PRESENTAZIONE_ANTICIPI : Return vGIROCONTO_PRESENTAZIONE_ANTICIPI
            Case dGIROCONTO_PRESENTAZIONE_EFFETTI : Return vGIROCONTO_PRESENTAZIONE_EFFETTI
        End Select
    End Function

    Public Shared Function Ritorna_Descrizione_Giroconto_Modelli_Banca(ByVal valore&) As String
        Select Case valore
            Case vGIROCONTO_INCASSO_ANTICIPI : Return dGIROCONTO_INCASSO_ANTICIPI
            Case vGIROCONTO_INCASSO_EFFETTI : Return dGIROCONTO_INCASSO_EFFETTI
            Case vGIROCONTO_PRESENTAZIONE_ANTICIPI : Return dGIROCONTO_PRESENTAZIONE_ANTICIPI
            Case vGIROCONTO_PRESENTAZIONE_EFFETTI : Return dGIROCONTO_PRESENTAZIONE_EFFETTI
        End Select
    End Function

    Public Shared Function Ritorna_Descrizione_Tipo_Regime_Margine(ByVal valore%) As String
        Select Case valore
            Case vREGIME_MARGINE_ANALITICO : Return dREGIME_MARGINE_ANALITICO
            Case vREGIME_MARGINE_FORFETTARIO : Return dREGIME_MARGINE_FORFETTARIO
            Case vREGIME_MARGINE_GLOBALE : Return dREGIME_MARGINE_GLOBALE
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Ritorna_Valore_Tipo_Regime_Margine(ByVal descri$) As Integer
        Select Case descri
            Case dREGIME_MARGINE_ANALITICO : Return vREGIME_MARGINE_ANALITICO
            Case dREGIME_MARGINE_FORFETTARIO : Return vREGIME_MARGINE_FORFETTARIO
            Case dREGIME_MARGINE_GLOBALE : Return vREGIME_MARGINE_GLOBALE
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function Ritorna_Descrizione_Tipo_Operazione_Margine(ByVal valore%) As String
        Select Case valore
            Case Cls_Contabilita_PNota_Margine.vTipoOperazioneAcquisto : Return Cls_Contabilita_PNota_Margine.dTipoOperazioneAcquisto
            Case Cls_Contabilita_PNota_Margine.vTipoOperazioneVendita : Return Cls_Contabilita_PNota_Margine.dTipoOperazioneVendita
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Ritorna_Valore_Tipo_Operazione_Margine(ByVal descri$) As Integer
        Select Case descri
            Case Cls_Contabilita_PNota_Margine.dTipoOperazioneAcquisto : Return Cls_Contabilita_PNota_Margine.vTipoOperazioneAcquisto
            Case Cls_Contabilita_PNota_Margine.dTipoOperazioneVendita : Return Cls_Contabilita_PNota_Margine.vTipoOperazioneVendita
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function Ritorna_Saldo(ByVal conto$) As Double
        Dim ret# = 0

        Return ret
    End Function

    Public Shared Function Ritorna_IVA_Default(ByRef myDB As ClsDatabase) As String
        Dim ret As String = ""
        Dim qs As String
        qs = "SELECT IVABase FROM " & ClsDatabase.DEFIVA & " ;"
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("ivabase"))
        End If
        Return ret
    End Function

    Public Function Aggiorna_Prima_Nota_per_Competenza_Singolo_Id(ByVal idpnota As Long, ByVal datarif$, Optional ByVal salva As Boolean = True, Optional ByRef dtcompetenziato As DataTable = Nothing) As Boolean
        Dim qs As String
        Dim dt As DataTable
        Dim errore_lettura As Boolean = False
        Dim myDB As New ClsDatabase(Cls_Variabili.AZIENDA_ATTIVA, False)

        Dim listaDts As New List(Of DataTable)
        Dim titles As New List(Of String)
        Dim da_conto = "00000000000"
        Dim a_conto = "ZZZZZZZZZZZZ"
        Dim anno As Integer = Date.Parse(datarif).Year
        Dim da_data As String = "01/01/" & (anno - 1).ToString
        Dim a_data As String = "31/12/" & (anno + 1).ToString
        Dim dtpnota As DataTable

        'check se scrittura di assestamento resetta non salva lo sviluppo competenze
        qs = "Select IdPnota FROM " & ClsDatabase.PNOTA_ASSESTAMENTI
        qs &= " WHERE Riga=0 "
        Dim dtassest As DataTable
        dtassest = myDB.Leggi_Query(qs)

        Dim drsx() As DataRow
        drsx = dtassest.Select("idpnota=" & idpnota.ToString)
        If drsx.Count > 0 Then
            qs = "DELETE FROM PNotaR_Appoggio WHERE idpnota=" & idpnota.ToString
            myDB.Scrivi_Query(qs)
            myDB.Finalizza_e_Chiudi_Connessione()
            Return True
        End If


        Try

            qs = "Select TOP 1 * "
            qs &= " FROM PnotaR WHERE idpnota=" & idpnota.ToString


            'qs = "Select TOP 1 * "
            'qs &= " FROM PnotaR WHERE idpnota=" & idpnota.ToString
            dtpnota = myDB.Leggi_Query(qs)
            dtpnota.Columns.Add("griglia", Type.GetType("System.String"))

            dtpnota.Rows.Clear()  'crea struttura


            qs = " Select R.*, '1' AS Griglia FROM PnotaR AS R INNER JOIN PNotaComp AS C ON R.IdPNota = C.IdPNota "

            qs &= " INNER JOIN " & ClsDatabase.PIANOCONTI & " AS P ON R.Conto = P.Conto INNER JOIN " & ClsDatabase.MASTRI & " AS M ON P.Mastro = M.Mastro "

            qs &= " WHERE R.idpnota=" & idpnota.ToString & " AND R.conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_conto) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_conto) & "'"

            'qs &= " AND M.Natura IN (" & Pdc_V_Costi.ToString & "," & Pdc_V_Ricavi.ToString & ")"
            qs &= " AND R.TipoImp<>" & Cls_Contabilita.TipoImportoV_ignora.ToString
            qs &= " UNION "
            qs &= "SELECT R.*, '0' AS Griglia FROM PnotaR AS R "

            qs &= " INNER JOIN " & ClsDatabase.PIANOCONTI & " AS P ON R.Conto = P.Conto INNER JOIN " & ClsDatabase.MASTRI & " AS M ON P.Mastro = M.Mastro "

            qs &= " WHERE R.idpnota=" & idpnota.ToString
            qs &= " And R.conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_conto) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_conto) & "'"

            'qs &= " AND M.Natura IN (" & Pdc_V_Costi.ToString & "," & Pdc_V_Ricavi.ToString & ")"
            qs &= " AND  R.TipoImp<>" & Cls_Contabilita.TipoImportoV_ignora.ToString
            qs &= " ORDER BY idpnota,conto,griglia"
            dt = myDB.Leggi_Query(qs)



            listaDts.Add(dt)
            titles.Add("prima nota")


            'qs = "SELECT * FROM PnotaComp "
            'qs &= " WHERE conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_conto) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_conto) & "'"
            'qs &= " AND IdPnota=" & idpnota.ToString

            qs = "SELECT idpnota, conto,SUM(importo) as importo,competenzaDa,competenzaA FROM PnotaComp "
            qs &= " WHERE conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_conto) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_conto) & "'"
            qs &= " AND IdPnota=" & idpnota.ToString
            qs &= " GROUP By idpnota,conto,competenzaDa,competenzaA "
            Dim dtcomp As DataTable
            dtcomp = myDB.Leggi_Query(qs)


            'gira eventuali impo negativi in importo
            For Each drc As DataRow In dtcomp.Rows
                If CType(drc.Item("importo"), Decimal) < 0 Then
                    drc.Item("importo") = Math.Abs(CType(drc.Item("importo"), Decimal))
                End If

            Next

            listaDts.Add(dtcomp)
            titles.Add("competenze")



            dt.Columns.Add("rimuovi", Type.GetType("System.String"))

            Dim impocompetenza As Double
            Dim gg As Integer, ggmese As Integer
            Dim drs() As DataRow
            Dim dr As DataRow
            Dim drp As DataRow

            Dim impoPn As Decimal
            Dim DarePn As Decimal
            Dim AverPn As Decimal
            Dim ripnot() As DataRow
            Dim righecompetenza() As DataRow

            Dim idprec As Long = 0
            Dim contoprec As String = ""

            Dim imporiga As Double
            Dim impoconto As Double
            Dim impomese As Double
            Dim imposplit As Double
            Dim residuocontabile As Decimal
            Dim impocompetenzariga As Double
            Dim ggperiodo As Integer
            Dim inicomp As Date, fincomp As Date, curdate As Date
            Dim conto_su_griglia_competenza As Boolean = False
            Dim conto_prec As String = ""

            Dim impo_riga As Decimal

            Dim competenza_singolo_mese As Boolean

            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dt.Rows(i).Item("rimuovi") = "N"
                Next

                Dim conto As String
                For i% = 0 To dt.Rows.Count - 1
                    With dt.Rows(i)

                        If ClsLeggiCampi.Leggi_Inte(.Item("griglia")) = 1 Then Continue For
                        idpnota = ClsLeggiCampi.Leggi_Long(.Item("idpnota"))
                        conto = ClsLeggiCampi.Leggi_Text(.Item("conto"))

                        impo_riga = ClsLeggiCampi.Leggi_Decimal(.Item("importo"))

                        If idpnota = idprec And conto = contoprec Then Continue For

                        DarePn = 0
                        AverPn = 0

                        Try
                            DarePn = CType(dt.Compute("SUM(importo)", "idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND DareAvere=4980736 AND griglia=0"), Decimal)
                        Catch
                        End Try
                        Try
                            AverPn = CType(dt.Compute("SUM(importo)", "idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND DareAvere=4980737 AND griglia=0"), Decimal)
                        Catch
                        End Try
                        impoPn = Math.Abs(DarePn - AverPn)

                        idprec = idprec
                        contoprec = conto

                        Try
                            ripnot = dt.Select("idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND griglia=0", "")
                        Catch
                            Continue For
                        End Try

                        'normalizza la prima nota (vedi reg. ft pollini trasporti) id 837632
                        Try
                            impocompetenza = CType(dtcomp.Compute("SUM(importo)", "idpnota=" & idpnota.ToString & " AND conto='" & conto & "'"), Decimal)
                        Catch
                            impocompetenza = 0
                        End Try

                        impocompetenza = Math.Abs(impocompetenza)
                        righecompetenza = dtcomp.Select("idpnota=" & idpnota.ToString & " AND conto='" & conto & "'", "")



                        If impocompetenza = impoPn And righecompetenza.Count = 1 Then
                            'normalizza la prima nota sulla falsa riga delle competenze

                            inicomp = CType(righecompetenza(0).Item("competenzaDa"), Date)
                            fincomp = CType(righecompetenza(0).Item("competenzaA"), Date)
                            ggperiodo = fincomp.Subtract(inicomp).Days + 1
                            If inicomp.Year = fincomp.Year And inicomp.Month = fincomp.Month Then
                                If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), a_data) <> 1 Then
                                    For Each drx As DataRow In ripnot
                                        drx.Item("dtacomp") = righecompetenza(0).Item("competenzaA")
                                    Next
                                End If
                            Else
                                For Each drx As DataRow In ripnot
                                    impocompetenza = Math.Abs(ClsLeggiCampi.Leggi_Decimal(drx.Item("importo")))
                                    curdate = inicomp
                                    imposplit = impocompetenza
                                    drx.Item("rimuovi") = "S"
                                    Do
                                        ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                        'sono nel primo mese
                                        If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                            impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                        Else
                                            If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                                'solo nell'ultimo periodo
                                                'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                impomese = Math.Round(imposplit, 2)
                                            Else
                                                'sono nel periodo centrale
                                                impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            End If
                                        End If



                                        imposplit = Math.Round(imposplit - impomese, 2)

                                        'aggiungi riga se la data è compresa nell'intervallo richiesto
                                        If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then

                                            drp = dt.Rows.Add(drx.ItemArray)
                                            drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                            drp.Item("Importo") = impomese
                                            drp.Item("Rimuovi") = "N"
                                        End If


                                        curdate = curdate.AddMonths(1)
                                    Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1
                                Next

                            End If


                            'If righecompetenza.Count = 1 Then
                            '    For Each drx As DataRow In ripnot
                            '        drx.Item("dtacomp") = righecompetenza(0).Item("competenzaA")
                            '    Next
                            'Else
                            '    If righecompetenza.Count > 1 Then

                            '    End If
                            'End If

                            ripnot = dt.Select("idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND griglia=1", "")
                            For Each rr As DataRow In ripnot
                                rr.Item("rimuovi") = "S"
                            Next



                        End If

                        If impocompetenza <> impoPn And impocompetenza = impo_riga And righecompetenza.Count = 1 Then
                            inicomp = CType(righecompetenza(0).Item("competenzaDa"), Date)
                            fincomp = CType(righecompetenza(0).Item("competenzaA"), Date)
                            ggperiodo = fincomp.Subtract(inicomp).Days + 1
                            If inicomp.Year = fincomp.Year And inicomp.Month = fincomp.Month Then
                                If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), a_data) <> 1 Then

                                    .Item("dtacomp") = righecompetenza(0).Item("competenzaA")

                                End If
                            Else

                                impocompetenza = Math.Abs(ClsLeggiCampi.Leggi_Decimal(.Item("importo")))
                                curdate = inicomp
                                imposplit = impocompetenza
                                '.Item("rimuovi") = "S"
                                Do
                                    ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                    'sono nel primo mese
                                    If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                        impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                    Else
                                        If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                            'solo nell'ultimo periodo
                                            'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            impomese = Math.Round(imposplit, 2)
                                        Else
                                            'sono nel periodo centrale
                                            impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                        End If
                                    End If



                                    imposplit = Math.Round(imposplit - impomese, 2)

                                    'aggiungi riga se la data è compresa nell'intervallo richiesto
                                    If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then

                                        drp = dt.Rows.Add(.ItemArray)
                                        drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                        drp.Item("Importo") = impomese
                                        drp.Item("Rimuovi") = "N"
                                    End If
                                    .Item("rimuovi") = "S"

                                    curdate = curdate.AddMonths(1)

                                Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1

                            End If
                            ripnot = dt.Select("idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND griglia=1", "")
                            For Each rr As DataRow In ripnot
                                rr.Item("rimuovi") = "S"
                            Next
                        End If
                        If impocompetenza <> impoPn And impocompetenza = impo_riga And righecompetenza.Count > 1 Then
                            For Each rx As DataRow In righecompetenza
                                inicomp = CType(rx.Item("competenzaDa"), Date)
                                fincomp = CType(rx.Item("competenzaA"), Date)
                                ggperiodo = fincomp.Subtract(inicomp).Days + 1

                                impocompetenza = Math.Abs(ClsLeggiCampi.Leggi_Decimal(rx.Item("importo")))
                                curdate = inicomp
                                imposplit = impocompetenza
                                '.Item("rimuovi") = "S"
                                Do
                                    ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                    'sono nel primo mese
                                    If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                        impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                    Else
                                        If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                            'solo nell'ultimo periodo
                                            'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            impomese = Math.Round(imposplit, 2)
                                        Else
                                            'sono nel periodo centrale
                                            impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                        End If
                                    End If



                                    imposplit = Math.Round(imposplit - impomese, 2)

                                    'aggiungi riga se la data è compresa nell'intervallo richiesto
                                    If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then

                                        drp = dt.Rows.Add(.ItemArray)
                                        drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                        drp.Item("Importo") = impomese
                                        drp.Item("Rimuovi") = "N"
                                    End If
                                    .Item("rimuovi") = "S"

                                    curdate = curdate.AddMonths(1)

                                Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1


                            Next

                            ripnot = dt.Select("idpnota=" & idpnota.ToString & " AND conto='" & conto & "' AND griglia=1", "")
                            For Each rr As DataRow In ripnot
                                rr.Item("rimuovi") = "S"
                            Next

                        End If

                    End With
                Next
            End If



            Try
                dt = dt.Select("rimuovi<>'S'", "").CopyToDataTable
            Catch ex As Exception
                dt.Rows.Clear()
            End Try
            dt.Columns.Remove("rimuovi")

            'Dim myCls As New Cls_Esporta_Rapida_DT_Excel(dt, "espo")
            'myCls.RiempiExcel(False)


            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1

                    dr = dt.Rows(i)



                    Dim debug As Integer
                    'If dr.Item("Conto").ToString = "7030100100" And CType(dr.Item("IdpNota"), Long) = 541650 Then
                    '    debug = 1
                    'End If



                    If dr.Item("Conto").ToString.ToUpper = conto_prec.ToUpper And conto_su_griglia_competenza = True Then Continue For

                    conto_su_griglia_competenza = False

                    If dr.Item("griglia").ToString = "0" Then
                        'check se non c'è un idpnota con split griglia
                        drs = dt.Select("IdPNota=" & CType(dr.Item("IdPNota"), Long).ToString & " And Conto='" & dr.Item("Conto").ToString & "' And Griglia ='1'")
                        If drs.Count = 0 Then
                            dtpnota.Rows.Add(dr.ItemArray)
                        End If

                    Else
                        'c'era un importo>0

                        drs = dtcomp.Select("Importo>0 And IdPNota=" & CType(dr.Item("IdPNota"), Long).ToString & " And Conto='" & dr.Item("Conto").ToString & "'")
                        If drs.Count = 0 Then

                            'aggiungi riga se la data è compresa nell'intervallo richiesto
                            If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), a_data) <> 1 Then
                                dtpnota.Rows.Add(dr.ItemArray)
                            End If


                        Else
                            imporiga = CType(dr.Item("Importo"), Double)


                            conto_su_griglia_competenza = True
                            residuocontabile = 0


                            'se c'è solo la riga delle competenze (xè nella tab pnota non è presente)
                            Try
                                residuocontabile = CType(dt.Compute("SUM(Importo)", "idPNota=" & CType(dr.Item("IdPNota"), Long).ToString & " AND Conto ='" & dr.Item("Conto").ToString & "' AND Griglia='0' AND DareAvere=4980736"), Decimal)
                            Catch
                            End Try

                            Try
                                residuocontabile -= CType(dt.Compute("SUM(Importo)", "idPNota=" & CType(dr.Item("IdPNota"), Long).ToString & " AND Conto='" & dr.Item("Conto").ToString & "' AND Griglia='0' AND DareAvere=4980737"), Decimal)
                            Catch
                            End Try
                            residuocontabile = Math.Abs(residuocontabile)


                            impocompetenza = 0
                            For j% = 0 To drs.Count - 1
                                With drs(j)
                                    impocompetenzariga = CType(.Item("Importo"), Double)

                                    'agg gen 2022
                                    If impocompetenzariga >= residuocontabile Then
                                        Dim nrigheconto() As DataRow
                                        nrigheconto = dt.Select("Conto='" & ClsScriviCampi.Scrivi_Text(dr.Item("Conto")) & "' AND IdPnota=" & CType(dr.Item("IdPNota"), Long).ToString & " AND Griglia='1'")
                                        'da 22/4  >= anziché >
                                        If nrigheconto.Count >= 1 Then

                                            impocompetenza = residuocontabile
                                            inicomp = CType(.Item("competenzaDa"), Date)
                                            fincomp = CType(.Item("competenzaA"), Date)
                                            ggperiodo = fincomp.Subtract(inicomp).Days + 1
                                            If inicomp.Year = fincomp.Year And inicomp.Month = fincomp.Month Then
                                                If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(inicomp), a_data) <> 1 Then
                                                    drp = dtpnota.Rows.Add(nrigheconto(nrigheconto.Count - 1).ItemArray)
                                                    'cambia le date di competenza 
                                                    drp.Item("DtaComp") = fincomp
                                                    drp.Item("Importo") = residuocontabile

                                                End If

                                            Else
                                                curdate = inicomp
                                                imposplit = impocompetenza
                                                Do
                                                    ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                                    'sono nel primo mese
                                                    If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                                        impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                    Else
                                                        If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                                            'solo nell'ultimo periodo
                                                            'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                            impomese = Math.Round(imposplit, 2)
                                                        Else
                                                            'sono nel periodo centrale
                                                            impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                        End If
                                                    End If



                                                    imposplit = Math.Round(imposplit - impomese, 2)

                                                    'aggiungi riga se la data è compresa nell'intervallo richiesto
                                                    If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then
                                                        drp = dtpnota.Rows.Add(nrigheconto(nrigheconto.Count - 1).ItemArray)
                                                        drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                                        drp.Item("Importo") = impomese
                                                    End If


                                                    curdate = curdate.AddMonths(1)
                                                Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1

                                            End If




                                            'For q% = 0 To nrigheconto.Count - 1
                                            '    impocompetenza = CType(nrigheconto(q).Item("Importo"), Decimal)
                                            '    inicomp = CType(.Item("competenzaDa"), Date)
                                            '    fincomp = CType(.Item("competenzaA"), Date)
                                            '    ggperiodo = fincomp.Subtract(inicomp).Days + 1
                                            '    If inicomp.Year = fincomp.Year And inicomp.Month = fincomp.Month Then
                                            '        If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(nrigheconto(q).Item("DtaComp")), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(nrigheconto(q).Item("DtaComp")), a_data) <> 1 Then
                                            '            drp = dtpnota.Rows.Add(nrigheconto(q).ItemArray)
                                            '            'cambia le date di competenza 
                                            '            drp.Item("DtaComp") = fincomp

                                            '        End If

                                            '    Else
                                            '        curdate = inicomp
                                            '        imposplit = impocompetenza
                                            '        Do
                                            '            ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                            '            'sono nel primo mese
                                            '            If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                            '                impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            '            Else
                                            '                If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                            '                    'solo nell'ultimo periodo
                                            '                    'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            '                    impomese = Math.Round(imposplit, 2)
                                            '                Else
                                            '                    'sono nel periodo centrale
                                            '                    impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            '                End If
                                            '            End If



                                            '            imposplit = Math.Round(imposplit - impomese, 2)

                                            '            'aggiungi riga se la data è compresa nell'intervallo richiesto
                                            '            If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then
                                            '                drp = dtpnota.Rows.Add(nrigheconto(q).ItemArray)
                                            '                drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                            '                drp.Item("Importo") = impomese
                                            '            End If


                                            '            curdate = curdate.AddMonths(1)
                                            '        Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1

                                            '    End If
                                            'Next
                                        End If

                                        residuocontabile = 0
                                        Exit For  'la 1° riga di competenza è già maggiore o uguale della somma delle righe dell'importo di pnota
                                    End If


                                    residuocontabile = Cls_GF.CDeci(Math.Round(residuocontabile - impocompetenzariga, 2))


                                    impocompetenza = impocompetenzariga
                                    drs(j).Item("Importo") = Math.Round(CType(drs(j).Item("Importo"), Double) - impocompetenza, 2)
                                    'splitta le righe per periodo competenza
                                    inicomp = CType(.Item("competenzaDa"), Date)
                                    fincomp = CType(.Item("competenzaA"), Date)

                                    ggperiodo = fincomp.Subtract(inicomp).Days + 1
                                    If inicomp.Year = fincomp.Year And inicomp.Month = fincomp.Month Then
                                        If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), a_data) <> 1 Then
                                            drp = dtpnota.Rows.Add(dr.ItemArray)
                                            'cambia le date di competenza e l'importo
                                            drp.Item("DtaComp") = fincomp
                                            drp.Item("Importo") = impocompetenza
                                        End If

                                    Else
                                        curdate = inicomp
                                        imposplit = impocompetenza
                                        Do
                                            ggmese = Date.DaysInMonth(curdate.Year, curdate.Month)
                                            'sono nel primo mese
                                            If curdate.Month = inicomp.Month And curdate.Year = inicomp.Year Then
                                                impomese = Math.Round(impocompetenza * (ggmese - inicomp.Day + 1) / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                            Else
                                                If curdate.Month = fincomp.Month And curdate.Year = fincomp.Year Then
                                                    'solo nell'ultimo periodo
                                                    'impomese = Math.Round(imporiga * fincomp.Day / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                    impomese = Math.Round(imposplit, 2)
                                                Else
                                                    'sono nel periodo centrale
                                                    impomese = Math.Round(impocompetenza * ggmese / ggperiodo, 2, MidpointRounding.AwayFromZero)
                                                End If
                                            End If



                                            imposplit = Math.Round(imposplit - impomese, 2)

                                            'aggiungi riga se la data è compresa nell'intervallo richiesto
                                            If Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), da_data) <> 2 And Cls_GF.Confronto_Date(Cls_GF.Data_Stringa(curdate), a_data) <> 1 Then
                                                drp = dtpnota.Rows.Add(dr.ItemArray)
                                                drp.Item("DtaComp") = Cls_GF.Crea_Data(ggmese, curdate.Month, curdate.Year)
                                                drp.Item("Importo") = impomese
                                            End If


                                            curdate = curdate.AddMonths(1)
                                        Loop Until Cls_GF.Confronto_Date(Cls_GF.Crea_Data(1, curdate.Month, curdate.Year), Cls_GF.Crea_Data(1, fincomp.Month, fincomp.Year)) = 1

                                    End If


                                End With
                                If residuocontabile = 0 Then Exit For
                            Next
                            If residuocontabile > 0 Then
                                'scrivi riga di residuo del totale del conto della scrittura di Prima Nota (se date comp. ok)
                                If Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), da_data) <> 2 And Cls_GF.Confronto_Date(ClsLeggiCampi.Leggi_DateS(dr.Item("DtaComp")), a_data) <> 1 Then
                                    drp = dtpnota.Rows.Add(dr.ItemArray)
                                    drp.Item("Importo") = residuocontabile
                                End If
                            End If
                        End If

                    End If
                    conto_prec = dr.Item("Conto").ToString
                Next
            End If

        Catch
            errore_lettura = True
        End Try

        myDB.Finalizza_e_Chiudi_Connessione()

        If errore_lettura = True Then Return True


        Try
            If dtpnota.Rows.Count > 0 Then dtpnota = dtpnota.Select("", "IdPNota,riga").CopyToDataTable
        Catch
        End Try



        If salva = False Then
            Return True
        End If

        myDB = New ClsDatabase(Cls_Variabili.AZIENDA_ATTIVA, True)
        Try

            If dtpnota.Rows.Count > 0 Then
                qs = "DELETE FROM PNotaR_Appoggio WHERE idpnota=" & idpnota.ToString
                myDB.Scrivi_Query(qs)
                If myDB.Esito = True Then
                    dtpnota.Columns.Remove("griglia")
                    myDB.Inserisci_Dati_da_Datatable("PNotaR_Appoggio", dtpnota)
                End If
            End If
            dtcompetenziato = dtpnota.Copy
        Catch
        End Try
        Return myDB.Finalizza_e_Chiudi_Connessione
    End Function
End Class
