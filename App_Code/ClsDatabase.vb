Imports System.Data
Imports System.Data.SqlClient

Public Structure Struttura_Valori
    Dim v_d As String
    Dim v_s As String
    Dim v_b As Boolean
    Dim v_l As Long
    Dim v_i As Integer

    Dim quale As Integer
End Structure

Public Enum TipoOperazione
    Nessuna
    Inserimento
    Modifica
End Enum

Public Class ClsDatabase
    Public Const VUOTO$ = ""
    Public Const Sconosciuto As String = "*** SCONOSCIUTO ***"
    Public Const DIVISA_EURO As String = "EUR"
    Public Const DATAVUOTA As String = "01/01/1900"

    Public Shared versione_debug As Boolean = False
    Public Const versione_prova As Boolean = False
    Public Const abilita_comunicazione_con_Shockwave = False

    Public Const v_stringa% = 1
    Public Const v_boolean% = 2
    Public Const v_long% = 3
    Public Const v_integer% = 4
    Public Const v_date% = 5
    Public Const v_now% = 6

    Public Const TipoCampo_Inte% = 1
    Public Const TipoCampo_Long% = 2
    Public Const TipoCampo_Doub% = 3
    Public Const TipoCampo_Stri% = 4
    Public Const TipoCampo_Data% = 5
    Public Const TipoCampo_Bool% = 6
    Public Const TipoCampo_Cont% = 10

    Private maxTentativiConnessione% = 5

    Private mConnessione_MDB As SqlConnection
    Private mTransazione_MDB As SqlTransaction
    Private mEsito As Boolean

    Public Const TipoDB As Integer = TipoOLESQL

    Public Const TipoMDB As Integer = 1
    Public Const TipoMYSQL As Integer = 2
    Public Const TipoOLESQL As Integer = 3

    Public Shared DBSERVER As String = "192.168.0.106"
    Public Shared USSERVER As String = "valore"
    Public Shared PSSERVER As String = "362vat78na"
    Public Shared NOMEDB As String = "master"

    Public Shared RIFERIMENTODB As String = "master"

    Public NOMEDBFORZATO_AL_VOLO As String = ""

    Public Shared Function SUFFISSO_DB() As String
        Return "[" & Cls_Costanti.dbazienda & "].dbo."
    End Function



    Public Property Connessione_MDB As SqlConnection
        Get
            Return mConnessione_MDB
        End Get
        Set(ByVal value As SqlConnection)
            mConnessione_MDB = value
        End Set
    End Property

    Public Property transazione_MDB As SqlTransaction
        Get
            Return mTransazione_MDB
        End Get
        Set(ByVal value As SqlTransaction)
            mTransazione_MDB = value
        End Set
    End Property

    Public ReadOnly Property Esito As Boolean
        Get
            Return mEsito
        End Get
    End Property

    Public Enum TipoCampo
        Intero = 1
        InteroLungo = 2
        DoppiaPrecisione = 3
        Stringa = 4
        Data = 5
        Booleano = 6
        Contatore = 10
        Decimale = 11
        File = 12
    End Enum

    Public Enum ValoreCampo
        Stringa = 1
        Booleano = 2
        InteroLungo = 3
        Intero = 4
        Data = 5
    End Enum

#Region "Tabelle"

    Public Const AZIENDA_ESERCIZI As String = "AZESERC"

    Public Const ASSICURAZIONI_PROVVISORI As String = "ASSICURAZIONI_PROVVISORI"

    Public Const AREE_T As String = "AREE"

    Public Const AGENTI_T As String = "AGENTI"
    Public Const AGPRCART As String = "AgPrcArt"
    Public Const AGPRCCLI As String = "AgPrcCli"
    Public Const AGENTI_BUDGET_T As String = "AgBudget"

    Public Const AGGREG1 As String = "AGGREG1"
    Public Const AGGREG2 As String = "AGGREG2"
    Public Const AGGREG3 As String = "AGGREG3"
    Public Const AGGREG4 As String = "AGGREG4"
    Public Const AGGREG5 As String = "AGGREG5"

    Public Const ARTICOLI_T As String = "ARTICOLI"
    Public Const ARTBARRE As String = "ARTBARRE"
    Public Const ARTCLI_T As String = "ARTCLI"
    Public Const ARTDESCRI As String = "ARTDESCRI"
    Public Const ARTDESCRI_ING As String = "ARTDESCRI_ING"
    Public Const ARTEQUIV As String = "ARTEQUIV"
    Public Const ARTVALORE As String = "ARTVALORE"
    Public Const ARTFISCA_T As String = "ARTFISCA"
    Public Const ARTFOR As String = "ARTFOR"
    Public Const ARTFORSTO As String = "ARTFORSTO"
    Public Const ARTFORPROD As String = "ARTFORPROD"
    Public Const ARTFORSTOPROD As String = "ARTFORSTOPROD"
    Public Const ARTCLISTOPROD As String = "ARTCLISTOPROD"
    Public Const ARTINTRA As String = "ARTINTRA"
    Public Const ARTLISTI As String = "ARTLISTI"
    Public Const ARTICOLI_LOGISTICA As String = "ARTLOGISTICA"
    Public Const ARTQTA As String = "ARTQTA"
    Public Const ARTUNMIS As String = "ARTUNMIS"
    Public Const ARTNUMSERIE As String = "ARTNUMSERIE"
    Public Const ARTQTAUBI As String = "ARTQTAUBI"

    Public Const ASPETTO_T As String = "ASPETTO"
    '**************************************************************************
    Public Const BANCA_T As String = "BANCHE"
    Public Const BANCAEFF As String = "BANCHEEF"
    Public Const BANCACC As String = "BANCHECC"
    Public Const BOLLETTARI As String = "BOLLETT"
    Public Const BOLLETTARI_CANALI As String = "BOLLCAN"
    '************************************************************************
    Public Const CANALI As String = "CANALI"

    Public Const CESPITI_T As String = "CESPITI"
    Public Const CESFISC As String = "CESFISC"
    Public Const CATCESP As String = "CATCESP"
    Public Const CLASSICESP As String = "CLASSI"
    Public Const CESCDC As String = "CESCENTRI"
    Public Const CESUBIC As String = "CESUBIC"

    Public Const CAUMAG As String = "CAUMAG"

    Public Const CAUPROD As String = "CAUPROD"

    Public Const CFACCCLI As String = "CFACCCLI"
    Public Const CFACCFOR As String = "CFACCFOR"
    Public Const CFANAGRA As String = "CFANAGRA"
    Public Const CFFATCLI As String = "CFFATCLI"
    Public Const CFFATFOR As String = "CFFATFOR"
    Public Const CFPERFIS As String = "CFPERFIS"
    Public Const CFNOTE As String = "CFNOTE"
    Public Const CFSEDI As String = "CFSEDI"
    Public Const CFSALDI As String = "CFSALDI"
    Public Const CFSALDIAPP As String = "CFSALDIAPP"
    Public Const CFRIFERI As String = "CFRIFERI"
    Public Const CFCONCOM As String = "CFCONCOM"
    Public Const CATCLI As String = "CATCLI"
    Public Const CFSOLLECITI As String = "CFSOLLECITI"
    Public Const CFLEGALE As String = "CFLEGALE"
    Public Const CFDOCUMENTI As String = "CFDOCUMENTI"
    Public Const CFSTORICO As String = "CFSTORICO"
    Public Const CFLEGALETESTA As String = "CFLEGALETESTA"

    Public Const CATEGORIA_ARTICOLI_1 As String = "Articoli_Categoria1"
    Public Const CATEGORIA_ARTICOLI_2 As String = "Articoli_Categoria2"
    Public Const CATEGORIA_ARTICOLI_3 As String = "Articoli_Categoria3"
    Public Const CATEGORIA_PRODUZIONE As String = "Articoli_CatProduz"
    Public Const CATEGORIA_PROVVIGION As String = "Articoli_CatProvvi"
    Public Const CATPROVV As String = "CATPROVV"
    Public Const CONDPAG As String = "CONDPAG"
    Public Const CONTSOSP As String = "CONTISOSP"
    Public Const CAUCON As String = "CAURGGIO"
    Public Const COLORI As String = "AZCOLORI"

    Public Const COMINAVANZ As String = "COMINAVANZ"
    Public Const COMINRIGHE As String = "COMINRIGHE"
    Public Const COMINTESTA As String = "COMINTESTA"
    Public Const COMINCONSE As String = "COMINCONSE"

    Public Const COMESRIGHE As String = "COMESRIGHE"
    Public Const COMESTESTA As String = "COMESTESTA"
    Public Const COMESCONSE As String = "COMESCONSE"
    Public Const COMESIVA As String = "COMESIVA"
    Public Const COMESSPED As String = "COMESSPED"
    Public Const COMESMOVTE As String = "COMESTMOVT"
    Public Const COMESMOVRI As String = "COMESTMOVR"

    Public Const COMDAESTTESTA As String = "COMDAESTTESTA"
    Public Const COMDAESTRIGHE As String = "COMDAESTRIGHE"
    Public Const COMDAESTCOSTI As String = "COMDAESTCOSTI"

    Public Const COMMITTENTI As String = "COMMITTENTI"

    Public Const CostiProduzione As String = "COSTIPRODU"

    Public Const CONTRATTI_TESTA As String = "CONTRATTI_TESTA"
    Public Const CONTRATTI_RIGHE As String = "CONTRATTI_RIGHE"

    Public Const COM_MADRE_TESTA As String = "COMMESSE_MADRE_TESTA"
    Public Const COM_MADRE_VIAGGIO As String = "COMMESSE_MADRE_VIAGGIO"
    Public Const COM_FIGLIO_TESTA As String = "COMMESSE_FIGLIO_TESTA"
    Public Const COM_FIGLIO_RIGHE As String = "COMMESSE_FIGLIO_RIGHE"
    Public Const COM_FIGLIO_MATERIALE As String = "COMMESSE_FIGLIO_MATERIALE"
    Public Const COM_PARAMETRI As String = "COMMESSE_PARAMETRI"
    Public Const COM_TARIFFE As String = "TARIFFE"
    Public Const COM_TARIFFE_CLIENTI As String = "Clienti_Tariffe"
    Public Const COM_IMPIANTO As String = "TIPO_IMPIANTO"
    Public Const COM_MADRE_DOCUMENTI As String = "Commesse_Madre_Documenti"
    '**************************************************************************
#Region "Tabelle Centro Servizi"

    Public Const TABCS_TARIFFE As String = "TARIFFE_SOCCORSO"
    Public Const TABCS_INTERVENTI As String = "INTERVENTI"
    Public Const TABCS_INTERVENTI_RTI As String = "INTERVENTIrti"
    Public Const TABCS_INTERVENTI_TARIFFE As String = "INTERVENTITARIFFE"
    Public Const TABCS_PROPRIETARI As String = "PROPRIETARI"
    Public Const TABCS_TRASGRESSORI As String = "TRASGRESSORI"
    Public Const TABCS_VEICOLI As String = "VEICOLI"
    Public Const TABCS_SOCCORSI As String = "SOCCORSI"
    Public Const TABCS_SEQUESTRO As String = "DIZTIPOSEQUESTRO"
    Public Const TABCS_COMPETENZA As String = "solleciti_anagrafica_titolari"
    Public Const TABCS_PROVINCIACOMPETENZA As String = "dizprovinciacompetenza"
    Public Const TABCS_TIPOLOGIA As String = "soccorsitipoveicolo"
    Public Const TABCS_OPERATORI As String = "dizoperatori"
    Public Const TABCS_MOTIVO_USCITA As String = "dizmotivouscita"
    Public Const TABCS_CAUSALE_AFFIDAMENTO As String = "dizcausaleaffidamento"
    Public Const TABCS_TARIFFE_AGENZIE As String = "Tariffe_Agenzie"
    Public Const TABCS_TARIFFE_CATEGORIA_VEICOLO As String = "Tariffe_Categoria_Veicolo"
    Public Const TABCS_TARIFFE_CARRO As String = "tariffe_carro"
    Public Const TABCS_TARIFFA_FERIALE_FESTIVA As String = "tariffe_tariffa"
    Public Const TABCS_TARIFFE_UBICAZIONE_VEICOLO As String = "Tariffe_Ubicazione_Veicolo"
    Public Const TABCS_LUOGO_DEPOSITO As String = "luogodeposito"
    Public Const TABCS_TARIFFE_TIPO_INTERVENTO As String = "Tariffe_Tipo_Intervento"
    Public Const TABCS_ARCHIVIA As String = "dizarchivia"
    Public Const TABCS_STATO_FARI As String = "dizstatofari"
    Public Const TABCS_STATO_CARROZZERIA As String = "dizstatocarrozzeria"
    Public Const TABCS_STATO_MOTORE As String = "dizstatomotore"
    Public Const TABCS_STATO_PARTI As String = "dizstatoparti"
    Public Const TABCS_STATO_SELLERIA As String = "dizstatoselleria"
    Public Const TABCS_STATO_TARGA As String = "dizstatotarga"
    Public Const TABCS_TIPO_CUSTODIA As String = "diztipocustodia"
    Public Const TABCS_TIPO_INTERVENTO As String = "diztipointervento"
    Public Const TABCS_TIPO_TRASPORTO As String = "diztipotrasporto"
    Public Const TABCS_TIPO_VEICOLO As String = "diztipoveicolo"
    Public Const TABCS_MASSA As String = "dizmassa"
    Public Const TABCS_PAESE_IMMATRICOLAZIONE As String = "dizpaeseimmatricolazione"
    Public Const TABCS_CONDIZIONE_TARGA As String = "dizstatotarga"
    Public Const TABCS_RTI_TIPO_INTERVENTO As String = "diztipointervento"
    Public Const TABCS_TARIFFE_VARIABILI As String = "tariffe_variabili"
    Public Const TABCS_TARIFFE_IDS As String = "tariffe_ids"
    Public Const TABCS_DIZ_INTERVENTO_TIPO_COMPETENZA = "dizintervento"

    Public Const TABCS_AUTOMOBILI As String = "Automobili"
    Public Const TABCS_AUTO_MOVIMENTI_TESTA As String = "AutoMovTesta"
    Public Const TABCS_AUTO_MOVIMENTI_RIGHE As String = "AutoMovRighe"

#End Region

    '**************************************************************************
    Public Const DBDISTIN As String = "DBDISTIN"
    Public Const DBCOMPON As String = "DBCOMPON"
    Public Const DBMATERI As String = "DBMATER"
    Public Const DBPRODUZ As String = "DBPRODUZ"
    Public Const DBIMBALLI As String = "DBIMBALLI"
    Public Const DEPOSITI_T As String = "DEPOSITI"
    Public Const DEFPDC As String = "DEFPDC"
    Public Const DEFIVA As String = "DEFIVA"

    Public Const DOCACQTESTA As String = "DOCACQ"
    Public Const DOCACQRIGHE As String = "DOCACQRIGHE"
    Public Const DOCACQIVA As String = "DOCACQIVA"

    'Public Const SCONTRINITESTA As String = "SCONTRINI"

    Public Const DOCTESTA As String = "DOC"
    Public Const DOCNOTETESTA As String = "DOCNOTETESTA"
    Public Const DOCNOTERIGHE As String = "DOCNOTERIGHE"
    Public Const DOCRIGHE As String = "DOCRIGHE"
    Public Const DOCDETTAGLI As String = "DOCDETTAGLI"
    Public Const DOCPESI As String = "DOCPESI"
    Public Const CHIAVIPESI As String = "CHIAVIPESI"
    Public Const DOCSPED As String = "DOCSPED"
    Public Const DOCSCAD As String = "DOCSCAD"
    Public Const DOCCONT As String = "DOCCONT"
    Public Const DOCCOMM As String = "DOCCOMM"
    Public Const DOCIVA As String = "DOCIVA"
    Public Const DOCCOSTI As String = "DOCCOSTI"
    Public Const DOCRIF As String = "DOCRIF"
    Public Const DIVISE As String = "DIVISE"
    Public Const DIVFIX As String = "DIVFIX"
    '**************************************************************************
    Public Const EXTRAINCO As String = "EXTRAINCO"
    '**************************************************************************
    Public Const IMBALLI_T As String = "IMBALLI"
    Public Const INFOLG As String = "INFOLG"
    Public Const IDS As String = "IDS"
    Public Const IVA As String = "IVA"
    Public Const ISO As String = "ISOSTATI"

    '**************************************************************************
    Public Const LISTINI_T As String = "LISTINI"
    Public Const LINGUE As String = "LINGUE"
    Public Const LIVELLO1_T As String = "LIVELLO1"
    Public Const LOCKS As String = "LOCK"
    '**************************************************************************
    Public Const MACCHINE_T As String = "MACCH"
    Public Const MASTRI As String = "MASTRI"

    Public Const MDCON As String = "MDCON"
    Public Const MDCONRI As String = "MDCONRI"
    Public Const MDCONRG As String = "MDCONRG"

    Public Const MOVMAG As String = "MOVMAG"
    Public Const MOVMAGR As String = "MOVMAGR"
    Public Const MOVPROD_T As String = "MOVPROD"
    Public Const MOVPRODR As String = "MOVPRODR"
    Public Const MOVMAGF As String = "MOVMAGF"
    '**************************************************************************
    Public Const NRNONFIS As String = "NRNONFIS"
    Public Const NRDDT As String = "NRBOLLE"
    Public Const NRREG As String = "NRREG"
    Public Const NOTE_T As String = "NOTE"
    '**************************************************************************
    Public Const OCLCONT As String = "OCLCONT"
    Public Const OCLIVA As String = "OCLIVA"
    Public Const OCLNOTE As String = "OCLNOTE"
    Public Const OCLRIF As String = "OCLRIF"
    'Public Const OCLSCAD As String = "OCLSCAD"
    Public Const OCLSPED As String = "OCLSPED"
    Public Const OCLRIGHE As String = "OCLRIGHE"
    Public Const OCLTESTA As String = "OCLTESTA"
    Public Const OCLCONSE As String = "OCLCONSE"
    Public Const OCLMOVT As String = "OCLMOVT"
    Public Const OCLMOVR As String = "OCLMOVR"

    Public Const OFOCONSE As String = "OFOCONSE"
    Public Const OFOCONT As String = "OFOCONT"
    Public Const OFOIVA As String = "OFOIVA"
    Public Const OFONOTE As String = "OFONOTE"
    Public Const OFORIF As String = "OFORIF"
    Public Const OFOSPED As String = "OFOSPED"
    Public Const OFORIGHE As String = "OFORIGHE"
    Public Const OFOTESTA As String = "OFOTESTA"
    Public Const OFOMOVT As String = "OFOMOVT"
    Public Const OFOMOVR As String = "OFOMOVR"

    Public Const Operazioni As String = "OPERA"
    Public Const Operatori As String = "OPERATORI"
    '**************************************************************************
    Public Const PREDOCTESTA As String = "PREDOC"
    Public Const PREDOCRIGHE As String = "PREDOCRIGHE"

    Public Const PREOFOTESTA$ = "PREOFOTESTA"
    Public Const PREOFORIGHE$ = "PREOFORIGHE"
    Public Const PREOFOCONSE$ = "PREOFOCONSE"
    Public Const PREOFOIVA$ = "PREOFOIVA"
    Public Const PREOFOSPED$ = "PREOFOSPED"

    Public Const PREOCLTESTA$ = "PREOCLTESTA"
    Public Const PREOCLRIGHE$ = "PREOCLRIGHE"
    Public Const PREOCLCONSE$ = "PREOCLCONSE"
    Public Const PREOCLIVA$ = "PREOCLIVA"
    Public Const PREOCLSPED$ = "PREOCLSPED"

    Public Const PARTITE_TESTE As String = "Partit"
    Public Const PARTITE_RIGHE As String = "PartitR"

    Public Const PIANOCONTI As String = "PDC"
    Public Const PIANOCONTI_CODICI2 As String = "PDC_CODICI2"
    Public Const PIANOCONTI_CENTRI_COSTO As String = "CENTRI"
    Public Const PIANOCONTI_BUBGET As String = "PDCBUDGET"
    Public Const PDCSALDI As String = "PDCSALDI"
    Public Const PDCSALDIAPP As String = "PDCSALDIAPP"
    Public Const PIANOCONTICEE As String = "PDCCEE"

    Public Const PNOTA As String = "PNOTA"
    Public Const PNOTAR As String = "PNOTAR"
    Public Const PNIVA As String = "PNIVA"
    Public Const PNIVAR As String = "PNIVAR"
    Public Const PNINTRA As String = "PNINTRA"
    Public Const PNRITENUTE As String = "PNRITENUTE"

    Public Const PORTI_T As String = "PORTI"
    '**************************************************************************
    Public Const QUERY_SCADUTI As String = "QUERY_SCADUTI"
    '**************************************************************************
    Public Const REGIVA_T As String = "REGIVA"
    Public Const REGIVATO As String = "REGIVATO"
    '**************************************************************************
    Public Const RIPARTITORE As String = "RIPARTITORE"
    Public Const RIPARTITORE_RIGHE As String = "RIPARTITORE_RIGHE"
    Public Const SERVIZI_T As String = "SERVIZI"

    '**************************************************************************
    Public Const TIPO_CONTRATTO As String = "C_TipiContratto"
    Public Const TRASPORTO As String = "TRASPORTO"
    Public Const TAZIENDA As String = "AZIENDA"
    Public Const TAZISEDI As String = "AZSEDI"
    Public Const TAZI_PARAM As String = "AZPARAM"
    '**************************************************************************
    Public Const UTENTI_T As String = "AZNOMI"
    Public Const UNITA_DI_MISURA As String = "UNITA_MISURA"
    '**************************************************************************
    Public Const T_UBICAZIONI As String = "UBICAZIONI"
    Public Const VETTORI_T As String = "VETTORI"
    '**************************************************************************
    Public Const AZIENDA_MAIL As String = "AZMAIL"
    '**************************************************************************
    Public Const SOLLECITI_APPOGGIO As String = "SOLLECITI_APP"
    '**************************************************************************
    'GESTIONE VEICOLI
    Public Const VEICOLI_ANAGRAFICA$ = "Veicoli"
    Public Const VEICOLI_MARCHE$ = "VeicoliMarche"
    Public Const VEICOLI_MODELLI$ = "VeicoliModelli"
    Public Const VEICOLI_FOTO$ = "VeicoliFoto"
    Public Const VEICOLI_TIPO$ = "VeicoliTipo"
    Public Const VEICOLI_ALIMENTAZIONE$ = "VeicoliAlimentazione"
    Public Const VEICOLI_DESTINAZIONE$ = "VeicoliDestinazione"
    Public Const VEICOLI_PROVENIENZA$ = "VeicoliProvenienza"
    Public Const VEICOLI_UBICAZIONE$ = "VeicoliUbicazione"
    Public Const VEICOLI_TIPORITIRO$ = "VeicoliTipoRitiro"
    Public Const VEICOLI_TIPOACQUISTO$ = "VeicoliTipoAcquisto"
    Public Const VEICOLI_TIPOVENDITA$ = "VeicoliTipoVendita"
    Public Const VEICOLI_CANALI$ = "VeicoliCanali"
    Public Const VEICOLI_RIF$ = "VeicoliRif"
    Public Const VEICOLI_DOCACQ$ = "VeicoliDocAcq"
    Public Const VEICOLI_DOCACQRIGHE$ = "VeicoliDocAcqRighe"
    Public Const VEICOLI_OCLTESTA$ = "VeicoliOclTesta"
    Public Const VEICOLI_OCLRIGHE$ = "VeicoliOclRighe"
    Public Const VEICOLI_SERVIZI$ = "VeicoliServizi"
    Public Const VEICOLI_FISCA$ = "VeicoliFisca"
    Public Const VEICOLI_DOCVEN$ = "VeicoliDocVen"
    Public Const VEICOLI_DOCVENRIGHE$ = "VeicoliDocVenRighe"
    Public Const VEICOLI_NUMERAZIONI$ = "VeicoliNum"
    Public Const VEICOLI_PARAMETRI$ = "VeicoliParametri"
    Public Const VEICOLI_TIPOACQ_SERVIZI$ = "VeicoliTipoAcquistoServizi"
    Public Const VEICOLI_TIPOVEN_SERVIZI$ = "VeicoliTipoVenditaServizi"
    Public Const VEICOLI_DOCUMENTI$ = "VeicoliDocumenti"
    Public Const VEICOLI_MOVIMENTI$ = "VeicoliMovimenti"
    Public Const VEICOLI_DOCTRA$ = "VeicoliDocTra"
    Public Const VEICOLI_DOCTRARIGHE$ = "VeicoliDocTraRighe"
    Public Const VEICOLI_OCLACCONTI$ = "VeicoliOclAcconti"
    Public Const VEICOLI_NOTE$ = "VeicoliNote"
    Public Const VEICOLI_GARATESTA$ = "VeicoliGaraTesta"
    Public Const VEICOLI_GARARIGHE$ = "VeicoliGaraRighe"
    'sezione x sezione commerciale
    Public Const VEICOLI_CONTATTI$ = "VeicoliContatti"
    Public Const VEICOLI_PREVENTIVI_TESTA$ = "VeicoliPreOclTesta"
    Public Const VEICOLI_PREVENTIVI_RIGHE$ = "VeicoliPreOclRighe"
    Public Const VEICOLI_DETTAGLI$ = "VeicoliDettagli"
    Public Const VEICOLI_EQUIPAGGIAMENTI$ = "VeicoliEquipaggiamenti"
    Public Const VEICOLI_RIVESTIMENTI$ = "VeicoliRivestimenti"
    Public Const VEICOLI_CARROZZERIE$ = "VeicoliCarrozzerie"
    Public Const VEICOLI_CAMBI$ = "VeicoliCambi"
    Public Const VEICOLI_TRAZIONI$ = "VeicoliTrazioni"
    Public Const VEICOLI_CLASSI_EMISSIONI$ = "VeicoliClassiEmissioni"
    Public Const VEICOLI_COLORI$ = "VeicoliColori"

    '-----------------------------------------------------------------

    '**************************************************************************
    Public Const CENTRALINE_COSTI$ = "CentralineCosti"
    Public Const SERVIZI_LISTINI$ = "ServiziListini"
    Public Const SERVIZI_CONTROPARTITE$ = "ServiziCntp"
    '**************************************************************************
    Public Const PASSWORD_TESTA$ = "PsTesta"
    Public Const PASSWORD_RIGHE$ = "PsRighe"

    Public Const PNMARGINE = "PNMargine"

    Public Const MODELLO_OFFERTE_TESTA$ = "ModOffTesta"
    Public Const MODELLO_OFFERTE_RIGHE$ = "ModOffRighe"
    Public Const MODELLO_OFFERTE_PARAMETRI$ = "ModOffParam"

    Public Const ORDINI_RIFERIMENTI$ = "OrdRif"


    Public Const PAR_FATIMM$ = "Fattura"
    Public Const PAR_DOCTRA$ = "Ddt"
    Public Const PAR_NOTCRE$ = "NoteCre"
    Public Const PAR_ORDCLI$ = "OrdCli"
    Public Const PAR_ORDFOR$ = "OrdFor"
    Public Const PAR_OFFCLI$ = "OffCli"
    Public Const PAR_OFFFOR$ = "OffFor"
    Public Const PAR_COMEST$ = "Comest"
    Public Const PAR_DOCACQ$ = "DocAcq"

    Public Const TAB_POLLINI_STORICO_TESTA$ = "Mov"
    Public Const TAB_POLLINI_STORICO_RIGHE$ = "MovR"
    Public Const TAB_POLLINI_STORICO_IDS$ = "Ids"

    Public Const TAB_NAZIONI$ = "Nazioni"

    '***************************************************************************
    Public Const TAB_CENTRALINE$ = "Centraline"
    Public Const TAB_PERIFERICHE$ = "C_Periferiche"
    Public Const TAB_RAPPORTINI$ = "Rapportini"
    Public Const TAB_SETTORI$ = "C_Settori"
    Public Const TAB_PRODOTTI$ = "C_Prodotti"
    Public Const TAB_CONTRATTI_LISTINI$ = "C_Listino_Definitivo"
    Public Const TAB_CONTRATTI_STATI$ = "T_Stati"
    '***************************************************************************

    'GESTIONE CONTRATTI GENERICI
    Public Const TAB_CONTRATTI_GENERICI_TESTA$ = "CONTRATTI_TESTA"
    Public Const TAB_CONTRATTI_GENERICI_RIGHE$ = "CONTRATTI_RIGHE"
    Public Const TAB_CONTRATTI_GENERICI_SERVIZI$ = "CONTRATTI_SERVIZI"
    Public Const TAB_CONTRATTI_GENERICI_PERIODICITA$ = "CONTRATTI_PERIODICITA"
    Public Const TAB_CONTRATTI_GENERICI_DETTAGLI$ = "CONTRATTI_DETTAGLI"
    Public Const TAB_CONTRATTI_GENERICI_LAVORI$ = "CONTRATTI_LAVORI"
    Public Const TAB_CONTRATTI_GENERICI_LISTINI$ = "CONTRATTI_LISTINI"
    '***************************************************************************

    'POLLINI - VALORE SYNC
    Public Const TAB_VALORESYNC_CLIENTI$ = "clienti"
    Public Const TAB_VALORESYNC_SPEDIZIONI$ = "clienti_spedizioni"
    Public Const TAB_VALORESYNC_PAGAMENTI$ = "metodi_pagamento"
    Public Const TAB_VALORESYNC_VETTORI$ = "vettori"
    Public Const TAB_VALORESYNC_IVA$ = "iva"
    Public Const TAB_VALORESYNC_FORNITORI$ = "fornitori"

    Public Const TAB_VALORESYNC_PROVA_CLIENTI$ = "clienti_2"

    Public Const TAB_ATECO$ = "Ateco"

    '***************************************************************************
    'GESTIONE COMMESSE CONCESSIONARI
    Public Const COMMESSE_CONCESSIONARI_TIPOLOGIE$ = "ComConTipologie"
    Public Const COMMESSE_CONCESSIONARI_NUMERAZIONI$ = "ComConNumerazioni"
    Public Const COMMESSE_CONCESSIONARI_TESTA$ = "ComConTesta"
    Public Const COMMESSE_CONCESSIONARI_RIGHE$ = "ComConRighe"
    Public Const COMMESSE_CONCESSIONARI_LAVORAZIONI$ = "ComConLavorazioni"
    Public Const COMMESSE_CONCESSIONARI_MATERIALI$ = "ComConMateriali"
    Public Const COMMESSE_CONCESSIONARI_OPERAZIONI$ = "ComConOperazioni"
    Public Const COMMESSE_CONCESSIONARI_DISTINTE$ = "ComConDistinte"
    Public Const COMMESSE_CONCESSIONARI_PARAMETRI$ = "ComConParametri"
    Public Const COMMESSE_CONCESSIONARI_DISTINTE_LAVORAZIONI$ = "ComConDistintaLav"
    Public Const COMMESSE_CONCESSIONARI_RAPPORTI_TESTA$ = "ComConRapportiTesta"
    Public Const COMMESSE_CONCESSIONARI_RAPPORTI_RIGHE$ = "ComConRapportiRighe"
    Public Const COMMESSE_CONCESSIONARI_GARANZIE$ = "ComConGaranzie"
    '***************************************************************************

    Public Const TABELLA_ORDINI_CLIENTI$ = "OclTab"
    Public Const PASSWORD_AZIENDA$ = "AzPswd"

    Public Const DIPENDENTI_TESTA$ = "DipendentiTesta"
    Public Const DIPENDENTI_RIGHE$ = "DipendentiRighe"
    Public Const COSTI_STRUTTURA_TESTA$ = "CostiStrutturaTesta"
    Public Const COSTI_STRUTTURA_RIGHE$ = "CostiStrutturaRighe"

    Public Const TABELLA_LOGM$ = "LogM"
    Public Const TABELLA_AGENTI_PRC_SCONTI$ = "AgPrcSco"

    Public Const TAB_USERLOG$ = "user_logs"
    Public Const TAB_BANCHECONT$ = "BancheCont"

    Public Const TAB_CESPITI_COSTI$ = "CesCosti"

    Public Const IVA_LIQUIDAZIONI$ = "IvaLiq"


    'BUDGET
    Public Const BDGTESTA$ = "PdcBdgTesta"
    Public Const BDGAREE$ = "PdcBdgAree"
    Public Const BDGCONTI$ = "PdcBdgContiTesta"
    Public Const BDGCONTIRIGHE$ = "PdcBdgContiRighe"
    Public Const BDGAREECONTI$ = "PdcBdgAreeContiTesta"
    Public Const BDGAREECONTIRIGHE$ = "PdcBdgAreeContiRighe"
    Public Const BDGCONTICATEGORIE$ = "PdcBdgContiCategorie"
    Public Const BDGEXTRACONTABILE$ = "PdcBdgExtraContabile"

    Public Const BDGCATEGORIE$ = "PdcBdgCategorie"

    'VEICOLI-MARGINE
    Public Const VEICOLIMARGINE$ = "VeicoliMargine"
    Public Const VEICOLIDOCMARGINE$ = "VeicoliDocMargine"

    Public Const DOCFILES$ = "DocFiles"

    Public Const CFDOCRISERVATI$ = "CFDocRes"
    Public Const CFDOCAUTUTENTI$ = "CFDocUsers"

    Public Const CFSCHEDAVALUTAZIONE$ = "CFValFor"

    Public Const CESPITI_INCREMENTI$ = "CesIncr"
    Public Const CESPITI_DOCUMENTI$ = "CesDocu"
    Public Const CESPITI_FOTO$ = "CesFoto"
    Public Const CESPITI_RIFERIMENTI$ = "CesRife"

    Public Const CFSTORICO_APPROVAZIONI_FORNITORI$ = "CFStorAppr"


    Public Const VEICOLI_CATCOSTI$ = "VeicoliCatCosti"
    Public Const VEICOLI_CATRICAVI$ = "VeicoliCatRicavi"
    Public Const VEICOLI_EXTRACOSTI$ = "VeicoliExtraCosti"
    Public Const VEICOLI_EXTRARICAVI$ = "VeicoliExtraRicavi"

    'GESTIONE CASSA (Pollini)
    Public Const CASSA_CHIUSURA$ = "CassaChiusura"
    Public Const CASSA_ANAGRAFICA$ = "CassaAnag"
    Public Const CASSA_POS$ = "CassaPos"
    Public Const CASSA_SCONTRINISPEDIZIONI$ = "CassaScontriniSpedizioni"
    Public Const CASSA_BUONI$ = "CassaBuoni"
    Public Const CASSA_RESI$ = "CassaResi"
    Public Const CASSA_USCITE$ = "CassaUscite"
    Public Const CASSA_SCONTRINIPAGANTICIPATI$ = "CassaScontriniPagAnt"
    Public Const CASSA_DETTAGLI$ = "CassaDettagli"
    Public Const CASSA_ASSEGNI$ = "CassaAssegni"
    Public Const CASSA_NUOVO$ = "CassaNuovo"
    '=================================================================
    'GESTIONE MUTUI-FINANZIAMENTI
    Public Const TAB_FINANZIAMENTI$ = "Finanziamenti"
    Public Const TAB_LEASING$ = "Leasing"
    Public Const TAB_FINANZIAMENTIDOC$ = "FinanziamentiDoc"
    Public Const TAB_LEASINGDOC$ = "LeasingDoc"
    '=================================================================

    Public Const DOC_COMPETENZE$ = "DocComp"
    Public Const PNOTA_COMPETENZE$ = "PnotaComp"

    Public Const PNOTA_GESTIONALE$ = "PNotaGest"
    Public Const DOC_CASSAPREV$ = "DocPrev"
    Public Const DOC_INFO_ORDINI$ = "DocInfo"
    Public Const DOC_SAL$ = "DocSal"

    Public Const DOC_XML$ = "DocXML"
    Public Const PNOTA_XML$ = "PNotaXML"

    Public Const CFGRUPPI_TESTA$ = "CFGruppiTesta"
    Public Const CFGRUPPI_RIGHE$ = "CFGruppiRighe"

    Public Const PNOTA_DOCUMENTI$ = "PNotaDocu"
    Public Const PNOTA_ASSESTAMENTI$ = "PNAssest"

    Public Const ARTICOLI_FOTO$ = "ArtFoto"
    Public Const ARTICOLI_TIPOLOGIA$ = "ArtTipologia"

    Public Const LOG_IMPORTAZIONE_POLLINI$ = "LogImportazioniPollini"
    Public Const VEICOLI_CERTIFICATI_ROTTAMAZIONE$ = "VeicoliCertRott"
    Public Const LOG_OPERAZIONI_BACKGROUND$ = "LogOperazioniBackground"

    Public Const DATAXML$ = "DataXML" 'tabella dei dati delle fatture scaricate dal portale

    Public Const VOUCHER_ELETTRONICI$ = "Voucher"

    Public Const FT_RICEVUTE_EXPO$ = "FtRicExpo"
    Public Const FT_EMESSE_EXPO$ = "FtEmeExpo"

    Public Const ORDINI_PAGAMENTO_TESTA$ = "OrdiniPagam"
    Public Const ORDINI_PAGAMENTO_CONTI$ = "OrdiniPagamCont"
    Public Const ORDINI_PAGAMENTO_DOC$ = "OrdiniPagamDoc"

    Public Const SCHEDA_OPERATORI$ = "SchedeOperatori"
    Public Const AUTOMEZZI_ANAGRAFICA$ = "AutomezziAnag"
    Public Const AUTOMEZZI_DOCUMENTI$ = "AutomezziDoc"
    Public Const DIPENDENTI_DOC$ = "DipendentiDoc"

    Public Const AUTOMEZZI_DIPENDENTI$ = "AutomezziDip"
    Public Const LOCAZIONE_CONTRATTI$ = "ContrattiLocazione"
    Public Const CESPITI_CONTRATTI$ = "CesContr"


    Public Const CASSA_TENTATAVENDITA$ = "CassaTentVendita"
    Public Const CASSA_PARTNERS$ = "CassaPartners"
    'SCONTRINI
    Public Const SCONTRINI_TESTA$ = "ScontriniTesta"
    Public Const SCONTRINI_RIGHE$ = "ScontriniRighe"
    Public Const SCONTRINI_PAGAMENTO$ = "ScontriniPagam"
    Public Const POS_ANAGRAFICA$ = "PosAnag"
    Public Const CASSA_REPARTI$ = "CassaReparti"
    '-------------------------------------------
    Public Const DIPENDENTI_PRESENZE$ = "DipendentiPresenze"
    'Public Const DIPENDENTI_AREE$ = "DipendentiAree"
    Public Const DIPENDENTI_OREDETT$ = "DipendentiOreDettaglio"

    'CENTRO SERVIZI -Rimozioni
    Public Const RIMOZIONI_RTI$ = "inte"

    'ORDINI DI PRODUZIONE
    Public Const ORDINI_PRODUZIONE_TESTA$ = "OrdProdTesta"
    Public Const ORDINI_PRODUZIONE_LAVOR$ = "OrdProdLavor"
    Public Const ORDINI_PRODUZIONE_RIFER$ = "OrdProdRif"

    Public Const DOCUMENTI_RESI_CLIENTE$ = "DocResi"

    Public Const DB_SCHEDE_PRODUZIONE$ = "DBSchede"

    Public Const PNOTARIGHE_APPOGGIO$ = "PNotaR_Appoggio"

    Public Const CES_STORNOFONDI$ = "CesStornoFondi"

    Public Const SCONTRINI_CONTA$ = "ScontriniConta"
    Public Const SCONTRINI_REPARTI$ = "ScontriniReparti"
    Public Const SCONTRINI_FISCA$ = "ScontriniFisca"

#End Region


    Private Sub Parametri_Da_Versione()
        Select Case Cls_Variabili.VERSIONE

            Case "multi", "multiprotexion"
                PSSERVER = "pr0t3ct2008"
                USSERVER = "sa"
                RIFERIMENTODB = "master"
                DBSERVER = "192.168.92.113"
            Case "pollini"
                PSSERVER = "362vat78na"
                USSERVER = "sa"
                RIFERIMENTODB = "master"
                DBSERVER = "192.168.0.106"
                'Case Else
                '    PSSERVER = "362vat78na"
                '    USSERVER = "sa"
                '    RIFERIMENTODB = "master"
                '    DBSERVER = "."
        End Select
    End Sub

    Private Function Stringa_Connessione() As String

        Parametri_Da_Versione()

        If Not Cls_GF.Vuoto(NOMEDBFORZATO_AL_VOLO) Then
            If versione_debug = True Then
                Return "Server=CORRADO-PC24\CORRADOPC" &
                               ";Database=" & NOMEDBFORZATO_AL_VOLO &
                               ";User ID=sa" &
                               ";Password=362vat78na" & ";TrustServerCertificate=True"


                'Return "Provider=SQLOLEDB;Data Source=CORRADO-PC24\CORRADOPC;Persist Security Info=True;Initial Catalog=" & NOMEDBFORZATO_AL_VOLO & ";User ID=sa;Password=362vat78na"
            Else
                Return "Server=" & DBSERVER &
                               ";Database=" & NOMEDBFORZATO_AL_VOLO &
                               ";User ID=" & USSERVER &
                               ";Password=" & PSSERVER & ";TrustServerCertificate=True"
                'Return "Provider=SQLOLEDB.1;Password=" & PSSERVER & ";Persist Security Info=True;User ID=" & USSERVER & ";Initial Catalog=" & NOMEDBFORZATO_AL_VOLO & ";Data Source=" & DBSERVER
            End If
        End If

        If versione_debug = True Then
            Return "Server=CORRADO-PC24\CORRADOPC" &
                               ";Database=" & RIFERIMENTODB &
                               ";User ID=sa" &
                               ";Password=362vat78na" & ";TrustServerCertificate=True"



        Else
            Return "Server=" & DBSERVER &
                               ";Database=" & RIFERIMENTODB &
                               ";User ID=" & USSERVER &
                               ";Password=" & PSSERVER & ";TrustServerCertificate=True"

        End If



        'If Not Cls_GF.Vuoto(NOMEDBFORZATO_AL_VOLO) Then
        '    If versione_debug = True Then
        '        Return "Provider=SQLOLEDB;Data Source=CORRADO-PC24\CORRADOPC;Persist Security Info=True;Initial Catalog=" & NOMEDBFORZATO_AL_VOLO & ";User ID=sa;Password=362vat78na"
        '    Else

        '        Return "Provider=SQLOLEDB.1;Password=" & PSSERVER & ";Persist Security Info=True;User ID=" & USSERVER & ";Initial Catalog=" & NOMEDBFORZATO_AL_VOLO & ";Data Source=" & DBSERVER
        '    End If
        'End If


        'Dim qualeDB As String
        'If versione_debug = True Then
        '    Return "Provider=SQLOLEDB;Data Source=CORRADO-PC24\CORRADOPC;Persist Security Info=True;Initial Catalog=" & RIFERIMENTODB & ";User ID=sa;Password=362vat78na"
        'Else
        '    qualeDB = RIFERIMENTODB
        '    If RIFERIMENTODB.ToLower = "pollini" And Cls_Variabili.EmissioneFtPolliniWebs = True And Cls_Variabili.UtilizzaDBProvaPollini = True Then
        '        qualeDB = "PolliniProva"
        '    End If
        '    Return "Provider=SQLOLEDB.1;Password=" & PSSERVER & ";Persist Security Info=True;User ID=" & USSERVER & ";Initial Catalog=" & qualeDB & ";Data Source=" & DBSERVER
        'End If



    End Function



    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, Optional ByVal campo_autoincrementale$ = "") As String
        Dim queryString As String
        Dim j%
        Dim indice_autoincrementale As Integer = -1
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then

            queryString = "INSERT INTO " & tabella & " ("

            For j = 0 To numero_campi - 1
                If campi(j) = campo_autoincrementale Then
                    indice_autoincrementale = j
                    Continue For
                End If
                queryString = queryString & "" & campi(j) & " "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                If j = indice_autoincrementale Then Continue For
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE " & tabella & " SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 Then
                    Select Case valori(j).quale
                        'Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & ClsScriviCampi.Scrivi_Text(valori(j).v_s) & "' " ' stringa
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, Optional ByVal campo_autoincrementale$ = "") As String
        Dim queryString As String
        Dim j%
        Dim indice_autoincrementale As Integer = -1
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO " & tabella & " ("

            For j = 0 To numero_campi - 1
                If campi(j) = campo_autoincrementale Then
                    indice_autoincrementale = j
                    Continue For
                End If
                queryString = queryString & "" & campi(j) & " "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                If j = indice_autoincrementale Then Continue For
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE " & tabella & " SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 Then
                    Select Case valori(j).quale
                        'Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & ClsScriviCampi.Scrivi_Text(valori(j).v_s) & "' " ' stringa
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Function Prepara_Querystring_SQL(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%, Optional ByVal campo_autoincrementale$ = "") As String
        Dim queryString As String
        Dim j%
        Dim indice_autoincrementale As Integer = -1
        Correggi_Campi_Nomi_Riservati_SQL(numero_campi, campi)
        queryString = ""
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Inserimento Then
            queryString = "INSERT INTO " & tabella & " ("

            For j = 0 To numero_campi - 1
                If campi(j) = campo_autoincrementale Then
                    indice_autoincrementale = j
                    Continue For
                End If
                queryString = queryString & "" & campi(j) & " "
                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & ") "
            Next j

            queryString = queryString & " VALUES ("

            For j = 0 To numero_campi - 1
                If j = indice_autoincrementale Then Continue For
                Select Case valori(j).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & "'" & valori(j).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " '" & valori(j).v_b & "' "  ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " " & valori(j).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " " & valori(j).v_i & " "  ' integer
                    Case ClsDatabase.v_date : queryString = queryString & "'" & valori(j).v_d & "' " ' date
                End Select

                If j < numero_campi - 1 Then queryString = queryString & ", " Else queryString = queryString & "); "
            Next j

        End If
        '**************************************************************************************************************
        If tipo_salvataggio = TipoOperazione.Modifica Then
            queryString = "UPDATE " & tabella & " SET "

            For j = 0 To numero_campi - 1
                If j <> numero_campo_id And j <> numero_campo_id2 And j <> numero_campo_id3 And j <> numero_campo_id4 Then
                    Select Case valori(j).quale
                        Case ClsDatabase.v_stringa : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_s & "' " ' stringa
                        Case ClsDatabase.v_boolean : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_b & "' " ' boolean
                        Case ClsDatabase.v_long : queryString = queryString & " " & campi(j) & " =" & valori(j).v_l & " "  ' long 
                        Case ClsDatabase.v_integer : queryString = queryString & " " & campi(j) & " =" & valori(j).v_i & " "  ' integer
                        Case ClsDatabase.v_date : queryString = queryString & " " & campi(j) & " ='" & valori(j).v_d & "' "  ' date
                    End Select
                    If j < numero_campi - 1 Then queryString = queryString & ", "
                End If
            Next j

            Select Case valori(numero_campo_id).quale
                Case ClsDatabase.v_stringa : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_s & "' " ' stringa
                Case ClsDatabase.v_boolean : queryString = queryString & "WHERE " & campi(numero_campo_id) & "='" & valori(numero_campo_id).v_b & "' " ' boolean
                Case ClsDatabase.v_long : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_l & " "  ' long 
                Case ClsDatabase.v_integer : queryString = queryString & "WHERE " & campi(numero_campo_id) & "=" & valori(numero_campo_id).v_i & " " ' integer
            End Select

            If numero_campo_id2 <> -1 Then
                Select Case valori(numero_campo_id2).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id2) & "='" & valori(numero_campo_id2).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id2) & "=" & valori(numero_campo_id2).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id3 <> -1 Then
                Select Case valori(numero_campo_id3).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id3) & "='" & valori(numero_campo_id3).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id3) & "=" & valori(numero_campo_id3).v_i & " " ' integer
                End Select
            End If

            If numero_campo_id4 <> -1 Then
                Select Case valori(numero_campo_id4).quale
                    Case ClsDatabase.v_stringa : queryString = queryString & " AND " & campi(numero_campo_id4) & "='" & valori(numero_campo_id4).v_s & "' " ' stringa
                    Case ClsDatabase.v_boolean : queryString = queryString & " AND " & campi(numero_campo_id4) & "='" & valori(numero_campo_id4).v_b & "' " ' boolean
                    Case ClsDatabase.v_long : queryString = queryString & " AND " & campi(numero_campo_id4) & "=" & valori(numero_campo_id4).v_l & " "  ' long 
                    Case ClsDatabase.v_integer : queryString = queryString & " AND " & campi(numero_campo_id4) & "=" & valori(numero_campo_id4).v_i & " " ' integer
                End Select
            End If
            ' queryString = queryString & "; "
        End If

        Return queryString
    End Function

    Public Shared Sub Correggi_Campi_Nomi_Riservati_SQL(ByVal numero_campi As Integer, ByRef campi() As String)

        If numero_campi > 0 Then
            For i% = 0 To numero_campi - 1
                Try
                    If campi(i).ToLower = "file" Then campi(i) = "[" & campi(i) & "]"
                Catch
                End Try
            Next

        End If
    End Sub

    Private Function Connettiti() As Boolean
        Dim passato As Boolean
        Dim conta%
        Dim tentativi%
        tentativi = maxTentativiConnessione
        conta = 0
        passato = False
        Do While passato = False
            If conta >= tentativi Then Return False
            Try
                mConnessione_MDB.Open()
                passato = True
            Catch
                conta += 1
                passato = False
                System.Threading.Thread.Sleep(100)
            End Try
        Loop
        Return True
    End Function

    Public Function Leggi_Query(ByVal qs As String) As DataTable
        Cls_Variabili.ERRORE_QUERY = ""
        Dim dt As New DataTable
        Dim ds As New DataSet
        Dim da As SqlDataAdapter
        Dim cmd As SqlCommand
        qs = Correggi_Query_per_Valori_Boolean(qs)
        If mConnessione_MDB.State = ConnectionState.Open Then
            Try
                cmd = New SqlCommand(qs, mConnessione_MDB)
                cmd.CommandTimeout = 120
                If mTransazione_MDB Is Nothing = False Then cmd.Transaction = mTransazione_MDB
                da = New SqlDataAdapter(cmd)
                da.Fill(ds, "Tabella")
                dt = ds.Tables(0)

            Catch e As SqlException
                Cls_FileLog.Scrivi("errore lettura query: " & qs & " - " & e.Message.ToString)
                dt = Nothing
                Cls_Variabili.ERRORE_QUERY = "qs " & e.Message.ToLower


            Catch eg As Exception
                Cls_FileLog.Scrivi("errore lettura query: " & qs & " - " & eg.Message.ToString)
                dt = Nothing

            End Try
        End If
        Return dt

    End Function

    Public Shared Function Correggi_Query_per_Valori_Boolean(ByVal qstr As String) As String
        Dim ret As String
        ret = qstr
        ret = ret.Replace("=false", "='False'")
        ret = ret.Replace("=true", "='True'")
        ret = ret.Replace("= false", "= 'False'")
        ret = ret.Replace("= true", "= 'True'")
        ret = ret.Replace("<>false", "<>'False'")
        ret = ret.Replace("<>true", "<>'True'")
        ret = ret.Replace("<> false", "<>'False'")
        ret = ret.Replace("<> true", "<>'True'")
        '...
        ret = ret.Replace("=False", "='False'")
        ret = ret.Replace("=True", "='True'")
        ret = ret.Replace("= False", "= 'False'")
        ret = ret.Replace("= True", "= 'True'")
        ret = ret.Replace("<>False", "<>'False'")
        ret = ret.Replace("<>True", "<>'True'")
        ret = ret.Replace("<> False", "<>'False'")
        ret = ret.Replace("<> True", "<>'True'")
        '...
        ret = ret.Replace("=FALSE", "='False'")
        ret = ret.Replace("=TRUE", "='True'")
        ret = ret.Replace("= FALSE", "= 'False'")
        ret = ret.Replace("= TRUE", "= 'True'")
        ret = ret.Replace("<>FALSE", "<>'False'")
        ret = ret.Replace("<>TRUE", "<>'True'")
        ret = ret.Replace("<> FALSE", "<>'False'")
        ret = ret.Replace("<> TRUE", "<>'True'")
        ret = ret.Replace(",True", ",'True'")
        ret = ret.Replace(",False", ",'False'")
        ret = ret.Replace(",true", ",'true'")
        ret = ret.Replace(",false", ",'false'")
        Return ret
    End Function

    Public Shared Function Correggi_Query_x_mySQL(ByVal qstr As String) As String
        Dim ret As String
        ret = qstr
        ret = ret.Replace("[", "`")
        ret = ret.Replace("]", "`")
        Return ret
    End Function

    Public Sub Scrivi_Query(ByVal qs As String)
        Cls_Variabili.ERRORE_QUERY = ""
        qs = Correggi_Query_per_Valori_Boolean(qs)

        If mConnessione_MDB.State = ConnectionState.Open Then
            Dim command As New SqlCommand(qs, mConnessione_MDB)
            command.CommandTimeout = 180
            If mTransazione_MDB Is Nothing = False Then command.Transaction = mTransazione_MDB
            Try
                command.ExecuteNonQuery()
                command = Nothing
                mEsito = True
            Catch e As SqlException
                mEsito = False

                If mTransazione_MDB Is Nothing = False Then Annulla_Transazione_Mdb()
                Cls_Variabili.ERRORE_QUERY = "qs " & e.Message.ToLower
                Cls_FileLog.Scrivi("errore query: " & qs & "-" & e.Message.ToString)
            Catch eg As Exception
                mEsito = False

                If mTransazione_MDB Is Nothing = False Then Annulla_Transazione_Mdb()
                Cls_FileLog.Scrivi("errore query: " & qs & "-" & eg.Message.ToString)
            End Try


        End If
    End Sub

    Public Sub New()

    End Sub

    Public Sub New(ByVal nome_forzato As String, ByVal gestisci_transaction As Boolean)
        NOMEDBFORZATO_AL_VOLO = nome_forzato
        If Not Cls_GF.Vuoto(nome_forzato) Then Cls_Costanti.dbazienda = nome_forzato
        If gestisci_transaction = True Then Apri_Connessione() Else Apri_Connessione(Nothing)
    End Sub

    Public Sub New(ByVal gestisci_transaction As Boolean, Optional ByVal apri_db_azienda_attiva As Boolean = False)
        Try
            If apri_db_azienda_attiva = True And Not Cls_GF.Vuoto(Cls_Variabili.AZIENDA_ATTIVA) Then
                RIFERIMENTODB = Cls_Variabili.AZIENDA_ATTIVA
            End If
        Catch ex As Exception

        End Try
        If gestisci_transaction = True Then Apri_Connessione() Else Apri_Connessione(Nothing)
    End Sub

    Public Sub Apri_Connessione_Uncommitted()
        Dim connessione_aperta As Boolean
        mConnessione_MDB = New SqlConnection
        mConnessione_MDB.ConnectionString = Stringa_Connessione()
        If mConnessione_MDB.State <> Data.ConnectionState.Open Then
            connessione_aperta = Connettiti()
        Else
            If mConnessione_MDB.State = Data.ConnectionState.Open Then connessione_aperta = True
        End If

        If connessione_aperta = True Then
            If mConnessione_MDB.State = Data.ConnectionState.Open Then
                mTransazione_MDB = mConnessione_MDB.BeginTransaction(Data.IsolationLevel.ReadUncommitted)
            Else
                mTransazione_MDB = Nothing
            End If
        Else

        End If

    End Sub

    Private Sub Apri_Connessione(Optional ByVal TransIsolationLevel As Data.IsolationLevel = Data.IsolationLevel.ReadCommitted)
        Dim connessione_aperta As Boolean
        mConnessione_MDB = New SqlConnection
        mConnessione_MDB.ConnectionString = Stringa_Connessione()
        'Cls_FileLog.Scrivi(mConnessione_MDB.ConnectionString)
        If mConnessione_MDB.State <> Data.ConnectionState.Open Then
            connessione_aperta = Connettiti()
        Else
            If mConnessione_MDB.State = Data.ConnectionState.Open Then connessione_aperta = True
        End If

        If connessione_aperta = True Then
            If mConnessione_MDB.State = Data.ConnectionState.Open And TransIsolationLevel <> Nothing Then
                mTransazione_MDB = mConnessione_MDB.BeginTransaction(TransIsolationLevel)
            Else
                mTransazione_MDB = Nothing
            End If
        Else

        End If

    End Sub

    Public Function Finalizza_e_Chiudi_Connessione() As Boolean
        If Me Is Nothing Then Return False
        Return Finalizza_e_Chiudi_Connessione_Mdb()

    End Function

    Private Sub Annulla_Transazione_Mdb()
        mEsito = False
        Try
            If mTransazione_MDB Is Nothing = False Then mTransazione_MDB.Rollback()
        Catch ex As Exception
            If Not mTransazione_MDB.Connection Is Nothing Then

            End If
        End Try
    End Sub

    Private Function Finalizza_e_Chiudi_Connessione_Mdb() As Boolean
        Dim ret As Boolean = False
        If mConnessione_MDB.State = Data.ConnectionState.Open Then
            If mTransazione_MDB Is Nothing = False Then
                If mEsito = True Then
                    Try
                        mTransazione_MDB.Commit()
                        ret = True
                    Catch
                        Annulla_Transazione_Mdb()
                        ret = False
                    Finally
                        mConnessione_MDB.Close()
                    End Try
                Else
                    ret = False
                    mConnessione_MDB.Close()
                End If
            Else
                ret = mEsito
                mConnessione_MDB.Close()
            End If
        End If
        Return ret
    End Function

    Public Function Ritorna_Ultimo_ID_intero(ByVal tabella As String, ByVal campo As String) As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella
        Try
            dt = Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item(0))
            Else
                ret = 0
            End If
        Catch
            ret = -1
        End Try
        Return ret
    End Function

    Public Function Ritorna_Ultimo_ID_int(ByVal tabella As String, ByVal campo As String, campo_id2 As String, valore_campoid2 As Integer) As Integer
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Integer
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella & " WHERE " & campo_id2 & "=" & valore_campoid2.ToString
        Try
            dt = Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item(0))
            Else
                ret = 0
            End If
        Catch
            ret = -1
        End Try
        Return ret
    End Function

    Public Function Ritorna_Ultimo_ID_long(ByVal tabella As String, ByVal campo As String) As Long
        Dim qs As String
        Dim dt As DataTable
        Dim ret As Long
        qs = "SELECT max(" & campo & ") AS MaxID FROM " & tabella
        Try
            dt = Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Long(dt.Rows(0).Item(0))
            Else
                ret = 0
            End If
        Catch
            ret = -1
        End Try
        Return ret
    End Function






    Public Shared Function Componi_Str_Query_Filtro(ByVal campi_filtro() As String, ByVal testo_filtro$) As String
        Dim parole() As String
        Dim ret As String
        Dim numero_campi_in_cui_cercare As Integer
        parole = testo_filtro.Split(" "c)

        numero_campi_in_cui_cercare = campi_filtro.Length
        If parole.Length = 0 Then Return String.Empty
        ret = String.Empty
        For i% = 0 To parole.Length - 1
            parole(i) = parole(i).Replace("'", "''")
            If i = 0 Then ret &= " (" Else ret &= " AND ("
            For k% = 0 To campi_filtro.Length - 1
                ret &= campi_filtro(k) & " like '%" & parole(i) & "%'"
                If k < (numero_campi_in_cui_cercare - 1) Then ret &= " OR " Else ret &= ") "
            Next k
        Next i
        Return ret
    End Function

    Public Shared Function Valore_Gia_Presente_in_DB(ByRef myDB As ClsDatabase, ByVal tabella$, ByVal campo$, ByVal valore$) As Boolean
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & " = '" & ClsScriviCampi.Scrivi_Text(valore) & "'"
        dt = myDB.Leggi_Query(qs)
        Try
            If dt.Rows.Count > 0 Then Return True Else Return False
        Catch
            Return False
        End Try
    End Function

    Public Shared Function Valore_Gia_Presente_in_DB(ByRef myDB As ClsDatabase, ByVal tabella$, ByVal campo$, ByVal valore&) As Boolean
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & " = " & valore.ToString
        dt = myDB.Leggi_Query(qs)
        Try
            If dt.Rows.Count > 0 Then Return True Else Return False
        Catch
            Return False
        End Try
    End Function

    Public Shared Function Valore_Gia_Presente_in_DB(ByRef myDB As ClsDatabase, ByVal tabella$, ByVal campo$, ByVal valore$, ByVal campo2$, ByVal valore2%) As Boolean
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & " = '" & ClsScriviCampi.Scrivi_Text(valore) & "' AND " & campo2 & " = " & valore2.ToString
        dt = myDB.Leggi_Query(qs)
        Try
            If dt.Rows.Count > 0 Then Return True Else Return False
        Catch
            Return False
        End Try
    End Function

    Public Shared Function Valore_Gia_Presente_in_DB(ByRef myDB As ClsDatabase, ByVal tabella$, ByVal campo$, ByVal valore$, ByVal campo2$, ByVal valore2&) As Boolean
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & " = '" & ClsScriviCampi.Scrivi_Text(valore) & "' AND " & campo2 & " = " & valore2.ToString
        dt = myDB.Leggi_Query(qs)
        Try
            If dt.Rows.Count > 0 Then Return True Else Return False
        Catch
            Return False
        End Try
    End Function

    Public Shared Function Valore_Gia_Presente_in_DB(ByRef myDB As ClsDatabase, ByVal tabella$, ByVal campo$, ByVal valore$, ByVal campo2$, ByVal valore2$) As Boolean
        Dim dt As DataTable
        Dim qs As String
        qs = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & " = '" & ClsScriviCampi.Scrivi_Text(valore) & "' AND " & campo2 & " = '" & ClsScriviCampi.Scrivi_Text(valore2) & "' "
        dt = myDB.Leggi_Query(qs)
        Try
            If dt.Rows.Count > 0 Then Return True Else Return False
        Catch
            Return False
        End Try
    End Function

    Public Shared Function Genera_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, ByVal numero_campo_id4%, Optional ByVal campo_autoincrementale$ = "") As String
        Return Prepara_Querystring_SQL(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3, numero_campo_id4, campo_autoincrementale)
    End Function

    Public Shared Function Genera_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, Optional ByVal campo_autoincrementale$ = "") As String
        Return Prepara_Querystring_SQL(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, campo_autoincrementale)
    End Function
    Public Shared Function Genera_Querystring(ByVal tabella$, ByVal tipo_salvataggio%, ByVal numero_campi%, ByVal valori() As Struttura_Valori, ByVal campi() As String, ByVal numero_campo_id%, ByVal numero_campo_id2%, ByVal numero_campo_id3%, Optional ByVal campo_autoincrementale$ = "") As String
        Return Prepara_Querystring_SQL(tabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2, numero_campo_id3, campo_autoincrementale)
    End Function

    Public Function Recupera_Valore_da_DB(ByVal tabella$, ByVal campo_filtro$, ByVal valore_filtro$, ByVal tipocampo_filtro As TipoCampo, ByVal campo_da_ritornare$) As Object



        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT " & campo_da_ritornare & " FROM " & SUFFISSO_DB() & tabella & " WHERE " & campo_filtro & " = "
        Select Case tipocampo_filtro
            Case TipoCampo.Intero, TipoCampo.InteroLungo, TipoCampo.Booleano
                qs &= valore_filtro & " "
            Case TipoCampo.Stringa
                qs &= "'" & ClsScriviCampi.Scrivi_Text(valore_filtro) & "' "
            Case TipoCampo.Data
                qs &= Cls_GF.Scrivi_Data_Query(Me, valore_filtro) & " "
            Case TipoCampo.Decimale
                qs &= "'" & ClsScriviCampi.Scrivi_Double(valore_filtro) & "' "
        End Select
        dt = Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Return dt.Rows(0).Item(0)
        Else
            Return Nothing
        End If
    End Function

    Public Sub Svuota_Tabella_Trans(ByVal tabella$)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella
            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Cancella_Tabella_Trans(ByVal tabella$)
        Dim qs As String
        Try
            If ClsDatabase.TipoDB <> ClsDatabase.TipoMYSQL Then
                qs = "DROP TABLE " & tabella
            Else
                qs = "DROP TABLE `" & tabella & "`"
            End If


            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' "

            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo&)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "=" & valore_campo & " "

            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$, ByVal campo2$, ByVal valore_campo2%)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' AND " & campo2 & "=" & valore_campo2.ToString

            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo$, ByVal campo2$, ByVal valore_campo2&)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "='" & valore_campo & "' AND " & campo2 & "=" & valore_campo2.ToString
            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Elimina_Record_Trans(ByVal tabella$, ByVal campo$, ByVal valore_campo&, ByVal campo2$, ByVal valore_campo2%)
        Dim qs As String
        Try
            qs = "DELETE FROM " & tabella & " WHERE " & campo & "=" & valore_campo & " AND " & campo2 & "=" & valore_campo2.ToString
            Scrivi_Query(qs)
        Catch
        End Try
    End Sub

    Public Sub Inserisci_Dati_da_Datatable(ByVal tabella$, ByVal dt As DataTable)
        If String.IsNullOrEmpty(tabella) Then Exit Sub
        If dt.Rows.Count = 0 Then Exit Sub

        Dim qs As String
        For j% = 0 To dt.Rows.Count - 1
            qs = "INSERT INTO " & tabella & " ("
            For i% = 0 To dt.Columns.Count - 1
                With dt.Columns(i)
                    If i > 0 Then qs &= ","
                    qs &= "[" & .ColumnName & "] "
                End With
            Next
            qs &= ")"
            qs &= " VALUES("
            For i% = 0 To dt.Columns.Count - 1
                If i > 0 Then qs &= ","
                With dt.Columns(i)
                    If .DataType Is Type.GetType("System.String") Then
                        qs &= "'" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dt.Rows(j).Item(i))) & "'"
                    Else
                        If .DataType Is Type.GetType("System.Int16") Or .DataType Is Type.GetType("System.Int32") Or .DataType Is Type.GetType("System.Int64") Or .DataType Is Type.GetType("System.UInt16") Or .DataType Is Type.GetType("System.UInt32") Or .DataType Is Type.GetType("System.UInt64") Then
                            qs &= "" & ClsLeggiCampi.Leggi_InteS(dt.Rows(j).Item(i)) & ""
                        Else
                            If .DataType Is Type.GetType("System.Boolean") Then
                                qs &= "'" & ClsLeggiCampi.Leggi_Bool(dt.Rows(j).Item(i)).ToString & "'"
                            Else
                                If .DataType Is Type.GetType("System.Double") Or .DataType Is Type.GetType("System.Decimal") Then
                                    qs &= Cls_GF.Scrivi_Double_Query(Me, ClsLeggiCampi.Leggi_Ddouble(dt.Rows(j).Item(i))) & ""
                                Else
                                    If .DataType Is Type.GetType("System.DateTime") Then
                                        qs &= Cls_GF.Scrivi_Data_Query(Me, ClsLeggiCampi.Leggi_DateS(dt.Rows(j).Item(i))) & ""
                                    Else
                                        qs &= "'" & ClsScriviCampi.Scrivi_Text(ClsLeggiCampi.Leggi_Text(dt.Rows(j).Item(i))) & "'"
                                    End If
                                End If
                            End If

                        End If


                    End If

                End With
            Next
            qs &= ")"
            Scrivi_Query(qs)
            If mEsito = False Then Exit Sub
        Next j
    End Sub
End Class
