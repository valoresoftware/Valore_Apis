Imports System.Data
Public Class Cls_Costanti
    Public Const CONST_CLIENTE& = 3211264
    Public Const Car_ESCAPE$ = "^"
    Public Shared dbazienda$ = "Pollini"

    Public Shared versioneAzienda$ = "pollini"

    Public Const Intestazione_Programma$ = "Valore Azienda"

    Public Const Form_Apertura_Standard% = 1
    Public Const Form_Apertura_Remoto% = 2
    Public Const Form_Apertura_Stampa% = 3
    Public Const Form_Apertura_Manutenzione% = 4
    Public Const Form_Apertura_Creazione_PDF% = 5
    Public Const Form_Apertura_Solo_Inserimento% = 6
    Public Const Form_Apertura_Visualizzazione_PDF% = 7
    Public Const Form_Apertura_Ricalcolo_Totali_Singolo% = 8
    Public Const Form_Apertura_Crea_Documento% = 9
    Public Const Form_Apertura_Nuovo_da_Esterno% = 10
    Public Const Form_Apertura_Singolo_Remoto% = 11
    Public Const Form_Apertura_Eliminazione% = 12
    Public Const Form_Apertura_Backup_Iparts% = 13 'per Pollini sync
    Public Const Form_Apertura_per_Inserimento_Volante% = 14
    Public Const Form_Apertura_Creazione_Modifica_da_Esterno% = 15


    Public Const Stringa_Fine_Blocco$ = "---"
    Public Const SERVER_MYSQL_MULTIPROTEXION$ = "94.177.167.5"

    Public Const FILE_INI$ = "user.ini"

    Public Const TAB_FATDIFFERITA$ = "FATDIFFERITA"


    Public Const OPERAZIONE_BACKGROUND_CONTABILIZZAZIONE As Integer = 10001
    Public Const OPERAZIONE_BACKGROUND_INVIOFATTURE As Integer = 10002

    Public Shared tipo_database_versione As Integer
    Public Shared versione As Integer = 0
    Public Shared versione_Multimedia% = 1
    Public Shared versione_Pollini% = 2
    Public Shared versione_Pollini_Brescia% = 3
    Public Shared versione_Pollini_Capriolo% = 4
    Public Shared versione_Pollini_CentroServizi% = 5
    Public Shared versione_Pollini_Mantova% = 22
    Public Shared versione_Pollini_BsCentro% = 23
    Public Shared versione_Pollini_Gomme% = 25
    Public Shared versione_Pollini_Busto% = 24
    Public Shared versione_Pollini_Inzago% = 26
    Public Shared versione_Pollini_Lombardore% = 27
    'Public Shared versione_Pollini_ErediFerrazzi% = 222
    Public Shared versione_Bodei% = 6
    Public Shared versione_Gamma% = 7
    Public Shared versione_Coselt% = 8
    Public Shared versione_Elite% = 9
    Public Shared versione_Datimedia% = 10
    Public Shared versione_Arkea% = 11
    Public Shared versione_Imis% = 12
    Public Shared versione_Delta3% = 13
    Public Shared versione_Ruocco% = 14
    Public Shared versione_Ingegneros% = 15
    Public Shared versione_JollyCare% = 16
    Public Shared versione_SQL_Standard% = 9000
    Public Shared versione_SQL_Locale% = 9999
    Public Shared versione_SQL_Multimedia% = 9001

    Public Shared RegistroIVAPollini_BSCentro$ = "VEN-CSR"
    Public Shared RegistroIVAPollini_BSCentroDifferite$ = "VEN-CSD"


    Public Shared versione_MYSQL_Locale% = 8888
    Public Shared versione_MYSQL_Standard% = 8000
    Public Shared versione_MYSQL_Datimedia% = 8010

    Public Shared versione_Base_con_Commesse_Conc_MDB% = 400
    Public Shared versione_Base_con_Commesse_Conc_MYSQL% = 401
    Public Shared versione_Base_con_Commesse_Conc_SQL% = 402

    Public Shared versione_Concessionari% = 1500
    Public Shared versione_DemoGelato% = 2500
    Public Shared versione_DemoAltri% = 3500

    Public Const LINGUA_ITALIANA = "IT"
    Public Const LINGUA_INGLESE = "ENG"

    Public Shared gestisci_log As Boolean = True
    Public Shared gestione_Shockwave As Boolean
    Public Shared Messaggio_Opzione_Non_Installata$ = "Opzione non installata o utente non abilitato"


    Public Const ApiKey = "dsjkjdsu!puoj7<"

    'recuperare da DB o file configurazione personalizzato x azienda
    Public Shared installazione% = TipoInstallazione.Classic

    Public Shared Sub Assegna_Riferimenti_Azienda(ByRef myDB As ClsDatabase, ByVal dbazienda As String)
        Cls_Costanti.dbazienda = dbazienda
        Cls_Variabili.AZIENDA_ATTIVA = dbazienda
        Cls_Variabili.ID_AZIENDA_ATTIVA = 1



        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT TOP 1 Versione2 FROM " & ClsDatabase.SUFFISSO_DB & ClsDatabase.TAZIENDA
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            Cls_Costanti.versione = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("Versione2"))
        Else
            Cls_Costanti.versione = 9000
        End If
    End Sub

    Public Structure StrutturaImportiIVA
        Dim Imponibile As Decimal
        Dim CodiceIva As String
        Dim AliqIva As Double
        Dim ImportoIva As Decimal
    End Structure

    Public Structure StrutturaSpesa
        Dim Importo As Decimal
        Dim CodiceIva As String
    End Structure


    Public Shared Function Server_Mysql_Pollini() As String
        Return "192.168.0.201"
    End Function

    Public Shared Function ServerMySQL_CentroServizi() As String
        If Cls_Variabili.UTENTE_ATTIVO.ToLower = "calcinato" Or Cls_Variabili.UTENTE_ATTIVO.ToLower = "giulia trasporti" Or Cls_Variabili.UTILIZZO_DELLA_VPN_POLLINI = True Then
            Return "62.97.45.202"
        Else
            Return "192.168.70.100"
        End If

    End Function

    Public Shared Function PortaMySQL_CentroServizi() As String
        If Cls_Variabili.UTENTE_ATTIVO.ToLower = "calcinato" Or Cls_Variabili.UTENTE_ATTIVO.ToLower = "giulia trasporti" Or Cls_Variabili.UTILIZZO_DELLA_VPN_POLLINI = True Then
            Return "8336"
        Else
            Return "3306"
        End If

    End Function

    '---------------------------------------------------------------
    Public Enum TipoInstallazione
        Classic = 1
        Light = 2
        Pro = 3
    End Enum

    Public Shared Function Versione_Standard(ByVal quale_versione%) As Boolean
        If quale_versione = 0 Or quale_versione = 8000 Or quale_versione = 9000 Or quale_versione = 9999 Or quale_versione = 8888 Or
            quale_versione = 400 Or quale_versione = 401 Or quale_versione = 402 Or quale_versione = Cls_Costanti.versione_Ingegneros Or
            quale_versione = Cls_Costanti.versione_JollyCare Or quale_versione = Cls_Costanti.versione_Concessionari Or quale_versione = Cls_Costanti.versione_DemoGelato Or quale_versione = Cls_Costanti.versione_DemoAltri Then
            Return True
        Else
            Return False
        End If
    End Function
End Class
