
Imports System.Security.Permissions

Public Class Cls_Variabili
    Public Shared UTENTE_ATTIVO As String
    Public Shared debug As Boolean = False

    Public Shared SERVER_DEBUG$ = "CORRADO-PC\SRV2019"
    Public Shared ROOT_DEBUG$ = "C:\Progetti\Valore_Contabilita\"

    Public Shared UTILIZZO_DELLA_VPN_POLLINI As String = False

    Public Shared LISTINO_DEFAULT$ = ""
    Public Shared AZIENDA_ATTIVA$ = ""

    Public Shared ID_AZIENDA_ATTIVA% = 1

    Public Shared Stampante_Default$
    Public Shared Stampante_Fatture$
    Public Shared Stampante_Ricevute$
    Public Shared Stampante_DDT$
    Public Shared Stampante_Etichette$

    Public Shared Anno_Corrente%
    Public Shared Esercizio_Corrente%
    Public Shared Anno_Iva%

    Public Shared data_registrazione As Date

    Public Shared UtilizzaDBProvaPollini As Boolean = False
    Public Shared EmissioneFtPolliniWebs As Boolean = False
    Public Shared IVA_DEFAULT As String
    Public Shared ALIQUOTA_DEFAULT As Double = 22D

    Public Shared Data_Inizio_Esercizio As String
    Public Shared Data_Fine_Esercizio As String

    Public Shared Percorso_Shockwave$ = "\\192.168.0.201\"
    Public Shared MESSAGGIO_ANOMALIA As String = ""

    Public Shared PERCORSO_FILE_STAMPATO$ = ""

    Public Shared VERSIONE As String = "pollini"

    Public Shared apiKey As String = "djoifu!!we$lsdsd"

    Public Shared ERRORE_QUERY As String = ""
    Public Shared Function PERC_FINCATI() As String
        If debug = True Then
            Return ROOT_DEBUG & "App_Data\Fincati\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\App_Data\Fincati\"
        End If
    End Function

    Public Shared Function PERC_ROOT() As String
        If debug = True Then
            Return ROOT_DEBUG
        Else
            Return HttpContext.Current.Server.MapPath("~")
        End If
    End Function

    Public Shared Function PERC_TEMPLATE() As String
        If debug = True Then
            Return ROOT_DEBUG & "App_Data\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\App_Data\"
        End If
    End Function

    Public Shared Function PERC_IMMAGINI() As String
        If debug = True Then
            Return ROOT_DEBUG & "App_Data\Immagini\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\App_Data\Immagini\"
        End If
    End Function

    Public Shared Function PERC_INI() As String
        Return (HttpContext.Current.Server.MapPath("~") & "\par.ini").Replace("\\", "\")
    End Function

    Public Shared Function PATH_CSV() As String
        If debug = True Then
            Return ROOT_DEBUG & "public\csv\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\public\csv\"
        End If
    End Function

    Public Shared Function PATH_LOG() As String
        If debug = True Then
            Return ROOT_DEBUG & "public\log\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\public\log\"
        End If
    End Function

    Public Shared Function PATH_PUBLIC() As String
        If debug = True Then
            Return ROOT_DEBUG & "public\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\public\"
        End If
    End Function

    Public Shared Function PATH_PUBLIC_SHORT() As String
        If debug = True Then
            Return "public\"
        Else
            Return HttpContext.Current.Server.MapPath("~") & "\public\"
        End If
    End Function

    Public Shared Function Percorso_Anteprima_PDF() As String
        Return PATH_PUBLIC()
    End Function
End Class
