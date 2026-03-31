Imports System.Data
Public Class Cls_Magazzino_Costanti
    Public Const BASE = "BBAASSEE99"

    ' MAGAZZINO
    Public Const CAUSALE_GENE& = 1000
    Public Const CAUSALE_PROD& = 2000

    'Public Const NMAX_AZIONI_CAUMAG_GENE% = 25
    Public Const NMAX_AZIONI_CAUMAG_GENE% = 24
    Public Const NMAX_AZIONI_CAUMAG_PROD% = 7
    Public Const NMAX_AZIONI_CAUMAG_SCAR% = 3
    Public Const NMAX_AZIONI_CAUMAG_UBIC% = 2

    Public Const NMAX_AZIONI_CAUPROD_GENE% = 17
    Public Const NMAX_AZIONI_CAUPROD_PROD% = 7

    Public Const AZIONE_VUOTA = "IIIIIIIIIIIIIIIIIIIIIIIIII"
    Public Const MAG_EsisteIQ% = 1
    Public Const MAG_EsisteIV% = 2
    Public Const MAG_EsisteFQ% = 3
    Public Const MAG_EsisteFV% = 4
    Public Const MAG_OrdForIQ% = 5
    Public Const MAG_OrdForIV% = 6
    Public Const MAG_OrdForFQ% = 7
    Public Const MAG_OrdForFV% = 8
    Public Const MAG_ResoCliQ% = 9
    Public Const MAG_ResoCliV% = 10
    Public Const MAG_EntratoQ% = 11
    Public Const MAG_EntratoV% = 12
    Public Const MAG_UscitoQ% = 13
    Public Const MAG_UscitoV% = 14
    Public Const MAG_OrdCliIQ% = 15
    Public Const MAG_OrdCliIV% = 16
    Public Const MAG_OrdCliFQ% = 17
    Public Const MAG_OrdCliFV% = 18
    Public Const MAG_ResoForQ% = 19
    Public Const MAG_ResoForV% = 20
    Public Const MAG_AcquistQ% = 21
    Public Const MAG_AcquistV% = 22
    Public Const MAG_VendutoQ% = 23
    Public Const MAG_VendutoV% = 24
    Public Const MAG_CommEstQ% = 25
    Public Const MAG_CommEstV% = 26
    Public Const MAG_ScartiQ% = 60
    Public Const MAG_ScartiV% = 61

    Public Const Tipo_Valorizzazione_UltimoCosto$ = "Ultimo Costo d'Acquisto"
    Public Const Tipo_Valorizzazione_FIFO$ = "Fifo"
    Public Const Tipo_Valorizzazione_LIFO$ = "Lifo"
    Public Const Tipo_Valorizzazione_CostoMedio$ = "Costo Medio Ponderato"
    Public Const Tipo_Valorizzazione_LIFOScatti$ = "Lifo a Scatti"
    Public Const Tipo_Valorizzazione_CostoStandard = "Costo Standard"
    Public Const Tipo_Valorizzazione_CMAnnuale$ = "Costo Medio Annuale"


    Public Const MaxRighe_x_Movimenti_Apertura% = 50
End Class
