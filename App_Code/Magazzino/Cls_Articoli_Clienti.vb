
Imports System.Data
Public Class Cls_Articoli_Clienti
    Private NomeTabella As String = ClsDatabase.ARTCLI_T 'inserire il nome o la costante della tabella del DB

    Public Structure Struttura
        Dim Articolo As String
        Dim Cliente As String
        Dim CodArtCli As String
        Dim PrzTipico As Double
        Dim Sconto1 As Double
        Dim Sconto2 As Double
        Dim ScontoFormula As String
        Dim UltSconto1 As Double
        Dim UltSconto2 As Double
        Dim UltScontoFormula As String
        Dim UltCondPag As String
        Dim UltPrezzo As Double
        Dim DivisaUltP As String
        Dim QtaMinOrd As Double
        Dim CostoSped As Double
        Dim SpeseAcces As Double
        Dim TmpConsgna As Integer
        Dim FttUltVen As String
        Dim DtaUltVen As String
        Dim QtaUltVen As Double
        Dim ValUltVend As Double
        Dim BllUltReso As String
        Dim DtaUltReso As String
        Dim QtaUltReso As Double
        Dim ValUltReso As Double
        Dim Nota As String
        Dim Disattivo As Boolean
    End Structure

    Private mTesta As Struttura
    Private mCodicePresente As Boolean

    Public Property CodicePresente As Boolean
        Get
            Return mCodicePresente
        End Get
        Set(value As Boolean)
            mCodicePresente = value
        End Set
    End Property

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property
    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal cliente$)
        Dim dr As DataRow
        Dim dt As DataTable
        Dim queryString As String

        dr = Nothing
        Try

            queryString = "SELECT * FROM " & NomeTabella & " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "' AND Cliente='" & ClsScriviCampi.Scrivi_Text(cliente) & "'"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then mCodicePresente = True
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Articolo = ClsLeggiCampi.Leggi_Text(dr("Articolo"))
                mTesta.Cliente = ClsLeggiCampi.Leggi_Text(dr("Cliente"))
                mTesta.CodArtCli = ClsLeggiCampi.Leggi_Text(dr("CodArtCli"))
                mTesta.PrzTipico = ClsLeggiCampi.Leggi_Ddouble(dr("PrzTipico"))
                mTesta.Sconto1 = ClsLeggiCampi.Leggi_Ddouble(dr("Sconto1"))
                mTesta.Sconto2 = ClsLeggiCampi.Leggi_Ddouble(dr("Sconto2"))
                mTesta.ScontoFormula = ClsLeggiCampi.Leggi_Text(dr("ScontoFormula"))
                mTesta.UltSconto1 = ClsLeggiCampi.Leggi_Ddouble(dr("UltSconto1"))
                mTesta.UltSconto2 = ClsLeggiCampi.Leggi_Ddouble(dr("UltSconto2"))
                mTesta.UltScontoFormula = ClsLeggiCampi.Leggi_Text(dr("UltScontoFormula"))
                mTesta.UltCondPag = ClsLeggiCampi.Leggi_Text(dr("UltCondPag"))
                mTesta.UltPrezzo = ClsLeggiCampi.Leggi_Ddouble(dr("UltPrezzo"))
                mTesta.DivisaUltP = ClsLeggiCampi.Leggi_Text(dr("DivisaUltP"))
                mTesta.QtaMinOrd = ClsLeggiCampi.Leggi_Ddouble(dr("QtaMinOrd"))
                mTesta.CostoSped = ClsLeggiCampi.Leggi_Ddouble(dr("CostoSped"))
                mTesta.SpeseAcces = ClsLeggiCampi.Leggi_Ddouble(dr("SpeseAcces"))
                mTesta.TmpConsgna = ClsLeggiCampi.Leggi_Inte(dr("TmpConsgna"))
                mTesta.FttUltVen = ClsLeggiCampi.Leggi_Text(dr("FttUltVen"))
                mTesta.DtaUltVen = ClsLeggiCampi.Leggi_DateS(dr("DtaUltVen"))
                mTesta.QtaUltVen = ClsLeggiCampi.Leggi_Ddouble(dr("QtaUltVen"))
                mTesta.ValUltVend = ClsLeggiCampi.Leggi_Ddouble(dr("ValUltVend"))
                mTesta.BllUltReso = ClsLeggiCampi.Leggi_Text(dr("BllUltReso"))
                mTesta.DtaUltReso = ClsLeggiCampi.Leggi_DateS(dr("DtaUltReso"))
                mTesta.QtaUltReso = ClsLeggiCampi.Leggi_Ddouble(dr("QtaUltReso"))
                mTesta.ValUltReso = ClsLeggiCampi.Leggi_Ddouble(dr("ValUltReso"))
                mTesta.Nota = ClsLeggiCampi.Leggi_Text(dr("Nota"))
                mTesta.Disattivo = ClsLeggiCampi.Leggi_Bool(dr("Disattivo"))
            End If

        Catch

        Finally

        End Try

    End Sub
    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal cliente$, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 27
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Articolo"
        campi(1) = "Cliente"
        campi(2) = "CodArtCli"
        campi(3) = "PrzTipico"
        campi(4) = "Sconto1"
        campi(5) = "Sconto2"
        campi(6) = "ScontoFormula"
        campi(7) = "UltSconto1"
        campi(8) = "UltSconto2"
        campi(9) = "UltScontoFormula"
        campi(10) = "UltCondPag"
        campi(11) = "UltPrezzo"
        campi(12) = "DivisaUltP"
        campi(13) = "QtaMinOrd"
        campi(14) = "CostoSped"
        campi(15) = "SpeseAcces"
        campi(16) = "TmpConsgna"
        campi(17) = "FttUltVen"
        campi(18) = "DtaUltVen"
        campi(19) = "QtaUltVen"
        campi(20) = "ValUltVend"
        campi(21) = "BllUltReso"
        campi(22) = "DtaUltReso"
        campi(23) = "QtaUltReso"
        campi(24) = "ValUltReso"
        campi(25) = "Nota"
        campi(26) = "Disattivo"



        With mTesta
            valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
            valori(1).v_s = ClsScriviCampi.Scrivi_Text(cliente)
            valori(2).v_s = ClsScriviCampi.Scrivi_Text(.CodArtCli)
            valori(3).v_s = ClsScriviCampi.Scrivi_Double(.PrzTipico)
            valori(4).v_s = ClsScriviCampi.Scrivi_Double(.Sconto1)
            valori(5).v_s = ClsScriviCampi.Scrivi_Double(.Sconto2)
            valori(6).v_s = ClsScriviCampi.Scrivi_Text(.ScontoFormula)
            valori(7).v_s = ClsScriviCampi.Scrivi_Double(.UltSconto1)
            valori(8).v_s = ClsScriviCampi.Scrivi_Double(.UltSconto2)
            valori(9).v_s = ClsScriviCampi.Scrivi_Text(.UltScontoFormula)
            valori(10).v_s = ClsScriviCampi.Scrivi_Text(.UltCondPag)
            valori(11).v_s = ClsScriviCampi.Scrivi_Double(.UltPrezzo)
            valori(12).v_s = ClsScriviCampi.Scrivi_Text(.DivisaUltP)
            valori(13).v_s = ClsScriviCampi.Scrivi_Double(.QtaMinOrd)
            valori(14).v_s = ClsScriviCampi.Scrivi_Double(.CostoSped)
            valori(15).v_s = ClsScriviCampi.Scrivi_Double(.SpeseAcces)
            valori(16).v_i = .TmpConsgna : valori(16).quale = ClsDatabase.v_integer
            valori(17).v_s = ClsScriviCampi.Scrivi_Text(.FttUltVen)
            valori(18).v_s = ClsScriviCampi.Scrivi_Date(.DtaUltVen)
            valori(19).v_s = ClsScriviCampi.Scrivi_Double(.QtaUltVen)
            valori(20).v_s = ClsScriviCampi.Scrivi_Double(.ValUltVend)
            valori(21).v_s = ClsScriviCampi.Scrivi_Text(.BllUltReso)
            valori(22).v_s = ClsScriviCampi.Scrivi_Date(.DtaUltReso)
            valori(23).v_s = ClsScriviCampi.Scrivi_Double(.QtaUltReso)
            valori(24).v_s = ClsScriviCampi.Scrivi_Double(.ValUltReso)
            valori(25).v_s = ClsScriviCampi.Scrivi_Text(.Nota)
            valori(26).v_b = .Disattivo : valori(26).quale = ClsDatabase.v_boolean

        End With


        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

    Public Sub Aggiorna_Ultimi_Prezzi(ByVal myDB As ClsDatabase, ByVal codice$, ByVal cliente$, ByVal valunit#, ByVal scontoformula$, ByVal prezzo_tipico#, ByVal data_ultimo As String, ByVal qta As Double, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 7
        numero_campo_id = 0
        numero_campo_id2 = 1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Articolo"
        campi(1) = "Cliente"
        campi(2) = "UltPrezzo"
        campi(3) = "PrzTipico"
        campi(4) = "DtaUltVen"
        campi(5) = "QtaUltVen"
        campi(6) = "ScontoFormula"


        valori(0).v_s = ClsScriviCampi.Scrivi_Text(codice)
        valori(1).v_s = ClsScriviCampi.Scrivi_Text(cliente)
        valori(2).v_s = ClsScriviCampi.Scrivi_Double(valunit)
        valori(3).v_s = ClsScriviCampi.Scrivi_Double(prezzo_tipico)
        valori(4).v_s = ClsScriviCampi.Scrivi_Date(data_ultimo)
        valori(5).v_s = ClsScriviCampi.Scrivi_Double(qta)
        valori(6).v_s = ClsScriviCampi.Scrivi_Text(scontoformula)

        qs = ClsDatabase.Genera_Querystring(NomeTabella, TipoOperazione.Modifica, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.Cliente = ClsDatabase.VUOTO
        mTesta.CodArtCli = ClsDatabase.VUOTO
        mTesta.PrzTipico = 0
        mTesta.Sconto1 = 0
        mTesta.Sconto2 = 0
        mTesta.ScontoFormula = ClsDatabase.VUOTO
        mTesta.UltSconto1 = 0
        mTesta.UltSconto2 = 0
        mTesta.UltScontoFormula = ClsDatabase.VUOTO
        mTesta.UltCondPag = ClsDatabase.VUOTO
        mTesta.UltPrezzo = 0
        mTesta.DivisaUltP = ClsDatabase.VUOTO
        mTesta.QtaMinOrd = 0
        mTesta.CostoSped = 0
        mTesta.SpeseAcces = 0
        mTesta.TmpConsgna = 0
        mTesta.FttUltVen = ClsDatabase.VUOTO
        mTesta.DtaUltVen = ClsDatabase.VUOTO
        mTesta.QtaUltVen = 0
        mTesta.ValUltVend = 0
        mTesta.BllUltReso = ClsDatabase.VUOTO
        mTesta.DtaUltReso = ClsDatabase.VUOTO
        mTesta.QtaUltReso = 0
        mTesta.ValUltReso = 0
        mTesta.Nota = ClsDatabase.VUOTO
        mTesta.Disattivo = False
        mCodicePresente = False
    End Sub
End Class
