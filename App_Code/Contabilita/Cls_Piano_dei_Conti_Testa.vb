Imports System.Data

Imports System.Diagnostics.Contracts

Public Class Cls_Piano_dei_Conti_Testa
    Private NomeTabella As String = ClsDatabase.PIANOCONTI 'inserire il nome o la costante della tabella del DB	

    Public Structure Struttura
        Dim Conto As String
        Dim Descri As String
        Dim TipoCnt As Long
        Dim Movimntble As Boolean
        Dim Mastro As String
        Dim Nota As String
        Dim Disattivo As Boolean
        Dim Analitico As Boolean
        Dim Segno As Long
        Dim UnMis As String
        Dim RipCentri As Long
        Dim RipComm As Long
        Dim DirectCost As Long
        Dim FullCost As Long
        Dim CodCommerc As String
        Dim cc1 As String
        Dim cc2 As String
        Dim cc3 As String
        Dim cc4 As String
        Dim centro As Boolean
        Dim cc5 As String
        Dim cc9 As String
        Dim area_default As String
        Dim escludi_statistiche As Boolean
        Dim bancaazi As String
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
    Private mLista As List(Of String)

    Public Sub New(ByVal suffisso_db As String)
        AzzeraVariabili()
        NomeTabella = suffisso_db & NomeTabella
    End Sub

    Public Enum TipoConto As Integer
        Tutti = 0
        Patrimoniale = 1
        Economico = 2
    End Enum

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Property ElencoTesta As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(ByVal value As List(Of Struttura))
            mElenco = value
        End Set
    End Property

    Public Property Lista As List(Of String)
        Get
            Return mLista
        End Get
        Set(value As List(Of String))
            mLista = value
        End Set
    End Property

    Public Sub Inizializza_Lettura(ByVal myDB As ClsDatabase, ByVal codice$)

        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Conto='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Conto = codice
                mTesta.Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                mTesta.TipoCnt = ClsLeggiCampi.Leggi_Long(dr("TipoCnt"))
                mTesta.Movimntble = ClsLeggiCampi.Leggi_Bool(dr("Movimntble"))
                mTesta.Mastro = ClsLeggiCampi.Leggi_Text(dr("Mastro"))
                mTesta.Nota = ClsLeggiCampi.Leggi_Text(dr("Nota"))
                mTesta.Disattivo = ClsLeggiCampi.Leggi_Bool(dr("Disattivo"))
                mTesta.Analitico = ClsLeggiCampi.Leggi_Bool(dr("Analitico"))
                mTesta.Segno = ClsLeggiCampi.Leggi_Long(dr("Segno"))
                mTesta.UnMis = ClsLeggiCampi.Leggi_Text(dr("UnMis"))
                mTesta.RipCentri = ClsLeggiCampi.Leggi_Long(dr("RipCentri"))
                mTesta.RipComm = ClsLeggiCampi.Leggi_Long(dr("RipComm"))
                mTesta.DirectCost = ClsLeggiCampi.Leggi_Long(dr("DirectCost"))
                mTesta.FullCost = ClsLeggiCampi.Leggi_Long(dr("FullCost"))
                mTesta.CodCommerc = ClsLeggiCampi.Leggi_Text(dr("CodCommerc"))
                mTesta.cc1 = ClsLeggiCampi.Leggi_Text(dr("cc1"))
                mTesta.cc2 = ClsLeggiCampi.Leggi_Text(dr("cc2"))
                mTesta.cc3 = ClsLeggiCampi.Leggi_Text(dr("cc3"))
                mTesta.cc4 = ClsLeggiCampi.Leggi_Text(dr("cc4"))
                mTesta.centro = ClsLeggiCampi.Leggi_Bool(dr("centro"))
                mTesta.cc5 = ClsLeggiCampi.Leggi_Text(dr("cc5"))
                mTesta.cc9 = ClsLeggiCampi.Leggi_Text(dr("cc9"))
                mTesta.area_default = ClsLeggiCampi.Leggi_Text(dr("area_default"))
                mTesta.escludi_statistiche = ClsLeggiCampi.Leggi_Bool(dr("escludi_statistiche"))
                mTesta.bancaazi = ClsLeggiCampi.Leggi_Text(dr("bancaazi"))
            End If

        Catch

        Finally

        End Try


    End Sub

    Public Sub Inizializza_Lettura(ByVal codice$, ByVal quale_database%)

        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        Dim myDB As New ClsDatabase(False)
        dr = Nothing
        Try


            queryString = "SELECT * FROM " & NomeTabella & " WHERE Conto='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                mTesta.Conto = codice
                mTesta.Descri = ClsLeggiCampi.Leggi_Text(dr("Descri"))
                mTesta.TipoCnt = ClsLeggiCampi.Leggi_Long(dr("TipoCnt"))
                mTesta.Movimntble = ClsLeggiCampi.Leggi_Bool(dr("Movimntble"))
                mTesta.Mastro = ClsLeggiCampi.Leggi_Text(dr("Mastro"))
                mTesta.Nota = ClsLeggiCampi.Leggi_Text(dr("Nota"))
                mTesta.Disattivo = ClsLeggiCampi.Leggi_Bool(dr("Disattivo"))
                mTesta.Analitico = ClsLeggiCampi.Leggi_Bool(dr("Analitico"))
                mTesta.Segno = ClsLeggiCampi.Leggi_Long(dr("Segno"))
                mTesta.UnMis = ClsLeggiCampi.Leggi_Text(dr("UnMis"))
                mTesta.RipCentri = ClsLeggiCampi.Leggi_Long(dr("RipCentri"))
                mTesta.RipComm = ClsLeggiCampi.Leggi_Long(dr("RipComm"))
                mTesta.DirectCost = ClsLeggiCampi.Leggi_Long(dr("DirectCost"))
                mTesta.FullCost = ClsLeggiCampi.Leggi_Long(dr("FullCost"))
                mTesta.CodCommerc = ClsLeggiCampi.Leggi_Text(dr("CodCommerc"))
                mTesta.cc1 = ClsLeggiCampi.Leggi_Text(dr("cc1"))
                mTesta.cc2 = ClsLeggiCampi.Leggi_Text(dr("cc2"))
                mTesta.cc3 = ClsLeggiCampi.Leggi_Text(dr("cc3"))
                mTesta.cc4 = ClsLeggiCampi.Leggi_Text(dr("cc4"))
                mTesta.centro = ClsLeggiCampi.Leggi_Bool(dr("centro"))
                mTesta.cc5 = ClsLeggiCampi.Leggi_Text(dr("cc5"))
                mTesta.cc9 = ClsLeggiCampi.Leggi_Text(dr("cc9"))
                mTesta.area_default = ClsLeggiCampi.Leggi_Text(dr("area_default"))
                mTesta.escludi_statistiche = ClsLeggiCampi.Leggi_Bool(dr("escludi_statistiche"))
                mTesta.bancaazi = ClsLeggiCampi.Leggi_Text(dr("bancaazi"))
            End If

        Catch

        Finally

        End Try
        myDB.Finalizza_e_Chiudi_Connessione()
    End Sub



    Public Sub Inizializza_Lettura_Elenco(ByVal myDB As ClsDatabase, ByVal da_codice$, ByVal a_codice$)

        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable

        mLista = New List(Of String)
        dr = Nothing
        Try

            queryString = "SELECT Conto FROM " & NomeTabella & " WHERE Conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_codice) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_codice) & "' AND Movimntble=True ORDER BY Conto"

            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    mLista.Add(ClsLeggiCampi.Leggi_Text(dr("Conto")))
                Next
            End If

        Catch

        Finally

        End Try
    End Sub

    Public Sub Inizializza_Lettura_Elenco(ByVal da_codice$, a_codice$)

        Dim dr As DataRow
        Dim queryString As String
        Dim dt As DataTable
        Dim myDB As New ClsDatabase(False)
        mLista = New List(Of String)
        dr = Nothing
        Try

            queryString = "SELECT Conto FROM " & NomeTabella & " WHERE Conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_codice) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_codice) & "' AND Movimntble=True ORDER BY Conto"

            dt = myDB.Leggi_Query(queryString)

            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    mLista.Add(ClsLeggiCampi.Leggi_Text(dr("Conto")))
                Next
            End If

        Catch

        Finally

        End Try
        myDB.Finalizza_e_Chiudi_Connessione()
    End Sub



    Public Function Inizializza_Lettura_Elenco_ContiUE(ByRef myDB As ClsDatabase, ByVal da_conto$, ByVal a_conto$) As List(Of String)
        Dim qs As String
        Dim ret As New List(Of String)
        qs = "SELECT DISTINCT "
        qs &= " R.Conto FROM " & ClsDatabase.PNOTA & " AS T INNER JOIN " & ClsDatabase.PNOTAR & " AS R "
        qs &= " ON T.IdPNota=R.IdPNota "
        qs &= " WHERE T.Identificativo=" & Cls_Contabilita.IDENTIFICATIVO_UE.ToString
        qs &= " AND R.Conto BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_conto) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_conto) & "'"
        qs &= " ORDER BY R.Conto ASC "


        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                ret.Add(ClsLeggiCampi.Leggi_Text(dt.Rows(i).Item("Conto")))
            Next
        End If
        Return ret

    End Function

    Public Function Inizializza_Lettura_Elenco_CliForUE(ByRef myDB As ClsDatabase, ByVal da_codice$, ByVal a_codice$, ByVal tipoclifor As Long) As List(Of String)
        Dim qs As String
        Dim ret As New List(Of String)
        qs = "SELECT DISTINCT "
        qs &= " R.CliFor FROM " & ClsDatabase.PNOTA & " AS T INNER JOIN " & ClsDatabase.PNOTAR & " AS R "
        qs &= " ON T.IdPNota=R.IdPNota "
        qs &= " WHERE T.Identificativo=" & Cls_Contabilita.IDENTIFICATIVO_UE.ToString
        qs &= " AND R.TipoCliFor=" & tipoclifor.ToString
        qs &= " AND R.CliFor BETWEEN '" & ClsScriviCampi.Scrivi_Text(da_codice) & "' AND '" & ClsScriviCampi.Scrivi_Text(a_codice) & "'"
        qs &= " ORDER BY R.CliFor ASC "


        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                ret.Add(ClsLeggiCampi.Leggi_Text(dt.Rows(i).Item("CliFor")))
            Next
        End If
        Return ret

    End Function


    Public Sub Inizializza_Scrittura(ByVal myDB As ClsDatabase, ByVal codice$, ByVal tipo_salvataggio%, ByRef qs As String)
        Dim numero_campi%
        Dim numero_campo_id%
        Dim numero_campo_id2%
        Dim j%

        'inserire numero campi e id
        numero_campi = 25
        numero_campo_id = 0
        numero_campo_id2 = -1

        Dim valori(numero_campi) As Struttura_Valori
        Dim campi(numero_campi) As String

        For j = 0 To numero_campi - 1
            valori(j).quale = ClsDatabase.v_stringa
        Next

        'definizione array campi
        campi(0) = "Conto"
        campi(1) = "Descri"
        campi(2) = "TipoCnt"
        campi(3) = "Movimntble"
        campi(4) = "Mastro"
        campi(5) = "Nota"
        campi(6) = "Disattivo"
        campi(7) = "Analitico"
        campi(8) = "Segno"
        campi(9) = "UnMis"
        campi(10) = "RipCentri"
        campi(11) = "RipComm"
        campi(12) = "DirectCost"
        campi(13) = "FullCost"
        campi(14) = "CodCommerc"
        campi(15) = "cc1"
        campi(16) = "cc2"
        campi(17) = "cc3"
        campi(18) = "cc4"
        campi(19) = "centro"
        campi(20) = "cc5"
        campi(21) = "cc9"
        campi(22) = "area_default"
        campi(23) = "escludi_statistiche"
        campi(24) = "bancaazi"

        valori(0).v_s = codice
        valori(1).v_s = ClsScriviCampi.Scrivi_Text(mTesta.Descri)
        valori(2).v_l = mTesta.TipoCnt : valori(2).quale = ClsDatabase.v_long
        valori(3).v_b = mTesta.Movimntble : valori(3).quale = ClsDatabase.v_boolean
        valori(4).v_s = ClsScriviCampi.Scrivi_Text(mTesta.Mastro)
        valori(5).v_s = ClsScriviCampi.Scrivi_Text(mTesta.Nota)
        valori(6).v_b = mTesta.Disattivo : valori(6).quale = ClsDatabase.v_boolean
        valori(7).v_b = mTesta.Analitico : valori(7).quale = ClsDatabase.v_boolean
        valori(8).v_l = mTesta.Segno : valori(8).quale = ClsDatabase.v_long
        valori(9).v_s = ClsScriviCampi.Scrivi_Text(mTesta.UnMis)
        valori(10).v_l = mTesta.RipCentri : valori(10).quale = ClsDatabase.v_long
        valori(11).v_l = mTesta.RipComm : valori(11).quale = ClsDatabase.v_long
        valori(12).v_l = mTesta.DirectCost : valori(12).quale = ClsDatabase.v_long
        valori(13).v_l = mTesta.FullCost : valori(13).quale = ClsDatabase.v_long
        valori(14).v_s = ClsScriviCampi.Scrivi_Text(mTesta.CodCommerc)
        valori(15).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc1)
        valori(16).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc2)
        valori(17).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc3)
        valori(18).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc4)
        valori(19).v_b = mTesta.centro : valori(19).quale = ClsDatabase.v_boolean
        valori(20).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc5)
        valori(21).v_s = ClsScriviCampi.Scrivi_Text(mTesta.cc9)
        valori(22).v_s = ClsScriviCampi.Scrivi_Text(mTesta.area_default)
        valori(23).v_b = mTesta.escludi_statistiche : valori(23).quale = ClsDatabase.v_boolean
        valori(24).v_s = ClsScriviCampi.Scrivi_Text(mTesta.bancaazi)

        qs = ClsDatabase.Genera_Querystring(NomeTabella, tipo_salvataggio, numero_campi, valori, campi, numero_campo_id, numero_campo_id2)

    End Sub


    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Conto = ClsDatabase.VUOTO
        mTesta.Descri = ClsDatabase.VUOTO
        mTesta.TipoCnt = 0
        mTesta.Movimntble = False
        mTesta.Mastro = ClsDatabase.VUOTO
        mTesta.Nota = ClsDatabase.VUOTO
        mTesta.Disattivo = False
        mTesta.Analitico = False
        mTesta.Segno = 0
        mTesta.UnMis = ClsDatabase.VUOTO
        mTesta.RipCentri = 0
        mTesta.RipComm = 0
        mTesta.DirectCost = 0
        mTesta.FullCost = 0
        mTesta.CodCommerc = ClsDatabase.VUOTO
        mTesta.cc1 = ClsDatabase.VUOTO
        mTesta.cc2 = ClsDatabase.VUOTO
        mTesta.cc3 = ClsDatabase.VUOTO
        mTesta.cc4 = ClsDatabase.VUOTO
        mTesta.centro = False
        mTesta.cc5 = ClsDatabase.VUOTO
        mTesta.cc9 = ClsDatabase.VUOTO
        mTesta.area_default = ClsDatabase.VUOTO
        mTesta.escludi_statistiche = False
        mTesta.bancaazi = ClsDatabase.VUOTO
    End Sub

    Public Function Lettura_Codici_Estremi(ByVal myDB As ClsDatabase, ByVal tipo As TipoConto, ByRef primo$, ByRef ultimo$) As Boolean

        Dim qs_primo As String, qs_ultimo As String
        Dim conto_letto As String
        Dim mastro As String
        Dim natura As Long
        qs_primo = "SELECT Conto FROM " & NomeTabella & " WHERE Movimntble=True ORDER BY Conto ASC"
        qs_ultimo = "SELECT Conto FROM " & NomeTabella & " WHERE Movimntble=True ORDER BY Conto DESC"
        primo = String.Empty
        ultimo = String.Empty

        qs_primo = ClsDatabase.Correggi_Query_per_Valori_Boolean(qs_primo)
        qs_ultimo = ClsDatabase.Correggi_Query_per_Valori_Boolean(qs_ultimo)

        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs_primo)

        For Each dr As DataRow In dt.Rows
            conto_letto = ClsLeggiCampi.Leggi_Text(dr("conto"))
            If tipo = TipoConto.Tutti Then
                primo = conto_letto
                Exit For
            Else
                mastro = conto_letto.Substring(0, Cls_Contabilita.LUNGHEZZA_MASTRO)
                natura = Cls_Contabilita_Mastri.Ritorna_Natura_Mastro(myDB, mastro)
                If tipo = TipoConto.Economico And (natura = Cls_Contabilita.Pdc_V_Costi Or natura = Cls_Contabilita.Pdc_V_Ricavi) Then
                    primo = conto_letto
                    Exit For
                End If
                If tipo = TipoConto.Patrimoniale And (natura = Cls_Contabilita.Pdc_V_Attivita Or natura = Cls_Contabilita.Pdc_V_Passivita) Then
                    primo = conto_letto
                    Exit For
                End If
            End If
        Next


        dt = myDB.Leggi_Query(qs_ultimo)

        For Each dr As DataRow In dt.Rows
            conto_letto = ClsLeggiCampi.Leggi_Text(dr("conto"))
            If tipo = TipoConto.Tutti Then
                ultimo = conto_letto
                Exit For
            Else
                mastro = conto_letto.Substring(0, Cls_Contabilita.LUNGHEZZA_MASTRO)
                natura = Cls_Contabilita_Mastri.Ritorna_Natura_Mastro(myDB, mastro)
                If tipo = TipoConto.Economico And (natura = Cls_Contabilita.Pdc_V_Costi Or natura = Cls_Contabilita.Pdc_V_Ricavi) Then
                    ultimo = conto_letto
                    Exit For
                End If
                If tipo = TipoConto.Patrimoniale And (natura = Cls_Contabilita.Pdc_V_Attivita Or natura = Cls_Contabilita.Pdc_V_Passivita) Then
                    ultimo = conto_letto
                    Exit For
                End If
            End If
        Next




        If primo = String.Empty Or ultimo = String.Empty Then Return False Else Return True
    End Function

    Public Shared Function Test_se_Conto_Disattivo(ByVal conto$, Optional ByRef myDB As ClsDatabase = Nothing) As Boolean

        Dim chiudi As Boolean
        If myDB Is Nothing Then
            myDB = New ClsDatabase(False)
            chiudi = True
        Else
            chiudi = False
        End If

        If Cls_GF.Vuoto(conto) Then Return False
        Dim qs As String
        Dim dt As DataTable

        qs = "SELECT disattivo FROM " & ClsDatabase.PIANOCONTI
        qs &= " WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dt = myDB.Leggi_Query(qs)
        If chiudi = True Then myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then
            Return False
        Else
            Return ClsLeggiCampi.Leggi_Bool(dt.Rows(0).Item("disattivo"))
        End If


    End Function
    Public Shared Function Test_Compatibilita_Conto_Natura(ByVal conto$, ByVal tipofiltro As Cls_Contabilita.TipoRicercaConti, Optional ByRef myDB As ClsDatabase = Nothing) As String
        Dim ret As String
        Dim chiudi As Boolean
        If myDB Is Nothing Then
            myDB = New ClsDatabase(False)
            chiudi = True
        Else
            chiudi = False
        End If
        ret = String.Empty
        If Cls_GF.Vuoto(conto) Or tipofiltro = Cls_Contabilita.TipoRicercaConti.Tutti Then Return String.Empty
        Dim qs As String
        Dim dt As DataTable
        Dim natura As Long
        qs = "SELECT M.natura FROM " & ClsDatabase.PIANOCONTI & " AS C LEFT JOIN " & ClsDatabase.MASTRI & " AS M ON C.Mastro=M.Mastro "
        qs &= " WHERE C.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dt = myDB.Leggi_Query(qs)
        If chiudi = True Then myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count = 0 Then
            ret = "Conto inserito inesistente"
            GoTo fine
        End If
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                natura = ClsLeggiCampi.Leggi_Long(.Item("Natura"))
                Select Case tipofiltro
                    Case Cls_Contabilita.TipoRicercaConti.EscludiCosti
                        If natura = Cls_Contabilita.Pdc_V_Costi Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If

                    Case Cls_Contabilita.TipoRicercaConti.EscludiRicavi
                        If natura = Cls_Contabilita.Pdc_V_Ricavi Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If

                    Case Cls_Contabilita.TipoRicercaConti.SoloCosti
                        If natura <> Cls_Contabilita.Pdc_V_Costi Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If


                    Case Cls_Contabilita.TipoRicercaConti.SoloEconomici
                        If natura <> Cls_Contabilita.Pdc_V_Costi And natura <> Cls_Contabilita.Pdc_V_Ricavi Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If


                    Case Cls_Contabilita.TipoRicercaConti.SoloPatrimoniali
                        If natura <> Cls_Contabilita.Pdc_V_Attivita And natura <> Cls_Contabilita.Pdc_V_Passivita Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If


                    Case Cls_Contabilita.TipoRicercaConti.SoloRicavi
                        If natura <> Cls_Contabilita.Pdc_V_Ricavi Then
                            ret = "La natura del conto non è coerente"
                            GoTo fine
                        End If


                End Select
            End With
        End If





fine:
        Return ret

    End Function

    Public Shared Function Ritorna_Descrizione(ByRef myDB As ClsDatabase, ByVal conto As String) As String
        Dim qs As String
        qs = "SELECT descri FROM " & ClsDatabase.PIANOCONTI & " WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "'"

        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        Dim desc As String
        If dt.Rows.Count > 0 Then
            desc = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("descri"))
            If Not Cls_GF.Vuoto(desc) Then Return desc
        End If
        Return String.Empty
    End Function

    Public Shared Function Ritorna_Banca_Azienda_Conto(ByRef myDB As ClsDatabase, ByVal conto As String) As String
        Dim qs As String
        qs = "SELECT bancaazi FROM " & ClsDatabase.PIANOCONTI & " WHERE conto='" & ClsScriviCampi.Scrivi_Text(conto) & "'"

        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        Dim bazi As String
        If dt.Rows.Count > 0 Then
            bazi = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item("bancaazi"))
            If Not Cls_GF.Vuoto(bazi) Then Return bazi
        End If
        Return String.Empty
    End Function

    Public Shared Function Ritorna_Dt_Conti_Tipo_CF(ByRef myDB As ClsDatabase) As DataTable
        Dim qs As String
        qs = "SELECT conto FROM " & ClsDatabase.PIANOCONTI & " WHERE TipoCnt IN (" & Cls_Contabilita.TipoCnt_cli.ToString & "," & Cls_Contabilita.TipoCnt_for.ToString & ") "
        qs &= " AND Movimntble=true"
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        Return dt
    End Function
End Class
