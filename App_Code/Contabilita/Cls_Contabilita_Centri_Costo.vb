Imports MySql.Data.MySqlClient
Imports System.Data
Public Class Cls_Contabilita_Centri_Costo
    Public Structure StrutturaConto
        Dim Conto As String
        Dim Descri As String
        Dim Centro1 As String
        Dim Centro2 As String
        Dim Centro3 As String
        Dim Centro4 As String
        Dim Centro5 As String
        Dim Centro9 As String
    End Structure

    Public Structure StrutturaContoSingoloCentro
        Dim Conto As String
        Dim Descri As String
        Dim Centro As String
    End Structure

    Public Structure StrutturaElenco
        Dim Codice As String
        Dim Descri As String
        Dim Gruppo As Integer
    End Structure

    Public Structure StrutturaContoValore
        Dim Conto As String
        Dim Descri As String
        Dim Centro1 As String
        Dim Centro2 As String
        Dim Centro3 As String
        Dim Centro4 As String
        Dim Centro5 As String
        Dim Centro9 As String
        Dim TotDare As Decimal
        Dim TotAver As Decimal
        Dim Saldo As Decimal
        Dim DescCC As String
    End Structure

    Private mElencoConti As List(Of StrutturaConto)
    Private mElencoSingolo As List(Of StrutturaContoSingoloCentro)
    Private mElencoCentri As List(Of StrutturaElenco)
    Private mElencoCombo As List(Of String)
    Private mElencoContiValori As List(Of StrutturaContoValore)

    Public ReadOnly Property ElencoCombo As List(Of String)
        Get
            Return mElencoCombo
        End Get
    End Property

    Public ReadOnly Property ElencoConti As List(Of StrutturaConto)
        Get
            Return mElencoConti
        End Get
    End Property

    Public ReadOnly Property ElencoContiSingoloCentro As List(Of StrutturaContoSingoloCentro)
        Get
            Return mElencoSingolo
        End Get
    End Property

    Public ReadOnly Property ElencoCentri As List(Of StrutturaElenco)
        Get
            Return mElencoCentri
        End Get
    End Property

    Public ReadOnly Property ElencoContiValori As List(Of StrutturaContoValore)
        Get
            Return mElencoContiValori
        End Get
    End Property

    'Public Sub Popola_Combo(ByVal gruppo%, ByRef combo As ComponentFactory.Krypton.Toolkit.KryptonComboBox)

    '    Dim queryString As String

    '    Dim myDB As New ClsDatabase(Cls_Costanti.tipo_database_versione, Nothing)
    '    Dim dt As DataTable
    '    Dim dr As DataRow

    '    Try


    '        queryString = "SELECT * FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE gruppo=" & gruppo & " ORDER BY codice ;"

    '        dt = myDB.Leggi_Query(queryString)
    '        combo.Items.Clear()
    '        combo.Items.Add("nessuno")
    '        If dt.Rows.Count > 0 Then
    '            For i% = 0 To dt.Rows.Count - 1
    '                dr = dt.Rows(i)
    '                combo.Items.Add(ClsLeggiCampi.Leggi_Text(dr.Item("codice")) & " " & ClsLeggiCampi.Leggi_Text(dr.Item("descri")))
    '            Next
    '        End If



    '    Catch ex As Exception
    '        Messaggi.Errore("Errore nel caricamento dei dati nei combo: " & ex.ToString, "Attenzione")
    '    End Try
    '    myDB.Finalizza_e_Chiudi_Connessione()
    'End Sub

    'Public Sub Popola_Combo_con_DT(ByVal gruppo%, ByVal combo As ComponentFactory.Krypton.Toolkit.KryptonComboBox)

    '    Dim queryString As String

    '    Dim myDB As New ClsDatabase(Cls_Costanti.tipo_database_versione, Nothing)
    '    Dim dt As DataTable


    '    Try


    '        queryString = "SELECT codice,descri FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE gruppo=" & gruppo & " ORDER BY descri"

    '        dt = myDB.Leggi_Query(queryString)

    '        For Each dr As DataRow In dt.Rows
    '            dr.Item("descri") = ClsLeggiCampi.Leggi_Text(dr.Item("codice")) & "-" & ClsLeggiCampi.Leggi_Text(dr.Item("descri"))
    '        Next


    '        combo.DataSource = dt
    '        combo.ValueMember = "codice"
    '        combo.DisplayMember = "descri"
    '        combo.SelectedIndex = -1




    '    Catch ex As Exception

    '    End Try
    '    myDB.Finalizza_e_Chiudi_Connessione()
    'End Sub
    Public Shared Function Ritorna_CodiceDescrizione(ByVal gruppo%, ByVal codice$) As String

        If String.IsNullOrEmpty(codice) Then Return String.Empty


        Dim queryString As String

        Dim ret$
        Dim myDB As New ClsDatabase(False)
        Dim dt As DataTable
        Dim dr As DataRow

        ret = ""
        Try


            queryString = "SELECT * FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE gruppo=" & gruppo & " and codice='" & ClsScriviCampi.Scrivi_Text(codice) & "' ;"

            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(dr.Item("codice")) & " " & ClsLeggiCampi.Leggi_Text(dr.Item("descri"))
            End If



        Catch ex As Exception
            Messaggi.Errore("Errore nel caricamento dei dati nei combo: " & ex.ToString, "Attenzione")
        End Try
        myDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function

    Public Shared Function Ritorna_Descrizione(ByVal myDB As ClsDatabase, ByVal gruppo%, ByVal codice$) As String

        If String.IsNullOrEmpty(codice) Then Return String.Empty


        Dim queryString As String

        Dim ret$
        Dim dt As DataTable
        Dim dr As DataRow

        ret = ""
        Try

            queryString = "SELECT Descri FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE gruppo=" & gruppo & " and codice='" & ClsScriviCampi.Scrivi_Text(codice) & "' ;"

            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(dr.Item("descri"))
            End If

        Catch ex As Exception

        End Try

        Return ret
    End Function

    Public Shared Function Ritorna_Descrizione(ByVal gruppo%, ByVal codice$) As String

        If String.IsNullOrEmpty(codice) Then Return String.Empty


        Dim queryString As String

        Dim ret$
        Dim dt As DataTable
        Dim dr As DataRow
        Dim myDB As New ClsDatabase(False)
        ret = ""
        Try

            queryString = "SELECT Descri FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO & " WHERE gruppo=" & gruppo & " and codice='" & ClsScriviCampi.Scrivi_Text(codice) & "' ;"

            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                dr = dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(dr.Item("descri"))
            End If

        Catch ex As Exception

        End Try
        myDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function

    Public Sub Leggi_Elenco_Centri(ByVal myDB As ClsDatabase, ByVal gruppo%)
        Dim dt As DataTable
        Dim dr As DataRow
        Dim qs As String
        Dim NC As StrutturaElenco
        mElencoCentri = New List(Of StrutturaElenco)

        qs = "SELECT Codice, Descri, Gruppo FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO
        If gruppo <> 0 Then qs &= " WHERE Gruppo=" & gruppo.ToString
        qs &= " ORDER BY Gruppo, Codice "

        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                dr = dt.Rows(i)
                With dr
                    NC = New StrutturaElenco
                    NC.Codice = ClsLeggiCampi.Leggi_Text(.Item("Codice"))
                    NC.Descri = ClsLeggiCampi.Leggi_Text(.Item("Descri"))
                    NC.Gruppo = ClsLeggiCampi.Leggi_Inte(.Item("gruppo"))
                    mElencoCentri.Add(NC)
                    NC = Nothing
                End With
            Next
        End If

    End Sub

    Public Sub Leggi_Elenco_x_Combo(ByVal myDB As ClsDatabase, ByVal gruppo%)
        Dim dt As DataTable
        Dim dr As DataRow
        Dim qs As String

        mElencoCombo = New List(Of String)

        qs = "SELECT Codice, Descri, Gruppo FROM " & ClsDatabase.PIANOCONTI_CENTRI_COSTO
        If gruppo <> 0 Then qs &= " WHERE Gruppo=" & gruppo.ToString
        qs &= " ORDER BY Gruppo, Codice "

        dt = myDB.Leggi_Query(qs)
        If dt IsNot Nothing Then
            If dt.Rows.Count > 0 Then
                For i% = 0 To dt.Rows.Count - 1
                    dr = dt.Rows(i)
                    With dr
                        mElencoCombo.Add(ClsLeggiCampi.Leggi_Text(.Item("Codice")) & " " & ClsLeggiCampi.Leggi_Text(.Item("Descri")))
                    End With
                Next
            End If
        End If

    End Sub

    Public Sub Leggi_Conti_per_Centro(ByVal myDB As ClsDatabase, ByVal codice$, ByVal descri$, ByVal gruppo%)
        Dim dt As DataTable
        Dim dr As DataRow
        Dim qs As String
        Dim NC As StrutturaContoSingoloCentro
        mElencoSingolo = New List(Of StrutturaContoSingoloCentro)

        qs = "SELECT Conto,Descri FROM " & ClsDatabase.PIANOCONTI
        Select Case gruppo
            Case 1
                qs &= " WHERE Centro=True AND cc1='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case 2
                qs &= " WHERE Centro=True AND cc2='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case 3
                qs &= " WHERE Centro=True AND cc3='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case 4
                qs &= " WHERE Centro=True AND cc4='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case 5
                qs &= " WHERE Centro=True AND cc5='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case 9
                qs &= " WHERE Centro=True AND cc9='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
            Case Else
                qs &= " WHERE Centro=True AND (cc1='" & ClsScriviCampi.Scrivi_Text(codice) & "' OR cc2='" & ClsScriviCampi.Scrivi_Text(codice) & "' "
                qs &= " OR cc3='" & ClsScriviCampi.Scrivi_Text(codice) & "' OR cc4='" & ClsScriviCampi.Scrivi_Text(codice) & "' OR cc5='" & ClsScriviCampi.Scrivi_Text(codice) & "' OR cc9='" & ClsScriviCampi.Scrivi_Text(codice) & "' ) "
        End Select

        qs &= " ORDER BY Conto"

        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                dr = dt.Rows(i)
                With dr
                    NC = New StrutturaContoSingoloCentro
                    NC.Conto = ClsLeggiCampi.Leggi_Text(.Item("Conto"))
                    NC.Descri = ClsLeggiCampi.Leggi_Text(.Item("Descri"))
                    NC.Centro = codice & "  " & descri
                    mElencoSingolo.Add(NC)
                    NC = Nothing
                End With
            Next
        End If

    End Sub

    Public Sub Ritorna_Esplosione_Conti(ByVal myDB As ClsDatabase, Optional ByVal gruppo% = 0)
        Dim dt As DataTable
        Dim dr As DataRow
        Dim qs As String
        Dim NC As StrutturaConto
        mElencoConti = New List(Of StrutturaConto)

        qs = "SELECT DISTINCT C.Conto,C.Descri, C1.Codice AS Cod1, C2.Codice AS Cod2, C3.Codice AS Cod3, C4.Codice AS Cod4, C5.Codice AS Cod5, C9.Codice AS Cod9, C1.Descri AS Centro1, C2.Descri AS Centro2, C3.Descri AS Centro3, C4.Descri AS Centro4, C5.Descri AS Centro5, C9.Descri AS Centro9 "
        qs &= " FROM ((((((Pdc AS C LEFT JOIN Centri AS C1 ON C.CC1=C1.Codice) "
        qs &= " LEFT JOIN Centri AS C2 ON C.CC2=C2.Codice) "
        qs &= " LEFT JOIN Centri AS C3 ON C.CC3=C3.Codice) "
        qs &= " LEFT JOIN Centri AS C4 ON C.CC4=C4.Codice) "
        qs &= " LEFT JOIN Centri AS C5 ON C.CC5=C5.Codice) "
        qs &= " LEFT JOIN Centri AS C9 ON C.CC9=C9.Codice) "
        qs &= " WHERE C.Centro=True AND (C1.Gruppo=1 OR isnull(C1.Gruppo)=True) AND (C2.Gruppo=2 OR isnull(C2.Gruppo)=True) "
        qs &= " AND (C3.Gruppo=3 OR isnull(C3.Gruppo)=True) AND (C4.Gruppo=4 OR isnull(C4.Gruppo)=True) AND (C5.Gruppo=5 OR isnull(C5.Gruppo)=True)  AND (C9.Gruppo=9 OR isnull(C9.Gruppo)=True)"

        Select Case gruppo
            Case 1
                qs &= " AND C1.Gruppo=1 "
            Case 2
                qs &= " AND C2.Gruppo=2 "
            Case 3
                qs &= " AND C3.Gruppo=3 "
            Case 4
                qs &= " AND C4.Gruppo=4 "
            Case 5
                qs &= " AND C5.Gruppo=5 "
            Case 9
                qs &= " AND C9.Gruppo=9 "
        End Select
        qs &= " ORDER BY C.Conto"
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                dr = dt.Rows(i)
                With dr
                    NC = New StrutturaConto
                    NC.Conto = ClsLeggiCampi.Leggi_Text(.Item("Conto"))
                    NC.Descri = ClsLeggiCampi.Leggi_Text(.Item("Descri"))
                    NC.Centro1 = ClsLeggiCampi.Leggi_Text(.Item("Cod1")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro1"))
                    NC.Centro2 = ClsLeggiCampi.Leggi_Text(.Item("Cod2")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro2"))
                    NC.Centro3 = ClsLeggiCampi.Leggi_Text(.Item("Cod3")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro3"))
                    NC.Centro4 = ClsLeggiCampi.Leggi_Text(.Item("Cod4")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro4"))
                    NC.Centro5 = ClsLeggiCampi.Leggi_Text(.Item("Cod5")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro5"))
                    NC.Centro9 = ClsLeggiCampi.Leggi_Text(.Item("Cod9")) & "  " & ClsLeggiCampi.Leggi_Text(.Item("Centro9"))
                    mElencoConti.Add(NC)
                    NC = Nothing
                End With
            Next
        End If

    End Sub

    Public Sub Leggi_Esplosione_Conti_Centri_di_Costo(ByVal myDB As ClsDatabase, ByVal da_data$, ByVal a_data$, ByVal includi_aperture As Boolean, ByVal includi_chiusure As Boolean, ByVal per_data_competenza As Boolean, Optional ByVal filtro_cc1 As String = "")
        Dim dt As DataTable
        Dim dr As DataRow
        Dim qs As String
        Dim NC As StrutturaContoValore
        Dim tab_pnota As String
        Dim campo_data As String

        If per_data_competenza = True Then
            tab_pnota = ClsDatabase.PNOTARIGHE_APPOGGIO
            campo_data = "DtaComp"
        Else
            tab_pnota = ClsDatabase.PNOTAR
            campo_data = "DtaReg"
        End If

        mElencoContiValori = New List(Of StrutturaContoValore)

        qs = "SELECT  R.Conto,C.Descri, R.CC1, R.CC2,R.CC3,R.CC4,R.CC5,R.CC9, "


        qs &= " SUM(CASE WHEN R.DareAvere=4980736 THEN R.Importo ELSE 0 END) AS TotDare, SUM(CASE WHEN R.DareAvere=4980737 THEN R.Importo ELSE 0 END) AS TotAvere "

        qs &= " FROM Pdc AS C LEFT JOIN " & tab_pnota & " AS R ON R.Conto=C.Conto " 'where c.centro = true tolto in data 02/08/21
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "R." & campo_data, da_data, a_data)
        If includi_aperture = False Then
            qs &= " AND R.TipoPNota<>" & Cls_Contabilita.TIPO_PNOTA_APER
        End If
        If includi_chiusure = False Then
            qs &= " AND R.TipoPNota<>" & Cls_Contabilita.TIPO_PNOTA_CHIU
        End If

        If Not Cls_GF.Vuoto(filtro_cc1) Then
            qs &= " AND R.CC1='" & ClsScriviCampi.Scrivi_Text(filtro_cc1) & "' "
        End If

        qs &= " GROUP BY R.Conto, C.Descri, R.CC1, R.CC2, R.CC3, R.CC4,R.CC5,R.CC9 ORDER BY R.Conto,R.CC1,R.CC2,R.CC3,R.CC4,R.CC5,R.CC9 "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            For i% = 0 To dt.Rows.Count - 1
                dr = dt.Rows(i)
                With dr



                    NC = New StrutturaContoValore
                    NC.Conto = ClsLeggiCampi.Leggi_Text(.Item("Conto"))
                    NC.Descri = ClsLeggiCampi.Leggi_Text(.Item("Descri"))
                    NC.Centro1 = ClsLeggiCampi.Leggi_Text(.Item("CC1"))
                    NC.Centro2 = ClsLeggiCampi.Leggi_Text(.Item("CC2"))
                    NC.Centro3 = ClsLeggiCampi.Leggi_Text(.Item("CC3"))
                    NC.Centro4 = ClsLeggiCampi.Leggi_Text(.Item("CC4"))
                    NC.Centro5 = ClsLeggiCampi.Leggi_Text(.Item("CC5"))
                    NC.Centro9 = ClsLeggiCampi.Leggi_Text(.Item("CC9"))
                    NC.TotDare = ClsLeggiCampi.Leggi_Decimal(.Item("TotDare"))
                    NC.TotAver = ClsLeggiCampi.Leggi_Decimal(.Item("TotAvere"))
                    NC.Saldo = NC.TotDare - NC.TotAver
                    NC.DescCC = ""
                    If Not Cls_GF.Vuoto(NC.Centro1) Then NC.DescCC &= Ritorna_Descrizione(myDB, 1, NC.Centro1)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    If Not Cls_GF.Vuoto(NC.Centro2) Then NC.DescCC &= Ritorna_Descrizione(myDB, 2, NC.Centro2)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    If Not Cls_GF.Vuoto(NC.Centro3) Then NC.DescCC &= Ritorna_Descrizione(myDB, 3, NC.Centro3)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    If Not Cls_GF.Vuoto(NC.Centro4) Then NC.DescCC &= Ritorna_Descrizione(myDB, 4, NC.Centro4)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    If Not Cls_GF.Vuoto(NC.Centro5) Then NC.DescCC &= Ritorna_Descrizione(myDB, 5, NC.Centro5)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    If Not Cls_GF.Vuoto(NC.Centro9) Then NC.DescCC &= Ritorna_Descrizione(myDB, 9, NC.Centro9)
                    If Not Cls_GF.Vuoto(NC.DescCC) Then NC.DescCC &= ","
                    mElencoContiValori.Add(NC)
                    NC = Nothing
                End With
            Next
        End If
    End Sub

    Public Function Ricava_Elenco_Scritture_per_Conti_non_Associati_A_Centri_di_Costo(ByVal conto$, ByVal campo_data$, ByVal da_data$, ByVal a_data$) As DataTable
        Dim dt As DataTable
        Dim qs As String
        Dim e_ricavo As Boolean = False
        Dim tabella$

        If campo_data.ToLower = "dtareg" Then
            campo_data = "R.DtaReg"
            tabella = ClsDatabase.PNOTAR
        Else
            campo_data = "R.DtaComp"
            tabella = ClsDatabase.PNOTARIGHE_APPOGGIO
        End If
        Dim myDB As New ClsDatabase(False)
        'verifica se conto è costo o ricavo
        qs = "SELECT M.natura FROM " & ClsDatabase.MASTRI & " AS M INNER JOIN " & ClsDatabase.PIANOCONTI & " AS C ON C.Mastro = M.Mastro "
        qs &= " WHERE C.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            If ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("natura")) = Cls_Contabilita.Pdc_V_Ricavi Then e_ricavo = True
        End If
        If e_ricavo = True Then
            qs = " Select r.IDPnota AS Id,T.DtaReg, T.DtaDoc, I.NrDoc, I.CliFor AS Cliente, isnull(X.ragsoc,'') AS RagSociale, CASE WHEN r.dareavere=" & Cls_Contabilita.DareAvere_Avere.ToString & " THEN r.Importo ELSE -r.Importo END AS Importo, r.Nota, " & campo_data & " AS DataRif from " & tabella & " As r inner join pnota As t On t.idpnota = r.idpnota left join pniva As i On i.idpnota=r.idpnota left join cfanagra as x on x.clifor=i.clifor and x.tipoclifor=i.tipoclifor where r.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' and r.cc9='-' "
            qs &= " And " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, campo_data, da_data, a_data)
            qs &= " ORDER BY " & campo_data & ", r.IDPnota"
        Else
            qs = " Select r.IDPnota AS Id,T.DtaReg, T.DtaDoc, I.NrDoc, I.CliFor AS Fornitore, isnull(X.ragsoc,'') AS RagSociale, CASE WHEN r.dareavere=" & Cls_Contabilita.DareAvere_Dare.ToString & " THEN r.Importo ELSE -r.Importo END AS Importo, r.Nota, " & campo_data & " AS DataRif from " & tabella & " As r inner join pnota As t On t.idpnota = r.idpnota left join pniva As i On i.idpnota=r.idpnota left join cfanagra as x on x.clifor=i.clifor and x.tipoclifor=i.tipoclifor  where r.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' and r.cc1='-' and r.cc2='-' and r.cc3='-' and r.cc4='-' and r.cc5='-' "
            qs &= " And " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, campo_data, da_data, a_data)
            qs &= " ORDER BY " & campo_data & ", r.IDPnota"
        End If
        dt = myDB.Leggi_Query(qs)

        myDB.Finalizza_e_Chiudi_Connessione()
        Return dt
    End Function
    Public Function Ricava_Elenco_Scritture_per_Conti_Associati_A_Centro_di_Costo(ByVal conto$, ByVal strcentri$, ByVal campo_data$, ByVal da_data$, ByVal a_data$) As DataTable
        Dim dt As DataTable
        Dim qs As String
        Dim e_ricavo As Boolean = False
        Dim tabella$

        If campo_data.ToLower = "dtareg" Then
            campo_data = "R.DtaReg"
            tabella = ClsDatabase.PNOTAR
        Else
            campo_data = "R.DtaComp"
            tabella = ClsDatabase.PNOTARIGHE_APPOGGIO
        End If

        Dim cc1$, cc2$, cc3$, cc4$, cc5$, cc9$

        Try
            cc1 = strcentri.Substring(0, 2)
            cc2 = strcentri.Substring(2, 2)
            cc3 = strcentri.Substring(4, 2)
            cc4 = strcentri.Substring(6, 2)
            cc5 = strcentri.Substring(8, 2)
            cc9 = strcentri.Substring(10, 2)
        Catch ex As Exception
            cc1 = ""
            cc2 = ""
            cc3 = ""
            cc4 = ""
            cc5 = ""
            cc9 = ""
        End Try
        If cc1 = "__" Then cc1 = "-"
        If cc2 = "__" Then cc2 = "-"
        If cc3 = "__" Then cc3 = "-"
        If cc4 = "__" Then cc4 = "-"
        If cc5 = "__" Then cc5 = "-"
        If cc9 = "__" Then cc9 = "-"

        Dim myDB As New ClsDatabase(False)
        'verifica se conto è costo o ricavo
        qs = "SELECT M.natura FROM " & ClsDatabase.MASTRI & " AS M INNER JOIN " & ClsDatabase.PIANOCONTI & " AS C ON C.Mastro = M.Mastro "
        qs &= " WHERE C.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            If ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("natura")) = Cls_Contabilita.Pdc_V_Ricavi Then e_ricavo = True
        End If
        If e_ricavo = True Then
            qs = " Select r.IDPnota AS Id,T.DtaReg, T.DtaDoc, I.NrDoc, I.CliFor AS Cliente, isnull(X.ragsoc,'') AS RagSociale, CASE WHEN r.dareavere=" & Cls_Contabilita.DareAvere_Avere.ToString & " THEN r.Importo ELSE -r.Importo END AS Importo, r.Nota, " & campo_data & " AS DataRif from " & tabella & " As r inner join pnota As t On t.idpnota = r.idpnota left join pniva As i On i.idpnota=r.idpnota left join cfanagra as x on x.clifor=i.clifor and x.tipoclifor=i.tipoclifor  where r.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' and r.cc9='" & cc9 & "' "
            qs &= " And " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, campo_data, da_data, a_data)
        Else
            qs = " Select r.IDPnota AS Id,T.DtaReg, T.DtaDoc, I.NrDoc, I.CliFor AS Fornitore, isnull(X.ragsoc,'') AS RagSociale, CASE WHEN r.dareavere=" & Cls_Contabilita.DareAvere_Dare.ToString & " THEN r.Importo ELSE -r.Importo END AS Importo, r.Nota, " & campo_data & " AS DataRif from " & tabella & " As r inner join pnota As t On t.idpnota = r.idpnota left join pniva As i On i.idpnota=r.idpnota left join cfanagra as x on x.clifor=i.clifor and x.tipoclifor=i.tipoclifor  where r.conto='" & ClsScriviCampi.Scrivi_Text(conto) & "' and (r.cc1='" & cc1 & "' and r.cc2='" & cc2 & "' and r.cc3='" & cc3 & "' and r.cc4='" & cc4 & "' and r.cc5='" & cc5 & "') "
            qs &= " And " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, campo_data, da_data, a_data)
        End If
        dt = myDB.Leggi_Query(qs)

        myDB.Finalizza_e_Chiudi_Connessione()
        Return dt
    End Function

    Public Function Ritorna_Report(ByVal azienda$, ByVal da_data$, ByVal a_data$, ByVal filtrocc1$, ByVal filtrocc2$, ByVal filtrocc3$, ByVal filtrocc4$, ByVal filtrocc5$, ByVal filtroccp$, ByVal solo_uno_vuoto As Boolean, ByVal filtro_natura As Integer, ByVal filtro_conto As String, ByVal filtro_nota As String) As DataTable
        Dim dt As DataTable

        Dim qs As String
        Dim myDB As New ClsDatabase(False)
        qs = "SELECT T.idpnota, T.dtareg, T.dtadoc, I.nrdoc, I.regiva, I.nrprot, R.conto, C.descri, isnull(I.clifor,R.clifor) AS clifor, R.importo, R.dareavere, R.nota,R.riga, R.cc1, R.cc2, R.cc3, R.cc4, R.cc5, R.cc9, isnull(I.statodoc,0) as statodoc "
        qs &= " FROM [" & azienda & "].dbo.PNota AS T INNER JOIN [" & azienda & "].dbo.PNotaR AS R "
        qs &= " ON T.idpnota = R.idpnota "
        qs &= " INNER JOIN [" & azienda & "].dbo.Pdc AS C ON C.conto = R.conto "
        qs &= " INNER JOIN [" & azienda & "].dbo.Mastri AS M ON M.mastro = C.mastro "
        qs &= " LEFT JOIN [" & azienda & "].dbo.PNIva AS I ON T.idpnota = I.idpnota "
        qs &= " WHERE " & Cls_GF.Scrivi_Intervallo_Date_Query(myDB, "T.dtareg", da_data, a_data)
        'punta alla natura del conto  (costi-ricavi)
        If filtro_natura = 0 Then
            qs &= " AND M.natura in (" & Cls_Contabilita.Pdc_V_Costi.ToString & "," & Cls_Contabilita.Pdc_V_Ricavi & ") "
        Else
            qs &= " AND M.natura=" & filtro_natura.ToString
        End If
        If Not Cls_GF.Vuoto(filtro_conto) Then
            qs &= " AND R.conto='" & ClsScriviCampi.Scrivi_Text(filtro_conto) & "' "
        End If
        If Not Cls_GF.Vuoto(filtro_nota) Then
            qs &= " AND R.nota like '%" & ClsScriviCampi.Scrivi_Text(filtro_nota) & "%' "
        End If

        'qs &= " AND C.centro = 1 "
        qs &= " ORDER BY T.idpnota "
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        'esegui filtri 


        Dim drs() As DataRow

        If solo_uno_vuoto = False Then

            'CC1
            If filtrocc1 <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc1='" & filtrocc1 & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt.Rows.Clear()
                    End If
                Catch
                    dt.Rows.Clear()
                End Try
            End If
            'CC2
            If filtrocc2 <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc2='" & filtrocc2 & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt = Nothing
                    End If
                Catch
                    dt = Nothing
                End Try
            End If
            'CC3
            If filtrocc3 <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc3='" & filtrocc3 & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt = Nothing
                    End If
                Catch
                    dt = Nothing
                End Try
            End If
            'CC4
            If filtrocc4 <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc4='" & filtrocc4 & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt = Nothing
                    End If
                Catch
                    dt = Nothing
                End Try
            End If
            'CC5
            If filtrocc5 <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc5='" & filtrocc5 & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt = Nothing
                    End If
                Catch
                    dt = Nothing
                End Try
            End If
            'CCP
            If filtroccp <> "all" And dt.Rows.Count > 0 Then
                Try
                    drs = dt.Select("cc9='" & filtroccp & "'")
                    If drs.Count > 0 Then
                        dt = drs.CopyToDataTable
                    Else
                        dt = Nothing
                    End If
                Catch
                    dt = Nothing
                End Try
            End If
        Else
            Dim dtapp As DataTable = dt.Clone
            For Each dr As DataRow In dt.Rows
                If Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("cc1"))) Or Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("cc2"))) _
                    Or Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("cc3"))) Or Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("cc4"))) _
                    Or Cls_GF.Vuoto(ClsLeggiCampi.Leggi_Text(dr.Item("cc5"))) Then
                    dtapp.Rows.Add(dr.ItemArray)
                End If
            Next
            dt = dtapp.Copy
        End If

        Return dt
    End Function
End Class
