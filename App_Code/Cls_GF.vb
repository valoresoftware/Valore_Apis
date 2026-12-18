Option Explicit On

#Region "Dichiarazione degli imports"
Imports System.Data.OleDb
Imports System.Data
Imports System.Collections.Generic
Imports System.Net
Imports System.IO
Imports System.IdentityModel.Tokens
#End Region

' Valore - errore 0018
Public Enum tipoEvento
    SoloValoriNumerici = 1
    SoloValoriInteri = 2
    SoloValoriData = 3
    SoloValoriOra = 4
    SoloValoriNumericiPositivi = 5
    SoloValoriInteriPositivi = 6
    ControlloDataValida = 7
    ControlloOraValida = 8
    SoloValoriFormula = 9
    ControlloCodiceFiscale = 10
    LimiteNumeroCaratteri = 11
    SoloValoriSenzaSpazi = 12
    SoloValoriNumerazioni = 13
End Enum



Public Class Cls_GF



    Public Shared max_num_caratteri_cella_griglia As Integer
    Public Shared colonna_griglia As Integer
    Public Shared formato_colonna As Formattazione.Tipo_Formattazione
    Public Shared contatore As Label
    Public Shared Intestazione_Ditta As String = ""

    Public Shared Function Password_Temporanea() As String
        Dim gg, mm, aa, h, m As Integer
        gg = Date.Now.Day
        mm = Date.Now.Month
        aa = Date.Now.Year
        h = Date.Now.Hour
        m = Date.Now.Minute
        'anno da 0-99
        'mese da 1-12
        'giorno da 1-31
        'ore da 0-23
        'min da 0-59
        Dim ret As String
        Dim val As Integer
        Dim n1, n2, n3 As Integer
        Dim str As String
        val = gg * mm * aa * h
        str = Metti_Zeri(val.ToString, 6)
        Integer.TryParse(str, val)
        n1 = CType(Math.Truncate(val / 2000), Integer)
        n2 = CType(Math.Truncate(val / 3000), Integer)
        n3 = CType(Math.Truncate(val / 4000), Integer)
        If n1 > 999 Then n1 = CType(Math.Truncate(n1 / 100), Integer)
        If n2 > 999 Then n2 = CType(Math.Truncate(n2 / 100), Integer)
        If n3 > 999 Then n3 = CType(Math.Truncate(n3 / 100), Integer)
        If n1 > 99 Then n1 = CType(Math.Truncate(n1 / 10), Integer)
        If n2 > 99 Then n2 = CType(Math.Truncate(n2 / 10), Integer)
        If n3 > 99 Then n3 = CType(Math.Truncate(n3 / 10), Integer)
        If n1 < 10 Then n1 += 10
        If n2 < 10 Then n2 += 20
        If n3 < 10 Then n3 += 30
        ret = n1.ToString & n2.ToString & n3.ToString
        Return ret
    End Function


    Public Shared Function Ricava_Data_di_Nascita_da_Codice_Fiscale(ByVal codfisc$) As String
        If Vuoto(codfisc) Then Return String.Empty
        Dim ret As String
        ret = ""
        Try
            Dim Y As Integer, D As Integer, M As Integer, sM As String
            Dim arrM() As String = {"A", "B", "C", "D", "E", "H", "L", "M", "P", "R", "S", "T"}



            Y = CInt(codfisc.Substring(6, 2))

            If Y < (Date.Now.Year - 2000) Then
                Y = Y + 2000
            Else
                Y = Y + 1900
            End If

            sM = codfisc.Substring(8, 1)

            For D = 0 To 11
                If sM = arrM(D) Then
                    M = D + 1
                    Exit For
                End If
            Next

            D = CInt(codfisc.Substring(9, 2))

            If D > 31 Then
                D -= 40
            End If
            Try
                ret = Data_Stringa(Crea_Data(D, M, Y))
            Catch
            End Try

        Catch

        End Try

        Return ret
    End Function

    Public Shared Function Ritorna_Dato_DB(ByVal tabella$, ByVal campo_da_recuperare$, filtro$, ByRef myDB As ClsDatabase) As Object
        Dim chiudi As Boolean
        If myDB Is Nothing Then
            myDB = New ClsDatabase(False)
            chiudi = True
        Else
            chiudi = False
        End If
        Dim qs As String
        Dim dt As DataTable = Nothing
        Dim ret As Object
        qs = "SELECT " & campo_da_recuperare & " FROM " & tabella & " WHERE " & filtro
        Try
            dt = myDB.Leggi_Query(qs)
        Catch
            ret = Nothing
        End Try
        If chiudi = True Then myDB.Finalizza_e_Chiudi_Connessione()
        If dt Is Nothing Then Return Nothing

        If dt.Rows.Count > 0 Then
            Return dt.Rows(0).Item(0)
        Else
            Return Nothing
        End If

    End Function

    Public Shared Function Controllo_Data_Valida(ByVal valore As Object) As Boolean
        Dim testo_data As String
        If valore Is Nothing = False Then
            testo_data = Crea_Formato_Data_da_Stringa_Senza_Separatori(valore)
            Dim DataInse As Date
            Return Date.TryParse(testo_data, DataInse)
        End If
        Return True
    End Function

    Public Shared Function Sessione_Gia_in_Esecuzione(ByRef myDB As ClsDatabase, ByVal sessione As Integer, ByVal dbname As String) As Boolean
        Dim qs As String
        Dim dt As DataTable

        Dim datas As DateTime
        qs = "SELECT TOP 1 chiuso,data FROM Webs.dbo._Sessions WHERE chiamata=" & sessione.ToString
        qs &= " AND dbname='" & ClsScriviCampi.Scrivi_Text(dbname) & "' AND chiuso=false AND DATEDIFF(ss, data,GETDATE())<5 "
        qs &= " ORDER BY id DESC "
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then

            Return True
        Else
            Return False
        End If
    End Function

    Public Shared Function Crea_Formato_Data_da_Stringa_Senza_Separatori(ByVal valore As Object) As String
        Dim ret As String, val As String, stringa_data As String
        If valore Is Nothing = False Then
            val = valore.ToString
            If val.IndexOf("/"c) = -1 Then
                If val.Length = 4 Then
                    Dim gg As Integer, mm As Integer, aa As Integer
                    'check ggmm
                    Integer.TryParse(val.Substring(0, 2), gg)
                    Integer.TryParse(val.Substring(2, 2), mm)
                    aa = Date.Now.Year
                    stringa_data = gg.ToString & "/" & mm.ToString & "/" & aa.ToString
                    If Date.TryParse(stringa_data, Nothing) = True Then
                        ret = Formattazione.Formatta(stringa_data, Formattazione.Tipo_Formattazione.Data)
                    Else
                        ret = String.Empty
                    End If
                    Return ret
                End If
                If val.Length = 6 Or val.Length = 8 Then
                    Dim gg As Integer, mm As Integer, aa As Integer
                    'check ggmmaaaa-ggmmaa
                    Integer.TryParse(val.Substring(0, 2), gg)
                    Integer.TryParse(val.Substring(2, 2), mm)
                    Integer.TryParse(val.Substring(4), aa)
                    If aa.ToString.Length < 4 Then Integer.TryParse(Date.Now.Year.ToString.Substring(0, 2) & Metti_Zeri(aa.ToString, 2), aa)
                    stringa_data = gg.ToString & "/" & mm.ToString & "/" & aa.ToString
                    If Date.TryParse(stringa_data, Nothing) = True Then
                        ret = Formattazione.Formatta(stringa_data, Formattazione.Tipo_Formattazione.Data)
                    Else
                        'check aaaammgg-aammgg
                        Integer.TryParse(val.Substring(val.Length - 2, 2), gg)
                        Integer.TryParse(val.Substring(val.Length - 4, 2), mm)
                        Integer.TryParse(val.Substring(0, val.Length - 4), aa)
                        If aa.ToString.Length < 4 Then Integer.TryParse(Date.Now.Year.ToString.Substring(0, 2) & Metti_Zeri(aa.ToString, 2), aa)
                        stringa_data = gg.ToString & "/" & mm.ToString & "/" & aa.ToString
                        If Date.TryParse(stringa_data, Nothing) = True Then
                            ret = Formattazione.Formatta(stringa_data, Formattazione.Tipo_Formattazione.Data)
                        Else
                            ret = String.Empty
                        End If
                    End If
                Else
                    ret = String.Empty
                End If
            Else
                ret = val
            End If
        Else
            ret = String.Empty
        End If
        Return ret
    End Function



    Public Shared Function Formatta_Ora_Valida(ByVal valore As String) As String
        Dim ret As String
        Dim oravalida As Boolean = True
        Dim hh, mm As Integer


        If valore.IndexOf(":") = -1 Then
            If Microsoft.VisualBasic.IsNumeric(valore) = False Then
                oravalida = False
            Else
                Integer.TryParse(valore, hh)
                If hh < 0 Or hh > 23 Then
                    oravalida = False
                Else
                    mm = 0
                End If
            End If
        Else

            Dim valori_ora() As String = valore.Split(":"c)
            Try
                hh = CType(valori_ora(0), Integer)
            Catch ex As Exception
                hh = -1
            End Try
            Try
                mm = CType(valori_ora(1), Integer)
            Catch ex As Exception
                mm = -1
            End Try
            If hh < 0 Or mm < 0 Or hh > 23 Or mm > 59 Then
                oravalida = False
            End If
        End If
        If oravalida = False Then
            ret = String.Empty
        Else
            If hh < 10 Then ret = "0" & hh.ToString Else ret = hh.ToString
            ret += ":"
            If mm < 10 Then ret += "0" & mm.ToString Else ret += mm.ToString
        End If
        Return ret
    End Function


    Public Shared Function Metti_Zeri(ByVal numero&) As String
        Dim ret As String

        Select Case numero
            Case Is < 10 : ret = "0000" & numero
            Case Is < 100 : ret = "000" & numero
            Case Is < 1000 : ret = "00" & numero
            Case Is < 10000 : ret = "0" & numero
            Case Else
                ret = CStr(numero)
        End Select

        Return ret
    End Function

    Public Shared Function Metti_Zeri(ByVal numero As String, ByVal lunghezza As Integer) As String
        Dim ret As String
        Dim lung As Integer
        lung = numero.Length
        ret = ""
        For i As Integer = 1 To lunghezza - lung
            ret &= "0"
        Next
        ret &= numero
        Return ret
    End Function



    Public Function Ritorna_Primo_Ultimo_Record(ByVal quale As Integer, ByVal nome_campo As String, ByVal nome_tabella As String) As String

        Dim myDB As New ClsDatabase(True)
        Dim queryString As String, ret As String
        Dim dt As DataTable
        Try
            ret = String.Empty
            queryString = String.Empty

            If quale = 1 Then queryString = "SELECT " & nome_campo & " FROM " & nome_tabella & " ORDER BY " & nome_campo & " ASC;"
            If quale = 2 Then queryString = "SELECT " & nome_campo & " FROM " & nome_tabella & " ORDER BY " & nome_campo & " DESC;"
            dt = myDB.Leggi_Query(queryString)
            If dt.Rows.Count > 0 Then
                ret = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item(nome_campo))
            End If

        Catch
            ret = ""
        End Try
        myDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function

    Public Shared Function Ritorna_Nome_Mese(ByVal nMese As Integer) As String
        If nMese > 12 Then nMese -= 12
        If nMese < 1 Then nMese += 12
        Select Case nMese
            Case 1 : Return "Gennaio"
            Case 2 : Return "Febbraio"
            Case 3 : Return "Marzo"
            Case 4 : Return "Aprile"
            Case 5 : Return "Maggio"
            Case 6 : Return "Giugno"
            Case 7 : Return "Luglio"
            Case 8 : Return "Agosto"
            Case 9 : Return "Settembre"
            Case 10 : Return "Ottobre"
            Case 11 : Return "Novembre"
            Case 12 : Return "Dicembre"
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Ritorna_Numero_Mese(ByVal Mese As String) As Integer
        Select Case Mese.ToLower
            Case "gennaio" : Return 1
            Case "febbraio" : Return 2
            Case "marzo" : Return 3
            Case "aprile" : Return 4
            Case "maggio" : Return 5
            Case "giugno" : Return 6
            Case "luglio" : Return 7
            Case "agosto" : Return 8
            Case "settembre" : Return 9
            Case "ottobre" : Return 10
            Case "novembre" : Return 11
            Case "dicembre" : Return 12
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function Arrotonda_Qta(ingresso As Double, ByVal ndecimali As Integer) As Double
        Dim uscita As Double, moltiplicatore As Double, prova1 As Double
        Dim segno As Integer

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = (10 ^ ndecimali)
        prova1 = (ingresso * moltiplicatore) + 0.49
        uscita = Microsoft.VisualBasic.Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Return uscita
    End Function

    Public Shared Function Ritorna_Valore_Massimo_Y(ByVal nomeArray() As Double) As Double
        Dim max As Double = 0
        For i As Integer = 0 To nomeArray.Length - 1
            If nomeArray(i) > max Then max = nomeArray(i)
        Next
        Return max
    End Function

    Public Shared Function Data_Short(ByVal data_long As String) As String
        Dim ret As String
        Dim data_conv As Date
        If Date.TryParse(data_long, data_conv) = True Then
            ret = data_conv.ToString("dd/MM/yy")
        Else
            ret = data_long
        End If
        Return ret
    End Function

    Public Shared Sub Ritorna_Ore_Minuti(ByVal orario As String, ByRef ore As Integer, ByRef minuti As Integer)
        Dim pos As Integer
        If String.IsNullOrEmpty(orario) = False Then
            pos = orario.IndexOf(":")
            If pos = 0 Then pos = orario.IndexOf(".")
            If pos <> -1 Then
                Integer.TryParse(orario.Substring(0, pos), ore)
                Integer.TryParse(orario.Substring(pos + 1), minuti)
            End If
        End If
    End Sub

    Public Shared Function Converti_Tempo_in_Orario(ByVal tempo_ore As Double) As String
        Dim ret As String
        Dim ora_intera As Integer
        Dim tempo_minuti As Double
        Dim minuti As Integer
        If tempo_ore = 0 Then Return String.Empty

        ora_intera = CType(Math.Truncate(tempo_ore), Integer)
        tempo_minuti = tempo_ore - ora_intera
        minuti = CType(Math.Round(tempo_minuti * 60), Integer)
        ret = Cls_GF.Metti_Zeri(ora_intera.ToString, 2) & ":" & Cls_GF.Metti_Zeri(minuti.ToString, 2)

        Return ret
    End Function

    Public Shared Function Converti_Orario_in_Tempo(ByVal orario As String) As Double
        Dim ore As Integer, minuti As Integer
        Dim ret As Double
        Dim minuti_conv As Double
        If Cls_GF.Vuoto(orario) Then ret = 0
        Try
            Ritorna_Ore_Minuti(orario, ore, minuti)

            minuti_conv = Math.Round(minuti / 60, 2)
            ret = Math.Round(ore + minuti_conv, 2)
        Catch
            ret = 0
        End Try
        Return ret
    End Function

    Public Shared Function Converti_Formula_Sconto(ByVal scontoformula As String) As Double
        If String.IsNullOrEmpty(scontoformula) = True Then
            Return 0
        End If

        Dim ris As Double
        Dim i As Integer
        Dim strris As String
        Dim strval As Double
        Try
            strris = String.Empty
            ris = 0
            For i = 0 To scontoformula.Length - 1
                Double.TryParse(strris, strval)
                Select Case scontoformula.Substring(i, 1)
                    Case "+"
                        ris += ((100 - ris) * strval / 100)
                        strris = String.Empty
                    Case "-"
                        ris = ris + ((100 - ris) * strval / 100)
                        strris = "-"
                    Case Else
                        strris += scontoformula.Substring(i, 1)
                End Select
            Next i
            Double.TryParse(strris, strval)
            If strris <> String.Empty Then ris += ((100 - ris) * strval / 100)
            Return ris
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Calcola_Imponibile(ByVal quantita As Double, ByVal valunit As Double, ByVal scontoformula As String) As Double
        Dim imponibile As Double, sconto As Double
        sconto = Converti_Formula_Sconto(scontoformula)
        imponibile = quantita * valunit * (100 - sconto) / 100
        Return Arrotonda_Val(imponibile, 0)
    End Function

    Public Shared Function Arrotonda_Val(ByVal valore As Double, ByVal ndecimali As Integer) As Double

        Return Arr_E(valore, 2)

    End Function

    Public Shared Function Arr_Iva(ingresso As Double, ndecimali As Integer) As Double
        Dim uscita As Double, moltiplicatore As Double, prova1 As Double
        Dim segno As Integer

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = (10 ^ ndecimali)
        prova1 = (ingresso * moltiplicatore) + 0.99
        uscita = Microsoft.VisualBasic.Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Return uscita
    End Function

    Public Shared Function Arr_L(ingresso As Double, ndecimali As Integer) As Double
        Dim uscita As Double, moltiplicatore As Double, prova1 As Double
        Dim segno As Integer

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = (10 ^ ndecimali)
        prova1 = (ingresso * moltiplicatore) + 0.49
        uscita = Microsoft.VisualBasic.Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Return uscita
    End Function

    Public Shared Function Arr_E(ingresso As Double, ndecimali As Integer) As Double
        Dim uscita As Double, moltiplicatore As Double, prova1 As Double
        Dim segno As Integer

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = (10 ^ ndecimali)
        prova1 = (ingresso * moltiplicatore) + 0.5
        uscita = Microsoft.VisualBasic.Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Return uscita
    End Function

    Public Shared Function Arr_E_zero_decimali(ingresso As Double) As Double
        Dim uscita As Double, prova1 As Double
        Dim segno As Integer

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        prova1 = ingresso + 0.5
        uscita = Microsoft.VisualBasic.Fix(prova1)
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Return uscita
    End Function



    Public Shared Function Giorno_della_Settimana(datarif As String) As String
        Dim ret As String
        Try
            Select Case CType(datarif, Date).DayOfWeek
                Case DayOfWeek.Sunday : ret = "Domenica"
                Case DayOfWeek.Monday : ret = "Lunedì"
                Case DayOfWeek.Tuesday : ret = "Martedì"
                Case DayOfWeek.Wednesday : ret = "Mercoledì"
                Case DayOfWeek.Thursday : ret = "Giovedì"
                Case DayOfWeek.Friday : ret = "Venerdì"
                Case DayOfWeek.Saturday : ret = "Sabato"
                Case Else : ret = String.Empty
            End Select
        Catch
            ret = String.Empty
        End Try
        Return ret
    End Function

    Public Shared Function Togli_anno_da_Numero_Documento(ByVal numdoc As String) As String
        Dim ret As String
        Dim num As Integer
        Dim posbarra As Integer
        ret = numdoc
        posbarra = Microsoft.VisualBasic.InStr(1, numdoc, "/")
        If posbarra = 5 Then
            ret = numdoc.Substring(5)
            If Integer.TryParse(ret, num) = True Then
                ret = num.ToString
            Else
                If ret.IndexOf("/"c) <> -1 Then
                    ret = ret.Substring(0, ret.IndexOf("/"c))
                    If Integer.TryParse(ret, num) = True Then ret = num.ToString
                End If

            End If

            'If Microsoft.VisualBasic.IsNumeric(ret) Then numdoc = CStr(GF.CDouble(numdoc))
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_NrRegistrazione_da_Numero_Documento(ByVal numdoc As String) As Long
        Dim ret As Long
        Dim num As String
        num = Togli_anno_da_Numero_Documento(numdoc)
        Long.TryParse(num, ret)
        Return ret
    End Function

    Public Shared Function Torna_Numerico_Protocollo(ByVal protocollo As String) As Integer
        Dim ret As String
        Dim num As Integer
        Dim newret As String

        ret = protocollo
        If Integer.TryParse(protocollo, num) = True Then Return num

        num = 1
        newret = ""
        For i As Integer = 0 To ret.Length - 1
            If Microsoft.VisualBasic.IsNumeric(ret.Substring(i, 1)) Then newret &= ret.Substring(i, 1)
        Next
        ret = newret

        If Integer.TryParse(ret, num) = True Then Return num


        Return num
    End Function

    Public Shared Function A_Capo_Mail() As String
        Return "<br />"
    End Function

    Public Shared Function A_Capo() As String
        Return Environment.NewLine
    End Function

    Public Shared Function Giorni_Mese(ByVal anno As Integer, ByVal mese As Integer) As Integer
        If mese < 1 Then mese += 12 : anno -= 1
        If mese > 12 Then mese -= 12 : anno += 1
        Return Date.DaysInMonth(anno, mese)
    End Function

    Public Shared Function Crea_Data(ByVal giorno As Integer, ByVal mese As Integer, ByVal anno As Integer) As Date
        Dim ret As Date
        Dim stringa_data As String
        'verifica giorni - mesi x cambio passo anno
        Try
            If giorno < 1 Then mese -= 1
            If mese < 1 Then mese += 12 : anno -= 1
            If giorno > Giorni_Mese(anno, mese) Then giorno = 1 : mese += 1
            If mese > 12 Then mese -= 12 : anno += 1
            If giorno < 1 Then giorno = Giorni_Mese(anno, mese)

            stringa_data = anno.ToString
            If mese < 10 Then stringa_data &= "0" & mese.ToString Else stringa_data &= mese.ToString
            If giorno < 10 Then stringa_data &= "0" & giorno.ToString Else stringa_data &= giorno.ToString
            ret = DateTime.ParseExact(stringa_data, "yyyyMMdd", New System.Globalization.DateTimeFormatInfo)
        Catch
            ret = DateTime.ParseExact("19000101", "yyyyMMdd", New System.Globalization.DateTimeFormatInfo)
        End Try
        Return ret
    End Function

    Public Shared Function Vuoto(ByVal dato As Object) As Boolean
        Dim ret As Boolean
        If dato Is Nothing = False Then
            If dato.ToString.Trim = "-" Then
                ret = True
            Else
                ret = String.IsNullOrEmpty(dato.ToString.Trim)
            End If
        Else
            ret = True
        End If
        Return ret
    End Function



    Public Shared Function Confronto_Date(ByVal data1 As String, ByVal data2 As String) As Integer
        '2 data2<data1  0 data1=data2   1 data1>data2    -1 confronto nn possibile
        Dim ret As Integer
        Dim d1, d2 As Date
        If Date.TryParse(data1, d1) = True And Date.TryParse(data2, d2) = True Then
            Select Case Date.Compare(d1, d2)
                Case -1 : ret = 2
                Case 0 : ret = 0
                Case 1 : ret = 1
            End Select
        Else
            ret = -1
        End If
        Return ret
    End Function

    Public Shared Function Confronto_Date(ByVal data1 As Date, ByVal data2 As Date) As Integer
        '2 data2<data1  0 data1=data2   1 data1>data2    -1 confronto nn possibile

        If data1 = Nothing Or data2 = Nothing Then Return -1

        Dim ret As Integer

        Select Case Date.Compare(data1, data2)
            Case -1 : ret = 2
            Case 0 : ret = 0
            Case 1 : ret = 1
        End Select

        Return ret
    End Function

    Public Shared Function CDeci(ByVal valore As Double) As Decimal
        Dim ret As Decimal
        Try
            ret = CType(valore, Decimal)
        Catch ex As Exception
            ret = 0
        End Try
        Return ret
    End Function



    Public Shared Function Data_Compresa(ByVal data_da_controllare As Date, ByVal data_inizio As Date, ByVal data_fine As Date) As Boolean
        Dim ret As Boolean
        If Not Cls_GF.Vuoto(data_da_controllare) Then
            If Confronto_Date(data_da_controllare.Date, data_inizio.Date) <> 2 And Confronto_Date(data_da_controllare.Date, data_fine.Date) <> 1 Then ret = True Else ret = False
        Else
            ret = False
        End If
        Return ret
    End Function

    Public Shared Function Data_Compresa(ByVal data_da_controllare As String, ByVal data_inizio As String, ByVal data_fine As String) As Boolean
        Dim ret As Boolean
        Dim datai, dataf, datac As Date
        If Not Cls_GF.Vuoto(data_da_controllare) Then
            If Date.TryParse(data_da_controllare, datac) = False Then Return False
            If Date.TryParse(data_inizio, datai) = False Then Return False
            If Date.TryParse(data_fine, dataf) = False Then Return False

            If Confronto_Date(datac, datai) <> 2 And Confronto_Date(datac, dataf) <> 1 Then ret = True Else ret = False
        Else
            ret = False
        End If
        Return ret
    End Function



    Public Shared Function Data_Stringa(ByVal data_rif As Date) As String
        Return data_rif.ToString("dd/MM/yyyy")
    End Function

    Public Shared Function DataOra_Estesa(ByVal data_rif As Date) As String
        Return data_rif.ToString("dd/MM/yyyy HH:mm")
    End Function

    Public Shared Function Ritorna_Mese(ByVal data As String) As Integer
        Dim data_conv As Date
        If Date.TryParse(data, data_conv) = True Then
            Return data_conv.Month
        Else
            Return 0
        End If
    End Function

    Public Shared Function Ritorna_Anno(ByVal data As String) As Integer
        Dim data_conv As Date
        If Date.TryParse(data, data_conv) = True Then
            Return data_conv.Year
        Else
            Return 0
        End If
    End Function



    Public Shared Function ConvertiTEXTtoHTML(ByVal TEXTMsg As String) As String
        TEXTMsg = TEXTMsg.Replace(vbCrLf, "<br />")
        Return TEXTMsg
    End Function



    Public Shared Function ConvertiHTMLtoTEXT(ByVal HTMLMsg As String) As String
        HTMLMsg = HTMLMsg.Replace("<br>", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("<br/>", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("<br />", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("<b>", "")
        HTMLMsg = HTMLMsg.Replace("</b>", "")
        HTMLMsg = HTMLMsg.Replace("<B>", "")
        HTMLMsg = HTMLMsg.Replace("</B>", "")
        HTMLMsg = HTMLMsg.Replace("<h3>", "")
        HTMLMsg = HTMLMsg.Replace("</h3>", "")
        HTMLMsg = HTMLMsg.Replace("<p>", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("</p>", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("<hr>", System.Environment.NewLine)
        HTMLMsg = HTMLMsg.Replace("<hr/>", System.Environment.NewLine)
        Return HTMLMsg
    End Function

    Public Shared Function Sinistra(ByVal stringa As Object, ByVal caratteri As Integer) As String
        Dim ret As String
        If Not Vuoto(stringa) Then
            ret = stringa.ToString
            If ret.Length > caratteri Then
                ret = ret.Substring(0, caratteri)
            End If
        Else
            ret = String.Empty
        End If
        Return ret
    End Function

    Public Shared Function Destra(ByVal stringa As Object, ByVal caratteri As Integer) As String
        Dim ret As String
        If Not Vuoto(stringa) Then
            ret = stringa.ToString
            If ret.Length > caratteri Then
                ret = ret.Substring(ret.Length - caratteri, caratteri)
            End If
        Else
            ret = String.Empty
        End If
        Return ret
    End Function

    Public Shared Function Array_da_Lista(ByVal elenco As List(Of String)) As String()
        Dim lista() As String
        lista = Nothing
        If elenco.Count > 0 Then
            ReDim lista(elenco.Count - 1)
            For i As Integer = 0 To elenco.Count - 1
                lista(i) = elenco(i)
            Next
        End If
        Return lista
    End Function

    Public Shared Function Ordina_Array(ByVal elenco() As String) As String()
        Dim ret() As String
        Dim scambio As String
        ret = elenco

        If ret.Length > 1 Then
            For a As Integer = 0 To ret.Length - 2
                For b As Integer = a + 1 To ret.Length - 1
                    If ret(a) > ret(b) Then
                        scambio = ret(a)
                        ret(a) = ret(b)
                        ret(b) = scambio
                    End If
                Next
            Next
        End If
        Return ret
    End Function

    Public Shared Function Ordina_Lista(ByVal elenco As List(Of String)) As List(Of String)
        Dim ret As List(Of String)
        Dim scambio As String
        ret = elenco

        If ret.Count > 1 Then
            For a As Integer = 0 To ret.Count - 2
                For b As Integer = a + 1 To ret.Count - 1
                    If ret(a).ToUpper > ret(b).ToUpper Then
                        scambio = ret(a)
                        ret(a) = ret(b)
                        ret(b) = scambio
                    End If
                Next
            Next
        End If
        Return ret
    End Function



    Public Shared Function Popola_Lista_da_Tabella(ByVal myDB As ClsDatabase, ByVal nome_tabella As String, ByVal nome_campo As String) As List(Of String)
        Dim ret As New List(Of String)
        Dim queryString As String
        Dim dt As DataTable
        Dim dr As DataRow

        queryString = "SELECT DISTINCT " & nome_campo & " FROM " & nome_tabella & " ORDER BY " & nome_campo & ";"
        Try
            dt = myDB.Leggi_Query(queryString)
            If dt Is Nothing = False Then
                If dt.Rows.Count > 0 Then
                    For i As Integer = 0 To dt.Rows.Count - 1
                        dr = dt.Rows(i)
                        ret.Add(ClsLeggiCampi.Leggi_Text(dr.Item(nome_campo)))
                    Next
                End If
            End If
        Catch ex As Exception
        End Try
        Return ret
    End Function

    Public Shared Function Val_SI(ByVal stringa As String) As Boolean
        If stringa = "Sì" Or stringa = "sì" Or stringa = "SI" Or stringa = "SI'" Or stringa = "Si" Or stringa = "S" Or stringa.ToUpper = "YES" Or stringa.ToUpper = "TRUE" Then Return True Else Return False
    End Function

    Public Shared Sub Lettura_Codici_Estremi(ByVal myDB As ClsDatabase, ByVal tabella As String, ByVal campo As String, ByRef primo As String, ByRef ultimo As String)

        Dim qs_primo As String, qs_ultimo As String
        Dim dt As DataTable
        qs_primo = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & "<>'' AND " & campo & "<>'-' ORDER BY " & campo & " ASC"
        qs_ultimo = "SELECT " & campo & " FROM " & tabella & " WHERE " & campo & "<>'' AND " & campo & "<>'-' ORDER BY " & campo & " DESC"
        primo = String.Empty
        ultimo = String.Empty

        dt = myDB.Leggi_Query(qs_primo)
        If dt.Rows.Count > 0 Then
            primo = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item(campo))
        End If

        dt = myDB.Leggi_Query(qs_ultimo)
        If dt.Rows.Count > 0 Then
            ultimo = ClsLeggiCampi.Leggi_Text(dt.Rows(0).Item(campo))
        End If

    End Sub

    Public Shared Function Scrivi_Data_Query(ByVal myDB As ClsDatabase, ByVal data_rif As String) As String
        Dim ret As String = ""
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = "#" & ClsQuery.ConvertiDataQuery_MDB(data_rif) & "#"

            Case ClsDatabase.TipoOLESQL
                ret = "'" & ClsScriviCampi.Scrivi_Date_SQL(data_rif) & "'"
        End Select
        Return ret
    End Function

    Public Shared Function Scrivi_Double_Query(ByVal myDB As ClsDatabase, ByVal numero As Double) As String
        Dim ret As String
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = ClsQuery.ConvertiNumero_MDB(numero.ToString)
            Case ClsDatabase.TipoOLESQL
                ret = "'" & ClsScriviCampi.Scrivi_Double_SQL(numero) & "'"
        End Select
        Return ret
    End Function

    Public Shared Function Scrivi_Intervallo_Date_QueryMySQL(ByVal nome_campo$, ByVal da_data$, ByVal a_data$) As String
        Dim ret As String
        Dim conv_a_data As Date
        If Date.TryParse(a_data, conv_a_data) = False Then
            conv_a_data = Crea_Data(30, 12, 2070)
        End If
        conv_a_data = conv_a_data.AddDays(1)
        a_data = Data_Stringa(conv_a_data)


        ret = " " & nome_campo & ">='" & ClsScriviCampi.Scrivi_Date_mySQL(da_data) & "' AND " & nome_campo & " <'" & ClsScriviCampi.Scrivi_Date_mySQL(a_data) & "' "

        Return ret
    End Function

    Public Shared Function Scrivi_Intervallo_Date_Query(ByVal myDB As ClsDatabase, ByVal nome_campo As String, ByVal da_data As String, ByVal a_data As String) As String
        Dim ret As String = ""
        Dim conv_a_data As Date
        If Date.TryParse(a_data, conv_a_data) = False Then
            conv_a_data = Crea_Data(30, 12, 2070)
        End If
        conv_a_data = conv_a_data.AddDays(1)
        a_data = Data_Stringa(conv_a_data)
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = " " & nome_campo & ">= as double" & ClsQuery.ConvertiDataQuery_MDB(da_data) & " as double AND " & nome_campo & " < as double" & ClsQuery.ConvertiDataQuery_MDB(a_data) & " as double "


            Case ClsDatabase.TipoOLESQL
                ret = " " & nome_campo & ">='" & ClsScriviCampi.Scrivi_Date_SQL(da_data) & "' AND " & nome_campo & " <'" & ClsScriviCampi.Scrivi_Date_SQL(a_data) & "' "
        End Select
        Return ret
    End Function



    Public Shared Function Scrivi_SubString_Quey(ByVal myDB As ClsDatabase, ByVal campo As String, ByVal inizio As Integer, ByVal numero_caratteri As Integer) As String
        Dim ret As String = ""
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = "MID(" & campo & "," & inizio.ToString & "," & numero_caratteri.ToString & ")"
            Case ClsDatabase.TipoMYSQL
                ret = "SUBSTRING(" & campo & "," & inizio.ToString & "," & numero_caratteri.ToString & ")"
            Case ClsDatabase.TipoOLESQL
                ret = "SUBSTRING(" & campo & "," & inizio.ToString & "," & numero_caratteri.ToString & ")"
        End Select
        Return ret
    End Function

    Public Shared Function Scrivi_Concat_Query(ByVal myDB As ClsDatabase, ByVal campo1 As String, ByVal campo2 As String, ByVal spazia_campi As Boolean) As String
        Dim ret As String = ""

        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB, ClsDatabase.TipoOLESQL
                If spazia_campi = False Then
                    ret = campo1 & " + " & campo2
                Else
                    ret = campo1 & " + ' ' + " & campo2
                End If

            Case ClsDatabase.TipoMYSQL
                If spazia_campi = False Then
                    ret = "CONCAT(" & campo1 & "," & campo2 & ")"
                Else
                    ret = "CONCAT(" & campo1 & ",' '," & campo2 & ")"
                End If

        End Select
        Return ret
    End Function

    Public Shared Function Scrivi_Maiusc_Query(ByVal myDB As ClsDatabase) As String
        Dim ret As String
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = "UCASE"
            Case Else
                ret = "UPPER"
        End Select
        Return ret
    End Function

    Public Shared Function Scrivi_Bool_Query(ByVal myDB As ClsDatabase, ByVal truefalse As Boolean) As String
        Dim ret As String = ""
        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                ret = truefalse.ToString
            Case ClsDatabase.TipoMYSQL
                ret = truefalse.ToString
            Case ClsDatabase.TipoOLESQL
                ret = "'" & truefalse.ToString & "'"
        End Select
        Return ret
    End Function









    Public Shared Function Scrivi_IsNull_Query(ByVal myDB As ClsDatabase, ByVal nome_campo As String, ByVal e_una_stringa As Boolean, Optional ByVal valore_alternativo As String = "0") As String
        Dim ret As String = ""
        Dim valnul As String
        Dim numeronul As Integer
        If e_una_stringa = True Then
            valnul = ClsScriviCampi.Scrivi_Text(valore_alternativo)
        Else
            Integer.TryParse(valore_alternativo, numeronul)
            valnul = numeronul.ToString
        End If


        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                If e_una_stringa = True Then
                    ret = " IIf(ISNULL(" & nome_campo & "),'" & valnul & "'," & nome_campo & ")"
                Else
                    ret = " IIf(ISNULL(" & nome_campo & ")," & valnul & "," & nome_campo & ")"
                End If
            Case ClsDatabase.TipoMYSQL
                If e_una_stringa = True Then
                    ret = " IFNULL(" & nome_campo & ",'" & valnul & "')"
                Else
                    ret = " IFNULL(" & nome_campo & "," & valnul & ")"
                End If
            Case ClsDatabase.TipoOLESQL
                If e_una_stringa = True Then
                    ret = " ISNULL(" & nome_campo & ",'" & valnul & "')"
                Else
                    ret = " ISNULL(" & nome_campo & "," & valnul & ")"
                End If
        End Select
        Return ret

    End Function

    Public Shared Function Scrivi_IsNull_Query(ByVal nome_campo As String, ByVal e_una_stringa As Boolean, Optional ByVal valore_alternativo As String = "0") As String
        Dim ret As String = ""
        Dim valnul As String
        Dim numeronul As Integer
        If e_una_stringa = True Then
            valnul = ClsScriviCampi.Scrivi_Text(valore_alternativo)
        Else
            Integer.TryParse(valore_alternativo, numeronul)
            valnul = numeronul.ToString
        End If


        Select Case ClsDatabase.TipoDB
            Case ClsDatabase.TipoMDB
                If e_una_stringa = True Then
                    ret = " IIf(ISNULL(" & nome_campo & "),'" & valnul & "'," & nome_campo & ")"
                Else
                    ret = " IIf(ISNULL(" & nome_campo & ")," & valnul & "," & nome_campo & ")"
                End If
            Case ClsDatabase.TipoMYSQL
                If e_una_stringa = True Then
                    ret = " IFNULL(" & nome_campo & ",'" & valnul & "')"
                Else
                    ret = " IFNULL(" & nome_campo & "," & valnul & ")"
                End If
            Case ClsDatabase.TipoOLESQL
                If e_una_stringa = True Then
                    ret = " ISNULL(" & nome_campo & ",'" & valnul & "')"
                Else
                    ret = " ISNULL(" & nome_campo & "," & valnul & ")"
                End If
        End Select
        Return ret

    End Function



    Public Shared Function Nome_per_File(ByVal nome As String) As String
        Dim ret As String
        ret = nome
        ret = ret.Replace("""", "_")
        ret = ret.Replace("*", "_")
        ret = ret.Replace("/", "_")
        ret = ret.Replace(":", "_")
        ret = ret.Replace("<", "_")
        ret = ret.Replace(">", "_")
        ret = ret.Replace("?", "_")
        ret = ret.Replace("\", "_")
        ret = ret.Replace("|", "_")
        Return ret
    End Function

    Public Shared Function Test_Valido_Nome_DB(ByVal nome As String) As Boolean
        If nome.Contains(" ") Then Return False
        If nome.Contains("*") Then Return False
        If nome.Contains("/") Then Return False
        If nome.Contains(":") Then Return False
        If nome.Contains("<") Then Return False
        If nome.Contains(">") Then Return False
        If nome.Contains("?") Then Return False
        If nome.Contains("\") Then Return False
        If nome.Contains("|") Then Return False
        Return True
    End Function



    Public Shared Function Torna_Anno(ByVal data_stringa As String) As Integer
        Dim ret As Integer
        Dim data_conv As Date
        If Not Cls_GF.Vuoto(data_stringa) Then
            If Date.TryParse(data_stringa, data_conv) = True Then
                ret = data_conv.Year
            Else
                ret = 0
            End If
        Else
            ret = 0
        End If
        Return ret
    End Function

    Public Shared Function Converti_Numero_Per_Cella_Ordinamento(ByVal numero As Double) As String
        Dim ret As String
        If numero > 0 Then
            ret = Metti_Zeri(Formattazione.Formatta(numero * 100, 0), 16)
        Else
            If numero < 0 Then
                ret = Metti_Zeri("0", 16) & "." & Metti_Zeri(Formattazione.Formatta(1 / Math.Abs(numero) * 100000, 0), 16)
            Else
                ret = Metti_Zeri("0", 16) & "." & "9999999999999999"
            End If
        End If
        Return ret
    End Function

    Public Shared Function Test_Connessione_Server(ByVal indirizzo_ip As String) As Boolean
        If indirizzo_ip.Contains("datimedia") Then Return True
        If indirizzo_ip.Contains("\") Then indirizzo_ip = indirizzo_ip.Substring(0, indirizzo_ip.IndexOf("\"))
        If indirizzo_ip = "62.110.56.100" Then indirizzo_ip = "62.110.56.98"
        Try
            Return My.Computer.Network.Ping(indirizzo_ip)
        Catch ex As Exception
            Return False
        End Try
    End Function


    Public Shared Sub Leggi_Data_e_Ora_da_Stringa_DateTime(ByVal datetime As String, ByRef datastr As String, ByRef orastr As String)
        If Not Cls_GF.Vuoto(datetime) Then
            Dim dataarray() As String = datetime.Split(" "c)
            Try
                datastr = dataarray(0)
                orastr = dataarray(1)
            Catch ex As Exception
                datastr = ""
                orastr = ""
            End Try
        Else
            datastr = ""
            orastr = ""
        End If
    End Sub

    Public Shared Function Ritorna_Tempo_tra_due_Orari(ByVal ora_partenza As String, ByVal ora_arrivo As String) As Double
        Dim ret As Double
        Dim ora_letta As Integer, min_letto As Integer
        Dim ora_p() As String
        Dim ora_a() As String
        Dim min_p As Integer, min_a As Integer
        Dim min_diff As Integer

        ora_p = ora_partenza.Split(":"c)
        ora_a = ora_arrivo.Split(":"c)

        Integer.TryParse(ora_p(0), ora_letta)
        Integer.TryParse(ora_p(1), min_letto)
        min_p = (ora_letta * 60) + min_letto

        Integer.TryParse(ora_a(0), ora_letta)
        Integer.TryParse(ora_a(1), min_letto)
        min_a = (ora_letta * 60) + min_letto

        min_diff = min_a - min_p
        ora_letta = CType(Math.Truncate(min_diff / 60), Integer)
        min_letto = min_diff - (ora_letta * 60)

        ret = ora_letta + Math.Round(min_letto / 60, 2)
        Return ret
    End Function

    Public Shared Sub Ritorna_Estremi_Mesi(ByVal mese1 As String, ByVal mese2 As String, ByVal anno As Integer, ByRef da_data As String, ByRef a_data As String)
        Dim nmese1, nmese2 As Integer
        nmese1 = Ritorna_Numero_Mese(mese1)
        da_data = "01/" & Metti_Zeri(nmese1.ToString, 2) & "/" & anno.ToString
        nmese2 = Ritorna_Numero_Mese(mese2)
        a_data = Metti_Zeri(Date.DaysInMonth(anno, nmese2).ToString, 2) & "/" & Metti_Zeri(nmese2.ToString, 2) & "/" & anno.ToString
    End Sub





    Public Shared Function Torna_Percentuale(ByVal importo As Double, ByVal totale As Double, ByVal decimali As Integer) As Double
        Dim ret As Double
        If totale = 0 Then
            ret = 0
        Else
            ret = Math.Round(importo / totale * 100, decimali)
        End If
        Return ret
    End Function

    Public Shared Function Genera_Password_Temporanea() As String
        Dim gg, mm, aa, h, m As Integer
        gg = Date.Now.Day
        mm = Date.Now.Month
        aa = Date.Now.Year
        h = Date.Now.Hour
        m = Date.Now.Minute
        'anno da 0-99
        'mese da 1-12
        'giorno da 1-31
        'ore da 0-23
        'min da 0-59
        Dim ret As String
        Dim val As Integer
        Dim n1, n2, n3 As Integer
        Dim str As String
        val = gg * mm * aa * h
        str = Cls_GF.Metti_Zeri(val.ToString, 6)
        Integer.TryParse(str, val)
        n1 = CType(Math.Truncate(val / 2000), Integer)
        n2 = CType(Math.Truncate(val / 3000), Integer)
        n3 = CType(Math.Truncate(val / 4000), Integer)
        If n1 > 999 Then n1 = CType(Math.Truncate(n1 / 100), Integer)
        If n2 > 999 Then n2 = CType(Math.Truncate(n2 / 100), Integer)
        If n3 > 999 Then n3 = CType(Math.Truncate(n3 / 100), Integer)
        If n1 > 99 Then n1 = CType(Math.Truncate(n1 / 10), Integer)
        If n2 > 99 Then n2 = CType(Math.Truncate(n2 / 10), Integer)
        If n3 > 99 Then n3 = CType(Math.Truncate(n3 / 10), Integer)
        If n1 < 10 Then n1 += 10
        If n2 < 10 Then n2 += 20
        If n3 < 10 Then n3 += 30
        ret = n1.ToString & n2.ToString & n3.ToString
        Return ret
    End Function


    Public Shared Function Scegli_tra_due_Valori(ByVal principale As String, ByVal alternativo As String) As String
        Dim ret As String
        If Not Cls_GF.Vuoto(principale) Then ret = principale Else ret = alternativo
        Return ret
    End Function

    Public Shared Function Ritorna_Array_da_Tabella(ByVal tabella As String, ByVal campo_descri As String, ByVal campo_codice As String, ByVal codice_numerico As Boolean, ByVal lunghezza_codice As Integer, ByVal filtro_where As String, ByVal includi_codice As Boolean, Optional ByVal myDB As ClsDatabase = Nothing) As String()
        Dim conn_da_chiudere As Boolean
        Dim ret() As String
        Dim dato As String
        Dim codi As String

        If Cls_GF.Vuoto(tabella) Or Cls_GF.Vuoto(campo_descri) Then Return Nothing
        ret = Nothing

        If myDB Is Nothing = True Then
            myDB = New ClsDatabase(False)
            conn_da_chiudere = True
        Else
            conn_da_chiudere = False
        End If
        Dim qs As String
        Dim dt As DataTable

        qs = "SELECT " & campo_descri
        If includi_codice = True And Not Cls_GF.Vuoto(campo_codice) Then
            qs &= ", " & campo_codice
        End If
        qs &= " FROM " & tabella
        If Not Cls_GF.Vuoto(filtro_where) Then
            If filtro_where.ToUpper.Contains("WHERE") = False Then filtro_where = " WHERE " & filtro_where
            qs &= filtro_where
        End If
        qs &= " ORDER BY " & campo_descri
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ReDim ret(dt.Rows.Count - 1)
            For i As Integer = 0 To dt.Rows.Count - 1
                dato = ClsLeggiCampi.Leggi_Text(dt.Rows(i).Item(campo_descri))
                If includi_codice = True Then
                    dato &= "-"
                    If codice_numerico = True Then
                        codi = ClsLeggiCampi.Leggi_InteS(dt.Rows(i).Item(campo_codice))
                    Else
                        codi = ClsLeggiCampi.Leggi_Text(dt.Rows(i).Item(campo_codice))
                    End If
                    codi = Cls_GF.Metti_Zeri(codi, lunghezza_codice)
                    dato &= codi
                End If
                ret(i) = dato
            Next
        End If

        If conn_da_chiudere = True Then myDB.Finalizza_e_Chiudi_Connessione()
        Return ret
    End Function





#Region "Funzioni File"
    Public Shared Function Ritorna_NomeFile_senza_Estensione(ByVal nome_file As String) As String
        If nome_file.LastIndexOf(".") = -1 Then Return nome_file
        Dim ret As String
        Dim ind As Integer
        ind = nome_file.LastIndexOf(".")
        ret = nome_file.Substring(0, ind)
        Return ret
    End Function

    Public Shared Function Ritorna_Estensione_File(ByVal nome_file As String) As String
        If nome_file.LastIndexOf(".") = -1 Then Return String.Empty
        Dim ret As String
        Dim ind As Integer
        ind = nome_file.LastIndexOf(".")
        ret = nome_file.Substring(ind + 1)
        Return ret
    End Function

    Public Shared Function Ritorna_NomeFile_da_Percorso(ByVal nome_file As String) As String
        If nome_file.LastIndexOf(".") = -1 Then Return String.Empty
        Dim ret As String
        Dim ind As Integer
        ind = nome_file.LastIndexOf("\")
        If ind <> -1 Then
            ret = nome_file.Substring(ind + 1)
        Else
            Return nome_file
        End If

        Return ret
    End Function

#End Region



    Public Shared Function Test_Connessione_Internet() As Boolean
        'Dim UrlTest As New System.Uri("http://www.google.com/")
        'Dim UrlTest As New System.Uri("http://test.datimedia.it/")
        'Dim UrlTest As String = "http://test.datimedia.it"

        Try
            Return My.Computer.Network.Ping("8.8.8.8")
        Catch ex As Exception
            Return False
        End Try

    End Function



    Public Shared Function X_Medio(ByVal coox1 As Single, ByVal coox2 As Single) As Single
        Dim ret As Single
        Dim x As Single
        x = coox2 - coox1
        x = CType(x / 2, Single)
        ret = coox1 + x
        Return ret
    End Function

    Public Shared Function Torna_Numero_Da_Parametro(ByVal valore As String) As Double
        Dim ret As Double
        Dim ind As Integer
        Dim intero As Integer
        Dim decimale As Integer
        Dim ndec As Integer
        Dim denominatore As Integer
        Try
            ind = valore.IndexOf(".")
            If ind = -1 Then ind = valore.IndexOf(",")
            If ind = -1 Then
                Double.TryParse(valore, ret)
            Else
                Integer.TryParse(valore.Substring(0, ind), intero)
                Integer.TryParse(valore.Substring(ind + 1), decimale)
                ndec = decimale.ToString.Length
                denominatore = 10
                If ndec > 1 Then
                    For i As Integer = 1 To ndec - 1
                        denominatore = denominatore * 10
                    Next
                End If
                ret = Cls_GF.CDeci(intero + (decimale / denominatore))
            End If
        Catch
            Double.TryParse(valore, ret)
        End Try
        Return ret
    End Function

    Public Shared Function Calcola_Totale_Pagine(ByVal numero_righe As Integer, ByVal righe_per_pagina As Integer) As Integer
        Dim ret As Integer
        If numero_righe <= righe_per_pagina Then
            ret = 1
        Else
            Dim divi As Double
            Dim divi_i As Integer
            divi = numero_righe / righe_per_pagina
            divi_i = CType(Math.Truncate(numero_righe / righe_per_pagina), Integer)
            If divi = divi_i Then ret = divi_i Else ret = divi_i + 1
        End If
        Return ret
    End Function

    Public Shared Function Calcola_Ore_Presenza(ByVal entrata$, ByVal uscita$) As Decimal
        If Cls_GF.Vuoto(entrata) Or Cls_GF.Vuoto(uscita) Then Return 0
        Dim ore As Integer, min As Integer
        Dim entrata_dec As Decimal
        Dim uscita_dec As Decimal
        Dim orario() As String
        Try
            orario = entrata.Split(":"c)
            Integer.TryParse(orario(0), ore)
            Integer.TryParse(orario(1), min)
            If ore = 0 And min = 0 Then Return 0
            entrata_dec = ore
            entrata_dec += Math.Round(min / 60, 2)
            orario = uscita.Split(":"c)
            Integer.TryParse(orario(0), ore)
            Integer.TryParse(orario(1), min)
            If ore = 0 And min = 0 Then Return 0
            uscita_dec = ore
            uscita_dec += Math.Round(min / 60, 2)
            If uscita_dec < entrata_dec Then Return 0
            Return uscita_dec - entrata_dec
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Leggi_Ora_da_HH_MM(ByVal ore As Integer, min As Integer) As Decimal
        Dim ret As Decimal
        ret = ore
        ret += Cls_GF.CDeci(Math.Round(min / 60, 2))
        Return ret
    End Function

    Public Shared Sub Scomponi_Ora_Decimale_in_HH_MM(ByVal valora As Decimal, ByRef hh As Integer, ByRef mm As Integer)
        hh = CType(Math.Truncate(valora), Integer)
        valora -= hh
        mm = CType(Math.Round(valora * 60, 0), Integer)
    End Sub

    Public Shared Function Ritorna_Valore_Numerico_da_Stringa(ByVal valstr As String) As Decimal
        Dim ret As Decimal
        If Cls_GF.Vuoto(valstr) Then Return 0
        valstr = valstr.Replace(",", ".")
        Dim valori() As String
        Dim intero As Integer
        Dim decimale As Integer
        valori = valstr.Split("."c)
        If valori.Length = 1 Then Integer.TryParse(valori(0), ret) : Return ret
        If valori.Length > 2 Then Return 0
        Integer.TryParse(valori(0), intero)
        If valori(1).Length > 2 Then valori(1) = valori(1).Substring(0, 2)
        If valori(1).Length = 1 Then valori(1) = valori(1) & "0"
        Integer.TryParse(valori(1), decimale)
        ret = intero + (decimale / 100)
        Return ret
    End Function

    Public Shared Function Leggi_Sesso_da_Codice_Fiscale(ByVal codfisc As String) As String
        Dim defsesso As String
        Dim num As Integer
        Dim ret As String
        If codfisc.Length > 8 Then
            defsesso = codfisc.Substring(9, 2)
            Integer.TryParse(defsesso, num)
        Else
            num = 0
        End If
        If num > 40 Then
            'donna
            ret = "F"
        Else
            'uomo
            ret = "M"
        End If

        Return ret
    End Function

    Public Shared Function Ritorna_Data_Estesa(ByVal str_data$) As String
        Dim data_conv As Date
        If Date.TryParse(str_data, data_conv) = False Then Return String.Empty
        Return data_conv.Day & " " & Ritorna_Nome_Mese(data_conv.Month) & " " & data_conv.Year.ToString
    End Function

    Public Shared Function Data_Ora_Formato_Stringa_YYYYMMDDHHMMSS(Optional ByVal data_passata As Object = Nothing) As String
        Dim data_val As Date
        Dim data_str As String
        Dim ret As String = String.Empty
        If data_passata Is Nothing Then data_passata = Date.Now
        If Not Vuoto(data_passata) Then
            data_str = Crea_Formato_Data_da_Stringa_Senza_Separatori(data_passata)
            If Date.TryParse(data_str, data_val) = True Then
                ret = data_val.Year.ToString
                If data_val.Month < 10 Then ret &= "0" & data_val.Month.ToString Else ret &= data_val.Month.ToString
                If data_val.Day < 10 Then ret &= "0" & data_val.Day.ToString Else ret &= data_val.Day.ToString
                If data_val.Hour < 10 Then ret &= "0" & data_val.Hour.ToString Else ret &= data_val.Hour.ToString
                If data_val.Minute < 10 Then ret &= "0" & data_val.Minute.ToString Else ret &= data_val.Minute.ToString
                If data_val.Second < 10 Then ret &= "0" & data_val.Second.ToString Else ret &= data_val.Second.ToString
            Else
                ret = String.Empty
            End If
        End If
        Return ret
    End Function

    Public Shared Function Giorni_tra_due_Date(ByVal data1$, ByVal data2$) As Integer
        Dim dt1 As Date, dt2 As Date
        If Date.TryParse(data1, dt1) = False Or Date.TryParse(data2, dt2) = False Then Return 0
        Return (dt2.Subtract(dt1).Days)
    End Function

    Public Shared Function Test_Mail_Valida(ByVal indmail$) As Boolean
        If Cls_GF.Vuoto(indmail) Then Return True
        Dim regExPattern As String = "^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,4}$"
        Dim emailAddressMatch As Match = Regex.Match(indmail, regExPattern)
        If emailAddressMatch.Success Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Shared Function Ricava_Sesso_da_Codice_Fiscale(ByVal codfisc$) As String
        If String.IsNullOrEmpty(codfisc) Then Return "M"
        Try
            Dim ggnasc As Integer
            Integer.TryParse(codfisc.Substring(9, 2), ggnasc)
            If ggnasc = 0 Then Return "M"
            If ggnasc > 40 Then Return "F" Else Return "M"
        Catch
            Return "M"
        End Try
    End Function

    Public Shared Function Converti_Data_Letterale(ByVal data_cifre$) As String
        Dim ret As String
        Dim mm As Integer
        Dim gg As Integer
        Try
            Integer.TryParse(data_cifre.Substring(0, 2), gg)
            Integer.TryParse(data_cifre.Substring(3, 2), mm)
            If mm <> 0 And gg <> 0 Then
                ret = gg.ToString
                ret &= " " & Ritorna_Nome_Mese(mm)
                ret &= " " & data_cifre.Substring(6)
            Else
                ret = data_cifre
            End If
        Catch
            ret = data_cifre
        End Try
        Return ret
    End Function

    Public Shared Function Tronca_Testo_Intelligente(ByVal testo$, ByVal lunghezza_massima$) As String
        Dim ret As String
        If testo.Length <= lunghezza_massima Then Return testo

        Try
            ret = testo.Substring(0, lunghezza_massima)

            If ret.IndexOf(" "c) = -1 Then
                Return ret.Substring(0, lunghezza_massima - 3) & "..."
            End If

            If ret.IndexOf(" "c) > lunghezza_massima Then
                Return ret.Substring(0, lunghezza_massima - 3) & "..."
            End If

            ret = ret.Substring(0, ret.LastIndexOf(" "c)) & "..."
        Catch
            ret = testo.Substring(0, lunghezza_massima - 3) & "..."
        End Try

        Return ret
    End Function

    Public Shared Function RitornaToken() As String
        Return Date.Now.ToString("yyyyMMddHHmmssffffff")
    End Function

    Public Shared Function ConvDataMySql(ByVal strDataIta As String) As String
        Dim ret As String
        Dim aa$, mm$, gg$
        aa = strDataIta.Substring(6, 4)
        mm = strDataIta.Substring(3, 2)
        gg = strDataIta.Substring(0, 2)
        ret = aa & "-" & mm & "-" & gg

        Return ret
    End Function

    Public Shared Function Converti_Data_AAAAMMGG_a_DataITA(ByVal strDataSQL$) As String
        If strDataSQL.Contains("-") Then strDataSQL = strDataSQL.Replace("-", "")
        Dim gg%, mm%, aa%
        Try
            Integer.TryParse(Sinistra(strDataSQL, 4), aa)
            Integer.TryParse(strDataSQL.Substring(4, 2), mm)
            Integer.TryParse(Destra(strDataSQL, 2), gg)

            Return Cls_GF.Data_Stringa(Cls_GF.Crea_Data(gg, mm, aa))
        Catch ex As Exception
            Return String.Empty
        End Try
    End Function

    Public Shared Function Converti_Data_Stringa_GGMM(ByVal Giorno As Integer, Mese As Integer) As String
        Dim gg, mm As String
        If Giorno < 10 Then gg = "0" & Giorno.ToString Else gg = Giorno.ToString
        If Mese < 10 Then mm = "0" & Mese.ToString Else mm = Mese.ToString
        Return gg & "-" & mm
    End Function

    Public Shared Function InArray(ByVal NomeArray As Object, ByVal CosaCercare As Object) As Boolean
        If IsArray(NomeArray) And CosaCercare <> String.Empty Then
            For ii As Integer = 0 To UBound(NomeArray)
                If LCase(CosaCercare) = LCase(NomeArray(ii)) Then Return True
            Next
        Else
            Return False
        End If
        Return False
    End Function

    Public Shared Function Ritorna_Array_Righe_da_Riga_max_num_Caratteri(ByVal frase As String, ByVal max_num_caratteri As Integer) As List(Of String)
        Dim ret As New List(Of String)
        If frase Is Nothing = True Then frase = String.Empty
        Dim stringa$ = frase
        Dim ultimospazio% = 0
        Dim posizione% = 1

        If stringa.Length <= max_num_caratteri Or max_num_caratteri = 0 Then
            ret.Add(frase)
        Else
            Do While posizione <= stringa.Length
                If Microsoft.VisualBasic.Mid(stringa, posizione, 1) = " " Then ultimospazio = posizione
                posizione += 1
                If posizione > max_num_caratteri Then
                    If ultimospazio <> 0 Then
                        ret.Add(Microsoft.VisualBasic.Mid(stringa, 1, ultimospazio - 1))

                        stringa = Microsoft.VisualBasic.Mid(stringa, ultimospazio + 1)

                    Else
                        ret.Add(Microsoft.VisualBasic.Mid(stringa, 1, max_num_caratteri))
                        stringa = Microsoft.VisualBasic.Mid(stringa, max_num_caratteri + 1)
                    End If
                    posizione = 1
                    ultimospazio = 0
                End If
            Loop
            If String.IsNullOrEmpty(stringa) = False Then ret.Add(stringa)
        End If
        Return ret
    End Function

    Public Shared Function HttpGet(ByVal uri As String) As String
        Try


            Dim request As HttpWebRequest = CType(WebRequest.Create(uri), HttpWebRequest)
            request.AutomaticDecompression = DecompressionMethods.GZip Or DecompressionMethods.Deflate

            Using response As HttpWebResponse = CType(request.GetResponse(), HttpWebResponse)

                Using stream As Stream = response.GetResponseStream()

                    Using reader As StreamReader = New StreamReader(stream)
                        Return reader.ReadToEnd()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            Console.Write(ex.Message.ToString)
        End Try
    End Function

    Public Shared Function HttpPost(ByVal url As String, ByVal params As String) As String
        If ClsDatabase.abilita_comunicazione_con_Shockwave = False Then
            Return String.Empty
        End If

        Dim req As System.Net.WebRequest = System.Net.WebRequest.Create(url)

        req.ContentType = "application/x-www-form-urlencoded"
        req.Method = "POST"
        Dim bytes() As Byte = System.Text.Encoding.ASCII.GetBytes(params)
        req.ContentLength = bytes.Length
        Dim os As System.IO.Stream = req.GetRequestStream
        os.Write(bytes, 0, bytes.Length)
        os.Close()

        Dim resp As System.Net.WebResponse = req.GetResponse
        If resp Is Nothing Then
            Return String.Empty
        End If

        Dim sr As New System.IO.StreamReader(resp.GetResponseStream)
        Return sr.ReadToEnd.Trim


    End Function

    Public Shared Function HttpPostJson(ByVal url As String, ByVal params As String, Optional ByVal token As String = "") As String

        Dim req As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)

        If Not Cls_GF.Vuoto(token) Then
            req.Headers.Add("Authorization", "bearer " & token)
        End If
        req.ContentType = "application/json"
        req.Method = "POST"

        Dim bytes() As Byte

        If Not Cls_GF.Vuoto(params) Then
            bytes = System.Text.Encoding.ASCII.GetBytes(params)
            req.ContentLength = bytes.Length

            Using os As Stream = req.GetRequestStream
                os.Write(bytes, 0, bytes.Length)
            End Using
        End If

        Dim resp As HttpWebResponse
        Try
            resp = DirectCast(req.GetResponse, HttpWebResponse)
        Catch

            resp = Nothing
        End Try

        If resp Is Nothing Then
            Return String.Empty
        End If

        Dim sr As New System.IO.StreamReader(resp.GetResponseStream)
        Return sr.ReadToEnd.Trim


    End Function

    Public Shared Sub MsgBoxOLD(ByVal messaggio$, ByRef pg As Page, ByRef obj As Object, Optional ByRef redirect As String = "")
        Dim s As String
        s = "<SCRIPT language='javascript'>alert('" + messaggio.Replace("\r\n", "\\n").Replace("'", "") + "'); "
        If Not Cls_GF.Vuoto(redirect) Then
            s &= "window.location.href('" & redirect & "');"
        End If
        s &= "</SCRIPT>"
        Dim csType As Type = obj.GetType
        Dim cs As ClientScriptManager = pg.ClientScript
        cs.RegisterClientScriptBlock(csType, s, s.ToString)
    End Sub

    Public Shared Sub MsgBox(ByVal messaggio$, ByRef pg As Page, ByRef obj As Object, Optional ByRef redirect As String = "")
        Dim s As String
        s = "<script type='text/javascript'>"
        s &= "$.alert({useBootstrap: false,title:'',content:'" & messaggio & "',});"
        s &= "</script>"
        Dim csType As Type = obj.GetType
        Dim cs As ClientScriptManager = pg.ClientScript
        cs.RegisterClientScriptBlock(csType, s, s.ToString)
    End Sub

    Public Shared Sub ResponseEnd()
        HttpContext.Current.Response.Flush()
        HttpContext.Current.Response.SuppressContent = True
        HttpContext.Current.ApplicationInstance.CompleteRequest()
    End Sub

    Public Shared Sub Carica_Variabili_Globali(Optional ByVal forza_db_ufficiale As Boolean = False)
        'LeggiParametri
        'per settare variabili
        'PROGETTAZIONE NON SI USA - DIRETTO LOCALHOST
        If Modulo_Ini.LeggiINI(Cls_Variabili.PERC_INI, "Generale", "ModalitaProgettazione") = "S" Then
            Cls_Variabili.debug = True
            ClsDatabase.versione_debug = True
            Cls_DBCentroServizi.QualeTipoConnessione = Cls_DBCentroServizi.TipoConnessione.ReteInterna
        Else
            Cls_Variabili.debug = False
            If Modulo_Ini.LeggiINI(Cls_Variabili.PERC_INI, "Generale", "LocalhostDatimedia") = "S" Then
                Cls_Variabili.debug = False
                ClsDatabase.versione_debug = False 'true ?
                Cls_DBCentroServizi.QualeTipoConnessione = Cls_DBCentroServizi.TipoConnessione.ReteInterna
            Else
                ClsDatabase.versione_debug = False
                Cls_DBCentroServizi.QualeTipoConnessione = Cls_DBCentroServizi.TipoConnessione.ReteInterna
            End If
        End If
        If forza_db_ufficiale = True Then
            ClsDatabase.versione_debug = False
        End If
        Try
            Cls_Variabili.VERSIONE = Modulo_Ini.LeggiINI(Cls_Variabili.PERC_INI, "Generale", "Versione")
        Catch ex As Exception
            Cls_Variabili.VERSIONE = "locale"
        End Try
        Try
            Cls_Variabili.Percorso_Shockwave = Modulo_Ini.LeggiINI(Cls_Variabili.PERC_INI, "Generale", "PercorsoShockwave")
        Catch ex As Exception
            Cls_Variabili.Percorso_Shockwave = "\\192.168.0.201\"
        End Try
    End Sub
    Public Shared Function Converti_Data_AAAAMMGG_in_dataStringa(ByVal dataAAMMGG As String) As String
        Dim ret As String = ""
        Try
            ret = Cls_GF.Destra(dataAAMMGG, 2) & "/" & dataAAMMGG.Substring(5, 2) & "/" & Cls_GF.Sinistra(dataAAMMGG, 4)
        Catch ex As Exception

        End Try
        Return ret
    End Function
    Public Shared Function E_un_Numero(ByVal stringa$) As Boolean
        If Cls_GF.Vuoto(stringa) Then Return False
        For j% = 0 To stringa.Length - 1
            Select Case stringa.Substring(j, 1)
                Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9", ".", ","
                    Continue For
                Case Else
                    Return False
            End Select
        Next
        Return True
    End Function
    Public Shared Function Ritorna_Codice_Sede_Board_Da_Dt(ByRef dt As DataTable, ByVal sede$, ByVal cod_societa As String) As String
        'normalizzazione dato
        If sede = "EREDIFERRAZZI" Then sede = "BUSTO ARSIZIO"
        If sede = "TORINO-LOMBARDORE" Then sede = "LOMBARDORE"

        If cod_societa = "06" Then sede = "BUSTO ARSIZIO"  'ErediFerrazzi
        If cod_societa = "07" Then sede = "SETTIMO TORINESE"  'AutoreSrl

        'If cod_societa <> "06" And cod_societa <> "07" And cod_societa <> "01" Then
        '    Return String.Empty
        'End If

        Dim drs() As DataRow
        drs = dt.Select("sede='" & ClsScriviCampi.Scrivi_Text(sede) & "' ")
        If drs.Count > 0 Then
            Return ClsLeggiCampi.Leggi_Text(drs(0).Item("codice"))
        Else
            Return String.Empty
        End If
    End Function

    Public Shared Function Ritorna_Sede_da_Conto_Ricavo(ByRef dtsedi As DataTable, ByVal conto As String) As String
        Dim drs() As DataRow
        Dim identificativo As String
        identificativo = conto.Substring(6, 2)
        Dim ret As String = ""
        drs = dtsedi.Select("codice_pdc='" & ClsScriviCampi.Scrivi_Text(identificativo) & "' ")
        If drs.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Text(drs(0).Item("sede_valore"))
        End If

        If Cls_GF.Vuoto(ret) Then ret = "BEDIZZOLE"
        If ret = "BUSTO ARSIZIO" Then ret = "EREDIFERRAZZI"
        Return ret
    End Function

    Public Shared Function Ritorna_sede_da_conto_ricavo(ByRef myDB As ClsDatabase, ByVal conto As String) As String

        Dim suffisso As String

        suffisso = Cls_GF.Destra(conto, 3)
        Dim numsuf As Integer
        Integer.TryParse(suffisso, numsuf)

        Dim identificativo As String
        identificativo = conto.Substring(6, 2)

        If conto.StartsWith("600") Then
            Return "EREDIFERRAZZI"
        End If

        Select Case identificativo
            Case "01"
                Return "BEDIZZOLE"
            Case "02"
                Return "BRESCIA"
            Case "03"
                Return "CAPRIOLO"
            Case "05"
                Return "MANTOVA"
            Case "06"
                Return "BSCENTRO"
            Case "07"
                Return "EREDIFERRAZZI"
            Case "08"
                Return "DIVISIONE GOMME"
            Case "09"
                Return "SETTIMO TORINESE"
            Case "11"
                Return "LOMBARDORE"
            Case "12"
                Return "INZAGO"
        End Select
        Return "BEDIZZOLE"

    End Function

    Public Shared Function Ritorna_Tabella_Sedi_Board(ByRef myDB As ClsDatabase) As DataTable

        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT * FROM BoardSincro.dbo.Sedi "
        dt = myDB.Leggi_Query(qs)

        Return dt
    End Function

    Public Shared Function ConvertiDataAAAAMMGG_in_DDMMYYYY(ByVal dta As String) As String
        Dim newDta As String = ""
        Try
            newDta = Cls_GF.Destra(dta, 2)
            newDta &= "/"
            newDta &= dta.Substring(5, 2)
            newDta &= "/"
            newDta &= Cls_GF.Sinistra(dta, 4)
            Return newDta
        Catch ex As Exception
            Return dta
        End Try

    End Function

    Public Shared Sub Chiama_Web_Service(ByVal percorso$)

        'new version
        Dim myFun As New Cls_Funzioni_Web
        myFun.HttpGet(percorso)
        Exit Sub
    End Sub

    Public Shared Function Ora_Corrente(ByVal includi_secondi As Boolean) As String
        Dim ret As String
        ret = Date.Now.Hour.ToString.PadLeft(2, "0"c) & ":" & Date.Now.Minute.ToString.PadLeft(2, "0"c)
        If includi_secondi = True Then
            ret &= ":" & Date.Now.Second.ToString.PadLeft(2, "0"c)
        End If
        Return ret
    End Function

    Public Shared Function Stringa_Solo_Caratteri_Numerici(ByVal testo_da_controllare As String) As Boolean
        If testo_da_controllare.Length = 0 Then Return True
        For i% = 0 To testo_da_controllare.Length - 1
            If testo_da_controllare.Substring(i, 1) <> "0" And
                    testo_da_controllare.Substring(i, 1) <> "1" And
                    testo_da_controllare.Substring(i, 1) <> "2" And
                    testo_da_controllare.Substring(i, 1) <> "3" And
                    testo_da_controllare.Substring(i, 1) <> "4" And
                    testo_da_controllare.Substring(i, 1) <> "5" And
                    testo_da_controllare.Substring(i, 1) <> "6" And
                    testo_da_controllare.Substring(i, 1) <> "7" And
                    testo_da_controllare.Substring(i, 1) <> "8" And
                    testo_da_controllare.Substring(i, 1) <> "9" Then
                Return False
            End If
        Next
        Return True
    End Function

    Public Shared Function Test_Validita_Cap(ByVal cap As String, ByRef msg As String) As Boolean

        msg = String.Empty
        If cap.Length <> 5 Then
            msg = "Il campo CAP deve essere lungo 5 caratteri"
            Return False
        End If
        Dim numeri() As String = {"0", "1", "2", "3", "4", "5", "6", "7", "8", "9"}
        Dim car As String
        For i% = 0 To cap.Length - 1
            car = cap.Substring(i, 1)
            If numeri.Contains(car) = False Then
                msg = "Il campo CAP deve essere numerico"
                Return False
            End If
        Next

        Return True
    End Function

    Public Shared Function Componi_Numero_Documento(ByVal numero&) As String
        Return Cls_Variabili.Anno_Corrente & "/" & Cls_GF.Metti_Zeri(numero)
    End Function

    Public Shared Function Ritorna_Descri_da_TabellaDt(ByVal tabella As DataTable, ByVal campoId$, ByVal campoDesc$, ByVal id$) As String
        Dim drs() As DataRow
        drs = tabella.Select(campoId & "='" & id & "'")
        If drs.Count > 0 Then
            Try
                Return drs(0).Item(campoDesc).ToString
            Catch ex As Exception
                Return String.Empty
            End Try
        Else
            Return String.Empty
        End If
    End Function

    Public Shared Sub Crea_Struttura_Dt_da_ListaColonne(ByRef dt As DataTable, ByRef listaCol As List(Of String))
        For Each c As String In listaCol
            Try
                dt.Columns.Add(c.Split(","c)(0), System.Type.GetType("System." & c.Split(","c)(1)))
            Catch ex As Exception

            End Try
        Next
    End Sub
End Class
