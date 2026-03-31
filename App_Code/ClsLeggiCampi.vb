
Public Class ClsLeggiCampi

    Public Shared Function Leggi_Double(ByVal dato As Object) As String
        Try
            Dim mydato As Double

            mydato = CType(dato, Double)
            If mydato = 0 Then
                Return "0,00"
            Else
                Return Formattazione.Formatta(mydato, 2)

            End If
        Catch
            Return "0,00"
        End Try
    End Function

    Public Shared Function Leggi_Ddouble(ByVal dato As Object) As Double
        Try
            Dim mydato As Double

            mydato = CType(dato, Double)
            If mydato = 0 Then
                Return 0
            Else
                Return mydato

            End If
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Leggi_InteS(ByVal dato As Object) As String
        Try
            Dim mydato As Integer

            mydato = CType(dato, Integer)
            If mydato = 0 Then
                Return "0"
            Else
                Return CStr(mydato)
            End If
        Catch
            Return "0"
        End Try
    End Function

    Public Shared Function Leggi_LongS(ByVal dato As Object) As String
        Try
            Dim mydato As Long

            mydato = CType(dato, Long)
            If mydato = 0 Then
                Return "0"
            Else
                Return CStr(mydato)
            End If
        Catch
            Return "0"
        End Try
    End Function

    Public Shared Function Leggi_Text(ByVal dato As Object) As String
        Try
            Dim outValue As String = ""
            Dim nullo As DBNull = TryCast(dato, DBNull)

            If nullo Is Nothing Then
                'outValue = DirectCast(dato, String)
                outValue = dato.ToString
                If outValue = "-" Then outValue = ""
            End If
            Return outValue.Trim
        Catch
            Return ""
        End Try
    End Function

    Public Shared Function Leggi_Bool(ByVal dato As Object) As Boolean

        If dato Is Nothing = True Then Return False
        Dim ret As Boolean = False
        Try
            ret = DirectCast(dato, Boolean)
        Catch ex As Exception
            If dato.ToString = "True" Then ret = True
            If dato.ToString = "False" Then ret = False
            If dato.ToString = "1" Then ret = True
            If dato.ToString <> "True" And dato.ToString <> "False" And dato.ToString <> "1" Then ret = False
        End Try
        Return ret
    End Function

    Public Shared Function Leggi_Long(ByVal dato As Object) As Long
        Try
            Dim outValue As Long = 0

            Dim nullo As DBNull = TryCast(dato, DBNull)

            If nullo Is Nothing Then
                outValue = CLng(dato)

            End If
            Return outValue
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Leggi_Inte(ByVal dato As Object) As Integer
        Try
            Dim outValue As Integer = 0

            Dim nullo As DBNull = TryCast(dato, DBNull)

            If nullo Is Nothing Then
                outValue = CInt(dato)

            End If
            Return outValue
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Leggi_Decimal(ByVal dato As Object) As Decimal
        Try
            Dim outValue As Decimal = 0

            Dim nullo As DBNull = TryCast(dato, DBNull)

            If nullo Is Nothing Then
                outValue = CDec(dato)

            End If
            Return outValue
        Catch
            Return 0
        End Try
    End Function

    Public Shared Function Leggi_Date(ByVal val As Object) As Date
        Dim mioval As Date

        Try
            If val Is Nothing Then
                mioval = Cls_GF.Crea_Data(1, 1, 1900)
            Else
                Date.TryParse(val.ToString, mioval)
                If DateDiff(DateInterval.Day, mioval, #1/1/1900#) = 0 Or DateDiff(DateInterval.Day, mioval, #1/1/1950#) = 0 Then
                    mioval = Cls_GF.Crea_Data(1, 1, 1900)
                End If
            End If
        Catch
            mioval = Cls_GF.Crea_Data(1, 1, 1900)
        End Try

        Return mioval
    End Function

    Public Shared Function Leggi_DateS(ByVal val As Object) As String
        Dim mioval As String
        Dim miadata As Date
        Try
            If val Is Nothing Then
                mioval = ""
            Else
                'mioval = CStr(val)
                miadata = CType(val, Date)
                If miadata.Year = 1900 Or miadata.Year = 1950 Then
                    mioval = ""
                Else
                    mioval = Cls_GF.Data_Stringa(miadata)
                End If

            End If
        Catch
            mioval = ""
        End Try


        'Dim mioval As String

        'Try
        '    If val Is Nothing Then
        '        mioval = ""
        '    Else
        '        'mioval = CStr(val)

        '        If mioval = "01/01/1900" Or mioval = "01/01/1950" Or mioval = "01/01/50" Then
        '            mioval = ""
        '        End If
        '    End If
        'Catch
        '    mioval = ""
        'End Try

        Return mioval
    End Function

    Public Shared Function Leggi_TimeStampS(ByVal sval As Object) As String
        Dim torna_vuota As Boolean
        Dim rit As String
        Dim val As DateTime

        torna_vuota = False
        Try
            val = CDate(sval)
            If (val.Year = 1970 And val.Day = 1 And val.Month = 1) Then torna_vuota = True
        Catch
            torna_vuota = True
        End Try

        If torna_vuota = True Then
            rit = ""
        Else
            Dim anno As Integer, mese As Integer, giorno As Integer, ora As Integer, minuti As Integer, secondi As Integer
            anno = val.Year
            mese = val.Month
            giorno = val.Day
            ora = val.Hour
            minuti = val.Minute
            secondi = val.Second
            rit = val.ToShortDateString & " " & val.ToLongTimeString
        End If

        Return rit
    End Function

    Public Shared Function Leggi_TimeStamp(ByVal sval As Object) As Date
        Dim torna_vuota As Boolean
        Dim rit As Date
        Dim val As DateTime

        torna_vuota = False
        Try
            val = CDate(sval)
            If (val.Year = 1970 And val.Day = 1 And val.Month = 1) Then torna_vuota = True
        Catch
            torna_vuota = True
        End Try

        If torna_vuota = True Then
            rit = Cls_GF.Crea_Data(1, 1, 1900)
        Else
            Dim anno As Integer, mese As Integer, giorno As Integer, ora As Integer, minuti As Integer, secondi As Integer
            anno = val.Year
            mese = val.Month
            giorno = val.Day
            ora = val.Hour
            minuti = val.Minute
            secondi = val.Second
            rit = val
        End If

        Return rit
    End Function

    Public Shared Function Leggi_DateTimeS(ByVal sval As Object) As String
        Dim torna_vuota As Boolean
        Dim rit As String
        Dim val As DateTime

        torna_vuota = False
        Try
            val = CDate(sval)
            If (val.Year = 1900 And val.Day = 1 And val.Month = 1) Then torna_vuota = True
        Catch
            torna_vuota = True
        End Try

        If torna_vuota = True Then
            rit = ""
        Else
            Dim anno As Integer, mese As Integer, giorno As Integer, ora As Integer, minuti As Integer, secondi As Integer
            anno = val.Year
            mese = val.Month
            giorno = val.Day
            ora = val.Hour
            minuti = val.Minute
            secondi = val.Second
            rit = val.ToShortDateString & " " & val.ToLongTimeString
        End If

        Return rit
    End Function

    Public Shared Function Leggi_TimeS(ByVal val As Date) As String
        Dim mioval As String

        Try
            If IsDate(val) = False Then
                mioval = ""
            Else
                mioval = Format(val, "HH:mm")
                If mioval = "00.00" Then mioval = ""
            End If
        Catch
            mioval = ""
        End Try

        Return mioval
    End Function

    Public Shared Function Prepara_Stringa(ByVal dato As String) As String
        If String.IsNullOrEmpty(dato) Then
            Return ""
        Else
            dato = Replace(dato, "'", "''")
            Return dato
        End If
    End Function


End Class
