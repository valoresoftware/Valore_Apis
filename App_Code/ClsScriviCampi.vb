

Public Class ClsScriviCampi

    Public Shared Function Scrivi_Text(ByVal dato As Object) As String
        Return Scrivi_Text_SQL(dato)
        'Dim mydato As String
        'Try
        '    mydato = CType(dato, String)
        'Catch ex As Exception
        '    mydato = ""
        'End Try

        'If String.IsNullOrEmpty(mydato) Then
        '    Return "-"
        'Else
        '    mydato = Replace(mydato, "'", "''")
        '    Return mydato
        'End If
    End Function

    Public Shared Function Scrivi_Text_SQL(ByVal dato As Object) As String
        Dim mydato As String
        Try
            mydato = CType(dato, String)
        Catch ex As Exception
            mydato = ""
        End Try

        If String.IsNullOrEmpty(mydato) Then
            Return "-"
        Else
            mydato = Replace(mydato, "'", "''")
            mydato = Replace(mydato, "’", "''")
            'mydato = mydato.Replace("\", "\\")
            Return mydato
        End If
    End Function

    Public Shared Function Scrivi_Double_SQL(ByVal dato As Double) As String
        Dim rit As String
        If dato = 0 Then
            Return "0.0"
        Else
            rit = CType(dato, String)
            rit = Replace(rit, ",", ".")
            Return rit
        End If
    End Function

    Public Shared Function Scrivi_Double(ByVal dato As Double) As String
        Dim rit As String
        If dato = 0 Then
            Return "0.0"
        Else
            rit = CType(dato, String)
            rit = Replace(rit, ",", ".")
            Return rit
        End If
    End Function

    Public Shared Function Scrivi_Double(ByVal dato As String) As String
        Dim rit As String
        If String.IsNullOrEmpty(dato) Then
            Return "0.0"
        Else
            Dim valore As Double, miodato As String
            valore = Double.Parse(dato)
            miodato = CStr(valore)
            rit = Replace(miodato, ",", ".")
            Return rit
        End If
    End Function




    Public Shared Function Scrivi_Intero(ByVal dato As Object) As Integer
        Dim mydato As Integer
        Try
            mydato = CType(dato, Integer)
        Catch ex As Exception
            mydato = 0
        End Try

        Return mydato

    End Function

    Public Shared Function Scrivi_Long(ByVal dato As Object) As Long
        Dim mydato As Long
        Try
            mydato = CType(dato, Long)
        Catch ex As Exception
            mydato = 0
        End Try

        Return mydato

    End Function

    Public Shared Function Scrivi_Date(ByVal dato As String) As String

        Return Scrivi_Date_SQL(dato)

    End Function

    Public Shared Function Scrivi_DateTime(ByVal dato As String) As String

        Return Scrivi_DateTime_SQL(dato)


    End Function




    Public Shared Function Scrivi_Date_mySQL(ByVal data_di_partenza As String) As String

        If String.IsNullOrEmpty(data_di_partenza) Then
            Return "1900-01-01"
        Else
            Dim mydata As Date, rit As String
            mydata = CDate(data_di_partenza)
            rit = Format(mydata, "yyyy-MM-dd")
            Return rit
        End If

    End Function




    Public Shared Function Scrivi_Date_SQL(ByVal data_di_partenza As String) As String

        If String.IsNullOrEmpty(data_di_partenza) Then
            Return "19000101"
        Else
            Dim mydata As Date, rit As String
            mydata = CDate(data_di_partenza)
            rit = Format(mydata, "yyyyMMdd")
            Return rit
        End If

    End Function

    Public Shared Function Scrivi_DateTime_SQL(ByVal data_di_partenza As String) As String
        If String.IsNullOrEmpty(data_di_partenza) Then
            Return "19000101 00:00:00"
        Else
            Dim mydata As Date, rit As String
            mydata = CDate(data_di_partenza)
            rit = mydata.ToString("yyyyMMdd HH:mm:ss")
            Return rit
        End If

    End Function

    Public Shared Function Scrivi_DateTime_mySQL(ByVal data_di_partenza As String) As String
        If String.IsNullOrEmpty(data_di_partenza) Then
            Return "1900-01-01 00:00:00"
        Else
            Dim mydata As Date, rit As String
            mydata = CDate(data_di_partenza)
            rit = mydata.ToString("yyyy-MM-dd HH:mm:ss")
            Return rit
        End If

    End Function

    Public Shared Function Scrivi_TimeStamp(ByVal data_di_partenza As String) As String

        If String.IsNullOrEmpty(data_di_partenza) Then
            Return "1970-01-01 00:00:01"
        Else
            Dim mydata As DateTime, rit As String
            DateTime.TryParse(data_di_partenza, mydata)
            rit = Format(mydata, "yyyy-MM-dd HH:mm:ss")
            Return rit
        End If

    End Function




End Class

