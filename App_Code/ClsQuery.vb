Public Class ClsQuery
    Public Enum Separatore As Integer
        Punto = 46
        Virgola = 44
    End Enum

    Public Shared Function ConvertiDataQuery_MDB(ByVal DataSTR As String) As String
        'converti data in formato MM/GG/AAAA
        Dim NewData As String = ""
        Try
            NewData += DataSTR.Substring(3, 2) & "/"
            NewData += DataSTR.Substring(0, 2) & "/"
            NewData += DataSTR.Substring(6, 4)
        Catch
            NewData = "01/01/1900"
        End Try
        Return NewData
    End Function

    Public Shared Function ConvertiNumero_MDB(ByVal numeSTR As String) As String
        Dim ret As String
        'converti con virgola x decimale
        If Formattazione.Separatore_Migliaia = Separatore.Punto Then
            numeSTR = numeSTR.Replace(".", "")
        End If
        If Formattazione.Separatore_Migliaia = Separatore.Virgola Then
            numeSTR = numeSTR.Replace(",", "")
        End If
        If Formattazione.Separatore_Decimale = Separatore.Virgola Then
            numeSTR = numeSTR.Replace(",", ".")
        End If
        ret = numeSTR
        Return ret
    End Function
End Class
