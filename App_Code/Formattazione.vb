#Region "Dichiarazione degli imports"
Imports Microsoft.VisualBasic
#End Region

Public Class Formattazione

    Public Enum Tipo_Formattazione
        Data
        Percentuale
        Migliaia_senza_decimali
        Migliaia_con_decimali
        Valuta
        Testo
        Intero
        DataAmericana
        Ora
        DataCorta
    End Enum

#Region "Metodi pubblici"
    Public Shared Function Separatore_Decimale() As Integer
        Return Microsoft.VisualBasic.Asc(System.Globalization.NumberFormatInfo.CurrentInfo.NumberDecimalSeparator)
    End Function

    Public Shared Function Separatore_Migliaia() As Integer
        Return Microsoft.VisualBasic.Asc(System.Globalization.NumberFormatInfo.CurrentInfo.NumberGroupSeparator)
    End Function

    Public Enum Separatore As Integer
        Punto = 46
        Virgola = 44
    End Enum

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
                    If aa.ToString.Length < 4 Then Integer.TryParse(Date.Now.Year.ToString.Substring(0, 2) & aa.ToString, aa)
                    stringa_data = gg.ToString & "/" & mm.ToString & "/" & aa.ToString
                    If Date.TryParse(stringa_data, Nothing) = True Then
                        ret = Formattazione.Formatta(stringa_data, Formattazione.Tipo_Formattazione.Data)
                    Else
                        'check aaaammgg-aammgg
                        Integer.TryParse(val.Substring(val.Length - 2, 2), gg)
                        Integer.TryParse(val.Substring(val.Length - 4, 2), mm)
                        Integer.TryParse(val.Substring(0, val.Length - 4), aa)
                        If aa.ToString.Length < 4 Then Integer.TryParse(Date.Now.Year.ToString.Substring(0, 2) & aa.ToString, aa)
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


    Public Shared Function Formatta(ByVal valore As String, ByVal formato As Tipo_Formattazione, ByVal decimali As Integer) As String
        If Cls_GF.Vuoto(valore) = True Then
            Return valore
        End If
        Try
            Select Case formato
                Case Tipo_Formattazione.Data : Return DateTime.Parse(Crea_Formato_Data_da_Stringa_Senza_Separatori(valore)).ToString("dd/MM/yyyy")
                Case Tipo_Formattazione.DataCorta : Return DateTime.Parse(Crea_Formato_Data_da_Stringa_Senza_Separatori(valore)).ToString("dd/MM/yy")
                Case Tipo_Formattazione.DataAmericana : Return DateTime.Parse(Crea_Formato_Data_da_Stringa_Senza_Separatori(valore)).ToString("yyyy/MM/dd")
                Case Tipo_Formattazione.Percentuale : Return Single.Parse(valore).ToString("0.00")
                Case Tipo_Formattazione.Migliaia_senza_decimali : Return Long.Parse(valore).ToString("#,##0")
                Case Tipo_Formattazione.Intero : Return Integer.Parse(valore).ToString("#,###")
                Case Tipo_Formattazione.Migliaia_con_decimali
                    If valore.Contains(".") And valore.Contains(",") Then Return valore
                    If Separatore_Decimale() = Separatore.Virgola Then
                        Dim y As Integer = valore.LastIndexOf(".")
                        If y <> -1 Then valore = valore.Substring(0, y) & valore.Substring(y).Replace(".", ",")
                        'valore = valore.Replace(".", ",")
                    End If
                    If Separatore_Decimale() = Separatore.Punto Then
                        Dim y As Integer = valore.LastIndexOf(",")
                        If y <> -1 Then valore = valore.Substring(0, y) & valore.Substring(y).Replace(",", ".")
                        'valore = valore.Replace(",", ".")
                    End If
                    Select Case decimali
                        Case 0 : Return Double.Parse(valore).ToString("#,##0")
                        Case 1 : Return Double.Parse(valore).ToString("#,##0.0")
                        Case 2 : Return Double.Parse(valore).ToString("#,##0.00")
                        Case 3 : Return Double.Parse(valore).ToString("#,##0.000")
                        Case 4 : Return Double.Parse(valore).ToString("#,##0.0000")
                        Case 5 : Return Double.Parse(valore).ToString("#,##0.00000")
                        Case -1 : Return Double.Parse(valore).ToString("#,##0.#####")
                    End Select
                Case Tipo_Formattazione.Valuta : Return Decimal.Parse(valore).ToString("€ #,##0.00")
                Case Tipo_Formattazione.Ora : Return Formatta_Ora_Valida(valore.Replace(".", ":"))

                Case Else
                    Return valore
            End Select
        Catch

        End Try

        Return valore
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

    Public Shared Function Formatta(ByVal valore As String, ByVal formato As Tipo_Formattazione) As String

        Return Formatta(valore, formato, 0)

    End Function

    Public Shared Function Formatta(ByVal valore As Double, ByVal decimali As Integer, Optional ByVal vuoto_se_Zero As Boolean = False) As String
        If valore = 0 And vuoto_se_Zero = True Then Return String.Empty
        Select Case decimali

            Case 0 : Return valore.ToString("#,##0")
            Case 1 : Return valore.ToString("#,##0.0")
            Case 2 : Return valore.ToString("#,##0.00")
            Case 3 : Return valore.ToString("#,##0.000")
            Case 4 : Return valore.ToString("#,##0.0000")
            Case 5 : Return valore.ToString("#,##0.00000")
            Case -1 : Return valore.ToString("#,##0.#####")
            Case Else : Return valore.ToString
        End Select

    End Function

    Public Shared Function Formatta_senza_separatore_migliaia(ByVal valore As Double, ByVal decimali As Integer) As String

        Select Case decimali
            Case 0 : Return valore.ToString("##0")
            Case 1 : Return valore.ToString("##0.0")
            Case 2 : Return valore.ToString("##0.00")
            Case 3 : Return valore.ToString("##0.000")
            Case 4 : Return valore.ToString("##0.0000")
            Case 5 : Return valore.ToString("##0.00000")
            Case -1 : Return valore.ToString("##0.#####")
            Case Else : Return valore.ToString
        End Select

    End Function

#End Region

End Class