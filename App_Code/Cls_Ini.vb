Imports System.IO

Public Class Cls_Ini
    Public Shared Function Leggi_File_di_Testo(ByVal percorso$) As String
        Dim ret As String = ""
        Using sr As StreamReader = New StreamReader(percorso)
            ret = sr.ReadToEnd
        End Using
        Return ret
    End Function

    Public Shared Function Leggi_Righe_da_File_Di_Testo(ByVal percorso$, Optional ByVal salta_prima_riga_intestazioni As Boolean = False) As List(Of String)
        Dim riga As String
        Dim ret As New List(Of String)
        Dim prima_riga As Boolean

        Try
            Dim NF As New StreamReader(percorso, System.Text.Encoding.GetEncoding("ISO-8859-1"))
            riga = NF.ReadLine
            prima_riga = True
            While Not riga Is Nothing
                If prima_riga = True And salta_prima_riga_intestazioni = True Then riga = NF.ReadLine : prima_riga = False : Continue While
                ret.Add(riga)
                prima_riga = False
                riga = NF.ReadLine
            End While
            riga = Nothing
            NF.Close()
        Catch
        End Try

        Return ret
    End Function
End Class
