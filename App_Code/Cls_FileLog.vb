Imports System.IO

Public Class Cls_FileLog
    Dim percfile$

    Public Shared Function Data_Ora_Formato_Stringa_YYYYMMDD() As String

        Dim ret As String


        Try
            ret = Date.Now.Year.ToString
            ret &= Date.Now.Month.ToString.PadLeft(2, "0"c)
            ret &= Date.Now.Day.ToString.PadLeft(2, "0"c)

        Catch

            ret = "00000000"

        End Try

        Return ret
    End Function

    Public Shared Function percLog() As String
        Return (HttpContext.Current.Server.MapPath("~") & "\public\").Replace("\\", "\")
    End Function

    Public Shared Sub Scrivi(ByVal testo$, Optional ByVal perc_file_forzato As String = "")
        Dim flog As String

        testo = Date.Now.ToString("dd/MM/yyyy HH:mm:ss >> ") & testo
        If Cls_GF.Vuoto(perc_file_forzato) Then
            flog = percLog() & "log_" & Data_Ora_Formato_Stringa_YYYYMMDD() & ".txt"
        Else
            flog = perc_file_forzato
        End If

        Try
            Using SW As StreamWriter = New StreamWriter(flog, True)
                SW.WriteLine(testo)
                SW.Close()
            End Using
        Catch ex As Exception

        End Try
    End Sub

    Public Shared Sub Scrivi_Req()
        Dim flog As String

        Try
            flog = percLog() & "req_" & Data_Ora_Formato_Stringa_YYYYMMDD() & ".txt"
            HttpContext.Current.Request.SaveAs(flog, False)
        Catch
        End Try
    End Sub
End Class
