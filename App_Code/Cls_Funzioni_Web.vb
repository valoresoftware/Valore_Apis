Imports System.Net.WebClient
Imports System.Net
Imports System.IO
Imports System.Text
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports System.Web.Script.Serialization
Imports System.Web

Public Class Cls_Funzioni_Web
    Public Shared Function HttpPostSimple(ByVal url As String, ByVal params As String) As String
        'System.Net.ServicePointManager.SecurityProtocol = Net.SecurityProtocolType.Tls12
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

    Public Shared Function HttpPost(ByVal url As String, ByVal params As String, Optional ByVal token As String = "", Optional ByVal gestisci_ssl As Boolean = False) As String

        If gestisci_ssl = True Then
            System.Net.ServicePointManager.SecurityProtocol = Net.SecurityProtocolType.Tls12
        End If

        Dim req As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)

        If Not Cls_GF.Vuoto(token) Then
            req.Headers.Add("Authorization", "bearer " & token)
        End If
        req.ContentType = "application/json"
        req.Method = "POST"

        Dim bytes() As Byte = System.Text.Encoding.ASCII.GetBytes(params)
        req.ContentLength = bytes.Length

        Using os As Stream = req.GetRequestStream
            os.Write(bytes, 0, bytes.Length)
        End Using
        Dim resp As HttpWebResponse
        Try
            resp = DirectCast(req.GetResponse, HttpWebResponse)
        Catch ex As Exception
            Cls_FileLog.Scrivi(ex.Message.ToString)

            resp = Nothing
        End Try

        If resp Is Nothing Then
            Return String.Empty
        End If

        Dim sr As New System.IO.StreamReader(resp.GetResponseStream)
        Return sr.ReadToEnd.Trim


    End Function



    Public Function HttpGet(ByVal uri As String) As Boolean
        Try
            If Cls_Variabili.debug = True Then
                uri = "https://test.datimedia.it/test.php?param=" & uri.Replace("?", "-")
            End If

            Dim request As HttpWebRequest = CType(WebRequest.Create(uri), HttpWebRequest)
            request.AutomaticDecompression = DecompressionMethods.GZip Or DecompressionMethods.Deflate

            Using response As HttpWebResponse = CType(request.GetResponse(), HttpWebResponse)

                Using stream As Stream = response.GetResponseStream()

                    Using reader As StreamReader = New StreamReader(stream)
                        Return reader.ReadToEnd()
                    End Using
                End Using
            End Using
            Return True
        Catch
            Return False
        End Try
    End Function
End Class
