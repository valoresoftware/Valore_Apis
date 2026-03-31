Imports System.Drawing
Public Class Cls_Base64
    Public Shared Function Base64ToImage(ByVal base64string As String) As System.Drawing.Image
        'Setup image and get data stream together

        Dim img As System.Drawing.Image
        Dim MS As System.IO.MemoryStream = New System.IO.MemoryStream
        Dim b64 As String = base64string.Replace(" ", "+")
        'Dim b64 As String
        'b64 = base64string
        Dim b() As Byte

        'Converts the base64 encoded msg to image data
        b = Convert.FromBase64String(b64)
        MS = New System.IO.MemoryStream(b, 0, b.Length)

        'creates image


        img = System.Drawing.Image.FromStream(MS)
        'If base64string.StartsWith("/9j/4") Then
        '    Dim perc As String
        '    perc = Cls_Variabili.Percorso_Locale_Temp & Date.Now.Millisecond.ToString & ".png"

        '    img.Save(perc)
        '    img = Image.FromFile(perc)
        'End If

        Return img
    End Function

    Public Shared Function SwicthColors(imgSource As Image) As Bitmap
        Dim bmpSource As Bitmap = DirectCast(imgSource, Bitmap)
        Dim bmpClone As Bitmap = DirectCast(bmpSource.Clone(), Bitmap)
        Dim colPixel As Color
        For i As Integer = 0 To bmpClone.Width - 1
            For j As Integer = 0 To bmpClone.Height - 1
                colPixel = bmpClone.GetPixel(i, j)
                bmpClone.SetPixel(i, j, Color.FromArgb(255 -
               colPixel.R, 255 - colPixel.G, 255 - colPixel.B))
            Next
        Next
        Dim bmpResult As Bitmap = DirectCast(bmpClone.Clone(), Bitmap)
        Return bmpResult
    End Function

    Public Shared Function ConvertImageToBase64(ByRef _image As System.Drawing.Image) As String
        Using mStream As New System.IO.MemoryStream
            _image.Save(mStream, Imaging.ImageFormat.Jpeg)
            Return Convert.ToBase64String(mStream.ToArray)
        End Using
    End Function

    Public Shared Function ConvertiFileToBase64(ByVal fileName As String) As String
        Return Convert.ToBase64String(System.IO.File.ReadAllBytes(fileName))
    End Function

    Public Shared Function ConvertiBase64ToFile(ByVal data64 As String, ByVal directory_destinazione As String, ByVal fileName As String) As String
        Dim bytes() As Byte = Convert.FromBase64String(data64)
        Dim percorso As String
        directory_destinazione = directory_destinazione.Replace("/", "\")
        If directory_destinazione.EndsWith("\") = False Then directory_destinazione &= "\"
        percorso = directory_destinazione & fileName
        Try
            System.IO.File.WriteAllBytes(percorso, bytes)
            Return percorso
        Catch
            Return String.Empty
        End Try
    End Function

    'Public Function Crea_Data64_Zip_Allegato(ByVal suffix As String, ByVal directory_destinazione As String, ByVal nomefile$, ByVal decode$) As String
    '    Dim percfile As String
    '    percfile = ConvertiBase64ToFile(decode, directory_destinazione, nomefile)
    '    Dim percZip As String
    '    percZip = percfile.Substring(0, percfile.LastIndexOf(".")).Trim & "-" & suffix & ".zip"
    '    If Cls_Zip.AddFileToZip(percZip, percfile, 9) = True Then
    '        Return ConvertiFileToBase64(percZip)
    '    Else
    '        Return String.Empty
    '    End If
    'End Function

    Public Shared Function Ritorna_Dati_Allegato_in_Memoria(ByVal data64 As String) As System.IO.MemoryStream
        Dim bytes() As Byte = Convert.FromBase64String(data64)
        Dim MS As System.IO.MemoryStream = New System.IO.MemoryStream(bytes)

        Return MS
    End Function
End Class
