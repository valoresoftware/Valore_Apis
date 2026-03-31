Imports System.Data
Imports System.Data.SqlClient
Imports System.Text
Imports System.IO
'Imports iTextSharp.text
'Imports iTextSharp.text.pdf
'Imports iTextSharp.text.html
'Imports iTextSharp.text.html.simpleparser
Imports System.Web.HttpContext
Imports ClosedXML.Excel



Public Class Cls_Esportazioni
    Private response As HttpResponse

    Public Sub New()
        response = Current.Response
    End Sub

    Public Sub Export_to_Word(ByVal dt As DataTable, ByVal nomefile$)
        'Create a dummy GridView
        Dim GridView1 As New GridView()
        GridView1.AllowPaging = False
        GridView1.DataSource = dt
        GridView1.DataBind()

        response.Clear()
        response.Buffer = True
        response.AddHeader("content-disposition",
             "attachment;filename=" & nomefile)
        response.Charset = ""
        response.ContentType = "application/vnd.ms-word "
        Dim sw As New StringWriter()
        Dim hw As New HtmlTextWriter(sw)
        GridView1.RenderControl(hw)
        response.Output.Write(sw.ToString())
        response.Flush()
        response.End()
        GridView1.Dispose()
        GridView1 = Nothing
    End Sub

    Public Sub Export_to_Excel_ms(ByRef dt As DataTable, ByVal nomefile$)
        Dim wb As New ClosedXML.Excel.XLWorkbook

        dt.TableName = "esportazione"

        wb.Worksheets.Add(dt)

        response.Clear()
        response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        response.AddHeader("content-disposition", "attachment;filename=" & nomefile)

        'Using ms As System.IO.MemoryStream = New System.IO.MemoryStream
        '    wb.SaveAs(ms)
        '    ms.WriteTo(response.OutputStream)
        '    ms.Close()
        'End Using


        Cls_GF.ResponseEnd()
    End Sub

    Public Sub Export_to_Excel_new(ByRef dt As DataTable, ByVal nomefile$)
        Cls_FileLog.Scrivi("export to: " & nomefile)

        Dim wb As New ClosedXML.Excel.XLWorkbook

        dt.TableName = "esportazione"
        Try
            wb.Worksheets.Add(dt)
            wb.Worksheets(0).Columns.AdjustToContents()

            response.Clear()
            response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            response.AddHeader("content-disposition", "attachment;filename=" & nomefile)

            Using ms As System.IO.MemoryStream = New System.IO.MemoryStream
                wb.SaveAs(ms)
                ms.WriteTo(response.OutputStream)
                ms.Close()
            End Using
        Catch ex As Exception
            Cls_FileLog.Scrivi("errore: " & ex.Message.ToString)
        End Try



        Cls_GF.ResponseEnd()
    End Sub

    Public Sub Export_to_Excel(ByVal dt As DataTable, ByVal nomefile$)

        'nomefile = HttpContext.Current.Server.MapPath("~" & "/public/" & nomefile)

        nomefile = nomefile.Replace(".xls", ".xlsx")
        Export_to_Excel_new(dt, nomefile)
        Exit Sub



        'Create a dummy GridView
        Dim GridView1 As New GridView()
        GridView1.AllowPaging = False
        GridView1.DataSource = dt
        GridView1.DataBind()

        response.Clear()
        response.Buffer = True
        response.AddHeader("content-disposition",
             "attachment;filename=" & nomefile)
        response.Charset = ""
        response.ContentType = "application/vnd.ms-excel"
        'response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        Dim sw As New StringWriter()
        Dim hw As New HtmlTextWriter(sw)

        For i As Integer = 0 To GridView1.Rows.Count - 1
            'Apply text style to each Row
            GridView1.Rows(i).Attributes.Add("class", "textmode")
        Next
        GridView1.RenderControl(hw)

        'style to format numbers to string
        Dim style As String = "<style> .textmode{mso-number-format:\@;}</style>"
        response.Write(style)
        response.Output.Write(sw.ToString())
        response.Flush()
        response.End()
        GridView1.Dispose()
        GridView1 = Nothing
    End Sub

    'Public Sub Export_to_PDF(ByVal dt As DataTable, ByVal largColPerc() As Single, ByVal nomefile$, ByVal titolo$, ByVal sottotitolo$)
    '    'Create a dummy GridView
    '    'Dim GridView1 As New GridView()
    '    'GridView1.AllowPaging = False
    '    'GridView1.DataSource = dt
    '    'GridView1.DataBind()

    '    response.ContentType = "application/pdf"
    '    response.AddHeader("content-disposition", _
    '           "attachment;filename=" & nomefile)
    '    response.Cache.SetCacheability(HttpCacheability.NoCache)
    '    'Dim sw As New StringWriter()
    '    'Dim hw As New HtmlTextWriter(sw)
    '    'GridView1.RenderControl(hw)
    '    'Dim sr As New StringReader(sw.ToString())
    '    'Dim pdfDoc As New Document(PageSize.A4, 10.0F, 10.0F, 10.0F, 0.0F)
    '    'Dim htmlparser As New HTMLWorker(pdfDoc)
    '    'PdfWriter.GetInstance(pdfDoc, response.OutputStream)
    '    'pdfDoc.Open()
    '    'htmlparser.Parse(sr)
    '    'pdfDoc.Close()
    '    Dim myCls As New Cls_ITextPDF(response, 2)

    '    response.Write(myCls.Rispondi_a_Stampa_Griglia(dt, largColPerc, Cls_ITextPDF.OrientamenoCarta.OrizzontaleNonRuotato, titolo, sottotitolo, ""))
    '    response.End()

    'End Sub

    Public Sub Export_to_CSV(ByVal dt As DataTable, ByVal nomefile$)
        response.Clear()
        response.Buffer = True
        response.AddHeader("content-disposition", _
                "attachment;filename=" & nomefile)
        response.Charset = ""
        response.ContentType = "application/text"

        Dim sb As New StringBuilder()
        For k As Integer = 0 To dt.Columns.Count - 1
            'add separator
            sb.Append(dt.Columns(k).ColumnName + ";"c)
        Next
        'append new line
        sb.Append(vbCr & vbLf)
        For i As Integer = 0 To dt.Rows.Count - 1
            For k As Integer = 0 To dt.Columns.Count - 1
                'add separator
                sb.Append(dt.Rows(i)(k).ToString() + ";"c)
            Next
            'append new line
            sb.Append(vbCr & vbLf)
        Next
        response.Output.Write(sb.ToString())
        response.Flush()
        response.End()
    End Sub
End Class
