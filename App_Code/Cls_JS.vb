Imports System.Data
Imports System.Web.Script.Serialization
Imports System.Collections.Generic

Public Class Cls_JS



    Public Shared Function DataSetToJSON(dt As DataTable) As String

        Dim Jserializer As New JavaScriptSerializer()
        Jserializer.MaxJsonLength = 2000000
        Dim rowsList As New List(Of Dictionary(Of String, Object))()
        Dim row As Dictionary(Of String, Object)
        For Each dr As DataRow In dt.Rows
            row = New Dictionary(Of String, Object)()
            For Each col As DataColumn In dt.Columns
                If col.DataType Is Type.GetType("System.String") Then
                    Try
                        If dr.Item(col).ToString = "-" Then dr.Item(col) = ""
                    Catch ex As Exception

                    End Try
                End If
                'test campo stringa '-' da passare come vuoto
                row.Add(col.ColumnName, dr(col))
            Next
            rowsList.Add(row)
        Next
        'Return Jserializer.Serialize(rowsList)
        Return Newtonsoft.Json.JsonConvert.SerializeObject(rowsList, Newtonsoft.Json.Formatting.Indented)
    End Function


End Class
