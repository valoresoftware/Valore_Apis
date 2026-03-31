Imports System.Xml
Imports System.Data

Public Class Cls_XML
    Public Enum Formato
        Stringa = 1
        Decimale = 2
        Data = 3
        DecimaleconPunto = 4
    End Enum
    Private mXml As XmlTextWriter

    Private Sub AggiornaXML(ByRef ds As DataSet, ByVal nomefile As String)
        'nuova sezione 24-5 per gestire ISO-8859-1
        Dim settings As New XmlWriterSettings
        settings.Encoding = System.Text.Encoding.GetEncoding("ISO-8859-1")
        Using xmlw As XmlWriter = XmlWriter.Create(nomefile, settings)
            ds.WriteXml(xmlw)
            xmlw.Close()
        End Using
    End Sub

    Public Sub Cancella_Nodo_Tabella(ByVal nomefile$, ByVal nodo$)
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Exit Sub
        Try
            Dim ds As New DataSet
            ds.ReadXml(nomefile)
            If ds.Tables.Contains(nodo) Then ds.Tables.Remove(nodo)
            'ds.WriteXml(nomefile)
            AggiornaXML(ds, nomefile)
        Catch
        End Try
    End Sub

    Public Function Nodo_Presente(ByVal nomefile$, ByVal nodo$) As Boolean
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Return False
        Dim ret As Boolean
        Dim ds As New DataSet
        Try
            ds.ReadXml(nomefile)
            ret = ds.Tables.Contains(nodo)
        Catch
            ret = False
        End Try
        Return ret
    End Function

    Public Sub Cancella_Attributo_Nodi(ByVal nomefile$, ByVal nodo$, ByVal attributo$)
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Exit Sub
        Dim ds As New DataSet
        ds.ReadXml(nomefile)
        If ds.Tables.Contains(nodo) Then
            If ds.Tables(nodo).Rows.Count > 0 Then
                For i% = 0 To ds.Tables(nodo).Rows.Count - 1
                    ds.Tables(nodo).Columns.Remove(attributo)
                Next
            End If
        End If
        'ds.WriteXml(nomefile)
        AggiornaXML(ds, nomefile)
    End Sub

    Public Sub Cancella_Duplicati_Nodi(ByVal nomefile$, ByVal nodo$)
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Exit Sub
        Dim ds As New DataSet
        ds.ReadXml(nomefile)
        If ds.Tables.Contains(nodo) Then
            If ds.Tables(nodo).Rows.Count > 1 Then
                For i% = 1 To ds.Tables(nodo).Rows.Count - 1
                    ds.Tables(nodo).Rows.RemoveAt(i)
                Next
            End If
        End If
        'ds.WriteXml(nomefile)
        AggiornaXML(ds, nomefile)
    End Sub

    Public Sub Cancella_Elemento(ByVal nomefile$, ByVal nodo$, ByVal attributo$, ByVal valore$)
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Exit Sub
        Dim ds As New DataSet
        ds.ReadXml(nomefile)
        If ds.Tables.Contains(nodo) Then
            If ds.Tables(nodo).Rows.Count > 0 Then
                For i% = 0 To ds.Tables(nodo).Rows.Count - 1
                    If valore = ds.Tables(nodo).Rows(i).Item(attributo).ToString Then
                        ds.Tables(nodo).Rows(i).Delete()
                        Exit For
                    End If
                Next
            End If
        End If
        'ds.WriteXml(nomefile)
        AggiornaXML(ds, nomefile)

    End Sub

    Public Sub Aggiungi_Nodo(ByVal nomefile$, ByVal nodo$, ByVal attributi As List(Of String), ByVal valori As List(Of String))
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Exit Sub
        Dim ds As New DataSet
        Try
            ds.ReadXml(nomefile)
            If ds.Tables.Contains(nodo) Then ds.Tables.Remove(nodo)
            ds.Tables.Add(nodo)
            If attributi.Count > 0 Then
                For i% = 0 To attributi.Count - 1
                    With ds.Tables(nodo)
                        .Columns.Add(attributi(i))
                    End With
                    If valori.Count > 0 Then
                        Dim dr As DataRow
                        dr = ds.Tables(nodo).NewRow
                        For j% = 0 To valori.Count - 1
                            If Not Cls_GF.Vuoto(valori(j)) Then
                                dr(attributi(j)) = valori(j)
                            End If
                        Next
                        ds.Tables(nodo).Rows.Add(dr)
                    End If
                Next i
            End If
            

            'ds.WriteXml(nomefile)
            AggiornaXML(ds, nomefile)
        Catch
        End Try

    End Sub

    Public Function Ritorna_Valori_Attributi(ByVal nomefile$, ByVal nodo$, ByVal attributo$) As List(Of String)
        Dim ret As New List(Of String)
        If My.Computer.FileSystem.FileExists(nomefile) = False Then Return ret
        Dim ds As New DataSet
        ds.ReadXml(nomefile)
        If ds.Tables.Contains(nodo) Then
            If ds.Tables(nodo).Rows.Count > 0 Then
                For i% = 0 To ds.Tables(nodo).Rows.Count - 1
                    ret.Add(ds.Tables(nodo).Rows(i).Item(attributo).ToString)
                Next
            End If
        End If
        Return ret
    End Function

    Public Shared Function Valore_StandardUTF8(ByVal valore As String) As String

        Dim utf8Encoding As New System.Text.UTF8Encoding(True)
        Dim encodedString() As Byte

        encodedString = utf8Encoding.GetBytes(valore)

        Return utf8Encoding.GetString(encodedString)

    End Function

    Public Shared Sub Crea_Elemento(ByRef mXml As XmlTextWriter, ByVal nodo$, ByVal valore$, ByVal format As Formato, ByVal obbligatorio As Boolean, Optional ByVal lung_min% = 0, Optional ByVal lung_max% = 0)
        If Cls_GF.Vuoto(nodo) Then Exit Sub
        If Cls_GF.Vuoto(valore) And obbligatorio = True Then
            'Messaggi.Avviso("Attenzione! Il nodo " & nodo & " deve essere obbligatoriamente valorizzato.", Cls_Costanti.Intestazione_Programma)
            Exit Sub
        End If
        Dim appD As Decimal
        If format = Formato.Decimale Or format = Formato.DecimaleconPunto Then
            Decimal.TryParse(valore, appD)
            appD = Math.Round(appD, 2)
            If appD < 0 Then
                'Dim debug As Integer
                'debug = -1
            End If

            valore = Formattazione.Formatta_senza_separatore_migliaia(appD, 2)
        End If
        Dim appDt As Date
        If format = Formato.Data Then
            If Date.TryParse(valore, appDt) = True Then
                valore = appDt.Year.ToString & "-" & appDt.Month.ToString.PadLeft(2, "0"c) & "-" & appDt.Day.ToString.PadLeft(2, "0"c)
            Else
                valore = "1900-01-01"
            End If
        End If

        If obbligatorio = False And Cls_GF.Vuoto(valore) Then Exit Sub
        If obbligatorio = False And format = Formato.Decimale And appD = 0 Then
            Exit Sub
        End If
        If obbligatorio = False And format = Formato.DecimaleconPunto And appD = 0 Then
            Exit Sub
        End If

        If format = Formato.DecimaleconPunto Then valore = valore.Replace(",", ".")
        If format = Formato.Decimale Then valore = valore.Replace(".", ",")

        If valore.ToLower = "false" And obbligatorio = False And lung_min = 1 And lung_max = 1 And format = Formato.Stringa Then Exit Sub

        If valore.ToLower = "true" And lung_min = 1 And lung_max = 1 And format = Formato.Stringa Then valore = "1"
        If valore.ToLower = "false" And lung_min = 1 And lung_max = 1 And format = Formato.Stringa Then valore = "0"

        If format = Formato.Stringa Then
            valore = valore.Replace("–", "-")
            valore = valore.Replace("Š", "S")
        End If

        mXml.WriteStartElement(nodo)
        If lung_min <> 0 Then
            If valore.Length < lung_min Then
                For i% = 1 To lung_min - valore.Length
                    valore &= " "
                Next
            End If
        End If
        If lung_max <> 0 Then
            If valore.Length > lung_max Then
                valore = valore.Substring(0, lung_max)
            End If
        End If
        mXml.WriteString(Cls_XML.Valore_StandardUTF8(valore))
        mXml.WriteEndElement()
    End Sub
End Class
