Imports System.IO
Imports System.Reflection
Imports iTextSharp.text
Imports iTextSharp.text.pdf
Imports Microsoft.VisualBasic
Imports System.Data

Imports System.Web.HttpContext


Public Class Cls_ITextPDF
    Public Enum OrientamenoCarta
        Verticale
        Orizzontale
        OrizzontaleNonRuotato
    End Enum
    Public Enum Allineamento
        Sinistra
        Destra
        Centrato
        Giustificato
    End Enum

    Public Enum ColoreScritta
        Nero = 0
        Grigio = 1
        Rosso = 2
        Bianco = 3
        Ciano = 4
        Blu = 5
        Giallo = 6
        Verde = 7
        ArancioMM = 8
        VerdeMM = 9
        GrigioMM = 10
        AzzurroMM = 11
        GrigioChiaro = 12
        RossoScuro = 13
    End Enum

    Private _response As HttpResponse
    Public Template As String
    Public PercorsoPDF As String
    Public documentoPDF As Document
    Protected contenuto As PdfContentByte
    Public scrittore As PdfWriter
    Public orientamento As OrientamenoCarta = OrientamenoCarta.Verticale
    Public coordinate_pollici_pixel As Integer

    Public ReadOnly font As BaseFont = BaseFont.CreateFont(BaseFont.COURIER, BaseFont.CP1252, False)
    Public ReadOnly fontBold As BaseFont = BaseFont.CreateFont(BaseFont.COURIER_BOLD, BaseFont.CP1252, False)
    Public ReadOnly fontModel As BaseFont = BaseFont.CreateFont(BaseFont.HELVETICA, BaseFont.CP1252, False)
    Public ReadOnly fontModelBold As BaseFont = BaseFont.CreateFont(BaseFont.HELVETICA_BOLD, BaseFont.CP1252, False)
    Public ReadOnly fontRoman As BaseFont = BaseFont.CreateFont(BaseFont.TIMES_ROMAN, BaseFont.CP1252, False)
    Public ReadOnly fontRomanBold As BaseFont = BaseFont.CreateFont(BaseFont.TIMES_BOLD, BaseFont.CP1252, False)
    'Public ReadOnly FontPar_Roman As iTextSharp.text.Font.FontFamily = iTextSharp.text.Font.FontFamily.TIMES_ROMAN
    'Public ReadOnly FontPar_Courier As iTextSharp.text.Font.FontFamily = iTextSharp.text.Font.FontFamily.COURIER
    'Public ReadOnly FontPar_Helvetica As iTextSharp.text.Font.FontFamily = iTextSharp.text.Font.FontFamily.HELVETICA


    Public Property _template As String
        Get
            Return Template
        End Get
        Set(ByVal value As String)
            Template = value
        End Set
    End Property

    Public Property _percorsoPDF As String
        Get
            Return PercorsoPDF
        End Get
        Set(value As String)
            PercorsoPDF = value
        End Set
    End Property

    Public Property _orientamento As OrientamenoCarta
        Get
            Return orientamento
        End Get
        Set(value As OrientamenoCarta)
            orientamento = value
        End Set
    End Property

    Public Property _documentoPDF As Document
        Get
            Return documentoPDF
        End Get
        Set(value As Document)
            documentoPDF = value
        End Set
    End Property

    Public Sub Aggiungi_Template(ByVal mioTemplate$, ByVal pagina%)
        Dim modello As PdfReader = Nothing
        Try
            If mioTemplate = Nothing Then
                Exit Sub
            End If
            modello = New PdfReader(mioTemplate)
            Dim background As PdfTemplate = scrittore.GetImportedPage(modello, pagina)
            contenuto = scrittore.DirectContentUnder
            Dim pageRotation As Integer = modello.GetPageRotation(pagina)
            Dim pageWidth As Single = modello.GetPageSizeWithRotation(pagina).Width
            Dim pageHeight As Single = modello.GetPageSizeWithRotation(pagina).Height
            Select Case pageRotation
                Case 0
                    contenuto.AddTemplate(background, 1.0F, 0, 0, 1.0F, 0, 0)
                Case 90
                    contenuto.AddTemplate(background, 0, -1.0F, 1.0F, 0, 0, pageHeight)
                Case 180
                    contenuto.AddTemplate(background, -1.0F, 0, 0, -1.0F, pageWidth, pageHeight)
                Case 270
                    contenuto.AddTemplate(background, 0, 1.0F, -1.0F, 0, pageWidth, 0)
            End Select
            'contenuto.AddTemplate(background, 0, 0)
        Catch

        End Try
        Try
            If modello Is Nothing Then modello.Close()
        Catch
        End Try
    End Sub

    Private Sub Aggiungi_Template()
        Dim modello As PdfReader = Nothing
        Try

            modello = New PdfReader(Template)
            Dim background As PdfTemplate = scrittore.GetImportedPage(modello, 1)
            contenuto = scrittore.DirectContentUnder
            Dim pageRotation As Integer = modello.GetPageRotation(1)
            Dim pageWidth As Integer = modello.GetPageSizeWithRotation(1).Width
            Dim pageHeight As Integer = modello.GetPageSizeWithRotation(1).Height
            Select Case pageRotation
                Case 0
                    contenuto.AddTemplate(background, 1.0F, 0, 0, 1.0F, 0, 0)
                Case 90
                    contenuto.AddTemplate(background, 0, -1.0F, 1.0F, 0, 0, pageHeight)
                Case 180
                    contenuto.AddTemplate(background, -1.0F, 0, 0, -1.0F, pageWidth, pageHeight)
                Case 270
                    contenuto.AddTemplate(background, 0, 1.0F, -1.0F, 0, pageWidth, 0)
            End Select
            'contenuto.AddTemplate(background, 0, 0)
        Catch
        End Try
        Try
            If modello Is Nothing Then modello.Close()
        Catch
        End Try
    End Sub

    Private Function Conv(ByVal pollici As Double) As Single
        Dim ret As Single
        ret = CType(Math.Round(pollici / 0.82999999999999996, 0), Single)
        Return ret
    End Function

    Private Function ConvX(ByVal pixel As Double) As Single
        Dim ret As Single
        ret = CType(Math.Round(pixel * 0.82999999999999996, 2), Single)
        Return ret
    End Function

    Private Function ConvY(ByVal pixel As Double) As Single
        Dim ret As Single
        Select Case orientamento
            Case OrientamenoCarta.Verticale, OrientamenoCarta.Orizzontale
                ret = CType(Math.Round((842.5 - (pixel * 0.82999999999999996)), 2), Single)
            Case OrientamenoCarta.OrizzontaleNonRuotato
                ret = CType(Math.Round((595 - (pixel * 0.82999999999999996)), 2), Single)
        End Select
        Return ret
    End Function

    Private Function ConvertiMM_in_Pixel(ByVal mm As Integer, ByVal xy As Integer) As Integer
        Dim ret As Integer
        Select Case xy
            Case 1 'x
                Select Case orientamento
                    Case OrientamenoCarta.Verticale, OrientamenoCarta.Orizzontale
                        ret = CType(Math.Round(mm / 210 * 714, 0), Integer)
                    Case Else
                        ret = CType(Math.Round(mm / 297 * 1010, 0), Integer)
                End Select
            Case 2 'y
                Select Case orientamento
                    Case OrientamenoCarta.OrizzontaleNonRuotato
                        ret = CType(Math.Round(mm / 210 * 714, 0), Integer)
                    Case Else
                        ret = CType(Math.Round(mm / 297 * 1010, 0), Integer)
                End Select
        End Select
        Return ret

    End Function

    Private Function Conv_mm_X(ByVal mm As Double) As Single
        Return ConvX(ConvertiMM_in_Pixel(mm, 1))
    End Function

    Private Function Conv_mm_Y(ByVal mm As Double) As Single
        Return ConvY(ConvertiMM_in_Pixel(mm, 2))
    End Function

    Public Sub Crea_PDF()
        Dim myDocument As Document = Nothing

        Select Case orientamento
            Case OrientamenoCarta.Verticale
                myDocument = New Document(PageSize.A4)
            Case OrientamenoCarta.Orizzontale
                myDocument = New Document(PageSize.A4.Rotate)
            Case OrientamenoCarta.OrizzontaleNonRuotato
                myDocument = New Document(New Rectangle(842, 595))

        End Select

        If Cls_GF.Vuoto(PercorsoPDF) Then
            scrittore = PdfWriter.GetInstance(myDocument, _response.OutputStream)
        Else
            scrittore = PdfWriter.GetInstance(myDocument, New FileStream(PercorsoPDF, FileMode.Create))
        End If

        myDocument.Open()
        documentoPDF = myDocument

        documentoPDF.NewPage()
        Aggiungi_Template()
        contenuto = scrittore.DirectContent

    End Sub

    


    Public Sub Inserisci_frase(ByVal frase As String, ByVal coo_x As Single, ByVal coo_y As Single, ByVal fontS As BaseFont, Optional ByVal dimensioni As Integer = 8, Optional ByVal TipoAllineamento As Allineamento = Allineamento.Sinistra, Optional ByVal max_num_caratteri As Integer = 0, Optional ByVal SaltoRiga As Double = 10, Optional ByRef salto_riga As Double = 0, Optional ByVal Colore As ColoreScritta = 0)
        Dim stringa$ = frase
        Dim ultimospazio% = 0
        Dim posizione% = 1
        Select Case coordinate_pollici_pixel
            Case 2
                coo_y = ConvY(coo_y)
                coo_x = ConvX(coo_x)
                SaltoRiga = ConvX(SaltoRiga)
            Case 3
                coo_y = Conv_mm_Y(coo_y)
                coo_x = Conv_mm_X(coo_x)
                SaltoRiga = Conv_mm_X(SaltoRiga)
        End Select
        
        Dim y_pos As Single = coo_y
        Dim x_pos As Single = coo_x
        If stringa.Length <= max_num_caratteri Or max_num_caratteri = 0 Then
            Scrivi_frase(stringa, coo_x, coo_y, fontS, dimensioni, TipoAllineamento, Colore)
        Else
            If max_num_caratteri > 0 And SaltoRiga = 0 Then
                stringa = frase.Substring(0, max_num_caratteri)
                Scrivi_frase(stringa, coo_x, coo_y, fontS, dimensioni, TipoAllineamento, Colore)
            Else
                Do While posizione <= stringa.Length
                    If Mid(stringa, posizione, 1) = " " Then ultimospazio = posizione
                    posizione += 1
                    If posizione > max_num_caratteri Then
                        If ultimospazio <> 0 Then
                            Scrivi_frase(Mid(stringa, 1, ultimospazio - 1), x_pos, y_pos, fontS, dimensioni, TipoAllineamento, Colore)
                            stringa = Mid(stringa, ultimospazio + 1)
                        Else
                            Scrivi_frase(Mid(stringa, 1, max_num_caratteri), x_pos, y_pos, fontS, dimensioni, TipoAllineamento, Colore)
                            stringa = Mid(stringa, max_num_caratteri + 1)
                        End If
                        posizione = 1
                        ultimospazio = 0
                        If orientamento = OrientamenoCarta.Verticale Or orientamento = OrientamenoCarta.OrizzontaleNonRuotato Then y_pos -= CType(SaltoRiga, Single) Else x_pos += CType(SaltoRiga, Single)
                        If coordinate_pollici_pixel <> 2 Then salto_riga += SaltoRiga Else salto_riga += Conv(SaltoRiga)
                    End If
                Loop
                If String.IsNullOrEmpty(stringa) = False Then Scrivi_frase(stringa, x_pos, y_pos, fontS, dimensioni, TipoAllineamento, Colore)
            End If

        End If
    End Sub


    Private Sub Scrivi_frase(ByVal frase As String, ByVal coo_x As Single, ByVal coo_y As Single, ByVal fontS As BaseFont, ByVal dimensioni As Integer, ByVal TipoAllineamento As Allineamento, ByVal Colore As ColoreScritta)
        Dim rotazione As Integer = 0
        contenuto.BeginText()
        contenuto.SetFontAndSize(fontS, dimensioni)
        Select Case Colore
            Case ColoreScritta.Nero
                contenuto.SetRGBColorFill(0, 0, 0)
            Case ColoreScritta.Grigio
                contenuto.SetRGBColorFill(0, 33, 66)
            Case ColoreScritta.Rosso
                contenuto.SetRGBColorFill(255, 0, 0)
            Case ColoreScritta.Ciano
                contenuto.SetRGBColorFill(102, 153, 166)
            Case ColoreScritta.Verde
                contenuto.SetRGBColorFill(77, 226, 91)
        End Select
        'contenuto.SetRGBColorFill(0, 0, 0)
        If orientamento = OrientamenoCarta.Orizzontale Then rotazione = 90
        Select Case TipoAllineamento
            Case Allineamento.Sinistra
                contenuto.ShowTextAligned(PdfContentByte.ALIGN_LEFT, frase.Trim, coo_x, coo_y, rotazione)
            Case Allineamento.Destra
                contenuto.ShowTextAligned(PdfContentByte.ALIGN_RIGHT, frase.Trim, coo_x, coo_y, rotazione)
            Case Allineamento.Centrato
                contenuto.ShowTextAligned(PdfContentByte.ALIGN_CENTER, frase.Trim, coo_x, coo_y, rotazione)
        End Select
        contenuto.EndText()
    End Sub

    Public Sub Scrivi_Frase(ByVal paragrafo As String, ByVal coo_x As Single, ByVal coo_y As Single, ByVal altezza_par As Single, ByVal fontF As BaseFont, ByVal dimensioni As Integer, Optional ByVal TipoAllineamento As Allineamento = Allineamento.Sinistra, Optional ByVal grassetto As Boolean = False, Optional ByVal colore As ColoreScritta = ColoreScritta.Nero, Optional ByVal salto_riga As Single = 1.1D, Optional ByVal larghezza_par As Single = 0)
        Dim stile As Integer
        If grassetto = True Then stile = iTextSharp.text.Font.BOLD Else stile = iTextSharp.text.Font.NORMAL

        Dim par_color As iTextSharp.text.Color
        Select Case colore
            Case ColoreScritta.Nero : par_color = Color.BLACK
            Case ColoreScritta.Rosso : par_color = Color.RED
            Case ColoreScritta.Grigio : par_color = Color.GRAY
            Case ColoreScritta.Verde : par_color = Color.GREEN

            Case ColoreScritta.Ciano : par_color = Color.CYAN
            Case Else : par_color = Color.BLACK
        End Select

        If coordinate_pollici_pixel = 2 Then
            coo_y = ConvY(coo_y)
            coo_x = ConvX(coo_x)
            altezza_par = ConvX(altezza_par)
            larghezza_par = ConvX(larghezza_par)
        End If


        Dim fontP As New Font(fontF, dimensioni, stile, par_color)
        Dim Col As New ColumnText(contenuto)
        If larghezza_par = 0 Then larghezza_par = documentoPDF.PageSize.Width - coo_x Else larghezza_par = coo_x + larghezza_par
        altezza_par = coo_y + altezza_par

        'left - bottom - right - top
        Col.SetSimpleColumn(coo_x, altezza_par, larghezza_par, coo_y)
        Dim par As New Paragraph(paragrafo, fontP)

        par.SpacingAfter = 0
        par.SpacingBefore = 0
        par.SetLeading(salto_riga, salto_riga)

        Select Case TipoAllineamento
            Case Allineamento.Centrato : par.Alignment = Element.ALIGN_CENTER
            Case Allineamento.Destra : par.Alignment = Element.ALIGN_RIGHT
            Case Allineamento.Sinistra : par.Alignment = Element.ALIGN_LEFT
            Case Allineamento.Giustificato : par.Alignment = Element.ALIGN_JUSTIFIED
        End Select
        Col.AddElement(par)
        Col.Go()

    End Sub


    Public Sub Aggiungi_Paragrafo(ByVal paragrafo As String, ByVal coo_x As Single, ByVal coo_y As Single, ByVal altezza_par As Single, ByVal fontF As BaseFont, ByVal dimensioni As Integer, Optional ByVal TipoAllineamento As Allineamento = Allineamento.Sinistra, Optional ByVal grassetto As Boolean = False, Optional ByVal colore As ColoreScritta = ColoreScritta.Nero, Optional ByVal spazio_riga As Single = 1.3D)
        Dim stile As Integer
        If grassetto = True Then stile = iTextSharp.text.Font.BOLD Else stile = iTextSharp.text.Font.NORMAL
        Dim par_color As iTextSharp.text.Color
        Select Case colore
            Case ColoreScritta.Nero : par_color = iTextSharp.text.Color.BLACK
            Case ColoreScritta.Rosso : par_color = iTextSharp.text.Color.RED
            Case ColoreScritta.Grigio : par_color = iTextSharp.text.Color.GRAY
            Case ColoreScritta.Ciano : par_color = iTextSharp.text.Color.CYAN
            Case Else : par_color = iTextSharp.text.Color.BLACK
        End Select

        'If coordinate_pollici_pixel = 2 Then
        '    coo_y = ConvY(coo_y)
        '    coo_x = ConvX(coo_x)
        '    altezza_par = ConvX(altezza_par)
        'End If

        ' altezza_par = fontF.GetAscentPoint(paragrafo, dimensioni) - fontF.GetDescentPoint(paragrafo, dimensioni)


        Select Case coordinate_pollici_pixel
            Case 2
                coo_y = ConvY(coo_y)
                coo_x = ConvX(coo_x)
                altezza_par = ConvX(altezza_par)
            Case 3
                coo_y = Conv_mm_Y(coo_y)
                coo_x = Conv_mm_X(coo_x)
                altezza_par = Conv_mm_X(altezza_par)
        End Select

        Dim fontp As New Font(fontF, dimensioni, stile, par_color)
        Dim Col As New ColumnText(contenuto)
        Col.SetSimpleColumn(coo_x, coo_y, documentoPDF.PageSize.Width - coo_x, altezza_par)
        Dim par As New Paragraph(paragrafo, fontp)

        par.SpacingAfter = 0
        par.SpacingBefore = 0
        par.SetLeading(0, 1.3)

        Select Case TipoAllineamento
            Case Allineamento.Centrato : par.Alignment = Element.ALIGN_CENTER
            Case Allineamento.Destra : par.Alignment = Element.ALIGN_RIGHT
            Case Allineamento.Sinistra : par.Alignment = Element.ALIGN_LEFT
            Case Allineamento.Giustificato : par.Alignment = Element.ALIGN_JUSTIFIED
        End Select
        Col.AddElement(par)
        Col.Go()



    End Sub

    Public Sub Nuova_Pagina()
        documentoPDF.NewPage()
        Aggiungi_Template()

        contenuto = scrittore.DirectContent
    End Sub

    Public Sub Termina_PDF()
        scrittore.Flush()
        documentoPDF.Close()
    End Sub

    Public Sub Inserisci_Riga(ByVal coo_x As Single, ByVal coo_y As Single, ByVal lunghezza As Single, ByVal altezza As Single, Optional ByVal spessore As Single = 0.4)
        'If coordinate_pollici_pixel = 2 Then
        '    coo_y = ConvY(coo_y)
        '    coo_x = ConvX(coo_x)
        '    lunghezza = ConvX(lunghezza)
        '    altezza = ConvX(altezza)
        'End If
        Select Case coordinate_pollici_pixel
            Case 2
                coo_y = ConvY(coo_y)
                coo_x = ConvX(coo_x)
                lunghezza = ConvX(lunghezza)
                altezza = ConvX(altezza)
            Case 3
                coo_y = Conv_mm_Y(coo_y)
                coo_x = Conv_mm_X(coo_x)
                lunghezza = Conv_mm_X(lunghezza)
                altezza = Conv_mm_X(altezza)
        End Select
        contenuto.SetLineWidth(spessore)
        contenuto.MoveTo(coo_x, coo_y)
        contenuto.LineTo(coo_x + lunghezza, coo_y + altezza)
        contenuto.Stroke()
    End Sub

    Public Sub Inserisci_Linea(ByVal coo_x1 As Single, ByVal coo_y1 As Single, ByVal coo_x2 As Single, ByVal coo_y2 As Single, Optional ByVal spessore As Single = 0.4)
        'If coordinate_pollici_pixel = 2 Then
        '    coo_y1 = ConvY(coo_y1)
        '    coo_x1 = ConvX(coo_x1)
        '    coo_y2 = ConvY(coo_y2)
        '    coo_x2 = ConvX(coo_x2)
        'End If
        Select Case coordinate_pollici_pixel
            Case 2
                coo_y1 = ConvY(coo_y1)
                coo_x1 = ConvX(coo_x1)
                coo_y2 = ConvY(coo_y2)
                coo_x2 = ConvX(coo_x2)
            Case 3
                coo_y1 = Conv_mm_Y(coo_y1)
                coo_x1 = Conv_mm_X(coo_x1)
                coo_y2 = Conv_mm_Y(coo_y2)
                coo_x2 = Conv_mm_X(coo_x2)
        End Select
        contenuto.SetLineWidth(spessore)
        contenuto.MoveTo(coo_x1, coo_y1)
        contenuto.LineTo(coo_x2, coo_y2)
        contenuto.Stroke()
    End Sub

    Public Sub Inserisci_Rettangolo(ByVal coo_x1 As Single, ByVal coo_y1 As Single, ByVal coo_x2 As Single, ByVal coo_y2 As Single, Optional ByVal spessore As Single = 0.4, Optional ByVal Riempi As Boolean = False, Optional ByVal colore As iTextSharp.text.Color = Nothing)
        'If coordinate_pollici_pixel = 2 Then
        '    coo_y1 = ConvY(coo_y1)
        '    coo_x1 = ConvX(coo_x1)
        '    coo_y2 = ConvY(coo_y2)
        '    coo_x2 = ConvX(coo_x2)
        'End If
        Select Case coordinate_pollici_pixel
            Case 2
                coo_y1 = ConvY(coo_y1)
                coo_x1 = ConvX(coo_x1)
                coo_y2 = ConvY(coo_y2)
                coo_x2 = ConvX(coo_x2)
            Case 3
                coo_y1 = Conv_mm_Y(coo_y1)
                coo_x1 = Conv_mm_X(coo_x1)
                coo_y2 = Conv_mm_Y(coo_y2)
                coo_x2 = Conv_mm_X(coo_x2)
        End Select
        contenuto.SetLineWidth(spessore)
        contenuto.SetRGBColorFill(100, 100, 100)
        If colore Is Nothing Then colore = iTextSharp.text.Color.BLACK
        contenuto.SetColorStroke(colore)
        contenuto.MoveTo(coo_x1, coo_y1)
        contenuto.LineTo(coo_x2, coo_y1)
        contenuto.LineTo(coo_x2, coo_y2)
        contenuto.LineTo(coo_x1, coo_y2)
        If Riempi = False Then contenuto.ClosePathStroke() Else contenuto.ClosePathFillStroke()
    End Sub

    Public Sub Inserisci_Rettangolo_Colorato(ByVal coo_x1 As Single, ByVal coo_y1 As Single, ByVal coo_x2 As Single, ByVal coo_y2 As Single, ByVal colore_riempimento As ColoreScritta, Optional ByVal spessore As Single = 0.4, Optional ByVal colore As iTextSharp.text.Color = Nothing)
        If coordinate_pollici_pixel = 2 Then
            coo_y1 = ConvY(coo_y1)
            coo_x1 = ConvX(coo_x1)
            coo_y2 = ConvY(coo_y2)
            coo_x2 = ConvX(coo_x2)
        End If
        contenuto.SetLineWidth(spessore)
        Select Case colore_riempimento
            Case ColoreScritta.Nero
                contenuto.SetRGBColorFill(0, 0, 0)

            Case ColoreScritta.Grigio
                contenuto.SetRGBColorFill(0, 33, 66)

            Case ColoreScritta.Rosso
                contenuto.SetRGBColorFill(255, 0, 0)
            Case ColoreScritta.Ciano
                contenuto.SetRGBColorFill(95, 158, 160)
            Case ColoreScritta.Giallo
                contenuto.SetRGBColorFill(248, 235, 84)
            Case ColoreScritta.Verde
                contenuto.SetRGBColorFill(159, 213, 183)
            Case ColoreScritta.ArancioMM
                contenuto.SetRGBColorFill(253, 233, 217)
            Case ColoreScritta.VerdeMM
                contenuto.SetRGBColorFill(235, 241, 222)
            Case ColoreScritta.GrigioMM
                contenuto.SetRGBColorFill(242, 242, 242)
            Case ColoreScritta.AzzurroMM
                contenuto.SetRGBColorFill(218, 238, 243)
            Case ColoreScritta.Bianco
                contenuto.SetRGBColorFill(255, 255, 255)
            Case ColoreScritta.GrigioChiaro
                contenuto.SetRGBColorFill(192, 192, 192)
            Case ColoreScritta.RossoScuro
                contenuto.SetRGBColorFill(202, 32, 39)
        End Select


        If colore_riempimento = ColoreScritta.ArancioMM Or colore_riempimento = ColoreScritta.GrigioMM Or colore_riempimento = ColoreScritta.VerdeMM Or colore_riempimento = ColoreScritta.AzzurroMM Or colore_riempimento = ColoreScritta.RossoScuro Then
            Select Case colore_riempimento
                Case ColoreScritta.ArancioMM
                    contenuto.SetRGBColorStroke(253, 233, 217)
                Case ColoreScritta.VerdeMM
                    contenuto.SetRGBColorStroke(235, 241, 222)
                Case ColoreScritta.GrigioMM
                    contenuto.SetRGBColorStroke(242, 242, 242)
                Case ColoreScritta.AzzurroMM
                    contenuto.SetRGBColorStroke(218, 238, 243)
                Case ColoreScritta.RossoScuro
                    contenuto.SetRGBColorStroke(202, 32, 39)
            End Select
        Else
            If colore Is Nothing = False Then contenuto.SetColorStroke(colore) Else contenuto.SetColorStroke(iTextSharp.text.Color.BLACK)
        End If
        contenuto.MoveTo(coo_x1, coo_y1)
        contenuto.LineTo(coo_x2, coo_y1)
        contenuto.LineTo(coo_x2, coo_y2)
        contenuto.LineTo(coo_x1, coo_y2)
        contenuto.ClosePathFillStroke()
    End Sub

    Public Sub Aggiungi_immagine(ByVal percorso As String, ByVal nome As String, ByVal coo_x As Single, ByVal coo_y As Single, ByVal larghezza As Single, ByVal altezza As Single, Optional ByVal rotazione As Single = 0, Optional ByVal larghezza_bordo As Single = 0)
        'questa è l'istanza dell'immagine da inserire
        Dim immagine As Image
        'percorso dell'immagine
        Dim percorso_immagine As String
        'controllo se se il percorso NON finisce con \, in tal caso lo aggiungo
        percorso.Replace("/", "\")
        If (String.IsNullOrEmpty(percorso) Or String.IsNullOrEmpty(nome)) Then
            Exit Sub
        ElseIf (Not percorso.EndsWith("\")) Then
            percorso_immagine = percorso & "\"
        Else
            percorso_immagine = percorso
        End If
        If orientamento = OrientamenoCarta.Orizzontale Then rotazione = 90

        'If coordinate_pollici_pixel = 2 Then
        '    coo_y = ConvY(coo_y)
        '    coo_x = ConvX(coo_x)
        '    larghezza = ConvX(larghezza)
        '    altezza = ConvX(altezza)
        '    larghezza_bordo = ConvX(larghezza_bordo)
        'End If

        Select Case coordinate_pollici_pixel
            Case 2
                coo_y = ConvY(coo_y)
                coo_x = ConvX(coo_x)
                larghezza = ConvX(larghezza)
                altezza = ConvX(altezza)
                larghezza_bordo = ConvX(larghezza_bordo)
            Case 3
                coo_y = Conv_mm_Y(coo_y)
                coo_x = Conv_mm_X(coo_x)
                larghezza = Conv_mm_X(larghezza)
                altezza = Conv_mm_X(altezza)
                larghezza_bordo = Conv_mm_X(larghezza_bordo)
        End Select
        'creo l'istanza dell'imagine
        immagine = Image.GetInstance(percorso_immagine & nome)
        'setto la posizione x e y dell'immagine
        immagine.SetAbsolutePosition(coo_x, coo_y)
        'imposto la rotazione
        immagine.RotationDegrees = rotazione
        'imposto la scala dell'altezza
        immagine.ScaleAbsoluteHeight(altezza)
        'imposto la scala della larghezza
        immagine.ScaleAbsoluteWidth(larghezza)
        'imposto la larghezza del bordo
        immagine.BorderWidth = larghezza_bordo
        'aggiungo al documento l'immagine
        'DOCUMENTO.Add(immagine)
        contenuto.AddImage(immagine)
    End Sub

    Public Sub Aggiungi_immagine(ByRef rif_immagine As System.Drawing.Image, ByVal coo_x As Single, ByVal coo_y As Single, ByVal larghezza As Single, ByVal altezza As Single, Optional ByVal rotazione As Single = 0, Optional ByVal larghezza_bordo As Single = 0)
        'questa è l'istanza dell'immagine da inserire
        Dim immagine As Image

        If orientamento = OrientamenoCarta.Orizzontale Then rotazione = 90

        'If coordinate_pollici_pixel = 2 Then
        '    coo_y = ConvY(coo_y)
        '    coo_x = ConvX(coo_x)
        '    larghezza = ConvX(larghezza)
        '    altezza = ConvX(altezza)
        '    larghezza_bordo = ConvX(larghezza_bordo)
        'End If
        Select Case coordinate_pollici_pixel
            Case 2
                coo_y = ConvY(coo_y)
                coo_x = ConvX(coo_x)
                larghezza = ConvX(larghezza)
                altezza = ConvX(altezza)
                larghezza_bordo = ConvX(larghezza_bordo)
            Case 3
                coo_y = Conv_mm_Y(coo_y)
                coo_x = Conv_mm_X(coo_x)
                larghezza = Conv_mm_X(larghezza)
                altezza = Conv_mm_X(altezza)
                larghezza_bordo = Conv_mm_X(larghezza_bordo)
        End Select
        'creo l'istanza dell'imagine
        immagine = Image.GetInstance(rif_immagine, System.Drawing.Imaging.ImageFormat.Gif)
        'setto la posizione x e y dell'immagine
        immagine.SetAbsolutePosition(coo_x, coo_y)
        'imposto la rotazione
        immagine.RotationDegrees = rotazione
        'imposto la scala dell'altezza
        immagine.ScaleAbsoluteHeight(altezza)
        'imposto la scala della larghezza
        immagine.ScaleAbsoluteWidth(larghezza)
        'imposto la larghezza del bordo
        immagine.BorderWidth = larghezza_bordo
        'aggiungo al documento l'immagine
        'DOCUMENTO.Add(immagine)
        contenuto.AddImage(immagine)
    End Sub
#Region "Stampa Griglie"

    Public Function Rispondi_a_Stampa_Griglia(ByRef dt As DataTable, ByVal largpercColonne() As Single, ByVal Morientamento As OrientamenoCarta, ByVal Mtitolo$, ByVal MSottotitolo$, ByVal Mintesta_ditta$) As iTextSharp.text.Document
        orientamento = Morientamento
        PercorsoPDF = ""
        Try
            Crea_PDF()
        Catch ex As Exception
            Return Nothing
        End Try
        Inserisci_Tabella(dt, largpercColonne, Mtitolo, Mintesta_ditta, , , , , MSottotitolo)
        Termina_PDF()
        Return documentoPDF

    End Function

    Public Sub Scrivi_Intestazione_Tabella(ByVal Titolo As String, ByVal Azienda As String, ByVal data As String, ByVal sottoTitolo As String)
        If data = "" Then
            data = Date.Now.ToString("dd/MM/yyyy")
        End If
        Inserisci_frase(Azienda, 5, 25, fontModel, 10)
        Inserisci_frase(Titolo, 505, 50, fontModelBold, 13, Cls_ITextPDF.Allineamento.Centrato)
        Inserisci_frase(data, 1000, 25, fontModel, 10, Cls_ITextPDF.Allineamento.Destra)
        Inserisci_frase(sottoTitolo, 505, 80, fontModel, 8, Cls_ITextPDF.Allineamento.Centrato)
    End Sub

    Private Sub Stampa_Num_Pagina(ByVal nPagina As Integer, ByVal ultimaPagina As Boolean)
        Dim stampaPagina As String = "pag " & nPagina.ToString
        If ultimaPagina = False Then
            stampaPagina &= " - segue..."
        End If
        Inserisci_frase(stampaPagina, 505, 690, fontModel, 9, Cls_ITextPDF.Allineamento.Centrato)
    End Sub

    Public Sub Inserisci_Tabella(ByVal dt As DataTable, ByVal larghColonneperc() As Single, ByVal titolo As String, ByVal azienda As String, Optional ByVal indiceColonneGrigie() As Integer = Nothing, Optional righePerFoglio As Integer = 23, Optional altezzaMediaRighe As Single = 20.5F, Optional data As String = "", Optional sottoTitolo As String = "", Optional ByVal bFontHeader As BaseFont = Nothing, Optional ByVal dimCarHeader As Integer = 8, Optional ByVal bFontDati As BaseFont = Nothing, Optional ByVal dimCarDati As Integer = 8)
        Dim nColonneVisibili As Integer = 0
        Dim i As Integer = 0
        For i = 0 To dt.Columns.Count - 1
            If larghColonneperc(i) = 0 Then
                Continue For
            End If
            nColonneVisibili += 1
        Next

        If bFontHeader Is Nothing Then
            bFontHeader = fontModelBold
        End If
        If bFontDati Is Nothing Then
            bFontDati = fontModel
        End If

        Dim fontHeader As New Font(bFontHeader, dimCarHeader)
        Dim fontDati As New Font(bFontDati, dimCarDati)

        Dim larghColonne(nColonneVisibili - 1) As Single
        'Dim larghColonneperc As Single() = calcola_larghezza_percentuale_colonne(datagrid, larghColonne, nColonneVisibili - 1)

        Dim pdfTabella As New PdfPTable(nColonneVisibili)

        Setta_Parametri_Tabella(pdfTabella, larghColonneperc, larghColonne)
        Dim altezzaMaxFoglio As Single = righePerFoglio * altezzaMediaRighe

        scrivi_header_tabella(dt, larghColonneperc, pdfTabella, fontHeader)
        For i = 0 To dt.Rows.Count - 1
            Scrivi_dati_tabella(dt, i, larghColonneperc, pdfTabella, fontDati, indiceColonneGrigie)
        Next

        Dim diffAlte As Single = 0
        Dim alteRiga As Single = 0
        Dim altezza As Single = 0
        Dim pdfHeader As PdfPRow
        Dim rangeScriviRiga As Integer = 0
        Dim nPagina As Integer = 1
        pdfHeader = pdfTabella.GetRow(0)

        i = 0
        For j As Integer = 0 To pdfTabella.Rows.Count - 1
            alteRiga = pdfTabella.GetRowHeight(i)
            altezza += alteRiga
            diffAlte = altezza - altezzaMaxFoglio
            If diffAlte > 0 Then
                documentoPDF.NewPage()
                Stampa_Num_Pagina(nPagina, False)
                nPagina += 1
                Scrivi_Intestazione_Tabella(titolo, azienda, data, sottoTitolo)
                pdfTabella.Rows.Insert(i, pdfHeader)
                altezza = alteRiga

                pdfTabella.WriteSelectedRows(rangeScriviRiga, i, 10, 500, contenuto)
                rangeScriviRiga = i
                j -= 1
            End If
            i += 1
        Next

        If diffAlte < 0 Then
            documentoPDF.NewPage()
            Scrivi_Intestazione_Tabella(titolo, azienda, data, sottoTitolo)
            pdfTabella.Rows.Insert(i, pdfHeader)
            pdfTabella.WriteSelectedRows(rangeScriviRiga, i, 10, 500, contenuto)
        End If

        If nPagina = 0 Then
            nPagina += 1
            Stampa_Num_Pagina(nPagina, True)
            documentoPDF.NewPage()
            Scrivi_Intestazione_Tabella(titolo, azienda, data, sottoTitolo)
            pdfTabella.WriteSelectedRows(rangeScriviRiga, i, 10, 500, contenuto)
        Else
            Stampa_Num_Pagina(nPagina, True)
        End If

    End Sub
    Private Sub Scrivi_dati_tabella(ByVal dt As DataTable, ByVal riga As Integer, ByVal largPerCol() As Single, ByRef pdfTabella As PdfPTable, ByVal fontDati As Font, Optional ByVal indiciColonneGrigie() As Integer = Nothing)
        Dim pdfCella As New PdfPCell
        Dim allineamentoOrizzontale As Integer
        Dim allineamentoVerticale As Integer
        Dim rigaVuota As Boolean = True

        For k As Integer = 1 To dt.Columns.Count - 1
            If dt.Rows(riga).Item(k).ToString <> String.Empty Then
                rigaVuota = False
                Exit For
            End If
        Next

        Dim testoCella As String

        For j As Integer = 0 To dt.Columns.Count - 1

            If largPerCol(j) = 0 Then
                Continue For
            End If

            testoCella = dt.Rows(riga).Item(j).ToString
            'traduci_allineamento_griglia(datagrid.Rows(riga).Cells(j), allineamentoOrizzontale, allineamentoVerticale)
            allineamentoOrizzontale = Element.ALIGN_LEFT
            allineamentoVerticale = Element.ALIGN_TOP
            pdfCella = New PdfPCell(New Phrase(testoCella, fontDati))
            pdfCella.HorizontalAlignment = allineamentoOrizzontale
            pdfCella.VerticalAlignment = allineamentoVerticale
            pdfCella.UseBorderPadding = True
            pdfCella.MinimumHeight = 22
            If rigaVuota = True Then
                pdfCella.BackgroundColor = New iTextSharp.text.Color(220, 220, 220)
            End If
            pdfTabella.AddCell(pdfCella)
        Next

    End Sub

    Private Sub Setta_Parametri_Tabella(ByRef pdfTabella As PdfPTable, ByVal larghColonnePerc As Single(), ByVal larghColonne As Single())

        If orientamento = OrientamenoCarta.OrizzontaleNonRuotato Then
            pdfTabella.TotalWidth = 821.0F
        ElseIf orientamento = OrientamenoCarta.Verticale Then
            pdfTabella.TotalWidth = 694.0F
        End If

        Dim largColonneVisibili(-1) As Single
        For i As Integer = 0 To larghColonnePerc.Length - 1
            If larghColonnePerc(i) <> 0 Then
                ReDim Preserve largColonneVisibili(largColonneVisibili.Length)
                largColonneVisibili(largColonneVisibili.Length - 1) = larghColonnePerc(i)
            End If
        Next

        pdfTabella.HorizontalAlignment = 1
        pdfTabella.SetWidths(largColonneVisibili)

        pdfTabella.DefaultCell.MinimumHeight = 24

    End Sub

    Private Sub scrivi_header_tabella(ByVal dt As DataTable, ByVal largPerCol() As Single, ByRef pdfTabella As PdfPTable, ByVal fontHeader As Font)
        Dim pdfCella As PdfPCell
        Dim allineamentoOrizzontale As Integer, allineamentoVerticale As Integer
        For i As Integer = 0 To dt.Columns.Count - 1
            With dt.Columns(i)
                If largPerCol(i) = 0 Then
                    Continue For
                End If
                pdfCella = New PdfPCell(New Phrase(.ColumnName.ToString, fontHeader))
                'traduci_allineamento_griglia(datagrid.Columns(i).HeaderText, allineamentoOrizzontale, allineamentoVerticale)
                allineamentoOrizzontale = Element.ALIGN_LEFT
                allineamentoVerticale = Element.ALIGN_TOP
                pdfCella.BackgroundColor = New Color(210, 210, 210)
                pdfCella.HorizontalAlignment = allineamentoOrizzontale
                pdfCella.VerticalAlignment = allineamentoVerticale
                pdfCella.UseBorderPadding = True
                pdfCella.MinimumHeight = 20
                pdfTabella.AddCell(pdfCella)

            End With
        Next

    End Sub

    'Private Function calcola_larghezza_percentuale_colonne(ByVal datagrid As System.Web.UI.WebControls.GridView, ByRef larghColonne As Single(), ByVal nColonneVisibili As Integer) As Single()
    '    Dim xDataGrid As Single
    '    Dim percLargColonne(nColonneVisibili) As Single
    '    Dim indiceColonna As Integer = 0
    '    For i As Integer = 0 To datagrid.Columns.Count - 1
    '        With datagrid.Columns(i)
    '            If .Visible = False Then
    '                Continue For
    '            End If
    '            larghColonne(indiceColonna) = . * 0.829999983F
    '            xDataGrid = xDataGrid + .Width
    '            indiceColonna += 1
    '        End With
    '    Next


    '    indiceColonna = 0
    '    For i As Integer = 0 To datagrid.ColumnCount - 1
    '        With datagrid.Columns(i)
    '            If .Visible = False Then
    '                Continue For
    '            End If
    '            percLargColonne(indiceColonna) = ((.Width / xDataGrid) * 100.0F)
    '            indiceColonna += 1
    '        End With
    '    Next


    '    Return percLargColonne
    'End Function

    

    Private Function Data_Abbr(ByVal data_lunga$) As String
        Dim ret As String
        If String.IsNullOrEmpty(data_lunga) = False Then
            If data_lunga.Length >= 10 Then ret = data_lunga.Substring(0, 6) & data_lunga.Substring(8, 2) Else ret = data_lunga
        Else
            ret = data_lunga
        End If
        Return ret
    End Function

    'Private Sub traduci_allineamento_griglia(ByVal cella As DataGridViewCell, ByRef allineamentoOrrizontale As Integer, ByRef allineamentoVerticale As Integer)
    '    With cella
    '        Select Case .InheritedStyle.Alignment
    '            Case DataGridViewContentAlignment.BottomCenter
    '                allineamentoOrrizontale = Element.ALIGN_CENTER
    '                allineamentoVerticale = Element.ALIGN_BOTTOM
    '            Case DataGridViewContentAlignment.BottomLeft
    '                allineamentoOrrizontale = Element.ALIGN_LEFT
    '                allineamentoVerticale = Element.ALIGN_BOTTOM
    '            Case DataGridViewContentAlignment.BottomRight
    '                allineamentoOrrizontale = Element.ALIGN_RIGHT
    '                allineamentoVerticale = Element.ALIGN_BOTTOM
    '            Case DataGridViewContentAlignment.MiddleCenter Or DataGridViewContentAlignment.NotSet
    '                allineamentoOrrizontale = Element.ALIGN_CENTER
    '                allineamentoVerticale = Element.ALIGN_CENTER
    '            Case DataGridViewContentAlignment.MiddleLeft
    '                allineamentoOrrizontale = Element.ALIGN_LEFT
    '                allineamentoVerticale = Element.ALIGN_CENTER
    '            Case DataGridViewContentAlignment.MiddleRight
    '                allineamentoOrrizontale = Element.ALIGN_RIGHT
    '                allineamentoVerticale = Element.ALIGN_CENTER
    '            Case DataGridViewContentAlignment.TopCenter
    '                allineamentoOrrizontale = Element.ALIGN_CENTER
    '                allineamentoVerticale = Element.ALIGN_TOP
    '            Case DataGridViewContentAlignment.TopLeft
    '                allineamentoOrrizontale = Element.ALIGN_LEFT
    '                allineamentoVerticale = Element.ALIGN_TOP
    '            Case DataGridViewContentAlignment.TopRight
    '                allineamentoOrrizontale = Element.ALIGN_RIGHT
    '                allineamentoVerticale = Element.ALIGN_TOP
    '            Case Else
    '                allineamentoOrrizontale = Element.ALIGN_LEFT
    '                allineamentoVerticale = Element.ALIGN_CENTER
    '        End Select



    '    End With
    'End Sub
#End Region

    Public Sub New(ByRef myResponse As HttpResponse, Optional ByVal coordinate_in_pollici1_pixel2_mm3 As Integer = 1)
        coordinate_pollici_pixel = coordinate_in_pollici1_pixel2_mm3
        _response = myResponse
    End Sub

    Public Sub New(Optional ByVal coordinate_in_pollici1_pixel2_mm3 As Integer = 1)
        coordinate_pollici_pixel = coordinate_in_pollici1_pixel2_mm3
        _response = Nothing
    End Sub

    Public Function Aggiungi_Template_a_Pdf_Esistente(ByVal oldpercfile$, ByVal newpercfile$, ByVal mioTemplate$) As Boolean
        Try
            Dim reader As New PdfReader(oldpercfile)
            Dim size As New Rectangle(reader.GetPageSizeWithRotation(1))
            Dim document As New Document(size)

            Dim fs As New FileStream(newpercfile, FileMode.Create, FileAccess.Write)
            Dim writer As PdfWriter = PdfWriter.GetInstance(document, fs)
            document.Open()

            Dim cb As PdfContentByte = writer.DirectContentUnder
            Dim i As Integer
            Dim page As PdfImportedPage
            For i = 1 To reader.NumberOfPages
                page = writer.GetImportedPage(reader, i)
                document.NewPage()
                cb.AddTemplate(page, 0, 0)
                Aggiungi_Template_Esistente(document, mioTemplate, cb, writer)
            Next

            Try
                writer.Flush()
                document.Close()
            Catch
                writer = Nothing
                document = Nothing
            End Try
            Return True
        Catch e As Exception
            Dim x As Integer
            x = 1
            Return False
        End Try
    End Function

    Private Sub Aggiungi_Template_Esistente(ByRef doc As Document, ByVal mioTemplate$, ByRef cb As PdfContentByte, ByRef wr As PdfWriter)
        Dim modello As PdfReader = Nothing
        Try

            modello = New PdfReader(mioTemplate)
            Dim background As PdfTemplate = wr.GetImportedPage(modello, 1)

            Dim pageRotation As Integer = modello.GetPageRotation(1)
            Dim pageWidth As Single = modello.GetPageSizeWithRotation(1).Width
            Dim pageHeight As Single = modello.GetPageSizeWithRotation(1).Height
            'Select Case pageRotation
            '    Case 0
            '        cb.AddTemplate(background, 1.0F, 0, 0, 1.0F, 0, 0)
            '    Case 90
            '        cb.AddTemplate(background, 0, -1.0F, 1.0F, 0, 0, pageHeight)
            '    Case 180
            '        cb.AddTemplate(background, -1.0F, 0, 0, -1.0F, pageWidth, pageHeight)
            '    Case 270
            '        cb.AddTemplate(background, 0, 1.0F, -1.0F, 0, pageWidth, 0)
            'End Select
            Dim widthFactor As Single = doc.PageSize.Width / background.Width
            Dim heightFactor As Single = doc.PageSize.Height / background.Height
            Dim factor As Single = Math.Min(widthFactor, heightFactor)
            factor += 0.02D
            Dim offsetX = (doc.PageSize.Width - (background.Width * factor)) / 2
            Dim offsetY = (doc.PageSize.Height - (background.Height * factor)) / 2
            cb.AddTemplate(background, factor, 0, 0, factor, offsetX, offsetY - 10)

        Catch
        End Try
        Try
            If modello Is Nothing Then modello.Close()
        Catch
        End Try
    End Sub

    Public Function GeneraBarcode128(ByVal ValoreCodeBare As String, ByVal altezza As Single) As System.Drawing.Image
        Try
            Dim Immagine As System.Drawing.Image
            Dim Estensione As String = Nothing
            Dim barcode As New iTextSharp.text.pdf.Barcode128
            barcode.BarHeight = altezza
            barcode.ChecksumText = True
            barcode.GenerateChecksum = True
            barcode.Code = ValoreCodeBare
            Immagine = barcode.CreateDrawingImage(System.Drawing.Color.Black, System.Drawing.Color.White)
            Return Immagine

        Catch
            Return Nothing
        End Try
    End Function

    Public Sub ApriPDF(ByVal percorso As String)
        Dim response As HttpResponse = HttpContext.Current.Response
        Try
            Dim ret As String = Cls_Base64.ConvertiFileToBase64(percorso)

            If Not Cls_GF.Vuoto(ret) Then

                Dim bytes() As Byte

                If Not Cls_GF.Vuoto(ret) Then
                    bytes = Convert.FromBase64String(ret)
                    Response.Clear()
                    Response.ContentType = "application/pdf"
                    Response.BinaryWrite(bytes)
                    Response.Flush()
                Else
                    Response.Write(ret)
                    Response.End()
                End If

            Else
                Exit Sub
            End If

        Catch
        End Try
    End Sub

    Public Sub StampaPDF(ByVal percorso As String, ByVal nome_stampante As String, ByVal ncopie As Integer)
        If My.Computer.FileSystem.FileExists(percorso) = False Then Exit Sub
        'Dim data64 As String = Cls_Base64.ConvertiFileToBase64(percorso)
        Dim myDB As New ClsDatabase("master", True)
        Dim qs As String
        qs = "INSERT INTO Webs.dbo._DocPrint (stampante,percorso,numero_copie,data_richiesta,esito,data64) "
        qs &= " VALUES ("
        qs &= "'" & ClsScriviCampi.Scrivi_Text(nome_stampante) & "',"
        qs &= "'" & ClsScriviCampi.Scrivi_Text(percorso) & "',"
        qs &= ncopie.ToString & ","
        qs &= "GETDATE(),"
        qs &= "'-',"
        qs &= "'-'"
        qs &= ")"
        myDB.Scrivi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()
    End Sub

    Public Function MergeFiles(ByVal destinationFile As String, ByVal sourceFiles As List(Of String)) As Boolean
        Dim pageOffset As Integer = 0
        Dim master As ArrayList = New ArrayList()
        Dim FileNum As Integer = 0
        Dim outputPDFDocument As Document
        Dim pdfWriter As PdfCopy
        Dim blResult As Boolean = False

        Try

            While (FileNum < sourceFiles.Count)

                ' we create a reader for a certain document
                Dim reader As PdfReader = New PdfReader(sourceFiles(FileNum))
                'reader.ConsolidateNamedDestinations()
                'we retrieve the total number of pages
                Dim numPagesCurrentPDF As Integer = reader.NumberOfPages
                Try
                    'Dim bookmarks As ArrayList = CType(SimpleBookmark.GetBookmark(reader), ArrayList)

                    'If (bookmarks IsNot Nothing) Then
                    '    If (pageOffset <> 0) Then SimpleBookmark.ShiftPageNumbers(CType(bookmarks, Global.System.Collections.Generic.IList(Of Global.System.Collections.Generic.Dictionary(Of String, Object))), pageOffset, Nothing)
                    '    master.AddRange(bookmarks)
                    'End If
                    'pageOffset += numPagesCurrentPDF
                    If (FileNum = 0) Then
                        ' step 1: creation of a document-object
                        outputPDFDocument = New Document(reader.GetPageSizeWithRotation(1))
                        ' step 2: we create a writer that listens to the document
                        pdfWriter = New PdfCopy(outputPDFDocument, New FileStream(destinationFile, FileMode.Create))
                        ' step 3: we open the document
                        outputPDFDocument.Open()
                    End If
                    ' step 4: we add content


                    Dim i As Integer = 0
                    While (i < numPagesCurrentPDF)

                        i += 1
                        If (pdfWriter IsNot Nothing) Then
                            Dim page As PdfImportedPage = pdfWriter.GetImportedPage(reader, i)
                            pdfWriter.AddPage(page)
                        End If
                    End While
                    'Dim formContent As PRAcroForm = reader.AcroForm
                    'If (formContent IsNot Nothing And pdfWriter IsNot Nothing) Then pdfWriter.CopyAcroForm(reader)

                    pdfWriter.FreeReader(reader)
                Catch
                End Try
                FileNum += 1

                reader.Close()

                reader = Nothing

                'If (master.Count > 0 And pdfWriter IsNot Nothing) Then pdfWriter.Outlines = CType(master, Global.System.Collections.Generic.IList(Of Global.System.Collections.Generic.Dictionary(Of String, Object)))

            End While
            ' step 5: we close the document
            If (outputPDFDocument IsNot Nothing) Then
                outputPDFDocument.Close()
                blResult = True
            End If
        Catch ex As Exception
            blResult = False
        End Try
        Return blResult
    End Function
End Class
