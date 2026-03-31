Public Class Cls_Calcoli_Importi
    Public Shared Function Calcola_Importo_Ritenuta(ByVal imponibile As Double, ByVal perc As Double, ByVal su_quanto As Double) As Double
        Dim ret As Double
        Try
            ret = Cls_GF.Arr_E((imponibile / 100 * su_quanto) / 100 * perc, 2)
        Catch
            ret = 0
        End Try
        Return ret
    End Function

    Public Shared Function Calcola_Percentuale_Effettiva_Ritenuta(ByVal perc As Double, ByVal su_quanto As Double) As Double
        Dim ret As Double
        ret = Math.Round(perc * su_quanto / 100, 2)
        Return ret
    End Function

    Public Shared Function StringToDouble(ByVal dato As String) As Double
        If String.IsNullOrEmpty(dato) Then
            Return 0
        Else
            Return Double.Parse(dato)
        End If
    End Function

    Public Shared Function Converti_Formula_Sconto(ByVal strformula As String) As Double
        Dim ris#
        ris = 0
        If strformula Is Nothing = True Then strformula = ""
        If strformula = "" Or strformula = "-" Then
            Return ris
            Exit Function
        End If

        '   ris = CType(strformula, Double)

        Dim i As Integer
        Dim strris As String
        Try
            strris = ""
            For i = 0 To strformula.Length - 1
                Select Case strformula.Substring(i, 1)
                    Case "+"
                        ris = ris + ((100 - ris) * StringToDouble(strris) / 100)
                        strris = ""
                    Case "-"
                        ris = ris + ((100 - ris) * StringToDouble(strris) / 100)
                        strris = "-"
                    Case Else
                        strris = strris + strformula.Substring(i, 1)
                End Select
            Next i
            If strris <> "" Then ris = ris + ((100 - ris) * StringToDouble(strris) / 100)
            Return ris
        Catch
            ris = 0
        End Try
        Return ris
    End Function

    Public Shared Function arr(ByVal ingresso#, ByVal ndecimali%, ByVal Divisa$) As Double
        If Divisa <> Cls_Contabilita.DIVISA_LIRE And Divisa.ToLower <> "lire" Then
            If ndecimali = 0 Then ndecimali = 2
            arr = Arr_E(ingresso, ndecimali)
        Else
            arr = Arr_L(ingresso, ndecimali)
        End If
    End Function

    Public Shared Function Arr_L(ByVal ingresso#, ByVal ndecimali%) As Double
        Dim uscita#, moltiplicatore#, prova1#
        Dim segno%

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = (10 ^ ndecimali)
        prova1 = (ingresso * moltiplicatore) + 0.49
        uscita = Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Arr_L = uscita
    End Function

    Public Shared Function Arr_E(ByVal ingresso#, ByVal ndecimali%) As Double

        'Return Math.Round(ingresso, ndecimali, MidpointRounding.AwayFromZero)

        '============================================================
        Dim moltiplicatore As Decimal
        Dim prova1 As Decimal
        Dim uscita As Decimal
        Dim segno%

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        moltiplicatore = Cls_GF.CDeci(10 ^ ndecimali)
        prova1 = (Cls_GF.CDeci(ingresso) * Cls_GF.CDeci(moltiplicatore)) + 0.5D
        uscita = Fix(prova1) / moltiplicatore
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Arr_E = uscita
    End Function

    Public Shared Function Arr_E_zero_decimali(ByVal ingresso#) As Double
        Dim uscita#, prova1#
        Dim segno%

        If ingresso < 0 Then ingresso = -ingresso : segno = 1 Else segno = 0
        '-------
        prova1 = ingresso + 0.5
        uscita = Fix(prova1)
        ' ripristina il segno
        If segno = 1 Then uscita = -uscita
        Arr_E_zero_decimali = uscita
    End Function

    Public Shared Function Calcola_Imponibile(ByVal quantita#, ByVal unitario#, ByVal scontostr$, ByVal Divisa$, Optional ByVal arrotonda_sconto_prima_di_calcolare_imponibile As Boolean = False) As Double
        Dim imponibile#, sconto#

        sconto = Converti_Formula_Sconto(scontostr)
        If arrotonda_sconto_prima_di_calcolare_imponibile = True Then
            Dim valsconto As Double
            valsconto = quantita * unitario * sconto / 100
            valsconto = arr(valsconto, 0, Divisa)

            imponibile = (quantita * unitario) - valsconto
        Else
            imponibile = quantita * unitario * (100 - sconto) / 100
        End If

        Calcola_Imponibile = arr(imponibile, 0, Divisa)
    End Function

    Public Shared Function Calcola_Netto(ByVal lordo#, ByVal scontostr$, ByVal Divisa$, Optional ByVal ndecimali% = 0) As Double
        Dim netto#, sconto#

        sconto = Converti_Formula_Sconto(scontostr)
        netto = lordo * (100 - sconto) / 100
        Calcola_Netto = arr(netto, ndecimali, Divisa)
    End Function



    Public Shared Function Calcola_Lordo(ByVal quantita#, ByVal unitario#, ByVal scontostr$, ByVal Divisa$) As Double
        Dim imponibile#, sconto#

        sconto = Converti_Formula_Sconto(scontostr)
        imponibile = quantita * unitario / (100 - sconto) * 100
        Return arr(imponibile, 0, Divisa)
    End Function

    Public Shared Function Scorpora_Imponibile(ByVal quantita#, ByVal imponibile#, ByVal scontostr$, ByVal Divisa$) As Double
        Dim unitario#, sconto#

        sconto = Converti_Formula_Sconto(scontostr)
        ' imponibile = quantita * unitario * (100 - sconto) / 100

        unitario = imponibile / quantita

        Scorpora_Imponibile = arr(unitario * (100 - sconto) / 100, 0, Divisa)
    End Function

    Public Shared Function Calcola_Unitario(ByVal quantita#, ByVal imponibile#, ByVal scontostr$, ByVal Divisa$) As Double
        Dim unitario#, sconto#

        sconto = Converti_Formula_Sconto(scontostr)
        If quantita > 0 Then unitario = (imponibile * 100 / (100 - sconto)) / quantita Else unitario = imponibile * 100 / (100 - sconto)
        Calcola_Unitario = arr(unitario, 0, Divisa)
    End Function

    Public Shared Function Calcola_Sconto(ByVal unitario#, ByVal scontostr$) As Double
        Dim imponibile As Double, sconto As Double

        sconto = Converti_Formula_Sconto(scontostr)
        imponibile = unitario * (100 - sconto) / 100

        Calcola_Sconto = imponibile
    End Function

    Public Shared Function Scorpora_Iva(ByVal totale_ivato As Double, ByVal aliquota As Double) As Double
        Dim ret As Double
        Dim iva As Double
        iva = Cls_GF.Arr_E(totale_ivato / (100 + aliquota) * aliquota, 2)
        ret = Cls_GF.Arr_E(totale_ivato - iva, 2)
        Return ret
    End Function

    Public Shared Function Scorpora_Iva_Margine(ByVal totale_ivato As Double, ByVal aliquota As Double) As Double
        Dim ret As Double
        Dim iva As Double
        Dim importo As Double
        importo = Cls_GF.Arr_E(totale_ivato / 2, 2)
        iva = Cls_GF.Arr_E(importo / (100 + aliquota) * aliquota, 2)
        ret = Cls_GF.Arr_E(totale_ivato - iva, 2)
        Return ret
    End Function

    Public Shared Function Scorpora_e_Ritorna_Iva(ByVal totale_ivato As Double, ByVal aliquota As Double) As Double
        Dim ret As Double
        Dim iva As Double
        iva = Cls_GF.Arr_E(totale_ivato / (100 + aliquota) * aliquota, 2)
        Return iva
    End Function

    Public Shared Function Importo_Sconto(ByVal unitario#, ByVal scontostr$) As Double
        Dim importo As Double, sconto As Double

        sconto = Converti_Formula_Sconto(scontostr)
        importo = unitario * sconto / (100 - sconto)

        Return importo
    End Function
End Class
