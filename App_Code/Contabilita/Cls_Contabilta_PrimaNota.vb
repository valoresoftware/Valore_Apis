Imports System.Data

Imports System.Web.Configuration

Public Class Cls_Contabilta_PrimaNota
    Public Function MastrinoSinteticoCliFor(ByVal azienda$, ByVal clifor$, ByVal tipoclifor&, ByVal da_data$, ByVal a_data$) As DataTable
        Dim dt As DataTable
        Dim dtx As DataTable

        Dim qs As String
        Dim myDB As New ClsDatabase(False)
        Dim esercizio As Integer
        esercizio = Date.Parse(da_data).Year

        Dim dta_inizio As String
        dta_inizio = Cls_GF.Data_Stringa(Cls_GF.Crea_Data(1, 1, esercizio))
        Dim dta_prec As String

        qs = "Select r.CliFor AS Codice, cf.RagSoc AS RagSociale, ROUND(SUM(Case When r.tipopnota=" & Cls_Contabilita.TIPO_PNOTA_APER.ToString & " And r.dareavere = 4980736 "
        qs &= " Then r.importo Else 0 End), 2) "
        qs &= " +ROUND(SUM(CASE WHEN r.tipopnota=" & Cls_Contabilita.TIPO_PNOTA_APER.ToString & " And r.dareavere = 4980737  THEN -r.importo ELSE 0 END), 2) AS [Saldo Iniz], "
        qs &= " ROUND(SUM(CASE WHEN r.tipopnota<>" & Cls_Contabilita.TIPO_PNOTA_APER.ToString & " And r.dareavere = 4980736 THEN r.importo ELSE 0 END), 2) As [Dare Periodo], "
        qs &= " ROUND(SUM(CASE WHEN r.tipopnota<>" & Cls_Contabilita.TIPO_PNOTA_APER.ToString & " And r.dareavere = 4980737 THEN r.importo ELSE 0 END), 2) As [Avere Periodo] "
        qs &= " From [" & azienda & "].dbo.PNotaR AS r INNER Join"
        qs &= " [" & azienda & "].dbo.PNota AS t ON t.IdPNota = r.IdPNota LEFT OUTER Join"
        qs &= " [" & azienda & "].dbo.CFAnagra AS cf ON r.CliFor = cf.CliFor And r.TipoCliFor = cf.TipoCliFor "
        qs &= " Where r.tipoclifor = " & tipoclifor.ToString & " And r.TipoPNota <> " & Cls_Contabilita.TIPO_PNOTA_CHIU.ToString
        If Not Cls_GF.Vuoto(clifor) Then
            qs &= " And r.clifor='" & ClsScriviCampi.Scrivi_Text(clifor) & "' "
        Else
            qs &= " AND r.clifor NOT IN ('','-') "
        End If
        qs &= " and r.dtareg between " & Cls_GF.Scrivi_Data_Query(myDB, da_data) & " AND " & Cls_GF.Scrivi_Data_Query(myDB, a_data)
        qs &= " Group BY r.CliFor, cf.RagSoc "
        qs &= " order by r.clifor  "

        dt = myDB.Leggi_Query(qs)

        dtx = dt.Copy

        'qs = "Select r.CliFor, r.TipoCliFor, cf.RagSoc, t.TipoPNota, ROUND(SUM(Case When r.dareavere = 4980736 Then r.importo Else 0 End), 2) As dare, "
        'qs &= " ROUND(SUM(Case When r.dareavere = 4980737 Then r.importo Else 0 End), 2) As avere "
        'qs &= " FROM [" & azienda & "].dbo.PNotaR As r INNER JOIN "
        'qs &= " [" & azienda & "].dbo.PNota As t On t.IdPNota = r.IdPNota LEFT OUTER JOIN "
        'qs &= " [" & azienda & "].dbo.CFAnagra As cf On r.CliFor = cf.CliFor And r.TipoCliFor = cf.TipoCliFor "


        'qs &= " WHERE r.tipoclifor=" & tipoclifor.ToString & " And r.TipoPNota<>" & Cls_Contabilita.TIPO_PNOTA_CHIU.ToString
        'If Not Cls_GF.Vuoto(clifor) Then
        '    qs &= " And r.clifor='" & ClsScriviCampi.Scrivi_Text(clifor) & "' "
        'Else
        '    qs &= " AND r.clifor NOT IN ('','-') "
        'End If
        'qs &= " and r.dtareg between " & Cls_GF.Scrivi_Data_Query(myDB, da_data) & " AND " & Cls_GF.Scrivi_Data_Query(myDB, a_data)

        'qs &= " GROUP BY t.TipoPNota, r.CliFor, r.TipoCliFor, cf.RagSoc "
        'qs &= " order by r.clifor,t.tipopnota desc  "
        'dt = myDB.Leggi_Query(qs)

        Dim drs() As DataRow

        'For Each dr As DataRow In dt.Rows
        '    tipo = ClsLeggiCampi.Leggi_Long(dr.Item("TipoPnota"))
        '    impoDare = ClsLeggiCampi.Leggi_Decimal(dr.Item("Dare"))
        '    impoAver = ClsLeggiCampi.Leggi_Decimal(dr.Item("Avere"))
        '    drs = dtx.Select("codice='" & dr.Item("clifor").ToString & "'")
        '    If drs.Count > 0 Then
        '        With drs(0)
        '            Select Case tipo
        '                Case Cls_Contabilita.TIPO_PNOTA_APER
        '                    .Item("Dare Saldo Iniz") = ClsLeggiCampi.Leggi_Decimal(.Item("Dare Saldo Iniz")) + impoDare
        '                    .Item("Avere Saldo Iniz") = ClsLeggiCampi.Leggi_Decimal(.Item("Avere Saldo Iniz")) + impoAver
        '                Case Else
        '                    .Item("Dare Periodo") = ClsLeggiCampi.Leggi_Decimal(.Item("Dare Periodo")) + impoDare
        '                    .Item("Avere Periodo") = ClsLeggiCampi.Leggi_Decimal(.Item("Avere Periodo")) + impoAver
        '            End Select
        '        End With
        '    Else
        '        With dtx.Rows.Add
        '            .Item("Codice") = dr.Item("clifor")
        '            .Item("RagSociale") = dr.Item("ragsoc")
        '            Select Case tipo
        '                Case Cls_Contabilita.TIPO_PNOTA_APER
        '                    .Item("Dare Saldo Iniz") = impoDare
        '                    .Item("Avere Saldo Iniz") = impoAver
        '                Case Else
        '                    .Item("Dare Periodo") = impoDare
        '                    .Item("Avere Periodo") = impoAver
        '            End Select
        '        End With
        '    End If
        'Next
        'ricava saldo apertura periodo iniziale

        If Cls_GF.Confronto_Date(dta_inizio, da_data) <> 0 Then
            dta_prec = Cls_GF.Data_Stringa(Date.Parse(da_data).AddDays(-1))

            qs = " SELECT r.CliFor, cf.RagSoc, ROUND(SUM(CASE WHEN r.dareavere = 4980736  THEN r.importo ELSE -r.importo END), 2) AS Saldo "
            qs &= " From [" & azienda & "].dbo.PNotaR AS r INNER Join"
            qs &= " [" & azienda & "].dbo.PNota AS t ON t.IdPNota = r.IdPNota LEFT OUTER Join"
            qs &= " [" & azienda & "].dbo.CFAnagra AS cf ON r.CliFor = cf.CliFor And r.TipoCliFor = cf.TipoCliFor "
            qs &= " Where r.tipoclifor = " & tipoclifor.ToString & " And r.TipoPNota <> " & Cls_Contabilita.TIPO_PNOTA_CHIU.ToString
            If Not Cls_GF.Vuoto(clifor) Then
                qs &= " And r.clifor='" & ClsScriviCampi.Scrivi_Text(clifor) & "' "
            Else
                qs &= " AND r.clifor NOT IN ('','-') "
            End If
            qs &= " and r.dtareg between " & Cls_GF.Scrivi_Data_Query(myDB, dta_inizio) & " AND " & Cls_GF.Scrivi_Data_Query(myDB, dta_prec)

            qs &= " GROUP BY r.CliFor, cf.RagSoc "
            qs &= " having ROUND(SUM(CASE WHEN r.dareavere = 4980736  THEN r.importo ELSE -r.importo END), 2)<>0 "
            qs &= " order by r.clifor "
            dt = myDB.Leggi_Query(qs)

            For Each dr As DataRow In dt.Rows
                clifor = dr.Item("clifor")

                drs = dtx.Select("codice='" & clifor & "'")
                If drs.Count > 0 Then
                    With drs(0)
                        .Item("Saldo Iniz") = dr.Item("Saldo")

                    End With
                Else
                    With dtx.Rows.Add
                        .Item("Codice") = dr.Item("clifor")
                        .Item("RagSociale") = dr.Item("ragsoc")
                        .Item("Saldo Iniz") = dr.Item("Saldo")
                        .Item("Dare Periodo") = 0
                        .Item("Avere Periodo") = 0
                    End With
                End If
            Next

        End If

        myDB.Finalizza_e_Chiudi_Connessione()

        dtx.Columns.Add("Saldo Finale", Type.GetType("System.Double"))

        'calcola saldo finale
        For Each dr As DataRow In dtx.Rows

            dr.Item("Saldo Finale") = ClsLeggiCampi.Leggi_Decimal(dr.Item("Saldo Iniz")) + ClsLeggiCampi.Leggi_Decimal(dr.Item("Dare Periodo")) - ClsLeggiCampi.Leggi_Decimal(dr.Item("Avere Periodo"))
        Next

        'pulisci da voci tutte a zero
        Try
            dtx = dtx.Select("[Saldo Iniz]<>0 OR [Dare Periodo]<>0 OR [Avere Periodo]<>0", "Codice").CopyToDataTable
        Catch
        End Try

        Return dtx
    End Function
End Class
