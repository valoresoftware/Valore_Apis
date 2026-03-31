
Imports System.Data

Public Class Cls_Cespiti_Funzioni
    Public Shared Function Ritorna_Descri_Tipo_Cespite(ByVal valore&) As String
        Select Case valore
            Case Cls_Contabilita.CESPITE_IMMATERIALE_V : Return Cls_Contabilita.CESPITE_IMMATERIALE
            Case Cls_Contabilita.CESPITE_MATERIALE_V : Return Cls_Contabilita.CESPITE_MATERIALE
            Case Else : Return Cls_Contabilita.CESPITE_MATERIALE
        End Select
    End Function

    Public Shared Function Ritorna_Valore_Tipo_Cespite(ByVal descri$) As Long
        Select Case descri
            Case Cls_Contabilita.CESPITE_IMMATERIALE : Return Cls_Contabilita.CESPITE_IMMATERIALE_V
            Case Cls_Contabilita.CESPITE_MATERIALE : Return Cls_Contabilita.CESPITE_MATERIALE_V
            Case Else : Return Cls_Contabilita.CESPITE_MATERIALE_V
        End Select
    End Function

    Public Shared Function Ritorna_Descri_Tipo_Acquisto(ByVal valore&) As String
        Select Case valore
            Case Cls_Contabilita.TIPO_ACQUISTO_NUOVO_V : Return Cls_Contabilita.TIPO_ACQUISTO_NUOVO
            Case Cls_Contabilita.TIPO_ACQUISTO_USATO_V : Return Cls_Contabilita.TIPO_ACQUISTO_USATO
            Case Cls_Contabilita.TIPO_ACQUISTO_NOLEGGIO_V : Return Cls_Contabilita.TIPO_ACQUISTO_NOLEGGIO
            Case Cls_Contabilita.TIPO_ACQUISTO_LEASING_V : Return Cls_Contabilita.TIPO_ACQUISTO_LEASING
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Ritorna_Valore_Tipo_Acquisto(ByVal descri$) As Long
        Select Case descri
            Case Cls_Contabilita.TIPO_ACQUISTO_NUOVO : Return Cls_Contabilita.TIPO_ACQUISTO_NUOVO_V
            Case Cls_Contabilita.TIPO_ACQUISTO_USATO : Return Cls_Contabilita.TIPO_ACQUISTO_USATO_V
            Case Cls_Contabilita.TIPO_ACQUISTO_NOLEGGIO : Return Cls_Contabilita.TIPO_ACQUISTO_NOLEGGIO_V
            Case Cls_Contabilita.TIPO_ACQUISTO_LEASING : Return Cls_Contabilita.TIPO_ACQUISTO_LEASING_V
            Case Else : Return 0
        End Select
    End Function

    Public Shared Function Ritorna_Descri_Tipo_Dismissione(ByVal valore&) As String
        Select Case valore
            Case Cls_Contabilita.TIPO_DISMISSIONE_VENDITA_V : Return Cls_Contabilita.TIPO_DISMISSIONE_VENDITA
            Case Cls_Contabilita.TIPO_DISMISSIONE_ELIMINA_V : Return Cls_Contabilita.TIPO_DISMISSIONE_ELIMINA
            Case Cls_Contabilita.TIPO_DISMISSIONE_FINENOLEGGIO_V : Return Cls_Contabilita.TIPO_DISMISSIONE_FINENOLEGGIO
            Case Else : Return String.Empty
        End Select
    End Function

    Public Shared Function Ritorna_Valore_Tipo_Dismissione(ByVal descri$) As Long
        Select Case descri
            Case Cls_Contabilita.TIPO_DISMISSIONE_VENDITA : Return Cls_Contabilita.TIPO_DISMISSIONE_VENDITA_V
            Case Cls_Contabilita.TIPO_DISMISSIONE_ELIMINA : Return Cls_Contabilita.TIPO_DISMISSIONE_ELIMINA_V
            Case Cls_Contabilita.TIPO_DISMISSIONE_FINENOLEGGIO : Return Cls_Contabilita.TIPO_DISMISSIONE_FINENOLEGGIO_V
            Case Else : Return 0
        End Select
    End Function

    Private Function Ricava_Importo_Incremementi_all_Esercizio_non_esclusi_da_Ammortamento(ByRef dtincrementi As DataTable, ByVal cespite$, ByVal tipo&, ByVal esercizio As Integer) As Decimal
        Dim drs() As DataRow
        Dim ret As Decimal = 0
        Try
            ret = CType(dtincrementi.Compute("SUM(importo)", "cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND tipo=" & tipo.ToString & " AND escludi_da_ammo=0"), Decimal)
        Catch
        End Try
        Return ret
    End Function

    Public Function Ritorna_Residuo_da_Ammortizzare_all_Esercizio(ByVal cespite$, ByVal tipo As Long, ByVal esercizio As Integer, Optional ByRef myDB As ClsDatabase = Nothing) As Double
        Dim costo, ret, fondo, incre As Double
        Dim chiudi As Boolean
        Dim qs As String
        Dim dt As DataTable
        If myDB Is Nothing Then
            myDB = New ClsDatabase(False, True)
            chiudi = True
        Else
            chiudi = False
        End If
        ret = 0 : costo = 0 : fondo = 0 : incre = 0
        qs = "SELECT CostoAcq FROM " & ClsDatabase.CESPITI_T & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            costo = ClsLeggiCampi.Leggi_Ddouble(dt.Rows(0).Item("CostoAcq"))
        End If

        incre = Cls_Cespiti_Incrementi.Torna_Importo_Incrementi_all_Esercizio(myDB, cespite, tipo, esercizio)

        ret = costo + incre
        qs = "SELECT * FROM " & ClsDatabase.CESFISC & " WHERE Cespite='" & ClsScriviCampi.Scrivi_Text(cespite) & "' AND Tipo=" & tipo.ToString & " AND Esercizio<=" & esercizio.ToString
        qs &= " ORDER BY esercizio DESC "
        dt = myDB.Leggi_Query(qs)
        If chiudi = True Then myDB.Finalizza_e_Chiudi_Connessione()
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret -= ClsLeggiCampi.Leggi_Decimal(.Item("FondoIn"))
                ret -= (ClsLeggiCampi.Leggi_Decimal(.Item("Quota")) + ClsLeggiCampi.Leggi_Decimal(.Item("QuotaAnt")))
                ret += ClsLeggiCampi.Leggi_Decimal(.Item("Deduzioni"))
            End With
        End If

        ret = Math.Round(ret, 2, MidpointRounding.AwayFromZero)

        Return ret

    End Function
End Class
