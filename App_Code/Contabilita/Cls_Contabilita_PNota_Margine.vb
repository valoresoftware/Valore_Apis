Imports System.Data

Public Class Cls_Contabilita_PNota_Margine
    Private NomeTabella As String = ClsDatabase.PNMARGINE 'inserire il nome o la costante della tabella del DB	

    Public Const vTipoOperazioneAcquisto% = 1
    Public Const vTipoOperazioneVendita% = 2
    Public Const dTipoOperazioneAcquisto$ = "Acquisto"
    Public Const dTipoOperazioneVendita$ = "Vendita"

    Public Structure Struttura
        Dim IdPNota As Long
        Dim Codice As String
        Dim Descrizione As String
        Dim TipoRegime As Integer
        Dim Aliquota As Double
        Dim Imponibilita As Double
        Dim TipoOperazione As Integer
        Dim Importo As Double
    End Structure

    Public Structure Acquisto
        Dim IdPNota As Long
        Dim DtaDoc As String
        Dim NumDoc As String
        Dim Importo As Decimal
        Dim Aliquota As Double
    End Structure

    Public Structure Vendita
        Dim IdPNota As Long
        Dim DtaDoc As String
        Dim NumDoc As String
        Dim Importo As Decimal
        Dim Aliquota As Double
        Dim Imponibilita As Double
    End Structure

    Public Structure ElencoOperazioni
        Dim Codice As String
        Dim Descrizione As String
        Dim TipoRegime As Integer
        Dim Acquisti As List(Of Acquisto)
        Dim Vendite As List(Of Vendita)
        Dim TotAcq As Decimal
        Dim TotVen As Decimal
        Dim ImponibileMargine As Decimal
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)
End Class
