
Imports System.Data
Public Class Cls_Articoli_Unita_di_Misura
    Private NomeTabella As String = ClsDatabase.ARTUNMIS 'inserire il nome o la costante della tabella del DB

    Public Structure Struttura
        Dim Articolo As String
        Dim UMDerivata As String
        Dim NrColliDrv As Double
        Dim QtaUMBase As Double
        Dim QtaUMDeriv As Double
        Dim Coeff1 As Double
        Dim DesCoeff1 As String
        Dim Coeff2 As Double
        Dim DesCoeff2 As String
        Dim Coeff3 As Double
        Dim DesCoeff3 As String
        Dim Nota As String
    End Structure

    Private mTesta As Struttura
    Private mElenco As List(Of Struttura)


    Public Sub New()
        AzzeraVariabili()
    End Sub

    Public Property Testa As Struttura
        Get
            Return mTesta
        End Get
        Set(ByVal value As Struttura)
            mTesta = value
        End Set
    End Property

    Public Property Elenco As List(Of Struttura)
        Get
            Return mElenco
        End Get
        Set(ByVal value As List(Of Struttura))
            mElenco = value
        End Set
    End Property
    Public Sub Inizializza_Lettura_Elenco(ByVal myDB As ClsDatabase, ByVal codice$)

        Dim dt As DataTable
        Dim queryString As String
        Dim conn_da_chiudere As Boolean = False
        Dim NR As Struttura
        mElenco = New List(Of Struttura)

        Try


            queryString = "SELECT * FROM " & NomeTabella
            queryString &= " WHERE Articolo='" & ClsScriviCampi.Scrivi_Text(codice) & "'"
            queryString &= " ORDER BY UMDerivata"
            dt = myDB.Leggi_Query(queryString)

            For Each dr As DataRow In dt.Rows

                NR = New Struttura
                NR.Articolo = codice
                NR.UMDerivata = ClsLeggiCampi.Leggi_Text(dr("UMDerivata"))
                NR.NrColliDrv = ClsLeggiCampi.Leggi_Ddouble(dr("NrColliDrv"))
                NR.QtaUMBase = ClsLeggiCampi.Leggi_Ddouble(dr("QtaUMBase"))
                NR.QtaUMDeriv = ClsLeggiCampi.Leggi_Ddouble(dr("QtaUMDeriv"))
                NR.Coeff1 = ClsLeggiCampi.Leggi_Ddouble(dr("Coeff1"))
                NR.DesCoeff1 = ClsLeggiCampi.Leggi_Text(dr("DesCoeff1"))
                NR.Coeff2 = ClsLeggiCampi.Leggi_Ddouble(dr("Coeff2"))
                NR.DesCoeff2 = ClsLeggiCampi.Leggi_Text(dr("DesCoeff2"))
                NR.Coeff3 = ClsLeggiCampi.Leggi_Ddouble(dr("Coeff3"))
                NR.DesCoeff3 = ClsLeggiCampi.Leggi_Text(dr("DesCoeff3"))
                NR.Nota = ClsLeggiCampi.Leggi_Text(dr("Nota"))
                mElenco.Add(NR)
                NR = Nothing

            Next

        Catch

        Finally

        End Try
    End Sub

    Private Sub AzzeraVariabili()
        'inizializza valori variabili default nuovo inserimento
        mTesta.Articolo = ClsDatabase.VUOTO
        mTesta.UMDerivata = ClsDatabase.VUOTO
        mTesta.NrColliDrv = 0
        mTesta.QtaUMBase = 0
        mTesta.QtaUMDeriv = 0
        mTesta.Coeff1 = 0
        mTesta.DesCoeff1 = ClsDatabase.VUOTO
        mTesta.Coeff2 = 0
        mTesta.DesCoeff2 = ClsDatabase.VUOTO
        mTesta.Coeff3 = 0
        mTesta.DesCoeff3 = ClsDatabase.VUOTO
        mTesta.Nota = ClsDatabase.VUOTO

    End Sub
    Public Function Ritorna_Coeff_Um_Derivata_Partenza(ByVal myDB As ClsDatabase, ByVal codice$, ByVal umderivata$) As Double
        Dim ret As Double
        'ret = 0
        ret = 1
        Inizializza_Lettura_Elenco(myDB, codice)
        If mElenco.Count > 0 Then
            For i% = 0 To mElenco.Count - 1
                If mElenco(i).UMDerivata = umderivata Then
                    Try
                        ret = mElenco(i).QtaUMBase / mElenco(i).QtaUMDeriv
                    Catch
                        ret = 0
                    End Try
                    Exit For
                End If
            Next
        End If
        Return ret
    End Function

    Public Function Ritorna_Coeff_Um_Derivata_Risultato(ByVal myDB As ClsDatabase, ByVal codice$, ByVal umderivata$) As Double
        Dim ret As Double
        'ret = 0
        ret = 1
        Inizializza_Lettura_Elenco(myDB, codice)
        If mElenco.Count > 0 Then
            For i% = 0 To mElenco.Count - 1
                If mElenco(i).UMDerivata = umderivata Then
                    Try
                        ret = mElenco(i).QtaUMDeriv / mElenco(i).QtaUMBase
                    Catch
                        ret = 0
                    End Try
                    Exit For
                End If
            Next
        End If
        Return ret
    End Function
End Class
