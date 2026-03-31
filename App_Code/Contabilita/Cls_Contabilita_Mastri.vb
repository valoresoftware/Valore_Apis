Imports System.Data

Public Class Cls_Contabilita_Mastri
    Private Function Ritorna_Natura(ByRef myDB As ClsDatabase, ByVal codice$) As Long

        Dim ret As Long
        Long.TryParse(myDB.Recupera_Valore_da_DB(ClsDatabase.MASTRI, "Mastro", codice, ClsDatabase.TipoCampo.Stringa, "Natura"), ret)
        Return ret
    End Function

    Public Shared Function Ritorna_Natura_Mastro(ByVal myDB As ClsDatabase, ByVal codice_mastro$) As Long
        Dim ret As Long
        Long.TryParse(myDB.Recupera_Valore_da_DB(ClsDatabase.MASTRI, "Mastro", codice_mastro, ClsDatabase.TipoCampo.Stringa, "Natura"), ret)
        Return ret
    End Function

    Public Function Ritorna_Descrizione_Natura_Mastro(ByRef myDB As ClsDatabase, ByVal codice_mastro$) As String
        Dim ret$

        Select Case Ritorna_Natura(myDB, codice_mastro)
            Case Cls_Contabilita.Pdc_V_Attivita : ret = Cls_Contabilita.Pdc_Attivita
            Case Cls_Contabilita.Pdc_V_Costi : ret = Cls_Contabilita.Pdc_Costi
            Case Cls_Contabilita.Pdc_V_Ordine : ret = Cls_Contabilita.Pdc_Ordine
            Case Cls_Contabilita.Pdc_V_Passivita : ret = Cls_Contabilita.Pdc_Passivita
            Case Cls_Contabilita.Pdc_V_Ricavi : ret = Cls_Contabilita.Pdc_Ricavi
            Case Cls_Contabilita.Pdc_V_Transitori : ret = Cls_Contabilita.Pdc_Transitori
            Case Else : ret = ""
        End Select

        Return ret
    End Function

    Public Shared Function Ritorna_Descrizione_Natura_Mastro(ByVal natura_valore%) As String
        Dim ret$

        Select Case natura_valore
            Case Cls_Contabilita.Pdc_V_Attivita : ret = Cls_Contabilita.Pdc_Attivita
            Case Cls_Contabilita.Pdc_V_Costi : ret = Cls_Contabilita.Pdc_Costi
            Case Cls_Contabilita.Pdc_V_Ordine : ret = Cls_Contabilita.Pdc_Ordine
            Case Cls_Contabilita.Pdc_V_Passivita : ret = Cls_Contabilita.Pdc_Passivita
            Case Cls_Contabilita.Pdc_V_Ricavi : ret = Cls_Contabilita.Pdc_Ricavi
            Case Cls_Contabilita.Pdc_V_Transitori : ret = Cls_Contabilita.Pdc_Transitori
            Case Else : ret = ""
        End Select

        Return ret
    End Function
End Class
