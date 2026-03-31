Imports System.Data


Public Class Cls_Cespiti_Categorie
    Public Shared Function Ritorna_Aliquota_Tabellare(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&) As Double
        Dim ret As Double
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT MinPercTab, PercTab FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Ddouble(.Item("MinPercTab"))
                If ret = 0 Then ret = ClsLeggiCampi.Leggi_Ddouble(.Item("PercTab"))
            End With
        Else
            ret = 0
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_Aliquota_Primo_Anno(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&) As Double
        Dim ret As Double
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT MinPrimoEs, PrimoEs FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Ddouble(.Item("MinPrimoEs"))
                If ret = 0 Then ret = ClsLeggiCampi.Leggi_Ddouble(.Item("PrimoEs"))
            End With
        Else
            ret = 0
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_Conto_Fondo(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT CntFAmm FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(.Item("CntFAmm"))
            End With
        Else
            ret = String.Empty
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_Conto_Categoria(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT CntCateg FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                ret = ClsLeggiCampi.Leggi_Text(.Item("CntCateg"))
            End With
        Else
            ret = String.Empty
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_Conto_Dare(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&, ByVal anticipato As Boolean) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT CntAmm, CntAmmAnt FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                If anticipato = False Then ret = ClsLeggiCampi.Leggi_Text(.Item("CntAmm")) Else ret = ClsLeggiCampi.Leggi_Text(.Item("CntAmmAnt"))
            End With
        Else
            ret = String.Empty
        End If
        Return ret
    End Function

    Public Shared Function Ritorna_Conto_Avere(ByRef myDB As ClsDatabase, ByVal categoria$, ByVal tipo&, ByVal anticipato As Boolean) As String
        Dim ret As String
        Dim qs As String
        Dim dt As DataTable
        qs = "SELECT CntFAmm, CntFAmmAnt, CntCateg FROM " & ClsDatabase.CATCESP & " WHERE Categoria='" & ClsScriviCampi.Scrivi_Text(categoria) & "' AND Tipo=" & tipo.ToString
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            With dt.Rows(0)
                If anticipato = False Then ret = ClsLeggiCampi.Leggi_Text(.Item("CntFAmm")) Else ret = ClsLeggiCampi.Leggi_Text(.Item("CntFAmmAnt"))

            End With
        Else
            ret = String.Empty
        End If
        Return ret
    End Function
End Class
