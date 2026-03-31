Public Class Messaggi
    Public Shared Function Errore(ByVal testo As String, Optional ByVal titolo As String = "")
        Cls_FileLog.Scrivi(titolo & " - errore: " & testo)
    End Function
End Class
