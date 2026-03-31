

Public Class Cls_ResponseHelper

    Public Shared Sub Redirect(url As String, target As String)
        Dim context As HttpContext = HttpContext.Current
        If (Cls_GF.Vuoto(target) Or target.Equals("_self")) Then
            context.Response.Redirect(url)
        Else
            Dim page As Page = DirectCast(context.Handler, Page)
            If page Is Nothing Then

            Else
                url = page.ResolveClientUrl(url)
                Dim script As String

                script = "window.open(""{0}"", ""{1}"");"
                script = String.Format(script, url, target)

                ScriptManager.RegisterStartupScript(page, page.GetType, "Redirect", script, True)




            End If
        End If

    End Sub
End Class
