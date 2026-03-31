Imports System.Data

Imports sharpPDF.Collections

Public Class Cls_Numerazioni

    Public Const VIdOrdCli& = 3801098
    Public Const VIdOrdFor& = 3801100
    Public Const VIdPreOrdFor& = 3801110
    Public Const VIdPreOrdCli& = 3801120
    Public Const VIdDocume& = 3801210
    Public Const VIdPackin& = 3801230
    Public Const VIdDocAcq% = 3801250
    Public Const VIdCommes& = 3901088
    Public Const VIdCommin& = 3901089
    Public Const VIdComDaEs& = 3901090
    Public Const VIdMovmag& = 3801200 'controllare
    Public Const VIdPrNota& = 3801095
    Public Const VIDPartit& = 3801096
    Public Const VIdMovPro& = 3805000
    Public Const VIdMovOrC& = 3805010
    Public Const VIdMovOrF& = 3805020
    Public Const VIdMovCes& = 3805030
    Public Const VIdPROVA& = 4001210
    ' Numerazioni non fiscali
    Public Const VOrdComIn& = 4845554
    Public Const VOrdComEs& = 4845555
    Public Const VOrdComDaEs& = 4845556
    Public Const VOrdCli& = 3735554
    Public Const VOrdFor& = 3735555
    Public Const VPreOrdFor& = 3735556
    Public Const VPreOrdCli& = 3735557
    Public Const VBiglSc& = 6735775
    Public Const VBolleA& = 5635253
    Public Const VDistEff& = 3738550
    Public Const VBuonAcq& = 8525157
    Public Const VProgEle& = 9215442

    Public Const VProgInt% = 7628912

    Public Shared Function Ritorna_Campo_Num(ByRef myDB As ClsDatabase, ByVal tipodocu&, Optional ByVal suffisso$ = "") As Long
        Dim qs As String
        Dim ret As Integer
        qs = "SELECT ultNrDoc FROM " & ClsDatabase.NRNONFIS & " WHERE anno=" & Date.Now.Year.ToString
        qs &= " AND tipodoc=" & tipodocu.ToString
        'If Not Cls_GF.Vuoto(suffisso) Then
        qs &= " AND suffisso='" & ClsScriviCampi.Scrivi_Text(suffisso) & "'"
        'End If
        Dim dt As DataTable
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            ret = ClsLeggiCampi.Leggi_Inte(dt.Rows(0).Item("ultNrDoc"))
        Else
            ret = 0
        End If
        Return ret
    End Function


    Public Shared Function Prenota_Campo_IDS(ByVal azienda$, ByVal chiave&) As Long
        Dim ret As Long
        Dim letto As Object
        Dim myDB As New ClsDatabase(azienda, True)
        letto = myDB.Recupera_Valore_da_DB(ClsDatabase.IDS, "Archivio", chiave.ToString, ClsDatabase.TipoCampo.InteroLungo, "UltimoId")
        If letto Is Nothing Then
            myDB.Finalizza_e_Chiudi_Connessione()
            Return -1
        End If

        Long.TryParse(letto, ret)
        ret += 1

        Aggiorna_Campo_Ids(myDB, chiave, ret)
        If myDB.Finalizza_e_Chiudi_Connessione = False Then
            Return -1
        End If

        Return ret
    End Function

    Public Shared Function Ritorna_Campo_IDS(ByVal myDB As ClsDatabase, ByVal chiave&) As Long
        Dim ret As Long
        Long.TryParse(myDB.Recupera_Valore_da_DB(ClsDatabase.IDS, "Archivio", chiave.ToString, ClsDatabase.TipoCampo.InteroLungo, "UltimoId").ToString, ret)
        Return ret
    End Function

    Public Shared Function Aggiorna_Campo_Ids(ByVal myDB As ClsDatabase, ByVal archivio&, ByVal numero As Long) As Long
        Dim qs As String

        If ClsDatabase.Valore_Gia_Presente_in_DB(myDB, ClsDatabase.IDS, "Archivio", archivio) Then

            qs = "UPDATE " & ClsDatabase.IDS & " SET ultimoid=" & numero & " WHERE archivio=" & archivio & ";"
        Else
            qs = "INSERT INTO " & ClsDatabase.IDS & " (archivio,ultimoid) VALUES (" & archivio.ToString & "," & numero.ToString & ")"
        End If
        myDB.Scrivi_Query(qs)
        Return myDB.Esito

    End Function

    Public Shared Sub Aggiorna_Campo_Num(ByRef myDB As ClsDatabase, ByVal docu&, ByVal numero As Long, Optional ByVal suffisso$ = "")
        Dim anno As Integer
        Dim qs As String
        Dim dt As DataTable

        anno = Date.Now.Year
        Try
            qs = "SELECT tipodoc FROM " & ClsDatabase.NRNONFIS & " WHERE anno=" & anno & " and tipodoc=" & docu.ToString
            'If Not Cls_GF.Vuoto(suffisso) Then
            qs &= " AND suffisso='" & ClsScriviCampi.Scrivi_Text(suffisso) & "'"
            'End If
            dt = myDB.Leggi_Query(qs)
            If dt.Rows.Count > 0 Then
                qs = "UPDATE " & ClsDatabase.NRNONFIS & " SET ultNrDoc=" & numero & " WHERE anno=" & anno.ToString & " and tipodoc=" & docu
                'If Not Cls_GF.Vuoto(suffisso) Then
                qs &= " AND suffisso='" & ClsScriviCampi.Scrivi_Text(suffisso) & "'"
                'End If
            Else
                qs = "INSERT INTO " & ClsDatabase.NRNONFIS & " (ultNrDoc, Dtaultdoc, anno, tipodoc,suffisso) values (" & numero & ", " & Cls_GF.Scrivi_Data_Query(myDB, "01/01/1900") & ", " & anno.ToString & ", " & docu.ToString & ",'" & ClsScriviCampi.Scrivi_Text(suffisso) & "');"
            End If
            myDB.Scrivi_Query(qs)
        Catch
        End Try

    End Sub

End Class
