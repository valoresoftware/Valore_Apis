
Imports System.Data
Public Class Cls_Web
    Public Function Salva_Riferimento_Importazione(ByVal nomefile As String, ByVal datafile As String, ByVal memorizzato As Boolean) As Boolean
        Dim qs As String
        'cancella eventuale xml prec.
        Dim myDB As New Cls_WebsDatabase(True)
        qs = "DELETE FROM _DocWebs "
        qs &= " WHERE nomefile='" & ClsScriviCampi.Scrivi_Text(nomefile) & "'"
        myDB.Scrivi_Query(qs)
        If myDB.Esito = False Then
            myDB.Finalizza_e_Chiudi_Connessione()
            myDB = New Cls_WebsDatabase(True)
        End If


        qs = "INSERT INTO _DocWebs (nomefile,datafile,dataimportazione,memorizzato,annullato,confermato,emesso,iddocrif,magstampa,utente,nota,mancata_emissione,tipodocrif,stampanteB,stampanteI,stampanteF) "
        qs &= " VALUES("
        qs &= "'" & ClsScriviCampi.Scrivi_Text(nomefile) & "',"
        qs &= "'" & ClsScriviCampi.Scrivi_Text(datafile) & "',"
        qs &= "GETDATE(),"
        qs &= memorizzato.ToString & ","
        qs &= "false,false,false,0,"
        qs &= "'-',"
        qs &= "'-',"
        qs &= "'-',"
        qs &= "false,0,'-','-','-'"
        qs &= ")"

        myDB.Scrivi_Query(qs)
        Return myDB.Finalizza_e_Chiudi_Connessione()

    End Function

    Public Function Salva_Riferimento_Annullamento(ByVal nomefile As String, ByVal magstampa As String, ByVal utente As String) As Boolean
        Dim qs As String
        Dim id As Long
        qs = "SELECT id FROM _DocWebs WHERE nomefile='" & ClsScriviCampi.Scrivi_Text(nomefile) & "'"
        Dim dt As DataTable
        Dim myDB As New Cls_WebsDatabase(True)
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            id = ClsLeggiCampi.Leggi_Long(dt.Rows(0).Item("id"))
            qs = "UPDATE _DocWebs SET annullato=true,"
            qs &= " magstampa='" & ClsScriviCampi.Scrivi_Text(magstampa) & "',"
            qs &= " utente='" & ClsScriviCampi.Scrivi_Text(utente) & "' "
            qs &= " WHERE id=" & id.ToString
        Else
            qs = "INSERT INTO _DocWebs (nomefile,datafile,dataimportazione,memorizzato,annullato,confermato,emesso,iddocrif,magstampa,utente,nota,mancata_emissione,tipodocrif,stampanteB,stampanteI,stampanteF) "
            qs &= " VALUES("
            qs &= "'" & ClsScriviCampi.Scrivi_Text(nomefile) & "',"
            qs &= "'-',"
            qs &= "GETDATE(),"
            qs &= "false,"
            qs &= "true,false,false,0,"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(magstampa) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(utente) & "',"
            qs &= "'-',false,0,'-','-','-'"
            qs &= ")"


        End If
        myDB.Scrivi_Query(qs)
        Return myDB.Finalizza_e_Chiudi_Connessione

    End Function

    Public Function Salva_Riferimento_Conferma(ByVal nomefile As String, ByVal magstampa As String, ByVal utente As String, ByVal stampante_carta_bianca$, ByVal stampante_carta_intestata$, ByVal stampante_fiscale$) As Boolean
        Dim qs As String
        Dim id As Long
        qs = "SELECT id FROM _DocWebs WHERE nomefile='" & ClsScriviCampi.Scrivi_Text(nomefile) & "'"
        Dim dt As DataTable
        Dim myDB As New Cls_WebsDatabase(True)
        dt = myDB.Leggi_Query(qs)
        If dt.Rows.Count > 0 Then
            id = ClsLeggiCampi.Leggi_Long(dt.Rows(0).Item("id"))
            qs = "UPDATE _DocWebs SET confermato=true, "
            qs &= " magstampa='" & ClsScriviCampi.Scrivi_Text(magstampa) & "',"
            qs &= " utente='" & ClsScriviCampi.Scrivi_Text(utente) & "', "
            qs &= " stampanteB='" & ClsScriviCampi.Scrivi_Text(stampante_carta_bianca) & "', "
            qs &= " stampanteI='" & ClsScriviCampi.Scrivi_Text(stampante_carta_intestata) & "', "
            qs &= " stampanteF='" & ClsScriviCampi.Scrivi_Text(stampante_fiscale) & "' "
            qs &= " WHERE id=" & id.ToString

        Else
            'recupera DATAFILE
            Dim datafile As String = ""
            Dim nfile As String
            nfile = nomefile & ".xml"

            datafile = Cls_Base64.ConvertiFileToBase64(Cls_Variabili.PATH_PUBLIC & nfile)

            qs = "INSERT INTO _DocWebs (nomefile,datafile,dataimportazione,memorizzato,annullato,confermato,emesso,iddocrif,magstampa,utente,nota,mancata_emissione,tipodocrif,stampanteB,stampanteI,stampanteF) "
            qs &= " VALUES("
            qs &= "'" & ClsScriviCampi.Scrivi_Text(nomefile) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(datafile) & "',"
            qs &= "GETDATE(),"
            qs &= "true,"
            qs &= "false,true,false,0,"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(magstampa) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(utente) & "',"
            qs &= "'-',false,0,"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(stampante_carta_bianca) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(stampante_carta_intestata) & "',"
            qs &= "'" & ClsScriviCampi.Scrivi_Text(stampante_fiscale) & "'"
            qs &= ")"


        End If
        myDB.Scrivi_Query(qs)
        Return myDB.Finalizza_e_Chiudi_Connessione

    End Function

    Public Function Ritorna_Id_NomeFile(ByVal nomefile As String) As Long
        Dim qs As String
        Dim id As Long
        qs = "SELECT id FROM _DocWebs WHERE nomefile='" & ClsScriviCampi.Scrivi_Text(nomefile) & "'"
        Dim dt As DataTable
        Dim myDB As New Cls_WebsDatabase(False)
        dt = myDB.Leggi_Query(qs)
        myDB.Finalizza_e_Chiudi_Connessione()

        If dt.Rows.Count > 0 Then
            id = ClsLeggiCampi.Leggi_Long(dt.Rows(0).Item("id"))
        End If
        Return id
    End Function
End Class
