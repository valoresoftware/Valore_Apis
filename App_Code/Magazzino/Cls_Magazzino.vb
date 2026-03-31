Imports System.Data

Public Class Cls_Magazzino
    Public Function Aggiungi_Articoli_da_Documento_Pollini(ByRef myDB As ClsDatabase, ByVal articoli As List(Of Cls_DocIA.Articoli)) As Boolean

        Dim codi$
        Dim desc$
        Dim unmi$

        Try
            If articoli.Count = 0 Then Return True
        Catch ex As Exception
            Return True
        End Try

        Dim esiste As Boolean

        For Each art As Cls_DocIA.Articoli In articoli
            codi = art.codice_prodotto
            desc = art.descrizione_merce
            unmi = art.unita_misura
            Aggiungi_Articolo_da_Esterno_Pollini(codi, desc, myDB, unmi, esiste)
            If esiste = True Then
                Continue For
            Else
                If myDB.Esito = False Then Return False
            End If

        Next

        Return True

    End Function

    Private Function Ritorna_se_Esiste_Articolo(ByVal myDB As ClsDatabase, ByVal codice_articolo$) As Boolean
        Return ClsDatabase.Valore_Gia_Presente_in_DB(myDB, ClsDatabase.ARTICOLI_T, "Articolo", codice_articolo)
    End Function

    Public Sub Aggiungi_Articolo_da_Esterno_Pollini(ByVal codice_articolo$, ByVal descri$, ByRef myDB As ClsDatabase, Optional ByVal unmis$ = "", Optional ByRef esiste As Boolean = False)
        Dim qs$

        If Ritorna_se_Esiste_Articolo(myDB, codice_articolo) Then
            esiste = True
            Exit Sub
        End If

        esiste = False

        If Cls_GF.Vuoto(unmis) Then unmis = "PZ"

        qs = ""

        Dim myCls As New Cls_Articoli
        Dim testa As New Cls_Articoli.Struttura
        testa = myCls.Testa
        testa.Articolo = codice_articolo
        testa.Descri = descri
        testa.UMBase = unmis
        testa.CatProvv = "OFF"
        myCls.Testa = testa
        myCls.Inizializza_Scrittura(myDB, codice_articolo, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)
        If myDB.Esito = False Then Exit Sub
        qs = ""



        Dim myClsLog As New Cls_Articoli_Logistica
        Dim NL As New Cls_Articoli_Logistica.Struttura
        NL = myClsLog.Testa
        With NL
            .Articolo = codice_articolo
            .PesoNetto = 0
            .PesoLordo = 0
            .Cubaggio = 0
            .UMLogistica = unmis
            .UMPesoNetto = unmis
            .UMCubaggio = unmis
        End With
        myClsLog.Testa = NL
        myClsLog.Inizializza_Scrittura(myDB, codice_articolo, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)

    End Sub


    Private Function trovato_Uguale(ByVal riga As Cls_Documenti_Acquisto_Righe.Struttura, ByVal elenco As List(Of Cls_Magazzino_Righe.Struttura)) As Integer
        Dim ret As Integer
        ret = -1
        If elenco.Count = 0 Then Return ret
        For i% = 0 To elenco.Count - 1
            If riga.Articolo = elenco(i).Articolo And riga.ValUnit = elenco(i).ValUnit Then ret = i : Exit For

        Next
        Return ret
    End Function
    Public Function Crea_Movimento_Magazzino_da_Documento_di_Acquisto(ByRef myDB As ClsDatabase, ByVal iddoc As Long, ByVal escludi_note As Boolean, ByVal id_imposto As Long) As Long
        Dim ret As Long
        Dim qs As String
        Dim id As Long
        Dim myClsMovTesta As New Cls_Magazzino_Testa
        Dim myClsMovRighe As New Cls_Magazzino_Righe

        Dim rigadoc As Cls_Documenti_Acquisto_Righe.Struttura
        Dim rigamov As Cls_Magazzino_Righe.Struttura
        Dim my_i As Integer
        Dim qtariga As Double


        Dim myTesta As Cls_Magazzino_Testa.Struttura = myClsMovTesta.Testa
        Dim myRighe As New List(Of Cls_Magazzino_Righe.Struttura)


        Dim myClsTesta As New Cls_Documenti_Acquisto_Testa
        Dim myClsRighe As New Cls_Documenti_Acquisto_Righe

        Dim myCausale As New Cls_Magazzino_Causali

        id = id_imposto
        myClsTesta.Inizializza_Lettura(myDB, iddoc)
        With myTesta
            .IDMovMag = id
            .Causale = myClsTesta.Testa.CauMov
            .DtaReg = myClsTesta.Testa.DtaDoc
            .DtaDoc = myClsTesta.Testa.dataDDT
            .NrDoc = Cls_GF.Destra(myClsTesta.Testa.NumDDT, 10)
            .DepoFase1 = myClsTesta.Testa.DepoFase1
            .DepoFase2 = myClsTesta.Testa.DepoFase2
            .Divisa = myClsTesta.Testa.Divisa
            .Bollett = myClsTesta.Testa.Bollett
            .Nota = myClsTesta.Testa.Nota
            .TipoCliFor = Cls_Magazzino_Causali.RitornaValoreCauGenChiChiede(Cls_Clienti_Fornitori.Ritorna_Descrizione(myClsTesta.Testa.TipoCliFor))
            .CliFor = myClsTesta.Testa.CliFor
            .DtaFixing = myClsTesta.Testa.DtaFixing
            .SpecFase1 = myClsTesta.Testa.SpecFase1
            .SpecFase2 = myClsTesta.Testa.SpecFase2
            .XAB = myClsTesta.Testa.NrXABBolla
        End With

        myCausale.Inizializza_Lettura(myDB, myClsTesta.Testa.CauMov)

        myClsRighe.Inizializza_Lettura_Righe(myDB, iddoc)
        If myClsRighe.Elenco.Count > 0 Then
            For i% = 0 To myClsRighe.Elenco.Count - 1
                rigadoc = myClsRighe.Elenco(i)
                If escludi_note = True And rigadoc.TipoRiga <> Cls_Documenti.VTIPORIGA01 Or escludi_note = False Then
                    'verifica se codice uguale
                    my_i = trovato_Uguale(rigadoc, myRighe)
                    If my_i = -1 Then
                        rigamov = New Cls_Magazzino_Righe.Struttura
                        With rigamov
                            .IDMovMag = id
                            .Riga = i + 1
                            .DtaReg = rigadoc.DtaDoc
                            .Articolo = rigadoc.Articolo
                            If .Articolo.Length > 21 Then .Articolo = .Articolo.Substring(0, 21)
                            '.Descri = rigadoc.Descri
                            'If .Descri.Length > 64 Then .Descri = .Descri.Substring(0, 64)
                            .Descri = Cls_GF.Sinistra(rigadoc.Descri, 200)
                            .UnMis = rigadoc.UnMis
                            .Quantita = rigadoc.Quantita
                            .ValUnit = rigadoc.ValUnit
                            .ImpRiga = rigadoc.Imponibile
                            .ScontoFormula = rigadoc.ScontoFormula
                            If myCausale.Testa.SiUbi1 = True Then .Ubicazione1 = myCausale.Testa.Ubicazione1
                            If myCausale.Testa.SiUbi2 = True Then .Ubicazione2 = myCausale.Testa.Ubicazione2
                            If Cls_Costanti.versione = Cls_Costanti.versione_Multimedia Or Cls_Costanti.versione = Cls_Costanti.versione_SQL_Multimedia Then
                                .Ubicazione2 = rigadoc.Imballo
                            End If
                            .Nota = ""
                            .QtaAcc1 = rigadoc.QtaAcc1
                            .QtaAcc2 = rigadoc.QtaAcc2
                            .QtaAcc3 = rigadoc.QtaAcc3
                            .QtaAcc4 = rigadoc.QtaAcc4
                        End With
                        myRighe.Add(rigamov)
                        rigamov = Nothing
                    Else
                        rigamov = myRighe(my_i)
                        qtariga = myClsRighe.Elenco(i).Quantita
                        rigamov.Quantita += Cls_GF.Arrotonda_Qta(qtariga, 5)
                        rigamov.ImpRiga += Cls_GF.Calcola_Imponibile(qtariga, rigamov.ValUnit, "")
                        myRighe(my_i) = rigamov
                    End If
                End If
            Next
        End If



        myClsMovTesta.Testa = myTesta
        myClsMovTesta.Inizializza_Scrittura(myDB, id, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)

        If myRighe.Count > 0 Then
            For i% = 0 To myRighe.Count - 1
                myClsMovRighe.Riga = myRighe(i)
                myClsMovRighe.Inizializza_Scrittura(myDB, id, i + 1, TipoOperazione.Inserimento, qs)
                myDB.Scrivi_Query(qs)
                If myDB.Esito = False Then Exit For
            Next
        End If


        ret = id


        myClsMovTesta = Nothing
        myClsMovRighe = Nothing

        myTesta = Nothing
        myRighe = Nothing


        myClsTesta = Nothing
        myClsRighe = Nothing

        myCausale = Nothing

        Return ret
    End Function
End Class
