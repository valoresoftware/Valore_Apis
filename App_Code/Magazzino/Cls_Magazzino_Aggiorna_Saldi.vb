Imports System.Data

Public Class Cls_Magazzino_Aggiorna_Saldi

    Public Const DIRITTO% = 1
    Public Const ROVESCIO% = 2
    Private causale_inv As String = "INV"
    Private TabellaSaldi As Cls_Magazzino_Saldi.Struttura
    Private TabellaSaldiDepositoPartenza As Cls_Magazzino_Depositi.Struttura
    Private TabellaSaldiDepositoArrivo As Cls_Magazzino_Depositi.Struttura
    Private TabellaUbicazione1 As Cls_Magazzino_Ubicazioni.Struttura
    Private TabellaUbicazione2 As Cls_Magazzino_Ubicazioni.Struttura
    Public Sub Aggiorna_Saldi_Movimento_Magazzino(ByRef myDB As ClsDatabase, ByVal idmovmag&, ByVal diritto_rovescio%)
        Dim myClsMagR As New Cls_Magazzino_Righe

        Dim ArtPrec As String
        Dim esercizio As Integer
        Dim aggiorna_anche_prezzi As Boolean


        ArtPrec = ""
        myClsMagR.Inizializza_Lettura_Movimento_Completo(myDB, idmovmag)
        If diritto_rovescio = DIRITTO Then aggiorna_anche_prezzi = True Else aggiorna_anche_prezzi = False
        If myClsMagR.Movimenti.Count > 0 Then
            For i% = 0 To myClsMagR.Movimenti.Count - 1
                If myClsMagR.Movimenti(i).Articolo <> "-" And myClsMagR.Movimenti(i).Articolo <> String.Empty Then
                    Try
                        esercizio = CType(myClsMagR.Movimenti(i).DtaReg, Date).Year
                    Catch
                        esercizio = 0
                    End Try

                    If myClsMagR.Movimenti(i).Articolo <> ArtPrec Then
                        If ArtPrec <> "-" And ArtPrec <> String.Empty Then
                            Scrivi_Saldo_Articolo(myDB, ArtPrec, esercizio)

                        End If
                        TabellaSaldi = New Cls_Magazzino_Saldi.Struttura
                        Carica_Saldo_Articolo(myDB, myClsMagR.Movimenti(i).Articolo, esercizio)

                    End If

                    Aggiorna_Saldi_Articolo(myDB, diritto_rovescio, myClsMagR.Movimenti(i), esercizio, aggiorna_anche_prezzi)
                    ArtPrec = myClsMagR.Movimenti(i).Articolo
                End If
            Next
            If ArtPrec <> "-" And ArtPrec <> String.Empty Then Scrivi_Saldo_Articolo(myDB, ArtPrec, esercizio)

        End If

    End Sub

    Private Sub Carica_Saldo_Articolo(ByRef myDB As ClsDatabase, ByVal articolo$, ByVal esercizio%)
        Dim mySaldo As New Cls_Magazzino_Saldi
        Dim qs As String
        mySaldo.Inizializza_Lettura(myDB, articolo, esercizio)
        If mySaldo.CodicePresente = True Then
            TabellaSaldi = mySaldo.Testa
        Else
            mySaldo = New Cls_Magazzino_Saldi
            mySaldo.Inizializza_Scrittura(myDB, articolo, esercizio, TipoOperazione.Inserimento, qs)
            Try
                myDB.Scrivi_Query(qs)
            Catch

            End Try
            mySaldo.Inizializza_Lettura(myDB, articolo, esercizio)
            TabellaSaldi = mySaldo.Testa
        End If
        mySaldo = Nothing
    End Sub

    Private Sub Scrivi_Saldo_Articolo(ByRef myDB As ClsDatabase, ByVal articolo$, ByVal esercizio%)
        Dim mySaldo As New Cls_Magazzino_Saldi
        Dim qs As String
        mySaldo.Testa = TabellaSaldi
        mySaldo.Inizializza_Scrittura(myDB, articolo, esercizio, TipoOperazione.Modifica, qs)
        Try
            myDB.Scrivi_Query(qs)
        Catch

        End Try
    End Sub

    Private Function Crea_Deposito_Vuoto(ByRef myDB As ClsDatabase, ByVal esercizio%, ByVal articolo$, ByVal deposito$) As Cls_Magazzino_Depositi.Struttura
        Dim qs As String
        'Dim cmd As OleDbCommand
        Dim myClsDep As New Cls_Magazzino_Depositi
        Dim myDep As New Cls_Magazzino_Depositi.Struttura
        With myDep
            .Articolo = articolo
            .Esercizio = esercizio
            .Deposito = deposito
            .QtaEntrata = 0
            .QtaUscita = 0
            .QtaIniz = 0
            .ScortaMin = 0
            .Specific = "1"
        End With
        myClsDep.Testa = myDep
        myClsDep.Inizializza_Scrittura(myDB, articolo, deposito, esercizio, TipoOperazione.Inserimento, qs)
        myDB.Scrivi_Query(qs)
        'cmd = New OleDbCommand(qs, myScriviDB.Connessione_MDB)
        'cmd.Transaction = myScriviDB.transazione_MDB
        'cmd.ExecuteNonQuery()
        myDep = Nothing
        Return myClsDep.Testa
        myClsDep = Nothing

    End Function

    Private Function Crea_Ubicazione_Vuota(ByRef myDB As ClsDatabase, ByVal articolo$, ByVal ubicazione$, ByVal deposito$) As Cls_Magazzino_Ubicazioni.Struttura
        Dim qs As String
        'Dim cmd As OleDbCommand
        Dim myClsUbi As New Cls_Magazzino_Ubicazioni
        Dim myUbi As New Cls_Magazzino_Ubicazioni.Struttura
        With myUbi
            .Articolo = articolo
            .Deposito = deposito
            .Ubicazione = ubicazione
            .Qta = 0
        End With
        myClsUbi.Testa = myUbi
        myClsUbi.Inizializza_Scrittura(myDB, articolo, ubicazione, deposito, TipoOperazione.Inserimento, qs)
        'cmd = New OleDbCommand(qs, myScriviDB.Connessione_MDB)
        'cmd.Transaction = myScriviDB.transazione_MDB
        'cmd.ExecuteNonQuery()
        myDB.Scrivi_Query(qs)
        myUbi = Nothing
        Return myClsUbi.Testa
        myClsUbi = Nothing

    End Function

    Private Sub Aggiorna_Saldi_Articolo(ByRef myDB As ClsDatabase, ByVal diritto1_rovescio2%, ByVal dati_movimento As Cls_Magazzino_Righe.StrutturaMovimentoGenerale, ByVal esercizio%, ByVal anche_prezzi_clifor As Boolean)
        Dim opzione1%, opzione2%
        Dim myArti As New Cls_Articoli
        Dim myFunz As New Cls_Articoli_Funzioni
        Dim myUm As New Cls_Articoli_Unita_di_Misura
        Dim myCau As New Cls_Magazzino_Causali
        Dim mySaldo As New Cls_Magazzino_Saldi
        Dim myDepos As Cls_Magazzino_Depositi
        Dim myUbica As Cls_Magazzino_Ubicazioni
        Dim myArtLog As New Cls_Articoli_Logistica
        Dim myArtFor As New Cls_Articoli_Fornitori
        Dim myArtCli As New Cls_Articoli_Clienti
        'Dim codicePresente As Boolean
        Dim ultdatavend As String
        Dim qs As String
        Dim sa As String
        Dim coeff_um_part#, coeff_um_risu#
        Dim qtamov As Double
        Dim importo_base As Double 'valore unitario rapp. a um base articolo
        Dim importo#, importo_unitario#
        If diritto1_rovescio2 = 1 Then
            opzione1 = DIRITTO
            opzione2 = ROVESCIO
        Else
            opzione1 = ROVESCIO
            opzione2 = DIRITTO
        End If
        TabellaSaldiDepositoArrivo = New Cls_Magazzino_Depositi.Struttura
        TabellaSaldiDepositoPartenza = New Cls_Magazzino_Depositi.Struttura
        TabellaUbicazione1 = New Cls_Magazzino_Ubicazioni.Struttura
        TabellaUbicazione2 = New Cls_Magazzino_Ubicazioni.Struttura
        myArti.Inizializza_Lettura(myDB, dati_movimento.Articolo)
        myUm.Inizializza_Lettura_Elenco(myDB, dati_movimento.Articolo)
        coeff_um_part = myUm.Ritorna_Coeff_Um_Derivata_Partenza(myDB, dati_movimento.Articolo, dati_movimento.UnMis)
        coeff_um_risu = myUm.Ritorna_Coeff_Um_Derivata_Risultato(myDB, dati_movimento.Articolo, dati_movimento.UnMis)
        qtamov = dati_movimento.Quantita
        dati_movimento.Quantita = Cls_GF.Arrotonda_Qta(myFunz.Converti_Qta_in_UMisura(dati_movimento.Articolo, dati_movimento.UnMis, qtamov, Cls_Magazzino_Costanti.BASE, 5, myArti.Testa.UMBase, coeff_um_part, coeff_um_risu), 5)
        importo = dati_movimento.ImpRiga
        importo_unitario = dati_movimento.ValUnit
        If String.IsNullOrEmpty(dati_movimento.ScontoFormula) = False Then
            If dati_movimento.Quantita <> 0 Then
                importo_unitario = importo / dati_movimento.Quantita
                importo_unitario = Math.Round(importo_unitario, 5)
            End If
        End If
        If myArti.Testa.UMBase = dati_movimento.UnMis Then
            importo_base = importo_unitario
        Else
            importo_base = Cls_GF.Arrotonda_Val(importo_unitario * coeff_um_risu, 5)
        End If

        myCau.Inizializza_Lettura(myDB, dati_movimento.Causale)
        If myCau.Testa.GenPro = Cls_Magazzino_Causali.CAUSALE_GENE Then
            If String.IsNullOrEmpty(dati_movimento.DepoFase2) = True Or myCau.Testa.SiDepoFse2 = False Then
                Agg_Esi_su_Azione(opzione1, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.Azione)
            End If
            Agg_Esi_su_Azione_Scarti(opzione1, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.AzioneLotti)
            If String.IsNullOrEmpty(dati_movimento.DepoFase1) = False Then
                myDepos = New Cls_Magazzino_Depositi
                myDepos.Inizializza_Lettura(myDB, dati_movimento.Articolo, esercizio, dati_movimento.DepoFase1)
                If myDepos.CodicePresente = False Then
                    TabellaSaldiDepositoPartenza = Crea_Deposito_Vuoto(myDB, esercizio, dati_movimento.Articolo, dati_movimento.DepoFase1)
                Else

                    TabellaSaldiDepositoPartenza = myDepos.Testa
                End If
                Agg_Qta_Deposito_su_Azione(opzione1, dati_movimento.DepoFase1, 1, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.Azione)
                myDepos = Nothing
            End If
            If String.IsNullOrEmpty(dati_movimento.DepoFase2) = False And myCau.Testa.SiDepoFse2 = True Then
                myDepos = New Cls_Magazzino_Depositi
                myDepos.Inizializza_Lettura(myDB, dati_movimento.Articolo, esercizio, dati_movimento.DepoFase2)
                If myDepos.CodicePresente = False Then

                    TabellaSaldiDepositoArrivo = Crea_Deposito_Vuoto(myDB, esercizio, dati_movimento.Articolo, dati_movimento.DepoFase2)
                Else

                    TabellaSaldiDepositoArrivo = myDepos.Testa
                End If
                Agg_Qta_Deposito_su_Azione(opzione2, dati_movimento.DepoFase2, 2, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.Azione)
                myDepos = Nothing
            End If
            If dati_movimento.DepoFase1 = Cls_Parametri_Magazzino.DEPO_PRIN Or dati_movimento.DepoFase2 = Cls_Parametri_Magazzino.DEPO_PRIN And Cls_Parametri_Magazzino.DEPO_PRIN <> String.Empty And Cls_Parametri_Magazzino.DEPO_PRIN <> "-" Then
                If myCau.Testa.SiUbi1 = True And Not Cls_GF.Vuoto(dati_movimento.Ubicazione1) Then
                    myUbica = New Cls_Magazzino_Ubicazioni
                    myUbica.Inizializza_Lettura(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione1, Cls_Parametri_Magazzino.DEPO_PRIN)
                    If myUbica.CodicePresente = False Then

                        TabellaUbicazione1 = Crea_Ubicazione_Vuota(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione1, Cls_Parametri_Magazzino.DEPO_PRIN)
                    Else

                        TabellaUbicazione1 = myUbica.Testa
                    End If
                    Agg_Qta_Ubicazione_su_Azione(opzione1, dati_movimento.Ubicazione1, Cls_Parametri_Magazzino.DEPO_PRIN, 1, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.AzioneUbi.Substring(0, 1))
                    myUbica = Nothing
                End If
                If myCau.Testa.SiUbi2 = True And Not Cls_GF.Vuoto(dati_movimento.Ubicazione2) Then
                    myUbica = New Cls_Magazzino_Ubicazioni
                    myUbica.Inizializza_Lettura(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione2, Cls_Parametri_Magazzino.DEPO_PRIN)
                    If myUbica.CodicePresente = False Then

                        TabellaUbicazione2 = Crea_Ubicazione_Vuota(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione2, Cls_Parametri_Magazzino.DEPO_PRIN)
                    Else

                        TabellaUbicazione2 = myUbica.Testa
                    End If
                    Agg_Qta_Ubicazione_su_Azione(opzione1, dati_movimento.Ubicazione2, Cls_Parametri_Magazzino.DEPO_PRIN, 2, dati_movimento.Articolo, dati_movimento.Quantita, importo, myCau.Testa.AzioneUbi.Substring(1, 1))
                    myUbica = Nothing
                End If
            End If
            'aggiorna prezzi clienti - fornitori
            If anche_prezzi_clifor = True And importo_unitario > 0 Then
                If myCau.Testa.Azione.Substring(20, 1) <> "I" Or myCau.Testa.Causale = causale_inv Then
                    myArtLog.Inizializza_Lettura(myDB, dati_movimento.Articolo)
                    If myArtLog.CodicePresente = False Then
                        myArtLog.Inizializza_Scrittura(myDB, dati_movimento.Articolo, TipoOperazione.Inserimento, qs)
                        myDB.Scrivi_Query(qs)
                    End If
                    myArtLog.Aggiorna_Ultimo_Costo(myDB, dati_movimento.Articolo, importo_base, qs)
                    myDB.Scrivi_Query(qs)
                    If dati_movimento.CliFor <> String.Empty And dati_movimento.TipoCliFor = Cls_Magazzino_Causali.CAUMAGCHICHIEDEv02 Then
                        myArtFor.Inizializza_Lettura(myDB, dati_movimento.Articolo, dati_movimento.CliFor)
                        If myArtFor.CodicePresente = False Then
                            myArtFor.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.CliFor, TipoOperazione.Inserimento, qs)
                            myDB.Scrivi_Query(qs)
                        End If

                        'filtra x escludere qta negative (Ruocco es.)
                        If dati_movimento.Quantita > 0 Then
                            If Not Cls_GF.Vuoto(dati_movimento.DtaDoc) Then
                                myArtFor.Aggiorna_Ultima_Data_Qta_e_Costo(myDB, dati_movimento.Articolo, dati_movimento.CliFor, importo_base, dati_movimento.DtaDoc, dati_movimento.Quantita, qs)
                            Else
                                myArtFor.Aggiorna_Ultimo_Costo(myDB, dati_movimento.Articolo, dati_movimento.CliFor, importo_base, qs)
                            End If
                            myDB.Scrivi_Query(qs)
                        End If

                    End If
                End If
                'If myCau.Testa.SiCliArt = True Then  'riaggiunto il 28 marzo 2015 x gestione corretta ultimi prezzo di vendita
                If myCau.Testa.SiCliArt = True And dati_movimento.TipoCliFor = Cls_Magazzino_Causali.CAUMAGCHICHIEDEv01 And dati_movimento.CliFor <> String.Empty Then
                    myArtCli.Inizializza_Lettura(myDB, dati_movimento.Articolo, dati_movimento.CliFor)
                    If myArtCli.CodicePresente = False Then
                        myArtCli.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.CliFor, TipoOperazione.Inserimento, qs)
                        myDB.Scrivi_Query(qs)
                        ultdatavend = "01/01/1900"
                    Else
                        ultdatavend = myArtCli.Testa.DtaUltVen
                    End If
                    If Cls_GF.Confronto_Date(ultdatavend, dati_movimento.DtaDoc) = 2 Then
                        If myCau.Testa.Causale <> "BIGLIETT" Then
                            myArtCli.Aggiorna_Ultimi_Prezzi(myDB, dati_movimento.Articolo, dati_movimento.CliFor, importo_base, dati_movimento.ScontoFormula, 0, dati_movimento.DtaDoc, dati_movimento.Quantita, qs)
                        Else
                            myArtCli.Aggiorna_Ultimi_Prezzi(myDB, dati_movimento.Articolo, dati_movimento.CliFor, 0, dati_movimento.ScontoFormula, importo_base, dati_movimento.DtaDoc, dati_movimento.Quantita, qs)
                        End If
                        myDB.Scrivi_Query(qs)
                    End If
                End If
                'End If
            End If
        End If
        '-------------------------------------------------------------------------------------------------------------------
        If myCau.Testa.GenPro = Cls_Magazzino_Causali.CAUSALE_PROD Then

        End If

        If TabellaSaldiDepositoPartenza.Articolo <> String.Empty Then
            myDepos = New Cls_Magazzino_Depositi
            myDepos.Testa = TabellaSaldiDepositoPartenza
            If myDepos.Testa.QtaEntrata <> 0 Or myDepos.Testa.QtaIniz <> 0 Or myDepos.Testa.QtaUscita <> 0 Then
                myDepos.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.DepoFase1, esercizio, TipoOperazione.Modifica, qs)
            Else
                myDepos.Rimuovi_Deposito_Vuoto(myDB, dati_movimento.Articolo, dati_movimento.DepoFase1, esercizio, qs)
            End If
            Try
                myDB.Scrivi_Query(qs)
            Catch

            End Try
            myDepos = Nothing
        End If
        If TabellaSaldiDepositoArrivo.Articolo <> String.Empty Then
            myDepos = New Cls_Magazzino_Depositi
            myDepos.Testa = TabellaSaldiDepositoArrivo
            If myDepos.Testa.QtaEntrata <> 0 Or myDepos.Testa.QtaIniz <> 0 Or myDepos.Testa.QtaUscita <> 0 Then
                myDepos.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.DepoFase2, esercizio, TipoOperazione.Modifica, qs)
            Else
                myDepos.Rimuovi_Deposito_Vuoto(myDB, dati_movimento.Articolo, dati_movimento.DepoFase2, esercizio, qs)
            End If
            Try
                myDB.Scrivi_Query(qs)
            Catch

            End Try
            myDepos = Nothing
        End If
        If TabellaUbicazione1.Articolo <> String.Empty Then
            myUbica = New Cls_Magazzino_Ubicazioni
            myUbica.Testa = TabellaUbicazione1
            myUbica.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione1, Cls_Parametri_Magazzino.DEPO_PRIN, TipoOperazione.Modifica, qs)
            Try
                myDB.Scrivi_Query(qs)
            Catch

            End Try
            myUbica = Nothing
        End If
        If TabellaUbicazione2.Articolo <> String.Empty Then
            myUbica = New Cls_Magazzino_Ubicazioni
            myUbica.Testa = TabellaUbicazione2
            myUbica.Inizializza_Scrittura(myDB, dati_movimento.Articolo, dati_movimento.Ubicazione2, Cls_Parametri_Magazzino.DEPO_PRIN, TipoOperazione.Modifica, qs)
            Try
                myDB.Scrivi_Query(qs)
            Catch

            End Try
            myUbica = Nothing
        End If


    End Sub

    Public Function Agg_Esi_su_Azione(ByVal diritto1_rovescio2%, ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$) As Boolean
        Dim sa As String

        For x% = 0 To Cls_Magazzino_Costanti.NMAX_AZIONI_CAUMAG_GENE - 1
            sa = azione.Substring(x, 1)
            If diritto1_rovescio2 = ROVESCIO Then
                Select Case sa
                    Case "+" : sa = "-"
                    Case "-" : sa = "+"
                End Select
            End If
            Select Case sa
                Case "+", "-"
                    Calcola_Nuovo_Valore_X(x + 1, quantita, importo, sa)
            End Select
        Next x

    End Function

    Public Function Agg_Esi_su_Azione_Specifica(ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$, ByVal campo%) As Boolean
        Select Case azione
            Case "+", "-"
                Calcola_Nuovo_Valore_X(campo, quantita, importo, azione)
        End Select

    End Function

    Public Function Agg_Esi_su_Azione_Scarti(ByVal diritto1_rovescio2%, ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$) As Boolean
        Dim sa As String
        If azione <> String.Empty Then
            For x% = 0 To Cls_Magazzino_Costanti.NMAX_AZIONI_CAUMAG_SCAR - 1
                sa = azione.Substring(x, 1)
                If diritto1_rovescio2 = ROVESCIO Then
                    Select Case sa
                        Case "+" : sa = "-"
                        Case "-" : sa = "+"
                    End Select
                End If
                Dim posizione_da_aggiornare%
                Select Case (x + 1)
                    Case 1 : posizione_da_aggiornare = Cls_Magazzino_Costanti.MAG_ScartiQ
                    Case 2 : posizione_da_aggiornare = Cls_Magazzino_Costanti.MAG_ScartiV
                    Case 3 : posizione_da_aggiornare = Cls_Magazzino_Costanti.MAG_ScartiQ
                End Select

                Select Case sa
                    Case "+" : Calcola_Nuovo_Valore_X(posizione_da_aggiornare, quantita, importo, sa)
                    Case "-" : Calcola_Nuovo_Valore_X(posizione_da_aggiornare, quantita, importo, sa)
                End Select

            Next x
        End If
    End Function

    Public Function Agg_Qta_Deposito_su_Azione(ByVal diritto1_rovescio2%, ByVal deposito$, ByVal part_arri%, ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$) As Boolean
        Dim sa As String

        For x% = 0 To Cls_Magazzino_Costanti.NMAX_AZIONI_CAUMAG_GENE - 1
            sa = azione.Substring(x, 1)
            If diritto1_rovescio2 = ROVESCIO Then
                Select Case sa
                    Case "+" : sa = "-"
                    Case "-" : sa = "+"
                End Select
            End If
            Select Case sa
                Case "+", "-"
                    If part_arri = 1 Then Calcola_Nuovo_Valore_X_Deposito_Partenza(x + 1, quantita, importo, sa) _
                        Else Calcola_Nuovo_Valore_X_Deposito_Arrivo(x + 1, quantita, importo, sa)
            End Select
        Next x

    End Function

    Public Function Agg_Qta_Ubicazione_su_Azione(ByVal diritto1_rovescio2%, ByVal ubicazione$, ByVal deposito$, ByVal part_arri%, ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$) As Boolean
        Dim sa As String


        sa = azione
        If diritto1_rovescio2 = ROVESCIO Then
            Select Case sa
                Case "+" : sa = "-"
                Case "-" : sa = "+"
            End Select
        End If
        Select Case sa
            Case "+", "-"
                If part_arri = 1 Then Calcola_Nuovo_Valore_X_Ubicazione_Partenza(quantita, importo, sa) _
                    Else Calcola_Nuovo_Valore_X_Ubicazione_Arrivo(quantita, importo, sa)
        End Select


    End Function

    Public Function Agg_Qta_Deposito_Produzione(ByVal deposito$, ByVal part_arri%, ByVal articolo$, ByVal quantita#, ByVal importo#, ByVal azione$, ByVal campo%) As Boolean
        Select Case azione
            Case "+"
                If part_arri = 1 Then Calcola_Nuovo_Valore_X_Deposito_Partenza(campo, quantita, importo, azione) _
                        Else Calcola_Nuovo_Valore_X_Deposito_Arrivo(campo, quantita, importo, azione)
            Case "-"
                If part_arri = 1 Then Calcola_Nuovo_Valore_X_Deposito_Partenza(campo, -quantita, -importo, azione) _
                        Else Calcola_Nuovo_Valore_X_Deposito_Arrivo(campo, -quantita, -importo, azione)
        End Select

    End Function

    Private Function Calcola_Nuovo_Valore_X(ByVal campo%, ByVal quantita#, ByVal importo#, ByVal segno$) As Double
        Dim new_qta As Double, new_imp As Double
        Dim ex_qta As Double, ex_imp As Double
        new_imp = 0 : new_qta = 0 : ex_imp = 0 : ex_qta = 0
        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : ex_qta = TabellaSaldi.EsisteIQ
            Case Cls_Magazzino_Costanti.MAG_EsisteIV : ex_imp = TabellaSaldi.EsisteIV
            Case Cls_Magazzino_Costanti.MAG_OrdCliIQ : ex_qta = TabellaSaldi.OrdCliIQ
            Case Cls_Magazzino_Costanti.MAG_OrdCliIV : ex_imp = TabellaSaldi.OrdCliIV
            Case Cls_Magazzino_Costanti.MAG_OrdForIQ : ex_qta = TabellaSaldi.OrdForIQ
            Case Cls_Magazzino_Costanti.MAG_OrdForIV : ex_imp = TabellaSaldi.OrdForIV
            Case Cls_Magazzino_Costanti.MAG_EsisteFQ : ex_qta = TabellaSaldi.EsisteFQ
            Case Cls_Magazzino_Costanti.MAG_EsisteFV : ex_imp = TabellaSaldi.EsisteFV
            Case Cls_Magazzino_Costanti.MAG_OrdCliFQ : ex_qta = TabellaSaldi.OrdCliFQ
            Case Cls_Magazzino_Costanti.MAG_OrdCliFV : ex_imp = TabellaSaldi.OrdCliFV
            Case Cls_Magazzino_Costanti.MAG_OrdForFQ : ex_qta = TabellaSaldi.OrdForFQ
            Case Cls_Magazzino_Costanti.MAG_OrdForFV : ex_imp = TabellaSaldi.OrdForFV
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : ex_qta = TabellaSaldi.EntratoQ
            Case Cls_Magazzino_Costanti.MAG_EntratoV : ex_imp = TabellaSaldi.EntratoV
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : ex_qta = TabellaSaldi.UscitoQ
            Case Cls_Magazzino_Costanti.MAG_UscitoV : ex_imp = TabellaSaldi.UscitoV
            Case Cls_Magazzino_Costanti.MAG_ResoCliQ : ex_qta = TabellaSaldi.ResoCliQ
            Case Cls_Magazzino_Costanti.MAG_ResoCliV : ex_imp = TabellaSaldi.ResoCliV
            Case Cls_Magazzino_Costanti.MAG_ResoForQ : ex_qta = TabellaSaldi.ResoForQ
            Case Cls_Magazzino_Costanti.MAG_ResoForV : ex_imp = TabellaSaldi.ResoForV
            Case Cls_Magazzino_Costanti.MAG_AcquistQ : ex_qta = TabellaSaldi.AcquistQ
            Case Cls_Magazzino_Costanti.MAG_AcquistV : ex_imp = TabellaSaldi.AcquistV
            Case Cls_Magazzino_Costanti.MAG_VendutoQ : ex_qta = TabellaSaldi.VendutoQ
            Case Cls_Magazzino_Costanti.MAG_VendutoV : ex_imp = TabellaSaldi.VendutoV
            Case Cls_Magazzino_Costanti.MAG_ScartiQ : ex_qta = TabellaSaldi.ScartiQ
            Case Cls_Magazzino_Costanti.MAG_ScartiV : ex_imp = TabellaSaldi.ScartiV
        End Select
        Select Case segno
            Case "+"
                new_qta = ex_qta + quantita
                new_imp = ex_imp + importo
            Case "-"
                new_qta = ex_qta - quantita
                new_imp = ex_imp - importo
        End Select

        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : TabellaSaldi.EsisteIQ = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_EsisteIV : TabellaSaldi.EsisteIV = new_imp
            Case Cls_Magazzino_Costanti.MAG_OrdCliIQ : TabellaSaldi.OrdCliIQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_OrdCliIV : TabellaSaldi.OrdCliIV = new_imp
            Case Cls_Magazzino_Costanti.MAG_OrdForIQ : TabellaSaldi.OrdForIQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_OrdForIV : TabellaSaldi.OrdForIV = new_imp
            Case Cls_Magazzino_Costanti.MAG_EsisteFQ : TabellaSaldi.EsisteFQ = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_EsisteFV : TabellaSaldi.EsisteFV = new_imp
            Case Cls_Magazzino_Costanti.MAG_OrdCliFQ : If new_qta < 0 Then new_qta = 0 : TabellaSaldi.OrdCliFQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_OrdCliFV : If new_imp < 0 Then new_imp = 0 : TabellaSaldi.OrdCliFV = new_imp
            Case Cls_Magazzino_Costanti.MAG_OrdForFQ : If new_qta < 0 Then new_qta = 0 : TabellaSaldi.OrdForFQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_OrdForFV : If new_imp < 0 Then new_imp = 0 : TabellaSaldi.OrdForFV = new_imp
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : TabellaSaldi.EntratoQ = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_EntratoV : TabellaSaldi.EntratoV = new_imp
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : TabellaSaldi.UscitoQ = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_UscitoV : TabellaSaldi.UscitoV = new_imp
            Case Cls_Magazzino_Costanti.MAG_ResoCliQ : TabellaSaldi.ResoCliQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_ResoCliV : TabellaSaldi.ResoCliV = new_imp
            Case Cls_Magazzino_Costanti.MAG_ResoForQ : TabellaSaldi.ResoForQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_ResoForV : TabellaSaldi.ResoForV = new_imp
            Case Cls_Magazzino_Costanti.MAG_AcquistQ : TabellaSaldi.AcquistQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_AcquistV : TabellaSaldi.AcquistV = new_imp
            Case Cls_Magazzino_Costanti.MAG_VendutoQ : TabellaSaldi.VendutoQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_VendutoV : TabellaSaldi.VendutoV = new_imp
            Case Cls_Magazzino_Costanti.MAG_ScartiQ : TabellaSaldi.ScartiQ = new_qta
            Case Cls_Magazzino_Costanti.MAG_ScartiV : TabellaSaldi.ScartiV = new_imp
        End Select
    End Function


    Private Function Calcola_Nuovo_Valore_X_Deposito_Arrivo(ByVal campo%, ByVal quantita#, ByVal importo#, ByVal segno$) As Double
        Dim new_qta As Double, new_imp As Double
        Dim ex_qta As Double, ex_imp As Double
        new_imp = 0 : new_qta = 0 : ex_imp = 0 : ex_qta = 0

        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : ex_qta = TabellaSaldiDepositoArrivo.QtaIniz
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : ex_qta = TabellaSaldiDepositoArrivo.QtaEntrata
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : ex_qta = TabellaSaldiDepositoArrivo.QtaUscita

        End Select
        Select Case segno
            Case "+"
                new_qta = ex_qta + quantita
                new_imp = ex_imp + importo
            Case "-"
                new_qta = ex_qta - quantita
                new_imp = ex_imp - importo
        End Select

        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : TabellaSaldiDepositoArrivo.QtaIniz = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : TabellaSaldiDepositoArrivo.QtaEntrata = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : TabellaSaldiDepositoArrivo.QtaUscita = Cls_GF.Arrotonda_Qta(new_qta, 5)
        End Select
    End Function

    Private Function Calcola_Nuovo_Valore_X_Deposito_Partenza(ByVal campo%, ByVal quantita#, ByVal importo#, ByVal segno$) As Double
        Dim new_qta As Double, new_imp As Double
        Dim ex_qta As Double, ex_imp As Double
        new_imp = 0 : new_qta = 0 : ex_imp = 0 : ex_qta = 0

        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : ex_qta = TabellaSaldiDepositoPartenza.QtaIniz
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : ex_qta = TabellaSaldiDepositoPartenza.QtaEntrata
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : ex_qta = TabellaSaldiDepositoPartenza.QtaUscita

        End Select
        Select Case segno
            Case "+"
                new_qta = ex_qta + quantita
                new_imp = ex_imp + importo
            Case "-"
                new_qta = ex_qta - quantita
                new_imp = ex_imp - importo
        End Select

        Select Case campo
            Case Cls_Magazzino_Costanti.MAG_EsisteIQ : TabellaSaldiDepositoPartenza.QtaIniz = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_EntratoQ : TabellaSaldiDepositoPartenza.QtaEntrata = Cls_GF.Arrotonda_Qta(new_qta, 5)
            Case Cls_Magazzino_Costanti.MAG_UscitoQ : TabellaSaldiDepositoPartenza.QtaUscita = Cls_GF.Arrotonda_Qta(new_qta, 5)
        End Select
    End Function

    Private Function Calcola_Nuovo_Valore_X_Ubicazione_Partenza(ByVal quantita#, ByVal importo#, ByVal segno$) As Double
        Dim new_qta As Double, new_imp As Double
        Dim ex_qta As Double, ex_imp As Double
        new_imp = 0 : new_qta = 0 : ex_imp = 0 : ex_qta = 0

        ex_qta = TabellaUbicazione1.Qta
        Select Case segno
            Case "+"
                new_qta = ex_qta + quantita
            Case "-"
                new_qta = ex_qta - quantita
        End Select
        TabellaUbicazione1.Qta = Cls_GF.Arrotonda_Qta(new_qta, 5)
    End Function

    Private Function Calcola_Nuovo_Valore_X_Ubicazione_Arrivo(ByVal quantita#, ByVal importo#, ByVal segno$) As Double
        Dim new_qta As Double, new_imp As Double
        Dim ex_qta As Double, ex_imp As Double
        new_imp = 0 : new_qta = 0 : ex_imp = 0 : ex_qta = 0

        ex_qta = TabellaUbicazione2.Qta
        Select Case segno
            Case "+"
                new_qta = ex_qta + quantita
            Case "-"
                new_qta = ex_qta - quantita
        End Select
        TabellaUbicazione2.Qta = Cls_GF.Arrotonda_Qta(new_qta, 5)
    End Function
End Class
