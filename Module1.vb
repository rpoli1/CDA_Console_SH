Imports System.Data.SqlClient

Module Module1
    Public Structure Str_Socio
        Public SocioID As String
        Public PoloID As String
        Public CodificaClientela As String
        Public FlagClientiAttivi As String
        Public FlagFornitoriAttivi As String
        Public FlagArticoliAttivi As String
        Public FattoreConversione As String
        Public FattoreConversioneListino As String
        Public CorrettoQxC As Boolean
        Public CorrettaCapacita As Boolean

    End Structure
    Public strlog As New System.Text.StringBuilder
    Public strlogSummary As New System.Text.StringBuilder
    Public AzioneDaEseguire As String = ""

    Sub Main()
        '  Globale_SH.TEst()
        Dim strTestata As New System.Text.StringBuilder
        strTestata.Length = 0
        strlog.Length = 0
        strlogSummary.Length = 0
        Dim nomelog As String = ""
        Dim nomelogSummary As String = ""
        Dim Default_Socio As New Globale_SH.Str_Socio
        Dim sqlX As String = ""
        Dim cnnTemp As New Data.SqlClient.SqlConnection
        Dim rs As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand
        Dim tbSoci(5, 1) As String
        Dim conta As Integer = 0
        Dim Comando As String = Microsoft.VisualBasic.Interaction.Command.ToUpper()
        Dim mSocioForzato As String = ""
        Dim mPeriodoForzato As String = ""

        Dim IsTest As Boolean = False
        '-- campi di controllo ricezione nuovi dati su tabelle MySql


        'Comando = "RICEZIONE|6/201803"
        If Comando.StartsWith("RICEZIONEFLUSSI") Then
            AzioneDaEseguire = "RICEZIONEFLUSSI"
            If Comando.Contains("|") Then
                If Comando.Contains("/") Then
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1, Comando.IndexOf("/") - 1 - Comando.IndexOf("|"))
                    mPeriodoForzato = Comando.Substring(Comando.IndexOf("/") + 1)
                Else
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1)
                    mPeriodoForzato = ""
                End If
            End If
            Comando = System.IO.Directory.GetCurrentDirectory()
            nomelogSummary = "SH_DWH_FLUSSI_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
            Globale_SH.gIsSmartHoreca = False
        ElseIf Comando.StartsWith("RICEZIONE") Then
            AzioneDaEseguire = "RICEZIONE"
            If Comando.Contains("|") Then
                If Comando.Contains("/") Then
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1, Comando.IndexOf("/") - 1 - Comando.IndexOf("|"))
                    mPeriodoForzato = Comando.Substring(Comando.IndexOf("/") + 1)
                Else
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1)
                    mPeriodoForzato = ""
                End If
            End If
            Comando = System.IO.Directory.GetCurrentDirectory()
            nomelogSummary = "SH_DWH_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
            Globale_SH.gIsSmartHoreca = True
        ElseIf Comando.StartsWith("STOCK") Then
            '' novembre 2022 -- gestione stock 
            AzioneDaEseguire = "STOCK"
            If Comando.Contains("|") Then
                If Comando.Contains("/") Then
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1, Comando.IndexOf("/") - 1 - Comando.IndexOf("|"))
                    mPeriodoForzato = Comando.Substring(Comando.IndexOf("/") + 1)
                Else
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1)
                    mPeriodoForzato = ""
                End If

            ElseIf Comando.Contains("_TEST") Then
                IsTest = True
            End If
            Comando = System.IO.Directory.GetCurrentDirectory()
            nomelogSummary = "SH_STOCK_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
            Globale_SH.gIsSmartHoreca = True
        ElseIf Comando.StartsWith("MARGINE") Then
            '' GEnnaio 2023 -- gestione costo medio per margine 
            AzioneDaEseguire = "MARGINE"
            If Comando.Contains("|") Then
                If Comando.Contains("/") Then
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1, Comando.IndexOf("/") - 1 - Comando.IndexOf("|"))
                    mPeriodoForzato = Comando.Substring(Comando.IndexOf("/") + 1)
                Else
                    mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1)
                    mPeriodoForzato = ""
                End If

            ElseIf Comando.Contains("_TEST") Then
                IsTest = True
            End If
            Comando = System.IO.Directory.GetCurrentDirectory()
            nomelogSummary = "SH_MARGINE_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
            Globale_SH.gIsSmartHoreca = True



        ElseIf Comando.StartsWith("INTEGRATION") Then
            AzioneDaEseguire = "INTEGRATION"
            If Comando.Contains("|") Then

                mSocioForzato = Comando.Substring(Comando.IndexOf("|") + 1)
                mPeriodoForzato = ""
            End If
            Comando = System.IO.Directory.GetCurrentDirectory() '' + "\" + Globale.ININAME
            nomelogSummary = "SH_INTEGRATION_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
        ElseIf Comando.StartsWith("ANALITYCS") Then
            AzioneDaEseguire = "ANALITYCS"
            'If Comando Is Nothing Or Comando.Trim = "" Then
            Comando = System.IO.Directory.GetCurrentDirectory() '' + "\" + Globale.ININAME
            nomelogSummary = "SH_ANALITYCS_" & Format(Now, "yyyy-MM-dd") & "_" & Format(Now, "HHmmss") & ".log"
        End If

        Globale_SH.StringaDiConnessione = My.Settings.LocalConnection ' My.MySettings.LocalConnection
        Globale_SH.StringaDiConnessioneMySql = My.Settings.MysqlConnection


        Globale_SH.linguaggioAttivo = Globale_SH.LinguaggioDefault
        Globale_SH.GetSetupSH()
        Globale_SH.GetSetupDWH()

        strlog.Append("------------------------------ ").Append(Now.ToString).Append(" ------------------------------").Append(vbCrLf)
        strlog.Append(Now.ToString).Append(Space(5)).Append("- Selezione Soci SH - ")
        ' Dim mId_Log As Integer = Globale_SH.CercaUltimo("LOG_SH")
        '' controllo clienti/vendite
        sqlX = ""
        '' giugno 2018 - auto flussi mensili WH
        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
            sqlX = ""
            sqlX &= " select distinct" & vbCrLf

            sqlX &= " 	TC_Soci.TC_Soci_Codice," & vbCrLf
            sqlX &= " 	isnull(TC_Soci.TC_Soci_SH_Db_Name,TC_Soci_Ragione_Sociale) as TC_Soci_SH_Db_Name," & vbCrLf
            sqlX &= " 	isnull(TC_Soci.TC_Soci_SH_Posizione_Categoria,1) as TC_Soci_SH_Posizione_Categoria," & vbCrLf
            sqlX &= " 	isnull(TC_Soci.TC_Soci_SH_Gestionale,'X') as TC_Soci_SH_Gestionale," & vbCrLf  '' B=Bollicine D=dibe
            sqlX &= " 	TC_Soci.TC_Soci_Polo," & vbCrLf
            sqlX &= " 	TC_Soci_Tipo_Categoria_Cliente" & vbCrLf
            ' settembre 2018 - nuovo parametro da tc_soci - SuperUser_Attivi
            sqlX &= " 	,TC_Soci_SuperUser_Attivi" & vbCrLf
            '
            sqlX &= " FROM TC_Soci" & vbCrLf
            sqlX &= " 	inner join " & vbCrLf
            sqlX &= " 		(SELECT  TC_Soci_Codice" & vbCrLf
            sqlX &= " 				,TC_Flussi_Periodo" & vbCrLf
            sqlX &= " 				,sum(TC_Flussi_Stato_Flusso) as stato" & vbCrLf
            sqlX &= " 		  FROM TC_Flussi" & vbCrLf
            If mPeriodoForzato <> "" Then
                sqlX &= " 			where TC_Flussi_Periodo=" & mPeriodoForzato & vbCrLf
            Else
                sqlX &= " 			where TC_Flussi_Periodo=" & CType(Year(DateAdd(DateInterval.Month, -1, Now)), String) & Month(DateAdd(DateInterval.Month, -1, Now)).ToString.PadLeft(2, "0") & vbCrLf
            End If
            ''    sqlX &= " 			where TC_Flussi_Periodo_Riferimento=" & CType(Year(DateAdd(DateInterval.Month, -1, Now)), String) & Month(DateAdd(DateInterval.Month, -1, Now)).ToString.PadLeft(2, "0") & vbCrLf
            '' sqlX &= " 			and TC_Flussi.TC_Soci_Codice in(009)"
            sqlX &= " 		  group by TC_Soci_Codice" & vbCrLf
            sqlX &= " 			  ,TC_Flussi_Periodo" & vbCrLf

            '' prod
            sqlX &= " 			  having sum(TC_Flussi_Stato_Flusso)=5000 " & vbCrLf
            sqlX &= " 			  ) flussi " & vbCrLf
            sqlX &= " 	on tc_soci.TC_Soci_Codice = flussi.TC_Soci_Codice  " & vbCrLf
            sqlX &= " where isnull(TC_Soci_SH,0)=0 and isnull(TC_Soci_WH_20,0)=1 and tc_soci.TC_Soci_Socio_Attivo=1 " & vbCrLf

            ''test
            ''sqlX &= " and tc_soci.TC_Soci_Codice=8"
        Else
            sqlX &= " SELECT *" & vbCrLf
            '' luglio 2022 -- eseguo LP per ultimo -
            sqlX &= " ,case when tc_soci_codice=68 then 'XXXX LP' else tc_soci_ragione_sociale end ordine" & vbCrLf
            sqlX &= " FROM [TC_Soci]" & vbCrLf
            ''
            '' ottobre 2017 -  solo se la fase è ricezione testo anche il campo db_name
            ''                 serve per i giri iniziali di avvio dei soci.
            ''
            sqlX &= "  Where " & vbCrLf
            '' If AzioneDaEseguire = "RICEZIONE" Or AzioneDaEseguire = "ANALITYCS" Or AzioneDaEseguire = "STOCK" Or AzioneDaEseguire = "MARGINE" Then
            sqlX &= "   [TC_Soci_SH]=2 and" & vbCrLf
            '' End If
            sqlX &= "   isnull(TC_Soci_SH_Db_Name,'')<>''" & vbCrLf


            ''''  test
            'mSocioForzato = "24"


            If mSocioForzato <> "" Then
                sqlX &= "   and TC_Soci_codice='" & mSocioForzato.Trim & "'" & vbCrLf
                strlog.Append(Now.ToString).Append(Space(5)).Append("Forzatura socio " & mSocioForzato)

            End If
            'sqlX &= " ,case when tc_soci_codice=68 then 'X LP' else tc_soci_ragione_sociale end ordine" & vbCrLf
            sqlX &= "   order by case when tc_soci_codice=68 then 'XXXX LP' else tc_soci_ragione_sociale end " & vbCrLf
        End If
        '' metto in tabella i dati che servono per il loop sui soci SH
        Try
            Using cnnTemp
                cnnTemp.ConnectionString = Globale_SH.StringaDiConnessione
                cnnTemp.Open()
                rsCommand.CommandText = sqlX
                rsCommand.Connection = cnnTemp
                rs = rsCommand.ExecuteReader()
                While rs.Read
                    conta += 1
                    ReDim Preserve tbSoci(5, conta)
                    tbSoci(0, conta - 1) = rs("TC_Soci_Codice")
                    tbSoci(1, conta - 1) = rs("TC_Soci_SH_Db_Name").ToString.ToLower
                    tbSoci(2, conta - 1) = rs("TC_Soci_SH_Posizione_Categoria")
                    tbSoci(3, conta - 1) = rs("TC_Soci_SH_Gestionale")              '' B=Bollicine D=dibe
                    tbSoci(4, conta - 1) = rs("TC_Soci_Polo")
                    tbSoci(5, conta - 1) = rs("TC_Soci_Tipo_Categoria_Cliente")

                End While
                rs.Close()
            End Using
            strlog.Append("OK").Append(vbCrLf)
            If conta = 0 Then   ' non ci sono soci da elab
                strlog.Append(Now.ToString).Append(Space(5)).Append("NESSUN SOCIO DA ELABORARE")
                ScriviLogText(strlog, nomelogSummary)
                End
            End If
            Try

                '' calcolo il periodo in elaborazione in base a che punto del mese sono
                '' da paramentrizzare.
                Dim mPeriododaElaborare As String = ""
                '' al momento il test viene fatto sul 5° giorno lavorativo del mese
                '' 29/10/2018 - inserito anche il 10° giorno 


                '' agosto 2019 - inserito check su parametro letto dalla tabella SH_Setup


                Dim mGorniLavorativi As Integer = 0     '' definisce in quale giorno lavorativo del mesein corso ci troviamo, utilizzato per i rigiri del mese precedente.
                Dim mDataGiornaliera As String
                Dim mShortElab As Boolean = False
                Dim ElaborazioneDettaglioOK As Boolean = False
                Dim mLimiteElaborazione As Integer = 0
                If AzioneDaEseguire = "MARGINE" Then
                    '' Gennaio 2023 -- gestione costi per calcolo margini - leggo le tabelle xxxx_staging.articolo_costo per valorizzare la tabella td_Costo_medio (contenete la data elaborazione) del DWH
                    '' logica : eseguito tutti i giorni - da definire la retention.  Ad ogni fine mese definire cquli dati scaricare su tw_costo_medio per avere il valore per periodo

                    '' dicembre 2023 - aggiunta colonna TC_Soci_Polo


                    strTestata.Append(strlog.ToString)


                    '' modificare la if per definire eventualmente su quali giorni eseguire l'elaborazione
                    If True Or IsTest Then

                        'If Now.Day < 6 Or IsTest Then
                        '
                        Dim strSottoTestata As New System.Text.StringBuilder

                        strSottoTestata.Length = 0

                        '' considero i primi 3 gg del mese come chiusura del mese precedente, in fase di consolidamento vedremo il da farsi


                        mPeriododaElaborare = CType(Year(DateAdd("d", -15, Now)), String) & Month(DateAdd("d", -3, Now)).ToString.PadLeft(2, "0")

                        '  mPeriododaElaborare = "201706"
                        strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente -> ").Append(mPeriododaElaborare).Append(vbCrLf)
                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente -> ").Append(mPeriododaElaborare).Append(vbCrLf)


                        For i As Integer = 0 To tbSoci.GetUpperBound(1) - 1
                            strlog.Length = 0
                            strlog.Append(strTestata.ToString)
                            strlog.Append(strSottoTestata.ToString)


                            strlog.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            strlogSummary.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            Console.Write("**** Socio : " & tbSoci(0, i).ToString & " " & tbSoci(1, i))
                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            Console.Write(vbCrLf)


                            If Globale_SH.CaricaDefaultSocio(Default_Socio, tbSoci(0, i)) Then
                                Dim mBloccaRicezione As Boolean = False
                                Dim mBloccaRicezione_0 As Boolean = False
                                Dim mProseguiRicezione As Boolean = True

                                Console.Write("1) Fase Elaborazione COSTO MEDIO - socio " & tbSoci(1, i))
                                Console.Write(vbCrLf)
                                strlog.Append(Now.ToString).Append(Space(5)).Append("Elaborazione COSTO MEDIO - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Fase Elaborazione COSTO MEDIO - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)

                                Console.Write(vbCrLf)


                                mProseguiRicezione = (Globale_SH.CaricaCostoMedio_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)



                                If mProseguiRicezione Then
                                    ' ElaborazioneDettaglioOK = True

                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Elaborazione COSTO MEDIO - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Fase Elaborazione COSTO MEDIO - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                Else
                                    '' errore eleaborazione
                                    ElaborazioneDettaglioOK = False
                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)

                                End If
                                Console.Write(vbCrLf)
                                Console.Write(vbCrLf)

                            Else
                                Console.Write(Now.ToString & Space(5) & "**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : " & tbSoci(1, i))
                                strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                Console.Write(vbCrLf)
                                Console.Write(vbCrLf)
                            End If

                            nomelog = tbSoci(0, i).ToString.Trim.PadLeft(3, "0") & "\" & nomelogSummary
                            ScriviLogText(strlog, nomelog, tbSoci(0, i).ToString.Trim.PadLeft(3, "0"))
                            strlog.Length = 0
                            'scarico comunque anche il file globale ma non lo azzero
                            ScriviLogText(strlogSummary, nomelogSummary,)

                        Next
                        '' al termine di tutti i scoci lancio l'update sui dati per valorizzare i campi dwh (articolo e fornitore)
                        strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Aggiornamento dati DWH").Append(vbCrLf)
                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Aggiornamento dati DWH").Append(vbCrLf)
                        Try

                            sqlX = ""
                            sqlX &= "update st" & vbCrLf
                            sqlX &= "	  set st.TC_Articoli_Codice = td.TC_Articoli_Codice" & vbCrLf
                            '' sqlX &= "	  st.tc_fornitori_codice = tc.TC_Fornitori_Codice" & vbCrLf
                            sqlX &= "From [td_costo_medio] st" & vbCrLf
                            sqlX &= "	  inner Join TD_Articoli td on" & vbCrLf
                            sqlX &= "         td.TC_Soci_Codice = st.TC_Soci_Codice" & vbCrLf
                            sqlX &= "		  And " & vbCrLf
                            sqlX &= "		  td.TI_Articoli_Codice = st.Ti_Articoli_Codice" & vbCrLf
                            sqlX &= "                            inner Join TC_Articoli tc on" & vbCrLf
                            sqlX &= "          td.TC_Articoli_Codice = tc.Tc_Articoli_Codice" & vbCrLf
                            sqlX &= "                            where st.TC_Articoli_Codice Is null" & vbCrLf
                            Using cnnTemp
                                cnnTemp.ConnectionString = Globale_SH.StringaDiConnessione
                                cnnTemp.Open()
                                rsCommand.CommandText = sqlX
                                rsCommand.Connection = cnnTemp
                                Dim records As Integer = rsCommand.ExecuteNonQuery()
                                strlog.Append(vbCrLf).Append("Records Aggiornati : ").Append(records.ToString).Append(vbCrLf)
                                strlogSummary.Append(vbCrLf).Append("Records Aggiornati : ").Append(records.ToString).Append(vbCrLf)
                                rs.Close()
                            End Using
                            strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Aggiornamento dati DWH").Append(vbCrLf)
                            strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Aggiornamento dati DWH").Append(vbCrLf)


                        Catch ex As Exception
                            strlog.Append("ERRORE AGGIORNAMENTO DATI ").Append(vbCrLf)
                            strlog.Append("*************************").Append(vbCrLf)
                            strlog.Append(ex.Message).Append(vbCrLf)
                            strlog.Append("*************************").Append(vbCrLf)

                            strlogSummary.Append("ERRORE AGGIORNAMENTO DATI ").Append(vbCrLf)
                            strlogSummary.Append("*************************").Append(vbCrLf)
                            strlogSummary.Append(ex.Message).Append(vbCrLf)
                            strlogSummary.Append("*************************").Append(vbCrLf)

                            'MsgBox(ex.Message)
                        End Try
                    Else
                        strlog.Append(Now.ToString).Append(Space(5)).Append("---- Nessuna Elaborazione - data non abilitata per il periodo").Append(vbCrLf)
                        ScriviLogText(strlog, nomelogSummary)
                        End
                    End If
                ElseIf AzioneDaEseguire = "STOCK" Then
                    '' novembre 2022 -- gestione stock - leggo le tabelle xxxx_staging.articolo_disponibilita pervalorizzare la tabella tw_stock del DWH
                    '' logica : eseguito solo nei giori dal 1 al 5 di ogni mese, se ci sono dati da leggere cancello la tw pria di ricaricare i dati

                    '' novembre 2023 -- Inserito in struttura il campo tc_polo per consentire analisi Microstrategy 


                    strTestata.Append(strlog.ToString)

                    If Now.Day < 6 Or IsTest Then
                        '
                        Dim strSottoTestata As New System.Text.StringBuilder

                        strSottoTestata.Length = 0


                        mPeriododaElaborare = CType(Year(DateAdd("d", -15, Now)), String) & Month(DateAdd("d", -15, Now)).ToString.PadLeft(2, "0")

                        '  mPeriododaElaborare = "201706"
                        strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente -> ").Append(mPeriododaElaborare).Append(vbCrLf)
                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente -> ").Append(mPeriododaElaborare).Append(vbCrLf)


                        For i As Integer = 0 To tbSoci.GetUpperBound(1) - 1
                            strlog.Length = 0
                            strlog.Append(strTestata.ToString)
                            strlog.Append(strSottoTestata.ToString)


                            strlog.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            strlogSummary.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            Console.Write("**** Socio : " & tbSoci(0, i).ToString & " " & tbSoci(1, i))
                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            Console.Write(vbCrLf)

                            '' giugno 2018 - controllo solo per giri SmartHoreca
                            '' sui flussi non serve perchè tratto solo quelli a stato rosso
                            '' (cosa succede se il mese prima non è stato chiuso?)

                            If Globale_SH.CaricaDefaultSocio(Default_Socio, tbSoci(0, i)) Then
                                Dim mBloccaRicezione As Boolean = False
                                Dim mBloccaRicezione_0 As Boolean = False
                                Dim mProseguiRicezione As Boolean = True

                                Console.Write("1) Fase Elaborazione STOCK - socio " & tbSoci(1, i))
                                Console.Write(vbCrLf)
                                strlog.Append(Now.ToString).Append(Space(5)).Append("Elaborazione STOCK - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Fase Elaborazione STOCK - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)

                                Console.Write(vbCrLf)


                                mProseguiRicezione = (Globale_SH.CaricaStock_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)



                                If mProseguiRicezione Then
                                    ' ElaborazioneDettaglioOK = True

                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Elaborazione STOCK - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Fase Elaborazione STOCK - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                Else
                                    '' errore eleaborazione
                                    ElaborazioneDettaglioOK = False
                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                    strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)

                                End If
                                Console.Write(vbCrLf)
                                Console.Write(vbCrLf)

                            Else
                                Console.Write(Now.ToString & Space(5) & "**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : " & tbSoci(1, i))
                                strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                Console.Write(vbCrLf)
                                Console.Write(vbCrLf)
                            End If

                            nomelog = tbSoci(0, i).ToString.Trim.PadLeft(3, "0") & "\" & nomelogSummary
                            ScriviLogText(strlog, nomelog, tbSoci(0, i).ToString.Trim.PadLeft(3, "0"))
                            strlog.Length = 0
                            'scarico comunque anche il file globale ma non lo azzero
                            ScriviLogText(strlogSummary, nomelogSummary,)

                        Next
                        '' al termine di tutti i scoci lancio l'update sui dati per valorizzare i campi dwh (articolo e fornitore)
                        strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Aggiornamento dati DWH").Append(vbCrLf)
                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Aggiornamento dati DWH").Append(vbCrLf)
                        Try

                            sqlX = ""
                            sqlX &= "update st" & vbCrLf
                            sqlX &= "	  set st.TC_Articoli_Codice = td.TC_Articoli_Codice," & vbCrLf
                            sqlX &= "	  st.tc_fornitori_codice = tc.TC_Fornitori_Codice" & vbCrLf
                            sqlX &= "From [TW_STOCK] st" & vbCrLf
                            sqlX &= "	  inner Join TD_Articoli td on" & vbCrLf
                            sqlX &= "         td.TC_Soci_Codice = st.TC_Soci_Codice" & vbCrLf
                            sqlX &= "		  And " & vbCrLf
                            sqlX &= "		  td.TI_Articoli_Codice = st.Ti_Articoli_Codice" & vbCrLf
                            sqlX &= "                            inner Join TC_Articoli tc on" & vbCrLf
                            sqlX &= "          td.TC_Articoli_Codice = tc.Tc_Articoli_Codice" & vbCrLf
                            sqlX &= "                            where st.TC_Articoli_Codice Is null" & vbCrLf
                            Using cnnTemp
                                cnnTemp.ConnectionString = Globale_SH.StringaDiConnessione
                                cnnTemp.Open()
                                rsCommand.CommandText = sqlX
                                rsCommand.Connection = cnnTemp
                                Dim records As Integer = rsCommand.ExecuteNonQuery()
                                strlog.Append(vbCrLf).Append("Records Aggiornati : ").Append(records.ToString).Append(vbCrLf)
                                strlogSummary.Append(vbCrLf).Append("Records Aggiornati : ").Append(records.ToString).Append(vbCrLf)
                                rs.Close()
                            End Using
                            strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Aggiornamento dati DWH").Append(vbCrLf)
                            strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Aggiornamento dati DWH").Append(vbCrLf)

                            '' pulizia dati ridondanti (giorni successivi al primo elaborato) per ognni articolo /socio
                            strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Pulizia dati DWH").Append(vbCrLf)
                            strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("INIZIO Pulizia dati DWH").Append(vbCrLf)
                            Try

                                sqlX = ""
                                sqlX &= "delete TW_STOCK" & vbCrLf
                                sqlX &= "FROM TW_STOCK" & vbCrLf
                                sqlX &= "	 left join" & vbCrLf
                                sqlX &= "		(SELECT   [TC_Soci_Codice]" & vbCrLf
                                sqlX &= "			  ,[TC_Soci_Polo]" & vbCrLf
                                sqlX &= "			  ,[TW_Stock_Periodo]" & vbCrLf
                                sqlX &= "			  ,[Ti_Articoli_Codice]" & vbCrLf
                                sqlX &= "			  ,min([TW_Stock_Data_Rilevazione]) TW_Stock_Data_Rilevazione" & vbCrLf
                                sqlX &= "		  FROM " & vbCrLf
                                sqlX &= "           TW_STOCK" & vbCrLf
                                sqlX &= "         where" & vbCrLf
                                sqlX &= "           TW_STOCK.TW_Stock_Periodo = " & mPeriododaElaborare & vbCrLf
                                sqlX &= "		  group by  [TC_Soci_Codice]" & vbCrLf
                                sqlX &= "			  ,[TC_Soci_Polo]" & vbCrLf
                                sqlX &= "			  ,[TW_Stock_Periodo]" & vbCrLf
                                sqlX &= "			  ,[Ti_Articoli_Codice]) minor " & vbCrLf
                                sqlX &= "	 on " & vbCrLf
                                sqlX &= "		minor.TC_Soci_Codice = TW_STOCK.TC_Soci_Codice" & vbCrLf
                                sqlX &= "		and" & vbCrLf
                                sqlX &= "		minor.TW_Stock_Periodo = TW_STOCK.TW_Stock_Periodo" & vbCrLf
                                sqlX &= "		and" & vbCrLf
                                sqlX &= "		minor.Ti_Articoli_Codice = TW_STOCK.Ti_Articoli_Codice" & vbCrLf
                                sqlX &= "		and" & vbCrLf
                                sqlX &= "		minor.TW_Stock_Data_Rilevazione = TW_STOCK.TW_Stock_Data_Rilevazione" & vbCrLf

                                sqlX &= "where   " & vbCrLf
                                sqlX &= "		TW_STOCK.TW_Stock_Periodo = " & mPeriododaElaborare & vbCrLf
                                sqlX &= "		and " & vbCrLf
                                sqlX &= "		minor.TW_Stock_Periodo is null" & vbCrLf
                                Using cnnTemp
                                    cnnTemp.ConnectionString = Globale_SH.StringaDiConnessione
                                    cnnTemp.Open()
                                    rsCommand.CommandText = sqlX
                                    rsCommand.Connection = cnnTemp
                                    Dim records As Integer = rsCommand.ExecuteNonQuery()
                                    strlog.Append(vbCrLf).Append("Records Cancellati : ").Append(records.ToString).Append(vbCrLf)
                                    strlogSummary.Append(vbCrLf).Append("Records Cancellati : ").Append(records.ToString).Append(vbCrLf)
                                    rs.Close()
                                End Using
                                strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Pulizia dati DWH").Append(vbCrLf)
                                strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("FINE Pulizia dati DWH").Append(vbCrLf)



                            Catch ex As Exception
                                strlog.Append("ERRORE PULIZIA DATI ").Append(vbCrLf)
                                strlog.Append("*************************").Append(vbCrLf)
                                strlog.Append(ex.Message).Append(vbCrLf)
                                strlog.Append("*************************").Append(vbCrLf)

                                strlogSummary.Append("ERRORE PULIZIA DATI ").Append(vbCrLf)
                                strlogSummary.Append("*************************").Append(vbCrLf)
                                strlogSummary.Append(ex.Message).Append(vbCrLf)
                                strlogSummary.Append("*************************").Append(vbCrLf)

                                'MsgBox(ex.Message)
                            End Try
                        Catch ex As Exception
                            strlog.Append("ERRORE AGGIORNAMENTO DATI ").Append(vbCrLf)
                            strlog.Append("*************************").Append(vbCrLf)
                            strlog.Append(ex.Message).Append(vbCrLf)
                            strlog.Append("*************************").Append(vbCrLf)

                            strlogSummary.Append("ERRORE AGGIORNAMENTO DATI ").Append(vbCrLf)
                            strlogSummary.Append("*************************").Append(vbCrLf)
                            strlogSummary.Append(ex.Message).Append(vbCrLf)
                            strlogSummary.Append("*************************").Append(vbCrLf)

                            'MsgBox(ex.Message)
                        End Try
                    Else
                        strlog.Append(Now.ToString).Append(Space(5)).Append("---- Nessuna Elaborazione - data non abilitata per il periodo").Append(vbCrLf)
                        ScriviLogText(strlog, nomelogSummary)
                        End
                    End If
                ElseIf AzioneDaEseguire = "RICEZIONE" Or AzioneDaEseguire = "RICEZIONEFLUSSI" Then

                    If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                        '' solo il mese precedente 
                        mLimiteElaborazione = 0
                    Else
                        If mPeriodoForzato.Trim <> "" Then
                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Esecuzione forzata periodo  - " & mPeriodoForzato).Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Esecuzione forzata periodo  - " & mPeriodoForzato).Append(vbCrLf)
                            mLimiteElaborazione = 0
                        Else
                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Verifica x elaborazione mese precedente  - ").Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Verifica x elaborazione mese precedente  - ").Append(vbCrLf)
                            If Globale_SH.gElaborazione_Mese_Precedente = 0 Then
                                strlog.Append(Now.ToString).Append(Space(5)).Append("* Elaborazione per il mese precedente NON ABILITATA SU SETUP *").Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Elaborazione per il mese precedente NON ABILITATA SU SETUP  *").Append(vbCrLf)
                                mLimiteElaborazione = 0
                            Else
                                If Globale_SH.gGiorni_Elaborazione_Mese_Precedente = "" Then
                                    strlog.Append(Now.ToString).Append(Space(5)).Append("* Nessun giorno lavorativo definito SU SETUP *").Append(vbCrLf)
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Nessun giorno lavorativo definito SU SETUP*").Append(vbCrLf)
                                    mLimiteElaborazione = 0
                                Else
                                    mLimiteElaborazione = 0
                                    For mIndice As Integer = 1 To Now.Day
                                        mDataGiornaliera = ((Now.Year * 100 + Now.Month) * 100 + mIndice).ToString
                                        If Not Globale_SH.IsHoliday(mDataGiornaliera) Then
                                            mGorniLavorativi += 1
                                        End If
                                    Next

                                    Dim mdateelab() As String = Globale_SH.gGiorni_Elaborazione_Mese_Precedente.Split("|")
                                    For i As Integer = 0 To mdateelab.GetUpperBound(0) '' - 1
                                        If mdateelab(i).ToString.Trim = mGorniLavorativi.ToString.Trim Then
                                            mLimiteElaborazione = 1
                                            If i > 1 Then  '' prima elaborazione sul mese precedente
                                                ' faccio elaborazione solo /acquisti e vendite non giro tutto comprese le anagrafiche (giro standard)
                                                mShortElab = True
                                            Else
                                                ' faccio elaborazione standard girando tutto comprese le anagrafiche (giro standard)
                                                mShortElab = False
                                            End If
                                            Exit For
                                        End If
                                    Next
                                End If
                            End If



                            'If Now.Day = 1 Then
                            '    mGorniLavorativi = 5
                            '    ' forzo l'elaborazione del mese precedente anche sul primo giorno del mese '
                            '    ' per non perdere i dati dell'ultimo giorno del mese precedente 
                            'Else
                            '    For mIndice As Integer = 1 To Now.Day
                            '        mDataGiornaliera = ((Now.Year * 100 + Now.Month) * 100 + mIndice).ToString
                            '        If Not Globale_SH.IsHoliday(mDataGiornaliera) Then
                            '            mGorniLavorativi += 1
                            '        End If
                            '    Next
                            'End If

                            ' '' 29/10/2018 - inserito anche il 10° giorno 

                            'If mGorniLavorativi = 5 Or mGorniLavorativi = 10 Then
                            '    mLimiteElaborazione = 1
                            'Else
                            '    strlog.Append(Now.ToString).Append(Space(5)).Append("* Nessuna Elaborazione per il mese precedente  *").Append(vbCrLf)
                            '    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Nessuna Elaborazione per il mese precedente  *").Append(vbCrLf)
                            '    mLimiteElaborazione = 0
                            'End If
                        End If
                    End If



                    strTestata.Append(strlog.ToString)
                    Dim strSottoTestata As New System.Text.StringBuilder
                    For mgiri As Integer = mLimiteElaborazione To 0 Step -1
                        strSottoTestata.Length = 0
                        If mGorniLavorativi = 1 And mgiri = 0 Then
                            '' esco dal ciclo for se sono sul primo giorno lavorativo
                            Exit For
                        End If
                        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then

                            If mPeriodoForzato.Trim <> "" Then
                                mPeriododaElaborare = mPeriodoForzato
                            Else
                                Dim mMeseprecedente = DateAdd(DateInterval.Month, -1, Now)
                                mPeriododaElaborare = CType(Year(mMeseprecedente), String) & Month(mMeseprecedente).ToString.PadLeft(2, "0")
                            End If
                            strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione Flussi Mese - ").Append(mPeriododaElaborare).Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione Flussi Mese - ").Append(mPeriododaElaborare).Append(vbCrLf)

                        Else
                            If mPeriodoForzato.Trim <> "" Then
                                mPeriododaElaborare = mPeriodoForzato
                            Else

                                If mgiri = 1 Then
                                    '' eseguo tutti i giri anche per il mese precedente
                                    mPeriododaElaborare = CType(Year(Now.AddDays(-Now.Day)), String) & Month(Now.AddDays(-Now.Day)).ToString.PadLeft(2, "0")
                                    strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- Esecuzione Elaborazione mese precedente  - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- Esecuzione Elaborazione mese precedente  - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    If mShortElab Then
                                        strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- SHORTELAB - NON GIRO LE ANAGRAFICHE  - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- SHORTELAB - NON GIRO LE ANAGRAFICHE   - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    Else
                                        strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- STANDARDELAB - GIRO ANCHE LE ANAGRAFICHE  - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- STANDARDELAB - GIRO ANCHE LE ANAGRAFICHE  - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    End If
                                Else
                                    mPeriododaElaborare = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")

                                    '  mPeriododaElaborare = "201706"
                                    strSottoTestata.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("---- INIZIO Elaborazione mese corrente - ").Append(mPeriododaElaborare).Append(vbCrLf)
                                    Globale_SH.attivaFlusso(mPeriododaElaborare)
                                    If Right(mPeriododaElaborare, 2) = "01" Then
                                        Dim mPeriodoAnno As String = mPeriododaElaborare
                                        For mm As Integer = 2 To 12
                                            mPeriodoAnno = Left(mPeriodoAnno, 4) & Right("00" & mm.ToString.Trim, 2)
                                            Globale_SH.attivaFlusso(mPeriodoAnno)
                                        Next
                                    End If
                                End If
                            End If
                        End If
                        For i As Integer = 0 To tbSoci.GetUpperBound(1) - 1
                            strlog.Length = 0
                            strlog.Append(strTestata.ToString)
                            strlog.Append(strSottoTestata.ToString)


                            strlog.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            strlogSummary.Append("**** Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                            Console.Write("**** Socio : " & tbSoci(0, i).ToString & " " & tbSoci(1, i))
                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Caricamento valori default").Append(vbCrLf)
                            Console.Write(vbCrLf)

                            '' giugno 2018 - controllo solo per giri SmartHoreca
                            '' sui flussi non serve perchè tratto solo quelli a stato rosso
                            '' (cosa succede se il mese prima non è stato chiuso?)

                            If Globale_SH.CaricaDefaultSocio(Default_Socio, tbSoci(0, i)) Then
                                Dim mBloccaRicezione As Boolean = False
                                Dim mBloccaRicezione_0 As Boolean = False
                                Dim mProseguiRicezione As Boolean = True

                                ''-- luglio 2022 - controllo daty mysql
                                '' solo se sono su giro mensile, non  lo faccio per i giri mese-1
                                If mPeriodoForzato.Trim = "" And mgiri = 0 And AzioneDaEseguire = "RICEZIONE" Then
                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Controllo Ultima Consegna   ")
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Controllo Ultima Consegna   ")
                                    Console.Write("==== Controllo Ultima Consegna    ")
                                    If Not Globale_SH.CheckDatiMysql(Default_Socio, tbSoci(0, i), tbSoci(1, i)) Then  '' leggo ultimi dati 
                                        strlog.Append(Space(5)).Append(" **** Consegne INVARIATE -- Possibile problema ***").Append(vbCrLf)
                                        strlogSummary.Append(Space(5)).Append(" **** Consegne INVARIATE -- Possibile problema ***").Append(vbCrLf)
                                        Console.Write(" **** Consegne INVARIATE -- Possibile problema ***")
                                        mProseguiRicezione = False

                                    Else
                                        strlog.Append(Space(5)).Append(" -- OK").Append(vbCrLf)
                                        strlogSummary.Append(Space(5)).Append(" -- OK").Append(vbCrLf)
                                        Console.Write("   OK ")
                                        mProseguiRicezione = True

                                    End If
                                    Console.Write(vbCrLf)
                                End If


                                If mProseguiRicezione Then

                                    Console.Write("1) Fase Elaborazione TI - socio " & tbSoci(1, i))
                                    Console.Write(vbCrLf)
                                    strlog.Append(Now.ToString).Append(Space(5)).Append("1) Fase Elaborazione TI - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("1) Fase Elaborazione TI - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                    ElaborazioneDettaglioOK = True


                                    '
                                    If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                        '' verifica esistenza flussi sulla cartella FTP
                                        strlog.Append(Now.ToString).Append(Space(5)).Append("* Controllo Esistenza FLUSSI *").Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Controllo Esistenza FLUSSI *").Append(vbCrLf)
                                        If Globale_SH.RicercaFlussi(Default_Socio, mPeriododaElaborare) Then
                                            'strlog.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                            'strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                            'mBloccaRicezione = Globale_SH.CheckBloccoElaborazioneGlobale(tbSoci(0, i), tbSoci(1, i), Default_Socio)
                                            mBloccaRicezione_0 = False
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("* FINE Controllo Esistenza FLUSSI *").Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* FINE Controllo Esistenza FLUSSI *").Append(vbCrLf)
                                        Else
                                            mBloccaRicezione_0 = True
                                            mBloccaRicezione = True
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("* FLUSSI NON PRESENTI*").Append(vbCrLf).Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* FLUSSI NON PRESENTI *").Append(vbCrLf).Append(vbCrLf)
                                        End If
                                        'Else
                                        '    strlog.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                        '    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                        '    mBloccaRicezione = Globale_SH.CheckBloccoElaborazioneGlobale(tbSoci(0, i), tbSoci(1, i), Default_Socio)
                                    End If
                                    '

                                    If Not mBloccaRicezione_0 Then
                                        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                            mBloccaRicezione = False
                                        Else
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("* Controllo Blocchi NON CORRETTI Elaborazioni Precedenti *").Append(vbCrLf)
                                            mBloccaRicezione = Globale_SH.CheckBloccoElaborazioneGlobale(tbSoci(0, i), tbSoci(1, i), Default_Socio)
                                        End If
                                    End If
                                    If Not mBloccaRicezione Then
                                        '' metto lo stato del periodo a Rosso.


                                        Globale_SH.SettaStatoFlussi(4, 1000, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                        Globale_SH.SettaStatoFlussi(5, 1000, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)

                                        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Clienti")
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Clienti")
                                            Console.Write(vbCrLf)
                                            Console.Write("==== Import dati Clienti")
                                            Console.Write(vbCrLf)
                                            mProseguiRicezione = (Globale_SH.CaricaCliente_DWH(Default_Socio, mPeriododaElaborare) = 0)
                                        Else
                                            If Math.Abs(DateDiff(DateInterval.Hour, Default_Socio.Last_Elab_Clienti_Storico, Now)) > 7 Then
                                                strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("==== Aggiornamento Storico Clienti").Append(vbCrLf)
                                                Console.Write("==== Aggiornamento Storico Clienti")
                                                Console.Write(vbCrLf)
                                                mProseguiRicezione = Globale_SH.AggiornaStoricoClienti(tbSoci(1, i), Default_Socio)
                                                If mProseguiRicezione Then
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Fine Aggiornamento Storico Clienti").Append(vbCrLf)
                                                    Console.Write("==== Fine Aggiornamento Storico Clienti")
                                                    '' aggiornamento clienti fatturazione
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Aggiornamento dati clienti fatturazione").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Aggiornamento dati clienti fatturazione").Append(vbCrLf)
                                                    Console.Write(vbCrLf)
                                                    Console.Write("==== Aggiornamento dati clienti fatturazione")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = (Globale_SH.CaricaClienteFatturazione_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), tbSoci(4, i)) = 0)
                                                    If mProseguiRicezione Then
                                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Fine  Aggiornamento dati clienti fatturazione").Append(vbCrLf)
                                                        Console.Write("==== Fine  Aggiornamento dati clienti fatturazione")
                                                        Console.Write(vbCrLf)
                                                    Else
                                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("***** ERRORE Aggiornamento clienti fatturazione *****").Append(vbCrLf)
                                                        Console.Write("***** ERRORE Aggiornamento clienti fatturazione ******")
                                                        Console.Write(vbCrLf)
                                                    End If
                                                Else
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("***** ERRORE Aggiornamento clienti fatturazione *****").Append(vbCrLf)
                                                    Console.Write("***** ERRORE Aggiornamento clienti fatturazione ******")
                                                    Console.Write(vbCrLf)
                                                End If
                                            End If

                                            If mProseguiRicezione Then
                                                If mgiri = 1 And mShortElab Then
                                                    '' non carico i dati cliente  sno sul mese precedente al giro successivo al primo forzato (es: 10. giorno dopo aver girato pieno al 5.)
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Clienti Mese precedente")
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Clienti Mese precedente")
                                                    Console.Write("==== NON ESEGUITO Import dati Clienti Mese precedente")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = True
                                                Else
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Clienti")
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Clienti")
                                                    Console.Write("==== Import dati Clienti")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = (Globale_SH.CaricaCliente_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(2, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)
                                                    '                                               (ByVal mIDSocio, dbSocio As String, PosizioneCategoria As Integer, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
                                                End If
                                            End If
                                        End If
                                        ' If Globale_SH.CaricaCliente_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(2, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                        If mProseguiRicezione Then
                                            ' ElaborazioneDettaglioOK = True
                                            Globale_SH.SettaStatoFlussi(1, 100, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                            strlog.Append(" ... OK").Append(vbCrLf)
                                            strlogSummary.Append(" ... OK").Append(vbCrLf)

                                            If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Fornitori")
                                                strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Fornitori")
                                                Console.Write("==== Import dati Fornitori")
                                                Console.Write(vbCrLf)
                                                mProseguiRicezione = (Globale_SH.CaricaFornitore_DWH(Default_Socio, mPeriododaElaborare) = 0)
                                            Else
                                                If mgiri = 1 And mShortElab Then
                                                    '' non carico i dati cliente  sno sul mese precedente al giro successivo al primo forzato (es: 10. giorno dopo aver girato pieno al 5.)
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Fornitori Mese precedente")
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Fornitori Mese precedente")
                                                    Console.Write("==== NON ESEGUITO Import dati Fornitori Mese precedente")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = True
                                                Else
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Fornitori")
                                                    strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Fornitori")
                                                    Console.Write("==== Import dati Fornitori")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = (Globale_SH.CaricaFornitore_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, tbSoci(4, i)) = 0)
                                                End If
                                            End If
                                            'If Globale_SH.CaricaFornitore_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                            If mProseguiRicezione Then
                                                'ElaborazioneDettaglioOK = True
                                                Globale_SH.SettaStatoFlussi(2, 100, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                strlog.Append(" ... OK").Append(vbCrLf)
                                                strlogSummary.Append(" ... OK").Append(vbCrLf)

                                                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Articoli")
                                                    strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Articoli")
                                                    Console.Write("==== Import dati Articoli")
                                                    Console.Write(vbCrLf)
                                                    mProseguiRicezione = (Globale_SH.CaricaArticoli_DWH(Default_Socio, mPeriododaElaborare) = 0)

                                                Else

                                                    If Math.Abs(DateDiff(DateInterval.Hour, Default_Socio.Last_Elab_Articoli_Storico, Now)) > 7 Then

                                                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("==== Aggiornamento Storico Articoli").Append(vbCrLf)
                                                        Console.Write("==== Aggiornamento Storico Articoli")
                                                        Console.Write(vbCrLf)
                                                        mProseguiRicezione = Globale_SH.AggiornaStoricoArticoli(tbSoci(1, i), Default_Socio)
                                                        If mProseguiRicezione Then
                                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Fine Aggiornamento Storico Articoli")
                                                            Console.Write("==== Fine Aggiornamento Storico Articoli")
                                                        Else
                                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("***** ERRORE Aggiornamento Storico Articoli *****").Append(vbCrLf)
                                                            Console.Write("***** ERRORE Aggiornamento Storico Articoli ******")
                                                        End If

                                                        Console.Write(vbCrLf)
                                                    Else
                                                        Console.Write("==== Nessun Aggiornamento Storico Articoli")
                                                        Console.Write(vbCrLf)
                                                    End If

                                                    If mProseguiRicezione Then
                                                        If mgiri = 1 And mShortElab Then
                                                            '' non carico i dati cliente  sno sul mese precedente al giro successivo al primo forzato (es: 10. giorno dopo aver girato pieno al 5.)
                                                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Articoli Mese precedente")
                                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== NON ESEGUITO Import dati Articoli Mese precedente")
                                                            Console.Write("==== NON ESEGUITO Import dati Articoli Mese precedente")
                                                            Console.Write(vbCrLf)
                                                            mProseguiRicezione = True
                                                        Else
                                                            strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Articoli")
                                                            strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Articoli")
                                                            Console.Write("==== Import dati Articoli")
                                                            Console.Write(vbCrLf)
                                                            mProseguiRicezione = (Globale_SH.CaricaArticoli_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)
                                                        End If

                                                    End If
                                                End If
                                                'If Globale_SH.CaricaArticoli_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                                If mProseguiRicezione Then
                                                    'ElaborazioneDettaglioOK = True
                                                    Globale_SH.SettaStatoFlussi(3, 100, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                    strlog.Append(" ... OK").Append(vbCrLf)

                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Vendite")
                                                    strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Vendite")
                                                    Console.Write("==== Import dati Vendite")
                                                    Console.Write(vbCrLf)
                                                    If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                        mProseguiRicezione = (Globale_SH.CaricaVendite_DWH(Default_Socio, mPeriododaElaborare) = 0)
                                                    Else
                                                        mProseguiRicezione = (Globale_SH.CaricaVendite_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)
                                                    End If
                                                    'If Globale_SH.CaricaVendite_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                                    If mProseguiRicezione Then
                                                        'ElaborazioneDettaglioOK = True
                                                        strlog.Append(" ... OK").Append(vbCrLf)
                                                        strlog.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Acquisti")
                                                        strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("==== Import dati Acquisti")
                                                        Globale_SH.SettaStatoFlussi(5, 100, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                        Console.Write("==== Import dati Acquisti")
                                                        Console.Write(vbCrLf)
                                                        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                            mProseguiRicezione = (Globale_SH.CaricaAcquisti_DWH(Default_Socio, mPeriododaElaborare) = 0)
                                                        Else
                                                            mProseguiRicezione = (Globale_SH.CaricaAcquisti_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0)
                                                        End If
                                                        'If Globale_SH.CaricaAcquisti_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                                        If mProseguiRicezione Then
                                                            ' ElaborazioneDettaglioOK = True
                                                            strlog.Append(" ... OK").Append(vbCrLf)
                                                            strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                            Globale_SH.SettaStatoFlussi(4, 100, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                        Else
                                                            ElaborazioneDettaglioOK = False
                                                            strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                            strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                                        End If 'Globale_SH.CaricaAcquisti_SH
                                                    Else
                                                        ElaborazioneDettaglioOK = False
                                                        strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                        strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                                    End If 'Globale_SH.CaricaVendite_SH
                                                Else
                                                    ElaborazioneDettaglioOK = False
                                                    strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                    strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                                End If 'Globale_SH.CaricaArticoli_SH
                                            Else
                                                ElaborazioneDettaglioOK = False
                                                strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                            End If 'Globale_SH.CaricaFornitore_SH
                                        Else
                                            ElaborazioneDettaglioOK = False
                                            strlog.Append(" ... ERRORE").Append(vbCrLf)
                                            strlogSummary.Append(" ... ERRORE").Append(vbCrLf)




                                        End If ' Globale_SH.CaricaCliente_SH
                                        ''----- Fase elaborazione dati TD --
                                        If ElaborazioneDettaglioOK Then
                                            Console.Write(vbCrLf)

                                            Console.Write("2) Fase Elaborazione TD - socio " & tbSoci(1, i))
                                            Console.Write(vbCrLf)
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("2) Fase Elaborazione TD - socio " & tbSoci(1, i)).Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("2) Fase Elaborazione TD - socio " & tbSoci(1, i)).Append(vbCrLf)
                                            'Dim OkClienti As Integer = 0
                                            'Dim OkArticoli As Integer = 0
                                            'Dim OkFornitori As Integer = 0
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Aggiornamento categorie ").Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Aggiornamento categorie ").Append(vbCrLf)

                                            ' giugno 2018 - forzatura aggiornmento codici categoria/agente
                                            Console.Write("- Aggiornamento categorie ")

                                            Dim mQuantiRecord As Integer = Globale_SH.GiraCategorie(Default_Socio, mPeriododaElaborare)
                                            strlog.Append(mQuantiRecord.ToString).Append(" Elementi aggiornati").Append(vbCrLf)
                                            Console.Write(mQuantiRecord.ToString & " Elementi aggiornati")
                                            Console.Write(vbCrLf)

                                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Clienti ")
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Clienti ")

                                            ' gennaio 2021 - differenziazione per SH / flussi
                                            If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                If Globale_SH.GiraClienti_Flussi(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) = 0 Then
                                                    strlog.Append(" ... OK").Append(vbCrLf)
                                                    strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                Else
                                                    strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                    strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                                End If

                                            Else
                                                If Globale_SH.GiraClienti_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) = 0 Then
                                                    strlog.Append(" ... OK").Append(vbCrLf)
                                                    strlogSummary.Append(" ... OK").Append(vbCrLf)
                                                Else
                                                    strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                    strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                                End If

                                            End If

                                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Fornitori ")
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Fornitori ")
                                            If Globale_SH.GiraFornitori_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) = 0 Then
                                                strlog.Append(" ... OK").Append(vbCrLf)
                                                strlogSummary.Append(" ... OK").Append(vbCrLf)
                                            Else
                                                strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                            End If
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("- Articoli ")
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("- Articoli ")
                                            If Globale_SH.GiraArticoli_SH(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) = 0 Then
                                                strlog.Append(" ... OK").Append(vbCrLf)
                                                strlogSummary.Append(" ... OK").Append(vbCrLf)
                                            Else
                                                strlog.Append(" ... ERRORE").Append(vbCrLf)
                                                strlogSummary.Append(" ... ERRORE").Append(vbCrLf)
                                            End If
                                            '' 1 agosto 2017. forzo comunque gli stati non bloccanti a passaggio a WH in modo che rimangano
                                            '' evidenziati solo gli stati da gestire

                                            '' forzatura stato = 0 per tutti gli stati non bloccanti
                                            ValidaBlocco(tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)

                                            '' fase di controllo per bloccare elaborazione

                                            If Not Globale_SH.CheckBloccoElaborazione(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) Then
                                                '' tutto ok scarico i dati

                                                '' mantengo sequenza stati come quella manuale
                                                Globale_SH.SettaStatoFlussi(1, 1, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(2, 1, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(3, 1, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(4, 1, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(5, 1, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Console.Write(vbCrLf)
                                                Console.Write(vbCrLf)
                                                Console.Write("3) Inizio Scarico dati su WH - socio " & tbSoci(1, i))
                                                Console.Write(vbCrLf)
                                                strlog.Append(Now.ToString).Append(Space(5)).Append("Inizio Scarico dati su WH ").Append(vbCrLf)
                                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Inizio Scarico dati su WH ").Append(vbCrLf)
                                                If Globale_SH.ScriviWH_20(tbSoci(0, i), tbSoci(1, i), mPeriododaElaborare, Default_Socio) Then
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("Fine Scarico dati su WH ").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Fine Scarico dati su WH ").Append(vbCrLf)
                                                Else
                                                    strlog.Append(Now.ToString).Append(Space(5)).Append("Fine Scarico dati su WH CON ERRORI ********").Append(vbCrLf)
                                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Fine Scarico dati su WH CON ERRORI ********").Append(vbCrLf)
                                                End If


                                            Else
                                                Globale_SH.SettaStatoFlussi(1, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(2, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(3, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(4, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                                Globale_SH.SettaStatoFlussi(5, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)

                                                Console.Write(Now.ToString & Space(5) & "**** Elaborazione Interrotta per anomalie dati. Socio : " & tbSoci(1, i))
                                                strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per anomalie dati. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per anomalie dati. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)

                                                Console.Write(vbCrLf)
                                                Console.Write(vbCrLf)
                                            End If


                                        Else


                                            strlog.Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                            strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("*** ERRORE ****").Append(vbCrLf)
                                            strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                                            If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                                Globale_SH.SendMail(strlog, AzioneDaEseguire)
                                            End If
                                        End If  'GiraClienti_SH
                                    Else
                                        If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                                            ' '' se l'errore è solo il secondo do il messaggio
                                            'If Not mBloccaRicezione_0 Then
                                            '    strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).tostring & " " &  tbSoci(1, i)).Append(vbCrLf)
                                            '    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).tostring & " " &  tbSoci(1, i)).Append(vbCrLf)
                                            'Else
                                            '    strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta  : ").Append(tbSoci(0, i).tostring & " " &  tbSoci(1, i)).Append(vbCrLf)
                                            '    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).tostring & " " &  tbSoci(1, i)).Append(vbCrLf)

                                            'End If
                                            'ElaborazioneDettaglioOK = False
                                        Else

                                            Globale_SH.SettaStatoFlussi(1, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                            Globale_SH.SettaStatoFlussi(2, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                            Globale_SH.SettaStatoFlussi(3, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                            Globale_SH.SettaStatoFlussi(4, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                            Globale_SH.SettaStatoFlussi(5, 10, tbSoci(0, i), tbSoci(4, i), mPeriododaElaborare)
                                        End If
                                        strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione Interrotta per errore Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                        ElaborazioneDettaglioOK = False



                                    End If ' Globale_SH.CaricaDefaultSocio Then


                                    '' aggiormaneto dati su TC_SOCI con ultima Conegna
                                    Try

                                        Dim Mysqlstr As String = ""
                                        Mysqlstr &= "update tc_soci " & vbCrLf
                                        Mysqlstr &= "set " & vbCrLf
                                        Mysqlstr &= "TC_Soci_SH_Last_Id_Consegna='" & Default_Socio.Last_Id_Consegna.ToString.Trim & "'," & vbCrLf
                                        Mysqlstr &= "TC_Soci_SH_Last_doc_trasporto_data='" & Default_Socio.Last_doc_trasporto_data.ToString.Trim & "'," & vbCrLf
                                        Mysqlstr &= "TC_Soci_SH_Last_data_consegna='" & Default_Socio.Last_data_consegna.ToString.Trim & "'" & vbCrLf
                                        Mysqlstr &= "where tc_soci_codice = " & Default_Socio.SocioID & vbCrLf
                                        Globale_SH.EseguiComando(Mysqlstr)
                                    Catch ex As Exception
                                        strlog.Append(Now.ToString).Append(Space(5)).Append("Errore Aggiornamento ultima consegna - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Errore Aggiornamento ultima consegna - socio " & tbSoci(0, i).ToString & " - " & tbSoci(1, i)).Append(vbCrLf)
                                    End Try

                                Else
                                    Console.Write(Now.ToString & Space(5) & "**** Elaborazione NON ESEGUITA per possibile MANCATO INVIO DATI. Socio : " & tbSoci(1, i))
                                    strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per possibile MANCATO INVIO DATI. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                    strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per possibile MANCATO INVIO DATI. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                    Console.Write(vbCrLf)
                                    Console.Write(vbCrLf)
                                    Globale_SH.SendMailMancataRicezioneSH(Default_Socio, tbSoci(1, i).ToString.Trim)
                                End If
                            Else
                                Console.Write(Now.ToString & Space(5) & "**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : " & tbSoci(1, i))
                                strlog.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("**** Elaborazione NON ESEGUITA per anomalie persistenti. Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf).Append(vbCrLf)

                                Console.Write(vbCrLf)
                                Console.Write(vbCrLf)
                            End If
                            '' se mgiri > 0 signifca che è in elaborazione il mese precedente (giorno 1-5-10),
                            '' scarto il primo giorno lavorativo del mese mentre nei giri successivi scarico i dati del costo da Td_Costo_Medio a TW_Costo_Medio
                            '' mediante la sp --> sp_Storicizza_Costo_Medio
                            If mgiri > 0 And mGorniLavorativi > 1 Then
                                Console.Write("STORICIZZAZIONE COSTO MEDIO - socio " & tbSoci(1, i))
                                Console.Write(vbCrLf)
                                strlog.Append(Now.ToString).Append(Space(5)).Append("STORICIZZAZIONE COSTO MEDIO socio " & tbSoci(1, i)).Append(vbCrLf)
                                strlogSummary.Append(Now.ToString).Append(Space(5)).Append("STORICIZZAZIONE COSTO MEDIO socio " & tbSoci(1, i)).Append(vbCrLf)
                                Dim connessione As New SqlClient.SqlConnection
                                Using connessione
                                    Dim rsCommandSP As New SqlClient.SqlCommand
                                    connessione.ConnectionString = Globale_SH.StringaDiConnessione

                                    connessione.Open()
                                    rsCommandSP.CommandText = "sp_Storicizza_Costo_Medio"
                                    rsCommandSP.CommandType = CommandType.StoredProcedure



                                    rsCommandSP.Parameters.AddWithValue("socio", tbSoci(0, i).Trim)
                                    rsCommandSP.Parameters.AddWithValue("periodoPar", mPeriododaElaborare.Trim)

                                    rsCommandSP.CommandTimeout = 0
                                    rsCommandSP.Connection = connessione
                                    Try
                                        rsCommandSP.ExecuteNonQuery()
                                        strlog.Append(Now.ToString).Append(Space(5)).Append("Fine STORICIZZAZIONE COSTO MEDIO socio " & tbSoci(1, i)).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("Fine STORICIZZAZIONE COSTO MEDIO socio " & tbSoci(1, i)).Append(vbCrLf)
                                    Catch ex As Exception
                                        strlog.Append(Now.ToString).Append(Space(5)).Append("*** ERRORE " & ex.Message.ToString).Append(vbCrLf)
                                        strlogSummary.Append(Now.ToString).Append(Space(5)).Append("*** ERRORE " & ex.Message.ToString).Append(vbCrLf)
                                        '' MsgBox(ex.Message.ToString)
                                    End Try
                                    rsCommandSP.Dispose()
                                End Using



                            End If
                            nomelog = tbSoci(0, i).ToString.Trim.PadLeft(3, "0") & "\" & nomelogSummary
                            ScriviLogText(strlog, nomelog, tbSoci(0, i).ToString.Trim.PadLeft(3, "0"))
                            strlog.Length = 0
                            'scarico comunque anche il file globale ma non lo azzero
                            ScriviLogText(strlogSummary, nomelogSummary)

                        Next


                    Next mgiri



                ElseIf AzioneDaEseguire = "INTEGRATION" Then
                    '' INTEGRATION
                    mPeriododaElaborare = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    strlog.Append(Now.ToString).Append(Space(5)).Append(">>>> INIZIO ELABORAZIONE <<<< ").Append(vbCrLf)

                    For i As Integer = 0 To tbSoci.GetUpperBound(1) - 1
                        strlog.Append(Now.ToString).Append(Space(5)).Append("     Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                        '' caricamento dei valori di configurazione del socio in elaborazione
                        strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento valori default ")
                        If Globale_SH.CaricaDefaultSocio(Default_Socio, tbSoci(0, i)) Then
                            strlog.Append("OK").Append(vbCrLf)
                            '' novembre 2021 - getione segnlazione immagini
                            If Globale_SH.Carica_Segnalazioni_Immagini_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                'strlog.Append("OK").Append(vbCrLf)
                            Else
                                strlog.Append("Errore").Append(vbCrLf)
                            End If ''Globale_SH.Carica_Social_Cliente_SH
                            strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento Tabella Agenti ").Append(vbCrLf)
                            If Globale_SH.Carica_Agenti_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i), Default_Socio) = 0 Then
                                ' strlog.Append("OK").Append(vbCrLf)
                            Else
                                strlog.Append("Errore").Append(vbCrLf)
                            End If ''lobale_SH.Carica_Social_Cliente_SH
                            strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento Dati Social Cliente ").Append(vbCrLf)
                            If Globale_SH.Carica_Social_Cliente_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                'strlog.Append("OK").Append(vbCrLf)
                            Else
                                strlog.Append("Errore").Append(vbCrLf)
                            End If ''Globale_SH.Carica_Social_Cliente_SH


                        End If ' Globale_SH.CaricaDefaultSocio Then
                    Next
                ElseIf AzioneDaEseguire = "ANALITYCS" Then
                    '' ANALITYCS
                    mPeriododaElaborare = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    strlog.Append(Now.ToString).Append(Space(5)).Append(">>>> INIZIO ELABORAZIONE <<<< ").Append(vbCrLf)

                    For i As Integer = 0 To tbSoci.GetUpperBound(1) - 1
                        strlog.Append(Now.ToString).Append(Space(5)).Append("     Socio : ").Append(tbSoci(0, i).ToString & " " & tbSoci(1, i)).Append(vbCrLf)
                        '' caricamento dei valori di configurazione del socio in elaborazione
                        strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento valori default ")
                        If Globale_SH.CaricaDefaultSocio(Default_Socio, tbSoci(0, i)) Then
                            strlog.Append("OK").Append(vbCrLf)
                            strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento Tabella Agenti ").Append(vbCrLf)
                            If Globale_SH.Carica_ANALITYCS_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare, tbSoci(4, i)) = 0 Then
                                ' strlog.Append("OK").Append(vbCrLf)
                            Else
                                strlog.Append("Errore").Append(vbCrLf)
                            End If ''lobale_SH.Carica_Social_Cliente_SH
                            'strlog.Append(Now.ToString).Append(Space(5)).Append("     Caricamento Dati Social Cliente ").Append(vbCrLf)
                            'If Globale_SH.Carica_Social_Cliente_SH(tbSoci(0, i), tbSoci(1, i), tbSoci(3, i), mPeriododaElaborare) = 0 Then
                            '    'strlog.Append("OK").Append(vbCrLf)
                            'Else
                            '    strlog.Append("Errore").Append(vbCrLf)
                            'End If ''Globale_SH.Carica_Social_Cliente_SH

                        End If ' Globale_SH.CaricaDefaultSocio Then
                    Next
                End If
            Catch ex As Exception
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)

                strlogSummary.Append("ERRORE").Append(vbCrLf)
                strlogSummary.Append("**********************").Append(vbCrLf)
                strlogSummary.Append(ex.Message).Append(vbCrLf)
                strlogSummary.Append("**********************").Append(vbCrLf)
                'MsgBox(ex.Message)
            End Try
        Catch ex As Exception
            '
            strlog.Append("ERRORE").Append(vbCrLf)
            strlog.Append("**********************").Append(vbCrLf)
            strlog.Append(ex.Message).Append(vbCrLf)
            strlog.Append("**********************").Append(vbCrLf)
            '
            strlogSummary.Append("ERRORE").Append(vbCrLf)
            strlogSummary.Append("**********************").Append(vbCrLf)
            strlogSummary.Append(ex.Message).Append(vbCrLf)
            strlogSummary.Append("**********************").Append(vbCrLf)
            'MsgBox(ex.Message)
        Finally
            If AzioneDaEseguire = "RICEZIONE" Or AzioneDaEseguire = "RICEZIONEFLUSSI" Or AzioneDaEseguire = "STOCK" Then
                ScriviLogText(strlogSummary, nomelogSummary)
            Else
                ScriviLogText(strlog, nomelogSummary)
            End If
        End Try
    End Sub
    Private Sub ValidaBlocco(ByVal socio As String, ByVal polo As String, ByVal periodoRiferimento As String)
        Dim strSql As String = ""
        Dim strSql20 As String = ""
        ' If TTipoFlussoDettaglio.Text.ToString.Trim = "1" Then
        '' clienti
        'strSql = "UPDATE TD_Clienti SET TD_Clienti_Stato = 0 " 'Where TC_Soci_Codice=" & TIDSocioDettaglio.Text.Trim & " AND TC_SOCI_POLO=" & lblPolo.Text & " AND TD_Clienti_Periodo=" & lblPeriodoRiferimento.Text.Trim & " " & CambiaFiltro()
        'strSql &= " FROM TD_Clienti " & vbCrLf
        'strSql &= "     inner join td_stato_clienti on " & vbCrLf
        'strSql &= "         td_stato_clienti.TD_Stato_Clienti_Codice = TD_Clienti.TD_Clienti_Stato" & vbCrLf
        'strSql &= " where " & vbCrLf
        'strSql &= "     TC_Soci_Codice= " & socio & vbCrLf
        'strSql &= "     and " & vbCrLf
        'strSql &= "     TD_Clienti_Periodo='" & periodoRiferimento & "'" & vbCrLf
        'strSql &= "     and " & vbCrLf
        'strSql &= "     td_stato_clienti.TD_Stato_Clienti_Blocco_SH=0" & vbCrLf

        '
        strSql20 = "UPDATE TD_Clienti_20 SET TD_Clienti_Stato = 0 " 'Where TC_Soci_Codice=" & TIDSocioDettaglio.Text.Trim & " AND TC_SOCI_POLO=" & lblPolo.Text & " AND TD_Clienti_Periodo=" & lblPeriodoRiferimento.Text.Trim & " " & CambiaFiltro()
        strSql20 &= " FROM TD_Clienti_20 " & vbCrLf
        strSql20 &= "     inner join td_stato_clienti on " & vbCrLf
        strSql20 &= "         td_stato_clienti.TD_Stato_Clienti_Codice = TD_Clienti_20.TD_Clienti_Stato" & vbCrLf
        strSql20 &= " where " & vbCrLf
        strSql20 &= "     TC_Soci_Codice= " & socio & vbCrLf
        strSql20 &= "     and " & vbCrLf
        strSql20 &= "     TD_Clienti_Periodo='" & periodoRiferimento & "'" & vbCrLf
        strSql20 &= "     and " & vbCrLf
        strSql20 &= "     td_stato_clienti.TD_Stato_Clienti_Blocco_SH=0" & vbCrLf

        '   Globale_SH.EseguiComandoScalarMultiplo(strSql.Trim & strSql20.Trim)
        Globale_SH.EseguiComando(strSql20.Trim)
        ' articoli
        strSql = "UPDATE TD_Articoli " & vbCrLf
        strSql &= " SET TD_Articoli_Stato = 0 " & vbCrLf
        strSql &= " FROM TD_Articoli " & vbCrLf
        strSql &= "     inner join TD_Stato_Articoli on " & vbCrLf
        strSql &= "         TD_Stato_Articoli.TD_Stato_Articoli_Codice = TD_Articoli.TD_Articoli_Stato" & vbCrLf
        strSql &= " where " & vbCrLf
        strSql &= "     TC_Soci_Codice= " & socio & vbCrLf
        strSql &= "     and " & vbCrLf
        strSql &= "     TD_articoli_Periodo='" & periodoRiferimento & "'" & vbCrLf
        strSql &= "     and " & vbCrLf
        strSql &= "     TD_Stato_Articoli.TD_Stato_articoli_Blocco_SH=0" & vbCrLf


        Globale_SH.EseguiComando(strSql)

        strSql = " update TD_Fornitori " & vbCrLf
        strSql &= " SET TD_Fornitori_Stato = 0 " & vbCrLf
        strSql &= " FROM TD_Fornitori " & vbCrLf
        strSql &= "     inner join TD_Stato_Fornitori on " & vbCrLf
        strSql &= "         TD_Stato_Fornitori.TD_Stato_Fornitori_Codice = TD_Fornitori.TD_Fornitori_Stato" & vbCrLf
        strSql &= " where " & vbCrLf
        strSql &= "     TC_Soci_Codice= " & socio & vbCrLf
        strSql &= "     and " & vbCrLf
        strSql &= "     TI_Fornitori_Periodo='" & periodoRiferimento & "'" & vbCrLf
        strSql &= "     and " & vbCrLf
        strSql &= "     TD_Stato_Fornitori.TD_Stato_Fornitori_Blocco_SH=0" & vbCrLf
        Globale_SH.EseguiComando(strSql)
    End Sub
    Private Sub ScriviLogText(ByVal strlog As System.Text.StringBuilder, ByVal Nomefilelog As String, Optional ByVal socio As String = "")
        '   Dim file As System.IO.FileStream = Nothing

        '' uso il contenuto della variabile AzioneDaEseguire per definire la tipologia di log scaricato sulla tabella

        Dim mAppendiContenuto As Boolean = False
        Try
            If Not System.IO.Directory.Exists(Globale_SH.gPercorsoLogPath) Then
                System.IO.Directory.CreateDirectory(Globale_SH.gPercorsoLogPath)
            End If
            If socio <> "" Then
                '' scrittura del log per singolo socio
                mAppendiContenuto = True
                If Not System.IO.Directory.Exists(Globale_SH.gPercorsoLogPath & "\" & socio) Then
                    System.IO.Directory.CreateDirectory(Globale_SH.gPercorsoLogPath & "\" & socio)
                End If
            Else
                mAppendiContenuto = False
            End If
            Nomefilelog = Globale_SH.gPercorsoLogPath & "\" & Nomefilelog.Replace("\\", "\")
            Using writer As New System.IO.StreamWriter(Nomefilelog, mAppendiContenuto) 'True for append mode
                writer.Write(strlog.ToString)

            End Using

            'If Not Directory.Exists(Globale_SH.gPercorsoLogPath) Then
            '    Directory.CreateDirectory(Globale_SH.gPercorsoLogPath)
            'End If
            'If My.Computer.FileSystem.GetFiles(Globale.pathLog & "\", FileIO.SearchOption.SearchTopLevelOnly, Nomefilelog).Count = 0 Then
            '    file = System.IO.File.Create(Globale.pathLog & "\" & Nomefilelog)
            '    file.Close()
            'End If
            'My.Computer.FileSystem.WriteAllText(file.Name.ToString, strlog.ToString, True)
            'file.Close()
            'If AzioneDaEseguire = "SPEDIZIONE" Then
            '    Globale.WriteIniString(Globale.FILEINICOMPLETO, "LOG", "LastLogSend", Nomefilelog, True)
            'Else
            '    Globale.WriteIniString(Globale.FILEINICOMPLETO, "LOG", "LastLog", Nomefilelog, True)
            'End If

            'Else '' scrivo il log sulla root perchè non ho il percorso (parametro di lancio errato)
            ' '' do anche un messaggio di errore a video
            'If My.Computer.FileSystem.GetFiles("c:\", FileIO.SearchOption.SearchTopLevelOnly, "Errore_" & AzioneDaEseguire & ".LOG").Count = 0 Then
            '    file = System.IO.File.Create("C:\Errore_" & AzioneDaEseguire & ".LOG")
            '    file.Close()
            'End If
            'My.Computer.FileSystem.WriteAllText(file.Name.ToString, strlog.ToString, True)
            'file.Close()
            ''Call MsgBox("             ESECUZIONE PROCEDURA TERMINATA CON ERRORE." & vbCrLf & vbCrLf & _
            ''            strlog.ToString & vbCrLf & _
            ''            "IL FILE DI LOG E' STATO SCRITTO IN C:\Errore_" & AzioneDaEseguire & ".LOG", MsgBoxStyle.Critical, "GESTIONE FLUSSI")

        Catch ex As Exception
            ''Call MsgBox(Err.Description.ToString, MsgBoxStyle.Critical, "Agenti")
        End Try
    End Sub

End Module
