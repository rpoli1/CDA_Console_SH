Imports System.Net.Mail
Imports System.Text
Imports System.Data
Imports System.Data.OleDb
Imports System.Data.SqlClient
Imports System.Windows.Forms
Imports Newtonsoft.Json
Imports Ionic.Zip
Imports System.ComponentModel
'Codici Analytics:
'• AVC - Start visita
'• IVC - End visita
'• AGI - Apertura gestione incassi
'• ARD - Apertura raccolta dati
'• AAV - Accesso a volantino
'• ADA - Accesso dettaglio articolo
'• ASA - Accesso scheda articolo
'• ATM - Accesso tab multimedia articolo
'• MAC - Modifica al carrello dal dettaglio dell'articolo
'• TAS - Tentativo applicazione sconto

Public Class JSON_result_IVC
'{"idCliente":"50402755","tipoAnagraficaCliente":"C","idAgente":"3001","tipoVisita":"indeterminata","data":"2017-09-21 14:38:04",
'"flagVisitaEffettuata":1,"flagAltreAttivita":0,"causale":"","dataProssimaVisita":null,"nota":"","idFilialeAgente":"1","start":"2017-09-21 13:57:48",
'"end":"2017-09-21 14:38:04","durata":40,"flagEffettuatoIncasso":0,"flagEffettuatoOrdine":0,"type":"IVC"}

    Public idCliente As String
    Public tipoAnagraficaCliente As String
    Public idAgente As String
    Public tipoVisita As String
    Public data As Date
    Public flagVisitaEffettuata As String
    Public flagAltreAttivita As String
    Public causale As String
    Public dataProssimaVisita As Date
    Public nota As String
    Public idFilialeAgente As String
    Public start As Date
    Public fine As Date
    Public durata As Integer
    Public flagEffettuatoIncasso As Integer
    Public flagEffettuatoOrdine As Integer
    Public type As String
End Class

Public Class JSON_result_AVC
    '{"idCliente":"50402755","tipoAnagraficaCliente":"C","idAgente":"3001","tipoVisita":"indeterminata","start":"2017-09-21 13:57:49","type":"AVC"}
    Public idCliente As String
    Public tipoAnagraficaCliente As String
    Public idAgente As String
    Public tipoVisita As String
    Public start As Date
    Public type As String
End Class

Public Class JSON_result_AGI
    '{"idCliente":"50200199","tipoAnagraficaCliente":"C","idAgente":"3001","tipoVisita":"indeterminata","start":"2017-09-18 18:10:35","type":"AGI",
    '"indirizzo":"VIA TRIESTE,37","citta":"BIELLA","cap":"13900"}
    Public idCliente As String
    Public tipoAnagraficaCliente As String
    Public idAgente As String
    Public tipoVisita As String
    Public start As Date
    Public type As String
    Public indirizzo As String
    Public citta As String
    Public cap As String
End Class

Public Class JSON_result_ARD
    '{"idCliente":"50202295","tipoAnagraficaCliente":"C","idAgente":"3002","tipoVisita":"indeterminata","start":"2017-09-20 09:37:00",
    '"type":"ARD","indirizzo":"VIA SANDIGLIANO, 168","citta":"CANDELO","cap":"13878"}
    Public idCliente As String
    Public tipoAnagraficaCliente As String
    Public idAgente As String
    Public tipoVisita As String
    Public start As Date
    Public type As String
    Public indirizzo As String
    Public citta As String
    Public cap As String
End Class
Public Class JSON_result_AAV
    '{"idCliente":"015084","tipoAnagraficaCliente":"E","idAgente":"0003","tipoVisita":"indeterminata","start":"2017-09-26 15:44:10",
    '"indirizzo":"VIA TULLIO DANDOLO, 57","citta":"ADRO","cap":"25030","lat":null,"lon":null,"type":"AAV"}
    Public idCliente As String
    Public tipoAnagraficaCliente As String
    Public idAgente As String
    Public tipoVisita As String
    Public start As Date
    Public indirizzo As String
    Public citta As String
    Public cap As String
    Public lat As String
    Public lon As String
    Public type As String
End Class

Public Class JSON_result_ADA
    '{"type":"ADA","idAgente":"0003","idCliente":"014975","idArticolo":"BRE54","start":"2017-09-26 16:12:31"}
    Public type As String
    Public idAgente As String
    Public idCliente As String
    Public idArticolo As String
    Public start As Date
End Class

Public Class JSON_result_ASA
    '{"type":"ASA","idAgente":"0003","idCliente":"014975","idArticolo":"BRE54","start":"2017-09-26 16:12:24"}
    Public type As String
    Public idAgente As String
    Public idCliente As String
    Public idArticolo As String
    Public start As Date
End Class


Public Class JSON_result_ATM
    '{"type":"ATM","idAgente":"0003","idCliente":"014975","idArticolo":"ACQ75","start":"2017-09-26 16:10:24"}
    Public type As String
    Public idAgente As String
    Public idCliente As String
    Public idArticolo As String
    Public start As Date
End Class

Public Class JSON_result_MAC
    '{"type":"MAC","idAgente":"3004","idCliente":"50202286","idArticolo":"22146","start":"2017-09-26 18:54:23","actionArticle":"delete"}
    Public type As String
    Public idAgente As String
    Public idCliente As String
    Public idArticolo As String
    Public start As Date
    Public actionArticle As String
End Class

Public Class JSON_result_TAS
    '{"type":"MAC","idAgente":"3004","idCliente":"50202286","idArticolo":"22146","start":"2017-09-26 18:54:23","actionArticle":"delete"}
    Public type As String
    Public idAgente As String
    Public idCliente As String
    Public idArticolo As String
    Public start As Date
    Public actionArticle As String
End Class
Public Class Globale_SH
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
        Public Flag_WH_20 As Integer
        Public Last_Elab_Clienti_Storico As DateTime
        Public TC_Soci_SuperUser_Attivi As Integer
        Public Last_Elab_Articoli_Storico As DateTime
        '' campi controllo allineamento dati mysql -- luglio 2022
        Public Last_Id_Consegna As String
        Public Last_doc_trasporto_data As String
        Public Last_data_consegna As String

    End Structure
    ' dichiarazioni prese da form di elaorazione online 
    Public Const LinguaggioDefault As Integer = 0
    Public Shared linguaggioAttivo As Integer
    'Public Shared cnn1 As Data.SqlClient.SqlConnection '.SqlClient.SqlConnection 'Devart.Data.SQLite.SQLiteConnection  
    Public Shared cnntemp As Data.SqlClient.SqlConnection 'Data.SqlClient.SqlConnection 'Devart.Data.SQLite.SQLiteConnection 
    Public Shared StringaDiConnessione As String
    Public Shared StringaDiConnessioneRemota As String
    Public Shared pathLog As String

    Public Shared StringaDiConnessioneMySql As String
    Private mTipoElaborazione As Integer = 0
    '' vale 0 per default, viene messa=1 in fase di ricezione zip per poter
    '' effettuare il loop di preparazione alla normalizzazione (stato da giallo a grigio)
    '  Private messaggioStato100 As String = ""
    Private mcodiceStato As Integer = 0
    Private mDescrizioneStato As String = ""
    Private statoArticolo As Integer
    Public Shared _operationCanceled As Boolean
    Public Shared nFilesCompleted As Integer
    Public Shared totalEntriesToProcess As Integer
    Public Shared _backgroundWorker1 As System.ComponentModel.BackgroundWorker

    'Private tblTipo As System.Data.DataTable
    'Private rdrTipo As SqlClient.SqlDataReader
    Private mPrimoGiro As Boolean = False
    Private FilterField As Integer
    Private BottoneRicerca As Integer
    Private ActualAction As Integer

    Private PgmChiamante As String
    Private TipoTabella As String
    Private DbTable As String
    Private nometask As String
    Private TipoOperativita As String
    Private FaseAttuale As String

    Public Shared gPercorsoFileLocal As String = ""
    Public Shared gPercorsoFileRemote As String = ""
    Public Shared gPercorsoLogPath As String = ""

    '' Agosto 2019
    Public Shared gElaborazione_Mese_Precedente As Integer = 0
    Public Shared gGiorni_Elaborazione_Mese_Precedente As String = ""

    ' aprile 2018
    Public Shared gIsSmartHoreca As Boolean = True
    ' giugno 2018
    Public Shared gPercorsoFtp As String = ""
    Public Shared gPercorsoFtpPubblico As String = ""
    Public Shared Function CheckDatiMysql(ByRef Struttura_socio As Globale_SH.Str_Socio, ByVal mIDSocio As String, ByVal dbSocio As String) As Boolean
        CheckDatiMysql = True
        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql STAGING
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommand.Connection = mySqlConn
        Dim Mysqlstr As String = " Select * from consegna order by doc_trasporto_data desc,data_consegna desc,id_documento_consegna desc limit 1" & vbCrLf

        Using mySqlConn
            mySqlConn.Open()
            MysqlCommand.CommandText = Mysqlstr
            MysqlCommand.CommandTimeout = 0
            MysqlReader = MysqlCommand.ExecuteReader()
            While MysqlReader.Read()
                Try


                    If MysqlReader("id_documento_consegna").ToString.ToUpper.Trim = Struttura_socio.Last_Id_Consegna.ToString.ToUpper.Trim Then
                        '' non è cambiata la consegna - i dati non sono arrivati
                        CheckDatiMysql = False
                    Else
                        Struttura_socio.Last_Id_Consegna = MysqlReader("id_documento_consegna").ToString.Trim
                        Struttura_socio.Last_doc_trasporto_data = MysqlReader("doc_trasporto_data").ToString.Trim
                        Struttura_socio.Last_data_consegna = MysqlReader("data_consegna").ToString.Trim
                    End If
                Catch ex As Exception
                    strlog.Append(vbCrLf).Append("** errore (9) **  ").Append(ex.Message)
                    CheckDatiMysql = False

                    Console.Write(vbCrLf)
                    Console.Write(ex.Message)
                    Console.Write(vbCrLf)

                    Exit Function
                End Try
            End While
        End Using

    End Function

    Public Shared Sub TEst()


        Dim obj As JSON_result_AAV
        Dim pino As String = ""
        pino = "{""idCliente"":""015084"",""tipoAnagraficaCliente"":""E"",""idAgente"":""0003"",""tipoVisita"":""indeterminata"",""start"":""2017-09-26 15:44:10"",""indirizzo"":""VIA TULLIO DANDOLO, 57"",""type"":""AAV"",""citta"":""ADRO"",""cap"":""25030"",""lat"":null,""lon"":null}"
        obj = JsonConvert.DeserializeObject(Of JSON_result_AAV)(pino)

        MsgBox(obj.idCliente)
    End Sub
    Public Shared Function RicercaFlussi(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal PeriodoDaElaborare As String) As Boolean

        ricercaFlussi = False
        ' leggo i dati dal setup per sapere dove sono i files originali  su disco
        Dim PercorsoFtpPubblico As String = ""
        Dim PercorsoFtp As String = ""
        Dim cnn2 As New SqlClient.SqlConnection
        '   Dim rs As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand

        'Using cnn2
        '    cnn2.ConnectionString = Globale_SH.StringaDiConnessione
        '    cnn2.Open()
        '    rsCommand.Connection = cnn2

        '    rsCommand.CommandText = "SELECT top 1 TC_Setup_Percorso_FTP_Intranet,TC_Setup_Percorso_FTP_Pubblico_Intranet FROM TC_Setup"
        '    Try
        '        rs = rsCommand.ExecuteReader()
        '        While rs.Read()
        '            PercorsoFtp = rs("TC_Setup_Percorso_FTP_Intranet")
        '            PercorsoFtpPubblico = rs("TC_Setup_Percorso_FTP_Pubblico_Intranet")
        '        End While
        '        rs.Close()
        '    Catch ex As Exception
        '    End Try
        'End Using

        PercorsoFtp = Globale_SH.gPercorsoFtp
        PercorsoFtpPubblico = Globale_SH.gPercorsoFtpPubblico
        '' verifico l'esistenza del flusso e lo copio in locale
        Dim NomeFlusso As String
        NomeFlusso = "ARC" & Struttura_socio.SocioID.Trim.PadLeft(3, "0") & "_" & PeriodoDaElaborare & ".zip"

        Dim pathFTP As String = PercorsoFtpPubblico & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0") & "\" & NomeFlusso
        Dim path As String = PercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0") & "\" & NomeFlusso



        ''strlog.Append("Verifica esistenza Flusso FTP .... ").AppendLine()

        Dim fi As System.IO.FileInfo = New System.IO.FileInfo(pathFTP.Replace("\\", "\"))
        If fi.Exists = True Then
            Try
                If Not System.IO.Directory.Exists(PercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")) Then
                    System.IO.Directory.CreateDirectory(PercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0"))
                End If
                Console.Write("Flusso FTP Esistente... Inizio Copia ....  ")
                Console.Write(vbCrLf)
                strlog.Append(Now.ToString).Append(Space(5)).Append("Flusso FTP Esistente... Inizio Copia ....  ").AppendLine()
                System.IO.File.Copy(pathFTP, path, True)
                strlog.Append(Now.ToString).Append(Space(5)).Append("Copia .... Completata").AppendLine()
                Console.Write("Copia .... Completata ")
                Console.Write(vbCrLf)
            Catch ex As Exception
                strlog.AppendLine.Append("Errore in fase di copia flusso : ").Append(ex.Message)
                strlog.AppendLine.Append(" ****** FUNZIONE INTERROTTA ****** ").AppendLine()
                RicercaFlussi = False
                Exit Function
            End Try

        Else
            ricercaFlussi = False
            strlog.Append(Now.ToString).Append(Space(5)).Append("Il Flusso Richiesto NON esiste").AppendLine()
            Exit Function
        End If


        '' verifico l'esistenza del flusso copiato e spacchetto i valori per controllo


        fi = New System.IO.FileInfo(path.Replace("\\", "\"))
        If fi.Exists = True Then
            'LblTitolo1000.Text = ""
            'LblTitolo1000.Text = "creato il : " & fi.LastWriteTimeUtc.ToString & " - Dimensione : " & fi.Length
            ''''''PercorsoFtp += Right("0000" & CodiceSocio, 3)
            ''''''If (PercorsoFtp.EndsWith("\\") <> True) Then
            ''''''    PercorsoFtp += "\\"
            ''''''End If
            'TPErcorso.Text = path
            '' BtnEsegui1000.CommandArgument = path ''PercorsoFtp & NomeFlusso
            ' '' visualizzo i dati dello zip
            Try
                Using zip As ZipFile = ZipFile.Read(path)
                    Dim totalEntriesToProcess As Integer = zip.Entries.Count
                    If (zip.Entries.Count <= 0) Then
                        ' There are no items in the zip file
                        strlog.Append(Now.ToString).Append(Space(5)).Append("-- NON CI SONO FLUSSI NEL FILE ZIP --").AppendLine()
                        ricercaFlussi = False
                    Else
                        Try
                            For i As Integer = 0 To zip.Entries.Count - 1
                                strlog.Append(Now.ToString).Append(Space(5)).Append(zip.Item(i).FileName + "  [Dimensione : " + zip.Item(i).UncompressedSize.ToString + " ]").AppendLine()
                            Next
                            strlog.Append(Now.ToString).Append(Space(5)).Append("Controllo flussi OK").AppendLine()
                            ricercaFlussi = True
                            Try
                                If Not System.IO.File.Exists(path) Then
                                    strlog.AppendLine.Append("********************************************")
                                    strlog.AppendLine.Append("ARCHIVIO NON TROVATO. IMPOSSIBILE CONTINUARE")
                                    strlog.AppendLine.Append("********************************************")

                                    ' MessageBox.Show("ARCHIVIO NON TROVATO. IMPOSSIBILE CONTINUARE", "UNZIP FLUSSO", MessageBoxButtons.OK)
                                    ricercaFlussi = False
                                    Exit Function
                                End If


                                ' Dim Destination As String = percorso.Substring(0, InStr(UCase(percorso), "\ARC") - 1)
                                Dim Destination As String = path.Substring(0, InStr(UCase(path), "\ARC") - 1)
                                If Not String.IsNullOrEmpty(path) And _
                                Not String.IsNullOrEmpty(Destination) Then
                                    If Not System.IO.Directory.Exists(Destination) Then
                                        System.IO.Directory.CreateDirectory(Destination)
                                    End If
                                    'nFilesCompleted = 0
                                    '_operationCanceled = False
                                    'btnCancel.Enabled = True
                                    'btnUnzip.Enabled = False
                                    'btnZipBrowse.Enabled = False
                                    'btnExtractDirBrowse.Enabled = False
                                    'tbZipToOpen.Enabled = False
                                    'tbExtractDir.Enabled = False
                                    _operationCanceled = False
                                    KickoffExtract(path, Destination)
                                    'UnzipFileMx(percorso, Destination)
                                    While _backgroundWorker1.IsBusy
                                        Application.DoEvents()
                                    End While
                                End If
                                '''''''
                                If _operationCanceled Then
                                    ' MsgBox("OPERAZIONE INTERROTTA PER ERRORE", MsgBoxStyle.Critical, "ESTRAZIONE FLUSSI")
                                    RicercaFlussi = False
                                    Exit Function
                                End If

                            Catch ex As Exception

                            End Try
                        Catch ex As Exception
                            strlog.Append("**** Fase di Scansione Interrotta per ERRORE").AppendLine.Append(ex.Message).AppendLine()
                            'BtnEsegui1000.Enabled = False
                            ricercaFlussi = False
                        End Try
                    End If
                End Using
            Catch ex1 As Exception

            End Try
        Else
            ricercaFlussi = False
            strlog.Append("Il Flusso Richiesto NON esiste").AppendLine()
            ''BtnEsegui1000.CommandName = "EsciDaFase"
            ''BtnEsegui1000.CommandArgument = ""
            'BtnEsegui1000.Enabled = False
        End If
    End Function

    Public Shared Sub KickoffExtract(ByVal file As String, ByVal directory As String)
        Try


            ''  ZipList.Items.Add("Extracting...")
            Dim args(2) As String
            args(0) = file
            args(1) = directory
            _backgroundWorker1 = New System.ComponentModel.BackgroundWorker()
            _backgroundWorker1.WorkerSupportsCancellation = False
            _backgroundWorker1.WorkerReportsProgress = False
            AddHandler _backgroundWorker1.DoWork, New DoWorkEventHandler(AddressOf UnzipFile)
            _backgroundWorker1.RunWorkerAsync(args)
        Catch ex As Exception
            MsgBox("errore")
        End Try
    End Sub
    Public Shared Sub UnzipFile(ByVal sender As Object, ByVal e As DoWorkEventArgs)
        Dim extractCancelled As Boolean = False
        Dim args() As String = e.Argument
        Dim zipToRead As String = args(0)
        Dim extractDir As String = args(1)
        Dim tempFileName As String
        Dim tempFileNameNoDirectory As String
        _operationCanceled = False
        Try
            Using zip As ZipFile = ZipFile.Read(zipToRead)
                Dim ez As ZipEntry
                ' here, we extract every entry, but we could extract conditionally,
                ' based on entry name, size, date, checkbox status, etc.   
                ''  SetProgressBarMax(zip.Entries.Count)
                AddHandler zip.ExtractProgress, New EventHandler(Of ExtractProgressEventArgs)(AddressOf zip_ExtractProgress)
                For Each ez In zip
                    tempFileName = ez.FileName
                    tempFileNameNoDirectory = ez.FileName
                    '    ez.FileName = ez.FileName.Substring(ez.FileName.IndexOf("/") + 1)
                    'End While
                    If System.IO.File.Exists(extractDir & "\" & ez.FileName) Then
                        System.IO.File.Delete(extractDir & "\" & ez.FileName)
                    End If
                    ez.Extract(extractDir, ExtractExistingFileAction.OverwriteSilently)
                    If tempFileNameNoDirectory.Contains("/") Then
                        While tempFileNameNoDirectory.Contains("/")
                            tempFileNameNoDirectory = tempFileNameNoDirectory.Substring(tempFileNameNoDirectory.IndexOf("/") + 1)
                        End While
                        If System.IO.File.Exists(extractDir & "\" & tempFileNameNoDirectory) Then
                            System.IO.File.Delete(extractDir & "\" & tempFileNameNoDirectory)
                        End If
                        System.IO.File.Move(extractDir & "\" & tempFileName, extractDir & "\" & tempFileNameNoDirectory)
                        'ez.FileName = ez.FileName.Substring(ez.FileName.IndexOf("/") + 1)
                    End If
                Next

                'totalEntriesToProcess = zip.Entries.Count
                '' Dim entita() As String = zip.EntryFileNames
                'SetProgressBarMax(zip.Entries.Count)
                'AddHandler zip.ExtractProgress, New EventHandler(Of ExtractProgressEventArgs)(AddressOf Me.zip_ExtractProgress)
                'zip.ExtractAll(extractDir, Ionic.Zip.ExtractExistingFileAction.OverwriteSilently)
            End Using
        Catch ex1 As Exception
            strlog.AppendLine.Append("***********************************").AppendLine()
            strlog.Append(String.Format("There's been a problem extracting that zip file.  {0}", ex1.Message))
            strlog.AppendLine.Append("***********************************").AppendLine()
            _operationCanceled = True
        End Try
        'ResetUI()
    End Sub


    'Private Sub SetProgressBarMax(ByVal n As Integer)
    '    If ProgressBar1.InvokeRequired Then
    '        ProgressBar1.Invoke(New Action(Of Integer)(AddressOf SetProgressBarMax), New Object() {n})
    '    Else
    '        ProgressBar1.Value = 0
    '        ProgressBar1.Maximum = n
    '        ProgressBar1.Step = 1
    '    End If
    'End Sub

    Public Shared Sub zip_ExtractProgress(ByVal sender As Object, ByVal e As ExtractProgressEventArgs)
        If _operationCanceled Then
            e.Cancel = True
            Return
        End If

        If (e.EventType = Ionic.Zip.ZipProgressEventType.Extracting_AfterExtractEntry) Then
            ' StepEntryProgress(e)
        ElseIf (e.EventType = ZipProgressEventType.Extracting_BeforeExtractAll) Then
            '' do nothing
        End If
    End Sub


    'Private Sub StepEntryProgress(ByVal e As ExtractProgressEventArgs)
    '    If ProgressBar1.InvokeRequired Then
    '        ProgressBar1.Invoke(New ZipProgress(AddressOf StepEntryProgress), New Object() {e})
    '    Else
    '        ProgressBar1.PerformStep()
    '        System.Threading.Thread.Sleep(100)
    '        'set a label with status information
    '        nFilesCompleted = nFilesCompleted + 1
    '        LblStato1000.Text = String.Format("file {0} di {1} ...({2})", nFilesCompleted, totalEntriesToProcess, e.CurrentEntry.FileName)
    '        Me.Update()
    '    End If
    'End Sub
    Public Shared Sub GetSetupSH()
        Dim sql As String
        Dim rs As SqlClient.SqlDataReader 'Devart.Data.SQLite.SQLiteDataReader 
        Dim rsCommand As New SqlClient.SqlCommand 'Devart.Data.SQLite.SQLiteCommand 
        Dim cnn1 As New Data.SqlClient.SqlConnection
        Using cnn1
            cnn1.ConnectionString = StringaDiConnessione
            cnn1.Open()
            sql = ""
            sql &= " Select " & vbCrLf
            sql &= " isnull(SH_Setup_Image_Source_Path,'" & Environment.GetFolderPath(Environment.SpecialFolder.Desktop).ToString & "') as SourcePath" & vbCrLf
            sql &= " ,isnull(SH_Setup_Image_Destination_Path,'" & Environment.GetFolderPath(Environment.SpecialFolder.Desktop).ToString & "') as DestinationPath" & vbCrLf
            sql &= " ,isnull(SH_Setup_Log_Path,'" & Environment.GetFolderPath(Environment.SpecialFolder.Desktop).ToString & "') as Setup_Log_Path" & vbCrLf


            '' agosto 2019 - leggo anche i parametri giorni di rielaborazione mese precedente e flag elab mese precedente
            sql &= " ,isnull(SH_Elaborazione_Mese_Precedente,0)  as SH_Elaborazione_Mese_Precedente" & vbCrLf
            sql &= " ,isnull(SH_Giorni_Elaborazione_Mese_Precedente,'') as SH_Giorni_Elaborazione_Mese_Precedente" & vbCrLf

            'SH_Setup_Log_Path
            sql &= " from SH_Setup" & vbCrLf

            rsCommand.CommandText = sql
            rsCommand.Connection = cnn1
            rs = rsCommand.ExecuteReader()

            While rs.Read
                gPercorsoFileLocal = rs("SourcePath").ToString.Trim
                gPercorsoFileRemote = rs("DestinationPath").ToString.Trim
                gPercorsoLogPath = rs("Setup_Log_Path").ToString.Trim
                gElaborazione_Mese_Precedente = rs("SH_Elaborazione_Mese_Precedente")
                gGiorni_Elaborazione_Mese_Precedente = rs("SH_Giorni_Elaborazione_Mese_Precedente").ToString.Trim

            End While
            rs.Close()
        End Using
    End Sub
    Public Shared Sub GetSetupDWH()
        Dim sql As String
        Dim rs As SqlClient.SqlDataReader 'Devart.Data.SQLite.SQLiteDataReader 
        Dim rsCommand As New SqlClient.SqlCommand 'Devart.Data.SQLite.SQLiteCommand 
        Dim cnn1 As New Data.SqlClient.SqlConnection
        Using cnn1
            cnn1.ConnectionString = StringaDiConnessione
            cnn1.Open()
            sql = "SELECT top 1 TC_Setup_Percorso_FTP_Intranet,TC_Setup_Percorso_FTP_Pubblico_Intranet FROM TC_Setup"
            rsCommand.CommandText = sql
            rsCommand.Connection = cnn1
            rs = rsCommand.ExecuteReader()

            While rs.Read
                gPercorsoFtp = rs("TC_Setup_Percorso_FTP_Intranet")
                gPercorsoFtpPubblico = rs("TC_Setup_Percorso_FTP_Pubblico_Intranet")
            End While
            rs.Close()
        End Using
    End Sub
    '
    Public Shared Function Carica_Segnalazioni_Immagini_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        ''  interfaccia con db Mysql per portare sulla ti_clienti i dati anafrafici

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql INTEGRATION
        Dim UltimoScritto As String = CercaUltimo("SEGNALA_ARTICOLO" & "|" & mIDSocio.Trim)
        Dim ArticoloCDA As String

        Dim mySqlConnStg As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommandStg As New MySql.Data.MySqlClient.MySqlCommand
        '' Dim MysqlReaderStg As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConnStg.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")
        MysqlCommandStg.Connection = mySqlConnStg

        Dim cnStg As New SqlConnection
        cnStg.ConnectionString = StringaDiConnessione
        Dim sqlCommandStg As New SqlClient.SqlCommand
        Dim sqlstrStg As String = ""

        Dim sqlStgstrUpdate As String = ""


        Dim NumeroSkipStg As Integer = 0   '' numero elementi non esistenti su TD
        Dim NumeroSkipTWStg As Integer = 0 '' numero elementi non esistenti su tw
        Dim NumeroInsertStg As Integer = 0 '' totale elementi elaborati
        Dim actualupdateStg As Integer = 0

        Dim Mysqlstr As String = ""

       
        '' ****************************************
        Mysqlstr &= " select distinct" & vbCrLf
        Mysqlstr &= "  id_segnalazione," & vbCrLf
        Mysqlstr &= "  id_articolo," & vbCrLf
        Mysqlstr &= "  id_agente," & vbCrLf
        Mysqlstr &= "  data_segnalazione," & vbCrLf
        Mysqlstr &= " tipo_segnalazione " & vbCrLf

        Mysqlstr &= " from segnalazioni_immagini " & vbCrLf
        If UltimoScritto <> "" Then
            Mysqlstr &= " where data_segnalazione>'" & UltimoScritto & "'" & vbCrLf
        End If

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection

        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")
        MysqlCommand.Connection = mySqlConn


        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstrInsert As String = ""
        Dim sqlstrUpdate As String = ""
        Dim sqlstrUpdateTW As String = ""


        Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
        Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
        Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
        Dim actualupdate As Integer = 0

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        strlog.Append(Now.ToString).Append(Space(10)).Append("<<<< Elaborazione dati SEGNALAZIONE IMMAGINI >>>> ").Append(vbCrLf)
        Using cn
            cn.Open()
            Try
                Using mySqlConn
                    mySqlConn.Open()

                    Dim CliCodice As String = ""
                    Dim CliCodicePdc As String = ""

                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    While MysqlReader.Read()
                        System.Windows.Forms.Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            ArticoloCDA = CercaArticoloUfficialeCDA(MysqlReader("id_articolo").ToString, mIDSocio)

                            Application.DoEvents()
                            '' creo la query di update
                            sqlstrUpdate = "insert into SH_Segnalazione_Immagini (" & vbCrLf
                            'datariferimento
                            sqlstrUpdate &= " Sh_data_Segnalazione," & vbCrLf
                            sqlstrUpdate &= " TC_Soci_Codice," & vbCrLf
                            sqlstrUpdate &= " Sh_Codice_Agente," & vbCrLf
                            sqlstrUpdate &= " Sh_tipo_Segnalazione," & vbCrLf
                            sqlstrUpdate &= " TC_Articoli_Codice," & vbCrLf
                            sqlstrUpdate &= " TI_Articoli_Codice)" & vbCrLf
                            sqlstrUpdate &= " Values (" & vbCrLf
                            sqlstrUpdate &= "'" & Format(CDate(MysqlReader("data_segnalazione")), "yyyy-MM-dd HH:mm:ss").ToString.Trim & "'," & vbCrLf
                            sqlstrUpdate &= mIDSocio & "," & vbCrLf
                            sqlstrUpdate &= "'" & MysqlReader("id_agente").ToString.Trim & "'," & vbCrLf
                            Select Case MysqlReader("tipo_segnalazione").ToString.Trim
                                Case "O"
                                    sqlstrUpdate &= "'OBSOLETA'," & vbCrLf
                                Case "E"
                                    sqlstrUpdate &= "'ERRATA'," & vbCrLf
                                Case "M"
                                    sqlstrUpdate &= "'MANCANTE'," & vbCrLf
                                Case Else
                                    sqlstrUpdate &= "'RICHIESTA NON CODIFICATA'," & vbCrLf
                            End Select
                            sqlstrUpdate &= ArticoloCDA & "," & vbCrLf
                            sqlstrUpdate &= "'" & MysqlReader("id_articolo").ToString.Trim & "'" & vbCrLf


                            sqlstrUpdate &= " )"


                            sqlCommand.CommandText = sqlstrUpdate
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            actualupdate = sqlCommand.ExecuteNonQuery()

                            If actualupdate <> 0 Then
                                NumeroInsert += actualupdate

                            Else
                                NumeroSkip += 1
                            End If
                            sqlstrUpdate = ""
                            Application.DoEvents()
                        Catch ex As Exception
                            '   MsgBox(ex.Message)

                            strlog.Append(vbCrLf).Append("******ERRORE Dettaglio segnalazioni articoli ******").Append(vbCrLf)
                            strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                            strlog.Append(vbCrLf).Append("******  END ERRORE Dettaglio segnalazioni articoli ******").Append(vbCrLf)
                        End Try
                    End While
                    'If sqlstr.Trim <> "" Then
                    '    sqlCommand.CommandText = sqlstrInsert & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                    '    sqlCommand.CommandType = System.Data.CommandType.Text
                    '    sqlCommand.ExecuteNonQuery()
                    'End If
                End Using

                'sqlCommand.CommandType = System.Data.CommandType.Text
                'sqlCommand.ExecuteNonQuery()


            Catch ex As Exception

                Carica_Segnalazioni_Immagini_SH = Err.Number
                strlog.Append(vbCrLf).Append("****** START ERRORE ******").Append(vbCrLf)
                strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                strlog.Append(vbCrLf).Append("******  END ERRORE  ******").Append(vbCrLf)

            Finally
                strlog.Append(Space(19)).Append(Space(10)).Append("======= Sommario IMMAGINI ARTICOLI ======== ").Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Elaborati ").Append(NumeroInsert).Append(vbCrLf)
                strlog.Append(Now.ToString).Append(Space(10)).Append("====   Fine Elaborazione   ==== ").Append(vbCrLf).Append(vbCrLf)
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function
    Public Shared Function Carica_Social_Cliente_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        ''  interfaccia con db Mysql per portare sulla ti_clienti i dati anafrafici

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql INTEGRATION

        Dim mySqlConnStg As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommandStg As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReaderStg As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConnStg.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommandStg.Connection = mySqlConnStg

        Dim cnStg As New SqlConnection
        cnStg.ConnectionString = StringaDiConnessione
        Dim sqlCommandStg As New SqlClient.SqlCommand
        Dim sqlstrStg As String = ""
        'Dim sqlStgstrInsert As String = ""
        Dim sqlStgstrUpdate As String = ""
        Dim sqlStgstrUpdateTW As String = ""

        Dim NumeroSkipStg As Integer = 0   '' numero elementi non esistenti su TD
        Dim NumeroSkipTWStg As Integer = 0 '' numero elementi non esistenti su tw
        Dim NumeroInsertStg As Integer = 0 '' totale elementi elaborati
        Dim actualupdateStg As Integer = 0

        Dim Mysqlstr As String = ""

        '' gennaio 2020
        '' inserito giro per receipre i valori latitudine/longitudine in arrivo dal staging
        ''
        '' lasciato invariato il giro successivo
        Mysqlstr &= " select distinct" & vbCrLf
        Mysqlstr &= "  cliente.id_cliente," & vbCrLf
        Mysqlstr &= "  cliente.tipo_anagrafica_cliente," & vbCrLf
        Mysqlstr &= "  cliente.id_cliente_fatturazione cliente_fatturazione_id," & vbCrLf
        Mysqlstr &= "  cliente.id_agente," & vbCrLf
        Mysqlstr &= " ifnull(coordinata_x,0) coordinata_x," & vbCrLf
        Mysqlstr &= " ifnull(coordinata_y,0) coordinata_y " & vbCrLf
        Mysqlstr &= " from cliente_coordinate " & vbCrLf
        '' febbraio 2020 - modificata da inner a right per prendere tutti i clienti
        '' anche quando non ci sono coordinate impostate
        Mysqlstr &= "   right join cliente on" & vbCrLf
        Mysqlstr &= "   cliente_coordinate.id_cliente = cliente.id_cliente" & vbCrLf
        Mysqlstr &= "   and" & vbCrLf
        Mysqlstr &= "   cliente_coordinate.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf

        Mysqlstr &= " where " & vbCrLf

        '' febbraio 2020 - eliminata condizione. estraggo tutto ma aggiorno le coord solo se <>0. serve per aggiornare al volo 
        '' il codice agente

        'Mysqlstr &= "  coordinata_x is not null " & vbCrLf
        'Mysqlstr &= "  and  " & vbCrLf
        'Mysqlstr &= "  coordinata_y is not null " & vbCrLf
        'Mysqlstr &= "  and " & vbCrLf
        If Gestionale = "B" Then
            Mysqlstr &= "  cliente.tipo_anagrafica_cliente='E'" & vbCrLf
        ElseIf Gestionale = "D" Then
            Mysqlstr &= "  cliente.tipo_anagrafica_cliente<>'F'" & vbCrLf
        End If

        sqlCommandStg.Connection = cnStg
        strlog.Append(Now.ToString).Append(Space(10)).Append("<<<< Elaborazione dati cordinate da Staging>>>> ").Append(vbCrLf)
        Using cnStg
            cnStg.Open()
            '                                                             connessione aperta
            '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
            sqlCommandStg.CommandText = "BEGIN TRANSACTION"
            sqlCommandStg.CommandType = System.Data.CommandType.Text
            sqlCommandStg.ExecuteNonQuery()
            Try


                'Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
                'Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
                'Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
                'Dim actualupdate As Integer = 0
                ''Dim querytotale As String = ""

                Using mySqlConnStg
                    mySqlConnStg.Open()
                    'Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    Dim CliCodice As String = ""
                    Dim CliCodicePdc As String = ""

                    records = 0
                    MysqlCommandStg.CommandText = Mysqlstr

                    MysqlReaderStg = MysqlCommandStg.ExecuteReader()
                    While MysqlReaderStg.Read()
                        System.Windows.Forms.Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            If IsDBNull(MysqlReaderStg("cliente_fatturazione_id")) Then
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                CliCodice = MysqlReaderStg("id_cliente")
                                CliCodicePdc = MysqlReaderStg("id_cliente")
                            Else
                                ' sono sul pdc - valorizzo la coppia di dati
                                CliCodice = MysqlReaderStg("cliente_fatturazione_id")
                                CliCodicePdc = MysqlReaderStg("id_cliente")
                            End If

                            Application.DoEvents()
                            '' creo la query di update
                            sqlStgstrUpdate = "Update TD_Clienti_20 " & vbCrLf
                            sqlStgstrUpdate &= " Set" & vbCrLf
                            'datariferimento
                            '' febbraio 2020 - vedi nota su select
                            If MysqlReaderStg("coordinata_x") <> 0 And MysqlReaderStg("coordinata_y") <> 0 Then
                                sqlStgstrUpdate &= " TD_Clienti_X='" & MysqlReaderStg("coordinata_x").ToString & "'" & vbCrLf
                                sqlStgstrUpdate &= " ,"
                                sqlStgstrUpdate &= " TD_Clienti_Y='" & MysqlReaderStg("coordinata_y") & "'" & vbCrLf
                                sqlStgstrUpdate &= " ,"
                            End If
                            sqlStgstrUpdate &= " TI_Clienti_Agente='" & MysqlReaderStg("id_agente") & "'" & vbCrLf

                            sqlStgstrUpdate &= " where" & vbCrLf

                            sqlStgstrUpdate &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            sqlStgstrUpdate &= " and" & vbCrLf
                            sqlStgstrUpdate &= " TI_Clienti_Codice = '" & CliCodice & "'" & vbCrLf
                            sqlStgstrUpdate &= " and" & vbCrLf
                            sqlStgstrUpdate &= " TI_Clienti_Codice_Pdc = '" & CliCodicePdc & "'" & vbCrLf

                            '' update tw_clienti
                            sqlStgstrUpdateTW = "Update tw_clienti " & vbCrLf
                            sqlStgstrUpdateTW &= " Set" & vbCrLf

                            '' febbraio 2020 - vedi nota su select
                            If MysqlReaderStg("coordinata_x") <> 0 And MysqlReaderStg("coordinata_y") <> 0 Then
                                sqlStgstrUpdateTW &= " TW_Clienti_X='" & MysqlReaderStg("coordinata_x").ToString & "'" & vbCrLf
                                sqlStgstrUpdateTW &= " ,"
                                sqlStgstrUpdateTW &= " TW_Clienti_Y='" & MysqlReaderStg("coordinata_y") & "'" & vbCrLf
                                sqlStgstrUpdateTW &= " ,"
                            End If


                            sqlStgstrUpdateTW &= " TW_Clienti_Agente='" & MysqlReaderStg("id_agente") & "'" & vbCrLf
                            sqlStgstrUpdateTW &= " where" & vbCrLf

                            sqlStgstrUpdateTW &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            sqlStgstrUpdateTW &= " and" & vbCrLf
                            sqlStgstrUpdateTW &= " TI_Clienti_Codice = '" & CliCodice & "'" & vbCrLf
                            sqlStgstrUpdateTW &= " and" & vbCrLf
                            sqlStgstrUpdateTW &= " TI_Clienti_Codice_Pdc = '" & CliCodicePdc & "'" & vbCrLf

                            sqlCommandStg.CommandText = sqlStgstrUpdate
                            sqlCommandStg.CommandType = System.Data.CommandType.Text
                            actualupdateStg = sqlCommandStg.ExecuteNonQuery()

                            If actualupdateStg <> 0 Then
                                NumeroInsertStg += actualupdateStg
                                sqlCommandStg.CommandText = sqlStgstrUpdateTW
                                sqlCommandStg.CommandType = System.Data.CommandType.Text
                                actualupdateStg = sqlCommandStg.ExecuteNonQuery()
                                If actualupdateStg = 0 Then
                                    NumeroSkipTWStg += 1
                                End If
                            Else
                                NumeroSkipStg += 1
                            End If
                            sqlStgstrUpdate = ""
                            Application.DoEvents()
                        Catch ex As Exception
                            MsgBox(ex.Message)
                        End Try
                    End While

                End Using
                If recordsErrati <> 0 Then
                    sqlCommandStg.CommandText = "ROLLBACK TRANSACTION"
                    Carica_Social_Cliente_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommandStg.CommandText = "COMMIT TRANSACTION"
                    Carica_Social_Cliente_SH = 0
                End If
                sqlCommandStg.CommandType = System.Data.CommandType.Text
                sqlCommandStg.ExecuteNonQuery()


            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                Carica_Social_Cliente_SH = Err.Number
                strlog.Append(vbCrLf).Append("****** START ERRORE ******").Append(vbCrLf)
                strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                strlog.Append(vbCrLf).Append("******  END ERRORE  ******").Append(vbCrLf)
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommandStg.CommandText = "ROLLBACK TRANSACTION"
                sqlCommandStg.CommandType = System.Data.CommandType.Text
                sqlCommandStg.ExecuteNonQuery()
            Finally
                strlog.Append(Space(19)).Append(Space(10)).Append("======= Sommario Social======== ").Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Elaborati ").Append(NumeroInsertStg).Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TD  ").Append(NumeroSkipStg).Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TW  ").Append(NumeroSkipTWStg).Append(vbCrLf)
                strlog.Append(Now.ToString).Append(Space(10)).Append("====   Fine Elaborazione dati staging  ==== ").Append(vbCrLf).Append(vbCrLf)
            End Try
        End Using


        '' ****************************************

        Mysqlstr = " select " & vbCrLf
        Mysqlstr &= "   soggetto.id_soggetto," & vbCrLf
        Mysqlstr &= "   soggetto.id_cliente," & vbCrLf
        Mysqlstr &= "   soggetto.cliente_fatturazione_id," & vbCrLf
        Mysqlstr &= "   soggetto.tipo_anagrafica_cliente," & vbCrLf

        '' Aprile 2017 inserito codice Agente
        Mysqlstr &= "   soggetto.Agente_id," & vbCrLf
        ''

        Mysqlstr &= "   ifnull(soggetto.indirizzo_skype,'') as indirizzo_skype," & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.url_sito_web,'') as url_sito_web," & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.Pagina_facebook,'') as Pagina_facebook," & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.username_twitter,'') as username_twitter," & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.latitudine,0) as latitudine," & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.longitudine,0) as longitudine" & vbCrLf
        Mysqlstr &= " from (select soggetto.* " & vbCrLf
        Mysqlstr &= "       from soggetto" & vbCrLf
        Mysqlstr &= "           inner join (" & vbCrLf
        Mysqlstr &= "   			SELECT " & vbCrLf
        Mysqlstr &= "   				max(id_soggetto) as id_soggetto, id_cliente, cliente_fatturazione_id,tipo_anagrafica_cliente " & vbCrLf
        Mysqlstr &= "               FROM soggetto " & vbCrLf
        Mysqlstr &= "   			where " & vbCrLf
        If Gestionale = "B" Then
            Mysqlstr &= "                  tipo_anagrafica_cliente='E'" & vbCrLf
        ElseIf Gestionale = "D" Then
            Mysqlstr &= "                  tipo_anagrafica_cliente<>'F'" & vbCrLf
        End If
        Mysqlstr &= "               group by " & vbCrLf
        Mysqlstr &= "               id_cliente, cliente_fatturazione_id, tipo_anagrafica_cliente" & vbCrLf
        Mysqlstr &= "   			) ultimo " & vbCrLf
        Mysqlstr &= "           on soggetto.id_soggetto = ultimo.id_soggetto) soggetto" & vbCrLf
        Mysqlstr &= " inner join anagrafica_soggetto on " & vbCrLf
        Mysqlstr &= "   soggetto.id_cliente = anagrafica_soggetto.id_cliente and" & vbCrLf
        Mysqlstr &= "   ifnull(soggetto.cliente_fatturazione_id,'') = ifnull(anagrafica_soggetto.cliente_fatturazione_id,'') and " & vbCrLf
        Mysqlstr &= "   soggetto.tipo_anagrafica_cliente = anagrafica_soggetto.tipo_anagrafica_cliente" & vbCrLf
        Mysqlstr &= " Where " & vbCrLf
        If Gestionale = "B" Then
            Mysqlstr &= "   soggetto.tipo_anagrafica_cliente='E'" & vbCrLf
        ElseIf Gestionale = "D" Then
            Mysqlstr &= "   soggetto.tipo_anagrafica_cliente<>'F'" & vbCrLf
        End If
        ''
        '' febbraio 2020 - leggo tutto anche per dibe, serve per aggiornare il codice agente
        ''

        '' Aprile 2017 inserito codice Agente
        '' solo per bollicine NON faccio filtri, tratto sempre TUTTE le anagrafiche per reperire il codice Agente composto
        'If Gestionale = "D" Then
        '    Mysqlstr &= "   and" & vbCrLf
        '    Mysqlstr &= "   (" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.indirizzo_skype,'') <> ifnull(anagrafica_soggetto.indirizzo_skype,'') or" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.url_sito_web,'') <> ifnull(anagrafica_soggetto.url_sito_web,'') or" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.Pagina_facebook,'') <> ifnull(anagrafica_soggetto.Pagina_facebook,'') or" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.username_twitter,'') <> ifnull(anagrafica_soggetto.username_twitter,'') or" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.latitudine,'') <> ifnull(anagrafica_soggetto.latitudine,'') or" & vbCrLf
        '    Mysqlstr &= "   ifnull(soggetto.longitudine,'') <> ifnull(anagrafica_soggetto.longitudine,'')" & vbCrLf
        '    Mysqlstr &= "   )"
        'End If


        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")
        MysqlCommand.Connection = mySqlConn


        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstrInsert As String = ""
        Dim sqlstrUpdate As String = ""
        Dim sqlstrUpdateTW As String = ""


        Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
        Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
        Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
        Dim actualupdate As Integer = 0

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        strlog.Append(Now.ToString).Append(Space(10)).Append("<<<< Elaborazione dati integration >>>> ").Append(vbCrLf)
        Using cn
            cn.Open()
            '                                                             connessione aperta
            '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try


                'Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
                'Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
                'Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
                'Dim actualupdate As Integer = 0
                ''Dim querytotale As String = ""

                Using mySqlConn
                    mySqlConn.Open()
                    'Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    Dim CliCodice As String = ""
                    Dim CliCodicePdc As String = ""

                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    While MysqlReader.Read()
                        System.Windows.Forms.Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            If IsDBNull(MysqlReader("cliente_fatturazione_id")) Then
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                CliCodice = MysqlReader("id_cliente")
                                CliCodicePdc = MysqlReader("id_cliente")
                            Else
                                ' sono sul pdc - valorizzo la coppia di dati
                                CliCodice = MysqlReader("cliente_fatturazione_id")
                                CliCodicePdc = MysqlReader("id_cliente")
                            End If

                            Application.DoEvents()
                            '' creo la query di update
                            sqlstrUpdate = "Update TD_Clienti_20 " & vbCrLf
                            sqlstrUpdate &= " Set" & vbCrLf
                            'datariferimento
                            sqlstrUpdate &= " TD_Clienti_Periodo=" & datariferimento.ToString & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_X='" & MysqlReader("latitudine").ToString & "'" & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_Y='" & MysqlReader("longitudine") & "'" & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_Sito='" & MysqlReader("url_sito_web") & "'" & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_Facebook='" & MysqlReader("Pagina_facebook") & "'" & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_Skype='" & MysqlReader("indirizzo_skype") & "'" & vbCrLf
                            sqlstrUpdate &= " ,"
                            sqlstrUpdate &= " TD_Clienti_Twitter='" & MysqlReader("username_twitter") & "'" & vbCrLf


                            sqlstrUpdate &= " where" & vbCrLf

                            sqlstrUpdate &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            sqlstrUpdate &= " and" & vbCrLf
                            'sqlstrUpdate &= " TD_Clienti_Codice," & vbCrLf
                            'sqlstrUpdate &= " TD_Clienti_Codice_PDC," & vbCrLf
                            'sqlstrUpdate &= " TD_Clienti_Periodo," & vbCrLf
                            sqlstrUpdate &= " TI_Clienti_Codice = '" & CliCodice & "'" & vbCrLf
                            sqlstrUpdate &= " and" & vbCrLf
                            sqlstrUpdate &= " TI_Clienti_Codice_Pdc = '" & CliCodicePdc & "'" & vbCrLf

                            '' update tw_clienti
                            sqlstrUpdateTW = "Update tw_clienti " & vbCrLf
                            sqlstrUpdateTW &= " Set" & vbCrLf
                            sqlstrUpdateTW &= " TW_Clienti_X='" & MysqlReader("latitudine").ToString & "'" & vbCrLf
                            sqlstrUpdateTW &= " ,"
                            sqlstrUpdateTW &= " TW_Clienti_Y='" & MysqlReader("longitudine") & "'" & vbCrLf
                            sqlstrUpdateTW &= " ,"
                            sqlstrUpdateTW &= " TW_Clienti_Sito='" & MysqlReader("url_sito_web") & "'" & vbCrLf
                            sqlstrUpdateTW &= " ,"
                            sqlstrUpdateTW &= " TW_Clienti_Facebook='" & MysqlReader("Pagina_facebook") & "'" & vbCrLf
                            sqlstrUpdateTW &= " ,"
                            sqlstrUpdateTW &= " TW_Clienti_Skype='" & MysqlReader("indirizzo_skype") & "'" & vbCrLf
                            sqlstrUpdateTW &= " ,"
                            sqlstrUpdateTW &= " TW_Clienti_Twitter='" & MysqlReader("username_twitter") & "'" & vbCrLf

                            ''
                            sqlstrUpdateTW &= " where" & vbCrLf

                            sqlstrUpdateTW &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            sqlstrUpdateTW &= " and" & vbCrLf
                            sqlstrUpdateTW &= " TI_Clienti_Codice = '" & CliCodice & "'" & vbCrLf
                            sqlstrUpdateTW &= " and" & vbCrLf
                            sqlstrUpdateTW &= " TI_Clienti_Codice_Pdc = '" & CliCodicePdc & "'" & vbCrLf

                            sqlCommand.CommandText = sqlstrUpdate
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            actualupdate = sqlCommand.ExecuteNonQuery()

                            If actualupdate <> 0 Then
                                NumeroInsert += actualupdate
                                sqlCommand.CommandText = sqlstrUpdateTW
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                actualupdate = sqlCommand.ExecuteNonQuery()
                                If actualupdate = 0 Then
                                    NumeroSkipTW += 1
                                End If
                            Else
                                NumeroSkip += 1
                            End If
                            sqlstrUpdate = ""
                            Application.DoEvents()
                        Catch ex As Exception
                            MsgBox(ex.Message)
                        End Try
                    End While
                    'If sqlstr.Trim <> "" Then
                    '    sqlCommand.CommandText = sqlstrInsert & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                    '    sqlCommand.CommandType = System.Data.CommandType.Text
                    '    sqlCommand.ExecuteNonQuery()
                    'End If
                End Using
                If recordsErrati <> 0 Then
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    Carica_Social_Cliente_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    Carica_Social_Cliente_SH = 0
                End If
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()


            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                Carica_Social_Cliente_SH = Err.Number
                strlog.Append(vbCrLf).Append("****** START ERRORE ******").Append(vbCrLf)
                strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                strlog.Append(vbCrLf).Append("******  END ERRORE  ******").Append(vbCrLf)
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            Finally
                strlog.Append(Space(19)).Append(Space(10)).Append("======= Sommario Social======== ").Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Elaborati ").Append(NumeroInsert).Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TD  ").Append(NumeroSkip).Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TW  ").Append(NumeroSkipTW).Append(vbCrLf)
                strlog.Append(Now.ToString).Append(Space(10)).Append("====   Fine Elaborazione   ==== ").Append(vbCrLf).Append(vbCrLf)
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function
    Public Shared Function Carica_Agenti_SH(ByVal mIDSocio As String, _
                                            ByVal dbSocio As String, _
                                            ByVal Gestionale As String, _
                                            ByVal datariferimento As String, ByVal mIDPolo As String, _
                                            ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer

        '' interfaccia con db Mysql per valorizzare la tabella TW_Sicurezza_Utenti 
        '' a partire dalla tabella integration.anagrafica_agente
        '`id_agente`, 
        '`area_manager_id`, 
        '`nome`, 
        '`cognome`, 
        '`mail`, 
        '`margine_soglia`, 
        '`cda_agente_id`, 
        '`soglia_fido`, 
        '`filiale_competenza_id`

        ' [TC_Soci_Codice] 
        ',[TW_Clienti_Agente]
        ',[TW_Clienti_Area_Manager]
        ',[TW_Clienti_Agente_Utente]

        '' regole :
        '' se id_agente not null and area_manager_id is null  
        ''                          TW_Clienti_Agente = agente , TW_Clienti_Area_Manager=agente, TW_Clienti_Agente_Utente = agente

        '' se id_agente not null and area_manager_id NOT null 
        ''                  doppia scrittura
        ''                          TW_Clienti_Agente = agente , TW_Clienti_Area_Manager=agente, TW_Clienti_Agente_Utente = agente
        ''                          TW_Clienti_Agente = agente , TW_Clienti_Area_Manager=area_manager_id, TW_Clienti_Agente_Utente = area_manager_id

        '' NOTA 
        '' utente deve essere generato dalla concatenazione del codice socio + '.' + codice agente/am depurato della parte xx_ iniziale


        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql INTEGRATION
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        Dim Mysqlstr As String = ""
        '' maggio 2018 -  deiversificzione per Gestionale
        '' Bollicine usa Cliente_attivita_agente
        '' ErWin usa anagrafica_agente 

        '' settembre 2018 - inserito controllo per superagenti su bollicine, 
        ''se super_agenti sono attivi uso cliente_attivita_agente 

        If Gestionale = "B" And Struttura_socio.TC_Soci_SuperUser_Attivi = 1 Then

            mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
            'Mysqlstr &= "SELECT distinct " & vbCrLf
            'Mysqlstr &= "	cliente.id_agente id_agente_cliente, " & vbCrLf
            'Mysqlstr &= "    ifnull(cliente_attivita_agente.id_agente,cliente.id_agente) cliente_attivita_agente," & vbCrLf
            'Mysqlstr &= "    agente.cognome," & vbCrLf
            'Mysqlstr &= "    agente.nome" & vbCrLf
            'Mysqlstr &= "FROM " & vbCrLf
            'Mysqlstr &= "    cliente_attivita_agente " & vbCrLf
            'Mysqlstr &= "    right join cliente on" & vbCrLf
            'Mysqlstr &= "	    cliente.id_cliente = cliente_attivita_agente.id_cliente" & vbCrLf
            'Mysqlstr &= "       and " & vbCrLf
            'Mysqlstr &= "       cliente.tipo_anagrafica_cliente = cliente_attivita_agente.tipo_anagrafica_cliente" & vbCrLf
            'Mysqlstr &= "    inner join agente on " & vbCrLf
            'Mysqlstr &= "    	agente.id_agente = cliente.id_agente" & vbCrLf
            'Mysqlstr &= "    where cliente_attivita_agente.id_agente is not null" & vbCrLf

            'Mysqlstr &= "order by ifnull(cliente_attivita_agente.id_agente,cliente.id_agente),cliente.id_agente" & vbCrLf

            ' '' giugno 2019 - aggiunto in union l'accodamento della tabella anagrafica_agente
            'Mysqlstr &= "select  distinct tutto.* from"
            'Mysqlstr &= "	(SELECT distinct "
            'Mysqlstr &= "			ifnull(cliente_attivita_agente.id_agente,cliente.id_agente) AM," & vbCrLf '/* cliente_attivita_agente,*/"
            'Mysqlstr &= "			cliente.id_agente agente_cliente, " & vbCrLf
            'Mysqlstr &= "			agente.nome," & vbCrLf
            'Mysqlstr &= "			agente.cognome" & vbCrLf
            'Mysqlstr &= "		FROM cliente_attivita_agente " & vbCrLf
            'Mysqlstr &= "			inner join cliente on" & vbCrLf
            'Mysqlstr &= "				cliente.id_cliente = cliente_attivita_agente.id_cliente" & vbCrLf
            'Mysqlstr &= "			   and " & vbCrLf
            'Mysqlstr &= "			   cliente.tipo_anagrafica_cliente = cliente_attivita_agente.tipo_anagrafica_cliente" & vbCrLf
            'Mysqlstr &= "			inner join agente on " & vbCrLf
            'Mysqlstr &= "				agente.id_agente = cliente.id_agente" & vbCrLf
            'Mysqlstr &= "			where " & vbCrLf
            'Mysqlstr &= "			cliente_attivita_agente.id_agente is not null" & vbCrLf
            'Mysqlstr &= "		union " & vbCrLf
            'Mysqlstr &= "			select " & vbCrLf
            'Mysqlstr &= "				coalesce(id_area_manager,id_agente),id_agente, nome,cognome" & vbCrLf
            'Mysqlstr &= "			from agente" & vbCrLf
            'Mysqlstr &= "	 ) tutto" & vbCrLf
            'Mysqlstr &= "order by 1,2" & vbCrLf

            '' gennaio 2020 -- modifica radicale query per Bollicine con SuperAgenti
            '' verificato il numero di clienti non propri assegnati ad ogni agente, sono considerati super agenti 
            '' solo quelli a cui sono stati assegnati tutti. 

            Mysqlstr &= "select distinct tutto.* from" & vbCrLf
            Mysqlstr &= "		(SELECT distinct " & vbCrLf
            Mysqlstr &= "				conta_clienti_attivita_agente.agente_attivita_agente AM," & vbCrLf
            Mysqlstr &= "				conta_clienti_agente.agente_cliente," & vbCrLf
            Mysqlstr &= "				agente.nome," & vbCrLf
            Mysqlstr &= "				agente.cognome" & vbCrLf
            Mysqlstr &= "			FROM cliente_attivita_agente" & vbCrLf
            Mysqlstr &= "				inner join cliente on" & vbCrLf
            Mysqlstr &= "					cliente.id_cliente = cliente_attivita_agente.id_cliente" & vbCrLf
            Mysqlstr &= "				   and " & vbCrLf
            Mysqlstr &= "				   cliente.tipo_anagrafica_cliente = cliente_attivita_agente.tipo_anagrafica_cliente" & vbCrLf
            Mysqlstr &= "				inner join (select count(*) clienti_agente_cliente,cliente.id_agente agente_cliente" & vbCrLf
            Mysqlstr &= "							from cliente " & vbCrLf
            Mysqlstr &= "								inner join cliente_attivita_agente on" & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.id_cliente = cliente.id_cliente" & vbCrLf
            Mysqlstr &= "									and " & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf
            Mysqlstr &= "									and " & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.id_agente = cliente.id_agente" & vbCrLf
            Mysqlstr &= "							where cliente.id_agente is not null" & vbCrLf
            Mysqlstr &= "							group by cliente.id_agente) conta_clienti_agente on " & vbCrLf
            Mysqlstr &= "					cliente.id_agente = conta_clienti_agente.agente_cliente " & vbCrLf
            Mysqlstr &= "				inner join (select count(cliente.id_cliente) clienti_attivita_agente," & vbCrLf
            Mysqlstr &= "								cliente_attivita_agente.id_agente agente_attivita_agente," & vbCrLf
            Mysqlstr &= "								cliente.id_agente" & vbCrLf
            Mysqlstr &= "							from cliente_attivita_agente" & vbCrLf
            Mysqlstr &= "								 inner join cliente on" & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.id_cliente = cliente.id_cliente" & vbCrLf
            Mysqlstr &= "									and " & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.tipo_anagrafica_cliente  = cliente.tipo_anagrafica_cliente" & vbCrLf
            Mysqlstr &= "									and " & vbCrLf
            Mysqlstr &= "									cliente_attivita_agente.id_agente <> cliente.id_agente" & vbCrLf
            Mysqlstr &= "							where cliente_attivita_agente.id_agente is not null" & vbCrLf
            Mysqlstr &= "							group by cliente_attivita_agente.id_agente,cliente.id_agente) conta_clienti_attivita_agente on " & vbCrLf
            Mysqlstr &= "					cliente_attivita_agente.id_agente = conta_clienti_attivita_agente.agente_attivita_agente" & vbCrLf
            Mysqlstr &= "					and " & vbCrLf
            Mysqlstr &= "					cliente.id_agente = conta_clienti_attivita_agente.id_agente" & vbCrLf
            Mysqlstr &= "				inner join agente on " & vbCrLf
            Mysqlstr &= "					agente.id_agente = cliente.id_agente" & vbCrLf
            Mysqlstr &= "		    where" & vbCrLf
            Mysqlstr &= "			 	conta_clienti_attivita_agente.clienti_attivita_agente>=conta_clienti_agente.clienti_agente_cliente" & vbCrLf
            Mysqlstr &= "			union " & vbCrLf
            Mysqlstr &= "				select " & vbCrLf
            Mysqlstr &= "					coalesce(id_area_manager,agente.id_agente)," & vbCrLf
            Mysqlstr &= "					agente.id_agente, " & vbCrLf
            Mysqlstr &= "					nome," & vbCrLf
            Mysqlstr &= "					cognome" & vbCrLf
            Mysqlstr &= "				from agente  " & vbCrLf
            Mysqlstr &= "				inner join cliente on agente.id_agente = cliente.id_agente" & vbCrLf
            Mysqlstr &= "			union " & vbCrLf
            Mysqlstr &= "				select " & vbCrLf
            Mysqlstr &= "					agente.id_agente," & vbCrLf
            Mysqlstr &= "					agente.id_agente, " & vbCrLf
            Mysqlstr &= "					nome," & vbCrLf
            Mysqlstr &= "					cognome" & vbCrLf
            Mysqlstr &= "				from agente" & vbCrLf
            Mysqlstr &= "				inner join cliente on agente.id_agente = cliente.id_agente" & vbCrLf
            Mysqlstr &= "			 ) tutto" & vbCrLf
            Mysqlstr &= "			 order by 1,2" & vbCrLf

        ElseIf Gestionale = "D" Then
            '' giugno 2019 - differenziazione per il solo dibe
            mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
            Mysqlstr &= "select distinct tutto.* from" & vbCrLf
            Mysqlstr &= "		(" & vbCrLf
            Mysqlstr &= "        SELECT 	" & vbCrLf
            Mysqlstr &= "			agenti_clienti.id_agente as AM," & vbCrLf
            Mysqlstr &= "			cliente.id_agente as agente_cliente," & vbCrLf
            Mysqlstr &= "           agente.nome, agente.cognome" & vbCrLf
            Mysqlstr &= "		FROM agenti_clienti " & vbCrLf
            Mysqlstr &= "			inner join cliente on " & vbCrLf
            Mysqlstr &= "				agenti_clienti.id_cliente = cliente.id_cliente " & vbCrLf
            Mysqlstr &= "			inner join agente on " & vbCrLf
            Mysqlstr &= "				cliente.id_agente = agente.id_agente" & vbCrLf
            Mysqlstr &= "		Where " & vbCrLf
            Mysqlstr &= "            cliente.tipo_anagrafica_cliente='C'" & vbCrLf
            Mysqlstr &= "	union " & vbCrLf
            Mysqlstr &= "		select " & vbCrLf
            Mysqlstr &= "			coalesce(id_area_manager,id_agente),id_agente, nome, cognome" & vbCrLf
            Mysqlstr &= "		from agente" & vbCrLf
            Mysqlstr &= "	order by 1,2 ) tutto" & vbCrLf
        Else '' Bollicine senza super agenti
            mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")

            Mysqlstr &= " select " & vbCrLf
            Mysqlstr &= "      anagrafica_agente.id_agente agente_cliente," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.area_manager_id AM," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.nome," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.cognome," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.mail," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.margine_soglia," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.cda_agente_id," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.soglia_fido," & vbCrLf
            Mysqlstr &= "      anagrafica_agente.filiale_competenza_id" & vbCrLf
            Mysqlstr &= " from anagrafica_agente"
        End If
        MysqlCommand.Connection = mySqlConn

            Dim sqlCommand As New SqlClient.SqlCommand
            Dim sqlstr As String = ""
            Dim sqlstrInsert As String = ""
            Dim sqlstrInsertSicurezza As String = ""
            Dim sqlstrUpdateTWAgenti As String = ""
            '
            Dim Scrivi2Records As Boolean = False
            '
            Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
            Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
            Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
            Dim actualupdate As Integer = 0

            Dim cn As New SqlConnection
            cn.ConnectionString = StringaDiConnessione

            sqlCommand.Connection = cn
            strlog.Append(Now.ToString).Append(Space(10)).Append("<<<< Elaborazione >>>> ").Append(vbCrLf)
            Using cn
                cn.Open()
                '                                                             connessione aperta
                '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
                '' maggio 2018
                '' eliminata transaction, blocca il nuoco metodo da Bollicine
                'sqlCommand.CommandText = "BEGIN TRANSACTION"
                'sqlCommand.CommandType = System.Data.CommandType.Text
                'sqlCommand.ExecuteNonQuery()
                Try
                    Using mySqlConn
                        mySqlConn.Open()

                        Dim AgeCodice As String = ""
                        Dim AMCodice As String = ""

                        records = 0
                        MysqlCommand.CommandText = Mysqlstr

                        MysqlReader = MysqlCommand.ExecuteReader()
                        While MysqlReader.Read()
                            If records = 0 Then
                                sqlCommand.CommandText = "delete from TW_Sicurezza_Utenti where TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                Call sqlCommand.ExecuteNonQuery()
                            End If
                            System.Windows.Forms.Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1

                            ' '' settembre 2018 - passo da cliente_attivita_gente solo se bollicine e flag = 1
                            'If Gestionale = "B" And Struttura_socio.TC_Soci_SuperUser_Attivi = 1 Then
                            '    ''
                            '    'AgeCodice = MysqlReader("id_agente_cliente").ToString
                            '    'AMCodice = MysqlReader("cliente_attivita_agente").ToString
                            '    AgeCodice = MysqlReader("agente_cliente").ToString
                            '    AMCodice = MysqlReader("AM").ToString
                            '    Scrivi2Records = False
                            'Else
                            If IsDBNull(MysqlReader("AM")) Then
                                'If IsDBNull(MysqlReader("area_manager_id")) Then
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                'If Gestionale = "B" Then
                                '    '' causa problematiche duplicate key NON togliamo il prefisso xx_
                                '    'AgeCodice = MysqlReader("id_agente").ToString.Substring(MysqlReader("id_agente").ToString.IndexOf("_"))
                                '    AgeCodice = MysqlReader("id_agente").ToString
                                'ElseIf Gestionale = "D" Then
                                AgeCodice = MysqlReader("agente_cliente").ToString
                                'End If
                                AMCodice = AgeCodice
                                Scrivi2Records = False
                            Else
                                'If Gestionale = "B" Then
                                '    '' causa problematiche duplicate key NON togliamo il prefisso xx_
                                '    'AgeCodice = MysqlReader("id_agente").ToString.Substring(MysqlReader("id_agente").ToString.IndexOf("_"))
                                '    'AMCodice = MysqlReader("area_manager_id").ToString.Substring(MysqlReader("area_manager_id").ToString.IndexOf("_"))
                                '    AgeCodice = MysqlReader("id_agente").ToString
                                '    AMCodice = MysqlReader("area_manager_id").ToString
                                'ElseIf Gestionale = "D" Then

                                'AgeCodice = MysqlReader("id_agente").ToString
                                'AMCodice = MysqlReader("area_manager_id").ToString

                                AgeCodice = MysqlReader("agente_cliente").ToString
                                AMCodice = MysqlReader("AM").ToString
                                'End If
                                Scrivi2Records = True
                            End If
                            'End If


                            Application.DoEvents()
                            '' creo la query di insert
                            sqlstrInsertSicurezza = "Insert into TW_Sicurezza_Utenti " & vbCrLf
                            sqlstrInsertSicurezza &= " (" & vbCrLf
                            sqlstrInsertSicurezza &= " TC_Soci_Codice"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Agente"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Area_Manager"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Agente_Utente"
                            sqlstrInsertSicurezza &= " )" & vbCrLf
                            sqlstrInsertSicurezza &= " values"
                            sqlstrInsertSicurezza &= " (" & vbCrLf
                            sqlstrInsertSicurezza &= " " & mIDSocio.ToString.Trim & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & AMCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & mIDSocio.ToString.Trim & "." & AMCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= " )"
                            sqlCommand.CommandText = sqlstrInsertSicurezza
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            actualupdate = sqlCommand.ExecuteNonQuery()
                            NumeroInsert += actualupdate

                            '' giugno 2019 non serve più
                            '' dicembre 2019 - ripristinato solo pr Bollicine NO superagenti
                            If Gestionale = "B" And Struttura_socio.TC_Soci_SuperUser_Attivi = 0 Then
                                If Scrivi2Records Then
                                    sqlstrInsertSicurezza = "Insert into TW_Sicurezza_Utenti " & vbCrLf
                                    sqlstrInsertSicurezza &= " (" & vbCrLf
                                    sqlstrInsertSicurezza &= " TC_Soci_Codice "
                                    sqlstrInsertSicurezza &= " ," & vbCrLf
                                    sqlstrInsertSicurezza &= " TW_Clienti_Agente"
                                    sqlstrInsertSicurezza &= " ," & vbCrLf
                                    sqlstrInsertSicurezza &= " TW_Clienti_Area_Manager"
                                    sqlstrInsertSicurezza &= " ," & vbCrLf
                                    sqlstrInsertSicurezza &= " TW_Clienti_Agente_Utente"
                                    sqlstrInsertSicurezza &= " )" & vbCrLf
                                    sqlstrInsertSicurezza &= " values"
                                    sqlstrInsertSicurezza &= " (" & vbCrLf
                                    sqlstrInsertSicurezza &= " " & mIDSocio.ToString.Trim & vbCrLf
                                    sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                                    sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                                    sqlstrInsertSicurezza &= ",'" & mIDSocio.ToString.Trim & "." & AgeCodice.ToString.Trim & "'" & vbCrLf
                                    sqlstrInsertSicurezza &= " )"
                                    sqlCommand.CommandText = sqlstrInsertSicurezza
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    actualupdate = sqlCommand.ExecuteNonQuery()
                                    NumeroInsert += actualupdate
                                End If
                            End If
                            '' update tw_clienti
                            '' faccio delete + insert
                            ' [TC_Soci_Codice] 
                            ',[TC_Soci_Polo]
                            ',[TW_Clienti_Agente]
                            ',[TW_Clienti_Agente_Descrizione]--' socio + ' ' + polo + ' ' + agente
                            ',[TW_Clienti_Agente_Cognome]
                            ',[TW_Clienti_Agente_Nome]
                            ',[TW_Clienti_Agente_EMail]
                            ',[TW_Clienti_Agente_Telefono]
                            ',[TW_Clienti_Agente_Utente]
                            ',[TW_Clienti_Agente_Password]

                            '' settembre 2017 - non cancello il record ma verifico se esiste e faccio update
                            'Try
                            '    sqlstrUpdateTWAgenti = "delete from tw_Agenti " & vbCrLf
                            '    sqlstrUpdateTWAgenti &= " where" & vbCrLf
                            '    sqlstrUpdateTWAgenti &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            '    sqlstrUpdateTWAgenti &= " and" & vbCrLf
                            '    sqlstrUpdateTWAgenti &= " TW_Clienti_Agente = '" & AgeCodice & "'" & vbCrLf
                            '    sqlCommand.CommandText = sqlstrUpdateTWAgenti
                            '    sqlCommand.CommandType = System.Data.CommandType.Text
                            '    actualupdate = sqlCommand.ExecuteNonQuery()
                            'Catch ex As Exception
                            '    strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                            '    Console.Write(vbCrLf)
                            '    Console.Write(ex.Message)
                            '    Console.Write(vbCrLf)
                            'End Try
                            Dim strsql As String = ""
                            'strsql &= " select " & vbCrLf
                            'strsql &= "     1 " & vbCrLf
                            'strsql &= " from tw_Agenti " & vbCrLf
                            'strsql &= " where " & vbCrLf
                            'strsql &= "     TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            'strsql &= "     and" & vbCrLf
                            'strsql &= "     tc_soci_polo =" & mIDPolo.ToString.Trim & vbCrLf
                            'strsql &= "     and" & vbCrLf
                            'strsql &= "     TW_Clienti_Agente='" & AgeCodice & "'" & vbCrLf
                            strsql &= " select "
                            strsql &= "     1 "
                            strsql &= " from tw_Agenti "
                            strsql &= " where " & vbCrLf
                            strsql &= "     TC_Soci_Codice =" & mIDSocio.ToString.Trim
                            strsql &= "     and"
                            strsql &= "     tc_soci_polo =" & mIDPolo.ToString.Trim
                            strsql &= "     and" & vbCrLf
                            strsql &= "     TW_Clienti_Agente='" & AgeCodice & "'"
                            Try
                                If EseguiComandoScalarNoTransaction(strsql) = 0 Then
                                    sqlstrUpdateTWAgenti = "insert into tw_Agenti " & vbCrLf
                                    sqlstrUpdateTWAgenti &= "( " & vbCrLf
                                    sqlstrUpdateTWAgenti &= " [TC_Soci_Codice] " & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,[TC_Soci_Polo]" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente]" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Descrizione]" & vbCrLf ' socio + ' ' + polo + ' ' + agente"
                                    sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Cognome]" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Nome]" & vbCrLf
                                    ',[TW_Clienti_Agente_EMail]
                                    ',[TW_Clienti_Agente_Telefono]
                                    ',[TW_Clienti_Agente_Utente]
                                    ',[TW_Clienti_Agente_Password]
                                    sqlstrUpdateTWAgenti &= " )" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " values" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " (" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " " & mIDSocio.ToString.Trim & " ," & vbCrLf
                                    sqlstrUpdateTWAgenti &= " " & mIDPolo.ToString.Trim & " ," & vbCrLf
                                    sqlstrUpdateTWAgenti &= "'" & AgeCodice.ToString.Trim & "'," & vbCrLf
                                    sqlstrUpdateTWAgenti &= "'" & mIDSocio.ToString.Trim & " " & mIDPolo.ToString.Trim & " " & AgeCodice.ToString.Trim & "',"
                                    sqlstrUpdateTWAgenti &= "'" & MysqlReader("Cognome").Replace("'", "''") & "'," & vbCrLf
                                    sqlstrUpdateTWAgenti &= "'" & MysqlReader("Nome").ToString.Replace("'", "''") & "'" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " )" & vbCrLf
                                Else
                                    sqlstrUpdateTWAgenti = "Update tw_Agenti " & vbCrLf
                                    sqlstrUpdateTWAgenti &= " Set" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Nome='" & MysqlReader("Nome").ToString.Replace("'", "''") & "'" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,"
                                    sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Cognome='" & MysqlReader("Cognome").Replace("'", "''") & "'" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " ,"
                                    sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Descrizione='" & mIDSocio.ToString.Trim & " " & mIDPolo.ToString.Trim & " " & AgeCodice.ToString.Trim & "'" & vbCrLf
                                    sqlstrUpdateTWAgenti &= " where" & vbCrLf
                                    sqlstrUpdateTWAgenti &= "     TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                                    sqlstrUpdateTWAgenti &= "     and" & vbCrLf
                                    sqlstrUpdateTWAgenti &= "     tc_soci_polo =" & mIDPolo.ToString.Trim & vbCrLf
                                    sqlstrUpdateTWAgenti &= "     and" & vbCrLf
                                    sqlstrUpdateTWAgenti &= "     rtrim(TW_Clienti_Agente) = '" & AgeCodice.ToString.Trim & "'" & vbCrLf
                                End If
                                'Console.Write(sqlstrUpdateTWAgenti)
                                'Console.Write(vbCrLf)
                                sqlCommand.CommandText = sqlstrUpdateTWAgenti
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                actualupdate = sqlCommand.ExecuteNonQuery()
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                            End Try
                            'sqlstrUpdateTWAgenti = "Update tw_Agenti " & vbCrLf
                            'sqlstrUpdateTWAgenti &= " Set" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Nome='" & MysqlReader("Nome").ToString.Replace("'", "''") & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " ,"
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Cognome='" & MysqlReader("Cognome").Replace("'", "''") & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " ,"
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Utente='" & mIDSocio.ToString.Trim & "." & AgeCodice.ToString.Trim & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " where" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            'sqlstrUpdateTWAgenti &= " and" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente = '" & AgeCodice & "'" & vbCrLf

                            'If actualupdate <> 0 Then


                            If actualupdate = 0 Then
                                NumeroSkipTW += 1
                            End If
                            'Else
                            '    NumeroSkip += 1
                            'End If

                            sqlstrInsertSicurezza = ""
                            Application.DoEvents()
                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (3) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                        End While

                    End Using
                    '' maggio 2018
                    '' eliminata transaction, blocca il nuoco metodo da Bollicine
                    'If recordsErrati <> 0 Then
                    '    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    '    Carica_Agenti_SH = recordsErrati
                    '    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    '    'LblStato1000.Visible = True
                    'Else
                    '    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    '    Carica_Agenti_SH = 0
                    'End If
                    'sqlCommand.CommandType = System.Data.CommandType.Text
                    'sqlCommand.ExecuteNonQuery()

                    Carica_Agenti_SH = recordsErrati

                Catch ex As Exception
                    '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                    Carica_Agenti_SH = Err.Number
                    strlog.Append(vbCrLf).Append("****** START ERRORE ******").Append(vbCrLf)
                    strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                    strlog.Append(vbCrLf).Append("******  END ERRORE  ******").Append(vbCrLf)

                    '' maggio 2018
                    '' eliminata transaction, blocca il nuoco metodo da Bollicine
                    'sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    'sqlCommand.CommandType = System.Data.CommandType.Text
                    'sqlCommand.ExecuteNonQuery()
                Finally
                    strlog.Append(Space(19)).Append(Space(10)).Append("======== Sommario Agenti ========= ").Append(vbCrLf)
                    strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Elaborati ").Append(NumeroInsert).Append(vbCrLf)
                    'strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TD  ").Append(NumeroSkip).Append(vbCrLf)
                    strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TW_Agenti ").Append(NumeroSkipTW).Append(vbCrLf)
                    strlog.Append(Now.ToString).Append(Space(10)).Append("=====    Fine Elaborazione   ===== ").Append(vbCrLf) ''.Append(vbCrLf)
                End Try
            End Using

            cn.Dispose()
            Exit Function

    End Function
    Public Shared Function Carica_ANALITYCS_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        '' settembre 2017
        '' interfaccia con db Mysql per valorizzare le tabelle analitycs su DWH

        'Dim obj As JSON_result_IVC
        'obj = JsonConvert.DeserializeObject(Of JSON_result_IVC)(Me.TextBox1.Text)

        'MsgBox(obj.ID)

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql INTEGRATION
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")
        MysqlCommand.Connection = mySqlConn



        Dim Mysqlstr As String = ""


        Mysqlstr &= " select " & vbCrLf
        Mysqlstr &= "      agente_id," & vbCrLf
        Mysqlstr &= "      raw_data," & vbCrLf
        Mysqlstr &= "      event," & vbCrLf
        Mysqlstr &= "      timestamp," & vbCrLf
        Mysqlstr &= "      device_id," & vbCrLf
        Mysqlstr &= "      app_version," & vbCrLf
        Mysqlstr &= "      build_date," & vbCrLf
        Mysqlstr &= "      build_number," & vbCrLf
        Mysqlstr &= "      synch_uid" & vbCrLf
        Mysqlstr &= " FROM analytics" & vbCrLf
        Mysqlstr &= " order by " & vbCrLf
        Mysqlstr &= "      agente_id,timestamp desc,id_analytics desc " & vbCrLf




        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstrInsert As String = ""
        Dim sqlstrInsertSicurezza As String = ""
        Dim sqlstrUpdateTWAgenti As String = ""
        '
        Dim Scrivi2Records As Boolean = False
        '
        Dim NumeroSkip As Integer = 0   '' numero elementi non esistenti su TD
        Dim NumeroSkipTW As Integer = 0 '' numero elementi non esistenti su tw
        Dim NumeroInsert As Integer = 0 '' totale elementi elaborati
        Dim actualupdate As Integer = 0

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        strlog.Append(Now.ToString).Append(Space(10)).Append("<<<< Elaborazione >>>> ").Append(vbCrLf)
        Using cn
            cn.Open()
            '                                                             connessione aperta
            '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Using mySqlConn
                    mySqlConn.Open()

                    Dim AgeCodice As String = ""
                    Dim AMCodice As String = ""

                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    While MysqlReader.Read()
                        If records = 0 Then
                            sqlCommand.CommandText = "delete from TW_Sicurezza_Utenti where TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            Call sqlCommand.ExecuteNonQuery()
                        End If
                        System.Windows.Forms.Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            If IsDBNull(MysqlReader("area_manager_id")) Then
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                If Gestionale = "B" Then
                                    '' causa problematiche duplicate key NON togliamo il prefisso xx_
                                    'AgeCodice = MysqlReader("id_agente").ToString.Substring(MysqlReader("id_agente").ToString.IndexOf("_"))
                                    AgeCodice = MysqlReader("id_agente").ToString
                                ElseIf Gestionale = "D" Then
                                    AgeCodice = MysqlReader("id_agente").ToString
                                End If
                                AMCodice = AgeCodice
                                Scrivi2Records = False
                            Else
                                If Gestionale = "B" Then
                                    '' causa problematiche duplicate key NON togliamo il prefisso xx_
                                    'AgeCodice = MysqlReader("id_agente").ToString.Substring(MysqlReader("id_agente").ToString.IndexOf("_"))
                                    'AMCodice = MysqlReader("area_manager_id").ToString.Substring(MysqlReader("area_manager_id").ToString.IndexOf("_"))
                                    AgeCodice = MysqlReader("id_agente").ToString
                                    AMCodice = MysqlReader("area_manager_id").ToString
                                ElseIf Gestionale = "D" Then
                                    AgeCodice = MysqlReader("id_agente").ToString
                                    AMCodice = MysqlReader("area_manager_id").ToString
                                End If
                                Scrivi2Records = True
                            End If

                            Application.DoEvents()
                            '' creo la query di insert
                            sqlstrInsertSicurezza = "Insert into TW_Sicurezza_Utenti " & vbCrLf
                            sqlstrInsertSicurezza &= " (" & vbCrLf
                            sqlstrInsertSicurezza &= " TC_Soci_Codice"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Agente"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Area_Manager"
                            sqlstrInsertSicurezza &= " ," & vbCrLf
                            sqlstrInsertSicurezza &= " TW_Clienti_Agente_Utente"
                            sqlstrInsertSicurezza &= " )" & vbCrLf
                            sqlstrInsertSicurezza &= " values"
                            sqlstrInsertSicurezza &= " (" & vbCrLf
                            sqlstrInsertSicurezza &= " " & mIDSocio.ToString.Trim & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & AMCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= ",'" & mIDSocio.ToString.Trim & "." & AMCodice.ToString.Trim & "'" & vbCrLf
                            sqlstrInsertSicurezza &= " )"
                            sqlCommand.CommandText = sqlstrInsertSicurezza
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            actualupdate = sqlCommand.ExecuteNonQuery()
                            NumeroInsert += actualupdate
                            If Scrivi2Records Then
                                sqlstrInsertSicurezza = "Insert into TW_Sicurezza_Utenti " & vbCrLf
                                sqlstrInsertSicurezza &= " (" & vbCrLf
                                sqlstrInsertSicurezza &= " TC_Soci_Codice "
                                sqlstrInsertSicurezza &= " ," & vbCrLf
                                sqlstrInsertSicurezza &= " TW_Clienti_Agente"
                                sqlstrInsertSicurezza &= " ," & vbCrLf
                                sqlstrInsertSicurezza &= " TW_Clienti_Area_Manager"
                                sqlstrInsertSicurezza &= " ," & vbCrLf
                                sqlstrInsertSicurezza &= " TW_Clienti_Agente_Utente"
                                sqlstrInsertSicurezza &= " )" & vbCrLf
                                sqlstrInsertSicurezza &= " values"
                                sqlstrInsertSicurezza &= " (" & vbCrLf
                                sqlstrInsertSicurezza &= " " & mIDSocio.ToString.Trim & vbCrLf
                                sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                                sqlstrInsertSicurezza &= ",'" & AgeCodice.ToString.Trim & "'" & vbCrLf
                                sqlstrInsertSicurezza &= ",'" & mIDSocio.ToString.Trim & "." & AgeCodice.ToString.Trim & "'" & vbCrLf
                                sqlstrInsertSicurezza &= " )"
                                sqlCommand.CommandText = sqlstrInsertSicurezza
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                actualupdate = sqlCommand.ExecuteNonQuery()
                                NumeroInsert += actualupdate
                            End If
                            '' update tw_clienti
                            '' faccio delete + insert
                            ' [TC_Soci_Codice] 
                            ',[TC_Soci_Polo]
                            ',[TW_Clienti_Agente]
                            ',[TW_Clienti_Agente_Descrizione]--' socio + ' ' + polo + ' ' + agente
                            ',[TW_Clienti_Agente_Cognome]
                            ',[TW_Clienti_Agente_Nome]
                            ',[TW_Clienti_Agente_EMail]
                            ',[TW_Clienti_Agente_Telefono]
                            ',[TW_Clienti_Agente_Utente]
                            ',[TW_Clienti_Agente_Password]
                            Try
                                sqlstrUpdateTWAgenti = "delete from tw_Agenti " & vbCrLf
                                sqlstrUpdateTWAgenti &= " where" & vbCrLf
                                sqlstrUpdateTWAgenti &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                                sqlstrUpdateTWAgenti &= " and" & vbCrLf
                                sqlstrUpdateTWAgenti &= " TW_Clienti_Agente = '" & AgeCodice & "'" & vbCrLf
                                sqlCommand.CommandText = sqlstrUpdateTWAgenti
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                actualupdate = sqlCommand.ExecuteNonQuery()
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                            End Try
                            Try
                                sqlstrUpdateTWAgenti = "insert into tw_Agenti " & vbCrLf
                                sqlstrUpdateTWAgenti &= "( " & vbCrLf
                                sqlstrUpdateTWAgenti &= " [TC_Soci_Codice] " & vbCrLf
                                sqlstrUpdateTWAgenti &= " ,[TC_Soci_Polo]" & vbCrLf
                                sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente]" & vbCrLf
                                sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Descrizione]" & vbCrLf ' socio + ' ' + polo + ' ' + agente"
                                sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Cognome]" & vbCrLf
                                sqlstrUpdateTWAgenti &= " ,[TW_Clienti_Agente_Nome]" & vbCrLf
                                ',[TW_Clienti_Agente_EMail]
                                ',[TW_Clienti_Agente_Telefono]
                                ',[TW_Clienti_Agente_Utente]
                                ',[TW_Clienti_Agente_Password]
                                sqlstrUpdateTWAgenti &= " )" & vbCrLf
                                sqlstrUpdateTWAgenti &= " values" & vbCrLf
                                sqlstrUpdateTWAgenti &= " (" & vbCrLf
                                sqlstrUpdateTWAgenti &= " " & mIDSocio.ToString.Trim & " ," & vbCrLf
                                sqlstrUpdateTWAgenti &= " " & mIDPolo.ToString.Trim & " ," & vbCrLf
                                sqlstrUpdateTWAgenti &= "'" & AgeCodice & "'," & vbCrLf
                                sqlstrUpdateTWAgenti &= "'" & mIDSocio.ToString.Trim & " " & mIDPolo.ToString.Trim & " " & AgeCodice.ToString.Trim & "',"
                                sqlstrUpdateTWAgenti &= "'" & MysqlReader("Cognome").Replace("'", "''") & "'," & vbCrLf
                                sqlstrUpdateTWAgenti &= "'" & MysqlReader("Nome").ToString.Replace("'", "''") & "'" & vbCrLf
                                sqlstrUpdateTWAgenti &= " )" & vbCrLf
                                sqlCommand.CommandText = sqlstrUpdateTWAgenti
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                actualupdate = sqlCommand.ExecuteNonQuery()
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                            End Try
                            'sqlstrUpdateTWAgenti = "Update tw_Agenti " & vbCrLf
                            'sqlstrUpdateTWAgenti &= " Set" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Nome='" & MysqlReader("Nome").ToString.Replace("'", "''") & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " ,"
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Cognome='" & MysqlReader("Cognome").Replace("'", "''") & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " ,"
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente_Utente='" & mIDSocio.ToString.Trim & "." & AgeCodice.ToString.Trim & "'" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " where" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TC_Soci_Codice =" & mIDSocio.ToString.Trim & vbCrLf
                            'sqlstrUpdateTWAgenti &= " and" & vbCrLf
                            'sqlstrUpdateTWAgenti &= " TW_Clienti_Agente = '" & AgeCodice & "'" & vbCrLf

                            'If actualupdate <> 0 Then


                            If actualupdate = 0 Then
                                NumeroSkipTW += 1
                            End If
                            'Else
                            '    NumeroSkip += 1
                            'End If

                            sqlstrInsertSicurezza = ""
                            Application.DoEvents()
                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (3) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                    End While

                End Using
                If recordsErrati <> 0 Then
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    Carica_ANALITYCS_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    Carica_ANALITYCS_SH = 0
                End If
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()


            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                Carica_ANALITYCS_SH = Err.Number
                strlog.Append(vbCrLf).Append("****** START ERRORE ******").Append(vbCrLf)
                strlog.Append(vbCrLf).Append(Err.Description).Append(vbCrLf)
                strlog.Append(vbCrLf).Append("******  END ERRORE  ******").Append(vbCrLf)
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            Finally
                strlog.Append(Space(19)).Append(Space(10)).Append("======== Sommario ========= ").Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Elaborati ").Append(NumeroInsert).Append(vbCrLf)
                'strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TD  ").Append(NumeroSkip).Append(vbCrLf)
                strlog.Append(Space(19)).Append(Space(10)).Append("Elementi Non Elaborati TW_Agenti ").Append(NumeroSkipTW).Append(vbCrLf)
                strlog.Append(Now.ToString).Append(Space(10)).Append("==== Fine Elaborazione ==== ").Append(vbCrLf).Append(vbCrLf)
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function
    Public Shared Function CaricaCliente_DWH(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer
        'On Error GoTo CaricaCliente_Errore

        '************
        'Dim NomeFlusso As String
        'NomeFlusso = "ARC" & mIDSocio.Trim.PadLeft(3, "0") & "_" & datariferimento & ".zip"

        ''  Dim pathFTP As String = gPercorsoFtpPubblico & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0") & "\" & NomeFlusso
        Dim percorso As String = gPercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")
        '************

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'Dim riga As String
        Dim datariferimentoflusso As String = datariferimento

        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""

        Dim cn As New SqlConnection
        cn.ConnectionString = Globale_SH.StringaDiConnessione

        sqlCommand.Connection = cn
        Dim ClientiBlackList As String = Globale_SH.CaricaClientiBlackList(Struttura_socio.SocioID, Struttura_socio.PoloID)
        Using cn
            cn.Open()
            '                                                             connessione aperta
            '                                                setto la transaction -- da chiudere alla fine di tutti i giri -- 
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try


                Dim Nomefile As String
                ' Dim TextStream
                '
                Nomefile = percorso & "\CDA_CLI_" & datariferimento.ToString.Trim & ".txt" ' Server.MapPath("Files" & Right("0000" & CodiceSocio, 3)) & "\CDA_CLI_" & PeriodoRiferimento & ".txt"
                '' strlog.Append = "CLIENTI : " & Nomefile
                ''
                ''                          per i clienti devo cercare dentro il file il periodo di riferimento
                ''
                Dim xx As New System.IO.FileInfo(Nomefile)
                Dim FileLen As Integer = 0
                If Struttura_socio.Flag_WH_20 = 0 Then
                    FileLen = CInt((xx.Length - 7) / 85) + 1
                Else
                    FileLen = CInt((xx.Length - 7) / 702) + 1
                End If

                Dim numeroinsert As Integer = 0
                Dim querytotale As String = ""
                'ProgressBar1.Maximum = FileLen
                Using SeqReader As New Microsoft.VisualBasic.FileIO.TextFieldParser(Nomefile)
                    SeqReader.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.FixedWidth
                    SeqReader.TrimWhiteSpace = False
                    ' Dim datariferimento As String = ""
                    Dim CliCodice As String = ""
                    Dim CliCap As String = ""
                    Dim CliCitta As String = ""
                    Dim CliProvincia As String = ""
                    Dim CliCategoria As String = ""
                    Dim CliAgente As String = ""

                    Dim CliRagSoc As String = ""
                    Dim CliISO As String = ""
                    Dim CliPIva As String = ""
                    Dim CliCF As String = ""
                    Dim CliCodicePdc As String = ""
                    Dim CliInsegnaPdc As String = ""
                    Dim CliIndirizzoPdc As String = ""

                    Dim CliTelefono As String = ""
                    Dim CliFax As String = ""
                    Dim CliEmail As String = ""

                    Dim mdwh20 As Boolean = False
                    If Struttura_socio.Flag_WH_20 = 0 Then
                        ' imposto i campi fissi
                        ' 0 - datariferimento = Mid(riga, 1, 6)
                        ' 1 - CliCodice = Replace(Mid(riga, 7, 12), "'", "''")
                        ' 2 - CliCap = Mid(riga, 19, 5)
                        ' 3 - CliCitta = Mid(riga, 24, 50)
                        ' 4 - CliProvincia = Mid(riga, 74, 2)
                        ' 5 - CliCategoria = Mid(riga, 76, 4)
                        ' 6 - CliAgente = Mid(riga, 80, 4)
                        SeqReader.SetFieldWidths(6, 12, 5, 50, 2, 4, 4)
                        mdwh20 = False
                    Else
                        ' imposto i campi fissi

                        ' 0 - Periodo di riferimento    Numerico	6	Formato yyyymm contenente informazione anno e mese CORRENTE (per esempio se l’estrazione viene effettuata il 15 aprile 2012 il dato sarà: 201204) *
                        ' 1 - Codice Cliente	        Testo	    12	Cod. Cliente relativo alla Ragione Sociale
                        ' 2 - Ragione Sociale Cliente	Testo	    128	
                        ' 3 - Codice ISO	            Testo	    2	Codice ISO nazione: (es. “IT” per clienti Italia)
                        ' 4 - Partita IVA Cliente	    Testo	    20	
                        ' 5 - Codice Fiscale Cliente	Testo	    20	
                        ' ------  Dati Punto di Consumo
                        ' 6 - Codice PdC	        	Testo	    12	Cod. Punto di consumo. Cod dell’esercizio/insegna (non il codice riferito alla sede legale)
                        ' 7 - Nome PdC	             	Testo	    128	Descrizione punto di consumo, nome dell’insegna, descrizione sede di spedizione (comunque non la ragione sociale riferita alla sede legale)
                        ' 8 - Indirizzo PdC	    	    Testo	    128	
                        ' 9 - CAP PdC	    	        Testo	    8	
                        ' 10- Località PdC		        Testo	    50	
                        ' 11- Provincia PdC		        Testo	    2	
                        ' 12- Telefono PdC	            Testo	    16	
                        ' 13- Fax PdC	                Testo	    16	
                        ' 14- E-mail PdC	        	Testo	    128	
                        ' 15- Codice Categoria PdC	    Testo	    12	Il codice riferito alla classificazione di maggior dettaglio (es. Bar, ristorante, pizzeria, hotel, ecc...)
                        ' 16- Codice Agente		        Testo	    12	


                        SeqReader.SetFieldWidths(6, 12, 128, 2, 20, 20, 12, 128, 128, 8, 50, 2, 16, 16, 128, 12, 12)
                        mdwh20 = True
                    End If
                    ''
                    sqlstr0 = "insert into TI_Clienti " & vbCrLf
                    sqlstr0 += "(TC_Soci_Codice," & vbCrLf
                    sqlstr0 += "TC_Soci_Polo, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Periodo, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Codice, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Cap, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Localita, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Provincia, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Categoria, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Agente, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Codice_Pdc  "         '' viene inserito perchè comunque chiave della tabella
                    If mdwh20 Then
                        sqlstr0 += ", " & vbCrLf
                        sqlstr0 += "TI_Clienti_Ragione_Sociale, " & vbCrLf
                        sqlstr0 += "TI_Clienti_ISO, " & vbCrLf
                        sqlstr0 += "TI_Clienti_P_Iva, " & vbCrLf
                        sqlstr0 += "TI_Clienti_C_Fiscale, " & vbCrLf

                        sqlstr0 += "TI_Clienti_Insegna, " & vbCrLf
                        sqlstr0 += "TI_Clienti_Indirizzo_Pdc, " & vbCrLf
                        sqlstr0 += "TI_Clienti_Telefono_Pdc, " & vbCrLf
                        sqlstr0 += "TI_Clienti_Fax_Pdc, " & vbCrLf
                        sqlstr0 += "TI_Clienti_EMail_Pdc "
                    End If
                    sqlstr0 += ")"
                    sqlstr0 += " values "
                    ''
                    Dim mBloccaRecord As Boolean = False
                    Dim currentRow As String()
                    records = 0
                    While Not SeqReader.EndOfData
                        Application.DoEvents()
                        Try
                            'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            'Application.DoEvents()
                            records += 1

                            'If SeqReader.LineNumber = 1519 Then
                            '    Debug.Print("a")
                            'End If
                            'If records <= ProgressBar1.Maximum Then
                            '    ProgressBar1.Value = records
                            'End If
                            currentRow = SeqReader.ReadFields()
                            '' spacchetto i dati 


                            If Not mdwh20 Then
                                datariferimento = currentRow(0).ToUpper.Trim
                                CliCodice = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                CliCap = currentRow(2).ToUpper.Trim
                                CliCitta = currentRow(3).ToUpper.Trim.Replace("'", "''")
                                CliProvincia = currentRow(4).ToUpper.Trim
                                CliCategoria = currentRow(5).ToUpper.Trim
                                CliAgente = currentRow(6).ToUpper.Trim
                                '--------------------------------------------------------------------
                                '-- forzatura ottobre 2015 - metto pdc = cliente per 1.0 
                                '-- per controllo anomalie vendite su cliente 
                                '--
                                '--   CliCodicePdc = "DWH 1.0"  
                                '--
                                '--------------------------------------------------------------------
                                CliCodicePdc = currentRow(1).ToUpper.Trim.Replace("'", "''")
                            Else

                                datariferimento = currentRow(0).ToUpper.Trim
                                CliCodice = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                CliRagSoc = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                CliISO = currentRow(3).ToUpper.Trim
                                CliPIva = currentRow(4).ToUpper.Trim
                                CliCF = currentRow(5).ToUpper.Trim
                                CliCodicePdc = currentRow(6).ToUpper.Trim.Replace("'", "''")
                                CliInsegnaPdc = currentRow(7).ToUpper.Trim.Replace("'", "''")
                                CliIndirizzoPdc = currentRow(8).ToUpper.Trim.Replace("'", "''")
                                CliCap = currentRow(9).ToUpper.Trim
                                CliCitta = currentRow(10).ToUpper.Trim.Replace("'", "''")
                                CliProvincia = currentRow(11).ToUpper.Trim
                                CliTelefono = currentRow(12).ToUpper.Trim
                                CliFax = currentRow(13).ToUpper.Trim
                                CliEmail = currentRow(14).Trim.Replace("'", "''")
                                CliCategoria = currentRow(15).ToUpper.Trim
                                CliAgente = currentRow(16).ToUpper.Trim

                            End If
                            Application.DoEvents()
                            If ClientiBlackList <> "" Then
                                If ClientiBlackList.Contains("|" & CliCodice & CliCodicePdc & "|") Then
                                    mBloccaRecord = True
                                Else
                                    mBloccaRecord = False
                                End If
                            Else
                                mBloccaRecord = False
                            End If
                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                ' ZipList.Items.Add("-- Azzeramento Dati ")
                                'datariferimento = riga.Substring(0, 6) 'Left(riga, 6)
                                sqlstr = "DELETE  from TI_Clienti where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TI_Clienti_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                '' aggiorno la tabella tc_flussi definendo la data di riferimento
                                sqlstr = "update   TC_Flussi set TC_Flussi_Periodo_Riferimento=" & datariferimento & " where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TC_Flussi_Tipo_Flussi=1 and TC_Flussi_Periodo=" & datariferimentoflusso.Trim
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""

                            End If
                            '                        Application.DoEvents()

                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            Application.DoEvents()
                            '' creo la query di inserimento
                            If Not mBloccaRecord Then
                                sqlstr += " (" & vbCrLf
                                sqlstr += Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                                sqlstr += Struttura_socio.PoloID.Trim & "," & vbCrLf
                                sqlstr += datariferimento & "," & vbCrLf
                                sqlstr += "'" & CliCodice.Trim & "'," & vbCrLf
                                sqlstr += "'" & CliCap.Trim & "'," & vbCrLf
                                sqlstr += "'" & CliCitta.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr += "'" & CliProvincia.Trim & "'," & vbCrLf
                                sqlstr += "'" & CliCategoria.Trim & "'," & vbCrLf            'AGGIUNTA APICI
                                sqlstr += "'" & CliAgente.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr += "'" & CliCodicePdc.Replace("'", "''").Trim & "'"  '' viene inserito perchè comunque chiave della tabella
                                If mdwh20 Then
                                    sqlstr += ", " & vbCrLf
                                    sqlstr += "'" & CliRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliISO.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliPIva.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliCF.Replace("'", "''").Trim & "'," & vbCrLf

                                    sqlstr += "'" & CliInsegnaPdc.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliIndirizzoPdc.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliTelefono.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliFax.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "'" & CliEmail.Replace("'", "''").Trim & "'" & vbCrLf
                                End If
                                sqlstr += ")," & vbCrLf

                                numeroinsert += 1
                            End If
                            If numeroinsert = 250 Then
                                Console.Write(records)
                                Console.Write(vbCr)
                                ' sqlCommand.CommandText = querytotale
                                sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                                querytotale = ""
                                numeroinsert = 0
                                'Else
                                '    querytotale = querytotale & sqlstr & vbCrLf
                            End If

                            Application.DoEvents()
                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            If ex.LineNumber >= FileLen Then
                                ' ultimo record, non è un errore
                                '   ZipList.Items.Add("Fine File Raggiunta.")

                            Else

                                ' ZipList.Items.Add("record " & records.ToString & " con errore -> " & ex.Message)
                                strlog.Append(vbCrLf).Append("** errore (1) record " & records.ToString).Append(" con errore -> ").Append(ex.Message)
                                recordsErrati += 1
                            End If
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                        Console.Write(records)
                        Console.Write(vbCr)
                    End If
                    querytotale = ""
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaCliente_DWH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaCliente_DWH = 0
                End If
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaCliente_DWH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function
    Public Shared Function CaricaFornitore_DWH(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        ' Dim datariferimento As String = ""
        Dim ForCodice As String = ""
        Dim ForRagSoc As String = ""
        Dim ForPI As String = ""
        Dim ForPrefint As String = ""

        Dim percorso As String = gPercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")

        Dim ForCF As String = ""

        Dim Nomefile As String
        Dim cn As New SqlConnection
        cn.ConnectionString = Globale_SH.StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Nomefile = percorso & "\CDA_FOR_" & datariferimento.ToString.Trim & ".txt"

                'LblMonitorFile.Text = "FORNITORI : " & Nomefile

                Dim xx As New System.IO.FileInfo(Nomefile)

                Dim FileLen As Integer = 0
                If Struttura_socio.Flag_WH_20 = 0 Then
                    FileLen = CInt((xx.Length - 7) / 83) + 1
                Else
                    FileLen = CInt((xx.Length - 7) / 190) + 1
                End If

                Dim numeroinsert As Integer = 0
                Dim querytotale As String = ""
                ' ProgressBar1.Maximum = FileLen



                Using SeqReader As New Microsoft.VisualBasic.FileIO.TextFieldParser(Nomefile)
                    SeqReader.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.FixedWidth
                    SeqReader.TrimWhiteSpace = False
                    Dim mdwh20 As Boolean = False
                    If Struttura_socio.Flag_WH_20 = 0 Then
                        ' imposto i campi fissi
                        ' 0 - datariferimento = Mid(riga, 1, 6)
                        ' 1 - ForCodice = Replace(Mid(riga, 7, 12), "'", "''")
                        ' 2 - ForRagSoc = Mid(riga, 19, 50)
                        ' 3 - ForPI = Mid(riga, 69, 11)
                        ' 4 - ForPrefint = Mid(riga, 80, 2)

                        SeqReader.SetFieldWidths(6, 12, 50, 11, 2)
                        mdwh20 = False
                    Else
                        ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                        ' 1 - Codice Fornitore	            Testo	    12	
                        ' 2 - Ragione Sociale	            Testo	    128	
                        ' 3 - Codice ISO	                Testo	    2	Codice ISO nazione: (es. “IT” per clienti Italia)
                        ' 4 - Partita IVA	                Testo	    20	
                        ' 5 - Codice Fiscale 	            Testo	    20
                        SeqReader.SetFieldWidths(6, 12, 128, 2, 20, 20)
                        mdwh20 = True
                    End If

                    Dim currentRow As String()
                    records = 0
                    While Not SeqReader.EndOfData
                        Application.DoEvents()
                        Try
                            ' LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            'Application.DoEvents()
                            records += 1
                            Console.Write(records)
                            Console.Write(vbCr)
                            currentRow = SeqReader.ReadFields()
                            ''
                            '' spacchetto i dati 
                            datariferimento = currentRow(0).ToUpper.Trim
                            If Not mdwh20 Then
                                ForCodice = currentRow(1).ToUpper.Trim '.Replace("'", "''")
                                ForRagSoc = currentRow(2).ToUpper.Trim '.Replace("'", "''")
                                ForPI = currentRow(3).ToUpper.Trim '.Replace("'", "''")
                                ForPrefint = currentRow(4).ToUpper.Trim
                            Else
                                ForCodice = currentRow(1).ToUpper.Trim '.Replace("'", "''")
                                ForRagSoc = currentRow(2).ToUpper.Trim '.Replace("'", "''")
                                ForPrefint = currentRow(3).ToUpper.Trim
                                ForPI = currentRow(4).ToUpper.Trim '.Replace("'", "''")
                                ForCF = currentRow(5).ToUpper.Trim
                            End If
                            ' versione con tracciato len variabile e mappatura manuale
                            ' ------ SeqReader.SetFieldWidths(-1)
                            'datariferimento = currentRow(0).ToString.Substring(0, 6).ToUpper.Trim 'currentRow(0).ToUpper.Trim

                            'ForCodice = currentRow(0).ToString.Substring(6, 12).ToUpper.Trim 'currentRow(1).ToUpper.Trim '.Replace("'", "''")
                            'ForRagSoc = currentRow(0).ToString.Substring(18, 50).ToUpper.Trim 'currentRow(2).ToUpper.Trim '.Replace("'", "''")
                            'ForPI = currentRow(0).ToString.Substring(68, 11).ToUpper.Trim 'currentRow(3).ToUpper.Trim '.Replace("'", "''")
                            'If currentRow(0).ToString.Trim.Length > 80 Then
                            '    ForPrefint = currentRow(0).ToString.Substring(79).ToUpper.Trim 'currentRow(4).ToUpper.Trim
                            'Else
                            '    ForPrefint = ""
                            'End If


                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                'ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Fornitori where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TI_Fornitori_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                            End If
                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            '' creo la query di inserimento
                            sqlstr = "insert into TI_Fornitori " & vbCrLf
                            sqlstr += "(TC_Soci_Codice," & vbCrLf
                            sqlstr += "TC_Soci_Polo, " & vbCrLf
                            sqlstr += "TI_Fornitori_Periodo, " & vbCrLf
                            sqlstr += "TI_Fornitori_Codice, " & vbCrLf
                            sqlstr += "TI_Fornitori_Ragione_Sociale, " & vbCrLf
                            sqlstr += "TI_Fornitori_Partita_IVA, " & vbCrLf
                            sqlstr += "TI_Fornitori_Codice_Fiscale, " & vbCrLf
                            sqlstr += "TC_Nazioni_Prefisso_Internazionale) " & vbCrLf
                            sqlstr += " values (" & vbCrLf
                            sqlstr += Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                            sqlstr += Struttura_socio.PoloID.Trim & "," & vbCrLf
                            sqlstr += datariferimento & "," & vbCrLf
                            sqlstr += "'" & ForCodice.Trim & "'," & vbCrLf
                            sqlstr += "'" & ForRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & ForPI.Replace("'", "''").Trim & "'," & vbCrLf
                            If Not mdwh20 Then
                                sqlstr += "''," & vbCrLf
                            Else
                                sqlstr += "'" & ForCF.Replace("'", "''").Trim & "'," & vbCrLf
                            End If
                            sqlstr += "'" & ForPrefint.Replace("'", "''").Trim & "')" & vbCrLf
                            If numeroinsert = 100 Then
                                'sqlCommand.CommandText = querytotale
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                querytotale = ""
                                numeroinsert = 0
                            Else
                                querytotale = querytotale & sqlstr & vbCrLf
                            End If
                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            If ex.LineNumber >= FileLen Then
                                ' ultimo record, non è un errore
                                'ZipList.Items.Add("Fine File Raggiunta.")
                            Else

                                'ZipList.Items.Add("record " & records.ToString & " con errore -> " & ex.Message)
                                strlog.Append(vbCrLf).Append("** errore (1) record " & records.ToString).Append(" con errore -> ").Append(ex.Message)
                                recordsErrati += 1
                            End If
                        End Try
                    End While
                    If querytotale.Trim <> "" Then
                        sqlCommand.CommandText = querytotale
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaFornitore_DWH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaFornitore_DWH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaFornitore_DWH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()
    End Function
    Public Shared Function CaricaArticoli_DWH(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer

        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Articoli " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TI_Articoli_Periodo, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Descrizione, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice_U_M, " & vbCrLf
        sqlstr0 += "TI_Articoli_Descrizione_U_M, " & vbCrLf
        sqlstr0 += "TI_Articoli_QxC, " & vbCrLf
        sqlstr0 += "TI_Articoli_Capacita, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice_Fornitore," & vbCrLf
        'sqlstr += "TI_Articoli_Descrizione, " & vbCrLf
        '-- nuovi campo DWH 2.0
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica2," & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice2, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica3, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice3 " & vbCrLf
        sqlstr0 += ") " & vbCrLf
        sqlstr0 += " values "


        Dim records As Integer = 0

        Dim recordsErrati As Integer = 0
        'Dim datariferimento As String = ""
        Dim ArtCodice As String = ""
        Dim ArtDescr As String = ""
        Dim ArtCateg As String = ""
        Dim ArtCodUM As String = ""
        Dim ArtDescUM As String = ""
        Dim ArtQxC As String = ""
        Dim ArtCapacita As String = ""
        Dim ArtCodFor As String = ""

        Dim ArtCategCodice As String = ""
        Dim ArtCateg2 As String = ""
        Dim ArtCategCodice2 As String = ""
        Dim ArtCateg3 As String = ""
        Dim ArtCategCodice3 As String = ""

        Dim percorso As String = gPercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")

        Dim Nomefile As String
        Dim cn As New SqlConnection
        cn.ConnectionString = Globale_SH.StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Nomefile = percorso & "\CDA_ART_" & datariferimento.ToString.Trim & ".txt"
                ' LblMonitorFile.Text = "ARTICOLI : " & Nomefile

                Dim xx As New System.IO.FileInfo(Nomefile)

                Dim FileLen As Integer = 0
                If Struttura_socio.Flag_WH_20 = 0 Then
                    FileLen = CInt((xx.Length - 7) / 153) '' + 1
                Else
                    FileLen = Int((xx.Length - 7) / 305) + 1
                End If
                'ProgressBar1.Maximum = FileLen

                Dim numeroinsert As Integer = 0
                Dim querytotale As String = ""

                Using SeqReader As New Microsoft.VisualBasic.FileIO.TextFieldParser(Nomefile)
                    SeqReader.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.FixedWidth
                    SeqReader.TrimWhiteSpace = False
                    Dim mdwh20 As Boolean = False
                    If Struttura_socio.Flag_WH_20 = 0 Then
                        ' imposto i campi fissi
                        ' 0 -             datariferimento = Mid(riga, 1, 6)
                        ' 1 -             ArtCodice = Mid(riga, 7, 20)
                        ' 2 -             ArtDescr = Mid(riga, 27, 50)
                        ' 3 -             ArtCateg = Mid(riga, 77, 30)
                        ' 4 -             ArtCodUM = Mid(riga, 107, 4)
                        ' 5 -             ArtDescUM = Mid(riga, 111, 20)
                        ' 6 -             ArtQxC = Mid(riga, 131, 4)
                        ' 7 -             ArtCapacita = Mid(riga, 135, 5)
                        ' 8 -             ArtCodFor = Mid(riga, 140, 12)
                        '------------------------
                        SeqReader.SetFieldWidths(6, 20, 50, 30, 4, 20, 4, 5, -1) '12)
                        mdwh20 = False
                    Else

                        ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                        ' 1 - Codice Articolo	            Testo	    20	
                        ' 2 - Descrizione Articolo	        Testo	    128	
                        ' 3 - Codice Categoria 1	        Testo	    8	Codice Primo livello di classificazione articoli
                        ' 4 - Descrizione Categoria 1	    Testo	    30	Descrizione Primo livello di classificazione articoli
                        ' 5 - Codice Categoria 2	        Testo	    8	Codice Secondo livello di classificazione
                        ' 6 - Descrizione Categoria 2       Testo	    30	Descrizione Secondo livello di classificazione
                        ' 7 - Codice Categoria 3	        Testo	    8	Codice Terzo livello di classificazione
                        ' 8 - Descrizione Categoria 3	    Testo	    30	Descrizione Terzo livello di classificazione
                        ' 9 - Codice Unità di Misura	    Testo	    4	Codice della tipologia di collo (es: cartone o cassa)
                        '10 - Descrizione Unità di Misura	Testo	    20	Descrizione della tipologia di collo
                        '11 - QxC	                        Numerico	4	Identifica la “Quantità pezzi per collo”
                        '12 - Capacità	                    Decimale	3.3	3 interi + separatore + 3 decimali
                        '
                        ' Non è più richiesto il codice fornitore preferenziale precedentemente contemplato.
                        '
                        SeqReader.SetFieldWidths(6, 20, 128, 8, 30, 8, 30, 8, 30, 4, 20, 4, -1) '12)
                        mdwh20 = True
                    End If
                    Dim currentRow As String()
                    records = 0
                    While Not SeqReader.EndOfData
                        Application.DoEvents()
                        Try
                            'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            'Application.DoEvents()
                            records += 1
                            'If records <= ProgressBar1.Maximum Then
                            '    ProgressBar1.Value = records
                            'End If
                            currentRow = SeqReader.ReadFields()
                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            ''
                            '' spacchetto i dati 
                            datariferimento = currentRow(0).ToUpper.Trim



                            If Not mdwh20 Then
                                '' luglio 2018 - bypass errore codici riciclati/cessati con blank iniziali
                                If currentRow(1).StartsWith(" ") Then
                                    ArtCodice = currentRow(1).ToUpper.TrimEnd(" ").Replace(" ", "*").Replace("'", "''")
                                Else
                                    ArtCodice = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                End If
                                'ArtCodice = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                ArtDescr = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                ArtCateg = currentRow(3).ToUpper.Trim.Replace("'", "''")
                                ArtCodUM = currentRow(4).ToUpper.Trim.Replace("'", "''")
                                ArtDescUM = currentRow(5).ToUpper.Trim.Replace("'", "''")
                                ArtQxC = currentRow(6).ToUpper.Trim.Replace(",", ".")
                                ArtCapacita = currentRow(7).ToUpper.Trim.Replace(",", ".")
                                ArtCodFor = currentRow(8).ToUpper.Trim.Replace("'", "''")
                                ' metto a vuoto i campi nuovi

                                ArtCategCodice = "''"
                                ArtCateg2 = "''"
                                ArtCategCodice2 = "''"
                                ArtCateg3 = "''"
                                ArtCategCodice3 = "''"
                            Else
                                ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                                ' marzo 2018 - non normalizzo il codice articolo del socio 
                                'ArtCodice = currentRow(1).ToUpper.Trim.Replace("'", "''")

                                'ArtCodice = currentRow(1).Trim.Replace("'", "''")
                                '' luglio 2018 - bypass errore codici riciclati/cessati con blank iniziali
                                If currentRow(1).StartsWith(" ") Then
                                    ArtCodice = currentRow(1).TrimEnd(" ").Replace(" ", "*").Replace("'", "''")
                                Else
                                    ArtCodice = currentRow(1).Trim.Replace("'", "''")
                                End If
                                ArtDescr = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                ArtCateg = currentRow(4).ToUpper.Trim.Replace("'", "''") '' è la descrizione

                                ArtCategCodice = currentRow(3).ToUpper.Trim.Replace("'", "''")
                                ArtCateg2 = currentRow(6).ToUpper.Trim.Replace("'", "''")
                                ArtCategCodice2 = currentRow(5).ToUpper.Trim.Replace("'", "''")
                                ArtCateg3 = currentRow(8).ToUpper.Trim.Replace("'", "''")
                                ArtCategCodice3 = currentRow(7).ToUpper.Trim.Replace("'", "''")

                                ArtCodUM = currentRow(9).ToUpper.Trim.Replace("'", "''")
                                ArtDescUM = currentRow(10).ToUpper.Trim.Replace("'", "''")
                                ArtQxC = currentRow(11).ToUpper.Trim.Replace(",", ".")
                                ArtCapacita = currentRow(12).ToUpper.Trim.Replace(",", ".")
                                ArtCodFor = ""
                            End If

                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                'ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Articoli where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TI_Articoli_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                            End If
                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            '' creo la query di inserimento

                            sqlstr += " ("
                            sqlstr += Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                            sqlstr += Struttura_socio.PoloID.Trim & "," & vbCrLf
                            sqlstr += datariferimento & ","
                            sqlstr += "'" & ArtCodice.Trim & "',"
                            sqlstr += "'" & ArtDescr.Trim & "',"
                            sqlstr += "'" & ArtCateg.Trim & "',"
                            sqlstr += "'" & ArtCodUM.Trim & "',"
                            sqlstr += "'" & ArtDescUM.Trim & "',"

                            sqlstr += "0" & ArtQxC.Trim & ","
                            sqlstr += "0" & ArtCapacita.Trim & ","
                            sqlstr += "'" & ArtCodFor.Trim & "',"

                            sqlstr += "'" & ArtCategCodice.Trim & "',"
                            sqlstr += "'" & ArtCateg2.Trim & "',"
                            sqlstr += "'" & ArtCategCodice2.Trim & "',"
                            sqlstr += "'" & ArtCateg3.Trim & "',"
                            sqlstr += "'" & ArtCategCodice3.Trim & "'"


                            sqlstr += ")," & vbCrLf
                            numeroinsert += 1
                            If numeroinsert = 250 Then
                                'sqlCommand.CommandText = querytotale
                                sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                'querytotale = ""
                                sqlstr = ""
                                numeroinsert = 0
                                Console.Write(records)
                                Console.Write(vbCr)
                                'Else
                                '    querytotale = querytotale & sqlstr & vbCrLf
                            End If

                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            If ex.LineNumber >= FileLen Then
                                ' ultimo record, non è un errore
                                'ZipList.Items.Add("Fine File Raggiunta.")
                            Else

                                'ZipList.Items.Add("record " & records.ToString & " con errore -> " & ex.Message)
                                strlog.Append(vbCrLf).Append("** errore (1) record " & records.ToString).Append(" con errore -> ").Append(ex.Message)
                                recordsErrati += 1
                            End If
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                        Console.Write(records)
                        Console.Write(vbCr)
                    End If
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"

                    '' Era remmato, accorti in dicembre per CANTINE BOZZZA. 
                    '' Se ricompilato prima di chiusra dicembre 2023 lasciare REM
                    '' serve per recuperare in toto BOZZA una volta chiuso il 2023.



                    CaricaArticoli_DWH = recordsErrati


                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaArticoli_DWH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaArticoli_DWH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()

    End Function
    Public Shared Function CaricaVendite_DWH(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Vendite " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TI_Vendite_Periodo, " & vbCrLf
        sqlstr0 += "TI_Clienti_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TI_Vendite_Pezzi, " & vbCrLf
        sqlstr0 += "TI_Vendite_Valore, " & vbCrLf
        ' nuovi campi-
        sqlstr0 += "TI_Vendite_Data_DDT, " & vbCrLf
        sqlstr0 += "TI_Vendite_Numero_DDT, " & vbCrLf
        sqlstr0 += "TI_Vendite_Tipo_Doc, " & vbCrLf
        sqlstr0 += "TI_Vendite_Filiale, " & vbCrLf
        sqlstr0 += "TI_Vendite_Pdc, " & vbCrLf
        sqlstr0 += "TI_Vendite_Listino, " & vbCrLf
        sqlstr0 += "TI_Vendite_Omaggi " & vbCrLf

        sqlstr0 += ") "
        sqlstr0 += " values"

        Dim sqlstr As String = ""

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0
        'Dim datariferimento As String

        Dim VenCli As String
        Dim VenArt As String
        Dim VenPezzi As String
        Dim VenValore As String



        Dim VenDataDDT As String
        Dim VenNumeroDDT As String
        Dim VenTipoDocumento As String
        Dim VenCodiceFilieale As String
        Dim VenPdc As String
        Dim VenListino As String
        Dim VenOmaggi As String

        Dim percorso As String = gPercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")
        Dim Nomefile As String
        Dim cn As New SqlConnection
        cn.ConnectionString = Globale_SH.StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Nomefile = percorso & "\CDA_VEN_" & datariferimento.ToString.Trim & ".txt"
                'LblMonitorFile.Text = "VENDITE : " & Nomefile

                Dim xx As New System.IO.FileInfo(Nomefile)
                Dim FileLen As Integer = 0
                If Struttura_socio.Flag_WH_20 = 0 Then
                    FileLen = CInt((xx.Length - 7) / 55) + 1
                Else
                    FileLen = CInt((xx.Length - 7) / 117) + 1
                End If
                'ProgressBar1.Maximum = FileLen

                Using SeqReader As New Microsoft.VisualBasic.FileIO.TextFieldParser(Nomefile)
                    SeqReader.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.FixedWidth
                    SeqReader.TrimWhiteSpace = False
                    Dim mdwh20 As Boolean = False
                    If Struttura_socio.Flag_WH_20 = 0 Then
                        ' imposto i campi fissi
                        ' 0 - datariferimento = Mid(riga, 1, 6)
                        ' 1 - VenCli = Replace(Mid(riga, 7, 12), "'", "''")
                        ' 2 - VenArt = Replace(Mid(riga, 19, 20), "'", "''")
                        ' 3 - VenPezzi = Mid(riga, 39, 6)
                        ' 4 - VenValore = Replace(Mid(riga, 45, 9), ",", ".")

                        SeqReader.SetFieldWidths(6, 12, 20, 6, 9)
                        mdwh20 = False
                    Else
                        ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                        ' 1 - Data DDT	                    Numerico	8	Formato yyyymmdd
                        ' 2 - Numero DDT	                Testo	    12	
                        ' 3 - Tipo documento	            Testo	    1	“V” vendita, “R” reso da cliente
                        ' 4 - Codice Filiale	            Testo	    8	Codice che identifica la filiale di riferimento da cui è partita la vendita (es. deposito 1, deposito 2, cash & carry, ecc ...)
                        ' 5 - Codice Cliente	            Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                        ' 6 - Codice PdC	                Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                        ' 7 - Codice Articolo	            Testo	    20	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Articoli
                        ' 8 - Quantità Venduto	            Numerico	8	La quantità riga vendita al netto degli omaggi espresso in unità minima (es. pezzi, bottiglie, fusti). In caso di quantità negative il segno “-“ deve essere scritto alla posizione 80. *
                        ' 9 - Valore Venduto Netto	        Decimale	8.2	8 interi + separatore (.) + 2 decimali. È il valore in € comprensivo di accisa, al netto degli sconti e dell’ IVA. In caso di valori negativi il segno “-“ deve essere scritto alla posizione 88.
                        '10 - Prezzo listino Vendita	    Decimale	5.3	5 interi + separatore (.) + 3 decimali. È il valore di listino (comprensivo di accisa e al netto IVA) applicato all’articolo per quel cliente in questo documento al lordo degli sconti (in alternativa passare il valore di listino in vigore alla data di estrazione).
                        '11 - Quantità Omaggio	            Numerico	8	È il totale omaggi per articolo/documento espresso in unità minima (es. pezzi, bottiglie, fusti) *
                        SeqReader.SetFieldWidths(6, 8, 12, 1, 8, 12, 12, 20, 8, 11, 9, 8)
                        mdwh20 = True
                    End If
                    Dim currentRow As String()
                    Dim numeroinsert As Integer = 0
                    Dim querytotale As String = ""
                    records = 0
                    While Not SeqReader.EndOfData
                        Application.DoEvents()
                        Try
                            'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            'Application.DoEvents()
                            records += 1
                            'If records <= ProgressBar1.Maximum Then
                            '    ProgressBar1.Value = records
                            'End If
                            currentRow = SeqReader.ReadFields()
                            ''
                            '' spacchetto i dati 
                            If Not mdwh20 Then
                                datariferimento = currentRow(0).ToUpper.Trim
                                VenCli = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                VenArt = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                VenPezzi = currentRow(3).ToUpper.Trim.Replace(",", ".")
                                VenValore = currentRow(4).ToUpper.Trim.Replace(",", ".")
                                VenDataDDT = datariferimento & "01" ' forzo il primo del mese
                                VenNumeroDDT = "0" ' forzo 0
                                VenTipoDocumento = "V"  '' per default DWH 1.0
                                VenCodiceFilieale = Struttura_socio.SocioID.ToString.Trim '' per default DWH 1.0 = socio
                                VenPdc = currentRow(1).ToUpper.Trim.Replace("'", "''") '' per default DWH 1.0 = cliente
                                VenListino = "0"
                                VenOmaggi = "0"
                            Else
                                ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                                ' 1 - Data DDT	                    Numerico	8	Formato yyyymmdd
                                ' 2 - Numero DDT	                Testo	    12	
                                ' 3 - Tipo documento	            Testo	    1	“V” vendita, “R” reso da cliente
                                ' 4 - Codice Filiale	            Testo	    8	Codice che identifica la filiale di riferimento da cui è partita la vendita (es. deposito 1, deposito 2, cash & carry, ecc ...)
                                ' 5 - Codice Cliente	            Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                                ' 6 - Codice PdC	                Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                                ' 7 - Codice Articolo	            Testo	    20	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Articoli
                                ' 8 - Quantità Venduto	            Numerico	8	La quantità riga vendita al netto degli omaggi espresso in unità minima (es. pezzi, bottiglie, fusti). In caso di quantità negative il segno “-“ deve essere scritto alla posizione 80. *
                                ' 9 - Valore Venduto Netto	        Decimale	8.2	8 interi + separatore (.) + 2 decimali. È il valore in € comprensivo di accisa, al netto degli sconti e dell’ IVA. In caso di valori negativi il segno “-“ deve essere scritto alla posizione 88.
                                '10 - Prezzo listino Vendita	    Decimale	5.3	5 interi + separatore (.) + 3 decimali. È il valore di listino (comprensivo di accisa e al netto IVA) applicato all’articolo per quel cliente in questo documento al lordo degli sconti (in alternativa passare il valore di listino in vigore alla data di estrazione).
                                '11 - Quantità Omaggio	            Numerico	8	È il totale omaggi per articolo/documento espresso in unità minima (es. pezzi, bottiglie, fusti) *

                                datariferimento = currentRow(0).ToUpper.Trim
                                VenDataDDT = currentRow(1).ToUpper.Trim
                                VenNumeroDDT = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                VenTipoDocumento = currentRow(3).ToUpper.Trim.Replace("'", "''")
                                VenCodiceFilieale = currentRow(4).ToUpper.Trim.Replace("'", "''")
                                VenCli = currentRow(5).ToUpper.Trim.Replace("'", "''")
                                VenPdc = currentRow(6).ToUpper.Trim.Replace("'", "''")
                                VenArt = currentRow(7).ToUpper.Trim.Replace("'", "''")
                                VenPezzi = currentRow(8).ToUpper.Trim.Replace(",", ".")
                                VenValore = currentRow(9).ToUpper.Trim.Replace(",", ".")
                                VenListino = currentRow(10).ToUpper.Trim.Replace(",", ".")
                                VenOmaggi = currentRow(11).ToUpper.Trim.Replace(",", ".")
                                If IsNumeric(VenOmaggi) Then
                                    ' sommo la quantità omaggi alla qtavenduto
                                    VenPezzi = CStr(CInt(currentRow(8)) + CInt(currentRow(11))).Replace(",", ".").Trim
                                End If


                                '' verifica se sitratta di "R" esi
                                If VenTipoDocumento.Trim.ToUpper = "R" Then

                                    VenPezzi = "-" & VenPezzi.Replace("-", "")
                                    VenOmaggi = "-" & CInt(VenOmaggi).ToString.Replace(",", ".").Replace("-", "")

                                    VenValore = (Val(VenValore.Replace("-", "")) * -1).ToString.Replace(",", ".").Trim
                                End If
                            End If



                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                'ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Vendite where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TI_Vendite_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                            End If
                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            '' creo la query di inserimento
                            If Val(VenPezzi) = 0 And Val(VenValore) = 0 And Val(VenOmaggi) = 0 Then
                                recordsSkip += 1
                            Else
                                '' creo la query di inserimento
                                'sqlstr = "insert into TI_Vendite " & vbCrLf
                                'sqlstr += "(TC_Soci_Codice," & vbCrLf
                                'sqlstr += "TC_Soci_Polo, " & vbCrLf
                                'sqlstr += "TI_Vendite_Periodo, " & vbCrLf
                                'sqlstr += "TI_Clienti_Codice, " & vbCrLf
                                'sqlstr += "TI_Articoli_Codice, " & vbCrLf
                                'sqlstr += "TI_Vendite_Pezzi, " & vbCrLf
                                'sqlstr += "TI_Vendite_Valore, " & vbCrLf
                                '' nuovi campi-
                                'sqlstr += "TI_Vendite_Data_DDT, " & vbCrLf
                                'sqlstr += "TI_Vendite_Numero_DDT, " & vbCrLf
                                'sqlstr += "TI_Vendite_Tipo_Doc, " & vbCrLf
                                'sqlstr += "TI_Vendite_Filiale, " & vbCrLf
                                'sqlstr += "TI_Vendite_Pdc, " & vbCrLf
                                'sqlstr += "TI_Vendite_Listino, " & vbCrLf
                                'sqlstr += "TI_Vendite_Omaggi " & vbCrLf
                                'sqlstr += ") "
                                sqlstr += " ("
                                sqlstr += Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                                sqlstr += Struttura_socio.PoloID.Trim & "," & vbCrLf
                                sqlstr += datariferimento & "," & vbCrLf
                                sqlstr += "'" & VenCli.Trim & "'," & vbCrLf
                                sqlstr += "'" & VenArt.Trim & "'," & vbCrLf
                                sqlstr += "" & VenPezzi.Trim & "," & vbCrLf
                                sqlstr += "" & VenValore.Trim & "," & vbCrLf
                                '' nuovi campi
                                sqlstr += "'" & VenDataDDT.Trim & "'," & vbCrLf
                                sqlstr += "'" & VenNumeroDDT.Trim & "'," & vbCrLf
                                sqlstr += "'" & VenTipoDocumento.Trim & "'," & vbCrLf
                                sqlstr += "'" & VenCodiceFilieale.Trim & "'," & vbCrLf
                                sqlstr += "'" & VenPdc.Trim & "'," & vbCrLf
                                sqlstr += "" & VenListino.Trim & " ," & vbCrLf
                                sqlstr += "" & VenOmaggi.Trim & "" & vbCrLf

                                sqlstr += ")," & vbCrLf
                                numeroinsert += 1
                                'If records = 7500 Then
                                '    Debug.Print("aa")
                                'End If
                                If numeroinsert = 250 Then
                                    Console.Write(records)
                                    Console.Write(vbCr)
                                    sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    querytotale = ""
                                    numeroinsert = 0
                                    sqlstr = ""
                                    'Else
                                    '    querytotale = querytotale & sqlstr & vbCrLf
                                End If
                            End If
                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            If ex.LineNumber >= FileLen - 1 Then
                                ' ultimo record, non è un errore
                                'ZipList.Items.Add("Fine File Raggiunta.")
                            Else
                                strlog.Append(vbCrLf).Append("** errore (1) record " & records.ToString).Append(" con errore -> ").Append(ex.Message)
                                recordsErrati += 1
                            End If
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        Console.Write(records)
                        Console.Write(vbCr)
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaVendite_DWH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaVendite_DWH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaVendite_DWH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()

    End Function
    Public Shared Function CaricaAcquisti_DWH(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Acquisti "
        sqlstr0 += "(TC_Soci_Codice,"
        sqlstr0 += "TC_Soci_Polo, "
        sqlstr0 += "TI_Acquisti_Periodo, "
        sqlstr0 += "TI_Articoli_Codice, "
        sqlstr0 += "TI_Acquisti_Pezzi, "
        sqlstr0 += "TI_Acquisti_Valore, "

        sqlstr0 += "TI_Acquisti_Data_Bolla, "
        sqlstr0 += "TI_Acquisti_Numero_Bolla, "
        sqlstr0 += "TI_Acquisti_Tipo_Documento, "
        sqlstr0 += "TI_Acquisti_Cod_Fornitore, "
        sqlstr0 += "TI_Acquisti_Omaggio "

        sqlstr0 += ") "
        sqlstr0 += " values "
        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0
        'Dim datariferimento As String
        Dim AcqArt As String
        Dim AcqPezzi As String
        Dim AcqValore As String

        Dim AcqDataBolla As String
        Dim AcqNumeroBolla As String
        Dim AcqTipoDoc As String
        Dim AcqCodForn As String
        Dim AcqOmaggi As String

        Dim percorso As String = gPercorsoFtp & "files" & Struttura_socio.SocioID.ToString.Trim.PadLeft(3, "0")

        Dim Nomefile As String
        Dim cn As New SqlConnection
        cn.ConnectionString = Globale_SH.StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Nomefile = percorso & "\CDA_ACQ_" & datariferimento.ToString.Trim & ".txt"
                'LblMonitorFile.Text = "ACQUISTI : " & Nomefile

                Dim xx As New System.IO.FileInfo(Nomefile)

                Dim FileLen As Integer = 0
                If Struttura_socio.Flag_WH_20 = 0 Then
                    FileLen = CInt((xx.Length - 7) / 43) + 1
                Else
                    FileLen = CInt((xx.Length - 7) / 86) + 1
                End If
                ' ProgressBar1.Maximum = FileLen
                Using SeqReader As New Microsoft.VisualBasic.FileIO.TextFieldParser(Nomefile)

                    Dim numeroinsert As Integer = 0
                    Dim querytotale As String = ""

                    SeqReader.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.FixedWidth
                    SeqReader.TrimWhiteSpace = False
                    Dim mdwh20 As Boolean = False
                    If Struttura_socio.Flag_WH_20 = 0 Then
                        ' imposto i campi fissi
                        ' 0 - datariferimento = Mid(riga, 1, 6)
                        ' 1 - AcqArt = Replace(Mid(riga, 7, 20), "'", "''")
                        ' 2 - AcqPezzi = Mid(riga, 27, 6)
                        ' 3 - AcqValore = Replace(Mid(riga, 33, 9), ",", ".")
                        SeqReader.SetFieldWidths(6, 20, 6, 9)
                        mdwh20 = False
                    Else
                        ' 0 - Periodo di riferimento	        Numerico	6	Formato yyyymm come per il nome del flusso
                        ' 1 - Data Bolla di carico	            Numerico	8	Formato yyyymmdd
                        ' 2 - Num protocollo Bolla di carico	Testo	    12	
                        ' 3 - Tipo documento	                Testo	    1	“A” acquisto, “R” reso a fornitore
                        ' 4 - Codice Fornitore	                Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Fornitori
                        ' 5 - Codice Articolo	                Testo	    20	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Articoli
                        ' 6 - Quantità Acquisto	                Numerico	8	La quantità riga d’acquisto al netto degli omaggi espresso in unità minima (es. pezzi, bottiglie, fusti). In caso di valori negativi il segno “-“ deve essere scritto alla posizione 60. *
                        ' 7 - Valore Acquisto	                Decimale	8.2	8 interi + separatore (.) + 2 decimali. È il valore in € della riga di acquisto comprensivo di accisa, sconti e al netto IVA. In caso di valori negativi il segno “-“ deve essere scritto alla posizione 68.
                        ' 8 - Quantità Omaggi	                numerico	6	È il totale omaggi per articolo/documento espresso in unità minima (es. pezzi, bottiglie, fusti) *
                        SeqReader.SetFieldWidths(6, 8, 12, 1, 12, 20, 8, 11, 6)
                        mdwh20 = True
                    End If
                    Dim currentRow As String()
                    records = 0
                    While Not SeqReader.EndOfData
                        Application.DoEvents()
                        Try

                            'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            'Application.DoEvents()
                            records += 1
                            'If records <= ProgressBar1.Maximum Then
                            '    ProgressBar1.Value = records
                            'End If
                            currentRow = SeqReader.ReadFields()
                            If currentRow(0).ToUpper.Trim = "**EOF*" Then            '' ultimo record esco
                                Exit While
                            End If
                            'Select Case currentRow(5).ToUpper.Trim.Replace("'", "''")
                            'Case "D2179", "D2187", "D2150", "D0200", "D3090"
                            '    Debug.Print(currentRow(5).ToUpper.Trim.Replace("'", "''"))

                            ''
                            '' spacchetto i dati 
                            If Not mdwh20 Then
                                datariferimento = currentRow(0).ToUpper.Trim
                                AcqArt = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                AcqPezzi = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                AcqValore = currentRow(3).ToUpper.Trim.Replace(",", ".")
                                AcqDataBolla = datariferimento & "01" '' forzo il primo del mese
                                AcqNumeroBolla = "0" '' forzo 0
                                AcqTipoDoc = "A" ' default per DWH 1.0
                                AcqCodForn = ""
                                AcqOmaggi = "0"
                            Else
                                datariferimento = currentRow(0).ToUpper.Trim
                                AcqDataBolla = currentRow(1).ToUpper.Trim.Replace("'", "''")
                                AcqNumeroBolla = currentRow(2).ToUpper.Trim.Replace("'", "''")
                                AcqTipoDoc = currentRow(3).ToUpper.Trim.Replace("'", "''")
                                AcqCodForn = currentRow(4).ToUpper.Trim.Replace("'", "''")
                                AcqArt = currentRow(5).ToUpper.Trim.Replace("'", "''")
                                AcqPezzi = currentRow(6).ToUpper.Trim.Replace(",", ".")
                                AcqValore = currentRow(7).ToUpper.Trim.Replace(",", ".")
                                If IsNumeric(currentRow(8).ToUpper.Trim.Replace(",", ".")) Then
                                    AcqOmaggi = currentRow(8).ToUpper.Trim.Replace(",", ".")
                                Else
                                    AcqOmaggi = "0" & currentRow(8).ToUpper.Trim.Replace(",", ".")
                                End If
                                If IsNumeric(AcqOmaggi) Then
                                    ' sommo la quantità omaggi alla AcqPezzi
                                    AcqPezzi = CStr(CInt(currentRow(6)) + CInt(AcqOmaggi)).Replace(",", ".").Trim

                                End If


                                '' verifica se sitratta di "R" esi
                                If AcqTipoDoc.Trim.ToUpper = "R" Then

                                    AcqPezzi = "-" & AcqPezzi.Replace("-", "")
                                    AcqOmaggi = "-" & CInt(AcqOmaggi).ToString.Replace(",", ".").Replace("-", "")
                                    AcqValore = (Val(AcqValore.Replace("-", "")) * -1).ToString.Replace(",", ".").Trim
                                End If
                            End If


                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                'ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Acquisti where TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & " and TI_Acquisti_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                            End If

                            '' creo la query di inserimento
                            If Val(AcqPezzi) = 0 And Val(AcqValore) = 0 And Val(AcqOmaggi) = 0 Then
                                recordsSkip += 1
                            Else
                                '' Dicembre 2019 -
                                '' Controllo importi:
                                '' forzato a ZERO importo acquisto se pezzi acquisto = 0 e pezzi omaggio >0

                                If Val(AcqOmaggi) <> 0 And Val(AcqPezzi) = 0 Then
                                    AcqValore = "0"
                                End If
                                '' fine Dicembre 2019

                                '' creo la query di inserimento
                                'sqlstr = "insert into TI_Acquisti "
                                'sqlstr += "(TC_Soci_Codice,"
                                'sqlstr += "TC_Soci_Polo, "
                                'sqlstr += "TI_Acquisti_Periodo, "
                                'sqlstr += "TI_Articoli_Codice, "
                                'sqlstr += "TI_Acquisti_Pezzi, "
                                'sqlstr += "TI_Acquisti_Valore, "

                                'sqlstr += "TI_Acquisti_Data_Bolla, "
                                'sqlstr += "TI_Acquisti_Numero_Bolla, "
                                'sqlstr += "TI_Acquisti_Tipo_Documento, "
                                'sqlstr += "TI_Acquisti_Cod_Fornitore, "
                                'sqlstr += "TI_Acquisti_Omaggio "

                                'sqlstr += ") "
                                sqlstr += " ("
                                sqlstr += Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                                sqlstr += Struttura_socio.PoloID.Trim & "," & vbCrLf
                                sqlstr += datariferimento & "," & vbCrLf
                                sqlstr += "'" & AcqArt.Trim & "'," & vbCrLf
                                sqlstr += "" & AcqPezzi.Trim & "," & vbCrLf
                                sqlstr += "" & AcqValore.Trim & "," & vbCrLf


                                sqlstr += "'" & AcqDataBolla.Trim & "'," & vbCrLf
                                sqlstr += "'" & AcqNumeroBolla.Trim & "'," & vbCrLf
                                sqlstr += "'" & AcqTipoDoc.Trim & "'," & vbCrLf
                                sqlstr += "'" & AcqCodForn.Trim & "'," & vbCrLf
                                sqlstr += "" & AcqOmaggi.Trim & "" & vbCrLf

                                sqlstr += ")," & vbCrLf
                                Debug.Print(sqlstr)
                                numeroinsert += 1
                                If numeroinsert = 250 Then

                                    sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                    'sqlCommand.CommandText = querytotale
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    sqlstr = ""
                                    querytotale = ""
                                    numeroinsert = 0
                                    'Else
                                    '    querytotale = querytotale & sqlstr & vbCrLf
                                End If

                            End If
                            'End Select
                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            If ex.LineNumber >= FileLen Then
                                ' ultimo record, non è un errore
                                'ZipList.Items.Add("Fine File Raggiunta.")
                            Else

                                'ZipList.Items.Add("record " & records.ToString & " con errore -> " & ex.Message)
                                strlog.Append(vbCrLf).Append("** errore (1) record " & records.ToString).Append(" con errore -> ").Append(ex.Message)
                                recordsErrati += 1
                            End If
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaAcquisti_DWH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaAcquisti_DWH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaAcquisti_DWH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()

    End Function
    Public Shared Function CaricaCliente_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal PosizioneCategoria As Integer, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        ' interfaccia con db Mysql per portare sulla ti_clienti i dati anafrafici

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql STAGING
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommand.Connection = mySqlConn

        ''MySQL INTEGRATION
        'Dim mySqlConnInt As New MySql.Data.MySqlClient.MySqlConnection
        'Dim MysqlCommandInt As New MySql.Data.MySqlClient.MySqlCommand

        'Dim MysqlReaderInt As MySql.Data.MySqlClient.MySqlDataReader
        'mySqlConnInt.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_integration")
        'MysqlCommandInt.Connection = mySqlConn

        ' query lettura da integration per dati aggiuntivi anagrafe
        'Dim MysqlstrInt As String = ""
        'MysqlstrInt = " select soggetto.*" & vbCrLf
        'MysqlstrInt &= " from cippone_integration.soggetto" & vbCrLf
        'MysqlstrInt &= "	inner join (" & vbCrLf
        'MysqlstrInt &= "				SELECT " & vbCrLf
        'MysqlstrInt &= "					max(id_soggetto) as id_soggetto, id_cliente, cliente_fatturazione_id,tipo_anagrafica_cliente " & vbCrLf
        'MysqlstrInt &= "				FROM " & vbCrLf
        'MysqlstrInt &= "					cippone_integration.soggetto" & vbCrLf
        'If Gestionale = "B" Then
        '    MysqlstrInt &= "                where tipo_anagrafica_cliente='E'"
        'ElseIf Gestionale = "D" Then
        '    MysqlstrInt &= "                where tipo_anagrafica_cliente<>'F'"
        'End If
        'MysqlstrInt &= "				group by " & vbCrLf
        'MysqlstrInt &= "					id_cliente, cliente_fatturazione_id,tipo_anagrafica_cliente " & vbCrLf
        'MysqlstrInt &= "				) ultimo " & vbCrLf
        'MysqlstrInt &= "	on soggetto.id_soggetto = ultimo.id_soggetto" & vbCrLf

        Dim Mysqlstr As String = ""
        Mysqlstr &= " Select" & vbCrLf
        Mysqlstr &= " 	cliente.id_cliente," & vbCrLf
        Mysqlstr &= "   cliente.id_categoria_cliente_1," & vbCrLf   ' posizione 1 categoria cliente
        Mysqlstr &= "	cliente.id_categoria_cliente_2," & vbCrLf   ' posizione 2
        Mysqlstr &= "	cliente.id_categoria_cliente_3," & vbCrLf   ' posizione 3
        Mysqlstr &= "	cliente.id_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "   cliente.id_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "   cliente.id_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "   cliente.id_categoria_cliente_8," & vbCrLf   ' posizione 8
        Mysqlstr &= "   cliente.tipo_anagrafica_cliente," & vbCrLf
        Mysqlstr &= "   cliente.id_agente," & vbCrLf
        Mysqlstr &= "   cliente.id_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "   cliente.tipo_anagrafica_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "   cliente.id_stato_cliente," & vbCrLf
        Mysqlstr &= "   coalesce(cliente.id_categoria_cliente_8," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_3," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_2," & vbCrLf
        Mysqlstr &= "	cliente.id_categoria_cliente_1) as id_categoria_cliente," & vbCrLf

        Mysqlstr &= "   if(ifnull(cliente.insegna,'')='',cliente.ragione_sociale,cliente.insegna) as insegna," & vbCrLf
        Mysqlstr &= "   cliente.ragione_sociale," & vbCrLf
        Mysqlstr &= "   cliente.indirizzo," & vbCrLf
        Mysqlstr &= "   cliente.cap," & vbCrLf
        Mysqlstr &= "   cliente.citta," & vbCrLf
        Mysqlstr &= "   cliente.provincia," & vbCrLf
        Mysqlstr &= "   cliente.giorni_consegna," & vbCrLf
        Mysqlstr &= "   cliente.tipo_persona," & vbCrLf
        Mysqlstr &= "   cliente.giorni_chiusura," & vbCrLf
        Mysqlstr &= "   cliente.giorni_visita," & vbCrLf

        'Mysqlstr &= "   id_listino," & vbCrLf
        'Mysqlstr &= "   id_tipo_pagamento," & vbCrLf

        Mysqlstr &= "   cliente.telefono," & vbCrLf
        Mysqlstr &= "   cliente.fax," & vbCrLf
        Mysqlstr &= "   cliente.piva," & vbCrLf
        Mysqlstr &= "   cliente.email," & vbCrLf
        Mysqlstr &= "   cliente.codice_fiscale," & vbCrLf
        Mysqlstr &= "   cliente.banca," & vbCrLf
        Mysqlstr &= "   cliente.iban," & vbCrLf
        Mysqlstr &= "   cliente.telefono_cellulare," & vbCrLf
        Mysqlstr &= "   cliente.url_sito_web," & vbCrLf
        Mysqlstr &= "   cliente.pagina_facebook," & vbCrLf
        Mysqlstr &= "   cliente.id_magazzino," & vbCrLf
        Mysqlstr &= "   cliente.indirizzo_skype," & vbCrLf
        Mysqlstr &= "   cliente.username_twitter," & vbCrLf
        Mysqlstr &= "   cliente.id_giro_consegna," & vbCrLf
        Mysqlstr &= "   cliente.id_cliente_cond_commerciali," & vbCrLf
        Mysqlstr &= "   cliente.tipo_anagrafica_cliente_cond_commerciali," & vbCrLf
        Mysqlstr &= "   cliente.flag_esente_iva," & vbCrLf
        Mysqlstr &= "   cliente.flag_attivare_canvass," & vbCrLf
        Mysqlstr &= "   cliente.flag_attivare_condiz_commerc " & vbCrLf

        ' agosto 2018 - cambiato puntamento alla tabella storico clienti
        'Mysqlstr &= " FROM cliente " & vbCrLf
        Mysqlstr &= " FROM cda_bi." & dbSocio.Trim & "_clienti_storico cliente " & vbCrLf

        Mysqlstr &= " left join (" & vbCrLf
        Mysqlstr &= "             Select distinct" & vbCrLf
        Mysqlstr &= "             consegna.id_cliente," & vbCrLf
        Mysqlstr &= "             consegna.tipo_anagrafica_cliente" & vbCrLf
        Mysqlstr &= "             FROM " & dbSocio.Trim & "_staging.consegna " & vbCrLf
        Mysqlstr &= "             where " & vbCrLf
        Mysqlstr &= "             substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento.ToString & "'" & vbCrLf
        Mysqlstr &= "             ) attivi on" & vbCrLf
        Mysqlstr &= "             attivi.id_cliente = cliente.id_cliente" & vbCrLf
        Mysqlstr &= "             and " & vbCrLf
        Mysqlstr &= "             attivi.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf
        If Gestionale = "B" Then
            Mysqlstr &= "   and cliente.tipo_anagrafica_cliente='E'" & vbCrLf
        ElseIf Gestionale = "D" Then
            Mysqlstr &= "   and cliente.tipo_anagrafica_cliente<>'F'" & vbCrLf
        End If
        ' novembre 2018 - gestico come attivi anche quie clienti che hanno fatto un incasso
        Mysqlstr &= " left join (" & vbCrLf
        Mysqlstr &= "             Select distinct" & vbCrLf
        Mysqlstr &= "             incasso.cliente_id," & vbCrLf
        Mysqlstr &= "             incasso.tipo_anagrafica_cliente" & vbCrLf
        Mysqlstr &= "             FROM " & dbSocio.Trim & "_integration.incasso " & vbCrLf
        Mysqlstr &= "             where " & vbCrLf
        Mysqlstr &= "             substring(date_format(incasso.data_incasso,'%Y%m%d'),1,6) = '" & datariferimento.ToString & "'" & vbCrLf
        Mysqlstr &= "             ) attivi_incasso on" & vbCrLf
        Mysqlstr &= "             attivi_incasso.cliente_id = cliente.id_cliente" & vbCrLf
        Mysqlstr &= "             and " & vbCrLf
        Mysqlstr &= "             attivi_incasso.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf

        If Gestionale = "B" Then
            Mysqlstr &= "   and cliente.tipo_anagrafica_cliente='E'" & vbCrLf
        ElseIf Gestionale = "D" Then
            Mysqlstr &= "   and cliente.tipo_anagrafica_cliente<>'F'" & vbCrLf
        End If


        Mysqlstr &= "where attivi.id_cliente is not null or attivi_incasso.cliente_id is not null " & vbCrLf

        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        'strlog.Append(Now.ToString).Append(Space(5)).Append("==== Inizio Lettura ==== ").Append(vbCrLf)
        Using cn
            cn.Open()
            '                                                             connessione aperta
            '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try


                Dim numeroinsert As Integer = 0
                Dim totaleinsert As String = 0
                'Dim querytotale As String = ""

                Using mySqlConn
                    mySqlConn.Open()
                    'Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    Dim CliCodice As String = ""
                    Dim CliCap As String = ""
                    Dim CliCitta As String = ""
                    Dim CliProvincia As String = ""
                    Dim CliCategoria As String = ""
                    Dim CliAgente As String = ""

                    Dim CliRagSoc As String = ""
                    Dim CliISO As String = ""
                    Dim CliPIva As String = ""
                    Dim CliCF As String = ""
                    Dim CliCodicePdc As String = ""
                    Dim CliInsegnaPdc As String = ""
                    Dim CliIndirizzoPdc As String = ""

                    Dim CliTelefono As String = ""
                    Dim CliFax As String = ""
                    Dim CliEmail As String = ""


                    sqlstr0 = "insert into TI_Clienti " & vbCrLf
                    sqlstr0 += "(TC_Soci_Codice," & vbCrLf
                    sqlstr0 += "TC_Soci_Polo, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Periodo, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Codice, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Cap, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Localita, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Provincia, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Categoria, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Agente, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Codice_Pdc  "         '' viene inserito perchè comunque chiave della tabella

                    sqlstr0 += ", " & vbCrLf
                    sqlstr0 += "TI_Clienti_Ragione_Sociale, " & vbCrLf
                    sqlstr0 += "TI_Clienti_ISO, " & vbCrLf
                    sqlstr0 += "TI_Clienti_P_Iva, " & vbCrLf
                    sqlstr0 += "TI_Clienti_C_Fiscale, " & vbCrLf

                    sqlstr0 += "TI_Clienti_Insegna, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Indirizzo_Pdc, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Telefono_Pdc, " & vbCrLf
                    sqlstr0 += "TI_Clienti_Fax_Pdc, " & vbCrLf
                    sqlstr0 += "TI_Clienti_EMail_Pdc "

                    sqlstr0 += ")"
                    sqlstr0 += " values "
                    ''

                    ' Dim currentRow As String()
                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    Console.Write(vbCrLf)
                    Console.Write("Clienti")
                    Console.Write(vbCrLf)
                    While MysqlReader.Read()
                        Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            Console.Write(records)
                            Console.Write(vbCr)
                            '' spacchetto i dati 


                            ''----------------------------------------------
                            '' fissata come costante all'inizio della funzione
                            ''----------------------------------------------
                            '' datariferimento = currentRow(0).ToUpper.Trim
                            ''----------------------------------------------
                            'id_cliente
                            'tipo_anagrafica_cliente
                            'id_agente
                            'id_cliente_fatturazione
                            'tipo_anagrafica_cliente_fatturazione
                            'id_stato_cliente
                            'note_generale
                            'note_carico
                            'note_documenti
                            'note_carico_documenti
                            'id_categoria_cliente_1
                            'id_tipo_categoria_cliente_1
                            'id_categoria_cliente_2
                            'id_tipo_categoria_cliente_2
                            'id_categoria_cliente_3
                            'id_tipo_categoria_cliente_3
                            'id_categoria_cliente_4
                            'id_tipo_categoria_cliente_4
                            'id_categoria_cliente_5
                            'id_tipo_categoria_cliente_5
                            'id_categoria_cliente_6
                            'id_tipo_categoria_cliente_6
                            'id_categoria_cliente_7
                            'id_tipo_categoria_cliente_7
                            'id_categoria_cliente_8
                            'id_tipo_categoria_cliente_8
                            'insegna
                            'ragione_sociale
                            'indirizzo
                            'cap
                            'citta
                            'provincia
                            'giorni_consegna
                            'tipo_persona
                            'giorni_chiusura
                            'giorni_visita
                            'id_listino
                            'id_tipo_pagamento
                            'telefono
                            'fax
                            'piva
                            'email
                            'codice_fiscale
                            'banca
                            'iban
                            'telefono_cellulare
                            'url_sito_web
                            'pagina_facebook
                            'id_magazzino
                            'indirizzo_skype
                            'username_twitter
                            'id_giro_consegna
                            'id_cliente_cond_commerciali
                            'tipo_anagrafica_cliente_cond_commerciali
                            'flag_esente_iva
                            'flag_attivare_canvass
                            'flag_attivare_condiz_commerc


                            '' Considerazioni su cliente /pdc

                            If IsDBNull(MysqlReader("id_cliente_fatturazione")) Then
                                ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                CliCodice = MysqlReader("id_cliente")
                                CliCodicePdc = MysqlReader("id_cliente")
                                'CliRagSoc = MysqlReader("ragione_sociale")
                                'CliInsegnaPdc = ""
                            Else
                                ' sono sul pdc - valorizzo la coppia di dati
                                CliCodice = MysqlReader("id_cliente_fatturazione")
                                CliCodicePdc = MysqlReader("id_cliente")

                                'If IsDBNull(MysqlReader("insegna")) Then
                                '    CliRagSoc = ""
                                '    CliInsegnaPdc = MysqlReader("ragione_sociale")
                                'ElseIf MysqlReader("insegna").ToString.Trim = "" Then
                                '    CliRagSoc = ""
                                '    CliInsegnaPdc = MysqlReader("ragione_sociale")
                                'Else
                                '    CliRagSoc = MysqlReader("ragione_sociale")
                                '    CliInsegnaPdc = MysqlReader("insegna")
                                'End If
                            End If
                            If CliCodice = "010071" Then
                                Debug.Print("AA")
                            End If
                            CliRagSoc = MysqlReader("ragione_sociale")
                            CliInsegnaPdc = MysqlReader("insegna")

                            CliISO = "IT"
                            CliPIva = MysqlReader("piva")
                            CliCF = MysqlReader("codice_fiscale")

                            CliIndirizzoPdc = MysqlReader("indirizzo")
                            CliCap = MysqlReader("cap")
                            CliCitta = MysqlReader("citta")
                            CliProvincia = MysqlReader("provincia")
                            CliTelefono = MysqlReader("telefono")
                            CliFax = MysqlReader("fax")
                            CliEmail = MysqlReader("email")
                            CliCategoria = ""
                            'If Not IsDBNull(MysqlReader("id_categoria_cliente")) Then
                            '    CliCategoria = MysqlReader("id_categoria_cliente")
                            'End If
                            'uso il parametro "PosizioneCategoria" passato per stabilire il campo da usare come categoria
                            If Not IsDBNull(MysqlReader(PosizioneCategoria)) Then
                                CliCategoria = MysqlReader(PosizioneCategoria)
                                'If CliCategoria = "001" Or CliCategoria = "202" Then
                                '    Debug.Print("")
                                'End If
                            End If
                            CliAgente = MysqlReader("id_agente")
                            If Gestionale = "B" Then
                                If CliAgente.IndexOf("_") > 0 Then
                                    CliAgente = CliAgente.Substring(CliAgente.IndexOf("_") + 1)
                                End If
                            End If

                            Application.DoEvents()
                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                '----- ZipList.Items.Add("-- Azzeramento Dati ")
                                'datariferimento = riga.Substring(0, 6) 'Left(riga, 6)
                                sqlstr = "DELETE  from TI_Clienti where TC_Soci_Codice=" & mIDSocio.Trim & " and TI_Clienti_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                '' aggiorno la tabella tc_flussi definendo la data di riferimento
                                sqlstr = "update   TC_Flussi set TC_Flussi_Periodo_Riferimento=" & datariferimento & " where TC_Soci_Codice=" & mIDSocio.Trim & " and TC_Flussi_Tipo_Flussi=1 and TC_Flussi_Periodo=" & datariferimento.Trim
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""

                            End If
                            '                        Application.DoEvents()


                            Application.DoEvents()
                            '' creo la query di inserimento

                            sqlstr += " (" & vbCrLf
                            sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                            sqlstr += mIDPolo.ToString.Trim & "," & vbCrLf
                            sqlstr += datariferimento & "," & vbCrLf
                            sqlstr += "'" & CliCodice.Trim & "'," & vbCrLf
                            sqlstr += "'" & CliCap.Trim & "'," & vbCrLf
                            sqlstr += "'" & CliCitta.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliProvincia.Trim & "'," & vbCrLf
                            sqlstr += "'" & CliCategoria.Trim & "'," & vbCrLf            'AGGIUNTA APICI
                            sqlstr += "'" & CliAgente.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliCodicePdc.Replace("'", "''").Trim & "'"  '' viene inserito perchè comunque chiave della tabella

                            sqlstr += ", " & vbCrLf
                            sqlstr += "'" & CliRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliISO.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliPIva.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliCF.Replace("'", "''").Trim & "'," & vbCrLf

                            sqlstr += "'" & CliInsegnaPdc.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliIndirizzoPdc.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliTelefono.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliFax.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & CliEmail.Replace("'", "''").Trim & "'" & vbCrLf

                            sqlstr += ")," & vbCrLf

                            numeroinsert += 1
                            If numeroinsert = 250 Then
                                ' sqlCommand.CommandText = querytotale
                                sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                                totaleinsert += numeroinsert
                                numeroinsert = 0
                                'Else
                                '    querytotale = querytotale & sqlstr & vbCrLf
                            End If

                            Application.DoEvents()
                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                        totaleinsert += numeroinsert
                    End If
                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaCliente_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    ' strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Elementi elaborati ").Append(totaleinsert.ToString).Append(vbCrLf)

                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaCliente_SH = 0
                End If
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaCliente_SH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function
    Public Shared Function CaricaClienteFatturazione_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal mIDPolo As String) As Integer
        ''(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal PosizioneCategoria As Integer, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql STAGING
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommand.Connection = mySqlConn



        Dim Mysqlstr As String = ""
        Mysqlstr &= " Select" & vbCrLf
        Mysqlstr &= " 	cliente.id_cliente," & vbCrLf
        Mysqlstr &= "   cliente.id_agente," & vbCrLf
        Mysqlstr &= "   cliente.id_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "   cliente.tipo_anagrafica_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "   if(ifnull(cliente.insegna,'')='',cliente.ragione_sociale,cliente.insegna) as insegna," & vbCrLf
        Mysqlstr &= "   cliente.ragione_sociale," & vbCrLf
        Mysqlstr &= "   cliente.piva" & vbCrLf
        Mysqlstr &= " FROM cda_bi." & dbSocio.Trim & "_clienti_storico cliente " & vbCrLf

        Mysqlstr &= "where cliente.tipo_anagrafica_cliente='C' " & vbCrLf
        If Gestionale = "B" Then

        ElseIf Gestionale = "D" Then
            Mysqlstr &= "   and id_cliente_fatturazione is null" & vbCrLf
        End If

        Dim sqlCommand As New SqlClient.SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        'strlog.Append(Now.ToString).Append(Space(5)).Append("==== Inizio Lettura ==== ").Append(vbCrLf)
        Using cn
            cn.Open()
            '                                                             connessione aperta
            '                                                 setto la transaction -- da chiudere alla fine di tutti i giri -- 
            'sqlCommand.CommandText = "BEGIN TRANSACTION"
            'sqlCommand.CommandType = System.Data.CommandType.Text
            'sqlCommand.ExecuteNonQuery()
            Try


                Dim numeroinsert As Integer = 0
                Dim numeroupdate As Integer = 0
                Dim totaleinsert As String = 0
                'Dim querytotale As String = ""

                Using mySqlConn
                    mySqlConn.Open()
                    'Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
                    Dim CliCodice As String = ""


                    Dim CliRagSoc As String = ""
                    Dim CliPIva As String = ""

                    Dim CliInsegnaPdc As String = ""
                    ''

                    ' Dim currentRow As String()
                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    Console.Write(vbCrLf)
                    Console.Write("Clienti Fatturazione")
                    Console.Write(vbCrLf)
                    While MysqlReader.Read()
                        Application.DoEvents()
                        Try
                            Application.DoEvents()
                            records += 1
                            Console.Write(records)
                            Console.Write(vbCr)


                            CliCodice = MysqlReader("id_cliente")
                            CliRagSoc = MysqlReader("ragione_sociale")
                            CliInsegnaPdc = MysqlReader("insegna")
                            CliPIva = MysqlReader("piva")
                            If CheckClienteFatturazioneNotExist(CliCodice, mIDSocio, mIDPolo) > 0 Then  '' dato esiste
                                Application.DoEvents()
                                '' creo la query di aggiornamento
                                sqlstr0 = "update TW_Fatturazione " & vbCrLf
                                sqlstr0 += "set " & vbCrLf

                                sqlstr0 += " [TW_Clienti_Ragione_Sociale]='" & CliRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr0 += " [TW_Clienti_P_IVA]='" & CliPIva.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr0 += " [TW_Clienti_Insegna]='" & CliInsegnaPdc.Replace("'", "''").Trim & "'" & vbCrLf

                                sqlstr0 += " where " & vbCrLf
                                sqlstr0 += "[TC_Soci_Codice]=" & mIDSocio.ToString.Trim & vbCrLf
                                sqlstr0 += " and  " & vbCrLf
                                sqlstr0 += "[TC_Soci_Polo]=" & mIDPolo.ToString.Trim & vbCrLf
                                sqlstr0 += " and  " & vbCrLf
                                sqlstr0 += "[TI_Clienti_Codice]= '" & CliCodice.Trim & "' " & vbCrLf


                                numeroupdate += 1
                            Else
                                Application.DoEvents()
                                '' creo la query di inserimento
                                sqlstr0 = "insert into TW_Fatturazione " & vbCrLf
                                sqlstr0 += "([TC_Soci_Codice]" & vbCrLf
                                sqlstr0 += ",[TC_Soci_Polo]" & vbCrLf
                                sqlstr0 += ",[TW_Clienti_Codice]" & vbCrLf
                                sqlstr0 += ",[TW_Clienti_Descrizione]" & vbCrLf
                                sqlstr0 += ",[TW_Clienti_Ragione_Sociale]" & vbCrLf
                                sqlstr0 += ",[TW_Clienti_P_IVA]" & vbCrLf
                                sqlstr0 += ",[TW_Clienti_Insegna]" & vbCrLf
                                sqlstr0 += ",[TI_Clienti_Codice])" & vbCrLf
                                sqlstr0 += " VALUES (" & vbCrLf
                                sqlstr0 += mIDSocio.ToString.Trim & "," & vbCrLf
                                sqlstr0 += mIDPolo.ToString.Trim & "," & vbCrLf
                                sqlstr0 += "null," & vbCrLf     '' cliente interno cda, verrà aggiornato massivamente successivamente
                                sqlstr0 += "''," & vbCrLf     '' TW_Clienti_Descrizione
                                sqlstr0 += "'" & CliRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr0 += "'" & CliPIva.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr0 += "'" & CliInsegnaPdc.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr0 += "'" & CliCodice.Trim & "' " & vbCrLf
                                sqlstr0 += ")" & vbCrLf
                                numeroinsert += 1
                            End If


                            sqlCommand.CommandText = sqlstr0
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            sqlCommand.ExecuteNonQuery()
                            sqlstr = ""




                            Application.DoEvents()
                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                    End While

                End Using
                If recordsErrati <> 0 Then
                    strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Errori riscontrati su ").Append(recordsErrati.ToString).Append(" elementi ==== ").Append(vbCrLf)
                    'sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaClienteFatturazione_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    ' strlog.AppendLine(Now.ToString).Append(Space(5)).Append("==== Elementi elaborati ").Append(totaleinsert.ToString).Append(vbCrLf)

                    'sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaClienteFatturazione_SH = 0
                End If
                '' aggiornamento codici cliente interno preso da td (dove esistono)

                sqlstr0 = ""
                sqlstr0 += "update TW_Fatturazione" & vbCrLf
                sqlstr0 += "Set TW_Fatturazione.TW_Clienti_Codice = TD_Clienti_20.TD_Clienti_Codice" & vbCrLf
                sqlstr0 += " From TW_Fatturazione" & vbCrLf
                sqlstr0 += "    inner Join TD_Clienti_20 On" & vbCrLf
                sqlstr0 += "    TD_Clienti_20.TC_Soci_Codice = TW_Fatturazione.TC_Soci_Codice" & vbCrLf
                sqlstr0 += "	And " & vbCrLf
                sqlstr0 += "    TD_Clienti_20.TC_Soci_Polo = TW_Fatturazione.TC_Soci_Polo" & vbCrLf
                sqlstr0 += "	And " & vbCrLf
                sqlstr0 += "    TD_Clienti_20.Ti_Clienti_Codice = TW_Fatturazione.Ti_Clienti_Codice" & vbCrLf
                sqlstr0 += "	And " & vbCrLf
                sqlstr0 += "	TD_Clienti_20.TI_Clienti_Codice_Pdc = TW_Fatturazione.Ti_Clienti_Codice" & vbCrLf
                sqlstr0 += "where TW_Fatturazione.TC_Soci_Codice =" & mIDSocio.ToString.Trim


                sqlCommand.CommandText = sqlstr0
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                sqlstr = ""
            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaClienteFatturazione_SH = Err.Number
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append("ERRORE").Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                strlog.Append(ex.Message).Append(vbCrLf)
                strlog.Append("**********************").Append(vbCrLf)
                'sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                'sqlCommand.CommandType = System.Data.CommandType.Text
                'sqlCommand.ExecuteNonQuery()
            End Try
        End Using

        cn.Dispose()
        Exit Function

    End Function

    Public Shared Function CaricaFornitore_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String = ""
        Dim querytotale As String = ""
        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        '' Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
        Dim ForCodice As String = ""
        Dim ForRagSoc As String = ""
        Dim ForPI As String = ""
        Dim ForPrefint As String = ""

        Dim ForCF As String = ""

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = "Select * FROM cliente where tipo_anagrafica_cliente='F'"


        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try

                Dim numeroinsert As Integer = 0
                ' Dim querytotale As String = ""
                Using mySqlConn
                    mySqlConn.Open()
                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    Console.Write(vbCrLf)
                    Console.Write("Fornitori")
                    Console.Write(vbCrLf)
                    While MysqlReader.Read()
                        Application.DoEvents()
                        Try

                            Application.DoEvents()
                            records += 1
                            Console.Write(records)
                            Console.Write(vbCr)
                            ''
                            '' spacchetto i dati 
                            ''----------------------------------------------
                            '' fissata come costante all'inizio della funzione
                            ''----------------------------------------------
                            '' datariferimento = currentRow(0).ToUpper.Trim
                            ForCodice = MysqlReader("id_cliente").ToUpper.Trim '.Replace("'", "''")
                            ForRagSoc = MysqlReader("ragione_sociale").ToUpper.Trim '.Replace("'", "''")
                            ForPrefint = "IT"
                            ForPI = MysqlReader("piva").ToUpper.Trim '.Replace("'", "''")
                            ForCF = MysqlReader("codice_fiscale").ToUpper.Trim



                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                ' ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Fornitori where TC_Soci_Codice=" & mIDSocio.Trim & " and TI_Fornitori_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                            End If

                            '' creo la query di inserimento
                            sqlstr = "insert into TI_Fornitori " & vbCrLf
                            sqlstr += "(TC_Soci_Codice," & vbCrLf
                            sqlstr += "TC_Soci_Polo, " & vbCrLf
                            sqlstr += "TI_Fornitori_Periodo, " & vbCrLf
                            sqlstr += "TI_Fornitori_Codice, " & vbCrLf
                            sqlstr += "TI_Fornitori_Ragione_Sociale, " & vbCrLf
                            sqlstr += "TI_Fornitori_Partita_IVA, " & vbCrLf
                            sqlstr += "TI_Fornitori_Codice_Fiscale, " & vbCrLf
                            sqlstr += "TC_Nazioni_Prefisso_Internazionale) " & vbCrLf
                            sqlstr += " values (" & vbCrLf
                            sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                            sqlstr += mIDPolo.Trim & "," & vbCrLf
                            sqlstr += datariferimento & "," & vbCrLf
                            sqlstr += "'" & ForCodice.Trim & "'," & vbCrLf
                            sqlstr += "'" & ForRagSoc.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & ForPI.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & ForCF.Replace("'", "''").Trim & "'," & vbCrLf
                            sqlstr += "'" & ForPrefint.Replace("'", "''").Trim & "')" & vbCrLf
                            If numeroinsert = 100 Then
                                'sqlCommand.CommandText = querytotale
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                querytotale = ""
                                numeroinsert = 0
                            Else
                                querytotale = querytotale & sqlstr & vbCrLf
                            End If
                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                    End While
                    If querytotale.Trim <> "" Then
                        sqlCommand.CommandText = querytotale
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaFornitore_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaFornitore_SH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaFornitore_SH = Err.Number
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()
    End Function
    Public Shared Function CaricaArticoli_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer

        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Articoli " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TI_Articoli_Periodo, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Descrizione, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice_U_M, " & vbCrLf
        sqlstr0 += "TI_Articoli_Descrizione_U_M, " & vbCrLf
        sqlstr0 += "TI_Articoli_QxC, " & vbCrLf
        sqlstr0 += "TI_Articoli_Capacita, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice_Fornitore," & vbCrLf
        'sqlstr += "TI_Articoli_Descrizione, " & vbCrLf
        '-- nuovi campo DWH 2.0
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica2," & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice2, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica3, " & vbCrLf
        sqlstr0 += "TI_Articoli_Categoria_Merceologica_Codice3 " & vbCrLf
        sqlstr0 += ") " & vbCrLf
        sqlstr0 += " values "


        Dim records As Integer = 0

        Dim recordsErrati As Integer = 0
        '' Dim datariferimento As String = CType(Year(Now), String) & Month(Now).ToString.PadLeft(2, "0")
        Dim ArtCodice As String = ""
        Dim ArtDescr As String = ""
        Dim ArtCateg As String = ""
        Dim ArtCodUM As String = ""
        Dim ArtDescUM As String = ""
        Dim ArtQxC As String = ""
        Dim ArtCapacita As String = ""
        Dim ArtCodFor As String = ""

        Dim ArtCategCodice As String = ""
        Dim ArtCateg2 As String = ""
        Dim ArtCategCodice2 As String = ""
        Dim ArtCateg3 As String = ""
        Dim ArtCategCodice3 As String = ""

        ' Dim Nomefile As String

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = ""
        Mysqlstr &= " SELECT " & vbCrLf
        Mysqlstr &= " articolo.id_articolo,  " & vbCrLf
        Mysqlstr &= " ifnull(uno.descrizione,'') as  categoria_1,  " & vbCrLf
        Mysqlstr &= " ifnull(due.descrizione,'') as  categoria_2,  " & vbCrLf
        Mysqlstr &= " ifnull(tre.descrizione,'') as  categoria_3,  " & vbCrLf
        Mysqlstr &= " ifnull(cfg_unita_misura.descrizione,'') as  descrizione_UM,  " & vbCrLf

        Mysqlstr &= " ifnull(coalesce(articolo.nome,articolo.descrizione),'') as descrizione,  " & vbCrLf
        Mysqlstr &= " ifnull(articolo.id_categoria_articolo_1,'') as id_categoria_articolo_1,  " & vbCrLf
        Mysqlstr &= " ifnull(articolo.id_categoria_articolo_2,'') as id_categoria_articolo_2,  " & vbCrLf
        Mysqlstr &= " ifnull(articolo.id_categoria_articolo_3,'') as id_categoria_articolo_3,  " & vbCrLf

        Mysqlstr &= " ifnull(articolo.id_unita_misura_1,'') as id_unita_misura_1,  " & vbCrLf
        Mysqlstr &= " ifnull(articolo.coefficiente_conversione,0) as coefficiente_conversione,  " & vbCrLf
        Mysqlstr &= " ifnull(articolo.capacita,0) as capacita  " & vbCrLf

        ' Maggio 2019 - cambiato puntamento alla tabella storico clienti
        'Mysqlstr &= " FROM cliente " & vbCrLf
        Mysqlstr &= " FROM cda_bi." & dbSocio.Trim & "_articolo_storico articolo " & vbCrLf
        '' Mysqlstr &= " FROM articolo " & vbCrLf
        '   solo attivi nel mese  - VENDITE e ACQUISTI " & vbCrLf
        Mysqlstr &= "   inner join (" & vbCrLf
        'Mysqlstr &= "   		SELECT distinct " & vbCrLf
        'Mysqlstr &= "   			consegna_dettaglio.id_articolo" & vbCrLf
        'Mysqlstr &= "   		FROM consegna" & vbCrLf
        'Mysqlstr &= "   			inner join consegna_dettaglio on" & vbCrLf
        'Mysqlstr &= "   			consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf
        'Mysqlstr &= "   		where " & vbCrLf
        'Mysqlstr &= "   			substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "'" & vbCrLf

        Mysqlstr &= "           SELECT distinct " & vbCrLf
        Mysqlstr &= "           	consegna_dettaglio.id_articolo" & vbCrLf
        Mysqlstr &= "           FROM consegna" & vbCrLf
        Mysqlstr &= "           	inner join consegna_dettaglio on" & vbCrLf
        Mysqlstr &= "           	consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf
        Mysqlstr &= "           where " & vbCrLf
        Mysqlstr &= "           	substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "'" & vbCrLf
        Mysqlstr &= "   	union " & vbCrLf
        Mysqlstr &= "   		select distinct" & vbCrLf
        Mysqlstr &= "   			bolla_carico_dettaglio.id_articolo" & vbCrLf
        Mysqlstr &= "           FROM bolla_carico" & vbCrLf
        Mysqlstr &= "   			inner join bolla_carico_dettaglio on" & vbCrLf
        Mysqlstr &= "				bolla_carico_dettaglio.id_bolla_carico = bolla_carico.id_bolla_carico" & vbCrLf
        Mysqlstr &= "           where substring(date_format(bolla_carico.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "' " & vbCrLf

        Mysqlstr &= "   		 ) dettaglio on" & vbCrLf
        Mysqlstr &= "               dettaglio.id_articolo = articolo.id_articolo" & vbCrLf



        Mysqlstr &= "   left join cfg_categoria_articolo uno " & vbCrLf
        Mysqlstr &= "       on  articolo.id_categoria_articolo_1 = uno.id_categoria and " & vbCrLf
        Mysqlstr &= "           articolo.id_tipo_categoria_articolo_1 = uno.id_tipo_categoria" & vbCrLf
        Mysqlstr &= "   left join cfg_categoria_articolo due " & vbCrLf
        Mysqlstr &= "       on  articolo.id_categoria_articolo_2 = due.id_categoria and " & vbCrLf
        Mysqlstr &= "           articolo.id_tipo_categoria_articolo_2 = due.id_tipo_categoria" & vbCrLf
        Mysqlstr &= "   left join cfg_categoria_articolo tre " & vbCrLf
        Mysqlstr &= "       on  articolo.id_categoria_articolo_3 = tre.id_categoria and " & vbCrLf
        Mysqlstr &= "           articolo.id_tipo_categoria_articolo_3 = tre.id_tipo_categoria" & vbCrLf
        Mysqlstr &= "   left join cfg_unita_misura   " & vbCrLf
        Mysqlstr &= "       on cfg_unita_misura.id_unita_misura = articolo.id_unita_misura_1" & vbCrLf


        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try


                Dim numeroinsert As Integer = 0
                Dim querytotale As String = ""

                Using mySqlConn
                    mySqlConn.Open()
                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    Console.Write(vbCrLf)
                    Console.Write("Articoli")
                    Console.Write(vbCrLf)
                    While MysqlReader.Read()
                        Try
                            Application.DoEvents()
                            records += 1

                            Console.Write(records)
                            Console.Write(vbCr)
                            ''
                            '' spacchetto i dati 
                            ''----------------------------------------------
                            '' fissata come costante all'inizio della funzione
                            ''----------------------------------------------
                            '' datariferimento = currentRow(0).ToUpper.Trim
                            ''----------------------------------------------
                            '    id_articolo
                            '    nome
                            '    descrizione
                            '    id_unita_misura_1
                            '    id_unita_misura_2
                            '    coefficiente_conversione
                            '    flag_um2_vendibile
                            '    capacita
                            '    id_um_riferimento_capacita
                            '    gradazione
                            '    id_codice_iva
                            '    data_inserimento
                            '    data_disponibilita
                            '    id_fornitore
                            '    tipo_anagrafica_fornitore
                            '    id_categoria_articolo_1
                            '    id_tipo_categoria_articolo_1
                            '    id_categoria_articolo_2
                            '    id_tipo_categoria_articolo_2
                            '    id_categoria_articolo_3
                            '    id_tipo_categoria_articolo_3
                            '    id_categoria_articolo_4
                            '    id_tipo_categoria_articolo_4
                            '    id_categoria_articolo_5
                            '    id_tipo_categoria_articolo_5
                            '    id_categoria_articolo_6
                            '    id_tipo_categoria_articolo_6
                            '    id_categoria_articolo_7
                            '    id_tipo_categoria_articolo_7
                            '    id_categoria_articolo_8
                            '    id_tipo_categoria_articolo_8
                            '    id_tipo_articolo`
                            ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso

                            ArtCodice = MysqlReader("id_articolo").ToUpper.Trim.Replace("'", "''")
                            ArtDescr = MysqlReader("descrizione").ToUpper.Trim.Replace("'", "''")
                            ArtCateg = MysqlReader("categoria_1").ToUpper.Trim.Replace("'", "''") '' è la descrizione

                            ArtCategCodice = MysqlReader("id_categoria_articolo_1").ToUpper.Trim.Replace("'", "''")
                            ArtCateg2 = MysqlReader("categoria_2").ToUpper.Trim.Replace("'", "''")
                            ArtCategCodice2 = MysqlReader("id_categoria_articolo_2").ToUpper.Trim.Replace("'", "''")
                            ArtCateg3 = MysqlReader("categoria_3").ToUpper.Trim.Replace("'", "''")
                            ArtCategCodice3 = MysqlReader("id_categoria_articolo_3").ToUpper.Trim.Replace("'", "''")
                            'descrizione_UM
                            ArtCodUM = MysqlReader("id_unita_misura_1").ToUpper.Trim.Replace("'", "''")
                            ArtDescUM = MysqlReader("descrizione_UM").ToUpper.Trim.Replace("'", "''")
                            ArtQxC = MysqlReader("coefficiente_conversione").ToString.Trim.Replace(",", ".")
                            ArtCapacita = MysqlReader("capacita").ToString.Trim.Replace(",", ".")
                            ArtCodFor = ""


                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                ''ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Articoli where TC_Soci_Codice=" & mIDSocio.Trim & " and TI_Articoli_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                            End If
                            Application.DoEvents()
                            '' creo la query di inserimento
                            If Gestionale = "B" Then
                                '' per bollicine elimino dai codici categoria i valori composti
                                If ArtCategCodice3 <> "" Then
                                    ArtCategCodice3 = ArtCategCodice3.Substring(ArtCategCodice2.Length + 1)
                                End If
                                If ArtCategCodice2 <> "" Then
                                    ArtCategCodice2 = ArtCategCodice2.Substring(ArtCategCodice.Length + 1)
                                End If

                            End If
                            sqlstr += " ("
                            sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                            sqlstr += mIDPolo.Trim & "," & vbCrLf
                            sqlstr += datariferimento & ","
                            sqlstr += "'" & ArtCodice.Trim & "',"
                            sqlstr += "'" & ArtDescr.Trim & "',"
                            sqlstr += "'" & (ArtCateg & Space(30)).Substring(0, 30).Trim & "',"
                            sqlstr += "'" & ArtCodUM.Trim & "',"
                            sqlstr += "'" & ArtDescUM.Trim & "',"

                            sqlstr += "0" & ArtQxC.Trim & ","
                            sqlstr += "0" & ArtCapacita.Trim & ","
                            sqlstr += "'" & ArtCodFor.Trim & "',"

                            sqlstr += "'" & ArtCategCodice.Trim & "',"
                            sqlstr += "'" & (ArtCateg2 & Space(30)).Substring(0, 30).Trim & "',"
                            sqlstr += "'" & ArtCategCodice2.Trim & "',"
                            sqlstr += "'" & (ArtCateg3 & Space(30)).Substring(0, 30).Trim & "',"
                            sqlstr += "'" & ArtCategCodice3.Trim & "'"


                            sqlstr += ")," & vbCrLf
                            numeroinsert += 1
                            If numeroinsert = 100 Then
                                'sqlCommand.CommandText = querytotale
                                Try

                                    sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    'querytotale = ""

                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try
                                sqlstr = ""
                                numeroinsert = 0
                                'Else
                                '    querytotale = querytotale & sqlstr & vbCrLf
                            End If

                        Catch ex As Exception
                            strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)
                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaArticoli_SH = recordsErrati
                    'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                    'LblStato1000.Visible = True
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaArticoli_SH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaArticoli_SH = Err.Number
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()

    End Function

    Public Shared Function CaricaAcquisti_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String = ""
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Acquisti "
        sqlstr0 += "(TC_Soci_Codice,"
        sqlstr0 += "TC_Soci_Polo, "
        sqlstr0 += "TI_Acquisti_Periodo, "
        sqlstr0 += "TI_Articoli_Codice, "
        sqlstr0 += "TI_Acquisti_Pezzi, "
        sqlstr0 += "TI_Acquisti_Valore, "

        sqlstr0 += "TI_Acquisti_Data_Bolla, "
        sqlstr0 += "TI_Acquisti_Numero_Bolla, "
        sqlstr0 += "TI_Acquisti_Tipo_Documento, "
        sqlstr0 += "TI_Acquisti_Cod_Fornitore, "
        sqlstr0 += "TI_Acquisti_Omaggio "

        sqlstr0 += ") "
        sqlstr0 += " values "

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = ""
        Mysqlstr &= " SELECT " & vbCrLf
        Mysqlstr &= "   bolla_carico.id_fornitore," & vbCrLf
        Mysqlstr &= "   bolla_carico.tipo_anagrafica_fornitore," & vbCrLf

        '' maggio 2022 - Glerean manda numero doc con apici che rompono la procedura -- 

        ''Mysqlstr &= "   bolla_carico.doc_trasporto_num," & vbCrLf
        Mysqlstr &= "   replace(bolla_carico.doc_trasporto_num,'''','') as doc_trasporto_num," & vbCrLf
        ''
        Mysqlstr &= "   bolla_carico.doc_trasporto_data," & vbCrLf
        Mysqlstr &= "   date_format(bolla_carico.doc_trasporto_data,'%Y%m%d') as doc_trasporto_data_WH," & vbCrLf
        Mysqlstr &= "   bolla_carico.totale_documento," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.id_bolla_carico," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.id_posizione," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.id_articolo," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.quantita," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.id_unita_misura," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.prezzo_acquisto," & vbCrLf
        Mysqlstr &= "   bolla_carico_dettaglio.tipo_riga," & vbCrLf

        Mysqlstr &= "   articolo.id_articolo id_articolo_tab," & vbCrLf
        Mysqlstr &= "   articolo.id_unita_misura_1," & vbCrLf
        Mysqlstr &= "   articolo.id_unita_misura_2," & vbCrLf
        Mysqlstr &= "   articolo.id_um_riferimento_capacita," & vbCrLf
        Mysqlstr &= "   if (articolo.coefficiente_conversione=0, 1, articolo.coefficiente_conversione) as coefficiente_conversione" & vbCrLf

        Mysqlstr &= " FROM bolla_carico" & vbCrLf
        Mysqlstr &= "   inner join bolla_carico_dettaglio on" & vbCrLf
        Mysqlstr &= "       bolla_carico_dettaglio.id_bolla_carico = bolla_carico.id_bolla_carico" & vbCrLf
        ' Maggio 2019 - cambiato puntamento alla tabella storico articoli
        ' Mysqlstr &= "   inner join articolo on " & vbCrLf
        Mysqlstr &= "   inner join cda_bi." & dbSocio.Trim & "_articolo_storico articolo on" & vbCrLf

        Mysqlstr &= "       bolla_carico_dettaglio.id_articolo = articolo.id_articolo" & vbCrLf

        Mysqlstr &= " where substring(date_format(bolla_carico.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "' " & vbCrLf

        Mysqlstr &= " order by  doc_trasporto_num, doc_trasporto_data,cast(id_posizione as UNSIGNED) " & vbCrLf

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0
        'Dim datariferimento As String
        Dim AcqArt As String
        Dim AcqPezzi As String
        Dim AcqValore As String

        Dim fattore_conversione As Double = 1

        Dim AcqDataBolla As String
        Dim AcqNumeroBolla As String
        Dim AcqTipoDoc As String
        Dim AcqCodForn As String
        Dim AcqOmaggi As String

        ' Dim Nomefile As String
        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione

        sqlCommand.Connection = cn
        Using cn
            cn.Open()
            sqlCommand.CommandText = "BEGIN TRANSACTION"
            sqlCommand.CommandType = System.Data.CommandType.Text
            sqlCommand.ExecuteNonQuery()
            Try
                Using mySqlConn
                    mySqlConn.Open()

                    ' 0 - Periodo di riferimento	        Numerico	6	Formato yyyymm come per il nome del flusso
                    ' 1 - Data Bolla di carico	            Numerico	8	Formato yyyymmdd
                    ' 2 - Num protocollo Bolla di carico	Testo	    12	
                    ' 3 - Tipo documento	                Testo	    1	“A” acquisto, “R” reso a fornitore
                    ' 4 - Codice Fornitore	                Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Fornitori
                    ' 5 - Codice Articolo	                Testo	    20	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Articoli
                    ' 6 - Quantità Acquisto	                Numerico	8	La quantità riga d’acquisto al netto degli omaggi espresso in unità minima (es. pezzi, bottiglie, fusti). In caso di valori negativi il segno “-“ deve essere scritto alla posizione 60. *
                    ' 7 - Valore Acquisto	                Decimale	8.2	8 interi + separatore (.) + 2 decimali. È il valore in € della riga di acquisto comprensivo di accisa, sconti e al netto IVA. In caso di valori negativi il segno “-“ deve essere scritto alla posizione 68.
                    ' 8 - Quantità Omaggi	                numerico	6	È il totale omaggi per articolo/documento espresso in unità minima (es. pezzi, bottiglie, fusti) *

                    Dim numeroinsert As Integer = 0
                    Dim querytotale As String = ""
                    records = 0
                    MysqlCommand.CommandText = Mysqlstr

                    MysqlReader = MysqlCommand.ExecuteReader()
                    Dim mTipoMovimento As String = ""    '' V=vendita O=Omaggio R=reso
                    Console.Write(vbCrLf)
                    Console.Write("Acquisti")
                    Console.Write(vbCrLf)

                    While MysqlReader.Read()
                        Try
                            'If MysqlReader("id_articolo_tab").ToString.ToUpper.Trim = "45739" Or _
                            'MysqlReader("id_articolo_tab").ToString.ToUpper.Trim = "4173X" Then
                            '    records = records
                            'End If
                            '' e' ridondante ... la lascio per chiarezza (la where determina il mese in elaborazione)
                            datariferimento = MysqlReader("doc_trasporto_data_WH").ToString.ToUpper.Trim.Substring(0, 6)
                            'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                            Application.DoEvents()
                            records += 1
                            Console.Write(records)
                            Console.Write(vbCr)
                            ''
                            '' spacchetto i dati 
                            'datariferimento = currentRow(0).ToUpper.Trim

                            AcqDataBolla = MysqlReader("doc_trasporto_data_WH").ToString.ToUpper.Trim
                            AcqNumeroBolla = MysqlReader("doc_trasporto_num").ToString.ToUpper.Trim
                            '' novembre 2019 -  se lunghezza numero bolla > 12 prendo 2 da dx
                            If AcqNumeroBolla.Length > 12 Then
                                AcqNumeroBolla = Right(AcqNumeroBolla.PadLeft(12, "0"), 12)
                                'ElseIf AcqNumeroBolla.Length < 12 Then
                                '    AcqNumeroBolla = Right(AcqNumeroBolla.PadLeft(12, "0"), 12)
                    End If

                            ' AcqTipoDoc = currentRow(3).ToUpper.Trim.Replace("'", "''")
                            If MysqlReader("tipo_riga").ToString.ToUpper.Trim = "VENDITA" Or _
                               MysqlReader("tipo_riga").ToString.ToUpper.Trim = "V" Then
                                If MysqlReader("quantita") >= 0 Then
                                    mTipoMovimento = "A"
                                    AcqTipoDoc = "A"
                                Else
                                    mTipoMovimento = "R"
                                    AcqTipoDoc = "R"
                                End If
                            Else
                                mTipoMovimento = "O"
                                AcqTipoDoc = "A"
                            End If
                            AcqCodForn = MysqlReader("id_fornitore").ToString.ToUpper.Trim
                            AcqArt = MysqlReader("id_articolo").ToString.ToUpper.Trim
                            Try
                                '' giugno 2019 - allineamento logiche alle vendite
                                If Gestionale = "D" Then
                                    ''*************************************************************************************
                                    '' calcolo fattore conversione
                                    '' 1. se id_unita_misura_consegna = id_unita_misura_1
                                    ''      1.1 se id_unita_misura_2 = null allora fattore_conversione = 1
                                    ''      1.1 se id_unita_misura_2 NOT null allora fattore_conversione = coefficiente_conversione
                                    ''
                                    ''      prezzo_listino = prezzo_listino da tabella 
                                    ''*************************************************************************************

                                    If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                        If MysqlReader("id_unita_misura") = MysqlReader("id_unita_misura_1") Then
                                            If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                                fattore_conversione = 1
                                            Else
                                                '' dicembre 2023 - allineato logiche /vedi caricaVendite)
                                                ' fattore_conversione = MysqlReader("coefficiente_conversione")
                                                If mIDSocio = 80 And MysqlReader("id_unita_misura_1").ToString.Trim = "FS" _
                                                                     And (MysqlReader("id_unita_misura_2").ToString.Trim = "LT" Or MysqlReader("id_unita_misura_2").ToString.Trim = "HL") Then
                                                    fattore_conversione = 1
                                                Else
                                                    fattore_conversione = MysqlReader("coefficiente_conversione")
                                                End If
                                            End If
                                        Else
                                            '' da verificare !!!!!!!!
                                            fattore_conversione = 1
                                        End If
                                    Else
                                        '' da verificare !!!!!!!!
                                        fattore_conversione = 1
                                    End If
                                Else ' bollicine
                                    ''*************************************************************************************
                                    '' calcolo fattore conversione
                                    '' 1. se id_unita_misura_consegna = id_unita_misura_1
                                    ''      1.1 se id_unita_misura_2 = null allora fattore_conversione = 1
                                    ''      1.2 se id_unita_misura_2 NOT null 
                                    ''          1.2.1 se id_unita_misura_consegna = id_um_riferimento_capacita 
                                    ''                  fattore_conversione = 1
                                    ''              else 
                                    ''                  fattore_conversione = coefficiente_conversione 
                                    ''
                                    '' in base ai nuovi ragionamenti e forzature specifici di Bollicine
                                    ''*************************************************************************************

                                    'id_um_riferimento_capacita
                                    If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                        'If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_unita_misura_1") Then
                                        If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                            fattore_conversione = 1
                                        Else
                                            If MysqlReader("id_unita_misura") = MysqlReader("id_um_riferimento_capacita") Then
                                                fattore_conversione = 1
                                            Else
                                                fattore_conversione = MysqlReader("coefficiente_conversione")
                                            End If

                                        End If
                                        'Else
                                        '' da verificare !!!!!!!!
                                        'fattore_conversione = 1
                                        ' End If
                                    Else
                                        '' da verificare !!!!!!!!
                                        fattore_conversione = 1
                                    End If
                                End If
                                '' fine  giugno 2019 - allineamento logiche alle vendite


                                '' '' Agosto 2017
                                '' '' se è un articolo non definito in anagrafica lo bypasso
                                ''If Not IsDBNull(MysqlReader("id_articolo_tab")) Then

                                ''End If
                                ' ''*************************************************************************************
                                ' '' 1. se id_unita_misura_consegna = id_unita_misura_1
                                ' ''      1.1 se id_unita_misura_2 = null allora fattore_conversione = 1
                                ' ''      1.1 se id_unita_misura_2 NOT null allora fattore_conversione = coefficiente_conversione
                                ' ''
                                ' ''      prezzo_listino = prezzo_listino da tabella 
                                ' ''*************************************************************************************

                                ' '' agosto 2017 --
                                ' '' se id_um_riferimento_capacita = id_unita_misura (sulla bolla) 
                                ' ''      sto acquistando nell'unità minima non devo fare nessun calcolo : fattore_conversione = 1
                                ' '' in caso contrario faccio il controllo
                                'If MysqlReader("id_unita_misura") = MysqlReader("id_um_riferimento_capacita") Then
                                '    fattore_conversione = 1
                                'Else
                                '    If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                '        If MysqlReader("id_unita_misura") = MysqlReader("id_unita_misura_1") Then
                                '            If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                '                fattore_conversione = 1
                                '            Else
                                '                fattore_conversione = MysqlReader("coefficiente_conversione")
                                '            End If
                                '        Else
                                '            '' da verificare !!!!!!!!
                                '            fattore_conversione = 1
                                '        End If
                                '    Else
                                '        '' da verificare !!!!!!!!
                                '        fattore_conversione = 1
                                '    End If
                                'End If


                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                            End Try

                            If mTipoMovimento = "O" Then
                                AcqOmaggi = (MysqlReader("quantita") * fattore_conversione).ToString.Trim.Replace(",", ".")
                                AcqPezzi = (MysqlReader("quantita") * fattore_conversione).ToString.Trim.Replace(",", ".")

                                '' dicembre 2022 - per DIBE se si tratta di On Omaggio forzo il valore a ZERO
                                If Gestionale = "D" Then
                                    AcqValore = 0
                                Else
                                    AcqValore = (MysqlReader("prezzo_acquisto") * MysqlReader("quantita")).ToString.ToUpper.Trim.Replace(",", ".")
                                End If

                            Else
                                AcqOmaggi = 0
                                AcqPezzi = (MysqlReader("quantita") * fattore_conversione).ToString.Trim.Replace(",", ".")
                                AcqValore = (MysqlReader("prezzo_acquisto") * MysqlReader("quantita")).ToString.ToUpper.Trim.Replace(",", ".")
                            End If

                            '' verifica se sitratta di "R" esi
                            If AcqTipoDoc.Trim.ToUpper = "R" Then
                                AcqPezzi = "-" & AcqPezzi.Replace("-", "")
                                AcqOmaggi = "-" & CInt(AcqOmaggi).ToString.Replace(",", ".").Replace("-", "")
                                AcqValore = (Val(AcqValore.Replace("-", "")) * -1).ToString.Replace(",", ".").Trim
                            End If



                            If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                'ZipList.Items.Add("-- Azzeramento Dati ")
                                sqlstr = "DELETE  from TI_Acquisti where TC_Soci_Codice=" & mIDSocio.ToString.Trim & " and TI_Acquisti_Periodo=" & datariferimento
                                sqlCommand.CommandText = sqlstr
                                sqlCommand.CommandType = System.Data.CommandType.Text
                                sqlCommand.ExecuteNonQuery()
                                sqlstr = ""
                            End If

                            '' creo la query di inserimento
                            If Val(AcqPezzi) = 0 And Val(AcqValore) = 0 And Val(AcqOmaggi) = 0 Then
                                recordsSkip += 1
                            Else
                                '' Dicembre 2019 -
                                '' Controllo importi:
                                '' forzato a ZERO importo acquisto se pezzi acquisto = 0 e pezzi omaggio >0

                                If Val(AcqOmaggi) <> 0 And Val(AcqPezzi) = 0 Then
                                    AcqValore = "0"
                                End If

                                '' fine Dicembre 2019
                                '' creo la query di inserimento
                                'sqlstr = "insert into TI_Acquisti "
                                'sqlstr += "(TC_Soci_Codice,"
                                'sqlstr += "TC_Soci_Polo, "
                                'sqlstr += "TI_Acquisti_Periodo, "
                                'sqlstr += "TI_Articoli_Codice, "
                                'sqlstr += "TI_Acquisti_Pezzi, "
                                'sqlstr += "TI_Acquisti_Valore, "

                                'sqlstr += "TI_Acquisti_Data_Bolla, "
                                'sqlstr += "TI_Acquisti_Numero_Bolla, "
                                'sqlstr += "TI_Acquisti_Tipo_Documento, "
                                'sqlstr += "TI_Acquisti_Cod_Fornitore, "
                                'sqlstr += "TI_Acquisti_Omaggio "

                                'sqlstr += ") "
                                sqlstr += " ("
                                sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                                sqlstr += mIDPolo.Trim & "," & vbCrLf
                                sqlstr += datariferimento & "," & vbCrLf
                                sqlstr += "'" & AcqArt.Replace("'", "''").Trim & "'," & vbCrLf
                                sqlstr += "" & AcqPezzi.Trim & "," & vbCrLf
                                sqlstr += "" & AcqValore.Trim & "," & vbCrLf


                                sqlstr += "'" & AcqDataBolla.Trim & "'," & vbCrLf
                                sqlstr += "'" & (AcqNumeroBolla.Trim & Space(12)).Substring(0, 12).Trim & "'," & vbCrLf
                                sqlstr += "'" & AcqTipoDoc.Trim & "'," & vbCrLf
                                sqlstr += "'" & AcqCodForn.Trim & "'," & vbCrLf
                                sqlstr += "" & AcqOmaggi.Trim & "" & vbCrLf

                                sqlstr += ")," & vbCrLf
                                Debug.Print(sqlstr)
                                numeroinsert += 1
                                If numeroinsert = 250 Then
                                    Try
                                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                        'sqlCommand.CommandText = querytotale
                                        sqlCommand.CommandType = System.Data.CommandType.Text
                                        sqlCommand.ExecuteNonQuery()

                                    Catch ex As Exception
                                        strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                                        Console.Write(vbCrLf)
                                        Console.Write(ex.Message)
                                        Console.Write(vbCrLf)
                                    End Try
                                    sqlstr = ""
                                    querytotale = ""
                                    numeroinsert = 0
                                    'Else
                                    '    querytotale = querytotale & sqlstr & vbCrLf
                                End If
                            End If
                        Catch ex As Microsoft.VisualBasic.FileIO.MalformedLineException
                            strlog.Append(vbCrLf).Append("** errore (3) **  ").Append(ex.Message)
                            Console.Write(vbCrLf)
                            Console.Write(ex.Message)
                            Console.Write(vbCrLf)

                        End Try
                    End While
                    If sqlstr.Trim <> "" Then
                        sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                        sqlCommand.CommandType = System.Data.CommandType.Text
                        sqlCommand.ExecuteNonQuery()
                    End If
                End Using
                If recordsErrati <> 0 Then
                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    CaricaAcquisti_SH = recordsErrati
                Else
                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                    CaricaAcquisti_SH = 0
                End If

                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

            Catch ex As Exception
                '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                CaricaAcquisti_SH = Err.Number
                'LblStato1000.Text = "Interrotto  : " & Err.Description
                'LblStato1000.Visible = True
                sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
            End Try
        End Using
        cn.Dispose()

    End Function
    ''
    Public Shared Function CaricaStock_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TW_Stock " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TW_Stock_Periodo, " & vbCrLf
        sqlstr0 += "TW_Stock_Data_Rilevazione, " & vbCrLf
        sqlstr0 += "TW_Stock_Magazzino, " & vbCrLf
        sqlstr0 += "tc_fornitori_codice, " & vbCrLf
        sqlstr0 += "TC_Articoli_Codice, " & vbCrLf
        ' nuovi campi-
        sqlstr0 += "Ti_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TW_Stock_Pezzi, " & vbCrLf
        sqlstr0 += "TW_Vendite_Pezzi" & vbCrLf
        sqlstr0 += ") "
        sqlstr0 += " values"

        Dim mValore_da_tabella_Listino As Double = 0

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = ""
        If Gestionale = "D" Then
            Mysqlstr &= " (SELECT distinct" & vbCrLf
            Mysqlstr &= "   id_articolo," & vbCrLf
            Mysqlstr &= "   id_magazzino," & vbCrLf
            Mysqlstr &= "   id_lotto," & vbCrLf
            Mysqlstr &= "   data_scadenza_lotto, " & vbCrLf
            Mysqlstr &= "   giacenza_lotto, " & vbCrLf
            Mysqlstr &= "   giacenza_totale " & vbCrLf
            Mysqlstr &= " FROM articolo_giacenza " & vbCrLf
            Mysqlstr &= " where  ifnull(giacenza_totale, 0) <> 0" & vbCrLf
            Mysqlstr &= " )" & vbCrLf

        Else
            ' bollicine
            Mysqlstr &= " (SELECT distinct" & vbCrLf
            Mysqlstr &= "   id_articolo," & vbCrLf
            Mysqlstr &= "   id_magazzino," & vbCrLf
            Mysqlstr &= "   disponibilita as giacenza_totale, " & vbCrLf
            Mysqlstr &= "   soglia_minima, " & vbCrLf
            Mysqlstr &= "   flag_ordine " & vbCrLf

            Mysqlstr &= " FROM articolo_disponibilita " & vbCrLf

            Mysqlstr &= " where ifnull(disponibilita, 0) <> 0" & vbCrLf

            Mysqlstr &= " )" & vbCrLf

        End If

        Dim sqlstr As String = ""


        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0

        Dim stockDataElab As String = DateTime.Now.Year.ToString.PadLeft(4, "0") & DateTime.Now.Month.ToString.PadLeft(2, "0") & DateTime.Now.Day.ToString.PadLeft(2, "0")


        Dim StockArticolo As String = ""
        Dim StockPezzi As String = ""


        Dim StockCodiceFiliale As String = ""



        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione
        Try


            sqlCommand.Connection = cn
            Using cn
                cn.Open()
                sqlCommand.CommandText = "BEGIN TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                Try
                    Using mySqlConn
                        mySqlConn.Open()

                        Dim numeroinsert As Integer = 0
                        Dim querytotale As String = ""
                        records = 0
                        MysqlCommand.CommandText = Mysqlstr
                        MysqlCommand.CommandTimeout = 0
                        MysqlReader = MysqlCommand.ExecuteReader()
                        Dim mTipoMovimento As String = ""    '' V=vendita O=Omaggio R=reso

                        strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        Console.Write("                 Fine lettura MySQL ")
                        Console.Write(vbCrLf)
                        Console.Write(vbCrLf)
                        Console.Write("Stock")
                        Console.Write(vbCrLf)

                        While MysqlReader.Read()

                            Try
                                Application.DoEvents()
                                records += 1
                                If records Mod 10 = 0 Then
                                    Console.Write(records)
                                    Console.Write(vbCr)
                                End If


                                Try
                                    ''
                                    '' spacchetto i dati 

                                    StockCodiceFiliale = MysqlReader("id_magazzino").ToString
                                    StockPezzi = MysqlReader("giacenza_totale").ToString.Replace(",", ".")
                                    StockArticolo = MysqlReader("id_articolo").ToString.Replace("'", "''")
                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try





                                If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                    'ZipList.Items.Add("-- Azzeramento Dati ")
                                    sqlstr = "DELETE  from Tw_STOCK where TC_Soci_Codice=" & mIDSocio.Trim & " and TW_Stock_Periodo=" & datariferimento & " and TW_Stock_Data_Rilevazione=" & stockDataElab
                                    sqlCommand.CommandText = sqlstr
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    sqlstr = ""
                                End If

                                '' creo la query di inserimento


                                If Val(StockPezzi) = 0 Then
                                    recordsSkip += 1
                                Else

                                    sqlstr += " ("
                                    sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                                    sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf   '' POLO  Novembre 2023

                                    sqlstr += "'" & datariferimento & "'," & vbCrLf        '' periodo YYYYMM
                                    sqlstr += "'" & stockDataElab & "'," & vbCrLf        '' dataelab
                                    sqlstr += "'" & StockCodiceFiliale.Trim & "'," & vbCrLf
                                    sqlstr += "null," & vbCrLf          '' fornitore 
                                    sqlstr += "null," & vbCrLf          '' articolo CDA
                                    sqlstr += "'" & StockArticolo.Trim & "'," & vbCrLf
                                    sqlstr += "" & StockPezzi.Trim & "," & vbCrLf
                                    sqlstr += "null" & vbCrLf
                                    sqlstr += ")," & vbCrLf
                                    numeroinsert += 1
                                    If numeroinsert = 250 Then
                                        Try


                                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                            sqlCommand.CommandType = System.Data.CommandType.Text
                                            sqlCommand.ExecuteNonQuery()
                                        Catch ex As Exception
                                            strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                            Console.Write(vbCrLf)
                                            Console.Write(ex.Message)
                                            Console.Write(vbCrLf)
                                        End Try
                                        querytotale = ""
                                        numeroinsert = 0
                                        sqlstr = ""
                                        'Else
                                        '    querytotale = querytotale & sqlstr & vbCrLf
                                    End If
                                End If
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                CaricaStock_SH = 6

                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                                Try
                                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                Catch ex6 As Exception

                                End Try
                                Exit Function
                            End Try
                        End While
                        If sqlstr.Trim <> "" Then

                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            sqlCommand.ExecuteNonQuery()
                        End If
                    End Using
                    Console.Write(records)
                    Console.Write(vbCr)
                    If recordsErrati <> 0 Then
                        sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                        CaricaStock_SH = recordsErrati
                        'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                        'LblStato1000.Visible = True
                    Else
                        sqlCommand.CommandText = "COMMIT TRANSACTION"
                        CaricaStock_SH = 0
                    End If

                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                    'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                    'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

                Catch ex As Exception
                    '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                    CaricaStock_SH = Err.Number

                    strlog.Append(vbCrLf).Append("** errore (x) **  ").Append(ex.Message)
                    Console.Write(vbCrLf)
                    Console.Write(ex.Message)
                    Console.Write(vbCrLf)

                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                End Try
            End Using
            cn.Dispose()
        Catch ex As Exception
            strlog.Append(vbCrLf).Append("** errore (0) **  ").Append(ex.Message)
            Console.Write(vbCrLf)
            Console.Write(ex.Message)
            Console.Write(vbCrLf)
        End Try
    End Function
    Public Shared Function CaricaCostoMedio_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TD_Costo_Medio " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TD_Costo_Periodo, " & vbCrLf
        sqlstr0 += "TD_Costo_Data, " & vbCrLf
        sqlstr0 += "TC_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TD_Costo_Medio " & vbCrLf
        sqlstr0 += ") "
        sqlstr0 += " values"

        Dim mValore_da_tabella_Listino As Double = 0

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        'Per i DIBE l'UM di riferimento è unita_misura_1_id
        '       se UM1 <>um_riferimento_capacita_id il costo va diviso per il qxc per uttenere il valore relativo all'unità minima di vendita

        'Per i Bollicine è um_riferimento_capacita_id 
        '       i valori vanno presi così come sono (sono riferiti all'unità minima)


        Dim Mysqlstr As String = ""
        If Gestionale = "D" Then
            Mysqlstr &= " SELECT " & vbCrLf
            Mysqlstr &= " 	articolo.id_articolo," & vbCrLf
            Mysqlstr &= "     costo_medio_carico," & vbCrLf
            '' dicembre 2023 - il dato va analizzato indettaglio per applicare la logica come per le vendute.


            ' Mysqlstr &= "     if(articolo.id_unita_misura_1<>articolo.id_um_riferimento_capacita,costo_medio_carico/articolo.coefficiente_conversione,costo_medio_carico) costo_medio_carico," & vbCrLf

            Mysqlstr &= "     articolo.id_unita_misura_1," & vbCrLf
            Mysqlstr &= "     articolo.id_unita_misura_2," & vbCrLf
            Mysqlstr &= "     articolo.id_um_riferimento_capacita," & vbCrLf
            Mysqlstr &= "     articolo.coefficiente_conversione ," & vbCrLf
            Mysqlstr &= "     articolo.nome," & vbCrLf
            Mysqlstr &= "     articolo.descrizione" & vbCrLf
            Mysqlstr &= " FROM articolo_costo" & vbCrLf
            Mysqlstr &= " 	inner join articolo on" & vbCrLf
            Mysqlstr &= " 		articolo_costo.id_articolo = articolo.id_articolo" & vbCrLf
            Mysqlstr &= " where costo_medio_carico>0" & vbCrLf

            'Mysqlstr &= "(SELECT distinct" & vbCrLf
            'Mysqlstr &= "   id_articolo," & vbCrLf
            'Mysqlstr &= "   costo_medio_carico " & vbCrLf
            'Mysqlstr &= " FROM articolo_costo " & vbCrLf
            'Mysqlstr &= " where  ifnull(giacenza_totale, 0) <> 0" & vbCrLf
            'Mysqlstr &= " )" & vbCrLf

        Else
            ' bollicine
            Mysqlstr &= " SELECT " & vbCrLf
            Mysqlstr &= " 	articolo.id_articolo," & vbCrLf
            Mysqlstr &= "     costo_medio_carico," & vbCrLf
            'Mysqlstr &= "     if(articolo.id_unita_misura_1<>articolo.id_um_riferimento_capacita,costo_medio_carico/articolo.coefficiente_conversione,costo_medio_carico) costo_medio_carico," & vbCrLf
            Mysqlstr &= "     articolo.id_unita_misura_1," & vbCrLf
            Mysqlstr &= "     articolo.id_unita_misura_2," & vbCrLf
            Mysqlstr &= "     articolo.id_um_riferimento_capacita," & vbCrLf
            Mysqlstr &= "     articolo.coefficiente_conversione ," & vbCrLf
            Mysqlstr &= "     articolo.nome," & vbCrLf
            Mysqlstr &= "     articolo.descrizione" & vbCrLf
            Mysqlstr &= " FROM articolo_costo" & vbCrLf
            Mysqlstr &= " 	inner join articolo on" & vbCrLf
            Mysqlstr &= " 		articolo_costo.id_articolo = articolo.id_articolo" & vbCrLf
            Mysqlstr &= " where costo_medio_carico>0" & vbCrLf

        End If

        Dim sqlstr As String = ""


        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0

        Dim mCostoMedioDataElab As String = DateTime.Now.Year.ToString.PadLeft(4, "0") & DateTime.Now.Month.ToString.PadLeft(2, "0") & DateTime.Now.Day.ToString.PadLeft(2, "0")


        Dim mArticolo As String = ""
        Dim mCostoMedioCarico As String = ""


        ' Dim StockCodiceFiliale As String = ""



        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione
        Try


            sqlCommand.Connection = cn
            Using cn
                cn.Open()
                sqlCommand.CommandText = "BEGIN TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                Try
                    Using mySqlConn
                        mySqlConn.Open()

                        Dim numeroinsert As Integer = 0
                        Dim querytotale As String = ""
                        records = 0
                        MysqlCommand.CommandText = Mysqlstr
                        MysqlCommand.CommandTimeout = 0
                        MysqlReader = MysqlCommand.ExecuteReader()
                        '   Dim mTipoMovimento As String = ""    '' V=vendita O=Omaggio R=reso

                        strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        Console.Write("                 Fine lettura MySQL ")
                        Console.Write(vbCrLf)
                        Console.Write(vbCrLf)
                        Console.Write("COSTO MEDIO")
                        Console.Write(vbCrLf)

                        While MysqlReader.Read()

                            Try
                                Application.DoEvents()
                                records += 1
                                If records Mod 10 = 0 Then
                                    Console.Write(records)
                                    Console.Write(vbCr)
                                End If


                                Try

                                    ''
                                    '' spacchetto i dati 
                                    '' dicembre 2023 - applicata logica delle consegne su DIBE
                                    '' come se unità consega fosse semprte UM1
                                    If Gestionale = "D" Then
                                        'dibe
                                        If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                            'If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_unita_misura_1") Then
                                            If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                                'fattore_conversione = 1
                                                mCostoMedioCarico = MysqlReader("costo_medio_carico").ToString.Replace(",", ".")
                                            Else
                                                '' giugno 2023 -- applicata la stessa logica del flusso Bollicine
                                                '' a causa della configurazione di Nuova Alba che specifica sempre un fattore di conversione per i fusti
                                                '' vers. originale
                                                ''              fattore_conversione = MysqlReader("coefficiente_conversione")

                                                '' luglio 2023 - discriminato per Nuova Alba in attesa di capire come gestire le UM 1/2 rif su Dibe

                                                ''If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_um_riferimento_capacita") Then
                                                ''    fattore_conversione = 1
                                                ''Else
                                                ''    fattore_conversione = MysqlReader("coefficiente_conversione")
                                                ''End If

                                                If mIDSocio = 80 And MysqlReader("id_unita_misura_1").ToString.Trim = "FS" _
                                                                         And (MysqlReader("id_unita_misura_2").ToString.Trim = "LT" Or MysqlReader("id_unita_misura_2").ToString.Trim = "HL") Then
                                                    'fattore_conversione = 1
                                                    mCostoMedioCarico = MysqlReader("costo_medio_carico").ToString.Replace(",", ".")
                                                Else
                                                    ' fattore_conversione = MysqlReader("coefficiente_conversione")
                                                    mCostoMedioCarico = (MysqlReader("costo_medio_carico") / MysqlReader("coefficiente_conversione")).ToString.Replace(",", ".")
                                                End If

                                            End If
                                            'Else
                                            '    '' da verificare !!!!!!!!
                                            '    'fattore_conversione = 1
                                            '    mCostoMedioCarico = MysqlReader("costo_medio_carico").ToString.Replace(",", ".")
                                            'End If
                                        Else
                                            '' da verificare !!!!!!!!
                                            ' fattore_conversione = 1
                                            mCostoMedioCarico = MysqlReader("costo_medio_carico").ToString.Replace(",", ".")
                                        End If
                                    Else
                                        ' bollicine

                                        mCostoMedioCarico = MysqlReader("costo_medio_carico").ToString.Replace(",", ".")
                                    End If
                                    mArticolo = MysqlReader("id_articolo").ToString.Replace("'", "''")
                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try





                                If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                    'ZipList.Items.Add("-- Azzeramento Dati ")
                                    sqlstr = "DELETE  from Td_Costo_Medio where TC_Soci_Codice=" & mIDSocio.Trim & " and TD_Costo_data=" & mCostoMedioDataElab
                                    sqlCommand.CommandText = sqlstr
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    sqlstr = ""
                                End If

                                '' creo la query di inserimento


                                If Val(mCostoMedioCarico) = 0 Then
                                    recordsSkip += 1
                                Else

                                    'sqlstr0 += "(TC_Soci_Codice," & vbCrLf
                                    'sqlstr0 += "TD_Costo_Periodo, " & vbCrLf
                                    'sqlstr0 += "TD_Costo_Data, " & vbCrLf
                                    'sqlstr0 += "TC_Articoli_Codice, " & vbCrLf
                                    'sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
                                    'sqlstr0 += "TD_Costo_Medio " & vbCrLf

                                    sqlstr += " ("
                                    sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf         '' TC_Soci_Codice
                                    sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf         '' TC_Soci_Polo
                                    sqlstr += "'" & datariferimento & "'," & vbCrLf         '' TD_Costo_Periodo
                                    sqlstr += "'" & mCostoMedioDataElab & "'," & vbCrLf     '' TD_Costo_Data
                                    sqlstr += "null," & vbCrLf                              '' TC_Articoli_Codice
                                    sqlstr += "'" & mArticolo.Trim & "'," & vbCrLf          '' TI_Articoli_Codice
                                    sqlstr += "" & mCostoMedioCarico.Trim & vbCrLf          '' TD_Costo_Medio
                                    sqlstr += ")," & vbCrLf
                                    numeroinsert += 1
                                    If numeroinsert = 250 Then
                                        Try
                                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                            sqlCommand.CommandType = System.Data.CommandType.Text
                                            sqlCommand.ExecuteNonQuery()
                                        Catch ex As Exception
                                            strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                            Console.Write(vbCrLf)
                                            Console.Write(ex.Message)
                                            Console.Write(vbCrLf)
                                        End Try
                                        querytotale = ""
                                        numeroinsert = 0
                                        sqlstr = ""
                                        'Else
                                        '    querytotale = querytotale & sqlstr & vbCrLf
                                    End If
                                End If
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                CaricaCostoMedio_SH = 6

                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                                Try
                                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                Catch ex6 As Exception

                                End Try
                                Exit Function
                            End Try
                        End While
                        If sqlstr.Trim <> "" Then

                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            sqlCommand.ExecuteNonQuery()
                        End If
                    End Using
                    Console.Write(records)
                    Console.Write(vbCr)
                    If recordsErrati <> 0 Then
                        sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                        CaricaCostoMedio_SH = recordsErrati
                        'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                        'LblStato1000.Visible = True
                    Else
                        sqlCommand.CommandText = "COMMIT TRANSACTION"
                        CaricaCostoMedio_SH = 0
                    End If

                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                    'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                    'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

                Catch ex As Exception
                    '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                    CaricaCostoMedio_SH = Err.Number

                    strlog.Append(vbCrLf).Append("** errore (x) **  ").Append(ex.Message)
                    Console.Write(vbCrLf)
                    Console.Write(ex.Message)
                    Console.Write(vbCrLf)

                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                End Try
            End Using
            cn.Dispose()
        Catch ex As Exception
            strlog.Append(vbCrLf).Append("** errore (0) **  ").Append(ex.Message)
            Console.Write(vbCrLf)
            Console.Write(ex.Message)
            Console.Write(vbCrLf)
        End Try
    End Function
    Public Shared Function CaricaVendite_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Gestionale As String, ByVal datariferimento As String, ByVal mIDPolo As String) As Integer
        Dim sqlCommand As New SqlCommand
        Dim sqlstr0 As String = ""
        sqlstr0 = "insert into TI_Vendite " & vbCrLf
        sqlstr0 += "(TC_Soci_Codice," & vbCrLf
        sqlstr0 += "TC_Soci_Polo, " & vbCrLf
        sqlstr0 += "TI_Vendite_Periodo, " & vbCrLf
        sqlstr0 += "TI_Clienti_Codice, " & vbCrLf
        sqlstr0 += "TI_Articoli_Codice, " & vbCrLf
        sqlstr0 += "TI_Vendite_Pezzi, " & vbCrLf
        sqlstr0 += "TI_Vendite_Valore, " & vbCrLf
        ' nuovi campi-
        sqlstr0 += "TI_Vendite_Data_DDT, " & vbCrLf
        sqlstr0 += "TI_Vendite_Numero_DDT, " & vbCrLf
        sqlstr0 += "TI_Vendite_Tipo_Doc, " & vbCrLf
        sqlstr0 += "TI_Vendite_Filiale, " & vbCrLf
        sqlstr0 += "TI_Vendite_Pdc, " & vbCrLf
        sqlstr0 += "TI_Vendite_Listino, " & vbCrLf
        sqlstr0 += "TI_Vendite_Omaggi, " & vbCrLf
        sqlstr0 += "TI_Vendite_Valore_Lordo, " & vbCrLf
        sqlstr0 += "TI_Vendite_Pezzi_Origine, " & vbCrLf
        sqlstr0 += "TI_Vendite_qxc, " & vbCrLf
        sqlstr0 += "TI_Vendite_Id_Ordine, " & vbCrLf
        sqlstr0 += "TI_Vendite_Data_Ordine  " & vbCrLf
        '' giugno 2022 -- gestione agente ordine
        '' il dato esiste solo per i bollicine, per i DIBE imposto il campo con il codice agente del cliente
        sqlstr0 += ",TI_Vendite_Agente_Ordine  " & vbCrLf
        sqlstr0 += ") "
        sqlstr0 += " values"

        Dim mValore_da_tabella_Listino As Double = 0

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn

        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = ""
        If Gestionale = "D" Then
            Mysqlstr &= " (SELECT distinct" & vbCrLf
            Mysqlstr &= " ordine.id_ordine ordine_id_ordine," & vbCrLf
            Mysqlstr &= " ordine.data_ordine data_ordine_o_trasporto," & vbCrLf
            Mysqlstr &= " date_format(ordine.data_ordine,'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
            Mysqlstr &= " consegna.id_cliente, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_num, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_data, " & vbCrLf
            Mysqlstr &= " date_format(consegna.doc_trasporto_data,'%Y%m%d') as doc_trasporto_data_WH," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_posizione id_posizione_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_documento_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_articolo," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_ordine," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.quantita_consegnata," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_unita_misura id_unita_misura_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.prezzo_cessione," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.tipo_riga," & vbCrLf
            Mysqlstr &= " articolo.id_articolo id_articolo_tab," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_1," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_2," & vbCrLf
            Mysqlstr &= " articolo.id_um_riferimento_capacita," & vbCrLf
            Mysqlstr &= " if (articolo.coefficiente_conversione=0, 1, articolo.coefficiente_conversione) as coefficiente_conversione," & vbCrLf
            Mysqlstr &= " ifnull(cliente.id_magazzino,'') as id_magazzino," & vbCrLf

            Mysqlstr &= " cliente.id_cliente_fatturazione, " & vbCrLf

            Mysqlstr &= " listino_dettaglio.id_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.id_unita_misura as id_unita_misura_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_dal," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_al," & vbCrLf
            Mysqlstr &= " listino_dettaglio.prezzo_netto " & vbCrLf
            '' giugno 2022 -- gestione agente ordine - per i DIBE imposto il campo con il codice agente del cliente
            Mysqlstr &= " ,cliente.id_agente as Agente_ordine " & vbCrLf

            Mysqlstr &= " FROM consegna " & vbCrLf
            Mysqlstr &= " 	inner join consegna_dettaglio on" & vbCrLf
            Mysqlstr &= "       consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf
            Mysqlstr &= "  	inner join ordine on " & vbCrLf
            Mysqlstr &= "       ordine.id_ordine = consegna_dettaglio.id_ordine" & vbCrLf

            Mysqlstr &= "   left join cliente on " & vbCrLf

            Mysqlstr &= " 	    consegna.id_cliente = cliente.id_cliente and" & vbCrLf
            Mysqlstr &= "       consegna.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf

            ' Maggio 2019 - cambiato puntamento alla tabella storico articolo
            'Mysqlstr &= " 	left join articolo on " & vbCrLf
            Mysqlstr &= "   left join cda_bi." & dbSocio.Trim & "_articolo_storico articolo on" & vbCrLf
            Mysqlstr &= "         consegna_dettaglio.id_articolo = articolo.id_articolo" & vbCrLf

            Mysqlstr &= " 	left join (SELECT listino_dettaglio.* " & vbCrLf
            Mysqlstr &= " 	            FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 				inner join ( select id_listino," & vbCrLf
            Mysqlstr &= " 	                                id_articolo," & vbCrLf
            Mysqlstr &= " 	                                id_unita_misura," & vbCrLf
            Mysqlstr &= " 	                                q_scaglione," & vbCrLf
            Mysqlstr &= " 	                                flag_priorita," & vbCrLf
            Mysqlstr &= " 	                                max(data_validita_dal) data_validita_dal" & vbCrLf
            Mysqlstr &= " 	                          FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 							    group by id_listino,id_articolo,id_unita_misura,q_scaglione,flag_priorita" & vbCrLf

            Mysqlstr &= " 						) unico on " & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_listino 		= unico.id_listino and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_articolo 		= unico.id_articolo and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_unita_misura 	= unico.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.q_scaglione 		= unico.q_scaglione and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.flag_priorita 	= unico.flag_priorita and" & vbCrLf
            Mysqlstr &= " 	                    listino_dettaglio.data_validita_dal = unico.data_validita_dal" & vbCrLf
            Mysqlstr &= " 			) listino_dettaglio on" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_listino = ordine.id_listino and" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_articolo = consegna_dettaglio.id_articolo and" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_unita_misura = consegna_dettaglio.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 	ordine.data_ordine between listino_dettaglio.data_validita_dal and ifnull(listino_dettaglio.data_validita_al,curdate())" & vbCrLf

            Mysqlstr &= " where ifnull(consegna_dettaglio.id_ordine, 0) <> 0" & vbCrLf
            Mysqlstr &= "       and substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "' " & vbCrLf

            ' '' ***********************************************************************************************
            ' '' test
            ' '' ***********************************************************************************************
            'Mysqlstr &= "  and articolo.id_articolo='01069' and consegna.doc_trasporto_num like '%4284%'" & vbCrLf
            ' '' ***********************************************************************************************

            Mysqlstr &= " )" & vbCrLf
            Mysqlstr &= "union " & vbCrLf
            '/* `PRIMARY`*/
            Mysqlstr &= " (SELECT distinct" & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_ordine ordine_id_ordine," & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_data data_ordine_o_trasporto," & vbCrLf
            Mysqlstr &= " date_format(consegna.doc_trasporto_data,'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
            Mysqlstr &= " consegna.id_cliente, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_num, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_data, " & vbCrLf
            Mysqlstr &= " date_format(consegna.doc_trasporto_data,'%Y%m%d') as doc_trasporto_data_WH," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_posizione id_posizione_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_documento_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_articolo," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_ordine," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.quantita_consegnata," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_unita_misura id_unita_misura_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.prezzo_cessione," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.tipo_riga," & vbCrLf
            Mysqlstr &= " articolo.id_articolo id_articolo_tab," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_1," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_2," & vbCrLf
            Mysqlstr &= " articolo.id_um_riferimento_capacita," & vbCrLf
            Mysqlstr &= " if (articolo.coefficiente_conversione=0, 1, articolo.coefficiente_conversione) as coefficiente_conversione," & vbCrLf
            Mysqlstr &= " ifnull(cliente.id_magazzino,'') as id_magazzino," & vbCrLf

            Mysqlstr &= " cliente.id_cliente_fatturazione, " & vbCrLf

            Mysqlstr &= " listino_dettaglio.id_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.id_unita_misura as id_unita_misura_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_dal," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_al," & vbCrLf
            Mysqlstr &= " listino_dettaglio.prezzo_netto " & vbCrLf
            '' giugno 2022 -- gestione agente ordine - per i DIBE imposto il campo con il codice agente del cliente
            Mysqlstr &= " ,cliente.id_agente as agente_ordine " & vbCrLf

            Mysqlstr &= " FROM consegna" & vbCrLf

            Mysqlstr &= "   left join cliente on " & vbCrLf
            Mysqlstr &= " 		consegna.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente and" & vbCrLf
            Mysqlstr &= "       consegna.id_cliente = cliente.id_cliente" & vbCrLf

            Mysqlstr &= " 	inner join consegna_dettaglio on" & vbCrLf
            Mysqlstr &= "       consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf


            ' Maggio 2019 - cambiato puntamento alla tabella storico articoli
            'Mysqlstr &= " 	left join articolo on " & vbCrLf
            Mysqlstr &= "   left join cda_bi." & dbSocio.Trim & "_articolo_storico articolo on" & vbCrLf
            Mysqlstr &= "         consegna_dettaglio.id_articolo = articolo.id_articolo" & vbCrLf

            Mysqlstr &= " 	left join (SELECT listino_dettaglio.* " & vbCrLf
            Mysqlstr &= " 	               FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 						inner join ( select id_listino," & vbCrLf
            Mysqlstr &= " 	                                        id_articolo," & vbCrLf
            Mysqlstr &= " 	                                        id_unita_misura," & vbCrLf
            Mysqlstr &= " 	                                        q_scaglione," & vbCrLf
            Mysqlstr &= " 	                                        flag_priorita," & vbCrLf
            Mysqlstr &= " 	                                        max(data_validita_dal) data_validita_dal" & vbCrLf
            Mysqlstr &= " 	                                FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 									group by id_listino,id_articolo,id_unita_misura,q_scaglione,flag_priorita" & vbCrLf
            Mysqlstr &= " 								    ) unico on " & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_listino 		= unico.id_listino and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_articolo 		= unico.id_articolo and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_unita_misura 	= unico.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.q_scaglione 		= unico.q_scaglione and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.flag_priorita 	= unico.flag_priorita and" & vbCrLf
            Mysqlstr &= " 	                    listino_dettaglio.data_validita_dal = unico.data_validita_dal" & vbCrLf
            Mysqlstr &= " 			    ) listino_dettaglio on" & vbCrLf
            Mysqlstr &= " 	            listino_dettaglio.id_listino = cliente.id_listino and" & vbCrLf
            Mysqlstr &= " 	            listino_dettaglio.id_articolo = consegna_dettaglio.id_articolo and" & vbCrLf
            Mysqlstr &= " 	            listino_dettaglio.id_unita_misura = consegna_dettaglio.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 	            consegna.doc_trasporto_data between listino_dettaglio.data_validita_dal and ifnull(listino_dettaglio.data_validita_al,curdate())" & vbCrLf


            Mysqlstr &= " where ifnull(consegna_dettaglio.id_ordine,0) = 0 " & vbCrLf
            Mysqlstr &= "       and substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "' " & vbCrLf

            ' '' ***********************************************************************************************
            ' '' test
            ' '' ***********************************************************************************************
            'Mysqlstr &= "  and articolo.id_articolo='01069' and consegna.doc_trasporto_num like '%4284%'" & vbCrLf
            ' '' ***********************************************************************************************

            Mysqlstr &= " )" & vbCrLf

            Mysqlstr &= " order by  doc_trasporto_num, doc_trasporto_data,cast(id_posizione_consegna as UNSIGNED)" & vbCrLf
        Else
            ' bollicine
            Mysqlstr &= " (SELECT distinct" & vbCrLf
            ' novembre 2018 -  valorizzo i campi in base all'esistenza dell'ordine, se non esiste più prendo i valori da consegna
            'Mysqlstr &= " ordine.id_ordine ordine_id_ordine," & vbCrLf
            'Mysqlstr &= " ordine.data_ordine data_ordine_o_trasporto," & vbCrLf
            'Mysqlstr &= " date_format(ordine.data_ordine,'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
            '
            Mysqlstr &= " ifnull(ordine.id_ordine,consegna_dettaglio.id_ordine) ordine_id_ordine," & vbCrLf
            Mysqlstr &= " ifnull(ordine.data_ordine,consegna.doc_trasporto_data) data_ordine_o_trasporto," & vbCrLf
            Mysqlstr &= " date_format(ifnull(ordine.data_ordine,consegna.doc_trasporto_data),'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
            '
            Mysqlstr &= " consegna.id_cliente, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_num, " & vbCrLf
            Mysqlstr &= " consegna.doc_trasporto_data, " & vbCrLf
            Mysqlstr &= " date_format(consegna.doc_trasporto_data,'%Y%m%d') as doc_trasporto_data_WH," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_posizione id_posizione_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_documento_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_articolo," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_ordine," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.quantita_consegnata," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.id_unita_misura id_unita_misura_consegna," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.prezzo_cessione," & vbCrLf
            Mysqlstr &= " consegna_dettaglio.tipo_riga," & vbCrLf
            Mysqlstr &= " articolo.id_articolo id_articolo_tab," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_1," & vbCrLf
            Mysqlstr &= " articolo.id_unita_misura_2," & vbCrLf
            Mysqlstr &= " articolo.id_um_riferimento_capacita," & vbCrLf
            Mysqlstr &= " if (articolo.coefficiente_conversione=0, 1, articolo.coefficiente_conversione) as coefficiente_conversione," & vbCrLf
            Mysqlstr &= " ifnull(cliente.id_magazzino,'') as id_magazzino," & vbCrLf

            Mysqlstr &= " cliente.id_cliente_fatturazione, " & vbCrLf

            Mysqlstr &= " listino_dettaglio.id_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.id_unita_misura as id_unita_misura_listino," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_dal," & vbCrLf
            Mysqlstr &= " listino_dettaglio.data_validita_al," & vbCrLf
            Mysqlstr &= " listino_dettaglio.prezzo as prezzo_netto " & vbCrLf
            '' giugno 2022 -- gestione agente ordine 
            Mysqlstr &= " ,consegna.agente_ordine " & vbCrLf

            Mysqlstr &= " FROM consegna " & vbCrLf
            Mysqlstr &= " 	inner join consegna_dettaglio on" & vbCrLf
            Mysqlstr &= "       consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf

            ' novembre 2018 - messo left join su ordine al posto di inner
            Mysqlstr &= "   left join ordine on" & vbCrLf
            Mysqlstr &= "       ordine.id_ordine = consegna_dettaglio.id_documento_consegna " & vbCrLf


            Mysqlstr &= "   left join cliente on " & vbCrLf
            Mysqlstr &= " 	    consegna.id_cliente = cliente.id_cliente and" & vbCrLf
            Mysqlstr &= "       consegna.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf

            ' Maggio 2019 - cambiato puntamento alla tabella storico clienti
            'Mysqlstr &= " 	left join articolo on " & vbCrLf
            Mysqlstr &= "   left join cda_bi." & dbSocio.Trim & "_articolo_storico articolo on" & vbCrLf
            Mysqlstr &= "         consegna_dettaglio.id_articolo = articolo.id_articolo" & vbCrLf

            Mysqlstr &= " 	left join (SELECT listino_dettaglio.* " & vbCrLf
            Mysqlstr &= " 	            FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 				inner join ( select id_listino," & vbCrLf
            Mysqlstr &= " 	                                id_articolo," & vbCrLf
            Mysqlstr &= " 	                                id_unita_misura," & vbCrLf
            Mysqlstr &= " 	                                q_scaglione," & vbCrLf
            Mysqlstr &= " 	                                flag_priorita," & vbCrLf
            Mysqlstr &= " 	                                max(data_validita_dal) data_validita_dal" & vbCrLf
            Mysqlstr &= " 	                          FROM listino_dettaglio " & vbCrLf
            Mysqlstr &= " 							    group by id_listino,id_articolo,id_unita_misura,q_scaglione,flag_priorita" & vbCrLf

            Mysqlstr &= " 						) unico on " & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_listino 		= unico.id_listino and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_articolo 		= unico.id_articolo and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.id_unita_misura 	= unico.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.q_scaglione 		= unico.q_scaglione and" & vbCrLf
            Mysqlstr &= " 						listino_dettaglio.flag_priorita 	= unico.flag_priorita and" & vbCrLf
            Mysqlstr &= " 	                    listino_dettaglio.data_validita_dal = unico.data_validita_dal" & vbCrLf
            Mysqlstr &= " 			) listino_dettaglio on" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_listino = ordine.id_listino and" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_articolo = consegna_dettaglio.id_articolo and" & vbCrLf
            Mysqlstr &= " 	listino_dettaglio.id_unita_misura = consegna_dettaglio.id_unita_misura and" & vbCrLf
            Mysqlstr &= " 	ordine.data_ordine between listino_dettaglio.data_validita_dal and ifnull(listino_dettaglio.data_validita_al,curdate())" & vbCrLf

            Mysqlstr &= " where ifnull(consegna_dettaglio.id_ordine, 0) <> 0" & vbCrLf
            Mysqlstr &= "       and substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "'" & vbCrLf

            Mysqlstr &= " )" & vbCrLf


            '' agosto 2023 -- workaround per recuperare i dati di Fontanella di Luglio 2023 dopo cambio ragione sociale

            If mIDSocio = 16 And CType(datariferimento, Integer) < 202308 Then
                ''cda_bi.fggroup_anagrafica_consegna
                Mysqlstr &= " union " & vbCrLf
                Mysqlstr &= " (SELECT distinct" & vbCrLf
                ' novembre 2018 -  valorizzo i campi in base all'esistenza dell'ordine, se non esiste più prendo i valori da consegna
                'Mysqlstr &= " ordine.id_ordine ordine_id_ordine," & vbCrLf
                'Mysqlstr &= " ordine.data_ordine data_ordine_o_trasporto," & vbCrLf
                'Mysqlstr &= " date_format(ordine.data_ordine,'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
                '
                Mysqlstr &= " ifnull(ordine.id_ordine,consegna_dettaglio.id_ordine) ordine_id_ordine," & vbCrLf
                Mysqlstr &= " ifnull(ordine.data_ordine,consegna.doc_trasporto_data) data_ordine_o_trasporto," & vbCrLf
                Mysqlstr &= " date_format(ifnull(ordine.data_ordine,consegna.doc_trasporto_data),'%Y%m%d') as data_ordine_o_trasporto_WH," & vbCrLf
                '
                Mysqlstr &= " consegna.id_cliente, " & vbCrLf
                Mysqlstr &= " consegna.doc_trasporto_num, " & vbCrLf
                Mysqlstr &= " consegna.doc_trasporto_data, " & vbCrLf
                Mysqlstr &= " date_format(consegna.doc_trasporto_data,'%Y%m%d') as doc_trasporto_data_WH," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.id_posizione id_posizione_consegna," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.id_documento_consegna," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.id_articolo," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.id_ordine," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.quantita_consegnata," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.id_unita_misura id_unita_misura_consegna," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.prezzo_cessione," & vbCrLf
                Mysqlstr &= " consegna_dettaglio.tipo_riga," & vbCrLf
                Mysqlstr &= " articolo.id_articolo id_articolo_tab," & vbCrLf
                Mysqlstr &= " articolo.id_unita_misura_1," & vbCrLf
                Mysqlstr &= " articolo.id_unita_misura_2," & vbCrLf
                Mysqlstr &= " articolo.id_um_riferimento_capacita," & vbCrLf
                Mysqlstr &= " if (articolo.coefficiente_conversione=0, 1, articolo.coefficiente_conversione) as coefficiente_conversione," & vbCrLf
                Mysqlstr &= " ifnull(cliente.id_magazzino,'') as id_magazzino," & vbCrLf

                Mysqlstr &= " cliente.id_cliente_fatturazione, " & vbCrLf

                Mysqlstr &= " listino_dettaglio.id_listino," & vbCrLf
                Mysqlstr &= " listino_dettaglio.id_unita_misura as id_unita_misura_listino," & vbCrLf
                Mysqlstr &= " listino_dettaglio.data_validita_dal," & vbCrLf
                Mysqlstr &= " listino_dettaglio.data_validita_al," & vbCrLf
                Mysqlstr &= " listino_dettaglio.prezzo as prezzo_netto " & vbCrLf
                '' giugno 2022 -- gestione agente ordine 
                Mysqlstr &= " ,consegna.agente_ordine " & vbCrLf

                Mysqlstr &= " FROM cda_bi.fggroup_anagrafica_consegna consegna" & vbCrLf
                Mysqlstr &= " 	inner join cda_bi.fggroup_anagrafica_consegna_dettaglio consegna_dettaglio on" & vbCrLf
                Mysqlstr &= "       consegna_dettaglio.id_documento_consegna = consegna.id_documento_consegna" & vbCrLf

                ' novembre 2018 - messo left join su ordine al posto di inner
                Mysqlstr &= "   left join cda_bi.fggroup_anagrafica_ordine ordine on" & vbCrLf
                Mysqlstr &= "       ordine.id_ordine = consegna_dettaglio.id_documento_consegna " & vbCrLf


                Mysqlstr &= "   left join cliente on " & vbCrLf
                Mysqlstr &= " 	    consegna.id_cliente = cliente.id_cliente and" & vbCrLf
                Mysqlstr &= "       consegna.tipo_anagrafica_cliente = cliente.tipo_anagrafica_cliente" & vbCrLf

                Mysqlstr &= "   left join cda_bi.fggroup_articolo_storico articolo on" & vbCrLf
                Mysqlstr &= "         consegna_dettaglio.id_articolo = articolo.id_articolo" & vbCrLf

                Mysqlstr &= " 	left join (SELECT listino_dettaglio.* " & vbCrLf
                Mysqlstr &= " 	            FROM listino_dettaglio " & vbCrLf
                Mysqlstr &= " 				inner join ( select id_listino," & vbCrLf
                Mysqlstr &= " 	                                id_articolo," & vbCrLf
                Mysqlstr &= " 	                                id_unita_misura," & vbCrLf
                Mysqlstr &= " 	                                q_scaglione," & vbCrLf
                Mysqlstr &= " 	                                flag_priorita," & vbCrLf
                Mysqlstr &= " 	                                max(data_validita_dal) data_validita_dal" & vbCrLf
                Mysqlstr &= " 	                          FROM listino_dettaglio " & vbCrLf
                Mysqlstr &= " 							    group by id_listino,id_articolo,id_unita_misura,q_scaglione,flag_priorita" & vbCrLf

                Mysqlstr &= " 						) unico on " & vbCrLf
                Mysqlstr &= " 						listino_dettaglio.id_listino 		= unico.id_listino and" & vbCrLf
                Mysqlstr &= " 						listino_dettaglio.id_articolo 		= unico.id_articolo and" & vbCrLf
                Mysqlstr &= " 						listino_dettaglio.id_unita_misura 	= unico.id_unita_misura and" & vbCrLf
                Mysqlstr &= " 						listino_dettaglio.q_scaglione 		= unico.q_scaglione and" & vbCrLf
                Mysqlstr &= " 						listino_dettaglio.flag_priorita 	= unico.flag_priorita and" & vbCrLf
                Mysqlstr &= " 	                    listino_dettaglio.data_validita_dal = unico.data_validita_dal" & vbCrLf
                Mysqlstr &= " 			) listino_dettaglio on" & vbCrLf
                Mysqlstr &= " 	listino_dettaglio.id_listino = ordine.id_listino and" & vbCrLf
                Mysqlstr &= " 	listino_dettaglio.id_articolo = consegna_dettaglio.id_articolo and" & vbCrLf
                Mysqlstr &= " 	listino_dettaglio.id_unita_misura = consegna_dettaglio.id_unita_misura and" & vbCrLf
                Mysqlstr &= " 	ordine.data_ordine between listino_dettaglio.data_validita_dal and ifnull(listino_dettaglio.data_validita_al,curdate())" & vbCrLf

                Mysqlstr &= " where ifnull(consegna_dettaglio.id_ordine, 0) <> 0" & vbCrLf
                Mysqlstr &= "       and substring(date_format(consegna.doc_trasporto_data,'%Y%m%d'),1,6) = '" & datariferimento & "'" & vbCrLf

                Mysqlstr &= " )" & vbCrLf
            End If
            Mysqlstr &= " order by  doc_trasporto_num, doc_trasporto_data,cast(id_posizione_consegna as UNSIGNED)" & vbCrLf
        End If

        Dim sqlstr As String = ""

        Dim mId_Ordine As String = ""
        Dim mData_Ordine As String = ""

        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        Dim recordsSkip As Integer = 0


        Dim VenCli As String = ""
        Dim VenArt As String = ""
        Dim VenPezzi As String = ""
        Dim VenValore As String = ""
        Dim VenValoreLordo As String = ""

        Dim fattore_conversione As Double = 1

        Dim VenDataDDT As String = ""
        Dim VenNumeroDDT As String = ""
        Dim VenTipoDocumento As String = ""
        Dim VenCodiceFiliale As String = ""
        Dim VenPdc As String = ""
        '' Dim VenListino As String
        Dim VenOmaggi As String = ""

        Dim cn As New SqlConnection
        cn.ConnectionString = StringaDiConnessione
        Try


            sqlCommand.Connection = cn
            Using cn
                cn.Open()
                sqlCommand.CommandText = "BEGIN TRANSACTION"
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                Try
                    Using mySqlConn
                        mySqlConn.Open()


                        ' 0 - Periodo di riferimento	    Numerico	6	Formato yyyymm come per il nome del flusso
                        ' 1 - Data DDT	                    Numerico	8	Formato yyyymmdd
                        ' 2 - Numero DDT	                Testo	    12	
                        ' 3 - Tipo documento	            Testo	    1	“V” vendita, “R” reso da cliente
                        ' 4 - Codice Filiale	            Testo	    8	Codice che identifica la filiale di riferimento da cui è partita la vendita (es. deposito 1, deposito 2, cash & carry, ecc ...)
                        ' 5 - Codice Cliente	            Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                        ' 6 - Codice PdC	                Testo	    12	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Cliente
                        ' 7 - Codice Articolo	            Testo	    20	Il codice deve essere in accordo con quanto passato sul flusso dell’ anagrafica Articoli
                        ' 8 - Quantità Venduto	            Numerico	8	La quantità riga vendita al netto degli omaggi espresso in unità minima (es. pezzi, bottiglie, fusti). In caso di quantità negative il segno “-“ deve essere scritto alla posizione 80. *
                        ' 9 - Valore Venduto Netto	        Decimale	8.2	8 interi + separatore (.) + 2 decimali. È il valore in € comprensivo di accisa, al netto degli sconti e dell’ IVA. In caso di valori negativi il segno “-“ deve essere scritto alla posizione 88.
                        '10 - Prezzo listino Vendita	    Decimale	5.3	5 interi + separatore (.) + 3 decimali. È il valore di listino (comprensivo di accisa e al netto IVA) applicato all’articolo per quel cliente in questo documento al lordo degli sconti (in alternativa passare il valore di listino in vigore alla data di estrazione).
                        '11 - Quantità Omaggio	            Numerico	8	È il totale omaggi per articolo/documento espresso in unità minima (es. pezzi, bottiglie, fusti) *


                        Dim numeroinsert As Integer = 0
                        Dim querytotale As String = ""
                        records = 0
                        MysqlCommand.CommandText = Mysqlstr
                        MysqlCommand.CommandTimeout = 0
                        MysqlReader = MysqlCommand.ExecuteReader()
                        Dim mTipoMovimento As String = ""    '' V=vendita O=Omaggio R=reso

                        strlog.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        strlogSummary.Append(vbCrLf).Append(Now.ToString).Append(Space(5)).Append("                 Fine lettura MySQL ")
                        Console.Write("                 Fine lettura MySQL ")
                        Console.Write(vbCrLf)
                        Console.Write(vbCrLf)
                        Console.Write("Vendite")
                        Console.Write(vbCrLf)

                        While MysqlReader.Read()
                            'If MysqlReader("id_articolo").ToString = "TAM07" Then
                            '    Console.Write(vbCrLf)
                            'End If
                            Try
                                '' e' ridondante ... la lascio per chiarezza (la where determina il mese in elaborazione)
                                datariferimento = MysqlReader("doc_trasporto_data_WH").ToString.ToUpper.Trim.Substring(0, 6)
                                'LblMonitorRecord.Text = "Record " & SeqReader.LineNumber.ToString & " di " & FileLen.ToString
                                Application.DoEvents()
                                records += 1
                                If records Mod 10 = 0 Then
                                    Console.Write(records)
                                    Console.Write(vbCr)

                                End If


                                mId_Ordine = MysqlReader("ordine_id_ordine").ToString.ToUpper.Trim
                                mData_Ordine = MysqlReader("data_ordine_o_trasporto_WH").ToString.ToUpper.Trim

                                Try
                                    ''
                                    '' spacchetto i dati 

                                    'datariferimento = currentRow(0).ToString.ToUpper.Trim
                                    VenDataDDT = MysqlReader("doc_trasporto_data_WH").ToString.ToUpper.Trim
                                    VenNumeroDDT = MysqlReader("doc_trasporto_num").ToString.ToUpper.Trim

                                    ' differenza dibe/bolllicine
                                    If MysqlReader("tipo_riga").ToString.ToUpper.Trim = "VENDITA" Or MysqlReader("tipo_riga").ToString.ToUpper.Trim = "V" Then
                                        If MysqlReader("quantita_consegnata") >= 0 Then
                                            mTipoMovimento = "V"
                                            VenTipoDocumento = "V"
                                        Else
                                            mTipoMovimento = "R"
                                            VenTipoDocumento = "R"
                                        End If
                                    Else
                                        mTipoMovimento = "O"
                                        VenTipoDocumento = "V"
                                    End If
                                    ''VenTipoDocumento = MysqlReader("doc_trasporto_data_WH").ToString.ToUpper.Trim
                                    If IsDBNull(MysqlReader("id_magazzino")) Then
                                        VenCodiceFiliale = ""
                                    Else
                                        VenCodiceFiliale = MysqlReader("id_magazzino").ToString.ToUpper.Trim
                                    End If

                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try
                                Try
                                    If IsDBNull(MysqlReader("id_cliente_fatturazione")) Then
                                        ' sono sul cliente di fatturazione - forzo il codice sul pdc
                                        VenCli = MysqlReader("id_cliente").ToString.ToUpper.Trim
                                        VenPdc = MysqlReader("id_cliente").ToString.ToUpper.Trim
                                    Else
                                        ' sono sul pdc - valorizzo la coppia di dati
                                        VenCli = MysqlReader("id_cliente_fatturazione").ToString.ToUpper.Trim
                                        VenPdc = MysqlReader("id_cliente").ToString.ToUpper.Trim
                                    End If

                                    VenArt = MysqlReader("id_articolo").ToString.ToUpper.Trim

                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (2) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try
                                Try
                                    If VenArt = "***" Then
                                        VenArt = "***"
                                    End If
                                    If IsDBNull(MysqlReader("data_validita_dal")) Then
                                        ''*************************************************************************************
                                        ''
                                        '' se il listino è null calcolo il prezzo di listino in base ai valori di vendita
                                        '' 
                                        ''      prezzo_listino = prezzo_cessione / coefficiente_conversione
                                        ''*************************************************************************************

                                        mValore_da_tabella_Listino = MysqlReader("prezzo_cessione") '' / MysqlReader("coefficiente_conversione")
                                    Else
                                        ''*************************************************************************************
                                        '' se listino data inizio è superiore alla data ordine devo cercare il listino corretto
                                        ''*************************************************************************************
                                        If MysqlReader("data_validita_dal") > MysqlReader("data_ordine_o_trasporto") Then
                                            mValore_da_tabella_Listino = CercaListinoPerData(dbSocio,
                                                                                             MysqlReader("id_listino"),
                                                                                             MysqlReader("id_articolo"),
                                                                                             MysqlReader("data_ordine_o_trasporto"),
                                                                                             MysqlReader("id_unita_misura_consegna"))
                                        Else
                                            mValore_da_tabella_Listino = MysqlReader("prezzo_netto")
                                        End If
                                    End If
                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (3) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try
                                Try
                                    If Gestionale = "D" Then
                                        ''*************************************************************************************
                                        '' calcolo fattore conversione
                                        '' 1. se id_unita_misura_consegna = id_unita_misura_1
                                        ''      1.1 se id_unita_misura_2 = null allora fattore_conversione = 1
                                        ''      1.1 se id_unita_misura_2 NOT null allora fattore_conversione = coefficiente_conversione
                                        ''
                                        ''      prezzo_listino = prezzo_listino da tabella 
                                        ''*************************************************************************************

                                        If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                            If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_unita_misura_1") Then
                                                If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                                    fattore_conversione = 1
                                                Else
                                                    '' giugno 2023 -- applicata la stessa logica del flusso Bollicine
                                                    '' a causa della configurazione di Nuova Alba che specifica sempre un fattore di conversione per i fusti
                                                    '' vers. originale
                                                    ''              fattore_conversione = MysqlReader("coefficiente_conversione")

                                                    '' luglio 2023 - discriminato per Nuova Alba in attesa di capire come gestire le UM 1/2 rif su Dibe

                                                    ''If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_um_riferimento_capacita") Then
                                                    ''    fattore_conversione = 1
                                                    ''Else
                                                    ''    fattore_conversione = MysqlReader("coefficiente_conversione")
                                                    ''End If

                                                    If mIDSocio = 80 And MysqlReader("id_unita_misura_1").ToString.Trim = "FS" _
                                                                     And (MysqlReader("id_unita_misura_2").ToString.Trim = "LT" Or MysqlReader("id_unita_misura_2").ToString.Trim = "HL") Then
                                                        fattore_conversione = 1
                                                    Else
                                                        fattore_conversione = MysqlReader("coefficiente_conversione")
                                                    End If

                                                End If
                                            Else
                                                '' da verificare !!!!!!!!
                                                fattore_conversione = 1
                                            End If
                                        Else
                                            '' da verificare !!!!!!!!
                                            fattore_conversione = 1
                                        End If
                                    Else ' bollicine
                                        ''*************************************************************************************
                                        '' calcolo fattore conversione
                                        '' 1. se id_unita_misura_consegna = id_unita_misura_1
                                        ''      1.1 se id_unita_misura_2 = null allora fattore_conversione = 1
                                        ''      1.2 se id_unita_misura_2 NOT null 
                                        ''          1.2.1 se id_unita_misura_consegna = id_um_riferimento_capacita 
                                        ''                  fattore_conversione = 1
                                        ''              else 
                                        ''                  fattore_conversione = coefficiente_conversione 
                                        ''
                                        '' in base ai nuovi ragionamenti e forzature specifici di Bollicine
                                        ''*************************************************************************************

                                        'id_um_riferimento_capacita
                                        If Not IsDBNull(MysqlReader("id_unita_misura_1")) Then
                                            'If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_unita_misura_1") Then
                                            If IsDBNull(MysqlReader("id_unita_misura_2")) Then
                                                fattore_conversione = 1
                                            Else
                                                If MysqlReader("id_unita_misura_consegna") = MysqlReader("id_um_riferimento_capacita") Then
                                                    fattore_conversione = 1
                                                Else
                                                    fattore_conversione = MysqlReader("coefficiente_conversione")
                                                End If

                                            End If
                                            'Else
                                            '' da verificare !!!!!!!!
                                            'fattore_conversione = 1
                                            ' End If
                                        Else
                                            '' da verificare !!!!!!!!
                                            fattore_conversione = 1
                                        End If
                                    End If
                                    '------------------------------------------------------------------------------------------
                                    '' forzo il valore sul campo omaggi
                                    '' su WH 2.0 i pezzi venduti son comprensivi degli omaggi
                                    '' in SH ogni riga è vendita oppure omaggi
                                    '------------------------------------------------------------------------------------------
                                    'VenPezzi = MysqlReader("quantita_consegnata").ToString.ToUpper.Trim.Replace(",", ".")
                                    'VenValore = MysqlReader("prezzo_cessione").ToString.ToUpper.Trim.Replace(",", ".")
                                    'VenOmaggi = MysqlReader("quantita_consegnata").ToString.ToUpper.Trim.Replace(",", ".")
                                    '------------------------------------------------------------------------------------------

                                    ''------------------------------------------------------
                                    '' QUANTITA' E VALORE
                                    ''---------------------------------------
                                    '' venpezzi = quantita_consegnata * fattore_conversione
                                    '' venvalore = prezzo_cessione * quantita_consegnata 

                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (4) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try
                                Try

                                    If mTipoMovimento = "O" Then
                                        VenOmaggi = (MysqlReader("quantita_consegnata") * fattore_conversione).ToString.Trim.Replace(",", ".")
                                        VenPezzi = (MysqlReader("quantita_consegnata") * fattore_conversione).ToString.Trim.Replace(",", ".")
                                        VenValore = 0
                                    Else
                                        VenOmaggi = 0
                                        VenPezzi = (MysqlReader("quantita_consegnata") * fattore_conversione).ToString.Trim.Replace(",", ".")
                                        VenValore = (MysqlReader("prezzo_cessione") * MysqlReader("quantita_consegnata")).ToString.ToUpper.Trim.Replace(",", ".")
                                    End If
                                    VenValoreLordo = MysqlReader("quantita_consegnata") * mValore_da_tabella_Listino
                                    'If IsNumeric(VenOmaggi) Then
                                    '    ' sommo la quantità omaggi alla qtavenduto
                                    '    VenPezzi = CStr(CInt(currentRow(8)) + CInt(currentRow(11))).Replace(",", ".").Trim
                                    'End If


                                    '' verifica se sitratta di "R" esi
                                    If VenTipoDocumento.Trim.ToUpper = "R" Then

                                        VenPezzi = "-" & VenPezzi.Replace("-", "")
                                        VenOmaggi = "-" & CInt(VenOmaggi).ToString.Replace(",", ".").Replace("-", "")

                                        VenValore = (Val(VenValore.Replace("-", "")) * -1).ToString.Replace(",", ".").Trim
                                    End If

                                Catch ex As Exception
                                    strlog.Append(vbCrLf).Append("** errore (5) **  ").Append(ex.Message)
                                    Console.Write(vbCrLf)
                                    Console.Write(ex.Message)
                                    Console.Write(vbCrLf)
                                End Try



                                If records = 1 Then       'prima lettura .. rilevo i parametri per la pulizia DB
                                    'ZipList.Items.Add("-- Azzeramento Dati ")
                                    sqlstr = "DELETE  from TI_Vendite where TC_Soci_Codice=" & mIDSocio.Trim & " and TI_Vendite_Periodo=" & datariferimento
                                    sqlCommand.CommandText = sqlstr
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                    sqlstr = ""
                                End If

                                '' creo la query di inserimento
                                If Val(VenPezzi) = 0 And Val(VenValore) = 0 And Val(VenOmaggi) = 0 Then
                                    recordsSkip += 1
                                Else
                                    '' creo la query di inserimento
                                    'sqlstr = "insert into TI_Vendite " & vbCrLf
                                    'sqlstr += "(TC_Soci_Codice," & vbCrLf
                                    'sqlstr += "TC_Soci_Polo, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Periodo, " & vbCrLf
                                    'sqlstr += "TI_Clienti_Codice, " & vbCrLf
                                    'sqlstr += "TI_Articoli_Codice, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Pezzi, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Valore, " & vbCrLf
                                    '' nuovi campi-
                                    'sqlstr += "TI_Vendite_Data_DDT, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Numero_DDT, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Tipo_Doc, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Filiale, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Pdc, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Listino, " & vbCrLf
                                    'sqlstr += "TI_Vendite_Omaggi " & vbCrLf
                                    'sqlstr += ") "
                                    sqlstr += " ("
                                    sqlstr += mIDSocio.ToString.Trim & "," & vbCrLf
                                    sqlstr += mIDPolo.Trim & "," & vbCrLf
                                    sqlstr += datariferimento & "," & vbCrLf
                                    sqlstr += "'" & VenCli.Trim & "'," & vbCrLf
                                    sqlstr += "'" & VenArt.Replace("'", "''").Trim & "'," & vbCrLf
                                    sqlstr += "" & VenPezzi.Trim & "," & vbCrLf
                                    sqlstr += "" & VenValore.Trim & "," & vbCrLf
                                    '' nuovi campi
                                    sqlstr += "'" & VenDataDDT.Trim & "'," & vbCrLf
                                    If VenNumeroDDT.Trim.Length > 12 Then
                                        If Gestionale = "B" Then
                                            VenNumeroDDT = VenNumeroDDT.Substring(Len(VenNumeroDDT) - 12)
                                        Else
                                            VenNumeroDDT = VenNumeroDDT.Substring(0, 2)
                                        End If
                                    End If
                                    sqlstr += "'" & VenNumeroDDT.Trim & "'," & vbCrLf
                                    sqlstr += "'" & VenTipoDocumento.Trim & "'," & vbCrLf
                                    sqlstr += "'" & VenCodiceFiliale.Trim & "'," & vbCrLf
                                    sqlstr += "'" & VenPdc.Trim & "'," & vbCrLf
                                    'sqlstr += "" & VenListino.Trim & " ," & vbCrLf
                                    sqlstr += "" & mValore_da_tabella_Listino.ToString.Trim.Replace(",", ".") & " ," & vbCrLf
                                    sqlstr += "" & VenOmaggi.Trim & "," & vbCrLf
                                    sqlstr += "" & VenValoreLordo.ToString.Trim.Replace(",", ".") & "," & vbCrLf
                                    sqlstr += "" & MysqlReader("quantita_consegnata").ToString.Trim.Replace(",", ".") & "," & vbCrLf
                                    sqlstr += "" & fattore_conversione.ToString.Trim.Replace(",", ".") & "," & vbCrLf

                                    sqlstr += "'" & mId_Ordine.Trim & "'," & vbCrLf
                                    sqlstr += "'" & mData_Ordine.Trim & "'" & vbCrLf


                                    '' giugno 2022 -- inserimento codice agfente ordine
                                    'agente_ordine
                                    sqlstr += ",'" & MysqlReader("agente_ordine").ToString.Trim & "'" & vbCrLf

                                    sqlstr += ")," & vbCrLf
                                    numeroinsert += 1
                                    If numeroinsert = 100 Then
                                        Try


                                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                                            sqlCommand.CommandType = System.Data.CommandType.Text
                                            sqlCommand.ExecuteNonQuery()
                                        Catch ex As Exception
                                            strlog.Append(vbCrLf).Append("** errore (1) **  ").Append(ex.Message)
                                            Console.Write(vbCrLf)
                                            Console.Write(ex.Message)
                                            Console.Write(vbCrLf)
                                        End Try
                                        querytotale = ""
                                        numeroinsert = 0
                                        sqlstr = ""
                                        'Else
                                        '    querytotale = querytotale & sqlstr & vbCrLf
                                    End If
                                End If
                            Catch ex As Exception
                                strlog.Append(vbCrLf).Append("** errore (6) **  ").Append(ex.Message)
                                CaricaVendite_SH = 6

                                Console.Write(vbCrLf)
                                Console.Write(ex.Message)
                                Console.Write(vbCrLf)
                                Try
                                    sqlCommand.CommandText = "COMMIT TRANSACTION"
                                    sqlCommand.CommandType = System.Data.CommandType.Text
                                    sqlCommand.ExecuteNonQuery()
                                Catch ex6 As Exception

                                End Try
                                Exit Function
                            End Try
                        End While
                        If sqlstr.Trim <> "" Then

                            sqlCommand.CommandText = sqlstr0 & sqlstr.Trim.Substring(0, sqlstr.Trim.Length - 1)
                            sqlCommand.CommandType = System.Data.CommandType.Text
                            sqlCommand.ExecuteNonQuery()
                        End If
                    End Using
                    Console.Write(records)
                    Console.Write(vbCr)
                    If recordsErrati <> 0 Then
                        sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                        CaricaVendite_SH = recordsErrati
                        'LblStato1000.Text = "Interrotto  :  RECORDS ERRATI NEL FLUSSO"
                        'LblStato1000.Visible = True
                    Else
                        sqlCommand.CommandText = "COMMIT TRANSACTION"
                        CaricaVendite_SH = 0
                    End If

                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                    'ZipList.Items.Add("-- Records Trattati : " & records.ToString)
                    'ZipList.Items.Add("-- Records ERRATI : " & recordsErrati.ToString)

                Catch ex As Exception
                    '' se c'è un errore annullo le operazioni sul db e ritorno il codice
                    CaricaVendite_SH = Err.Number

                    strlog.Append(vbCrLf).Append("** errore (x) **  ").Append(ex.Message)
                    Console.Write(vbCrLf)
                    Console.Write(ex.Message)
                    Console.Write(vbCrLf)

                    sqlCommand.CommandText = "ROLLBACK TRANSACTION"
                    sqlCommand.CommandType = System.Data.CommandType.Text
                    sqlCommand.ExecuteNonQuery()
                End Try
            End Using
            cn.Dispose()
        Catch ex As Exception
            strlog.Append(vbCrLf).Append("** errore (0) **  ").Append(ex.Message)
            Console.Write(vbCrLf)
            Console.Write(ex.Message)
            Console.Write(vbCrLf)
        End Try
    End Function
    Public Shared Function CercaListinoPerData(ByVal dbSocio As String, ByVal id_listino As String, ByVal id_articolo As String, ByVal datariferimento As DateTime, ByVal UMConsegna As String) As Double

        CercaListinoPerData = -1

        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        MysqlCommand.Connection = mySqlConn
        Dim MysqlReader As MySql.Data.MySqlClient.MySqlDataReader

        Dim Mysqlstr As String = ""
        Mysqlstr &= " select "
        Mysqlstr &= "   id_listino," & vbCrLf
        Mysqlstr &= "   id_articolo," & vbCrLf
        Mysqlstr &= "   id_unita_misura," & vbCrLf
        Mysqlstr &= "   q_scaglione," & vbCrLf
        Mysqlstr &= "   flag_priorita, " & vbCrLf
        Mysqlstr &= "   data_validita_dal, " & vbCrLf
        Mysqlstr &= "   prezzo_netto " & vbCrLf
        Mysqlstr &= " FROM listino_dettaglio" & vbCrLf
        Mysqlstr &= " where" & vbCrLf
        Mysqlstr &= "   id_listino='" & id_listino.Trim & "' and" & vbCrLf
        Mysqlstr &= "   id_articolo='" & id_articolo.Trim & "' and" & vbCrLf
        Mysqlstr &= "   id_unita_misura ='" & UMConsegna.Trim & "' and" & vbCrLf
        Mysqlstr &= "   data_validita_dal <='" & FormatDateTime(datariferimento, DateFormat.ShortDate) & "' and" & vbCrLf
        Mysqlstr &= " order by" & vbCrLf
        Mysqlstr &= "   data_validita_dal" & vbCrLf
        Using mySqlConn
            Try
                mySqlConn.Open()
                MysqlCommand.CommandText = Mysqlstr
                MysqlReader = MysqlCommand.ExecuteReader()
                While MysqlReader.Read()
                    CercaListinoPerData = MysqlReader("prezzo_netto")
                End While
                MysqlReader.Close()
            Catch ex As Exception
                MsgBox(ex.Message)
                CercaListinoPerData = -1
            End Try
        End Using
    End Function
    Public Shared Function CheckBloccoElaborazione(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        CheckBloccoElaborazione = False
        Dim sqlstr As String = ""
        Dim Conn As New SqlClient.SqlConnection
        Dim myCommand As New SqlCommand
        Dim myReader As SqlDataReader
        Conn.ConnectionString = Globale_SH.StringaDiConnessione

        Using Conn
            Conn.Open()
            Dim records As Integer = 0
            If Struttura_socio.CodificaClientela = "1" Then  '' manuale
                Console.Write("*** Codifica Manuale Clienti ***")
                strlog.Append("*** Codifica Manuale Clienti ***")
                CheckBloccoElaborazione = True
            Else
                ' lista clienti con blocco
                sqlstr = ""
                sqlstr &= " select " & vbCrLf
                sqlstr &= "  TD_Clienti_Stato" & vbCrLf
                sqlstr &= " ,td_stato_clienti.TD_Stato_Clienti_Descrizione" & vbCrLf
                sqlstr &= " ,TI_Clienti_Codice" & vbCrLf
                sqlstr &= " ,TI_Clienti_Codice_Pdc" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Ragione_Sociale,'') as TI_Clienti_Ragione_Sociale" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Insegna,'') as TI_Clienti_Insegna" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Indirizzo_Pdc,'') as TI_Clienti_Indirizzo_Pdc" & vbCrLf
                sqlstr &= " FROM TD_Clienti_20 " & vbCrLf
                sqlstr &= "     inner join td_stato_clienti on " & vbCrLf
                sqlstr &= "         td_stato_clienti.TD_Stato_Clienti_Codice = TD_Clienti_20.TD_Clienti_Stato" & vbCrLf
                sqlstr &= " where " & vbCrLf
                sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
                sqlstr &= "     and " & vbCrLf
                Dim mDataRiferimento As String = ""
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                    mDataRiferimento = periodoRiferimento(Struttura_socio.SocioID, Struttura_socio.PoloID, datariferimento)
                Else
                    mDataRiferimento = datariferimento
                End If
                sqlstr &= "     TD_Clienti_Periodo='" & mDataRiferimento & "'" & vbCrLf
                sqlstr &= "     and " & vbCrLf
                sqlstr &= "     td_stato_clienti.TD_Stato_Clienti_Blocco_SH=1" & vbCrLf


                myCommand.Connection = Conn
                myCommand.CommandText = sqlstr

                myReader = myCommand.ExecuteReader()

                Console.Write(vbCrLf)
                If Not myReader.HasRows Then
                    Console.Write("Nessun Cliente Bloccato")
                    strlog.Append("Nessun Cliente Bloccato")
                Else
                    CheckBloccoElaborazione = True
                    strlog.AppendLine()
                    Console.Write("Clienti Con Blocco")
                    strlog.AppendLine(Space(20)).Append("****************************")
                    strlog.AppendLine(Space(20)).Append("**** Clienti Con Blocco ****")
                    strlog.AppendLine(Space(20)).Append("****************************")
                End If
                Console.Write(vbCrLf)
                strlog.AppendLine()
                Application.DoEvents()
                records = 0
                While myReader.Read()
                    Application.DoEvents()
                    records += 1
                    '
                    Console.Write("Cliente " & myReader("TI_Clienti_Codice").ToString.Trim & _
                                  " " & _
                                  myReader("TI_Clienti_Codice_Pdc").ToString.Trim)
                    Console.Write(vbCrLf)
                    Console.Write(myReader("TI_Clienti_Ragione_Sociale").ToString.Trim)
                    Console.Write(vbCrLf)
                    Console.Write(myReader("TI_Clienti_Insegna").ToString.Trim)
                    Console.Write(myReader("TD_Stato_Clienti_Descrizione").ToString.Trim)
                    Console.Write(vbCrLf)
                    Console.Write("-------------------------------------------------------")
                    Console.Write(vbCrLf)

                    strlog.Append("Cliente " & myReader("TI_Clienti_Codice").ToString.Trim).Append(" ").Append(myReader("TI_Clienti_Codice_Pdc").ToString.Trim)
                    strlog.AppendLine()
                    If myReader("TI_Clienti_Ragione_Sociale").ToString.Trim <> "" Then
                        strlog.Append(myReader("TI_Clienti_Ragione_Sociale").ToString.Trim)
                        strlog.AppendLine()
                    End If
                    If myReader("TI_Clienti_Insegna").ToString.Trim <> "" Then
                        strlog.Append(myReader("TI_Clienti_Insegna").ToString.Trim)
                        strlog.AppendLine()
                    End If
                    strlog.Append(myReader("TD_Stato_Clienti_Descrizione").ToString.Trim)
                    strlog.AppendLine()
                    strlog.AppendLine("-------------------------------------------------------")
                    'strlog.AppendLine()
                    Application.DoEvents()
                End While
                myReader.Close()
            End If
            ' lista articoli con blocco
            sqlstr = ""
            sqlstr &= " select " & vbCrLf
            sqlstr &= "  TD_Articoli_Stato" & vbCrLf
            sqlstr &= " ,TD_Stato_Articoli.TD_Stato_Articoli_Descrizione" & vbCrLf
            sqlstr &= " ,TI_Articoli_Codice" & vbCrLf
            sqlstr &= " ,TI_Articoli_Descrizione" & vbCrLf

            sqlstr &= " FROM TD_Articoli " & vbCrLf
            sqlstr &= "     inner join TD_Stato_Articoli on " & vbCrLf
            sqlstr &= "         TD_Stato_Articoli.TD_Stato_Articoli_Codice = TD_Articoli.TD_Articoli_Stato" & vbCrLf
            sqlstr &= " where " & vbCrLf
            sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TD_articoli_Periodo='" & datariferimento & "'" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TD_Stato_Articoli.TD_Stato_articoli_Blocco_SH=1" & vbCrLf


            myCommand.Connection = Conn
            myCommand.CommandText = sqlstr

            myReader = myCommand.ExecuteReader()

            Console.Write(vbCrLf)
            If Not myReader.HasRows Then
                Console.Write("Nessun Articolo Bloccato")
                strlog.Append("Nessun Articolo Bloccato")
            Else
                CheckBloccoElaborazione = True
                Console.Write("Articoli Con Blocco")
                strlog.AppendLine()
                strlog.AppendLine(Space(20)).Append("*****************************")
                strlog.AppendLine(Space(20)).Append("**** Articoli Con Blocco ****")
                strlog.AppendLine(Space(20)).Append("*****************************")
            End If
            Console.Write(vbCrLf)
            strlog.AppendLine()
            Application.DoEvents()
            records = 0
            While myReader.Read()
                Application.DoEvents()
                records += 1
                '
                Console.Write(myReader("TI_Articoli_Codice").ToString.Trim & _
                              " " & _
                              myReader("TI_Articoli_Descrizione").ToString.Trim & _
                              " " & _
                              myReader("TD_Stato_Articoli_Descrizione").ToString.Trim)
                Console.Write(vbCrLf)
                Console.Write("-------------------------------------------------------")
                Console.Write(vbCrLf)

                strlog.Append(myReader("TI_Articoli_Codice").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TI_Articoli_Descrizione").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TD_Stato_Articoli_Descrizione").ToString.Trim)
                strlog.AppendLine("-------------------------------------------------------")
                strlog.AppendLine()
                Application.DoEvents()
            End While
            myReader.Close()

            ' lista fornitori con blocco
            sqlstr = ""
            sqlstr &= " select " & vbCrLf
            sqlstr &= "  TI_Fornitori_Codice" & vbCrLf
            sqlstr &= " ,TD_Stato_Fornitori.TD_Stato_Fornitori_Descrizione" & vbCrLf
            sqlstr &= " ,TI_Fornitori_Ragione_Sociale" & vbCrLf
            sqlstr &= " ,TI_Fornitori_Partita_IVA" & vbCrLf

            sqlstr &= " FROM TD_Fornitori " & vbCrLf
            sqlstr &= "     inner join TD_Stato_Fornitori on " & vbCrLf
            sqlstr &= "         TD_Stato_Fornitori.TD_Stato_Fornitori_Codice = TD_Fornitori.TD_Fornitori_Stato" & vbCrLf
            sqlstr &= " where " & vbCrLf
            sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TI_Fornitori_Periodo='" & datariferimento & "'" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TD_Stato_Fornitori.TD_Stato_Fornitori_Blocco_SH=1" & vbCrLf


            myCommand.Connection = Conn
            myCommand.CommandText = sqlstr

            myReader = myCommand.ExecuteReader()

            Console.Write(vbCrLf)
            If Not myReader.HasRows Then
                Console.Write("Nessun Fornitore Bloccato")
                strlog.Append("Nessun Fornitore Bloccato")
            Else
                CheckBloccoElaborazione = True
                Console.Write("Fornitori Con Blocco")
                strlog.AppendLine(Space(20)).Append("******************************")
                strlog.AppendLine(Space(20)).Append("**** Fornitori Con Blocco ****")
                strlog.AppendLine(Space(20)).Append("******************************")
            End If
            Console.Write(vbCrLf)
            strlog.AppendLine()
            Application.DoEvents()
            records = 0
            While myReader.Read()
                Application.DoEvents()
                records += 1
                '
                Console.Write(myReader("TI_Fornitori_Codice").ToString.Trim & _
                              " " & _
                              myReader("TI_Fornitori_Ragione_Sociale").ToString.Trim & _
                              " " & _
                              myReader("TD_Stato_Fornitori_Descrizione").ToString.Trim)
                Console.Write(vbCrLf)
                Console.Write("-------------------------------------------------------")
                Console.Write(vbCrLf)
                strlog.Append(myReader("TI_Fornitori_Codice").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TI_Fornitori_Ragione_Sociale").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TD_Stato_Fornitori_Descrizione").ToString.Trim)
                strlog.AppendLine("-------------------------------------------------------")
                strlog.AppendLine()
                Application.DoEvents()
            End While
            myReader.Close()
        End Using

    End Function
    Public Shared Function CheckBloccoElaborazioneGlobale(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        CheckBloccoElaborazioneGlobale = False
        Dim sqlstr As String = ""
        Dim Conn As New SqlClient.SqlConnection
        Dim myCommand As New SqlCommand
        Dim myReader As SqlDataReader
        Conn.ConnectionString = Globale_SH.StringaDiConnessione

        Using Conn
            Conn.Open()
            Dim records As Integer = 0
            If Struttura_socio.CodificaClientela = "1" Then  '' manuale
                Console.Write("*** Codifica Manuale Clienti ***")
                Console.Write(vbCrLf)
                strlog.Append("*** Codifica Manuale Clienti ***").AppendLine()
                CheckBloccoElaborazioneGlobale = False
            Else
                ' lista clienti con blocco
                sqlstr = ""
                sqlstr &= " select " & vbCrLf
                sqlstr &= "  TD_Clienti_Stato" & vbCrLf
                sqlstr &= " ,td_stato_clienti.TD_Stato_Clienti_Descrizione" & vbCrLf
                sqlstr &= " ,TI_Clienti_Codice" & vbCrLf
                sqlstr &= " ,TI_Clienti_Codice_Pdc" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Ragione_Sociale,'') as TI_Clienti_Ragione_Sociale" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Insegna,'') as TI_Clienti_Insegna" & vbCrLf
                sqlstr &= " ,isnull(TI_Clienti_Indirizzo_Pdc,'') as TI_Clienti_Indirizzo_Pdc" & vbCrLf
                sqlstr &= " FROM TD_Clienti_20 " & vbCrLf
                sqlstr &= "     inner join td_stato_clienti on " & vbCrLf
                sqlstr &= "         td_stato_clienti.TD_Stato_Clienti_Codice = TD_Clienti_20.TD_Clienti_Stato" & vbCrLf
                sqlstr &= " where " & vbCrLf
                sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
                'sqlstr &= "     and " & vbCrLf
                'sqlstr &= "     TD_Clienti_Periodo='" & datariferimento & "'" & vbCrLf
                sqlstr &= "     and " & vbCrLf
                sqlstr &= "     td_stato_clienti.TD_Stato_Clienti_Blocco_SH=1" & vbCrLf


                myCommand.Connection = Conn
                myCommand.CommandText = sqlstr

                myReader = myCommand.ExecuteReader()

                Console.Write(vbCrLf)
                If Not myReader.HasRows Then
                    Console.Write("Nessun Cliente Bloccato")
                    strlog.Append("Nessun Cliente Bloccato")
                Else
                    CheckBloccoElaborazioneGlobale = True
                    strlog.AppendLine()
                    Console.Write("Clienti Con Blocco")
                    strlog.AppendLine(Space(20)).Append("**************************************************************")
                    strlog.AppendLine(Space(20)).Append("**** Clienti Con Blocco ESISTENTE ELABORAZIONE PRECEDENTE ****")
                    strlog.AppendLine(Space(20)).Append("**************************************************************")

                End If
                Console.Write(vbCrLf)
                strlog.AppendLine()
                Application.DoEvents()
                records = 0
                While myReader.Read()
                    Application.DoEvents()
                    records += 1
                    '
                    Console.Write("Cliente " & myReader("TI_Clienti_Codice").ToString.Trim & _
                                  " " & _
                                  myReader("TI_Clienti_Codice_Pdc").ToString.Trim)
                    Console.Write(vbCrLf)
                    Console.Write(myReader("TI_Clienti_Ragione_Sociale").ToString.Trim)
                    Console.Write(vbCrLf)
                    Console.Write(myReader("TI_Clienti_Insegna").ToString.Trim)
                    Console.Write(myReader("TD_Stato_Clienti_Descrizione").ToString.Trim)
                    Console.Write(vbCrLf)


                    strlog.Append("Cliente " & myReader("TI_Clienti_Codice").ToString.Trim).Append(" ").Append(myReader("TI_Clienti_Codice_Pdc").ToString.Trim)
                    strlog.AppendLine()
                    If myReader("TI_Clienti_Ragione_Sociale").ToString.Trim <> "" Then
                        strlog.Append(myReader("TI_Clienti_Ragione_Sociale").ToString.Trim)
                        strlog.AppendLine()
                    End If
                    If myReader("TI_Clienti_Insegna").ToString.Trim <> "" Then
                        strlog.Append(myReader("TI_Clienti_Insegna").ToString.Trim)
                        strlog.AppendLine()
                    End If
                    strlog.Append(myReader("TD_Stato_Clienti_Descrizione").ToString.Trim)
                    strlog.AppendLine()
                    strlog.AppendLine("-------------------------------------------------------")
                    'strlog.AppendLine()
                    Application.DoEvents()
                End While
                myReader.Close()
            End If
            ' lista articoli con blocco
            sqlstr = ""
            sqlstr &= " select " & vbCrLf
            sqlstr &= "  TD_Articoli_Stato" & vbCrLf
            sqlstr &= " ,TD_Stato_Articoli.TD_Stato_Articoli_Descrizione" & vbCrLf
            sqlstr &= " ,TI_Articoli_Codice" & vbCrLf
            sqlstr &= " ,TI_Articoli_Descrizione" & vbCrLf

            sqlstr &= " FROM TD_Articoli " & vbCrLf
            sqlstr &= "     inner join TD_Stato_Articoli on " & vbCrLf
            sqlstr &= "         TD_Stato_Articoli.TD_Stato_Articoli_Codice = TD_Articoli.TD_Articoli_Stato" & vbCrLf
            sqlstr &= " where " & vbCrLf
            sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
            'sqlstr &= "     and " & vbCrLf
            'sqlstr &= "     TD_articoli_Periodo='" & datariferimento & "'" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TD_Stato_Articoli.TD_Stato_articoli_Blocco_SH=1" & vbCrLf


            myCommand.Connection = Conn
            myCommand.CommandText = sqlstr

            myReader = myCommand.ExecuteReader()

            Console.Write(vbCrLf)
            If Not myReader.HasRows Then
                Console.Write("Nessun Articolo Bloccato")
                strlog.Append("Nessun Articolo Bloccato")
            Else
                CheckBloccoElaborazioneGlobale = True
                Console.Write("Articoli Con Blocco")
                strlog.AppendLine()
                strlog.AppendLine(Space(20)).Append("***************************************************************")
                strlog.AppendLine(Space(20)).Append("**** Articoli Con Blocco ESISTENTE ELABORAZIONE PRECEDENTE ****")
                strlog.AppendLine(Space(20)).Append("***************************************************************")
            End If
            Console.Write(vbCrLf)
            strlog.AppendLine()
            Application.DoEvents()
            records = 0
            While myReader.Read()
                Application.DoEvents()
                records += 1
                '
                Console.Write(myReader("TI_Articoli_Codice").ToString.Trim & _
                              " " & _
                              myReader("TI_Articoli_Descrizione").ToString.Trim & _
                              " " & _
                              myReader("TD_Stato_Articoli_Descrizione").ToString.Trim)
                Console.Write(vbCrLf)


                strlog.Append(myReader("TI_Articoli_Codice").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TI_Articoli_Descrizione").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TD_Stato_Articoli_Descrizione").ToString.Trim)

                strlog.AppendLine()
                Application.DoEvents()
            End While
            myReader.Close()

            ' lista fornitori con blocco
            sqlstr = ""
            sqlstr &= " select " & vbCrLf
            sqlstr &= "  TI_Fornitori_Codice" & vbCrLf
            sqlstr &= " ,TD_Stato_Fornitori.TD_Stato_Fornitori_Descrizione" & vbCrLf
            sqlstr &= " ,TI_Fornitori_Ragione_Sociale" & vbCrLf
            sqlstr &= " ,TI_Fornitori_Partita_IVA" & vbCrLf

            sqlstr &= " FROM TD_Fornitori " & vbCrLf
            sqlstr &= "     inner join TD_Stato_Fornitori on " & vbCrLf
            sqlstr &= "         TD_Stato_Fornitori.TD_Stato_Fornitori_Codice = TD_Fornitori.TD_Fornitori_Stato" & vbCrLf
            sqlstr &= " where " & vbCrLf
            sqlstr &= "     TC_Soci_Codice= " & mIDSocio & vbCrLf
            'sqlstr &= "     and " & vbCrLf
            'sqlstr &= "     TI_Fornitori_Periodo='" & datariferimento & "'" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     TD_Stato_Fornitori.TD_Stato_Fornitori_Blocco_SH=1" & vbCrLf


            myCommand.Connection = Conn
            myCommand.CommandText = sqlstr

            myReader = myCommand.ExecuteReader()

            Console.Write(vbCrLf)
            If Not myReader.HasRows Then
                Console.Write("Nessun Fornitore Bloccato")
                strlog.Append("Nessun Fornitore Bloccato")
            Else
                CheckBloccoElaborazioneGlobale = True
                Console.Write("Fornitori Con Blocco")
                strlog.AppendLine(Space(20)).Append("****************************************************************")
                strlog.AppendLine(Space(20)).Append("**** Fornitori Con Blocco ESISTENTE ELABORAZIONE PRECEDENTE ****")
                strlog.AppendLine(Space(20)).Append("****************************************************************")
            End If
            Console.Write(vbCrLf)
            strlog.AppendLine()
            Application.DoEvents()
            records = 0
            While myReader.Read()
                Application.DoEvents()
                records += 1
                '
                Console.Write(myReader("TI_Fornitori_Codice").ToString.Trim & _
                              " " & _
                              myReader("TI_Fornitori_Ragione_Sociale").ToString.Trim & _
                              " " & _
                              myReader("TD_Stato_Fornitori_Descrizione").ToString.Trim)
                Console.Write(vbCrLf)

                strlog.Append(myReader("TI_Fornitori_Codice").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TI_Fornitori_Ragione_Sociale").ToString.Trim)
                strlog.Append(" ")
                strlog.Append(myReader("TD_Stato_Fornitori_Descrizione").ToString.Trim)

                strlog.AppendLine()
                Application.DoEvents()
            End While
            myReader.Close()
        End Using

    End Function
    Public Shared Function GiraFornitori_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        '' il campo stato contiene un codice composto: vedi tabella stato flusso
        'On Error GoTo GiraFornitori_Errore
        Try

            Dim StatoFornitori As Integer
            Dim FornitoreTI As String
            Dim FornitoreTD As Integer
            Dim PeriodoTI As Integer
            Dim QueryTD As String
            Dim sqlCommand As New SqlCommand
            Dim sqlstr As String
            Dim StatoControllo As Integer
            '' campi per lettura da TI_Clienti
            Dim RagsocTI As String = ""
            Dim PITI As String = ""
            Dim PrefintTI As String = ""
            '' campi per normalizzazione
            Dim CodiceNew As String = ""
            Dim PINew As String = ""
            Dim NazioneNew As String = ""
            Dim PrNazioneNew As String = ""

            Dim CodiceSocio As String = mIDSocio.ToString.Trim
            Dim PeriodoRiferimento As String = datariferimento


            'sqlstr = ""
            'sqlstr = sqlstr & "select count(*) from TI_Fornitori WHERE "

            ' '' mantengo il controllo solo attivi per DWH 1.0 ne 2.0 l'informazione Fornitore NON è sugli articoli

            'If Struttura_socio.FlagFornitoriAttivi = 1 Then             '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
            '    sqlstr &= "  (RTRIM(TI_Fornitori.TI_Fornitori_Codice "
            '    sqlstr &= "  + CAST(TI_Fornitori.TI_Fornitori_Periodo AS varchar(6)) "
            '    sqlstr &= "  + CAST(TI_Fornitori.TC_Soci_Codice AS varchar(3))) "

            '    sqlstr &= "  IN (SELECT * FROM TabTempFornitori_20(" & Struttura_socio.SocioID.ToString.Trim & "," & PeriodoRiferimento & ") TabTempFornitori))"

            'Else
            '    sqlstr &= " (TI_Fornitori.TC_Soci_Codice = " & Struttura_socio.SocioID.ToString.Trim & ")  and TI_Fornitori.TI_Fornitori_Periodo=" & PeriodoRiferimento
            'End If


            '  ProgressBar100.Maximum = Globale.EseguiComandoScalar(sqlstr)

            '' inizio la fase di ricerca per ogni record cliente
            sqlstr = ""
            sqlstr &= " SELECT    distinct  "
            sqlstr &= " TI_Fornitori.TI_Fornitori_Periodo, " & vbCrLf                                                            ' field 0
            sqlstr &= " TI_Fornitori.TI_Fornitori_Codice," & vbCrLf                                                              ' field 1   
            sqlstr &= " TI_Fornitori.TI_Fornitori_Ragione_Sociale, " & vbCrLf                                                    ' field 2
            sqlstr &= " TI_Fornitori.TI_Fornitori_Partita_IVA," & vbCrLf                                                         ' field 3
            sqlstr &= " TI_Fornitori.TC_Nazioni_Prefisso_Internazionale AS TI_Nazioni_Prefisso_Internazionale, " & vbCrLf        ' field 4
            sqlstr &= " TD_Fornitori.TC_Fornitori_Codice," & vbCrLf                                                              ' field 5
            sqlstr &= " TD_Fornitori.TC_Nazioni_Codice, " & vbCrLf                                                               ' field 6
            sqlstr &= " TD_Fornitori.TC_Nazioni_Prefisso_Internazionale, " & vbCrLf                                             ' field 7
            sqlstr &= " TD_Fornitori.TI_Fornitori_Codice AS TI_Fornitori_Codice_Old, " & vbCrLf                                  ' field 8
            sqlstr &= " TD_Fornitori.TI_Fornitori_Partita_IVA AS TI_Fornitori_Partita_IVA_OLD, " & vbCrLf                        ' field 9
            sqlstr &= " TD_Fornitori.TI_Fornitori_Ragione_Sociale AS TI_Fornitori_Ragione_Sociale_old," & vbCrLf                 ' field 10
            sqlstr &= " TD_Fornitori.TC_Nazioni_Prefisso_Internazionale AS TI_Nazioni_Prefisso_Internazionale_Old, " & vbCrLf    ' field 11
            sqlstr &= " ISNULL(TD_Fornitori.TD_Fornitori_Stato, '-1') AS Stato," & vbCrLf                                        ' field 12
            sqlstr &= " TI_Fornitori.TI_Fornitori_Codice_Fiscale," & vbCrLf                                                      ' field 13
            sqlstr &= " TD_Fornitori.TI_Fornitori_Codice_Fiscale as TI_Fornitori_Codice_Fiscale_Old" & vbCrLf                    ' field 14
            sqlstr &= " FROM         TD_Fornitori " & vbCrLf
            sqlstr &= "     RIGHT OUTER JOIN    TI_Fornitori ON " & vbCrLf
            sqlstr &= "         TD_Fornitori.TC_Soci_Codice = TI_Fornitori.TC_Soci_Codice And " & vbCrLf
            sqlstr &= "         TD_Fornitori.TC_Soci_Polo = TI_Fornitori.TC_Soci_Polo And " & vbCrLf
            sqlstr &= "         TD_Fornitori.TI_Fornitori_Codice = TI_Fornitori.TI_Fornitori_Codice" & vbCrLf

            sqlstr &= " WHERE     " & vbCrLf
            If Struttura_socio.FlagFornitoriAttivi = 1 Then             '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                sqlstr &= "  (RTRIM(TI_Fornitori.TI_Fornitori_Codice " & vbCrLf
                sqlstr &= "  + CAST(TI_Fornitori.TI_Fornitori_Periodo AS varchar(6)) " & vbCrLf
                sqlstr &= "  + CAST(TI_Fornitori.TC_Soci_Codice AS varchar(3))) " & vbCrLf

                sqlstr &= "  IN (SELECT * FROM TabTempFornitori_20(" & CodiceSocio & "," & PeriodoRiferimento & ") TabTempFornitori))" & vbCrLf

            Else
                sqlstr &= " (TI_Fornitori.TC_Soci_Codice = " & CodiceSocio & ")  " & vbCrLf
            End If

            sqlstr &= " and TI_Fornitori.TI_Fornitori_Periodo=" & PeriodoRiferimento

            Dim Conn As New SqlClient.SqlConnection
            Conn.ConnectionString = Globale_SH.StringaDiConnessione

            'Dim rsCommand As New SqlClient.SqlCommand
            'Dim rs As SqlClient.SqlDataReader
            Using Conn
                Conn.Open()
                Dim mySelectQuery As String = sqlstr
                'Dim myConnection As New SqlConnection(Session.Item("DNSFULL"))
                Dim myCommand As New SqlCommand '(mySelectQuery, myConnection)
                myCommand.Connection = Conn
                myCommand.CommandText = mySelectQuery
                Dim myReader As SqlDataReader
                'myConnection.Open()
                'myCommand.CommandTimeout = SQL_TIMEOUT
                myReader = myCommand.ExecuteReader()
                ' Always call Read before accessing data.
                Dim records As Integer = 0
                '' lblRecord100.Visible = True

                Console.Write(vbCrLf)
                Console.Write("Fornitori")
                Console.Write(vbCrLf)

                Application.DoEvents()
                While myReader.Read()
                    Application.DoEvents()
                    records += 1
                    Console.Write(vbCr)
                    Console.Write(records)

                    Application.DoEvents()
                    StatoFornitori = 99        '' default errore

                    ''  verifico se lo stato è ok e se ci sono variazioni
                    If myReader("Stato") = 0 Then      '' stato era ok verifico se ci sono variazioni
                        If myReader("TI_Fornitori_Partita_IVA").Equals(myReader("TI_Fornitori_Partita_IVA_old")) = True Then   '' Partita IVA 
                            If myReader("TI_Fornitori_Ragione_Sociale").Equals(myReader("TI_Fornitori_Ragione_Sociale_Old")) = True Then   '' Ragione Sociale
                                If myReader("TI_Nazioni_Prefisso_Internazionale").Equals(myReader("TI_Nazioni_Prefisso_Internazionale_Old")) = True Then   '' Prefisso internazionale
                                    StatoFornitori = 0         '' azzero l'errore per i dati anagrafici
                                Else
                                    StatoFornitori = 3         '' modificata prefisso internazionale su flusso
                                End If
                            Else
                                StatoFornitori = 2         '' modificata ragione sociale
                            End If
                        Else
                            StatoFornitori = 1         '' modificata PI su flusso
                        End If
                    Else '' lo stato precedente NON è OK (potrebbe essere un nuovo record )
                        StatoFornitori = myReader("Stato")
                    End If
                    '''''
                    '''''
                    '''''
                    If StatoFornitori = 0 Then  '' i dati sono Ok metto solo la data = alla data TI --- DATI ESISTENTI E NON MODIFICATI
                        FornitoreTI = myReader("TI_Fornitori_Codice")
                        FornitoreTD = myReader("TC_Fornitori_Codice")
                        PeriodoTI = myReader("TI_Fornitori_Periodo")
                        QueryTD = ""
                        QueryTD = QueryTD & " update TD_Fornitori set TI_Fornitori_periodo = " & PeriodoTI.ToString.Trim & vbCrLf
                        QueryTD = QueryTD & " Where TC_Fornitori_Codice=" & FornitoreTD.ToString.Trim & vbCrLf
                        QueryTD = QueryTD & " AND " & vbCrLf
                        QueryTD = QueryTD & " TI_Fornitori_Codice='" & FornitoreTI.ToString.Trim & vbCrLf
                        QueryTD = QueryTD & "' AND " & vbCrLf
                        QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0") & vbCrLf
                        QueryTD = QueryTD & " AND " & vbCrLf
                        QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                        '
                        Globale_SH.EseguiComando(QueryTD)
                        'sqlCommand.CommandText = QueryTD
                        'sqlCommand.CommandType = System.Data.CommandType.Text
                        'sqlCommand.CommandTimeout = SQL_TIMEOUT
                        'sqlCommand.ExecuteNonQuery()
                    Else        '' fase di ricerca sulla tabella TC_Fornitori per modifiche e/o inserimenti
                        If StatoFornitori = 1 Or StatoFornitori = -1 Then  '' è stata modificata la PI oppure è un nuovo record
                            CodiceNew = ""
                            PINew = ""
                            NazioneNew = ""
                            '' Controllo Per PI se esiste
                            If myReader.IsDBNull(3) Or myReader.GetSqlString(3).ToString.Trim = "" Then    '' se la PI non è valorizzata metto lo stato = 4 
                                If StatoFornitori = 1 Then
                                    StatoControllo = 4      '' dato già noto annullata PI
                                Else
                                    StatoControllo = 6     '' nuovo dato nessuna  pi non impostata
                                End If
                            Else
                                QueryTD = ""
                                QueryTD &= " SELECT " & vbCrLf
                                QueryTD &= "    TC_Fornitori.TC_Fornitori_Codice, " & vbCrLf
                                QueryTD &= "    TC_Fornitori.TC_Fornitori_Partita_IVA, " & vbCrLf
                                QueryTD &= "    TC_Fornitori.TC_Nazioni_Codice, " & vbCrLf
                                QueryTD &= "    TC_Nazioni.TC_Nazioni_Prefisso_Internazionale" & vbCrLf
                                QueryTD &= " FROM TC_Fornitori " & vbCrLf
                                QueryTD &= "    INNER JOIN TC_Nazioni ON " & vbCrLf
                                QueryTD &= "    TC_Fornitori.TC_Nazioni_Codice = TC_Nazioni.TC_Nazioni_Codice" & vbCrLf
                                QueryTD &= " WHERE " & vbCrLf
                                QueryTD &= "    TC_Fornitori.TC_Fornitori_Partita_IVA = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "'"


                                Dim mySelectQueryTD As String = QueryTD
                                Dim myConnectionTD As New SqlConnection
                                myConnectionTD.ConnectionString = Globale_SH.StringaDiConnessione
                                Using myConnectionTD
                                    Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                                    Dim myReaderTD As SqlDataReader
                                    myConnectionTD.Open()
                                    myReaderTD = myCommandTD.ExecuteReader()
                                    StatoControllo = 0
                                    If myReaderTD.HasRows Then  'ci sono righe
                                        While myReaderTD.Read()
                                            If myReaderTD.IsDBNull(0) = True Then     '' non ci sono corrispondenze il dato dovrà essere inserito/assegnato
                                                If StatoFornitori = 1 Then
                                                    StatoControllo = 5      '' dato già noto modificata PI
                                                Else
                                                    StatoControllo = 7      '' nuovo dato nessuna corrispondenza per pi
                                                End If
                                            Else
                                                StatoControllo = -1
                                                CodiceNew = myReaderTD.GetValue(0)
                                                PINew = myReaderTD.GetValue(1)
                                                NazioneNew = myReaderTD.GetValue(2)
                                                PrNazioneNew = myReaderTD.GetValue(3)
                                            End If
                                        End While
                                    Else '' i dati non hanno corrispondenza
                                        If StatoFornitori = 1 Then
                                            StatoControllo = 5      '' dato già noto modificata PI
                                        Else
                                            StatoControllo = 7      '' nuovo dato nessuna corrispondenza per pi
                                        End If
                                    End If
                                    myReaderTD.Close()
                                End Using
                            End If
                        Else       '' sono stati modificati dei dati non significativi rispetto all'identificazione del fornitore; lascio il codice
                            StatoControllo = StatoFornitori
                        End If

                        '''''''''''''''''''''''''''''''''''''''''''''''''''''
                        '''' salvo i dati su TD                     
                        '''''''''''''''''''''''''''''''''''''''''''''''''''''
                        PeriodoTI = myReader.GetValue(0)
                        FornitoreTI = myReader.GetValue(1)
                        RagsocTI = myReader.GetValue(2)
                        PITI = myReader.GetValue(3)
                        PrefintTI = myReader.GetValue(4)
                        '' compongo lo stato 
                        If StatoControllo <= 0 Then
                            StatoControllo = 0
                        Else
                            StatoControllo = StatoControllo - 1
                        End If
                        If StatoFornitori = -1 Then '' devo andare in insert   '''
                            QueryTD = ""
                            QueryTD = QueryTD & " INSERT INTO TD_Fornitori (" & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Codice," & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo," & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Periodo, " & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Ragione_Sociale, " & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Partita_IVA, " & vbCrLf
                            QueryTD = QueryTD & " TC_Nazioni_Prefisso_Internazionale," & vbCrLf
                            QueryTD = QueryTD & " TC_Fornitori_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TC_Nazioni_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TD_Fornitori_Stato," & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Codice_Fiscale" & vbCrLf
                            QueryTD = QueryTD & " )" & vbCrLf
                            QueryTD = QueryTD & " VALUES(" & vbCrLf
                            QueryTD = QueryTD & Struttura_socio.SocioID.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & Struttura_socio.PoloID.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & "'" & FornitoreTI.Trim & "'," & vbCrLf                                        '' codice Fornitore TI
                            QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetValue(2), "'", "''")) & "'," & vbCrLf          '' Ragione Sociale TI
                            QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetValue(3), "'", "''")) & "'," & vbCrLf          '' Partita IVA TI
                            QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetValue(4), "'", "''")) & "'," & vbCrLf          '' prefisso internazione TI
                            QueryTD = QueryTD & " 0" & CodiceNew.Trim & " ," & vbCrLf
                            QueryTD = QueryTD & "'" & NazioneNew.Trim & "'," & vbCrLf
                            'QueryTD = QueryTD & "'" & Trim(Replace(PINew, "'", "''")) & "',"
                            'QueryTD = QueryTD & "'" & NazioneNew.Trim & "',"
                            'If StatoControllo = 1 Then
                            '    StatoControllo = 4 ''' non impostato per insert
                            'End If
                            QueryTD = QueryTD & " " & StatoControllo.ToString.Trim & ", " & vbCrLf
                            ' If TWH20Dettaglio.Text.ToString.ToUpper = "SI" Then
                            QueryTD = QueryTD & "'" & Trim(Replace(myReader("TI_Fornitori_Codice_Fiscale"), "'", "''")) & "'" & vbCrLf
                            'Else
                            '    QueryTD = QueryTD & "null"
                            'End If
                            QueryTD = QueryTD & " )" & vbCrLf
                        Else    '' aggiorno i dati esistenti
                            FornitoreTD = myReader.GetValue(5)
                            QueryTD = ""
                            QueryTD = QueryTD & " update TD_Fornitori set " & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Periodo = " & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Codice = " & "'" & FornitoreTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Ragione_Sociale = " & "'" & Trim(Replace(RagsocTI, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Partita_IVA = " & "'" & Trim(Replace(PITI, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & " TC_Nazioni_Prefisso_Internazionale = " & "'" & PrefintTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TC_Nazioni_Codice = " & "'" & Trim(NazioneNew) & "'," & vbCrLf
                            QueryTD = QueryTD & " TD_Fornitori_Stato = " & " " & (StatoControllo).ToString.Trim & vbCrLf
                            'If TWH20Dettaglio.Text.ToString.ToUpper = "SI" Then
                            QueryTD = QueryTD & ",TI_Fornitori_Codice_Fiscale='" & Trim(Replace(myReader("TI_Fornitori_Codice_Fiscale"), "'", "''")) & "'" & vbCrLf
                            'End If
                            QueryTD = QueryTD & " Where TC_Fornitori_Codice=" & FornitoreTD.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TI_Fornitori_Codice = '" & FornitoreTI.ToString.Trim & "'" & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                        End If
                        Globale_SH.EseguiComando(QueryTD)
                        'sqlCommand.CommandText = QueryTD
                        'sqlCommand.CommandType = System.Data.CommandType.Text
                        'sqlCommand.CommandTimeout = SQL_TIMEOUT
                        'sqlCommand.ExecuteNonQuery()
                    End If

                End While
                myReader.Close()
            End Using


            ' always call Close when done reading.

            ' myConnection.Close()
            GiraFornitori_SH = 0
            ''imposto a 10 lo stato per i clienti
            If Globale_SH.SettaStatoFlussi(2, 10, Struttura_socio.SocioID.ToString.Trim, Struttura_socio.PoloID.ToString.Trim, datariferimento.ToString.Trim) = 0 Then
                ' lblstato100.Text = "NORMALIZZAZIONE FLUSSO FORNITORI - OK"
            Else
                ' lblstato100.Text = "NORMALIZZAZIONE FLUSSO FORNITORI - ERRORE"
                'If mTipoElaborazione = 1 Then
                GiraFornitori_SH = 999
                'End If
            End If

            'lblstato100.Visible = True
            'cn.Close()
            '         Exit Function
            '  


        Catch ex As Exception
            '' se c'è un errore ritorno il codice
            GiraFornitori_SH = Err.Number
            'lblstato100.Text = Err.Description
        End Try

        'Resume uscita
    End Function
    Public Shared Function GiraCategorie(ByVal Struttura_socio As Globale_SH.Str_Socio, ByVal datariferimento As String) As Integer
        Dim sql As String
        Dim rsCommand As New SqlClient.SqlCommand 'Devart.Data.SQLite.SQLiteCommand 
        Dim cnn1 As New Data.SqlClient.SqlConnection
        'Struttura_socio.CodificaClientela = 0  "AUTOMATICA"
        'Struttura_socio.CodificaClientela = 1  "MANUALE"
        'Struttura_socio.CodificaClientela = 2   "UFFICIALE CDA"
        Dim mDataRiferimento As String = periodoRiferimento(Struttura_socio.SocioID, Struttura_socio.PoloID, datariferimento)
        Try


            Using cnn1
                cnn1.ConnectionString = StringaDiConnessione
                cnn1.Open()
                sql = ""
                'sql &= "SELECT TOP 10 " & vbCrLf
                'sql &= "	   TD_Clienti_20.[TC_Soci_Codice]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TC_Soci_Polo]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TD_Clienti_Codice]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TD_Clienti_Periodo]" & vbCrLf
                'sql &= "      ,ti_clienti.[TI_Clienti_Periodo]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TI_Clienti_Codice]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TI_Clienti_Codice_Pdc]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TI_Clienti_Categoria]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TI_Clienti_Agente]" & vbCrLf
                'sql &= "      ,ti_clienti.[TI_Clienti_Agente]" & vbCrLf
                'sql &= "      ,ti_clienti.[TI_Clienti_Categoria]" & vbCrLf
                'sql &= "      ,TD_Clienti_20.[TD_Clienti_Categoria]" & vbCrLf
                'If Struttura_socio.CodificaClientela = 0 Then
                '    sql &= "	  ,TD_Categorie_Clienti.TC_Sub_Categoria_Codice" & vbCrLf
                'End If
                sql &= "update	  TD_Clienti_20" & vbCrLf
                sql &= " set " & vbCrLf
                If Struttura_socio.CodificaClientela = 0 Then
                    sql &= " TD_Clienti_20.TD_Clienti_Categoria = TD_Categorie_Clienti.TC_Sub_Categoria_Codice" & vbCrLf
                    sql &= " ,TD_Clienti_20.TI_Clienti_Categoria = ti_clienti.TI_Clienti_Categoria," & vbCrLf
                ElseIf Struttura_socio.CodificaClientela = 2 Then
                    sql &= " TD_Clienti_20.TD_Clienti_Categoria = TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice" & vbCrLf
                    sql &= " ,TD_Clienti_20.TI_Clienti_Categoria = ti_clienti.TI_Clienti_Categoria," & vbCrLf
                End If
                sql &= " TD_Clienti_20.TI_Clienti_Agente = ti_clienti.TI_Clienti_Agente" & vbCrLf
                If Struttura_socio.Flag_WH_20 = 1 Then
                    sql &= "FROM TD_Clienti_20 " & vbCrLf
                Else
                    sql &= "FROM TD_Clienti TD_Clienti_20 " & vbCrLf
                End If
                sql &= "	   Inner join ti_clienti on" & vbCrLf
                sql &= "           ti_clienti.TC_Soci_Codice = TD_Clienti_20.TC_Soci_Codice" & vbCrLf
                sql &= "		   and" & vbCrLf
                sql &= "           ti_clienti.TI_Clienti_Codice = TD_Clienti_20.TI_Clienti_Codice" & vbCrLf
                If Struttura_socio.Flag_WH_20 = 1 Then
                    sql &= "		   and" & vbCrLf
                    sql &= "           ti_clienti.TI_Clienti_Codice_pdc = TD_Clienti_20.TI_Clienti_Codice_pdc" & vbCrLf
                End If
                If Struttura_socio.CodificaClientela = 0 Then
                    sql &= "	    Inner join TD_Categorie_Clienti on" & vbCrLf
                    sql &= "           TD_Categorie_Clienti.TC_Soci_Codice = ti_clienti.TC_Soci_Codice" & vbCrLf
                    sql &= "		   and" & vbCrLf
                    sql &= "           TD_Categorie_Clienti.TI_Clienti_Categoria = ti_clienti.TI_Clienti_Categoria" & vbCrLf
                ElseIf Struttura_socio.CodificaClientela = 2 Then
                    'sql &= "	    Inner join TC_Sub_Categoria_Clienti on" & vbCrLf
                    'sql &= "            rtrim(ltrim(ti_clienti.TI_Clienti_Categoria)) = rtrim(ltrim(CAST(TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice as varchar(12))))" & vbCrLf

                    '' ottobre 2021 - gestita la casistica di codici socio <10 ma scritti come 0x.

                    sql &= "	    Inner join TC_Sub_Categoria_Clienti on" & vbCrLf
                    sql &= "	        case when ISNUMERIC(ti_clienti.TI_Clienti_Categoria) = 1" & vbCrLf
                    sql &= "	        then  rtrim(ltrim(cast(cast(ti_clienti.TI_Clienti_Categoria as integer) as varchar(12)))) " & vbCrLf
                    sql &= "	        else rtrim(ltrim(ti_clienti.TI_Clienti_Categoria )) end " & vbCrLf
                    sql &= "	        = rtrim(ltrim(CAST(TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice as varchar(12))))" & vbCrLf


                End If
                sql &= " where" & vbCrLf
                sql &= "    TD_Clienti_20.TC_Soci_Codice = " & Struttura_socio.SocioID & vbCrLf
                sql &= "	and " & vbCrLf
                sql &= "	ti_clienti.TI_Clienti_Periodo = " & mDataRiferimento & vbCrLf
                sql &= "	and " & vbCrLf
                sql &= "	(" & vbCrLf
                sql &= "		TD_Clienti_20.TI_Clienti_Categoria <> ti_clienti.TI_Clienti_Categoria" & vbCrLf
                sql &= "		or" & vbCrLf
                sql &= "		TD_Clienti_20.TI_Clienti_Agente <> ti_clienti.TI_Clienti_Agente" & vbCrLf
                sql &= "	)" & vbCrLf


                rsCommand.CommandText = sql
                rsCommand.Connection = cnn1
                GiraCategorie = rsCommand.ExecuteNonQuery()

            End Using
        Catch ex As Exception
            GiraCategorie = -1
        End Try
    End Function
    Public Shared Function AggiornaStoricoClienti(ByVal dbSocio As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Boolean
        AggiornaStoricoClienti = True
        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql STAGING
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommand.Connection = mySqlConn

        Dim Mysqlstr As String = ""

        Mysqlstr &= " insert into cda_bi." & dbSocio.Trim & "_clienti_storico " & vbCrLf
        Mysqlstr &= "   select " & vbCrLf
        Mysqlstr &= "	  id_cliente," & vbCrLf
        Mysqlstr &= "	  tipo_anagrafica_cliente ," & vbCrLf
        Mysqlstr &= "	  id_agente," & vbCrLf
        Mysqlstr &= "	  id_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "	  tipo_anagrafica_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "	  id_stato_cliente," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_1," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_1," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_2," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_2," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_3," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_3 ," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_8 ," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_8," & vbCrLf
        Mysqlstr &= "	  insegna ," & vbCrLf
        Mysqlstr &= "	  ragione_sociale," & vbCrLf
        Mysqlstr &= "	  indirizzo," & vbCrLf
        Mysqlstr &= "	  cap," & vbCrLf
        Mysqlstr &= "	  citta," & vbCrLf
        Mysqlstr &= "	  provincia," & vbCrLf
        Mysqlstr &= "	  giorni_consegna," & vbCrLf
        Mysqlstr &= "	  tipo_persona," & vbCrLf
        Mysqlstr &= "	  giorni_chiusura," & vbCrLf
        Mysqlstr &= "	  giorni_visita," & vbCrLf
        Mysqlstr &= "	  telefono," & vbCrLf
        Mysqlstr &= "	  fax," & vbCrLf
        Mysqlstr &= "	  piva," & vbCrLf
        Mysqlstr &= "	  email," & vbCrLf
        Mysqlstr &= "	  codice_fiscale," & vbCrLf
        Mysqlstr &= "	  banca," & vbCrLf
        Mysqlstr &= "	  iban," & vbCrLf
        Mysqlstr &= "	  telefono_cellulare," & vbCrLf
        Mysqlstr &= "	  url_sito_web," & vbCrLf
        Mysqlstr &= "	  pagina_facebook," & vbCrLf
        Mysqlstr &= "	  id_magazzino," & vbCrLf
        Mysqlstr &= "	  indirizzo_skype," & vbCrLf
        Mysqlstr &= "	  username_twitter," & vbCrLf
        Mysqlstr &= "	  id_giro_consegna," & vbCrLf
        Mysqlstr &= "	  id_cliente_cond_commerciali ," & vbCrLf
        Mysqlstr &= "	  tipo_anagrafica_cliente_cond_commerciali ," & vbCrLf
        Mysqlstr &= "	  flag_esente_iva," & vbCrLf
        Mysqlstr &= "	  flag_attivare_canvass," & vbCrLf
        Mysqlstr &= "	  flag_attivare_condiz_commerc" & vbCrLf
        Mysqlstr &= "   from " & dbSocio.Trim & "_staging.cliente t2" & vbCrLf
        Mysqlstr &= "    on duplicate key update " & vbCrLf
        Mysqlstr &= "	  id_agente = t2.id_agente," & vbCrLf
        Mysqlstr &= "	  id_cliente_fatturazione = t2.id_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "	  tipo_anagrafica_cliente_fatturazione=t2.tipo_anagrafica_cliente_fatturazione," & vbCrLf
        Mysqlstr &= "	  id_stato_cliente=t2.id_stato_cliente," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_1=t2.id_categoria_cliente_1," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_1=t2.id_tipo_categoria_cliente_1," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_2 = t2.id_categoria_cliente_2," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_2=t2.id_tipo_categoria_cliente_2," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_3=t2.id_categoria_cliente_3," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_3 = t2.id_tipo_categoria_cliente_3 ," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_4=t2.id_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_4=t2.id_tipo_categoria_cliente_4," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_5=t2.id_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_5=t2.id_tipo_categoria_cliente_5," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_6=t2.id_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_6=t2.id_tipo_categoria_cliente_6," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_7=t2.id_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_7=t2.id_tipo_categoria_cliente_7," & vbCrLf
        Mysqlstr &= "	  id_categoria_cliente_8 =t2.id_categoria_cliente_8," & vbCrLf
        Mysqlstr &= "	  id_tipo_categoria_cliente_8=t2.id_tipo_categoria_cliente_8," & vbCrLf
        Mysqlstr &= "	  insegna =t2.insegna," & vbCrLf
        Mysqlstr &= "	  ragione_sociale=t2.ragione_sociale," & vbCrLf
        Mysqlstr &= "	  indirizzo=t2.indirizzo," & vbCrLf
        Mysqlstr &= "	  cap=t2.cap," & vbCrLf
        Mysqlstr &= "	  citta=t2.citta," & vbCrLf
        Mysqlstr &= "	  provincia=t2.provincia," & vbCrLf
        Mysqlstr &= "	  giorni_consegna=t2.giorni_consegna," & vbCrLf
        Mysqlstr &= "	  tipo_persona=t2.tipo_persona," & vbCrLf
        Mysqlstr &= "	  giorni_chiusura=t2.giorni_chiusura," & vbCrLf
        Mysqlstr &= "	  giorni_visita=t2.giorni_visita," & vbCrLf
        Mysqlstr &= "	  telefono=t2.telefono," & vbCrLf
        Mysqlstr &= "	  fax=t2.fax," & vbCrLf
        Mysqlstr &= "	  piva=t2.piva," & vbCrLf
        Mysqlstr &= "	  email=t2.email," & vbCrLf
        Mysqlstr &= "	  codice_fiscale=t2.codice_fiscale," & vbCrLf
        Mysqlstr &= "	  banca=t2.banca," & vbCrLf
        Mysqlstr &= "	  iban=t2.iban," & vbCrLf
        Mysqlstr &= "	  telefono_cellulare=t2.telefono_cellulare," & vbCrLf
        Mysqlstr &= "	  url_sito_web=t2.url_sito_web," & vbCrLf
        Mysqlstr &= "	  pagina_facebook=t2.pagina_facebook," & vbCrLf
        Mysqlstr &= "	  id_magazzino=t2.id_magazzino," & vbCrLf
        Mysqlstr &= "	  indirizzo_skype=t2.indirizzo_skype," & vbCrLf
        Mysqlstr &= "	  username_twitter=t2.username_twitter," & vbCrLf
        Mysqlstr &= "	  id_giro_consegna=t2.id_giro_consegna," & vbCrLf
        Mysqlstr &= "	  id_cliente_cond_commerciali=t2.id_cliente_cond_commerciali ," & vbCrLf
        Mysqlstr &= "	  tipo_anagrafica_cliente_cond_commerciali=t2.tipo_anagrafica_cliente_cond_commerciali ," & vbCrLf
        Mysqlstr &= "	  flag_esente_iva=t2.flag_esente_iva," & vbCrLf
        Mysqlstr &= "	  flag_attivare_canvass=t2.flag_attivare_canvass," & vbCrLf
        Mysqlstr &= "	  flag_attivare_condiz_commerc=t2.flag_attivare_condiz_commerc 	" & vbCrLf

        Try

            Using mySqlConn
                mySqlConn.Open()
                MysqlCommand.CommandText = Mysqlstr
                MysqlCommand.ExecuteNonQuery()
            End Using
            Mysqlstr = "update tc_soci set TC_Soci_SH_Last_Clienti_Storico='" & Format(Now, "yyyy-MM-dd HH:mm:ss tt") & "' where tc_soci_codice = " & Struttura_socio.SocioID & " and TC_Soci_Polo= " & Struttura_socio.PoloID
            Globale_SH.EseguiComando(Mysqlstr)
        Catch ex As Exception
            AggiornaStoricoClienti = False
        End Try
    End Function



    Public Shared Function AggiornaStoricoArticoli(ByVal dbSocio As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Boolean
        AggiornaStoricoArticoli = True
        Dim records As Integer = 0
        Dim recordsErrati As Integer = 0
        'mysql STAGING
        Dim mySqlConn As New MySql.Data.MySqlClient.MySqlConnection
        Dim MysqlCommand As New MySql.Data.MySqlClient.MySqlCommand
        mySqlConn.ConnectionString = StringaDiConnessioneMySql.Replace("myDataBaseName", dbSocio.Trim & "_staging")
        MysqlCommand.Connection = mySqlConn

        Dim Mysqlstr As String = ""

        Mysqlstr &= " insert into cda_bi." & dbSocio.Trim & "_articolo_storico " & vbCrLf
        Mysqlstr &= "   select distinct" & vbCrLf

        Mysqlstr &= "	  t2.id_articolo," & vbCrLf
        Mysqlstr &= "	  nome ," & vbCrLf
        Mysqlstr &= "	  descrizione," & vbCrLf
        Mysqlstr &= "	  id_unita_misura_1," & vbCrLf
        Mysqlstr &= "	  id_unita_misura_2," & vbCrLf
        Mysqlstr &= "	  coefficiente_conversione," & vbCrLf
        Mysqlstr &= "	  flag_um2_vendibile," & vbCrLf
        Mysqlstr &= "	  capacita," & vbCrLf
        Mysqlstr &= "	  id_um_riferimento_capacita," & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_1,  " & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_2,  " & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_3,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_1,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_2,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_3  " & vbCrLf

        Mysqlstr &= "   from " & dbSocio.Trim & "_staging.articolo t2" & vbCrLf

        '' sett 2022 - gestisco i soli articoli consegnati
        Mysqlstr &= "       left Join  " & dbSocio.Trim & "_staging.consegna_dettaglio c1 on " & vbCrLf
        Mysqlstr &= "       c1.id_articolo = t2.id_articolo" & vbCrLf
        '' nov 2023 - gestisco anche gli articoli caricati in acquisto
        Mysqlstr &= "       left Join  " & dbSocio.Trim & "_staging.bolla_carico_dettaglio c2 on " & vbCrLf
        Mysqlstr &= "       c2.id_articolo = t2.id_articolo" & vbCrLf
        Mysqlstr &= "   where c1.id_articolo is not null or c2.id_articolo is not null" & vbCrLf


        Mysqlstr &= "    on duplicate key update " & vbCrLf
        Mysqlstr &= "	  id_articolo = t2.id_articolo," & vbCrLf
        Mysqlstr &= "	  nome = t2.nome," & vbCrLf
        Mysqlstr &= "	  descrizione=t2.descrizione," & vbCrLf
        Mysqlstr &= "	  id_unita_misura_1=t2.id_unita_misura_1," & vbCrLf
        Mysqlstr &= "	  id_unita_misura_2=t2.id_unita_misura_2," & vbCrLf
        Mysqlstr &= "	  coefficiente_conversione = t2.coefficiente_conversione," & vbCrLf
        Mysqlstr &= "	  flag_um2_vendibile = t2.flag_um2_vendibile," & vbCrLf
        Mysqlstr &= "	  capacita=t2.capacita," & vbCrLf
        Mysqlstr &= "	  id_um_riferimento_capacita= t2.id_um_riferimento_capacita," & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_1 = t2.id_tipo_categoria_articolo_1,  " & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_2 = t2.id_tipo_categoria_articolo_2,  " & vbCrLf
        Mysqlstr &= "     id_tipo_categoria_articolo_3 = t2.id_tipo_categoria_articolo_3,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_1 = t2.id_categoria_articolo_1,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_2 = t2.id_categoria_articolo_2,  " & vbCrLf
        Mysqlstr &= "     id_categoria_articolo_3 = t2.id_categoria_articolo_3  " & vbCrLf

        Try

            Using mySqlConn
                mySqlConn.Open()

                MysqlCommand.CommandText = Mysqlstr
                MysqlCommand.CommandTimeout = 0
                MysqlCommand.ExecuteNonQuery()
            End Using
            Mysqlstr = "update tc_soci set TC_Soci_SH_Last_Articoli_Storico='" & Format(Now, "yyyy-MM-dd hh:mm:ss") & "' where tc_soci_codice = " & Struttura_socio.SocioID & " and TC_Soci_Polo= " & Struttura_socio.PoloID
            Globale_SH.EseguiComando(Mysqlstr)
        Catch ex As Exception
            AggiornaStoricoArticoli = False
        End Try
    End Function
    Public Shared Function GiraClienti_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        ' 
        ' Versione DWH 2.0 solo SmartHoreca
        '

        '' il campo stato contiene un codice composto:
        '' stato  =  0 : ok sia anagrafe che categoria
        '' stato  < 10 : errore anagrafe :categoria OK
        '' stato  >= 1000 : errore categoria (data dalle migliaia ) da verificare errore anagrafe
        ''           1000 --> codifica Automatica
        ''           2000 --> codifica ufficiale CDA
        ''           3000 --> codifica Manuale

        '' gennaio 2021 - modificato algoritmo di elaborazione

        '' per tutte le anagrafiche 
        ''                   - nuove oppure esistenti con modifiche sui dati anagrafici (cap/località/provincia)
        ''                                  - eseguo controllo e normalizzazione dati


        '' per i clienti esistenti controllo categoria se
        ''                  - codifica automatica o ufficiale 
        ''                      - se codifica originale è variata rieseguo controllo
        ''                                  - vedi elaborazione clienti nuovi
        ''                      - se codifica originale NON è variata controllo se codice interno è valido ma non 0 (zero) (per tutti cda/automatico/manuale)
        ''                                  - se è valido è stata una forzatura e siamo a posto - continua elaborazione
        ''                                  - se NON è valido ritorno stato di errore e fermo il record

        '' per i clienti nuovi controllo categoria se
        ''                  - codifica automatica o ufficiale 
        ''                      - eseguo controllo validità
        ''                                  - se errata associazione ritorno stato di errore e fermo il record
        ''                  - codifica manuale 
        ''                                  - fermo il record

        'On Error GoTo GiraClienti_Errore
        Dim mDataPeriodo As String = ""
        Dim mDataRiferimento As String = ""
        Dim ErroreCategoria As Boolean = False
        Dim ErroreCategoriaNull As Boolean = False
        Dim EseguiNormalizzazione As Boolean = False
        Try
            Dim NewStatoCliente As Integer = 0
            Dim records As Integer = 0
            Dim CodiceSocio As String = mIDSocio.ToString.Trim
            Dim StatoDatiAnagrafici As Integer
            Dim StatoCategoria As Integer
            Dim ClienteTI As String
            Dim ClientePdcTI As String
            Dim ClienteTD As Integer
            Dim PeriodoTI As Integer
            Dim QueryTD As String
            Dim campolike As String
            Dim sqlstr As String
            Dim StatoControllo As Integer
            Dim FattoreStato As Integer     '' definisco la fascia di errore per calcolare lo stato anagrafico
            '' campi per lettura da TI_Clienti
            Dim CapTI As String
            Dim LocalitaTI As String
            Dim ProvinciaTI As String
            Dim CategoriaTI As String
            Dim AgenteTI As String
            '' campi per lettura sistuazione precedente
            Dim CapTD As String
            Dim LocalitaTD As String
            Dim ProvinciaTD As String
            Dim CategoriaTD As String

            '' campi per normalizzazione
            Dim CapNew As String = ""
            Dim LocalitaNew As String = ""
            Dim ProvinciaNew As String = ""
            Dim CategoriaNew As String = ""

            Dim new_Clienti_Ragione_Sociale As String = ""
            Dim new_TI_Clienti_ISO As String = ""
            Dim new_TI_Clienti_P_Iva As String = ""
            Dim new_TI_Clienti_C_Fiscale As String = ""
            Dim new_TI_Clienti_Codice_Pdc As String = ""
            Dim new_TI_Clienti_Insegna As String = ""
            Dim new_TI_Clienti_Indirizzo_Pdc As String = ""
            Dim new_TI_Clienti_Telefono_Pdc As String = ""
            Dim new_TI_Clienti_Fax_Pdc As String = ""
            Dim new_TI_Clienti_EMail_Pdc As String = ""


            sqlstr = ""
            Dim Conn As New SqlClient.SqlConnection
            Conn.ConnectionString = StringaDiConnessione

            Dim rsCommand As New SqlClient.SqlCommand
            Dim rs As SqlClient.SqlDataReader
            Using Conn
                Application.DoEvents()
                Conn.Open()
                ' CERCO I PRIMO CODICE INTERNO CLIENTE PER IL SOCIO 
                ''cerco la data di riferimento sul flusso clienti/socio/periodo
                sqlstr = ""
                sqlstr &= " SELECT   ISNULL(MAX(TD_Clienti_Codice), 0) AS MaxClienti"
                sqlstr &= " FROM TD_Clienti_20 "
                sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio & ") "
                Dim UltimoNumeroCliente As Integer
                Dim UltimoNumeroClientePdc As Integer
                Try
                    rsCommand.CommandText = sqlstr
                    rsCommand.Connection = Conn
                    rsCommand.CommandTimeout = 600
                    rs = rsCommand.ExecuteReader()
                    While rs.Read()
                        UltimoNumeroCliente = rs.GetValue(0)
                    End While
                    rs.Close()
                Catch ex As Exception

                End Try
                UltimoNumeroClientePdc = UltimoNumeroCliente
                '' solo per flussi
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                    mDataRiferimento = periodoRiferimento(Struttura_socio.SocioID, Struttura_socio.PoloID, datariferimento)
                    mDataPeriodo = datariferimento
                Else
                    mDataRiferimento = datariferimento
                    mDataPeriodo = datariferimento
                End If

                '' inizio la fase di ricerca per ogni record cliente
                sqlstr = ""
                sqlstr &= " SELECT   " 'top 10  "
                sqlstr &= " TI_Clienti.TI_Clienti_Periodo, " & vbCrLf                                       ' field 0
                sqlstr &= " TI_Clienti.TI_Clienti_Codice, " & vbCrLf                                        ' field 1
                sqlstr &= " TI_Clienti.TI_Clienti_Cap, " & vbCrLf                                           ' field 2
                sqlstr &= " TI_Clienti.TI_Clienti_Localita, " & vbCrLf                                      ' field 3
                sqlstr &= " TI_Clienti.TI_Clienti_Provincia," & vbCrLf                                      ' field 4
                sqlstr &= " TI_Clienti.TI_Clienti_Categoria, " & vbCrLf                                     ' field 5
                sqlstr &= " TI_Clienti.TI_Clienti_Agente, " & vbCrLf                                        ' field 6
                sqlstr &= " TD_Clienti.TD_Clienti_Codice, " & vbCrLf                                        ' field 7
                sqlstr &= " TD_Clienti.TD_Clienti_Periodo," & vbCrLf                                        ' field 8
                sqlstr &= " TD_Clienti.TI_Clienti_Codice AS TI_Clienti_Codice_Old, " & vbCrLf               ' field 9
                sqlstr &= " TD_Clienti.TI_Clienti_Cap AS TI_Clienti_Cap_Old, " & vbCrLf                     ' field 10
                sqlstr &= " TD_Clienti.TI_Clienti_Localita AS TI_Clienti_Localita_Old, " & vbCrLf           ' field 11
                sqlstr &= " TD_Clienti.TI_Clienti_Provincia AS TI_Clienti_Provincia_Old, " & vbCrLf         ' field 12
                sqlstr &= " TD_Clienti.TI_Clienti_Categoria AS TI_Clienti_Categoria_Old, " & vbCrLf         ' field 13
                sqlstr &= " TD_Clienti.TI_Clienti_Agente AS TI_Clienti_Agente_Old, " & vbCrLf               ' field 14
                sqlstr &= " ISNULL(TD_Clienti.TD_Clienti_Cap,'') as TD_Clienti_Cap, " & vbCrLf              ' field 15
                sqlstr &= " ISNULL(TD_Clienti.TD_Clienti_Localita,'') as TD_Clienti_Localita, " & vbCrLf    ' field 16
                sqlstr &= " ISNULL(TD_Clienti.TD_Clienti_Provincia,'') as TD_Clienti_Provincia, " & vbCrLf  ' field 17
                sqlstr &= " TD_Clienti.TD_Clienti_Categoria, " & vbCrLf                                     ' field 18
                sqlstr &= " ISNULL(TD_Clienti.TD_Clienti_Stato, - 1)  AS TD_Clienti_Stato," & vbCrLf        ' field 19

                ''nuovi campi DWH 2.0
                sqlstr &= " TI_Clienti.TI_Clienti_Ragione_Sociale, " & vbCrLf                                       ' field 20
                sqlstr &= " TI_Clienti.TI_Clienti_ISO, " & vbCrLf                                                   ' field 21
                sqlstr &= " TI_Clienti.TI_Clienti_P_Iva, " & vbCrLf                                                 ' field 22
                sqlstr &= " TI_Clienti.TI_Clienti_C_Fiscale, " & vbCrLf                                             ' field 23
                sqlstr &= " TI_Clienti.TI_Clienti_Codice_Pdc, " & vbCrLf                                            ' field 24
                sqlstr &= " TI_Clienti.TI_Clienti_Insegna, " & vbCrLf                                               ' field 25
                sqlstr &= " TI_Clienti.TI_Clienti_Indirizzo_Pdc, " & vbCrLf                                         ' field 26
                sqlstr &= " TI_Clienti.TI_Clienti_Telefono_Pdc, " & vbCrLf                                          ' field 27
                sqlstr &= " TI_Clienti.TI_Clienti_Fax_Pdc, " & vbCrLf                                               ' field 28
                sqlstr &= " TI_Clienti.TI_Clienti_EMail_Pdc, " & vbCrLf                                             ' field 29

                sqlstr &= " TD_Clienti.TI_Clienti_Ragione_Sociale AS TI_Clienti_Ragione_Sociale_Old, " & vbCrLf     ' field 30
                sqlstr &= " TD_Clienti.TI_Clienti_ISO AS TI_Clienti_ISO_Old, " & vbCrLf                             ' field 31
                sqlstr &= " TD_Clienti.TI_Clienti_P_Iva AS TI_Clienti_P_Iva_Old, " & vbCrLf                         ' field 32
                sqlstr &= " TD_Clienti.TI_Clienti_C_Fiscale AS TI_Clienti_C_Fiscale_Old, " & vbCrLf                 ' field 33
                sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc AS TI_Clienti_Codice_Pdc_Old, " & vbCrLf               ' field 34
                sqlstr &= " TD_Clienti.TI_Clienti_Insegna AS TI_Clienti_Insegna_Old, " & vbCrLf                     ' field 35
                sqlstr &= " TD_Clienti.TI_Clienti_Indirizzo_Pdc AS TI_Clienti_Indirizzo_Pdc_Old, " & vbCrLf         ' field 36
                sqlstr &= " TD_Clienti.TI_Clienti_Telefono_Pdc AS TI_Clienti_Telefono_Pdc_Old, " & vbCrLf           ' field 37
                sqlstr &= " TD_Clienti.TI_Clienti_Fax_Pdc AS TI_Clienti_Fax_Pdc_Old, " & vbCrLf                     ' field 38
                sqlstr &= " TD_Clienti.TI_Clienti_EMail_Pdc AS TI_Clienti_EMail_Pdc_Old " & vbCrLf                  ' field 39

                sqlstr &= ",TD_Clienti.TD_Clienti_Ragione_Sociale" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_ISO" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_P_IVA" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_C_Fiscale" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Insegna" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Indirizzo_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Telefono_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Fax_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_EMail_Pdc" & vbCrLf

                sqlstr &= " FROM  TI_Clienti LEFT OUTER JOIN TD_Clienti_20 TD_Clienti ON " & vbCrLf

                sqlstr &= " TI_Clienti.TC_Soci_Codice = TD_Clienti.TC_Soci_Codice " & vbCrLf
                sqlstr &= " AND " & vbCrLf
                sqlstr &= " TI_Clienti.TC_Soci_Polo = TD_Clienti.TC_Soci_Polo " & vbCrLf
                sqlstr &= " And " & vbCrLf
                sqlstr &= " TI_Clienti.TI_Clienti_Codice = TD_Clienti.TI_Clienti_Codice" & vbCrLf
                sqlstr &= " And " & vbCrLf
                sqlstr &= " TI_Clienti.TI_Clienti_Codice_Pdc = TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

                '' novembre 2018 - faccio il controllo solo se sto elaborando i flussi in automatico, se sono sulla ricezione da Mysql il controllo 
                '' è già stato fatto nella funzione CaricaClienti_SH
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                    If Struttura_socio.FlagClientiAttivi = 1 Then             '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                        '' marzo 2021 - per socio Nigro estraggo solo i clienti con acquisti su articoli di categoria "BEVERAGE"
                        If Struttura_socio.SocioID.ToString.Trim = "127" Then
                            sqlstr &= " Inner join  ((SELECT * FROM Temp_TI_Vendite_Nigro (" & Struttura_socio.SocioID.ToString.Trim & " , " & mDataPeriodo.ToString.Trim & "))) vendite on " & vbCrLf
                            sqlstr &= " Vendite.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice " & vbCrLf
                            sqlstr &= " and " & vbCrLf
                            sqlstr &= " Vendite.TI_Vendite_Pdc = TI_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
                        Else
                            sqlstr &= " Inner join  ((SELECT * FROM Temp_TI_Vendite_20 (" & Struttura_socio.SocioID.ToString.Trim & " , " & mDataPeriodo.ToString.Trim & "))) vendite on " & vbCrLf
                            sqlstr &= " Vendite.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice " & vbCrLf
                            sqlstr &= " and " & vbCrLf
                            sqlstr &= " Vendite.TI_Vendite_Pdc = TI_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
                        End If
                    End If
                End If
                sqlstr &= " WHERE     (TI_Clienti.TC_Soci_Codice = " & Struttura_socio.SocioID & ")  and TI_Clienti.TI_Clienti_Periodo=" & mDataRiferimento.ToString & vbCrLf


                Dim mySelectQuery As String = sqlstr
                Dim myCommand As New SqlCommand(mySelectQuery) ', myConnection)
                Dim myReader As SqlDataReader
                myCommand.Connection = Conn
                myCommand.CommandTimeout = 600
                myReader = myCommand.ExecuteReader()
                Dim StatOriginale As Integer
                Console.Write(vbCrLf)
                Console.Write("Clienti")
                Console.Write(vbCrLf)
                While myReader.Read()
                    ErroreCategoria = False
                    Application.DoEvents()
                    records += 1
                    Console.Write(vbCr)
                    Console.Write(records)
                    Application.DoEvents()
                    ' per i dati NUOVI su td forzo il contenuto come fossero corretti (potrebbero essere solo i vecchi clienti)
                    new_Clienti_Ragione_Sociale = myReader("TI_Clienti_Ragione_Sociale").ToString.Trim
                    new_TI_Clienti_ISO = myReader("TI_Clienti_ISO").ToString.Trim
                    new_TI_Clienti_P_Iva = myReader("TI_Clienti_P_Iva").ToString.Trim
                    new_TI_Clienti_C_Fiscale = myReader("TI_Clienti_C_Fiscale").ToString.Trim
                    new_TI_Clienti_Codice_Pdc = myReader("TI_Clienti_Codice_Pdc").ToString.Trim
                    new_TI_Clienti_Insegna = myReader("TI_Clienti_Insegna").ToString.Trim
                    new_TI_Clienti_Indirizzo_Pdc = myReader("TI_Clienti_Indirizzo_Pdc").ToString.Trim
                    new_TI_Clienti_Telefono_Pdc = myReader("TI_Clienti_Telefono_Pdc").ToString.Trim
                    new_TI_Clienti_Fax_Pdc = myReader("TI_Clienti_Fax_Pdc").ToString.Trim
                    new_TI_Clienti_EMail_Pdc = myReader("TI_Clienti_EMail_Pdc").ToString.Trim

                    Application.DoEvents()


                    FattoreStato = 0
                    StatoDatiAnagrafici = 99              '' default errore
                    StatoCategoria = 99                   '' default errore
                    StatOriginale = myReader("TD_Clienti_Stato")

                    '''' Gennaio 2021 - Controllo categoria
                    If myReader("TD_Clienti_Stato") = -1 Then
                        '' nuovo cliente
                        CategoriaNew = 0
                        Select Case Struttura_socio.CodificaClientela
                            Case "0"        ' auto
                                CategoriaNew = CheckCategoriaAutomatica(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio.SocioID)
                                If CategoriaNew = 0 Then
                                    ErroreCategoria = True
                                End If
                            Case "2"        '2 =ufficiale
                                CategoriaNew = CheckCategoriaCDA(myReader("TI_Clienti_Categoria").ToString.Trim)
                                If CategoriaNew = 0 Then
                                    ErroreCategoria = True
                                End If
                            Case "1"        ' manuale
                                ErroreCategoria = True
                                CategoriaNew = 0
                        End Select
                    Else
                        '' dati esistenti
                        CategoriaNew = myReader("TD_Clienti_Categoria")
                        FattoreStato = 0
                        '' verifica variazione dati da parte del socio
                        If myReader("TI_Clienti_Categoria").ToString.Trim.Equals(myReader("TI_Clienti_Categoria_old").ToString.Trim) Then
                            '' dati non sono variati
                            If myReader("Td_Clienti_Categoria") = 0 Then
                                '' forzo l'errore per dati indefiniti (ND)
                                ErroreCategoria = True
                            Else
                                ErroreCategoria = False
                                '' auto / ufficiale / manuale
                                '' controllo che il codice già impostato sia valido 
                                '' uso la codifica ufficiale perchè sul campo td c'è sempre il codice interno CDA
                                CategoriaNew = CheckCategoriaCDA(myReader("TD_Clienti_Categoria").ToString.Trim)
                                If CategoriaNew = 0 Then
                                    '' lascio comunque il valore impostato per consentire controllo
                                    CategoriaNew = myReader("TD_Clienti_Categoria")
                                    ErroreCategoria = True
                                End If

                            End If

                        Else
                            ' dati sono variati all'origine
                            CategoriaNew = 0
                            Select Case Struttura_socio.CodificaClientela
                                Case "0"        ' auto
                                    CategoriaNew = CheckCategoriaAutomatica(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio.SocioID)
                                    If CategoriaNew = 0 Then
                                        ErroreCategoria = True
                                    End If
                                Case "2"        '2 =ufficiale
                                    CategoriaNew = CheckCategoriaCDA(myReader("TI_Clienti_Categoria").ToString.Trim)
                                    If CategoriaNew = 0 Then
                                        ErroreCategoria = True
                                    End If
                                Case "1"        ' manuale
                                    ErroreCategoria = True
                                    CategoriaNew = 0
                            End Select
                        End If
                    End If
                    '' imposto fattore in base a errore o meno
                    If ErroreCategoria Then
                        Select Case Struttura_socio.CodificaClientela
                            Case "0"        ' auto
                                FattoreStato = 1000
                            Case "2"        '2 =ufficiale
                                FattoreStato = 2000
                            Case "1"        ' manuale
                                FattoreStato = 3000
                        End Select
                    Else
                        FattoreStato = 0
                    End If
                    '''' Gennaio 2021 - Controllo dati anagrafici
                    If myReader("TD_Clienti_Stato") = -1 Then
                        '' nuovo cliente
                        EseguiNormalizzazione = True
                    Else
                        '' verifico se sono cambiati i dati anagrafici di indirizzo
                        If Not (myReader("TI_Clienti_Cap").ToString.Trim.Equals(myReader("TI_Clienti_Cap_old").ToString.Trim) And _
                           myReader("TI_Clienti_Localita").ToString.Trim.Equals(myReader("TI_Clienti_Localita_old").ToString.Trim) And _
                           myReader("TI_Clienti_Provincia").ToString.Trim.Equals(myReader("TI_Clienti_Provincia_old").ToString.Trim)) Then
                            EseguiNormalizzazione = True
                        Else
                            '' verifico che i dati td siano valorizzati
                            '' in caso contrario forzo la normalizzazione
                            If myReader("TD_Clienti_Cap").ToString.Trim = "" Or _
                               myReader("TD_Clienti_Localita").ToString.Trim = "" Or _
                               myReader("TD_Clienti_Provincia").ToString.Trim = "" Then
                                EseguiNormalizzazione = True
                            Else
                                CapNew = myReader("TD_Clienti_Cap").ToString.Trim
                                LocalitaNew = myReader("TD_Clienti_Localita").ToString.Trim
                                ProvinciaNew = myReader("TD_Clienti_Provincia").ToString.Trim
                                EseguiNormalizzazione = False
                            End If

                        End If
                    End If

                    StatoControllo = 0

                    If EseguiNormalizzazione Then
                        CapNew = ""
                        LocalitaNew = ""
                        ProvinciaNew = ""
                        '' Controllo prima la sequenza completa : cap - città - provincia
                        QueryTD = ""
                        QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                        QueryTD = QueryTD & " FROM TC_Cap" & vbCrLf
                        QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                        QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')" & vbCrLf
                        QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')" & vbCrLf
                        QueryTD = QueryTD & " AND (TC_Province_Codice = '" & myReader.GetSqlString(4).ToString.Trim & "')" & vbCrLf

                        Dim mySelectQueryTD As String = QueryTD
                        Dim myConnectionTD As New SqlConnection
                        myConnectionTD.ConnectionString = StringaDiConnessione
                        Using myConnectionTD
                            Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                            Dim myReaderTD As SqlDataReader
                            myConnectionTD.Open()
                            myReaderTD = myCommandTD.ExecuteReader()
                            StatoControllo = 0
                            If myReaderTD.HasRows Then                  'ci sono righe
                                While myReaderTD.Read()
                                    If myReaderTD.IsDBNull(0) = True Then                            '' non ci sono corrispondenze
                                        StatoControllo = 1
                                    Else
                                        StatoControllo = -1
                                        CapNew = myReaderTD.GetValue(3)
                                        LocalitaNew = myReaderTD.GetValue(1).ToString.Trim
                                        ProvinciaNew = myReaderTD.GetValue(2).ToString.Trim
                                    End If
                                End While
                            Else                   '' i dati non hanno corrispondenza
                                StatoControllo = 1
                            End If
                            myReaderTD.Close()
                        End Using
                        'myConnectionTD.Close()
                        If StatoControllo = 1 Then
                            ' cerco per località/cap 
                            QueryTD = ""
                            QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                            QueryTD = QueryTD & " FROM TC_Cap"
                            QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                            QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"
                            QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')"

                            Dim myConnectionTD1 As New SqlConnection
                            myConnectionTD1.ConnectionString = StringaDiConnessione
                            Using myConnectionTD1
                                Dim mySelectQueryTD1 As String = QueryTD
                                Dim myCommandTD1 As New SqlCommand(mySelectQueryTD1, myConnectionTD1)
                                Dim myReaderTD1 As SqlDataReader
                                myConnectionTD1.Open()
                                myReaderTD1 = myCommandTD1.ExecuteReader()
                                If myReaderTD1.HasRows Then                    'ci sono righe
                                    While myReaderTD1.Read()
                                        If myReaderTD1.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                            StatoControllo = 2
                                        Else
                                            StatoControllo = -2
                                            CapNew = myReaderTD1("TC_Cap_Codice")
                                            LocalitaNew = myReaderTD1("TC_Cap_Localita")
                                            ProvinciaNew = myReaderTD1("TC_Province_Codice")
                                        End If
                                    End While
                                Else                         '' i dati non hanno corrispondenza
                                    StatoControllo = 2
                                End If
                                myReaderTD1.Close()
                            End Using
                        End If ' If StatoControllo = 1 Then

                        If StatoControllo = 2 Then
                            ' cerco per località
                            QueryTD = ""
                            QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                            QueryTD = QueryTD & " FROM TC_Cap"
                            QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                            QueryTD = QueryTD & " HAVING "
                            QueryTD = QueryTD & " (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"

                            Dim myConnectionTD2 As New SqlConnection
                            myConnectionTD2.ConnectionString = StringaDiConnessione
                            Using myConnectionTD2
                                Dim mySelectQueryTD2 As String = QueryTD
                                Dim myCommandTD2 As New SqlCommand(mySelectQueryTD2, myConnectionTD2)
                                Dim myReaderTD2 As SqlDataReader
                                myConnectionTD2.Open()
                                myReaderTD2 = myCommandTD2.ExecuteReader()
                                If myReaderTD2.HasRows Then                    'ci sono righe
                                    While myReaderTD2.Read()
                                        If myReaderTD2.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                            StatoControllo = 3
                                        Else
                                            StatoControllo = -3
                                            CapNew = myReaderTD2("TC_Cap_Codice")
                                            LocalitaNew = myReaderTD2("TC_Cap_Localita")
                                            ProvinciaNew = myReaderTD2("TC_Province_Codice")
                                        End If
                                    End While
                                Else                         '' i dati non hanno corrispondenza
                                    StatoControllo = 3
                                End If
                                myReaderTD2.Close()
                            End Using
                        End If ' If StatoControllo = 2 Then
                        If StatoControllo = 3 Then
                            ' cerco per CAP e parziale Localita (like) 
                            campolike = Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''")                       ' apice
                            If campolike = Nothing Then
                                StatoControllo = 4
                            Else
                                campolike = campolike.ToUpper
                                campolike = campolike.Replace("/", " ")                            '' slash
                                campolike = campolike.Replace("\", " ")                            '' backslash
                                campolike = campolike.Replace("-", " ")                            '' trattino
                                If campolike.ToUpper.StartsWith("S.") Then                           '' scarto le abbreviazioni iniziali con s.
                                    campolike = "%" & campolike.Substring(2).Trim
                                End If
                                campolike = campolike.Replace("S.", " ")                           '' S. ALL'INTERNO DEL NOME
                                campolike = campolike.Replace("  ", " ")                           '' doppi spazi
                                If campolike.Contains(" ") Then
                                    If campolike.IndexOf(" ") <= 3 Then
                                        If campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) > 0 Then
                                            campolike = campolike.Substring(0, campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) - 1).Trim
                                        End If
                                    Else
                                        campolike = campolike.Substring(0, campolike.IndexOf(" ")).Trim
                                    End If
                                End If
                                campolike = campolike.Replace("'", "''")
                                QueryTD = ""
                                QueryTD = QueryTD & " SELECT DISTINCT 1 as Quanti,TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " FROM TC_Cap"
                                QueryTD = QueryTD & " Where "
                                QueryTD = QueryTD & " TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "' AND TC_Cap_Localita like '" & campolike & "%'"

                                Dim myConnectionTD3 As New SqlConnection
                                myConnectionTD3.ConnectionString = StringaDiConnessione
                                Using myConnectionTD3
                                    Dim mySelectQueryTD3 As String = QueryTD
                                    Dim myCommandTD3 As New SqlCommand(mySelectQueryTD3, myConnectionTD3)
                                    Dim myReaderTD3 As SqlDataReader
                                    myConnectionTD3.Open()
                                    myReaderTD3 = myCommandTD3.ExecuteReader()
                                    If myReaderTD3.HasRows Then                          'ci sono righe
                                        While myReaderTD3.Read()
                                            If myReaderTD3.IsDBNull(0) = True Then                                 '' non ci sono corrispondenze
                                                StatoControllo = 4
                                            Else
                                                StatoControllo = -4
                                                CapNew = myReaderTD3("TC_Cap_Codice")
                                                LocalitaNew = myReaderTD3("TC_Cap_Localita")
                                                ProvinciaNew = myReaderTD3("TC_Province_Codice")
                                            End If
                                        End While
                                    Else                            '' i dati non hanno corrispondenza
                                        StatoControllo = 4
                                    End If
                                End Using
                            End If
                        End If
                    End If



                    '' calcolo lo stato in base ai risultati dei controlli categoria/anagrafici
                    Select Case StatoControllo                    '' stato dei controlli anagrafici
                        Case 0                       '' dati ok  non gestiti
                            StatoControllo = 0
                        Case -1                      '' dati Verificati e corretti
                            StatoControllo = 0
                        Case -2                      '' dati Trovati per Cap/Località - assegnata Provincia
                            StatoControllo = 1
                        Case -3                      '' dati Trovati per Località - assegnata Provincia/cap
                            StatoControllo = 2
                        Case -4                      '' dati dedotti per like Località e CAP 
                            StatoControllo = 3
                        Case Else                    '' dati non normalizzati - da verificare
                            StatoControllo = 4
                    End Select

                    ''
                    ' imposto il nuovo codice stato in base ai controlli ananagrafici + categoria 
                    ''

                    NewStatoCliente = StatoCategoria + StatoControllo






                    ''  verifico se lo stato è ok e se ci sono variazioni
                    '' stato clienti 
                    ''  0	Dati Corretti - Da passare a WH  
                    '' -2   Dati Esistenti - NON Modificati                                                                     
                    '' -3	Dati Passati a Warehouse  

                    '' -4   Dati Corretti - Da passare a WH   (0) ma con dati pdc variati
                    '' -5   Dati Esistenti - NON Modificati  (-2) ma con dati pdc variati
                    '' -6   Dati Passati a Warehouse         (-3) ma con dati pdc variati

                    '' test su dati anagrafici (indirizzo ecc)
                    'If myReader("TD_Clienti_Stato") = 0 Or myReader("TD_Clienti_Stato") = -3 Or myReader("TD_Clienti_Stato") = -2 Then  '' stato era ok verifico se ci sono variazioni
                    If myReader("TD_Clienti_Stato") <= 0 And myReader("TD_Clienti_Stato") <> -1 Then  '' stato era ok verifico se ci sono variazioni


                        '' mantengo lo stato impostato sulla td per ovviare a degli stati 0 
                        '' non ancora passati a wh per blocchi precedenti
                        StatoDatiAnagrafici = myReader("TD_Clienti_Stato")


                        '' 
                        '' NON FACCIO TEST SUI VALORI ANAGRAFICI PER I DATI GIà TRATTATI ALMENO UNA VOLTA E VALIDATI
                        ''
                        'If myReader("TI_Clienti_Localita").Equals(myReader("TI_Clienti_Localita_Old")) = True Then              '' localita
                        '    If myReader("TI_Clienti_Cap").Equals(myReader("TI_Clienti_Cap_old")) = True Then                    '' cap 
                        '        If myReader("TI_Clienti_Provincia").Equals(myReader("TI_Clienti_Provincia_Old")) = True Then    '' provincia
                        '            StatoDatiAnagrafici = myReader("TD_Clienti_Stato")        '' mantengo lo stato per i dati anagrafici (0 o -3)
                        '            Select Case StatoDatiAnagrafici
                        '                Case -2
                        '                    If Dati20Variati Or Dati20VariatiNull Then
                        '                        StatoDatiAnagrafici = -5
                        '                    End If
                        '                Case -3
                        '                    If Dati20Variati Or Dati20VariatiNull Then
                        '                        StatoDatiAnagrafici = -6
                        '                    End If
                        '                Case 0
                        '                    If Dati20Variati Or Dati20VariatiNull Then
                        '                        StatoDatiAnagrafici = -4
                        '                    End If
                        '            End Select
                        '        Else
                        '            StatoDatiAnagrafici = 3                           '' ERRORE 3 SU STATO 0 (PROVINCIA)
                        '        End If
                        '    Else
                        '        StatoDatiAnagrafici = 2                        '' ERRORE 2 SU STATO 0 (CAP)
                        '    End If
                        'Else
                        '    StatoDatiAnagrafici = 1                  '' ERRORE 1 SU STATO 0 (LOCALITA)
                        'End If




                        If myReader("TI_Clienti_Categoria").ToString.Trim.Equals(myReader("TI_Clienti_Categoria_old").ToString.Trim) Then
                            '''''' blocco nuovo che fa casino - eliminato 21/06/2013
                            '''''' valutare come gestire le categorie non valorizzate (solo su codifica UFFICIALE CDA ????)
                            '''''' se la categoria non è assegnata segnalo
                            '''''' serve per il pregresso!!!!
                            '' ''If Val(Trim(myReader("TI_Clienti_Categoria"))) = 0 Then
                            '' ''    StatoCategoria = 10                   '' forzo l'errore 
                            '' ''Else
                            '' ''    StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            '' ''End If

                            ''StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni


                            '''''''' blocco nuovo che fa casino - eliminato 21/06/2013
                            '''''''' valutare come gestire le categorie non valorizzate (solo su codifica UFFICIALE CDA ????)
                            '''''''' se la categoria non è assegnata segnalo
                            '''''''' serve per il pregresso!!!!
                            ''''''If Val(Trim(myReader("TI_Clienti_Categoria"))) = 0 Then
                            ''''''    StatoCategoria = 10                   '' forzo l'errore 
                            ''''''Else
                            ''''''    StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            ''''''End If

                            '' gennaio 2017
                            '' verifica di esistenza categoria se codifica UFFICIALE CDA

                            '("Automatica", "0")
                            '("Manuale", "1")
                            '("Ufficiale CDA", "2")



                            ''Gennaio 2021 -- non faccio nessun controllo - se il dato non è cambiato va bene così
                            StatoCategoria = 0

                            'If Struttura_socio.CodificaClientela = "2" Then                   '' codifica CDA
                            '    '' devo controllare che il codice sia valido
                            '    If CheckCategoriaCDA(myReader("TI_Clienti_Categoria").ToString.Trim) = 0 Then
                            '        StatoCategoria = 10

                            '    Else
                            '        StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            '    End If
                            'ElseIf Struttura_socio.CodificaClientela = "1" Then                   '' codifica manuale
                            '    If myReader("TD_Clienti_Stato") <= 0 And myReader("TD_Clienti_Stato") <> -1 Then  '' stato era ok verifico se ci sono variazioni
                            '        If myReader("TI_Clienti_Categoria").ToString.Trim.Equals(myReader("TI_Clienti_Categoria_old").ToString.Trim) Then
                            '            '' nessun controllo il codice non è cambiato se stato ok
                            '            StatoCategoria = 0
                            '        Else
                            '            StatoCategoria = 10

                            '        End If
                            '    Else
                            '        StatoCategoria = 10
                            '    End If
                            'Else '' codifica automatica
                            '    '' devo controllare che il codice sia valido
                            '    If CheckCategoriaAutomatica(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio.SocioID) = 0 Then
                            '        StatoCategoria = 10
                            '    Else
                            '        StatoCategoria = 0
                            '    End If
                            'End If

                            'Else
                            '    ' faccio la prova trasformandoli in numerici
                            '    Dim campo5 As Integer
                            '    Dim campo13 As Integer
                            '    campo5 = Val(Trim(myReader("TI_Clienti_Categoria")))
                            '    campo13 = Val(Trim(myReader("TI_Clienti_Categoria_old")))
                            '    If campo5 > 0 And campo13 > 0 And campo5 = campo13 Then
                            '        StatoCategoria = 0                         '' azzero l'errore per la categoria non ci sono variazioni
                            '    Else
                            '        StatoCategoria = 10                      '' errore categoria su stato 
                            '        '' valorizzo errore solo nei casi :
                            '        ' (1)   la codifica sia manuale ed il socio abbia modificato il codice
                            '        ' (2)   la codifica sia ufficiale/automatica ma il codice non abbia corrispondenza

                            '    End If
                        End If
                        '------------------------------ fine blocco per stato 0 -2 -3

                    Else
                        '' lo stato precedente NON è OK (potrebbe essere un nuovo record )
                        '' definisco il Fattore per il calcolo dello stato
                        Select Case myReader("TD_Clienti_Stato")
                            Case Is >= 40
                                FattoreStato = 40
                            Case Is >= 30
                                FattoreStato = 30
                            Case Is >= 20
                                FattoreStato = 20
                            Case Is >= 10
                                FattoreStato = 10
                            Case Else
                                FattoreStato = 0
                        End Select

                        If myReader("TD_Clienti_Stato") = -1 Then               '' nuovo record
                            StatoDatiAnagrafici = -1
                            StatoCategoria = -1
                        Else                '' lo lascio come verifica ma non dovrebbe mai esserci (salvo che per cambiamenti manuali)
                            If myReader("TD_Clienti_Stato") > FattoreStato And FattoreStato >= 10 Then                '' ci sono errori sia sui dati anagrafici che sulla categoria 
                                StatoDatiAnagrafici = myReader("TD_Clienti_Stato") - FattoreStato
                                StatoCategoria = FattoreStato
                            Else
                                StatoDatiAnagrafici = myReader("TD_Clienti_Stato")
                                StatoCategoria = 0
                            End If
                        End If
                    End If
                    '
                    If StatoCategoria = 0 And (StatoDatiAnagrafici = 0 Or StatoDatiAnagrafici = -6 Or StatoDatiAnagrafici = -5 Or StatoDatiAnagrafici = -4 Or StatoDatiAnagrafici = -3 Or StatoDatiAnagrafici = -2) Then
                        '' i dati sono Ok AGGIORNO LA DATA per aver un riferimento per il prossimo scarico sul WH

                        '' se c'è una modifica sui dati di dettaglio forzo le modifiche


                        'Agosto 2022 -gestisco anche lo stato -2 per passare tutti i dati anagrafici (indirizzo pdc)


                        ' If StatoDatiAnagrafici <> -2 Then
                        '' faccio qualcosa solo se i dati non sono già confermati sul WH e non sono cambiati
                        ClienteTI = myReader("TI_Clienti_Codice")
                            ClientePdcTI = myReader("TI_Clienti_Codice_Pdc")
                            ClienteTD = myReader("TD_Clienti_Codice")
                            PeriodoTI = myReader("TI_Clienti_Periodo")
                            QueryTD = ""

                        ''  0	Dati Corretti - Da passare a WH  
                        '' -2   Dati Esistenti - NON Modificati                                                                     
                        '' -3	Dati Passati a Warehouse  
                        ''
                        '' ------------------------------------------------------  
                        ''                        vale la pena????
                        '' ------------------------------------------------------ 
                        ''
                        '' -4   Dati Corretti - Da passare a WH   (0) ma con dati pdc variati
                        '' -5   Dati Esistenti - NON Modificati  (-2) ma con dati pdc variati
                        '' -6   Dati Passati a Warehouse         (-3) ma con dati pdc variati
                        ''
                        '' ------------------------------------------------------ 
                        If StatoDatiAnagrafici < -3 Then    '' siamo nella situazione di dati 2.0 variati (indirizzi ecc)
                            '' scrivo lo stato così com'è
                            QueryTD = QueryTD & " update TD_Clienti_20 " & vbCrLf
                            QueryTD = QueryTD & " set TD_Clienti_stato = " & StatoDatiAnagrafici.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & " ,TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & vbCrLf
                        ElseIf StatoDatiAnagrafici = -3 Then                      '' sono già passati sul wh - non li scarico + fino alla prossima variazione
                            '' metto lo stato a -2 
                            QueryTD = QueryTD & " update TD_Clienti_20 set TD_Clienti_stato = -2"                       ' & PeriodoTI.ToString.Trim

                        Else                             '' NON ANCORA passati sul wh - mantengo lo stato 0 per futuro scarico non sincrono alle alaborazioni
                            QueryTD = QueryTD & " update TD_Clienti_20 set TD_Clienti_stato = 0"                        ' & PeriodoTI.ToString.Trim
                        End If
                        '' scrivo COMUNQUE i nuovi dati anagrafici
                        QueryTD = QueryTD & " ,TI_Clienti_Ragione_Sociale = '" & new_Clienti_Ragione_Sociale.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_ISO = '" & new_TI_Clienti_ISO.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_P_Iva = '" & new_TI_Clienti_P_Iva.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_C_Fiscale = '" & new_TI_Clienti_C_Fiscale.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_Insegna = '" & new_TI_Clienti_Insegna.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_Indirizzo_Pdc = '" & new_TI_Clienti_Indirizzo_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        'Agosto 2022 - forzo l'aggiornamento dell'indirizzo anche sul campo td
                        QueryTD = QueryTD & " ,TD_Clienti_Indirizzo_Pdc = '" & new_TI_Clienti_Indirizzo_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        '
                        QueryTD = QueryTD & " ,TI_Clienti_Telefono_Pdc = '" & new_TI_Clienti_Telefono_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_Fax_Pdc = '" & new_TI_Clienti_Fax_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_EMail_Pdc = '" & new_TI_Clienti_EMail_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        QueryTD = QueryTD & " ,TI_Clienti_Agente= '" & myReader("TI_Clienti_Agente").ToString.Trim.Replace("'", "''") & "'" & vbCrLf                                        ' field 6

                        QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim
                        QueryTD = QueryTD & " AND "
                        QueryTD = QueryTD & " TI_Clienti_Codice='" & ClienteTI.ToString.Trim
                        QueryTD = QueryTD & "' AND "
                        QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & ClientePdcTI.ToString.Trim
                        QueryTD = QueryTD & "' AND "
                        QueryTD = QueryTD & " TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim
                        QueryTD = QueryTD & " AND "
                        QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                        '
                        'sqlCommand.CommandText = QueryTD
                        'sqlCommand.CommandType = System.Data.CommandType.Text
                        'SqlCommand.ExecuteNonQuery()
                        EseguiComando(QueryTD)
                        'End If
                    Else
                        '' ----- NUOVO CLIENTE -----
                        '' fase di ricerca e normalizzazione sul cappario
                        If StatoDatiAnagrafici <> 0 Then
                            CapNew = ""
                            LocalitaNew = ""
                            ProvinciaNew = ""

                            '' Controllo prima la sequenza completa : cap - città - provincia
                            QueryTD = ""
                            QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                            QueryTD = QueryTD & " FROM TC_Cap" & vbCrLf
                            QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                            QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')" & vbCrLf
                            QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')" & vbCrLf
                            QueryTD = QueryTD & " AND (TC_Province_Codice = '" & myReader.GetSqlString(4).ToString.Trim & "')" & vbCrLf

                            Dim mySelectQueryTD As String = QueryTD
                            Dim myConnectionTD As New SqlConnection '(Session.Item("DNSFULL"))
                            myConnectionTD.ConnectionString = StringaDiConnessione
                            Using myConnectionTD
                                Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                                Dim myReaderTD As SqlDataReader
                                myConnectionTD.Open()
                                myReaderTD = myCommandTD.ExecuteReader()
                                StatoControllo = 0
                                If myReaderTD.HasRows Then                  'ci sono righe
                                    While myReaderTD.Read()
                                        If myReaderTD.IsDBNull(0) = True Then                            '' non ci sono corrispondenze
                                            StatoControllo = 1
                                        Else
                                            StatoControllo = -1
                                            CapNew = myReaderTD.GetValue(3)
                                            LocalitaNew = myReaderTD.GetValue(1).ToString.Trim
                                            ProvinciaNew = myReaderTD.GetValue(2).ToString.Trim
                                        End If
                                    End While
                                Else                   '' i dati non hanno corrispondenza
                                    StatoControllo = 1
                                End If
                                myReaderTD.Close()
                            End Using
                            'myConnectionTD.Close()
                            If StatoControllo = 1 Then
                                ' cerco per località/cap 
                                QueryTD = ""
                                QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " FROM TC_Cap"
                                QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"
                                QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')"

                                Dim myConnectionTD1 As New SqlConnection
                                myConnectionTD1.ConnectionString = StringaDiConnessione
                                Using myConnectionTD1
                                    Dim mySelectQueryTD1 As String = QueryTD
                                    Dim myCommandTD1 As New SqlCommand(mySelectQueryTD1, myConnectionTD1)
                                    Dim myReaderTD1 As SqlDataReader
                                    myConnectionTD1.Open()
                                    myReaderTD1 = myCommandTD1.ExecuteReader()
                                    If myReaderTD1.HasRows Then                    'ci sono righe
                                        While myReaderTD1.Read()
                                            If myReaderTD1.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                                StatoControllo = 2
                                            Else
                                                StatoControllo = -2
                                                CapNew = myReaderTD1("TC_Cap_Codice")
                                                LocalitaNew = myReaderTD1("TC_Cap_Localita")
                                                ProvinciaNew = myReaderTD1("TC_Province_Codice")
                                            End If
                                        End While
                                    Else                         '' i dati non hanno corrispondenza
                                        StatoControllo = 2
                                    End If
                                    myReaderTD1.Close()
                                End Using
                            End If ' If StatoControllo = 1 Then

                            If StatoControllo = 2 Then
                                ' cerco per località
                                QueryTD = ""
                                QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " FROM TC_Cap"
                                QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " HAVING "
                                QueryTD = QueryTD & " (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"

                                Dim myConnectionTD2 As New SqlConnection
                                myConnectionTD2.ConnectionString = StringaDiConnessione
                                Using myConnectionTD2
                                    Dim mySelectQueryTD2 As String = QueryTD
                                    Dim myCommandTD2 As New SqlCommand(mySelectQueryTD2, myConnectionTD2)
                                    Dim myReaderTD2 As SqlDataReader
                                    myConnectionTD2.Open()
                                    myReaderTD2 = myCommandTD2.ExecuteReader()
                                    If myReaderTD2.HasRows Then                    'ci sono righe
                                        While myReaderTD2.Read()
                                            If myReaderTD2.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                                StatoControllo = 3
                                            Else
                                                StatoControllo = -3
                                                CapNew = myReaderTD2("TC_Cap_Codice")
                                                LocalitaNew = myReaderTD2("TC_Cap_Localita")
                                                ProvinciaNew = myReaderTD2("TC_Province_Codice")
                                            End If
                                        End While
                                    Else                         '' i dati non hanno corrispondenza
                                        StatoControllo = 3
                                    End If
                                    myReaderTD2.Close()
                                End Using
                            End If ' If StatoControllo = 2 Then
                            If StatoControllo = 3 Then
                                ' cerco per CAP e parziale Localita (like) 
                                campolike = Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''")                       ' apice
                                If campolike = Nothing Then
                                    StatoControllo = 4
                                Else
                                    campolike = campolike.ToUpper
                                    campolike = campolike.Replace("/", " ")                            '' slash
                                    campolike = campolike.Replace("\", " ")                            '' backslash
                                    campolike = campolike.Replace("-", " ")                            '' trattino
                                    'If Left(campolike.ToUpper, 2) = "S." Then                           '' scarto le abbreviazioni iniziali con s.
                                    If campolike.ToUpper.StartsWith("S.") Then                           '' scarto le abbreviazioni iniziali con s.
                                        'campolike = "%" & Trim(Mid(campolike, 3))
                                        campolike = "%" & campolike.Substring(2).Trim
                                    End If
                                    campolike = campolike.Replace("S.", " ")                           '' S. ALL'INTERNO DEL NOME
                                    campolike = campolike.Replace("  ", " ")                           '' doppi spazi
                                    'If InStr(campolike, " ") > 0 Then
                                    '    If InStr(campolike, " ") <= 4 Then
                                    '        If InStr(InStr(campolike, " ") + 1, campolike, " ") > 0 Then
                                    '            campolike = Left(campolike, InStr(InStr(campolike, " ") + 1, campolike, " ") - 1)
                                    '        End If
                                    '    Else
                                    '        campolike = Left(campolike, InStr(campolike, " ") - 1)
                                    '    End If
                                    'End If
                                    If campolike.Contains(" ") Then
                                        If campolike.IndexOf(" ") <= 3 Then
                                            If campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) > 0 Then
                                                campolike = campolike.Substring(0, campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) - 1).Trim
                                            End If
                                        Else
                                            campolike = campolike.Substring(0, campolike.IndexOf(" ")).Trim
                                        End If
                                    End If
                                    campolike = campolike.Replace("'", "''")
                                    QueryTD = ""
                                    QueryTD = QueryTD & " SELECT DISTINCT 1 as Quanti,TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                    QueryTD = QueryTD & " FROM TC_Cap"
                                    QueryTD = QueryTD & " Where "
                                    QueryTD = QueryTD & " TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "' AND TC_Cap_Localita like '" & campolike & "%'"

                                    Dim myConnectionTD3 As New SqlConnection
                                    myConnectionTD3.ConnectionString = StringaDiConnessione
                                    Using myConnectionTD3
                                        Dim mySelectQueryTD3 As String = QueryTD
                                        Dim myCommandTD3 As New SqlCommand(mySelectQueryTD3, myConnectionTD3)
                                        Dim myReaderTD3 As SqlDataReader
                                        myConnectionTD3.Open()
                                        myReaderTD3 = myCommandTD3.ExecuteReader()
                                        If myReaderTD3.HasRows Then                          'ci sono righe
                                            While myReaderTD3.Read()
                                                If myReaderTD3.IsDBNull(0) = True Then                                 '' non ci sono corrispondenze
                                                    StatoControllo = 4
                                                Else
                                                    StatoControllo = -4
                                                    CapNew = myReaderTD3("TC_Cap_Codice")
                                                    LocalitaNew = myReaderTD3("TC_Cap_Localita")
                                                    ProvinciaNew = myReaderTD3("TC_Province_Codice")
                                                End If
                                            End While
                                        Else                            '' i dati non hanno corrispondenza
                                            StatoControllo = 4
                                        End If
                                    End Using
                                End If
                            End If 'If StatoControllo = 3 Then
                            ''                    myConnectionTD.Close()
                        End If 'If StatoDatiAnagrafici <> 0 Then


                        ' verifico l'esistenza del cliente sulla tabella TD_Clienti
                        Dim ClienteNotExist_TD_Clienti = CheckClienteNotExist(myReader("TI_Clienti_Codice").ToString.Trim, Struttura_socio)

                        '''''''''''''''''''
                        '' salvo i dati su TD                     
                        '''''''''''''''''''

                        'If StatoControllo < 0 Then  '' i dati sono stati trovati 
                        'End If

                        ' dati per insert/update letti da ti
                        PeriodoTI = myReader("TI_Clienti_Periodo")
                        ''ClienteTI = myReader.GetValue(1)
                        ClienteTI = myReader("TI_Clienti_Codice")
                        ClientePdcTI = myReader("TI_Clienti_Codice_Pdc")
                        CapTI = myReader("TI_Clienti_Cap")
                        LocalitaTI = myReader("TI_Clienti_Localita")
                        ProvinciaTI = myReader("TI_Clienti_Provincia")
                        CategoriaTI = myReader("TI_Clienti_Categoria")
                        AgenteTI = myReader("TI_Clienti_Agente")
                        '''''''''''''''''''''
                        ' fase di verifica della categoria merceologica del cliente
                        '''''''''''''''''''''
                        If StatoCategoria <> 0 Then             ' solo se lo stato è cambiato
                            If IsDBNull(myReader("TI_Clienti_Categoria")) Then
                                StatoCategoria = 1000
                                CategoriaNew = "0"
                            Else
                                If myReader("TI_Clienti_Categoria").ToString.Trim = "" Then
                                    StatoCategoria = 1000
                                    CategoriaNew = "0"
                                Else
                                    '' testato errore di assegnazione 
                                    CategoriaNew = VerificaCategoria(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio, StatoCategoria, StatoDatiAnagrafici)

                                End If
                            End If
                        Else
                            CategoriaNew = myReader("TD_Clienti_Categoria").ToString.Trim
                        End If
                        '' compongo lo stato 

                        If StatoDatiAnagrafici = -1 Then                '' devo andare in insert   '
                            '' incremento la chiave numero interno cliente x socio
                            Select Case StatoControllo                    '' stato dei controlli anagrafici
                                Case -1                      '' dati Verificati e corretti
                                    StatoControllo = 0
                                Case -2                      '' dati Trovati per Cap/Località - assegnata Provincia
                                    StatoControllo = 1
                                Case -3                      '' dati Trovati per Località - assegnata Provincia/cap
                                    StatoControllo = 1
                                Case -4                      '' dati dedotti per like Località e CAP 
                                    StatoControllo = 1
                                Case 0                       '' dati ok
                                    StatoControllo = 0
                                Case Else                       '' ci sono errori '' setto valore 3 per nuovi
                                    StatoControllo = 3                          'StatoControllo + 5
                            End Select

                            '' faccio la insert su td_clienti_20
                            UltimoNumeroCliente += 1
                            QueryTD = ""
                            QueryTD = QueryTD & " INSERT INTO TD_Clienti_20" & vbCrLf
                            QueryTD = QueryTD & " (TC_Soci_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Codice_Pdc, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Periodo, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Cap, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Localita, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Provincia, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Categoria, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Agente, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Cap, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Localita, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Provincia, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Categoria, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Stato" & vbCrLf
                            '
                            QueryTD = QueryTD & " ,TI_Clienti_Ragione_Sociale" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_ISO" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_P_IVA" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_C_Fiscale" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Codice_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Insegna" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Indirizzo_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Telefono_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Fax_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_EMail_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Ragione_Sociale" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_ISO" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_P_IVA" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_C_Fiscale" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Insegna" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Indirizzo_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Telefono_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Fax_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_EMail_Pdc)" & vbCrLf


                            QueryTD = QueryTD & " VALUES("
                            QueryTD = QueryTD & CodiceSocio.PadLeft(3, "0") & "," & vbCrLf
                            QueryTD = QueryTD & Struttura_socio.PoloID.ToString.Trim & "," & vbCrLf
                            If ClienteNotExist_TD_Clienti = 0 Then
                                QueryTD = QueryTD & "" & UltimoNumeroCliente.ToString & " ," & vbCrLf
                            Else
                                QueryTD = QueryTD & "" & ClienteNotExist_TD_Clienti.ToString & " ," & vbCrLf
                            End If

                            QueryTD = QueryTD & "" & UltimoNumeroCliente.ToString & " ," & vbCrLf
                            QueryTD = QueryTD & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & "'" & ClienteTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & CapTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & Replace(LocalitaTI, "'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & ProvinciaTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & CategoriaTI.Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & Replace(AgenteTI.Trim, "'", "''") & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & CapNew.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & ProvinciaNew.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " " & CategoriaNew.ToString.Trim & " ," & vbCrLf

                            QueryTD = QueryTD & " " & (StatoControllo + StatoCategoria).ToString.Trim & "," & vbCrLf
                            '' nuovi campi
                            '' TI_xxx
                            QueryTD = QueryTD & "'" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Codice_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'," & vbCrLf
                            '' TD_xx
                            QueryTD = QueryTD & "'" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'" & vbCrLf
                            QueryTD = QueryTD & " )" & vbCrLf

                        Else                '' aggiorno i dati esistenti
                            Select Case StatoControllo                    '' stato dei controlli anagrafici
                                Case -1                      '' dati Verificati e corretti
                                    StatoControllo = 0
                                Case -2                      '' dati Trovati per Cap/Località - assegnata Provincia
                                    StatoControllo = 2
                                Case -3                      '' dati Trovati per Località - assegnata Provincia/cap
                                    StatoControllo = 2
                                Case -4                      '' dati dedotti per like Località e CAP 
                                    StatoControllo = 2
                                Case 0                       '' dati ok
                                    StatoControllo = 0
                                Case Else                       '' ci sono errori '' setto valore 4
                                    StatoControllo = 4                          'StatoControllo + 5
                            End Select
                            '' dati precedenti per confronto e definizione stato
                            CapTD = myReader("TD_Clienti_Cap")
                            LocalitaTD = myReader("TD_Clienti_Localita")
                            ProvinciaTD = myReader("TD_Clienti_Provincia")
                            CategoriaTD = myReader("TD_Clienti_Categoria")
                            '
                            ClienteTD = myReader("TD_Clienti_Codice")                   '' chiave di aggiornamento


                            '****************************************************************************
                            ' con l'avvento di SmartHoreca NIN gestisco più le td 1.0
                            '****************************************************************************
                            'If ClienteNotExist_TD_Clienti = 0 Then
                            '    '' faccio la update sulla td 1.0 solo se il codice ti_cliente non esiste su TD_clienti
                            '    QueryTD = ""
                            '    QueryTD = QueryTD & " update TD_Clienti set "
                            '    QueryTD = QueryTD & " TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & ","
                            '    QueryTD = QueryTD & " TI_Clienti_Codice = " & "'" & ClienteTI.Trim & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Cap = " & "'" & CapTI.Trim & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Localita = " & "'" & Trim(Replace(LocalitaTI, "'", "''")) & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Provincia = " & "'" & ProvinciaTI.Trim & "',"
                            '    ' Inserire qui la categoria!!!
                            '    QueryTD = QueryTD & " TI_Clienti_Categoria = " & "'" & CategoriaTI.Trim & "',"
                            '    ' La modifica serve per la gestione del cambiamento di categoria di un cliente?
                            '    ' ****************************
                            '    QueryTD = QueryTD & " TI_Clienti_Agente = " & " '" & Replace(AgenteTI.Trim, "'", "''") & "' ,"
                            '    If StatoControllo <> 0 Then
                            '        QueryTD = QueryTD & " TD_Clienti_Cap = " & "'" & CapNew.Trim & "',"
                            '        QueryTD = QueryTD & " TD_Clienti_Localita = " & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "',"
                            '        QueryTD = QueryTD & " TD_Clienti_Provincia = " & "'" & ProvinciaNew.Trim & "',"
                            '    End If
                            '    QueryTD = QueryTD & " TD_Clienti_Categoria = " & " " & CategoriaNew.ToString.Trim & " ,"
                            '    QueryTD = QueryTD & " TD_Clienti_Stato = " & " " & (StatoControllo + StatoCategoria).ToString.Trim
                            '    QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim
                            '    QueryTD = QueryTD & " AND "
                            '    QueryTD = QueryTD & " TI_Clienti_Codice = '" & ClienteTI.ToString.Trim
                            '    QueryTD = QueryTD & "' AND "
                            '    QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0")
                            '    QueryTD = QueryTD & " AND "
                            '    QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                            '    EseguiComando(QueryTD)
                            'End If
                            '****************************************************************************
                            QueryTD = ""
                            QueryTD = QueryTD & " update TD_Clienti_20 set " & vbCrLf
                            QueryTD = QueryTD & " TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice = " & "'" & ClienteTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Cap = " & "'" & CapTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Localita = " & "'" & Trim(Replace(LocalitaTI, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Provincia = " & "'" & ProvinciaTI.Trim & "'," & vbCrLf
                            ' Inserire qui la categoria!!!
                            QueryTD = QueryTD & " TI_Clienti_Categoria = " & "'" & CategoriaTI.Trim & "'," & vbCrLf
                            ' La modifica serve per la gestione del cambiamento di categoria di un cliente?
                            ' ****************************
                            QueryTD = QueryTD & " TI_Clienti_Agente = " & " '" & Replace(AgenteTI.Trim, "'", "''") & "' ," & vbCrLf
                            If StatoControllo <> 0 Then
                                QueryTD = QueryTD & " TD_Clienti_Cap = " & "'" & CapNew.Trim & "'," & vbCrLf
                                QueryTD = QueryTD & " TD_Clienti_Localita = " & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TD_Clienti_Provincia = " & "'" & ProvinciaNew.Trim & "'," & vbCrLf
                            End If
                            QueryTD = QueryTD & " TD_Clienti_Categoria = " & " " & CategoriaNew.ToString.Trim & " ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Stato = " & " " & (StatoControllo + StatoCategoria).ToString.Trim & " ," & vbCrLf

                            '' nuovi campi
                            QueryTD = QueryTD & " TI_Clienti_Ragione_Sociale='" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_ISO='" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_P_IVA='" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_C_Fiscale='" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & new_TI_Clienti_Codice_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Insegna='" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Indirizzo_Pdc='" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Telefono_Pdc='" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Fax_Pdc='" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_EMail_Pdc='" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'," & vbCrLf

                            QueryTD = QueryTD & " TD_Clienti_Ragione_Sociale='" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_ISO='" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_P_IVA='" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_C_Fiscale='" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Insegna='" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Indirizzo_Pdc='" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Telefono_Pdc='" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Fax_Pdc='" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_EMail_Pdc='" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'" & vbCrLf

                            QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice = '" & ClienteTI.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & "' AND " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & ClientePdcTI.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & "' AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0") & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                        End If
                        'SqlCommand.CommandText = QueryTD
                        'SqlCommand.CommandType = System.Data.CommandType.Text
                        'SqlCommand.ExecuteNonQuery()
                        EseguiComando(QueryTD)
                    End If
                End While
                ' always call Close when done reading.
                myReader.Close()
            End Using
            '  myConnection.Close()
            GiraClienti_SH = 0
            ''imposto a 10 lo stato per i clienti
            'If SettaStatoFlussi(1, 10) = 0 Then
            '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO CLIENTI - OK"
            'Else
            '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO CLIENTI - ERRORE"
            '    If mTipoElaborazione = 1 Then
            '        GiraClienti_SH = 999
            '    End If
            'End If

            SettaStatoFlussi(1, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)

            Application.DoEvents()
            If VerificaAbilitazioneFase("4, 5", mIDSocio, Struttura_socio.PoloID, mDataPeriodo) = 30 Or VerificaAbilitazioneFase("2, 4, 5", mIDSocio, Struttura_socio.PoloID, mDataPeriodo) = 20 Then         '' se i tre flussi primari sono a 10 setto anche acq e ven a 10 
                '' ok anse se i forniori non sono allineati
                Call SettaStatoFlussi(4, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)
                Call SettaStatoFlussi(5, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)
            End If
            Application.DoEvents()



uscita:
            'lblstato100.Visible = True
            'cn.Close()
            Exit Function
            ' 
GiraClienti_Errore:
        Catch ex As Exception
            '' se c'è un errore ritorno il codice
            GiraClienti_SH = Err.Number
            'lblstato100.Text = Err.Description
        End Try

        'Resume uscita
    End Function
    Public Shared Function GiraClienti_Flussi(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        ' 
        ' Versione DWH 2.0
        '

        '' il campo stato contiene un codice composto:
        '' stato  =  0 : ok sia anagrafe che categoria
        '' stato  < 10 : errore anagrafe :categoria OK
        '' stato  > 10 : errore categoria (data dalle decine 10/20/30/40..) da verificare errore anagrafe
        'On Error GoTo GiraClienti_Errore
        Dim mDataPeriodo As String = ""
        Dim mDataRiferimento As String = ""
        Dim ErroreCategoria As Boolean = False

        Try
            Dim records As Integer = 0
            Dim CodiceSocio As String = mIDSocio.ToString.Trim
            ' Dim PeriodoRiferimento As String = Tperiodo.Text.ToString.Trim
            Dim StatoDatiAnagrafici As Integer
            Dim StatoCategoria As Integer
            ''Dim StatoControlloCategoria As Integer
            Dim ClienteTI As String
            Dim ClientePdcTI As String
            Dim ClienteTD As Integer
            Dim PeriodoTI As Integer
            Dim QueryTD As String
            Dim campolike As String
            'Dim sqlCommand As New SqlCommand
            Dim sqlstr As String
            Dim StatoControllo As Integer
            Dim FattoreStato As Integer     '' definisco la fascia di errore per calcolare lo stato anagrafico
            '' campi per lettura da TI_Clienti
            Dim CapTI As String
            Dim LocalitaTI As String
            Dim ProvinciaTI As String
            Dim CategoriaTI As String
            Dim AgenteTI As String
            '' campi per lettura sistuazione precedente
            Dim CapTD As String
            Dim LocalitaTD As String
            Dim ProvinciaTD As String
            Dim CategoriaTD As String

            '' campi per normalizzazione
            Dim CapNew As String = ""
            Dim LocalitaNew As String = ""
            Dim ProvinciaNew As String = ""
            Dim CategoriaNew As String = ""

            '' nuovi campi 2.0 - 
            Dim Dati20Variati As Boolean = False
            Dim Dati20VariatiNull As Boolean = False

            Dim new_Clienti_Ragione_Sociale As String = ""
            Dim new_TI_Clienti_ISO As String = ""
            Dim new_TI_Clienti_P_Iva As String = ""
            Dim new_TI_Clienti_C_Fiscale As String = ""
            Dim new_TI_Clienti_Codice_Pdc As String = ""
            Dim new_TI_Clienti_Insegna As String = ""
            Dim new_TI_Clienti_Indirizzo_Pdc As String = ""
            Dim new_TI_Clienti_Telefono_Pdc As String = ""
            Dim new_TI_Clienti_Fax_Pdc As String = ""
            Dim new_TI_Clienti_EMail_Pdc As String = ""

            ''cerco la data di riferimento sul flusso clienti/socio/periodo
            sqlstr = ""
            'sqlstr &= " SELECT     TC_Flussi_Periodo_Riferimento, TC_Soci_Codice, TC_Flussi_Periodo, TC_Flussi_Tipo_Flussi"
            'sqlstr &= " FROM TC_Flussi "
            'sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio & ") AND (TC_Flussi_Periodo = " & Tperiodo.Text.ToString.Trim & ") AND (TC_Flussi_Tipo_Flussi = 1)"

            '' Dim datariferimento As Integer
            Dim Conn As New SqlClient.SqlConnection
            Conn.ConnectionString = StringaDiConnessione

            Dim rsCommand As New SqlClient.SqlCommand
            Dim rs As SqlClient.SqlDataReader
            Using Conn
                Application.DoEvents()
                Conn.Open()

                '' datariferimento = periodoRiferimento.ToString

                ' CERCO I PRIMO CODICE INTERNO CLIENTE PER IL SOCIO 
                ''cerco la data di riferimento sul flusso clienti/socio/periodo
                sqlstr = ""
                sqlstr &= " SELECT   ISNULL(MAX(TD_Clienti_Codice), 0) AS MaxClienti"
                sqlstr &= " FROM TD_Clienti_20 "
                sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio & ") "
                Dim UltimoNumeroCliente As Integer
                Dim UltimoNumeroClientePdc As Integer
                Try
                    rsCommand.CommandText = sqlstr
                    rsCommand.Connection = Conn
                    rsCommand.CommandTimeout = 600
                    rs = rsCommand.ExecuteReader()
                    While rs.Read()
                        UltimoNumeroCliente = rs.GetValue(0)
                    End While

                    rs.Close()

                Catch ex As Exception

                End Try
                UltimoNumeroClientePdc = UltimoNumeroCliente


                '' solo per flussi
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then


                    mDataRiferimento = periodoRiferimento(Struttura_socio.SocioID, Struttura_socio.PoloID, datariferimento)
                    mDataPeriodo = datariferimento
                Else
                    mDataRiferimento = datariferimento
                    mDataPeriodo = datariferimento
                End If

                ' mantengo la stessa connessione aperta inizialmente
                'ProgressBar100.Value = 0
                'ProgressBar100.Step = 1
                'sqlstr = ""
                'sqlstr = sqlstr & "select count(*) from TI_Clienti " & vbCrLf
                'If Struttura_socio.FlagClientiAttivi = "1" Then             '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                '    sqlstr &= " Inner join  ((SELECT * FROM Temp_TI_Vendite_20 (" & Struttura_socio.SocioID.ToString.Trim & " , " & datariferimento.Trim & "))) vendite on "
                '    sqlstr &= " Vendite.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice "
                '    sqlstr &= " and "
                '    sqlstr &= " Vendite.TI_Vendite_Pdc = TI_Clienti.TI_Clienti_Codice_Pdc "

                '    'sqlstr &= " AND TI_Clienti.TI_Clienti_Codice IN"
                '    'sqlstr &= " (SELECT * FROM Temp_TI_Vendite (" & CodiceSocio.Trim & " , " & PeriodoRiferimento.Trim & "))"
                'End If

                'sqlstr = sqlstr & " WHERE (TI_Clienti.TC_Soci_Codice = " & Struttura_socio.SocioID.ToString.Trim & ")  and TI_Clienti_Periodo=" & datariferimento.ToString
                'ProgressBar100.Maximum = EseguiComandoScalar(sqlstr)

                '' inizio la fase di ricerca per ogni record cliente
                sqlstr = ""
                sqlstr &= " SELECT   " 'top 10  "
                sqlstr &= " TI_Clienti.TI_Clienti_Periodo, " & vbCrLf                                       ' field 0
                sqlstr &= " TI_Clienti.TI_Clienti_Codice, " & vbCrLf                                        ' field 1
                sqlstr &= " TI_Clienti.TI_Clienti_Cap, " & vbCrLf                                           ' field 2
                sqlstr &= " TI_Clienti.TI_Clienti_Localita, " & vbCrLf                                      ' field 3
                sqlstr &= " TI_Clienti.TI_Clienti_Provincia," & vbCrLf                                      ' field 4
                sqlstr &= " TI_Clienti.TI_Clienti_Categoria, " & vbCrLf                                     ' field 5
                sqlstr &= " TI_Clienti.TI_Clienti_Agente, " & vbCrLf                                        ' field 6
                sqlstr &= " TD_Clienti.TD_Clienti_Codice, " & vbCrLf                                        ' field 7
                sqlstr &= " TD_Clienti.TD_Clienti_Periodo," & vbCrLf                                        ' field 8
                sqlstr &= " TD_Clienti.TI_Clienti_Codice AS TI_Clienti_Codice_Old, " & vbCrLf               ' field 9
                sqlstr &= " TD_Clienti.TI_Clienti_Cap AS TI_Clienti_Cap_Old, " & vbCrLf                     ' field 10
                sqlstr &= " TD_Clienti.TI_Clienti_Localita AS TI_Clienti_Localita_Old, " & vbCrLf           ' field 11
                sqlstr &= " TD_Clienti.TI_Clienti_Provincia AS TI_Clienti_Provincia_Old, " & vbCrLf         ' field 12
                sqlstr &= " TD_Clienti.TI_Clienti_Categoria AS TI_Clienti_Categoria_Old, " & vbCrLf         ' field 13
                sqlstr &= " TD_Clienti.TI_Clienti_Agente AS TI_Clienti_Agente_Old, " & vbCrLf               ' field 14
                sqlstr &= " TD_Clienti.TD_Clienti_Cap, " & vbCrLf                                           ' field 15
                sqlstr &= " TD_Clienti.TD_Clienti_Localita, " & vbCrLf                                      ' field 16
                sqlstr &= " TD_Clienti.TD_Clienti_Provincia, " & vbCrLf                                     ' field 17
                sqlstr &= " TD_Clienti.TD_Clienti_Categoria, " & vbCrLf                                     ' field 18


                sqlstr &= " ISNULL(TD_Clienti.TD_Clienti_Stato, - 1)  AS TD_Clienti_Stato," & vbCrLf        ' field 19

                ''nuovi campi DWH 2.0
                sqlstr &= " TI_Clienti.TI_Clienti_Ragione_Sociale, " & vbCrLf                                       ' field 20
                sqlstr &= " TI_Clienti.TI_Clienti_ISO, " & vbCrLf                                                   ' field 21
                sqlstr &= " TI_Clienti.TI_Clienti_P_Iva, " & vbCrLf                                                 ' field 22
                sqlstr &= " TI_Clienti.TI_Clienti_C_Fiscale, " & vbCrLf                                             ' field 23
                sqlstr &= " TI_Clienti.TI_Clienti_Codice_Pdc, " & vbCrLf                                            ' field 24
                sqlstr &= " TI_Clienti.TI_Clienti_Insegna, " & vbCrLf                                               ' field 25
                sqlstr &= " TI_Clienti.TI_Clienti_Indirizzo_Pdc, " & vbCrLf                                         ' field 26
                sqlstr &= " TI_Clienti.TI_Clienti_Telefono_Pdc, " & vbCrLf                                          ' field 27
                sqlstr &= " TI_Clienti.TI_Clienti_Fax_Pdc, " & vbCrLf                                               ' field 28
                sqlstr &= " TI_Clienti.TI_Clienti_EMail_Pdc, " & vbCrLf                                             ' field 29

                sqlstr &= " TD_Clienti.TI_Clienti_Ragione_Sociale AS TI_Clienti_Ragione_Sociale_Old, " & vbCrLf     ' field 30
                sqlstr &= " TD_Clienti.TI_Clienti_ISO AS TI_Clienti_ISO_Old, " & vbCrLf                             ' field 31
                sqlstr &= " TD_Clienti.TI_Clienti_P_Iva AS TI_Clienti_P_Iva_Old, " & vbCrLf                         ' field 32
                sqlstr &= " TD_Clienti.TI_Clienti_C_Fiscale AS TI_Clienti_C_Fiscale_Old, " & vbCrLf                 ' field 33
                sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc AS TI_Clienti_Codice_Pdc_Old, " & vbCrLf               ' field 34
                sqlstr &= " TD_Clienti.TI_Clienti_Insegna AS TI_Clienti_Insegna_Old, " & vbCrLf                     ' field 35
                sqlstr &= " TD_Clienti.TI_Clienti_Indirizzo_Pdc AS TI_Clienti_Indirizzo_Pdc_Old, " & vbCrLf         ' field 36
                sqlstr &= " TD_Clienti.TI_Clienti_Telefono_Pdc AS TI_Clienti_Telefono_Pdc_Old, " & vbCrLf           ' field 37
                sqlstr &= " TD_Clienti.TI_Clienti_Fax_Pdc AS TI_Clienti_Fax_Pdc_Old, " & vbCrLf                     ' field 38
                sqlstr &= " TD_Clienti.TI_Clienti_EMail_Pdc AS TI_Clienti_EMail_Pdc_Old " & vbCrLf                  ' field 39

                sqlstr &= ",TD_Clienti.TD_Clienti_Ragione_Sociale" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_ISO" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_P_IVA" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_C_Fiscale" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Insegna" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Indirizzo_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Telefono_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_Fax_Pdc" & vbCrLf
                sqlstr &= ",TD_Clienti.TD_Clienti_EMail_Pdc" & vbCrLf



                sqlstr &= " FROM  TI_Clienti LEFT OUTER JOIN TD_Clienti_20 TD_Clienti ON " & vbCrLf

                sqlstr &= " TI_Clienti.TC_Soci_Codice = TD_Clienti.TC_Soci_Codice " & vbCrLf
                sqlstr &= " AND " & vbCrLf
                sqlstr &= " TI_Clienti.TC_Soci_Polo = TD_Clienti.TC_Soci_Polo " & vbCrLf
                sqlstr &= " And " & vbCrLf
                sqlstr &= " TI_Clienti.TI_Clienti_Codice = TD_Clienti.TI_Clienti_Codice" & vbCrLf
                sqlstr &= " And " & vbCrLf
                sqlstr &= " TI_Clienti.TI_Clienti_Codice_Pdc = TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

                '' novembre 2018 - faccio il controllo solo se sto elaborando i flussi in automatico, se sono sulla ricezione da Mysql il controllo 
                '' è già stato fatto nella funzione CaricaClienti_SH
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                    If Struttura_socio.FlagClientiAttivi = 1 Then             '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                        '' marzo 2021 - per socio Nigro estraggo solo i clienti con acquisti su articoli di categoria "BEVERAGE"
                        If Struttura_socio.SocioID.ToString.Trim = "127" Then
                            sqlstr &= " Inner join  ((SELECT * FROM Temp_TI_Vendite_Nigro (" & Struttura_socio.SocioID.ToString.Trim & " , " & mDataPeriodo.ToString.Trim & "))) vendite on " & vbCrLf
                            sqlstr &= " Vendite.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice " & vbCrLf
                            sqlstr &= " and " & vbCrLf
                            sqlstr &= " Vendite.TI_Vendite_Pdc = TI_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
                        Else
                            sqlstr &= " Inner join  ((SELECT * FROM Temp_TI_Vendite_20 (" & Struttura_socio.SocioID.ToString.Trim & " , " & mDataPeriodo.ToString.Trim & "))) vendite on " & vbCrLf
                            sqlstr &= " Vendite.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice " & vbCrLf
                            sqlstr &= " and " & vbCrLf
                            sqlstr &= " Vendite.TI_Vendite_Pdc = TI_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
                        End If
                    End If
                End If
                sqlstr &= " WHERE     (TI_Clienti.TC_Soci_Codice = " & Struttura_socio.SocioID & ")  and TI_Clienti.TI_Clienti_Periodo=" & mDataRiferimento.ToString & vbCrLf


                Dim mySelectQuery As String = sqlstr
                'Dim myConnection As New SqlConnection(Session.Item("DNSFULL"))
                Dim myCommand As New SqlCommand(mySelectQuery) ', myConnection)
                Dim myReader As SqlDataReader
                myCommand.Connection = Conn
                myCommand.CommandTimeout = 600
                ' myConnection.Open()
                myReader = myCommand.ExecuteReader()
                Dim StatOriginale As Integer
                ' Always call Read before accessing data.
                'lblRecord100.Visible = True
                'lblRecord100.Refresh()

                Console.Write(vbCrLf)
                Console.Write("Clienti")
                Console.Write(vbCrLf)
                While myReader.Read()
                    Application.DoEvents()
                    records += 1
                    Console.Write(vbCr)
                    Console.Write(records)
                    'ProgressBar100.Value = records
                    'lblRecord100.Text = "Record " & records.ToString & " di " & 'ProgressBar100.Maximum
                    'lblRecord100.Refresh()
                    Application.DoEvents()
                    'If myReader("TI_Clienti_Codice").ToString.Trim = "011549" Or myReader("TI_Clienti_Codice").ToString.Trim = "991307" Then
                    '    Debug.Print("AA")
                    'End If
                    ' per i dati NUOVI su td 
                    ' forzo il contenuto come fossero corretti (potrebbero essere solo i vecchi clienti)
                    new_Clienti_Ragione_Sociale = myReader("TI_Clienti_Ragione_Sociale").ToString.Trim
                    new_TI_Clienti_ISO = myReader("TI_Clienti_ISO").ToString.Trim
                    new_TI_Clienti_P_Iva = myReader("TI_Clienti_P_Iva").ToString.Trim
                    new_TI_Clienti_C_Fiscale = myReader("TI_Clienti_C_Fiscale").ToString.Trim
                    new_TI_Clienti_Codice_Pdc = myReader("TI_Clienti_Codice_Pdc").ToString.Trim
                    new_TI_Clienti_Insegna = myReader("TI_Clienti_Insegna").ToString.Trim
                    new_TI_Clienti_Indirizzo_Pdc = myReader("TI_Clienti_Indirizzo_Pdc").ToString.Trim
                    new_TI_Clienti_Telefono_Pdc = myReader("TI_Clienti_Telefono_Pdc").ToString.Trim
                    new_TI_Clienti_Fax_Pdc = myReader("TI_Clienti_Fax_Pdc").ToString.Trim
                    new_TI_Clienti_EMail_Pdc = myReader("TI_Clienti_EMail_Pdc").ToString.Trim
                    Dati20Variati = False
                    Dati20VariatiNull = False

                    '' setto i flag di variazione sui nuovi dati
                    '' magari non li uso ma intanto controllo se dati iniziali sono nulli (primo giro in eversione 2.0)
                    '' oppure se sono stati variati - comparsa successiva dello stesso cliente
                    If IsDBNull(myReader("TI_Clienti_Ragione_Sociale_Old")) Then
                        'new_Clienti_Ragione_Sociale = myReader("TI_Clienti_Ragione_Sociale")
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_Ragione_Sociale").Equals(myReader("TI_Clienti_Ragione_Sociale_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_ISO_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_ISO").Equals(myReader("TI_Clienti_ISO_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_P_Iva_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_P_Iva").Equals(myReader("TI_Clienti_P_Iva_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_C_Fiscale_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_C_Fiscale").Equals(myReader("TI_Clienti_C_Fiscale_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_Insegna_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_Insegna").Equals(myReader("TI_Clienti_Insegna_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_Indirizzo_Pdc_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_Indirizzo_Pdc").Equals(myReader("TI_Clienti_Indirizzo_Pdc_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_Telefono_Pdc_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_Telefono_Pdc").Equals(myReader("TI_Clienti_Telefono_Pdc_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_Fax_Pdc_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_Fax_Pdc").Equals(myReader("TI_Clienti_Fax_Pdc_Old")) Then
                            Dati20Variati = True
                        End If
                    End If
                    If IsDBNull(myReader("TI_Clienti_EMail_Pdc_Old")) Then
                        Dati20VariatiNull = True
                    Else
                        If Not myReader("TI_Clienti_EMail_Pdc").Equals(myReader("TI_Clienti_EMail_Pdc_Old")) Then
                            Dati20Variati = True
                        End If
                    End If


                    Application.DoEvents()


                    FattoreStato = 0
                    StatoDatiAnagrafici = 99              '' default errore
                    StatoCategoria = 99             '' default errore
                    StatOriginale = myReader("TD_Clienti_Stato")

                    ''  verifico se lo stato è ok e se ci sono variazioni
                    '' stato clienti 
                    ''  0	Dati Corretti - Da passare a WH  
                    '' -2   Dati Esistenti - NON Modificati                                                                     
                    '' -3	Dati Passati a Warehouse  

                    '' -4   Dati Corretti - Da passare a WH   (0) ma con dati pdc variati
                    '' -5   Dati Esistenti - NON Modificati  (-2) ma con dati pdc variati
                    '' -6   Dati Passati a Warehouse         (-3) ma con dati pdc variati

                    '' test su dati anagrafici (indirizzo ecc)
                    'If myReader("TD_Clienti_Stato") = 0 Or myReader("TD_Clienti_Stato") = -3 Or myReader("TD_Clienti_Stato") = -2 Then  '' stato era ok verifico se ci sono variazioni
                    If myReader("TD_Clienti_Stato") <= 0 And myReader("TD_Clienti_Stato") <> -1 Then  '' stato era ok verifico se ci sono variazioni


                        '' mantengo lo stato impostato sulla td per ovviare a degli stati 0 
                        '' non ancora passati a wh per blocchi precedenti
                        StatoDatiAnagrafici = myReader("TD_Clienti_Stato")


                        '' 
                        '' NON FACCIO TEST SUI VALORI ANAGRAFICI PER I DATI GIà TRATTATI ALMENO UNA VOLTA E VALIDATI
                        ''

                        '' novembre 2021 - ripristio verifica dati anagrafici modificati--

                        If myReader("TI_Clienti_Localita").Equals(myReader("TI_Clienti_Localita_Old")) = True Then              '' localita
                            If myReader("TI_Clienti_Cap").Equals(myReader("TI_Clienti_Cap_old")) = True Then                    '' cap 
                                If myReader("TI_Clienti_Provincia").Equals(myReader("TI_Clienti_Provincia_Old")) = True Then    '' provincia
                                    StatoDatiAnagrafici = myReader("TD_Clienti_Stato")        '' mantengo lo stato per i dati anagrafici (0 o -3)
                                    Select Case StatoDatiAnagrafici
                                        Case -2
                                            If Dati20Variati Or Dati20VariatiNull Then
                                                StatoDatiAnagrafici = -5
                                            End If
                                        Case -3
                                            If Dati20Variati Or Dati20VariatiNull Then
                                                StatoDatiAnagrafici = -6
                                            End If
                                        Case 0
                                            If Dati20Variati Or Dati20VariatiNull Then
                                                StatoDatiAnagrafici = -4
                                            End If
                                    End Select
                                Else
                                    StatoDatiAnagrafici = 3                           '' ERRORE 3 SU STATO 0 (PROVINCIA)
                                End If
                            Else
                                StatoDatiAnagrafici = 2                        '' ERRORE 2 SU STATO 0 (CAP)
                            End If
                        Else
                            StatoDatiAnagrafici = 1                  '' ERRORE 1 SU STATO 0 (LOCALITA)
                        End If




                        If myReader("TI_Clienti_Categoria").ToString.Trim.Equals(myReader("TI_Clienti_Categoria_old").ToString.Trim) Then
                            '''''' blocco nuovo che fa casino - eliminato 21/06/2013
                            '''''' valutare come gestire le categorie non valorizzate (solo su codifica UFFICIALE CDA ????)
                            '''''' se la categoria non è assegnata segnalo
                            '''''' serve per il pregresso!!!!
                            '' ''If Val(Trim(myReader("TI_Clienti_Categoria"))) = 0 Then
                            '' ''    StatoCategoria = 10                   '' forzo l'errore 
                            '' ''Else
                            '' ''    StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            '' ''End If

                            ''StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni


                            '''''''' blocco nuovo che fa casino - eliminato 21/06/2013
                            '''''''' valutare come gestire le categorie non valorizzate (solo su codifica UFFICIALE CDA ????)
                            '''''''' se la categoria non è assegnata segnalo
                            '''''''' serve per il pregresso!!!!
                            ''''''If Val(Trim(myReader("TI_Clienti_Categoria"))) = 0 Then
                            ''''''    StatoCategoria = 10                   '' forzo l'errore 
                            ''''''Else
                            ''''''    StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            ''''''End If

                            '' gennaio 2017
                            '' verifica di esistenza categoria se codifica UFFICIALE CDA

                            '("Automatica", "0")
                            '("Manuale", "1")
                            '("Ufficiale CDA", "2")



                            ''Gennaio 2021 -- non faccio nessun controllo - se il dato non è cambiato va bene così
                            StatoCategoria = 0

                            'If Struttura_socio.CodificaClientela = "2" Then                   '' codifica CDA
                            '    '' devo controllare che il codice sia valido
                            '    If CheckCategoriaCDA(myReader("TI_Clienti_Categoria").ToString.Trim) = 0 Then
                            '        StatoCategoria = 10

                            '    Else
                            '        StatoCategoria = 0                   '' azzero l'errore per la categoria non ci sono variazioni
                            '    End If
                            'ElseIf Struttura_socio.CodificaClientela = "1" Then                   '' codifica manuale
                            '    If myReader("TD_Clienti_Stato") <= 0 And myReader("TD_Clienti_Stato") <> -1 Then  '' stato era ok verifico se ci sono variazioni
                            '        If myReader("TI_Clienti_Categoria").ToString.Trim.Equals(myReader("TI_Clienti_Categoria_old").ToString.Trim) Then
                            '            '' nessun controllo il codice non è cambiato se stato ok
                            '            StatoCategoria = 0
                            '        Else
                            '            StatoCategoria = 10

                            '        End If
                            '    Else
                            '        StatoCategoria = 10
                            '    End If
                            'Else '' codifica automatica
                            '    '' devo controllare che il codice sia valido
                            '    If CheckCategoriaAutomatica(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio.SocioID) = 0 Then
                            '        StatoCategoria = 10
                            '    Else
                            '        StatoCategoria = 0
                            '    End If
                            'End If

                        Else
                            '' non viene fatto nulla, lo statocategoria rimane = 99 (default)



                            '    ' faccio la prova trasformandoli in numerici
                            '    Dim campo5 As Integer
                            '    Dim campo13 As Integer
                            '    campo5 = Val(Trim(myReader("TI_Clienti_Categoria")))
                            '    campo13 = Val(Trim(myReader("TI_Clienti_Categoria_old")))
                            '    If campo5 > 0 And campo13 > 0 And campo5 = campo13 Then
                            '        StatoCategoria = 0                         '' azzero l'errore per la categoria non ci sono variazioni
                            '    Else
                            '        StatoCategoria = 10                      '' errore categoria su stato 
                            '        '' valorizzo errore solo nei casi :
                            '        ' (1)   la codifica sia manuale ed il socio abbia modificato il codice
                            '        ' (2)   la codifica sia ufficiale/automatica ma il codice non abbia corrispondenza

                            '    End If
                        End If
                        '------------------------------ fine blocco per stato 0 -2 -3

                    Else
                        '' lo stato precedente NON è OK (potrebbe essere un nuovo record )
                        '' definisco il Fattore per il calcolo dello stato
                        Select Case myReader("TD_Clienti_Stato")
                            Case Is >= 40
                                FattoreStato = 40
                            Case Is >= 30
                                FattoreStato = 30
                            Case Is >= 20
                                FattoreStato = 20
                            Case Is >= 10
                                FattoreStato = 10
                            Case Else
                                FattoreStato = 0
                        End Select

                        If myReader("TD_Clienti_Stato") = -1 Then               '' nuovo record
                            StatoDatiAnagrafici = -1
                            StatoCategoria = -1
                        Else                '' lo lascio come verifica ma non dovrebbe mai esserci (salvo che per cambiamenti manuali)
                            If myReader("TD_Clienti_Stato") >= FattoreStato And FattoreStato >= 10 Then                '' ci sono errori sia sui dati anagrafici che sulla categoria 
                                StatoDatiAnagrafici = myReader("TD_Clienti_Stato") - FattoreStato
                                StatoCategoria = FattoreStato
                            Else
                                StatoDatiAnagrafici = myReader("TD_Clienti_Stato")
                                StatoCategoria = 0
                            End If
                        End If
                    End If




                    '
                    If StatoCategoria = 0 And (StatoDatiAnagrafici = 0 Or StatoDatiAnagrafici = -6 Or StatoDatiAnagrafici = -5 Or StatoDatiAnagrafici = -4 Or StatoDatiAnagrafici = -3 Or StatoDatiAnagrafici = -2) Then
                        '' i dati sono Ok AGGIORNO LA DATA per aver un riferimento per il prossimo scarico sul WH

                        '' se c'è una modifica sui dati di dettaglio forzo le modifiche
                        If StatoDatiAnagrafici <> -2 Then
                            '' faccio qualcosa solo se i dati non sono già confermati sul WH e non sono cambiati
                            ClienteTI = myReader("TI_Clienti_Codice")
                            ClientePdcTI = myReader("TI_Clienti_Codice_Pdc")
                            ClienteTD = myReader("TD_Clienti_Codice")
                            PeriodoTI = myReader("TI_Clienti_Periodo")
                            QueryTD = ""

                            ''  0	Dati Corretti - Da passare a WH  
                            '' -2   Dati Esistenti - NON Modificati                                                                     
                            '' -3	Dati Passati a Warehouse  
                            ''
                            '' ------------------------------------------------------  
                            ''                        vale la pena????
                            '' ------------------------------------------------------ 
                            ''
                            '' -4   Dati Corretti - Da passare a WH   (0) ma con dati pdc variati
                            '' -5   Dati Esistenti - NON Modificati  (-2) ma con dati pdc variati
                            '' -6   Dati Passati a Warehouse         (-3) ma con dati pdc variati
                            ''
                            '' ------------------------------------------------------ 
                            If StatoDatiAnagrafici < -3 Then    '' siamo nella situazione di dati 2.0 variati (indirizzi ecc)
                                '' scrivo lo stato così com'è
                                QueryTD = QueryTD & " update TD_Clienti_20 " & vbCrLf
                                QueryTD = QueryTD & " set TD_Clienti_stato = " & StatoDatiAnagrafici.ToString.Trim & vbCrLf
                                QueryTD = QueryTD & " ,TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & vbCrLf
                            ElseIf StatoDatiAnagrafici = -3 Then                      '' sono già passati sul wh - non li scarico + fino alla prossima variazione
                                '' metto lo stato a -2 
                                QueryTD = QueryTD & " update TD_Clienti_20 set TD_Clienti_stato = -2"                       ' & PeriodoTI.ToString.Trim

                            Else                             '' NON ANCORA passati sul wh - mantengo lo stato 0 per futuro scarico non sincrono alle alaborazioni
                                QueryTD = QueryTD & " update TD_Clienti_20 set TD_Clienti_stato = 0"                        ' & PeriodoTI.ToString.Trim
                            End If
                            '' scrivo COMUNQUE i nuovi dati anagrafici
                            QueryTD = QueryTD & " ,TI_Clienti_Ragione_Sociale = '" & new_Clienti_Ragione_Sociale.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_ISO = '" & new_TI_Clienti_ISO.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_P_Iva = '" & new_TI_Clienti_P_Iva.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_C_Fiscale = '" & new_TI_Clienti_C_Fiscale.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Insegna = '" & new_TI_Clienti_Insegna.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Indirizzo_Pdc = '" & new_TI_Clienti_Indirizzo_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Telefono_Pdc = '" & new_TI_Clienti_Telefono_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Fax_Pdc = '" & new_TI_Clienti_Fax_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_EMail_Pdc = '" & new_TI_Clienti_EMail_Pdc.ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Agente= '" & myReader("TI_Clienti_Agente").ToString.Trim.Replace("'", "''") & "'" & vbCrLf                                        ' field 6

                            QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim
                            QueryTD = QueryTD & " AND "
                            QueryTD = QueryTD & " TI_Clienti_Codice='" & ClienteTI.ToString.Trim
                            QueryTD = QueryTD & "' AND "
                            QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & ClientePdcTI.ToString.Trim
                            QueryTD = QueryTD & "' AND "
                            QueryTD = QueryTD & " TC_Soci_Codice=" & Struttura_socio.SocioID.ToString.Trim
                            QueryTD = QueryTD & " AND "
                            QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                            '
                            'sqlCommand.CommandText = QueryTD
                            'sqlCommand.CommandType = System.Data.CommandType.Text
                            'SqlCommand.ExecuteNonQuery()
                            EseguiComando(QueryTD)
                        End If
                    Else
                        '' ----- NUOVO CLIENTE ----- o cliente con dati angrafici modificati
                        '' fase di ricerca e normalizzazione sul cappario
                        If StatoDatiAnagrafici <> 0 Then
                            CapNew = ""
                            LocalitaNew = ""
                            ProvinciaNew = ""

                            '' Controllo prima la sequenza completa : cap - città - provincia
                            QueryTD = ""
                            QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                            QueryTD = QueryTD & " FROM TC_Cap" & vbCrLf
                            QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice" & vbCrLf
                            QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')" & vbCrLf
                            QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')" & vbCrLf
                            QueryTD = QueryTD & " AND (TC_Province_Codice = '" & myReader.GetSqlString(4).ToString.Trim & "')" & vbCrLf

                            Dim mySelectQueryTD As String = QueryTD
                            Dim myConnectionTD As New SqlConnection '(Session.Item("DNSFULL"))
                            myConnectionTD.ConnectionString = StringaDiConnessione
                            Using myConnectionTD
                                Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                                Dim myReaderTD As SqlDataReader
                                myConnectionTD.Open()
                                myReaderTD = myCommandTD.ExecuteReader()
                                StatoControllo = 0
                                If myReaderTD.HasRows Then                  'ci sono righe
                                    While myReaderTD.Read()
                                        If myReaderTD.IsDBNull(0) = True Then                            '' non ci sono corrispondenze
                                            StatoControllo = 1
                                        Else
                                            StatoControllo = -1
                                            CapNew = myReaderTD.GetValue(3)
                                            LocalitaNew = myReaderTD.GetValue(1).ToString.Trim
                                            ProvinciaNew = myReaderTD.GetValue(2).ToString.Trim
                                        End If
                                    End While
                                Else                   '' i dati non hanno corrispondenza
                                    StatoControllo = 1
                                End If
                                myReaderTD.Close()
                            End Using
                            'myConnectionTD.Close()
                            If StatoControllo = 1 Then
                                ' cerco per località/cap 
                                QueryTD = ""
                                QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " FROM TC_Cap"
                                QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " HAVING (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"
                                QueryTD = QueryTD & " AND (TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "')"

                                Dim myConnectionTD1 As New SqlConnection
                                myConnectionTD1.ConnectionString = StringaDiConnessione
                                Using myConnectionTD1
                                    Dim mySelectQueryTD1 As String = QueryTD
                                    Dim myCommandTD1 As New SqlCommand(mySelectQueryTD1, myConnectionTD1)
                                    Dim myReaderTD1 As SqlDataReader
                                    myConnectionTD1.Open()
                                    myReaderTD1 = myCommandTD1.ExecuteReader()
                                    If myReaderTD1.HasRows Then                    'ci sono righe
                                        While myReaderTD1.Read()
                                            If myReaderTD1.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                                StatoControllo = 2
                                            Else
                                                StatoControllo = -2
                                                CapNew = myReaderTD1("TC_Cap_Codice")
                                                LocalitaNew = myReaderTD1("TC_Cap_Localita")
                                                ProvinciaNew = myReaderTD1("TC_Province_Codice")
                                            End If
                                        End While
                                    Else                         '' i dati non hanno corrispondenza
                                        StatoControllo = 2
                                    End If
                                    myReaderTD1.Close()
                                End Using
                            End If ' If StatoControllo = 1 Then

                            If StatoControllo = 2 Then
                                ' cerco per località
                                QueryTD = ""
                                QueryTD = QueryTD & " SELECT COUNT(*) AS Quanti, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " FROM TC_Cap"
                                QueryTD = QueryTD & " GROUP BY TC_Cap_Localita, TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                QueryTD = QueryTD & " HAVING "
                                QueryTD = QueryTD & " (TC_Cap_Localita = '" & Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''") & "')"

                                Dim myConnectionTD2 As New SqlConnection
                                myConnectionTD2.ConnectionString = StringaDiConnessione
                                Using myConnectionTD2
                                    Dim mySelectQueryTD2 As String = QueryTD
                                    Dim myCommandTD2 As New SqlCommand(mySelectQueryTD2, myConnectionTD2)
                                    Dim myReaderTD2 As SqlDataReader
                                    myConnectionTD2.Open()
                                    myReaderTD2 = myCommandTD2.ExecuteReader()
                                    If myReaderTD2.HasRows Then                    'ci sono righe
                                        While myReaderTD2.Read()
                                            If myReaderTD2.IsDBNull(0) = True Then                              '' non ci sono corrispondenze
                                                StatoControllo = 3
                                            Else
                                                StatoControllo = -3
                                                CapNew = myReaderTD2("TC_Cap_Codice")
                                                LocalitaNew = myReaderTD2("TC_Cap_Localita")
                                                ProvinciaNew = myReaderTD2("TC_Province_Codice")
                                            End If
                                        End While
                                    Else                         '' i dati non hanno corrispondenza
                                        StatoControllo = 3
                                    End If
                                    myReaderTD2.Close()
                                End Using
                            End If ' If StatoControllo = 2 Then
                            If StatoControllo = 3 Then
                                ' cerco per CAP e parziale Localita (like) 
                                campolike = Replace(myReader.GetSqlString(3).ToString.Trim, "'", "''")                       ' apice
                                If campolike = Nothing Then
                                    StatoControllo = 4
                                Else
                                    campolike = campolike.ToUpper
                                    campolike = campolike.Replace("/", " ")                            '' slash
                                    campolike = campolike.Replace("\", " ")                            '' backslash
                                    campolike = campolike.Replace("-", " ")                            '' trattino
                                    'If Left(campolike.ToUpper, 2) = "S." Then                           '' scarto le abbreviazioni iniziali con s.
                                    If campolike.ToUpper.StartsWith("S.") Then                           '' scarto le abbreviazioni iniziali con s.
                                        'campolike = "%" & Trim(Mid(campolike, 3))
                                        campolike = "%" & campolike.Substring(2).Trim
                                    End If
                                    campolike = campolike.Replace("S.", " ")                           '' S. ALL'INTERNO DEL NOME
                                    campolike = campolike.Replace("  ", " ")                           '' doppi spazi
                                    'If InStr(campolike, " ") > 0 Then
                                    '    If InStr(campolike, " ") <= 4 Then
                                    '        If InStr(InStr(campolike, " ") + 1, campolike, " ") > 0 Then
                                    '            campolike = Left(campolike, InStr(InStr(campolike, " ") + 1, campolike, " ") - 1)
                                    '        End If
                                    '    Else
                                    '        campolike = Left(campolike, InStr(campolike, " ") - 1)
                                    '    End If
                                    'End If
                                    If campolike.Contains(" ") Then
                                        If campolike.IndexOf(" ") <= 3 Then
                                            If campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) > 0 Then
                                                campolike = campolike.Substring(0, campolike.IndexOf(" ", campolike.IndexOf(" ") + 1) - 1).Trim
                                            End If
                                        Else
                                            campolike = campolike.Substring(0, campolike.IndexOf(" ")).Trim
                                        End If
                                    End If
                                    campolike = campolike.Replace("'", "''")
                                    QueryTD = ""
                                    QueryTD = QueryTD & " SELECT DISTINCT 1 as Quanti,TC_Cap_Localita, TC_Province_Codice, TC_Cap_Codice"
                                    QueryTD = QueryTD & " FROM TC_Cap"
                                    QueryTD = QueryTD & " Where "
                                    QueryTD = QueryTD & " TC_Cap_Codice = '" & myReader.GetSqlString(2).ToString.Trim & "' AND TC_Cap_Localita like '" & campolike & "%'"

                                    Dim myConnectionTD3 As New SqlConnection
                                    myConnectionTD3.ConnectionString = StringaDiConnessione
                                    Using myConnectionTD3
                                        Dim mySelectQueryTD3 As String = QueryTD
                                        Dim myCommandTD3 As New SqlCommand(mySelectQueryTD3, myConnectionTD3)
                                        Dim myReaderTD3 As SqlDataReader
                                        myConnectionTD3.Open()
                                        myReaderTD3 = myCommandTD3.ExecuteReader()
                                        If myReaderTD3.HasRows Then                          'ci sono righe
                                            While myReaderTD3.Read()
                                                If myReaderTD3.IsDBNull(0) = True Then                                 '' non ci sono corrispondenze
                                                    StatoControllo = 4
                                                Else
                                                    StatoControllo = -4
                                                    CapNew = myReaderTD3("TC_Cap_Codice")
                                                    LocalitaNew = myReaderTD3("TC_Cap_Localita")
                                                    ProvinciaNew = myReaderTD3("TC_Province_Codice")
                                                End If
                                            End While
                                        Else                            '' i dati non hanno corrispondenza
                                            StatoControllo = 4
                                        End If
                                    End Using
                                End If
                            End If 'If StatoControllo = 3 Then
                            ''                    myConnectionTD.Close()
                        End If 'If StatoDatiAnagrafici <> 0 Then


                        ' verifico l'esistenza del cliente sulla tabella TD_Clienti
                        Dim ClienteNotExist_TD_Clienti = CheckClienteNotExist(myReader("TI_Clienti_Codice").ToString.Trim, Struttura_socio)

                        '''''''''''''''''''
                        '' salvo i dati su TD                     
                        '''''''''''''''''''

                        'If StatoControllo < 0 Then  '' i dati sono stati trovati 
                        'End If

                        ' dati per insert/update letti da ti
                        PeriodoTI = myReader("TI_Clienti_Periodo")
                        ''ClienteTI = myReader.GetValue(1)
                        ClienteTI = myReader("TI_Clienti_Codice")
                        ClientePdcTI = myReader("TI_Clienti_Codice_Pdc")
                        CapTI = myReader("TI_Clienti_Cap")
                        LocalitaTI = myReader("TI_Clienti_Localita")
                        ProvinciaTI = myReader("TI_Clienti_Provincia")
                        CategoriaTI = myReader("TI_Clienti_Categoria")
                        AgenteTI = myReader("TI_Clienti_Agente")
                        '''''''''''''''''''''
                        ' fase di verifica della categoria merceologica del cliente
                        '''''''''''''''''''''
                        If StatoCategoria <> 0 Then             ' solo se lo stato è cambiato
                            If IsDBNull(myReader("TI_Clienti_Categoria")) Then
                                StatoCategoria = 1000
                                CategoriaNew = "0"
                            Else
                                If myReader("TI_Clienti_Categoria").ToString.Trim = "" Then
                                    StatoCategoria = 1000
                                    CategoriaNew = "0"
                                Else
                                    '' testato errore di assegnazione 
                                    CategoriaNew = VerificaCategoria(myReader("TI_Clienti_Categoria").ToString.Trim, Struttura_socio, StatoCategoria, StatoDatiAnagrafici)

                                End If
                            End If
                        Else
                            CategoriaNew = myReader("TD_Clienti_Categoria").ToString.Trim
                        End If
                        '' compongo lo stato 

                        If StatoDatiAnagrafici = -1 Then                '' devo andare in insert   '
                            '' incremento la chiave numero interno cliente x socio
                            Select Case StatoControllo                    '' stato dei controlli anagrafici
                                Case -1                      '' dati Verificati e corretti
                                    StatoControllo = 0
                                Case -2                      '' dati Trovati per Cap/Località - assegnata Provincia
                                    StatoControllo = 1
                                Case -3                      '' dati Trovati per Località - assegnata Provincia/cap
                                    StatoControllo = 1
                                Case -4                      '' dati dedotti per like Località e CAP 
                                    StatoControllo = 1
                                Case 0                       '' dati ok
                                    StatoControllo = 0
                                Case Else                       '' ci sono errori '' setto valore 3 per nuovi
                                    StatoControllo = 3                          'StatoControllo + 5
                            End Select

                            '' faccio la insert su td_clienti_20
                            UltimoNumeroCliente += 1
                            QueryTD = ""
                            QueryTD = QueryTD & " INSERT INTO TD_Clienti_20" & vbCrLf
                            QueryTD = QueryTD & " (TC_Soci_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Codice_Pdc, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Periodo, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Cap, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Localita, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Provincia, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Categoria, " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Agente, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Cap, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Localita, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Provincia, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Categoria, " & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Stato" & vbCrLf
                            '
                            QueryTD = QueryTD & " ,TI_Clienti_Ragione_Sociale" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_ISO" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_P_IVA" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_C_Fiscale" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Codice_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Insegna" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Indirizzo_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Telefono_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_Fax_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TI_Clienti_EMail_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Ragione_Sociale" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_ISO" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_P_IVA" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_C_Fiscale" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Insegna" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Indirizzo_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Telefono_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_Fax_Pdc" & vbCrLf
                            QueryTD = QueryTD & " ,TD_Clienti_EMail_Pdc)" & vbCrLf


                            QueryTD = QueryTD & " VALUES("
                            QueryTD = QueryTD & CodiceSocio.PadLeft(3, "0") & "," & vbCrLf
                            QueryTD = QueryTD & Struttura_socio.PoloID.ToString.Trim & "," & vbCrLf
                            If ClienteNotExist_TD_Clienti = 0 Then
                                QueryTD = QueryTD & "" & UltimoNumeroCliente.ToString & " ," & vbCrLf
                            Else
                                QueryTD = QueryTD & "" & ClienteNotExist_TD_Clienti.ToString & " ," & vbCrLf
                            End If

                            QueryTD = QueryTD & "" & UltimoNumeroCliente.ToString & " ," & vbCrLf
                            QueryTD = QueryTD & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & "'" & ClienteTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & CapTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & Replace(LocalitaTI, "'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & ProvinciaTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & CategoriaTI.Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & Replace(AgenteTI.Trim, "'", "''") & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & CapNew.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & "'" & ProvinciaNew.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " " & CategoriaNew.ToString.Trim & " ," & vbCrLf

                            QueryTD = QueryTD & " " & (StatoControllo + StatoCategoria).ToString.Trim & "," & vbCrLf
                            '' nuovi campi
                            '' TI_xxx
                            QueryTD = QueryTD & "'" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Codice_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'," & vbCrLf
                            '' TD_xx
                            QueryTD = QueryTD & "'" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & "'" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'" & vbCrLf
                            QueryTD = QueryTD & " )" & vbCrLf

                        Else                '' aggiorno i dati esistenti
                            Select Case StatoControllo                    '' stato dei controlli anagrafici
                                Case -1                      '' dati Verificati e corretti
                                    StatoControllo = 0
                                Case -2                      '' dati Trovati per Cap/Località - assegnata Provincia
                                    StatoControllo = 2
                                Case -3                      '' dati Trovati per Località - assegnata Provincia/cap
                                    StatoControllo = 2
                                Case -4                      '' dati dedotti per like Località e CAP 
                                    StatoControllo = 2
                                Case 0                       '' dati ok
                                    StatoControllo = 0
                                Case Else                       '' ci sono errori '' setto valore 4
                                    StatoControllo = 4                          'StatoControllo + 5
                            End Select
                            '' dati precedenti per confronto e definizione stato
                            CapTD = myReader("TD_Clienti_Cap")
                            LocalitaTD = myReader("TD_Clienti_Localita")
                            ProvinciaTD = myReader("TD_Clienti_Provincia")
                            CategoriaTD = myReader("TD_Clienti_Categoria")
                            '
                            ClienteTD = myReader("TD_Clienti_Codice")                   '' chiave di aggiornamento


                            '****************************************************************************
                            ' con l'avvento di SmartHoreca NIN gestisco più le td 1.0
                            '****************************************************************************
                            'If ClienteNotExist_TD_Clienti = 0 Then
                            '    '' faccio la update sulla td 1.0 solo se il codice ti_cliente non esiste su TD_clienti
                            '    QueryTD = ""
                            '    QueryTD = QueryTD & " update TD_Clienti set "
                            '    QueryTD = QueryTD & " TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & ","
                            '    QueryTD = QueryTD & " TI_Clienti_Codice = " & "'" & ClienteTI.Trim & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Cap = " & "'" & CapTI.Trim & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Localita = " & "'" & Trim(Replace(LocalitaTI, "'", "''")) & "',"
                            '    QueryTD = QueryTD & " TI_Clienti_Provincia = " & "'" & ProvinciaTI.Trim & "',"
                            '    ' Inserire qui la categoria!!!
                            '    QueryTD = QueryTD & " TI_Clienti_Categoria = " & "'" & CategoriaTI.Trim & "',"
                            '    ' La modifica serve per la gestione del cambiamento di categoria di un cliente?
                            '    ' ****************************
                            '    QueryTD = QueryTD & " TI_Clienti_Agente = " & " '" & Replace(AgenteTI.Trim, "'", "''") & "' ,"
                            '    If StatoControllo <> 0 Then
                            '        QueryTD = QueryTD & " TD_Clienti_Cap = " & "'" & CapNew.Trim & "',"
                            '        QueryTD = QueryTD & " TD_Clienti_Localita = " & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "',"
                            '        QueryTD = QueryTD & " TD_Clienti_Provincia = " & "'" & ProvinciaNew.Trim & "',"
                            '    End If
                            '    QueryTD = QueryTD & " TD_Clienti_Categoria = " & " " & CategoriaNew.ToString.Trim & " ,"
                            '    QueryTD = QueryTD & " TD_Clienti_Stato = " & " " & (StatoControllo + StatoCategoria).ToString.Trim
                            '    QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim
                            '    QueryTD = QueryTD & " AND "
                            '    QueryTD = QueryTD & " TI_Clienti_Codice = '" & ClienteTI.ToString.Trim
                            '    QueryTD = QueryTD & "' AND "
                            '    QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0")
                            '    QueryTD = QueryTD & " AND "
                            '    QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                            '    EseguiComando(QueryTD)
                            'End If
                            '****************************************************************************
                            QueryTD = ""
                            QueryTD = QueryTD & " update TD_Clienti_20 set " & vbCrLf
                            QueryTD = QueryTD & " TD_CLienti_periodo = " & PeriodoTI.ToString.Trim & "," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice = " & "'" & ClienteTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Cap = " & "'" & CapTI.Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Localita = " & "'" & Trim(Replace(LocalitaTI, "'", "''")) & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Provincia = " & "'" & ProvinciaTI.Trim & "'," & vbCrLf
                            ' Inserire qui la categoria!!!
                            QueryTD = QueryTD & " TI_Clienti_Categoria = " & "'" & CategoriaTI.Trim & "'," & vbCrLf
                            ' La modifica serve per la gestione del cambiamento di categoria di un cliente?
                            ' ****************************
                            QueryTD = QueryTD & " TI_Clienti_Agente = " & " '" & Replace(AgenteTI.Trim, "'", "''") & "' ," & vbCrLf
                            If StatoControllo <> 0 Then
                                QueryTD = QueryTD & " TD_Clienti_Cap = " & "'" & CapNew.Trim & "'," & vbCrLf
                                QueryTD = QueryTD & " TD_Clienti_Localita = " & "'" & Trim(Replace(LocalitaNew, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TD_Clienti_Provincia = " & "'" & ProvinciaNew.Trim & "'," & vbCrLf
                            End If
                            QueryTD = QueryTD & " TD_Clienti_Categoria = " & " " & CategoriaNew.ToString.Trim & " ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Stato = " & " " & (StatoControllo + StatoCategoria).ToString.Trim & " ," & vbCrLf

                            '' nuovi campi
                            QueryTD = QueryTD & " TI_Clienti_Ragione_Sociale='" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_ISO='" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_P_IVA='" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_C_Fiscale='" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & new_TI_Clienti_Codice_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Insegna='" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Indirizzo_Pdc='" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Telefono_Pdc='" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Fax_Pdc='" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_EMail_Pdc='" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'," & vbCrLf

                            QueryTD = QueryTD & " TD_Clienti_Ragione_Sociale='" & new_Clienti_Ragione_Sociale.Replace("'", "''").Trim & "'," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_ISO='" & new_TI_Clienti_ISO.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_P_IVA='" & new_TI_Clienti_P_Iva.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_C_Fiscale='" & new_TI_Clienti_C_Fiscale.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Insegna='" & new_TI_Clienti_Insegna.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Indirizzo_Pdc='" & new_TI_Clienti_Indirizzo_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Telefono_Pdc='" & new_TI_Clienti_Telefono_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_Fax_Pdc='" & new_TI_Clienti_Fax_Pdc.Replace("'", "''").Trim & "' ," & vbCrLf
                            QueryTD = QueryTD & " TD_Clienti_EMail_Pdc='" & new_TI_Clienti_EMail_Pdc.Replace("'", "''").Trim & "'" & vbCrLf

                            QueryTD = QueryTD & " Where TD_Clienti_Codice=" & ClienteTD.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice = '" & ClienteTI.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & "' AND " & vbCrLf
                            QueryTD = QueryTD & " TI_Clienti_Codice_Pdc='" & ClientePdcTI.ToString.Trim & vbCrLf
                            QueryTD = QueryTD & "' AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0") & vbCrLf
                            QueryTD = QueryTD & " AND " & vbCrLf
                            QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                        End If
                        'SqlCommand.CommandText = QueryTD
                        'SqlCommand.CommandType = System.Data.CommandType.Text
                        'SqlCommand.ExecuteNonQuery()
                        EseguiComando(QueryTD)
                    End If
                End While
                ' always call Close when done reading.
                myReader.Close()
            End Using
            '  myConnection.Close()
            GiraClienti_Flussi = 0
            ''imposto a 10 lo stato per i clienti
            'If SettaStatoFlussi(1, 10) = 0 Then
            '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO CLIENTI - OK"
            'Else
            '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO CLIENTI - ERRORE"
            '    If mTipoElaborazione = 1 Then
            '        GiraClienti_Flussi = 999
            '    End If
            'End If

            SettaStatoFlussi(1, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)

            Application.DoEvents()
            If VerificaAbilitazioneFase("4, 5", mIDSocio, Struttura_socio.PoloID, mDataPeriodo) = 30 Or VerificaAbilitazioneFase("2, 4, 5", mIDSocio, Struttura_socio.PoloID, mDataPeriodo) = 20 Then         '' se i tre flussi primari sono a 10 setto anche acq e ven a 10 
                '' ok anse se i forniori non sono allineati
                Call SettaStatoFlussi(4, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)
                Call SettaStatoFlussi(5, 10, mIDSocio, Struttura_socio.PoloID, mDataPeriodo)
            End If
            Application.DoEvents()



uscita:
            'lblstato100.Visible = True
            'cn.Close()
            Exit Function
            ' 
GiraClienti_Errore:
        Catch ex As Exception
            '' se c'è un errore ritorno il codice
            GiraClienti_Flussi = Err.Number
            'lblstato100.Text = Err.Description
        End Try

        'Resume uscita
    End Function
    Public Shared Function CaricaDefaultSocio(ByRef Struttura As Globale_SH.Str_Socio, ByVal socio As String) As Boolean
        CaricaDefaultSocio = True
        '' settembre 2018 - aggiunto campo TC_Soci_SuperUser_Attivi

        Dim strSql As String = "SELECT TC_Soci_Codice," &
                    "TC_Soci_Polo, " &
                    "TC_Soci_Tipo_Categoria_Cliente, " &
                    "TC_Soci_Solo_Clienti_Attivi," &
                    "TC_Soci_Solo_Articoli_Attivi," &
                    "TC_Soci_Solo_Fornitori_Attivi, " &
                    "TC_SOCI_CORRETTO_QXC, " &
                    "TC_SOCI_CORRETTA_CAPACITA, TC_Soci_Fattore_Conversione, " &
                    "TC_Soci_WH_20, TC_Soci_Fattore_Conversione_Listino,  " &
                    "isnull(TC_Soci_SH_Last_Clienti_Storico,'2010-12-31 12:00:00') as TC_Soci_SH_Last_Clienti_Storico" &
                    ",TC_Soci_SuperUser_Attivi" &
                    ",isnull(TC_Soci_SH_Last_Articoli_Storico,'2010-12-31 12:00:00') as TC_Soci_SH_Last_Articoli_Storico" &
                    ",isnull(TC_Soci_SH_Last_Id_Consegna,'0') as TC_Soci_SH_Last_Id_Consegna" &
                    ",isnull(TC_Soci_SH_Last_doc_trasporto_data,'2010-12-31 12:00:00') as TC_Soci_SH_Last_doc_trasporto_data" &
                    ",isnull(TC_Soci_SH_Last_data_consegna,'2010-12-31 12:00:00') as TC_Soci_SH_Last_data_consegna" &
                    " FROM TC_Soci where TC_Soci_Codice=" & socio.ToString.Trim

        Dim cnn2 As New SqlClient.SqlConnection
        Dim rs As SqlClient.SqlDataReader ' SQLite.SQLiteDataReader
        Dim rsCommand As New SqlClient.SqlCommand

        cnn2.ConnectionString = StringaDiConnessione
        Using cnn2
            cnn2.ConnectionString = StringaDiConnessione
            cnn2.Open()
            rsCommand.Connection = cnn2

            rsCommand.CommandText = strSql
            Try
                rs = rsCommand.ExecuteReader()
                While rs.Read()
                    Struttura.SocioID = rs("TC_Soci_Codice").ToString.Trim
                    Struttura.PoloID = rs("TC_Soci_Polo").ToString.Trim
                    ' Struttura.CodificaClientela = rs("TC_Soci_Tipo_Categoria_Cliente").ToString.Trim
                    Struttura.CodificaClientela = rs("TC_Soci_Tipo_Categoria_Cliente").ToString.Trim
                    Struttura.FlagClientiAttivi = rs("TC_Soci_Solo_Clienti_Attivi").ToString.Trim
                    Struttura.FlagFornitoriAttivi = rs("TC_Soci_Solo_Fornitori_Attivi").ToString.Trim
                    Struttura.FlagArticoliAttivi = rs("TC_Soci_Solo_Articoli_Attivi").ToString.Trim
                    Struttura.FattoreConversione = rs("TC_Soci_Fattore_Conversione").ToString.Trim
                    Struttura.FattoreConversioneListino = rs("TC_Soci_Fattore_Conversione_listino").ToString.Trim
                    Struttura.Flag_WH_20 = rs("TC_Soci_WH_20").ToString.Trim
                    '' usato per dettaglio articoli




                    If rs("TC_SOCI_CORRETTO_QXC") = 0 Then
                        Struttura.CorrettoQxC = False
                    Else
                        Struttura.CorrettoQxC = True
                    End If
                    If rs("TC_SOCI_CORRETTA_CAPACITA") = 0 Then
                        Struttura.CorrettaCapacita = False
                    Else
                        Struttura.CorrettaCapacita = True
                    End If
                    Struttura.Last_Elab_Clienti_Storico = CType(rs("TC_Soci_SH_Last_Clienti_Storico").ToString, DateTime)
                    ''settembre 2018
                    Struttura.TC_Soci_SuperUser_Attivi = rs("TC_Soci_SuperUser_Attivi").ToString
                    '' maggio 2019
                    Struttura.Last_Elab_Articoli_Storico = CType(rs("TC_Soci_SH_Last_Articoli_Storico").ToString, DateTime)
                    Struttura.Last_Id_Consegna = rs("TC_Soci_SH_Last_Id_Consegna").ToString
                    Struttura.Last_data_consegna = rs("TC_Soci_SH_Last_data_consegna").ToString
                    Struttura.Last_doc_trasporto_data = rs("TC_Soci_SH_Last_doc_trasporto_data").ToString
                End While
                rs.Close()
            Catch ex As Exception
                CaricaDefaultSocio = False
                MsgBox(ex.Message, MsgBoxStyle.Critical)
            End Try

        End Using
    End Function
    Shared Function CheckClienteNotExist(ByVal codice As String, ByVal struttura_socio As Globale_SH.Str_Socio) As Integer
        Try

            Dim strSQL As String = Nothing
            'strSQL = "SELECT COUNT(*) AS Expr1 FROM TD_Clienti WHERE " & vbCrLf
            strSQL = "SELECT TD_Clienti_Codice FROM TD_Clienti_20 WHERE " & vbCrLf
            strSQL = strSQL & " TC_Soci_Codice = " & struttura_socio.SocioID.ToString.Trim & vbCrLf
            strSQL = strSQL & " AND TC_Soci_Polo = " & struttura_socio.PoloID.ToString.Trim & vbCrLf
            strSQL = strSQL & " AND TI_Clienti_Codice = '" & codice.Trim & "'" & vbCrLf
            strSQL = strSQL & " AND TI_Clienti_Codice_pdc = '" & codice.Trim & "'" & vbCrLf
            'CheckClienteNotExist = (EseguiComandoScalar(strSQL) = 0)
            CheckClienteNotExist = (EseguiComandoScalar(strSQL))
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Function
    Shared Function CheckClienteFatturazioneNotExist(ByVal codice As String, ByVal SocioID As String, ByVal PoloID As String) As Integer
        Try

            Dim strSQL As String = Nothing

            strSQL = "SELECT top(1) tc_soci_codice FROM TW_fatturazione WHERE " & vbCrLf
            strSQL = strSQL & " TC_Soci_Codice = " & SocioID.ToString.Trim & vbCrLf
            strSQL = strSQL & " AND TC_Soci_Polo = " & PoloID.ToString.Trim & vbCrLf
            strSQL = strSQL & " AND TI_Clienti_Codice = '" & codice.Trim & "'" & vbCrLf
            'CheckClienteNotExist = (EseguiComandoScalar(strSQL) = 0)
            CheckClienteFatturazioneNotExist = (EseguiComandoScalar(strSQL))
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Function

    Shared Function VerificaCategoria(ByVal CategoriaTI As String, ByVal struttura_socio As Globale_SH.Str_Socio, ByRef StatoCategoria As Integer, ByVal StatoDatiAnagrafici As Integer) As String
        VerificaCategoria = CategoriaTI
        If struttura_socio.CodificaClientela.ToString.Trim = "2" Then                   ' codifica CDA
            ' non devo fare nulla, assegno alla variabile di scrittura il valore letto da TI
            ''CategoriaNew = myReader("TI_Clienti_Categoria")
            StatoCategoria = 0

            '' il controllo successivo viene già fatto al di fuori della funzione

            'If IsDBNull(myReader(5)) Then   '' non è arrivato un codice valido
            '    StatoCategoria = 44
            'Else
            '    If myReader(5).ToString.Trim = 0 Then
            '        StatoCategoria = 44
            '    End If
            'End If
            'rtrim(ltrim(CAST(TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice as varchar(12))))
            'Dim QueryTD As String = "SELECT COUNT(*) FROM  TC_Sub_Categoria_Clienti where  TC_Sub_Categoria_Codice = " & CategoriaTI
            Dim QueryTD As String = ""
            '' facci la query solo se il campo è numerico, se è alfa ritorno errore perchè il valore non è accettabile per la codifica CDA
            If IsNumeric(CategoriaTI.Trim) Then
                QueryTD = "SELECT COUNT(*) FROM  TC_Sub_Categoria_Clienti where  TC_Sub_Categoria_Codice = " & CategoriaTI

                If EseguiComandoScalar(QueryTD) = 0 Then
                    '' non trovo la corrispondenza
                    '' errore
                    StatoCategoria = 1000
                    '' CategoriaNew = "0"
                    VerificaCategoria = "0"
                Else
                    VerificaCategoria = CategoriaTI
                End If
            Else
                ''QueryTD = "SELECT COUNT(*) FROM  TC_Sub_Categoria_Clienti where  rtrim(ltrim(CAST(TC_Sub_Categoria_Codice as varchar(12)))) = '" & CategoriaTI.Trim & "'"
                StatoCategoria = 1000
                VerificaCategoria = "0"
            End If
        ElseIf struttura_socio.CodificaClientela.ToString.Trim = "1" Then                   ' codifica manuale
            '' devo verificare se i dati sono cambiati rispetto al giro precedente (solo se il cliente esisteva già)
            If StatoDatiAnagrafici <> -1 Then
                StatoCategoria = 10
                '' CategoriaNew = "0"
            Else                          '' caricamento Manuale su nuovo record cliente
                StatoCategoria = 20
                '' CategoriaNew = "0"
            End If
            '' StatoCategoria = 10
            VerificaCategoria = "0"
        ElseIf struttura_socio.CodificaClientela.ToString.Trim = "0" Then                   ' codifica da db
            '' devo verificare se ci sono dati per la categoria del  cliente sulla tabella relativa
            Dim QueryTD As String = ""
            QueryTD = QueryTD & " SELECT TC_Soci_Codice,TC_Soci_Polo,TI_Clienti_Categoria,TC_Sub_Categoria_Codice "
            QueryTD = QueryTD & " FROM TD_Categorie_Clienti"
            QueryTD = QueryTD & " WHERE "
            QueryTD = QueryTD & " TC_Soci_Codice = " & struttura_socio.SocioID.ToString.Trim
            QueryTD = QueryTD & " AND "
            QueryTD = QueryTD & " TI_Clienti_Categoria = '" & CategoriaTI.ToString.Trim & "'"


            Dim myConnectionTD As New SqlConnection
            myConnectionTD.ConnectionString = StringaDiConnessione
            Using myConnectionTD
                Dim mySelectQueryTD As String = QueryTD
                Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                Dim myReaderTD As SqlDataReader
                myConnectionTD.Open()
                myReaderTD = myCommandTD.ExecuteReader()
                ''StatoControlloCategoria = 0
                If myReaderTD.HasRows Then                     'ci sono righe
                    If StatoDatiAnagrafici = -1 Then                             '' su nuova anagrafica
                        StatoCategoria = 0
                    Else
                        StatoCategoria = 0
                    End If
                    While myReaderTD.Read()
                        VerificaCategoria = Trim(Str(myReaderTD.GetValue(3)))
                    End While
                Else                         '' i dati non hanno corrispondenza
                    If StatoDatiAnagrafici = -1 Then                             '' su nuova anagrafica
                        StatoCategoria = 1000
                    Else
                        StatoCategoria = 1000
                    End If
                    ''StatoCategoria = 40
                    VerificaCategoria = "0"
                End If
                myReaderTD.Close()
            End Using


        End If
    End Function
    
    Public Shared Function EseguiComando(ByVal sql As String, Optional ByVal sender As Object = Nothing) As Boolean
        EseguiComando = True
        Using connessione As New SqlClient.SqlConnection(StringaDiConnessione) ' SQLite.SQLiteConnection(StringaDiConnessione)
            Dim command As New SqlClient.SqlCommand ' SQLite.SQLiteConnection 'New SqlClient.SqlCommand()
            Dim transaction As SqlClient.SqlTransaction ' SQLite.SQLiteTransaction ' OleDbTransaction
            ' Set the Connection to the newSQLite.SQLiteConnection.
            command.Connection = connessione
            ' Open the connection and execute the transaction.
            connessione.Open()
            transaction = connessione.BeginTransaction(IsolationLevel.ReadCommitted)
            Try

                command.Connection = connessione
                command.Transaction = transaction
                command.CommandText = sql
                command.CommandTimeout = 0 '600 attesa indefinita
                command.ExecuteNonQuery()
                ' Commit the transaction.
                transaction.Commit()
            Catch ex As Exception
                If sender Is Nothing Then
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, "GENERAL")
                Else
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, sender.Text)
                End If
                ' Try to rollback the transaction
                EseguiComando = False
                Try
                    transaction.Rollback()
                Catch
                    ' Do nothing here; transaction is not active.
                End Try
                Exit Function
            End Try
            ' The connection is automatically closed when the
            ' code exits the Using block.
        End Using
    End Function
    Public Shared Function CheckCategoriaAutomatica(ByVal codice As String, ByVal socio As Integer) As Integer
        Try
            '' devo verificare se ci sono dati per la categoria del  cliente sulla tabella relativa
            Dim QueryTD As String = ""
            QueryTD = QueryTD & " SELECT TC_Soci_Codice,TC_Soci_Polo,TI_Clienti_Categoria,TC_Sub_Categoria_Codice "
            QueryTD = QueryTD & " FROM TD_Categorie_Clienti"
            QueryTD = QueryTD & " WHERE "
            QueryTD = QueryTD & " TC_Soci_Codice = " & socio.ToString.Trim
            QueryTD = QueryTD & " AND "
            QueryTD = QueryTD & " TI_Clienti_Categoria = '" & codice.ToString.Trim & "'"


            Dim myConnectionTD As New SqlConnection
            myConnectionTD.ConnectionString = StringaDiConnessione
            Using myConnectionTD
                Dim mySelectQueryTD As String = QueryTD
                Dim myCommandTD As New SqlCommand(mySelectQueryTD, myConnectionTD)
                Dim myReaderTD As SqlDataReader
                myConnectionTD.Open()
                myReaderTD = myCommandTD.ExecuteReader()
                ''StatoControlloCategoria = 0
                If myReaderTD.HasRows Then                     'ci sono righe
                    While myReaderTD.Read()
                        CheckCategoriaAutomatica = myReaderTD("TC_Sub_Categoria_Codice").ToString.Trim
                    End While
                Else                         '' i dati non hanno corrispondenza
                    CheckCategoriaAutomatica = 0
                End If
                myReaderTD.Close()
            End Using

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Function
    Public Shared Function CheckCategoriaCDA(ByVal codice As String) As Integer
        Try


            Dim strSQL As String = Nothing

            strSQL = "SELECT TC_Sub_Categoria_Codice FROM TC_Sub_Categoria_Clienti WHERE " & vbCrLf
            strSQL = strSQL & " rtrim(ltrim(CAST(TC_Sub_Categoria_Codice as varchar(12)))) = '" & codice.Trim & "'" & vbCrLf

            CheckCategoriaCDA = (Globale_SH.EseguiComandoScalar(strSQL))
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Function
    Public Shared Function EseguiComandoScalar(ByVal sql As String, Optional ByVal sender As Object = Nothing) As Integer
        EseguiComandoScalar = -1
        Using connessione As New SqlClient.SqlConnection(StringaDiConnessione) ' SQLite.SQLiteConnection(StringaDiConnessione)
            Dim command As New SqlClient.SqlCommand ' SQLite.SQLiteConnection 'New SqlClient.SqlCommand()
            Dim transaction As SqlClient.SqlTransaction ' SQLite.SQLiteTransaction ' OleDbTransaction
            ' Set the Connection to the newSQLite.SQLiteConnection.
            command.Connection = connessione
            ' Open the connection and execute the transaction.
            connessione.Open()
            transaction = connessione.BeginTransaction(IsolationLevel.ReadCommitted)
            Try

                command.Connection = connessione
                command.Transaction = transaction
                command.CommandText = sql
                command.CommandTimeout = 0 '600 attesa indefinita
                EseguiComandoScalar = command.ExecuteScalar()
                ' Commit the transaction.
                transaction.Commit()
            Catch ex As Exception
                If sender Is Nothing Then
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, "GENERAL")
                Else
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, sender.Text)
                End If

                ' Try to rollback the transaction
                EseguiComandoScalar = False
                Try
                    transaction.Rollback()
                Catch
                    ' Do nothing here; transaction is not active.
                End Try
                Exit Function
            End Try
            ' The connection is automatically closed when the
            ' code exits the Using block.
        End Using
    End Function
    Public Shared Function EseguiComandoScalarNoTransaction(ByVal sql As String, Optional ByVal sender As Object = Nothing) As Integer
        EseguiComandoScalarNoTransaction = -1
        Using connessione As New SqlClient.SqlConnection(StringaDiConnessione) ' SQLite.SQLiteConnection(StringaDiConnessione)
            Dim command As New SqlClient.SqlCommand ' SQLite.SQLiteConnection 'New SqlClient.SqlCommand()
            '     Dim transaction As SqlClient.SqlTransaction ' SQLite.SQLiteTransaction ' OleDbTransaction
            ' Set the Connection to the newSQLite.SQLiteConnection.
            command.Connection = connessione
            ' Open the connection and execute the transaction.
            connessione.Open()
            '''' transaction = connessione.BeginTransaction(IsolationLevel.ReadCommitted)
            Try

                command.Connection = connessione
                '' command.Transaction = transaction
                command.CommandText = sql
                command.CommandTimeout = 0 '600 attesa indefinita
                'Console.Write(sql)
                'Console.Write(vbCrLf)
                EseguiComandoScalarNoTransaction = command.ExecuteScalar()
                ' Commit the transaction.
                ''''  transaction.Commit()
            Catch ex As Exception
                If sender Is Nothing Then
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, "GENERAL")
                Else
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, sender.Text)
                End If

                ' Try to rollback the transaction
                EseguiComandoScalarNoTransaction = False
                'Try
                '    transaction.Rollback()
                'Catch
                '    ' Do nothing here; transaction is not active.
                'End Try
                Exit Function
            End Try
            ' The connection is automatically closed when the
            ' code exits the Using block.
        End Using
    End Function
    Public Shared Function EseguiComandoScalarMultiplo(ByVal sql As String, Optional ByVal sender As Object = Nothing) As String
        EseguiComandoScalarMultiplo = ""
        Dim sqlm() As String = Split(sql, "|")
        Using connessione As New SqlClient.SqlConnection(StringaDiConnessione) ' SQLite.SQLiteConnection(StringaDiConnessione)
            Dim command As New SqlClient.SqlCommand ' SQLite.SQLiteConnection 'New SqlClient.SqlCommand()
            Dim transaction As SqlClient.SqlTransaction ' SQLite.SQLiteTransaction ' OleDbTransaction
            ' Set the Connection to the newSQLite.SQLiteConnection.
            command.Connection = connessione
            ' Open the connection and execute the transaction.
            connessione.Open()
            transaction = connessione.BeginTransaction(IsolationLevel.ReadCommitted)
            Try
                Dim risultato As String = ""
                For i As Integer = 0 To sqlm.Length - 1


                    command.Connection = connessione
                    command.Transaction = transaction
                    command.CommandText = sqlm(i)
                    command.CommandTimeout = 0 '600 attesa indefinita
                    If sqlm(i).ToString.ToUpper = "SELECT @@IDENTITY" Then
                        risultato = command.ExecuteScalar()
                    Else
                        risultato &= "risultato " & i.ToString & " --> " & command.ExecuteScalar()
                    End If

                Next
                ' Commit the transaction.
                transaction.Commit()
                EseguiComandoScalarMultiplo = risultato
            Catch ex As Exception
                If sender Is Nothing Then
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, "GENERAL")
                Else
                    MsgBox(Babelfish("si è verificato l'errore") & " " & ex.Message.ToString & " sul comando : " & vbCrLf & sql.Trim, MsgBoxStyle.Critical, sender.Text)
                End If

                ' Try to rollback the transaction
                EseguiComandoScalarMultiplo = "ERRORE"
                Try
                    transaction.Rollback()
                Catch
                    ' Do nothing here; transaction is not active.
                End Try
                Exit Function
            End Try
            ' The connection is automatically closed when the
            ' code exits the Using block.
        End Using
    End Function
    Public Shared Function SettaStatoFlussi(ByVal TipoFlusso As Integer, ByVal NuovoStato As Integer, ByVal TIDSocio As String, ByVal TIDPolo As String, ByVal Tperiodo As String) As Integer
        '----------------------------------------
        '   TipoFlusso  1 = clienti
        '               2 = fornitori
        '               3 = articoli
        '               4 = Acquisti
        '               5 = vendite 
        '----------------------------------------
        'On Error GoTo SettaStatoFlussi_Errore
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String
        '' connessione
        Dim cn = New SqlConnection
        cn.ConnectionString = StringaDiConnessione
        sqlCommand.Connection = cn
        Using cn

            Try
                cn.Open()
                ''
                sqlstr = "update TC_Flussi Set TC_Flussi_Stato_Flusso=" & NuovoStato.ToString
                sqlstr &= " where "
                sqlstr &= " TC_Soci_Codice=" & TIDSocio.ToString.Trim.PadLeft(3, "0") ' Right("0000" & CodiceSocio, 3)
                sqlstr &= " AND "
                sqlstr &= " TC_Soci_Polo=" & TIDPolo.Trim
                sqlstr &= " AND "
                sqlstr &= " TC_Flussi_Periodo=" & Tperiodo.ToString.Trim
                sqlstr &= " AND "
                sqlstr &= " TC_Flussi_Tipo_Flussi=" & TipoFlusso
                ''
                sqlCommand.CommandText = sqlstr
                sqlCommand.CommandType = System.Data.CommandType.Text
                sqlCommand.ExecuteNonQuery()
                SettaStatoFlussi = 0
            Catch ex As Exception
                SettaStatoFlussi = Err.Number
                MsgBox(ex.Message, MsgBoxStyle.Critical, "Funzione: SettaStatoFlussi")
            End Try
        End Using
        'uscita:
        '        cn.Close()
        '        Exit Function
        '        ' 
        'SettaStatoFlussi_Errore:
        '        '' se c'è un errore ritorno il codice
        '        SettaStatoFlussi = Err.Number
        '        Resume uscita

    End Function
    Public Shared Function VerificaAbilitazioneFase(ByVal tipidanontestare As String, ByVal TIDSocio As String, ByVal TIDPolo As String, ByVal Tperiodo As String) As Integer
        '' il parametro indica i flussi da non considerare nel controllo nel formato nn, nn, nn
        '' se tutti i flussi sono da verificare passare come parametro uno zero "0"
        Dim sqlstr As String
        sqlstr = ""
        sqlstr &= " SELECT     TC_Soci.TC_Soci_Codice AS Socio, SUM(TC_Flussi.TC_Flussi_Stato_Flusso) AS Stato"
        sqlstr &= " FROM         TC_Soci INNER JOIN"
        sqlstr &= " TC_Flussi ON TC_Soci.TC_Soci_Codice = TC_Flussi.TC_Soci_Codice AND TC_Soci.TC_Soci_Polo = TC_Flussi.TC_Soci_Polo"
        sqlstr &= " WHERE     (TC_Soci.TC_Soci_Codice = " & TIDSocio.ToString.Trim.PadLeft(3, "0") & ") AND "
        sqlstr &= " (TC_Flussi.TC_Flussi_Periodo = " & Tperiodo.ToString.Trim & ")  AND "
        sqlstr &= " (NOT (TC_Flussi.TC_Flussi_Tipo_Flussi IN (" & tipidanontestare & ")))"
        sqlstr &= " GROUP BY TC_Soci.TC_Soci_Codice"


        Dim Conn As New SqlClient.SqlConnection
        Conn.ConnectionString = StringaDiConnessione

        Dim rsCommand As New SqlClient.SqlCommand
        Dim rs As SqlClient.SqlDataReader
        Using Conn
            Conn.Open()
            Try
                rsCommand.CommandText = sqlstr
                rsCommand.Connection = Conn
                rs = rsCommand.ExecuteReader()
                If rs.HasRows Then  'ci sono righe
                    While rs.Read()
                        If rs.IsDBNull(0) = True Then     '' non ci sono corrispondenze
                            VerificaAbilitazioneFase = 999
                        Else
                            VerificaAbilitazioneFase = rs.GetValue(1)
                        End If
                    End While
                Else
                    VerificaAbilitazioneFase = 999
                End If
                rs.Close()
            Catch ex As Exception

            End Try

        End Using

    End Function
    Public Shared Function CercaUltimo(ByVal Quale As String) As Object

        Dim sql As String = ""
        Dim codice As String = ""
        If Quale.Contains("|") Then
            codice = Quale.Substring(InStr(Quale, "|"))
            Quale = Quale.Substring(0, InStr(Quale, "|") - 1)
        End If



        Select Case UCase(Quale)
            'TC_Articoli_Codice
            Case "SEGNALA_ARTICOLO"
                sql = "SELECT max(Sh_data_Segnalazione) FROM SH_Segnalazione_Immagini where tc_soci_codice = " & codice
            Case "LOG_SH"
                sql = "SELECT max(TC_Log_ID) FROM TC_Log_Elaborazione_SH "
            Case "ARTICOLO"
                sql = "SELECT max(TC_Articoli_Codice) FROM TC_Articoli "
            Case "NOMECOMMERCIALE"
                sql = "SELECT max(TC_Nomi_Commerciali_Codice) FROM TC_Nomi_Commerciali "
            Case "MARCHE"
                sql = "SELECT max(TC_Marche_Codice) FROM TC_Marche "
            Case "NAZIONI"
                sql = "SELECT max(TC_Nazioni_Codice) FROM TC_Nazioni "
            Case "CONFEZIONAMENTO"
                sql = "SELECT max(TC_Confezionamento_Codice) FROM TC_Confezionamento "
            Case "CATEGORIEMERCEOLOGICHE"
                sql = "SELECT max(TC_Categorie_Merceologiche_Codice) FROM TC_Categorie_Merceologiche "
            Case "CATEGORIACLIENTI"
                sql = "SELECT max(TC_Categoria_Codice) FROM TC_Categoria_Clienti "
            Case "AREEGEOGRAFICHE"
                sql = "SELECT max(TC_Aree_Geografiche_Codice) FROM TC_Aree_Geografiche "
            Case "UNITAMISURA"
                sql = "SELECT max(TC_Unita_Misura_Codice) FROM TC_Unita_Misura "
            Case "REGIONI"
                sql = "SELECT max(TC_Regioni_Codice) FROM TC_Regioni "
            Case "GUSTI"
                sql = "SELECT max(TC_Gusti_Codice) FROM TC_Gusti "
            Case "DETTAGLIMERCEOLOGICI"
                sql = "SELECT max(TC_Dettagli_Merceologici_Codice) FROM TC_Dettagli_Merceologici "
            Case "FORNITORI"
                sql = "SELECT max(TC_Fornitori_Codice) FROM TC_Fornitori "
        End Select
        'Dim crs As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand
        'Dim LivelloAbilitazione As Integer
        Dim cnnx As New SqlClient.SqlConnection
        Using cnnx
            cnnx.ConnectionString = Globale_SH.StringaDiConnessione
            cnnx.Open()
            'sql = "select * from STP00DB"
            rsCommand.CommandText = sql
            rsCommand.Connection = cnnx
            CercaUltimo = rsCommand.ExecuteScalar
            If IsDBNull(CercaUltimo) Then
                If Quale = "SEGNALA_ARTICOLO" Then
                    CercaUltimo = ""
                Else
                    CercaUltimo = 1
                End If

            Else
                If Quale = "CENTRIRIPARAZIONE" Then
                    CercaUltimo = CInt(CercaUltimo) + 1
                ElseIf Quale = "SEGNALA_ARTICOLO" Then
                    '' giro il contenuto nella forma yyyy/mm/dd .....
                    CercaUltimo = Format(CDate(CercaUltimo), "yyyy-MM-dd HH:mm:ss")
                Else
                    CercaUltimo = CercaUltimo + 1
                End If

            End If

            'crs = rsCommand.ExecuteReader()
            'LivelloAbilitazione = 0
            'CercaUltimo = 1
            'While crs.Read
            '    If Not IsDBNull(crs(0)) Then
            '        CercaUltimo = crs(0) + 1
            '    Else
            '        CercaUltimo = 1
            '    End If
            'End While
            'crs.Close()
        End Using

        Select Case UCase(Quale)
            Case "TIPOLOGIACLIENTE"
            Case "LOCALITA"
            Case "CATEGORIAINTERNA"
            Case "ABILITAZIONI"
            Case "DESK"
            Case "REPARTO"
            Case "CLIENTE"
                CercaUltimo = Right("000000" + Trim(Str(CercaUltimo)), 6)
            Case "LAVORAZIONI"
                CercaUltimo = Right("00000" + Trim(Str(CercaUltimo)), 4)
        End Select
    End Function
    Public Shared Function Babelfish(ByVal key As String, Optional ByVal language As Integer = LinguaggioDefault) As String
        Babelfish = key
        'Dim SqlString As String = "Select * from Dictionary where ltrim(rtrim(primario))='" + Trim(Replace(key, "'", "''")) + "'"
        'Babelfish = key
        'Using cnntemp
        '    Try
        '        cnntemp.ConnectionString = StringaDiConnessione
        '        cnntemp.Open()
        '        Dim rsCommand As New Devart.Data.SQLite.SQLiteCommand(SqlString, cnntemp) ' SQLite.SQLiteConnection(SqlString, cnntemp) ' New SqlClient.SqlCommand(SqlString, cnn1)
        '        Dim rs As Devart.Data.SQLite.SQLiteDataReader ' SQLite.SQLiteDataReader
        '        rs = rsCommand.ExecuteReader()
        '        While rs.Read
        '            Babelfish = rs.Item(language)
        '        End While
        '        rs.Close()
        '    Catch ex As Exception

        '    End Try

        'End Using
    End Function
    Public Shared Function IsHoliday(ByVal data As String) As Boolean
        Dim sql As String
        Dim rsCommand As New SqlClient.SqlCommand
        Dim cnn1 As New Data.SqlClient.SqlConnection
        Using cnn1
            cnn1.ConnectionString = StringaDiConnessione
            cnn1.Open()
            sql = ""
            sql &= " SELECT Festivo FROM TW_Calendario  where giorno_id='" & data & "'" & vbCrLf

            rsCommand.CommandText = sql
            rsCommand.Connection = cnn1
            IsHoliday = rsCommand.ExecuteScalar


        End Using
    End Function
    Public Shared Function GiraArticoli_SH(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Integer
        '' il campo stato contiene un codice composto: vedi tabella stato flusso
        'On Error GoTo GiraArticoli_Errore
        'lblRecord100.Visible = True
        'lblRecord100.Text = ""
        Application.DoEvents()

        Dim CodiceSocio As String = mIDSocio.ToString.Trim
        Dim PeriodoRiferimento As String = datariferimento

        Dim StatoArticoli As Integer
        'Dim FornitoreTI As String
        'Dim FornitoreTD As Integer
        'Dim PeriodoTI As Integer
        Dim QueryTD As String
        Dim BlackList As Boolean
        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String
        ' Dim StatoControllo As Integer

        '' campi per lettura da TI_Clienti
        'Dim RagsocTI As String
        'Dim PITI As String
        'Dim PrefintTI As String
        '' campi per normalizzazione
        'Dim CodiceNew As String
        'Dim PINew As String
        'Dim NazioneNew As String
        'Dim PrNazioneNew As String

        '' Campi Controllo QxC
        Dim correttoQxC As Boolean
        Dim correttaCapacita As Boolean

        '   apro la connessione per le quesry di aggiornamento
        'cn = New SqlConnection(Session.Item("DNSFULL"))
        'cn.ConnectionString = Session.Item("DNSFULL")
        'sqlCommand.Connection = cn
        'cn.Open()


        'aprile 2018 - aggiorno descrizione precedente con il contenuto attuale. massivo per il socio
        Try


            QueryTD = ""
            QueryTD = QueryTD & " Update TD_Articoli set " & vbCrLf
            QueryTD = QueryTD & " TI_Articoli_Descrizione_Precedente=TI_Articoli_Descrizione" & vbCrLf
            QueryTD = QueryTD & " Where"
            QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio
            QueryTD = QueryTD & " and"
            QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID
            Globale_SH.EseguiComando(QueryTD)
        Catch ex As Exception
            Debug.Print("A")
        End Try

        Try

            Dim Conn As New SqlClient.SqlConnection
            Conn.ConnectionString = Globale_SH.StringaDiConnessione

            Dim rsCommand As New SqlClient.SqlCommand
            Dim rs As SqlClient.SqlDataReader
            Using Conn
                Conn.Open()
                Application.DoEvents()
                '' Configuro gestione Qxc
                sqlstr = ""
                sqlstr &= "SELECT tc_Soci_Corretto_QxC, Tc_Soci_Corretta_Capacita FROM TC_Soci "
                sqlstr &= " WHERE TC_Soci_Codice = " & CodiceSocio & ""
                Try
                    rsCommand.CommandText = sqlstr
                    rsCommand.Connection = Conn
                    rs = rsCommand.ExecuteReader()
                    While rs.Read()
                        If rs.Item(0) = 1 Then
                            correttoQxC = True
                        Else
                            correttoQxC = False
                        End If
                        If rs.Item(1) = 1 Then
                            correttaCapacita = True
                        Else
                            correttaCapacita = False
                        End If
                    End While

                    rs.Close()

                Catch ex As Exception
                    Debug.Print("A")
                End Try
                Application.DoEvents()


                'ProgressBar100.Value = 0
                'ProgressBar100.Step = 1

                sqlstr = ""
                ''                sqlstr &=  " SELECT count(*) from TI_Articoli WHERE (TI_Articoli.TC_Soci_Codice = " & CodiceSocio & ") AND (TI_Articoli.TI_Articoli_Periodo = " & PeriodoRiferimento & ") "
                ''If LblFlagArticoliAttivi.Text = "1" Then          '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                ''    sqlstr &=  " AND (TI_Articoli.TI_Articoli_Codice IN (SELECT * FROM TabTemp(" & CodiceSocio & "," & PeriodoRiferimento & ") TabTemp))"
                ''End If
                '' maggio 2014

                'sqlstr &= " SELECT count(*) from TI_Articoli" ' WHERE (TI_Articoli.TC_Soci_Codice = " & CodiceSocio & ") AND (TI_Articoli.TI_Articoli_Periodo = " & PeriodoRiferimento & ") "
                'If Struttura_socio.FlagArticoliAttivi = 1 Then           '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                '    sqlstr &= " Inner join  TabTemp(" & CodiceSocio & "," & PeriodoRiferimento & ") TabTemp on tabtemp.TI_Articoli_Codice=TI_Articoli.TI_Articoli_Codice"
                'End If
                'sqlstr &= "  WHERE (TI_Articoli.TC_Soci_Codice = " & CodiceSocio & ") "
                ''ProgressBar100.Maximum = Globale.EseguiComandoScalar(sqlstr)

                '' inizio la fase di ricerca per ogni record cliente
                sqlstr = ""
                sqlstr &= " SELECT " & vbCrLf
                sqlstr &= " TI_Articoli.TI_Articoli_Periodo," & vbCrLf         ' field  0
                sqlstr &= " TI_Articoli.TI_Articoli_Codice," & vbCrLf         ' field  1

                '' dic 2015 estraggo le descrizione normalizzata sugli spazi
                ''sqlstr &= " TI_Articoli.TI_Articoli_Descrizione,"         ' field  2
                sqlstr &= " replace(TI_Articoli.TI_Articoli_Descrizione,'  ',' ') as [TI_Articoli_Descrizione]," & vbCrLf  ' field  2
                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica," & vbCrLf           ' field  3
                sqlstr &= " TI_Articoli.TI_Articoli_Codice_U_M," & vbCrLf          ' field  4
                sqlstr &= " TI_Articoli.TI_Articoli_Descrizione_U_M," & vbCrLf        ' field  5
                sqlstr &= " TI_Articoli.TI_Articoli_QxC," & vbCrLf       ' field  6
                sqlstr &= " TI_Articoli.TI_Articoli_Capacita," & vbCrLf       ' field  7
                sqlstr &= " TI_Articoli.TI_Articoli_Codice_Fornitore, " & vbCrLf      ' field  8
                '' parte per confronto
                '' dic 2015 estraggo le descrizione normalizzata sugli spazi
                'sqlstr &= " TD_Articoli.TI_Articoli_Descrizione AS TI_Articoli_Descrizione_Old,"         ' field  9
                sqlstr &= " replace(TD_Articoli.TI_Articoli_Descrizione,'  ',' ')  AS TI_Articoli_Descrizione_Old," & vbCrLf        ' field  9
                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica AS TI_Articoli_Categoria_Merceologica_Old," & vbCrLf         ' field 10
                sqlstr &= " TD_Articoli.TI_Articoli_Codice_U_M AS ASTI_Articoli_Codice_U_M_Old," & vbCrLf        ' field 11
                sqlstr &= " TD_Articoli.TI_Articoli_Descrizione_U_M AS TI_Articoli_Descrizione_U_M_Old," & vbCrLf        ' field 12
                sqlstr &= " TD_Articoli.TI_Articoli_QxC AS TI_Articoli_QxC_Old," & vbCrLf         ' field 13
                sqlstr &= " TD_Articoli.TI_Articoli_Capacita AS TI_Articoli_Capacita_Old," & vbCrLf      ' field 14
                sqlstr &= " TD_Articoli.TI_Articoli_Codice_Fornitore AS TI_Articoli_Codice_Fornitore_Old," & vbCrLf        ' field 15
                sqlstr &= " TD_Articoli.TC_Articoli_Codice," & vbCrLf        ' field 16
                sqlstr &= " TD_Articoli.TD_Articoli_Fattore_Conversione," & vbCrLf         ' field 17
                sqlstr &= " ISNULL(TD_Articoli.TD_Articoli_Stato, '-1') AS TD_Articoli_Stato," & vbCrLf         ' field 18
                sqlstr &= " TD_Articoli.TD_Articoli_Periodo, " & vbCrLf       ' field 19
                '**** NUOVO 
                sqlstr &= " TD_Articoli.TD_Articoli_Corretto_QxC, " & vbCrLf     ' field 20 
                sqlstr &= " TD_Articoli.TD_Articoli_Corretta_Capacita," & vbCrLf     ' field 21 

                '**** DWH 2.0 

                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica_Codice, " & vbCrLf      ' field 22
                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica2, " & vbCrLf   ' field 23 
                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica_Codice2, " & vbCrLf     ' field 24
                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica3," & vbCrLf     ' field 25 
                sqlstr &= " TI_Articoli.TI_Articoli_Categoria_Merceologica_Codice3," & vbCrLf     ' field 26

                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica_Codice AS TI_Articoli_Categoria_Merceologica_Codice_Old, " & vbCrLf      ' field 27
                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica2 AS TI_Articoli_Categoria_Merceologica2_Old, " & vbCrLf     ' field 28 
                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica_Codice2 AS TI_Articoli_Categoria_Merceologica_Codice2_Old, " & vbCrLf    ' field 29
                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica3 AS TI_Articoli_Categoria_Merceologica3_Old ," & vbCrLf     ' field 30
                sqlstr &= " TD_Articoli.TI_Articoli_Categoria_Merceologica_Codice3 AS TI_Articoli_Categoria_Merceologica_Codice3_Old " & vbCrLf    ' field 31
                '' luglio 2017 - gestione blacklist diretta
                sqlstr &= " ,TC_BlackListArticoli.TI_Articoli_Codice as IsBlackList" & vbCrLf
                '**************************
                sqlstr &= " FROM  TI_Articoli " & vbCrLf
                sqlstr &= " LEFT OUTER JOIN" & vbCrLf
                sqlstr &= "     TD_Articoli ON TI_Articoli.TI_Articoli_Codice = TD_Articoli.TI_Articoli_Codice" & vbCrLf
                sqlstr &= "     AND " & vbCrLf
                sqlstr &= "     TI_Articoli.TC_Soci_Codice = TD_Articoli.TC_Soci_Codice" & vbCrLf
                sqlstr &= "     And " & vbCrLf
                sqlstr &= "     TI_Articoli.TC_Soci_Polo = TD_Articoli.TC_Soci_Polo " & vbCrLf
                sqlstr &= " LEFT OUTER JOIN" & vbCrLf
                sqlstr &= "     TD_Stato_Articoli ON ISNULL(TD_Articoli.TD_Articoli_Stato, '-1') = TD_Stato_Articoli.TD_Stato_Articoli_Codice" & vbCrLf
                '' luglio 2017 - gestione blacklist diretta
                sqlstr &= " left join TC_BlackListArticoli on " & vbCrLf
                sqlstr &= "     TC_BlackListArticoli.TC_Soci_Codice = TI_Articoli.TC_Soci_Codice" & vbCrLf
                sqlstr &= "     AND  " & vbCrLf
                sqlstr &= "     TC_BlackListArticoli.TI_Articoli_Codice = TI_Articoli.TI_Articoli_Codice" & vbCrLf


                sqlstr &= " WHERE"
                sqlstr &= " (TI_Articoli.TC_Soci_Codice = " & CodiceSocio & ")"
                sqlstr &= " AND"
                sqlstr &= " (TI_Articoli.TI_Articoli_Periodo = " & PeriodoRiferimento & ") "
                'test x articoli nuovi - marzo 2018
                ' sqlstr &= " and TD_Articoli.TD_Articoli_Stato is null"

                'Agosto 2017 - non faccio nessun filtro, gli articoli presenti sulla TI_Articoli sono già
                ' filtrati per gli attivi nel mese (acq/Ven)

                ' giugno 2018 -  ripristino controllo solo attivi se l'elaborazione è dei flussi
                If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                    If Struttura_socio.FlagArticoliAttivi = 1 Then           '' se solo attivi restringo la selezione ai clienti con un acquisto nel mese del flusso
                        'MODIFICA (RICHIAMO FUNZIONE TabTemp)************************************************************************************************************
                        sqlstr &= " AND (TI_Articoli.TI_Articoli_Codice IN (SELECT * FROM TabTemp(" & CodiceSocio & "," & PeriodoRiferimento & ") TabTemp))"
                    End If

                    '' marzo 2021 - per socio Nigro estraggo solo gli articoli di categoria "BEVERAGE"
                    If CodiceSocio = "127" Then
                        sqlstr &= " AND" & vbCrLf
                        sqlstr &= "  TI_Articoli.TI_Articoli_Categoria_Merceologica = 'BEVERAGE'" & vbCrLf
                    End If
                End If


                Dim mySelectQuery As String = sqlstr
                'Dim myConnection As New SqlConnection(Session.Item("DNSFULL"))
                Dim myCommand As New SqlCommand '(mySelectQuery, myConnection)
                myCommand.Connection = Conn
                myCommand.CommandText = mySelectQuery
                myCommand.CommandTimeout = 600
                Dim myReader As SqlDataReader
                'myConnection.Open()
                myReader = myCommand.ExecuteReader()
                ' Always call Read before accessing data.
                Try


                    Dim records As Integer = 0

                    Console.Write(vbCrLf)
                    Console.Write("Articoli")
                    Console.Write(vbCrLf)

                    While myReader.Read()
                        Application.DoEvents()
                        records += 1
                        If records Mod 10 = 0 Then
                            Console.Write(vbCr)
                            Console.Write(records)
                        End If



                        'ProgressBar100.Value = records
                        'lblRecord100.Text = "Record " & records.ToString & " di " & ProgressBar100.Maximum
                        'lblRecord100.Refresh()
                        Application.DoEvents()
                        If IsDBNull(myReader("IsBlackList")) Then
                            BlackList = False
                        Else
                            BlackList = True
                        End If
                        ' ''verifico se socio/articolo è in black list
                        'QueryTD = ""
                        'QueryTD = QueryTD & " SELECT "
                        'QueryTD = QueryTD & " TC_Soci_Codice,"
                        'QueryTD = QueryTD & " TI_Articoli_Periodo,"
                        'QueryTD = QueryTD & " TI_Articoli_Codice,"
                        'QueryTD = QueryTD & " TI_Articoli_Descrizione,"
                        'QueryTD = QueryTD & " TI_Articoli_Categoria_Merceologica,"
                        'QueryTD = QueryTD & " TI_Articoli_Codice_U_M,"
                        'QueryTD = QueryTD & " TI_Articoli_Descrizione_U_M, "
                        'QueryTD = QueryTD & " TI_Articoli_QxC,"
                        'QueryTD = QueryTD & " TI_Articoli_Capacita,"
                        'QueryTD = QueryTD & " TI_Articoli_Codice_Fornitore"
                        'QueryTD = QueryTD & " FROM TC_BlackListArticoli"
                        'QueryTD = QueryTD & " WHERE     (TC_Soci_Codice = " & CodiceSocio & ")"
                        'QueryTD = QueryTD & " AND "
                        'QueryTD = QueryTD & " (TI_Articoli_Codice = '" & Replace(myReader.GetSqlString(1).ToString.Trim, "'", "''") & "')"


                        'Dim myConnectionTD As New SqlConnection '(Session.Item("DNSFULL"))
                        'myConnectionTD.ConnectionString = Globale_SH.StringaDiConnessione
                        'Dim myCommandTD As New SqlCommand

                        'Using myConnectionTD
                        '    myConnectionTD.Open()
                        '    Dim mySelectQueryTD As String = QueryTD
                        '    myCommandTD.Connection = myConnectionTD
                        '    myCommandTD.CommandText = mySelectQueryTD
                        '    Dim myReaderTD As SqlDataReader
                        '    myReaderTD = myCommandTD.ExecuteReader()
                        '    StatoControllo = 0
                        '    If myReaderTD.HasRows Then            'ci sono righe
                        '        While myReaderTD.Read()
                        '            If myReaderTD.IsDBNull(0) = True Then                      '' non ci sono corrispondenze il dato non è bloccato
                        '                BlackList = False
                        '            Else
                        '                BlackList = True
                        '            End If
                        '        End While
                        '    Else             '' i dati non hanno corrispondenza
                        '        BlackList = False
                        '    End If
                        '    myReaderTD.Close()
                        'End Using


                        '' metto lo stato a 10 e passo al record successivo se l'articolo è in black list
                        If BlackList = True Then
                            If myReader.GetValue(18) = -1 Then              '' devo inserire un record su td (solo nel caso sia stato aggiunto manualmente un elemento in Black List)
                                QueryTD = ""
                                QueryTD = QueryTD & " INSERT INTO TD_Articoli" & vbCrLf
                                QueryTD = QueryTD & " (TC_Soci_Codice," & vbCrLf
                                QueryTD = QueryTD & " TC_Soci_Polo," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Codice," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Descrizione," & vbCrLf
                                ' aprile 2018
                                QueryTD = QueryTD & " TI_Articoli_Descrizione_Precedente,"
                                '
                                QueryTD = QueryTD & " TI_Articoli_Categoria_Merceologica," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Codice_U_M," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Descrizione_U_M," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_QxC," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Capacita," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Codice_Fornitore," & vbCrLf
                                QueryTD = QueryTD & " TC_Articoli_Codice," & vbCrLf
                                QueryTD = QueryTD & " TD_Articoli_Fattore_Conversione," & vbCrLf
                                QueryTD = QueryTD & " TD_Articoli_Stato," & vbCrLf
                                QueryTD = QueryTD & " TD_Articoli_Periodo" & vbCrLf

                                ' SH è sempre 2.0
                                'If TWH20Dettaglio.Text = "SI" Then
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice " & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica2 " & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice2 " & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica3 " & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice3 " & vbCrLf
                                'End If
                                QueryTD = QueryTD & ")" & vbCrLf
                                QueryTD = QueryTD & " VALUES(" & vbCrLf
                                QueryTD = QueryTD & " " & CodiceSocio.PadLeft(3, "0") & "," & vbCrLf
                                QueryTD = QueryTD & " " & Struttura_socio.PoloID.ToString.Trim & "," & vbCrLf
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(1).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(2).ToString, "'", "''")) & "'," & vbCrLf
                                ' aprile 2018
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(2).ToString, "'", "''")) & "'," & vbCrLf
                                '
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(3).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(4).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(5).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & "0" & Trim(Str(myReader.GetValue(6))) & " ," & vbCrLf
                                QueryTD = QueryTD & "0" & Trim(Str(myReader.GetValue(7))) & " ," & vbCrLf
                                QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(8).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & "null," & vbCrLf               '' codice articolo ufficiale
                                QueryTD = QueryTD & "0," & vbCrLf              '' fattore di conversione
                                QueryTD = QueryTD & "10," & vbCrLf           '' stato
                                QueryTD = QueryTD & PeriodoRiferimento
                                'If TWH20Dettaglio.Text = "SI" Then
                                QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica2").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice2").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica3").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice3").ToString, "'", "''")) & "'" & vbCrLf
                                'End If
                                QueryTD = QueryTD & " )" & vbCrLf
                            Else
                                QueryTD = ""
                                QueryTD = QueryTD & " Update TD_Articoli set " & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Descrizione='" & Trim(Replace(myReader.GetSqlString(2).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Categoria_Merceologica='" & Trim(Replace(myReader.GetSqlString(3).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Codice_U_M='" & Trim(Replace(myReader.GetSqlString(4).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Descrizione_U_M='" & Trim(Replace(myReader.GetSqlString(5).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_QxC=0" & Trim(Str(myReader.GetValue(6))) & " ," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Capacita=0" & Trim(Str(myReader.GetValue(7))) & " ," & vbCrLf
                                QueryTD = QueryTD & " TI_Articoli_Codice_Fornitore='" & Trim(Replace(myReader.GetSqlString(8).ToString, "'", "''")) & "'," & vbCrLf
                                QueryTD = QueryTD & " TD_Articoli_Stato=10, " & vbCrLf
                                QueryTD = QueryTD & " TD_Articoli_Periodo=" & PeriodoRiferimento & vbCrLf
                                'If TWH20Dettaglio.Text = "SI" Then
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica2='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica2").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice2='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice2").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica3='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica3").ToString, "'", "''")) & "'" & vbCrLf
                                QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice3='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice3").ToString, "'", "''")) & "'" & vbCrLf
                                'End If


                                QueryTD = QueryTD & " Where"
                                QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0")
                                QueryTD = QueryTD & " and"
                                QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                                QueryTD = QueryTD & " and"
                                QueryTD = QueryTD & " TI_Articoli_Codice='" & Trim(Replace(myReader.GetSqlString(1).ToString, "'", "''")) & "'"
                            End If
                            Globale_SH.EseguiComando(QueryTD)
                            'sqlCommand.CommandText = QueryTD
                            'sqlCommand.CommandType = System.Data.CommandType.Text
                            'sqlCommand.ExecuteNonQuery()
                        Else             '' black list
                            StatoArticoli = 99               '' default errore
                            ''  verifico se lo stato è ok e se ci sono variazioni

                            If myReader.GetValue(18) = 0 Then                 '' stato era ok verifico se ci sono variazioni

                                ' invertita su richiesta cliente 15/04/2015 categoria con descrizione

                                'If myReader.GetSqlString(3).Equals(myReader.GetSqlString(10)) = True Then                    '' Codice Categoria Merceologica 
                                '    If myReader.GetSqlString(2).Equals(myReader.GetSqlString(9)) = True Then                        '' Descrizione 

                                '' gennaio 2016 - aprile 2018
                                '' normalizzo gli spazi all'interno dei due campi descrizione, sul db rimane però la versione ultima arrivata
                                Dim mArticoloOri As String = myReader.GetSqlString(2).ToString.Trim
                                Dim mArticoloNew As String = myReader.GetSqlString(9).ToString.Trim
                                Dim mComodo As String = ""
                                For jj As Integer = 0 To 1
                                    If jj = 0 Then
                                        mComodo = mArticoloOri.ToUpper.Trim
                                    Else
                                        mComodo = mArticoloNew.ToUpper.Trim
                                    End If
                                    While InStr(mComodo, "  ") <> 0
                                        mComodo = mComodo.Replace("  ", " ")
                                    End While
                                    While mComodo.Contains("*")
                                        mComodo = mComodo.Replace("*", "")
                                    End While
                                    While mComodo.Contains(".")
                                        mComodo = mComodo.Replace(".", "")
                                    End While
                                    While mComodo.Contains(",")
                                        mComodo = mComodo.Replace(",", "")
                                    End While
                                    While mComodo.Contains(";")
                                        mComodo = mComodo.Replace(";", "")
                                    End While
                                    While mComodo.Contains("/")
                                        mComodo = mComodo.Replace("/", "")
                                    End While
                                    While mComodo.Contains("\")
                                        mComodo = mComodo.Replace("\", "")
                                    End While
                                    While mComodo.Contains("?")
                                        mComodo = mComodo.Replace("?", "")
                                    End While
                                    While mComodo.Contains("!")
                                        mComodo = mComodo.Replace("!", "")
                                    End While
                                    While mComodo.Contains("|")
                                        mComodo = mComodo.Replace("|", "")
                                    End While
                                    While mComodo.Contains("%")
                                        mComodo = mComodo.Replace("%", "")
                                    End While
                                    While mComodo.Contains("&")
                                        mComodo = mComodo.Replace("&", "")
                                    End While
                                    While mComodo.Contains("'")
                                        mComodo = mComodo.Replace("'", "")
                                    End While
                                    While mComodo.Contains("-")
                                        mComodo = mComodo.Replace("-", "")
                                    End While
                                    While mComodo.Contains("_")
                                        mComodo = mComodo.Replace("_", "")
                                    End While
                                    While mComodo.Contains(":")
                                        mComodo = mComodo.Replace(":", "")
                                    End While
                                    While mComodo.Contains("#")
                                        mComodo = mComodo.Replace("#", "")
                                    End While
                                    While mComodo.Contains("""")
                                        mComodo = mComodo.Replace("""", "")
                                    End While

                                    If jj = 0 Then
                                        mArticoloOri = mComodo
                                    Else
                                        mArticoloNew = mComodo
                                    End If
                                Next
                                'While InStr(mArticoloOri, "  ") <> 0
                                '    mArticoloOri = mArticoloOri.Replace("  ", " ")
                                'End While
                                'While InStr(mArticoloNew, "  ") <> 0
                                '    mArticoloNew = mArticoloNew.Replace("  ", " ")
                                'End While

                                ' If myReader.GetSqlString(2).Equals(myReader.GetSqlString(9)) = True Then                        '' Descrizione 
                                If mArticoloOri.Equals(mArticoloNew) = True Then
                                    If myReader.GetSqlString(3).Equals(myReader.GetSqlString(10)) = True Then                    '' Codice Categoria Merceologica 
                                        If myReader.GetSqlString(4).Equals(myReader.GetSqlString(11)) = True Then                '' Codice Unita Misura
                                            If myReader.GetSqlString(5).Equals(myReader.GetSqlString(12)) = True Then            '' Descrizione Unita Misura
                                                If myReader.GetSqlInt32(6).Equals(myReader.GetSqlInt32(13)) = True Then          '' Qxc
                                                    If myReader.GetSqlDouble(7).Equals(myReader.GetSqlDouble(14)) = True Then    '' Capacità
                                                        If myReader.GetSqlString(8).Equals(myReader.GetSqlString(15)) = True Then     '' Codice Fornitore
                                                            'sqlstr &=  " TD_Articoli.TD_Articoli_Corretto_QxC, "      ' field 20 
                                                            'sqlstr &=  " TD_Articoli.TD_Articoli_Corretta_Capacita "      ' field 21 
                                                            If (IsDBNull(myReader.Item(20)) = False And correttoQxC = False) Or correttoQxC Then
                                                                If (IsDBNull(myReader.Item(21)) = False And correttaCapacita = False) Or correttaCapacita Then
                                                                    StatoArticoli = 0                                                        '' azzero l'errore 
                                                                Else
                                                                    StatoArticoli = 15                                                       '' Capacità nulla
                                                                End If
                                                            Else
                                                                StatoArticoli = 16                                                    '' QxC nullo
                                                            End If
                                                        Else
                                                            StatoArticoli = 7                                                  '' Codice Fornitore
                                                        End If
                                                    Else
                                                        StatoArticoli = 6                                            '' modificata Capacità
                                                    End If
                                                Else
                                                    StatoArticoli = 5                                         '' modificata Qxc
                                                End If
                                            Else
                                                StatoArticoli = 4                                      '' modificata Descrizione Unita Misura
                                            End If
                                        Else
                                            StatoArticoli = 3                                '' modificato Codice Unita Misura
                                        End If
                                    Else
                                        ' StatoArticoli = 2                             '' modificata Descrizione
                                        ' invertita su richiesta cliente 15/04/2015
                                        StatoArticoli = 1                          '' modificato Codice Categoria Merceologica
                                    End If
                                Else
                                    ' invertita su richiesta cliente 15/04/2015
                                    'StatoArticoli = 1                          '' modificato Codice Categoria Merceologica
                                    StatoArticoli = 2                             '' modificata Descrizione
                                End If
                            Else                '' lo stato precedente NON è OK (potrebbe essere un nuovo record )
                                StatoArticoli = myReader.GetValue(18)
                            End If
                            '''''
                            '''''
                            Select Case StatoArticoli
                                Case Is = 0                   '' i dati sono Ok metto solo la data = alla data TI --- DATI ESISTENTI E NON MODIFICATI
                                    QueryTD = ""
                                    QueryTD = QueryTD & " Update TD_Articoli set "
                                    QueryTD = QueryTD & " TD_Articoli_Periodo=" & PeriodoRiferimento & "," & vbCrLf
                                    QueryTD = QueryTD & " TD_Articoli_Stato=" & StatoArticoli.ToString & vbCrLf
                                    QueryTD = QueryTD & " Where"
                                    QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0")
                                    QueryTD = QueryTD & " and"
                                    QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim
                                    QueryTD = QueryTD & " and"
                                    QueryTD = QueryTD & " TI_Articoli_Codice='" & Trim(Replace(myReader.GetSqlString(1).ToString, "'", "''")) & "'"
                                Case -1                 '' nuovo record 
                                    QueryTD = ""
                                    QueryTD = QueryTD & " INSERT INTO TD_Articoli"
                                    QueryTD = QueryTD & " (TC_Soci_Codice,"
                                    QueryTD = QueryTD & " TC_Soci_Polo,"
                                    QueryTD = QueryTD & " TI_Articoli_Codice,"
                                    QueryTD = QueryTD & " TI_Articoli_Descrizione,"
                                    ' aprile 2018
                                    QueryTD = QueryTD & " TI_Articoli_Descrizione_Precedente,"
                                    '
                                    QueryTD = QueryTD & " TI_Articoli_Categoria_Merceologica,"
                                    QueryTD = QueryTD & " TI_Articoli_Codice_U_M,"
                                    QueryTD = QueryTD & " TI_Articoli_Descrizione_U_M,"
                                    QueryTD = QueryTD & " TI_Articoli_QxC,"
                                    QueryTD = QueryTD & " TI_Articoli_Capacita,"
                                    QueryTD = QueryTD & " TI_Articoli_Codice_Fornitore,"
                                    QueryTD = QueryTD & " TC_Articoli_Codice,"
                                    QueryTD = QueryTD & " TD_Articoli_Fattore_Conversione,"
                                    QueryTD = QueryTD & " TD_Articoli_Stato,"
                                    QueryTD = QueryTD & " TD_Articoli_Periodo"
                                    ' If TWH20Dettaglio.Text = "SI" Then
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice " & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica2 " & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice2 " & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica3 " & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice3 " & vbCrLf
                                    ' End If
                                    QueryTD = QueryTD & ")"
                                    QueryTD = QueryTD & " VALUES("
                                    QueryTD = QueryTD & " " & CodiceSocio.PadLeft(3, "0") & ","
                                    QueryTD = QueryTD & " " & Struttura_socio.PoloID.ToString.Trim & ","
                                    QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(1).ToString, "'", "''")) & "',"
                                    QueryTD = QueryTD & "'" & myReader("TI_Articoli_Descrizione").ToString.Replace("'", "''").Trim & "',"
                                    ' aprile 2018
                                    QueryTD = QueryTD & "'" & myReader("TI_Articoli_Descrizione").ToString.Replace("'", "''").Trim & "',"
                                    '
                                    QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(3).ToString, "'", "''")) & "',"
                                    QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(4).ToString, "'", "''")) & "',"
                                    QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(5).ToString, "'", "''")) & "',"
                                    QueryTD = QueryTD & "0" & Trim(Str(myReader.GetValue(6))) & " ,"
                                    QueryTD = QueryTD & "0" & Trim(Str(myReader.GetValue(7))) & " ,"
                                    QueryTD = QueryTD & "'" & Trim(Replace(myReader.GetSqlString(8).ToString, "'", "''")) & "',"
                                    QueryTD = QueryTD & "null,"                     '' codice articolo ufficiale
                                    QueryTD = QueryTD & "0,"                        '' fattore di conversione
                                    QueryTD = QueryTD & "8,"                        '' stato
                                    QueryTD = QueryTD & PeriodoRiferimento
                                    'If TWH20Dettaglio.Text = "SI" Then
                                    QueryTD = QueryTD & ",'" & myReader("TI_Articoli_Categoria_Merceologica_Codice").ToString.Replace("'", "''").Trim & "'" & vbCrLf
                                    QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica2").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice2").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica3").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",'" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice3").ToString, "'", "''")) & "'" & vbCrLf
                                    'End If

                                    QueryTD = QueryTD & " )"
                                Case Else                   '' sono state apportate modifiche aggiorno tutti i campi TI e metto lo stato che indica cosa è variato
                                    QueryTD = ""
                                    QueryTD = QueryTD & " Update TD_Articoli set " & vbCrLf

                                    QueryTD = QueryTD & " TI_Articoli_Descrizione='" & myReader("TI_Articoli_Descrizione").ToString.Replace("'", "''").Trim & "'," & vbCrLf  '' .Replace("  ", " ") tolto Dic 2015 perchè faceva casino sui controlli....
                                    QueryTD = QueryTD & " TI_Articoli_Categoria_Merceologica='" & Trim(Replace(myReader.GetSqlString(3).ToString, "'", "''")) & "'," & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_Codice_U_M='" & Trim(Replace(myReader.GetSqlString(4).ToString, "'", "''")) & "'," & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_Descrizione_U_M='" & Trim(Replace(myReader.GetSqlString(5).ToString, "'", "''")) & "'," & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_QxC=0" & Trim(Str(myReader.GetValue(6))) & " ," & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_Capacita=0" & Trim(Str(myReader.GetValue(7))) & " ," & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_Codice_Fornitore='" & Trim(Replace(myReader.GetSqlString(8).ToString, "'", "''")) & "'," & vbCrLf
                                    QueryTD = QueryTD & " TD_Articoli_Stato=" & StatoArticoli.ToString & "," & vbCrLf
                                    QueryTD = QueryTD & " TD_Articoli_Periodo=" & PeriodoRiferimento & vbCrLf
                                    'If TWH20Dettaglio.Text = "SI" Then
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica2='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica2").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice2='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice2").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica3='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica3").ToString, "'", "''")) & "'" & vbCrLf
                                    QueryTD = QueryTD & ",TI_Articoli_Categoria_Merceologica_Codice3='" & Trim(Replace(myReader("TI_Articoli_Categoria_Merceologica_Codice3").ToString, "'", "''")) & "'" & vbCrLf
                                    'End If
                                    QueryTD = QueryTD & " Where" & vbCrLf
                                    QueryTD = QueryTD & " TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0") & vbCrLf
                                    QueryTD = QueryTD & " and" & vbCrLf
                                    QueryTD = QueryTD & " TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                                    QueryTD = QueryTD & " and" & vbCrLf
                                    QueryTD = QueryTD & " TI_Articoli_Codice='" & Trim(Replace(myReader.GetSqlString(1).ToString, "'", "''")) & "'" & vbCrLf
                            End Select
                            Globale_SH.EseguiComando(QueryTD)
                            'sqlCommand.CommandText = QueryTD
                            'sqlCommand.CommandType = System.Data.CommandType.Text
                            'sqlCommand.ExecuteNonQuery()

                        End If           '' if blacklist= true
                    End While
                    Console.Write(vbCr)
                    Console.Write(records)
                Catch ex As Exception
                    GiraArticoli_SH = Err.Number
                    'lblstato100.Text = Err.Description
                    Exit Function
                End Try

                ' aprile 2018 - forzatura codici stato da nuovo campo tabella
                QueryTD = ""
                QueryTD &= " update  td_articoli " & vbCrLf
                QueryTD &= "	set TD_Articoli_Stato=TD_Stato_Articoli.TD_Stato_Articoli_Codice_Aggregato" & vbCrLf
                QueryTD &= " FROM td_articoli " & vbCrLf
                QueryTD &= "	inner join TD_Stato_Articoli on " & vbCrLf
                QueryTD &= "	td_articoli.TD_Articoli_Stato = TD_Stato_Articoli.TD_Stato_Articoli_Codice" & vbCrLf
                QueryTD &= " Where" & vbCrLf
                QueryTD &= " TD_Articoli.TC_Soci_Codice=" & CodiceSocio.PadLeft(3, "0") & vbCrLf
                QueryTD &= " and" & vbCrLf
                QueryTD &= " TD_Articoli.TC_Soci_Polo=" & Struttura_socio.PoloID.ToString.Trim & vbCrLf
                QueryTD &= " and" & vbCrLf
                QueryTD &= " TD_Articoli_Periodo=" & PeriodoRiferimento & vbCrLf

                Globale_SH.EseguiComando(QueryTD)
                ' always call Close when done reading.
                'myReader.Close()
                'myConnection.Close()
                GiraArticoli_SH = 0

                ''imposto a 10 lo stato per i clienti

                'If Globale.SettaStatoFlussi(3, 10, TIDSocio.Text.ToString, TIDPolo.Text.ToString, Tperiodo.Text.ToString) = 0 Then
                '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO ARTICOLI - OK"
                'Else
                '    lblstato100.Text = "NORMALIZZAZIONE FLUSSO ARTICOLI - ERRORE"
                '    If mTipoElaborazione = 1 Then
                '        GiraArticoli = 999
                '    End If
                'End If
                SettaStatoFlussi(3, 10, mIDSocio, Struttura_socio.PoloID, datariferimento)

                If VerificaAbilitazioneFase("4, 5", mIDSocio, Struttura_socio.PoloID, datariferimento) = 30 Or VerificaAbilitazioneFase("2, 4, 5", mIDSocio, Struttura_socio.PoloID, datariferimento) = 20 Then         '' se i tre flussi primari sono a 10 setto anche acq e ven a 10 
                    '' ok anse se i forniori non sono allineati
                    Call SettaStatoFlussi(4, 10, mIDSocio, Struttura_socio.PoloID, datariferimento)
                    Call SettaStatoFlussi(5, 10, mIDSocio, Struttura_socio.PoloID, datariferimento)
                End If

                'If Globale_SH.VerificaAbilitazioneFase("4, 5") = 30 Or VerificaAbilitazioneFase("2, 4, 5") = 20 Then         '' se i tre flussi primari sono a 10 setto anche acq e ven a 10 
                '    '' ok anse se i forniotori non sono allineati
                '    Call Globale.SettaStatoFlussi(4, 10, TIDSocio.Text.ToString, TIDPolo.Text.ToString, Tperiodo.Text.ToString)
                '    Call Globale.SettaStatoFlussi(5, 10, TIDSocio.Text.ToString, TIDPolo.Text.ToString, Tperiodo.Text.ToString)
                'End If


            End Using

            'lblstato100.Visible = True
            'cn.Close()
            ' 
        Catch ex As Exception
            '' se c'è un errore ritorno il codice
            GiraArticoli_SH = Err.Number
            'lblstato100.Text = Err.Description
        End Try

        'Resume uscita
    End Function
    Shared Function CheckPeriodoNotExist(ByVal mPeriodToCheck As String) As Integer
        Try

            Dim strSQL As String = Nothing

            strSQL = "select top 1 TC_Flussi_Periodo From  TC_Flussi where TC_Flussi_Periodo=" & mPeriodToCheck.ToString.Trim

            CheckPeriodoNotExist = (EseguiComandoScalar(strSQL))
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Function
    Shared Function attivaFlusso(ByVal mNuovoPeriodo As String) As Boolean

        attivaFlusso = True

        If CheckPeriodoNotExist(mNuovoPeriodo) <> 0 Then
            Exit Function
        End If
        Dim strSql As String

        Dim cnn2 As New SqlClient.SqlConnection
        Dim rs As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand

        cnn2.ConnectionString = Globale_SH.StringaDiConnessione
        Using cnn2
            cnn2.ConnectionString = Globale_SH.StringaDiConnessione
            cnn2.Open()
            strSql = "SELECT DISTINCT TC_Soci_Codice, TC_Soci_Polo " & _
                        "FROM TC_Soci"

            rsCommand.CommandText = strSql
            rsCommand.Connection = cnn2
            Try
                rs = rsCommand.ExecuteReader()
                While rs.Read()
                    Application.DoEvents()
                    If insertFlusso(rs.Item("TC_Soci_Codice").ToString.Trim, rs.Item("TC_Soci_Polo").ToString.Trim, mNuovoPeriodo) = False Then
                        attivaFlusso = False
                        Exit While
                    End If
                End While
                rs.Close()
                calcolagiorni(mNuovoPeriodo.Trim)
                'lblStatus.Text = "FINE ELABORAZIONE"
                'lblStatus.Refresh()
                Application.DoEvents()
                'MsgBox("PERIODO " & mNuovoPeriodo & " ATTIVATO", MsgBoxStyle.Exclamation, Me.Text)
            Catch ex As Exception
                'MsgBox(ex.Message, MsgBoxStyle.ApplicationModal, Me.Text)
                attivaFlusso = False
            End Try
        End Using
        Dim sqlCon As New SqlClient.SqlConnection
        sqlCon.ConnectionString = Globale_SH.StringaDiConnessione
        Using sqlCon

            Dim sqlComm As New SqlCommand
            Try

                sqlComm.Connection = sqlCon
                sqlComm.CommandText = "sp_Semestre_mobile"
                sqlComm.CommandType = CommandType.StoredProcedure

                sqlComm.Parameters.AddWithValue("mese", mNuovoPeriodo.Trim)


                sqlCon.Open()

                sqlComm.ExecuteNonQuery()

            Catch ex As SqlException '' Exception
                Debug.Print(ex.Message)
            End Try
        End Using
    End Function

    Shared Function CaricaClientiBlackList(ByVal Socio As String, ByVal Polo As String) As String

        CaricaClientiBlackList = ""

        Dim separatore As String = "|"
        Dim strSql As String

        Dim cnn2 As New SqlClient.SqlConnection
        Dim rs As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand

        cnn2.ConnectionString = Globale_SH.StringaDiConnessione
        Using cnn2
            cnn2.ConnectionString = Globale_SH.StringaDiConnessione
            cnn2.Open()
            strSql = "SELECT DISTINCT TC_Soci_Codice, TC_Soci_Polo,TI_Clienti_Codice,TI_Clienti_Codice_Pdc " & _
                     "FROM TI_Clienti_20_BlackList where TC_Soci_Codice=" & Socio & " and TC_Soci_Polo=" & Polo
            rsCommand.CommandText = strSql
            rsCommand.Connection = cnn2
            Try
                rs = rsCommand.ExecuteReader()
                While rs.Read()
                    Application.DoEvents()

                    CaricaClientiBlackList &= separatore & rs("TI_Clienti_Codice").ToString.TrimEnd(" ") & rs("TI_Clienti_Codice_Pdc").ToString.TrimEnd(" ") & "|"
                    separatore = ""

                End While
                rs.Close()
                
            Catch ex As Exception
            End Try
        End Using
        
    End Function
    Shared Sub calcolagiorni(ByVal periodo As String)
        'lblStatus.Text = "CREAZIONE MESI e PERIODI "
        'lblStatus.Refresh()
        Application.DoEvents()
        Dim mesi(12) As String
        Dim startdate As Date
        Dim sql As String
        Dim Conn As New SqlConnection
        Conn.ConnectionString = Globale_SH.StringaDiConnessione
        Dim SqlCommand As New SqlCommand
        Conn.Open()
        mesi(1) = "Gennaio" : mesi(2) = "Febbraio" : mesi(3) = "Marzo" : mesi(4) = "Aprile"
        mesi(5) = "Maggio" : mesi(6) = "Giugno" : mesi(7) = "Luglio" : mesi(8) = "Agosto"
        mesi(9) = "Settembre" : mesi(10) = "Ottobre" : mesi(11) = "Novembre" : mesi(12) = "Dicembre"



        Dim Trimestre As String = ""
        Dim Bimestre As String = ""
        Dim Quadrimestre As String = ""
        'Dim TrimestrePrec As String = ""
        Dim MesePrec As Integer
        Dim AnnoPrec As Integer
        startdate = CDate(periodo.Substring(0, 4) & "/" & periodo.Substring(4, 2) & "/01")   '' serve per estrarre year e month 
        Select Case CInt(periodo.Substring(4))
            Case 1, 2, 3
                Trimestre = "1"
                If CInt(periodo.Substring(4)) = 3 Then
                    Bimestre = "2"
                Else
                    Bimestre = "1"
                End If
            Case 4, 5, 6
                Trimestre = "2"
                If CInt(periodo.Substring(4)) = 4 Then
                    Bimestre = "2"
                Else
                    Bimestre = "3"
                End If
            Case 7, 8, 9
                Trimestre = "3"
                If CInt(periodo.Substring(4)) = 9 Then
                    Bimestre = "5"
                Else
                    Bimestre = "4"
                End If
            Case 10, 11, 12
                Trimestre = "4"
                If CInt(periodo.Substring(4)) = 10 Then
                    Bimestre = "5"
                Else
                    Bimestre = "6"
                End If
        End Select
        Select Case Bimestre
            Case 1, 2
                Quadrimestre = "1"
            Case 3, 4
                Quadrimestre = "2"
            Case 5, 6
                Quadrimestre = "3"
        End Select
        'lblStatus.Text = "CREAZIONE MESE (TC_MESI) "
        'lblStatus.Refresh()
        Application.DoEvents()
        '  genero il mese
        sql = ""
        sql = sql & "insert into TC_Mesi values ("
        sql = sql & " " & periodo & ","  '' TC_Mesi_Id
        'sql = sql & "'" & Left(Trim(mesi(Month(startdate))), 3) & " " & Trim(Str(Year(startdate))) & "',"  '' TC_Mesi_descrizione
        sql = sql & "'" & mesi(Month(startdate)).Substring(0, 3) & " " & Year(startdate).ToString.Trim & "',"  '' TC_Mesi_descrizione
        If Month(startdate) = 1 Then
            MesePrec = 12
            AnnoPrec = Year(startdate) - 1
        Else
            MesePrec = Month(startdate) - 1
            AnnoPrec = Year(startdate)
        End If
        ''AnnoPrec = Year(startdate) - 1
        sql = sql & " " & AnnoPrec.ToString.Trim & MesePrec.ToString.Trim.PadLeft(2, "0") & ","                 '' TC_Mesi_Precedente
        sql = sql & " " & Year(startdate).ToString.Trim & Trimestre & ","                                     '' TC_Trimestri_Id
        sql = sql & " " & Year(startdate).ToString.Trim & ","                                                 '' Year_Id
        sql = sql & " " & Year(startdate).ToString.Trim & Bimestre & ","                                   '' Bimestre_Id
        sql = sql & " " & Bimestre & ","                                                                    '' Bimestre_Anno_Id
        sql = sql & " " & Trimestre & ","                                                                   '' Trimestre_Anno_Id
        sql = sql & " " & periodo.Substring(4, 2) & ","                                                  '' Mesi_Anno_Id
        sql = sql & " " & (Year(startdate) - 1).ToString.Trim & Month(startdate).ToString.Trim.PadLeft(2, "0") & ","  '' Mese_corrispondente
        sql = sql & " " & Year(startdate).ToString.Trim & Quadrimestre & ","                                      '' Quadrimestre_Id
        sql = sql & " " & Quadrimestre & ")"                                                                   '' Quadrimestre_Anno_Id
        SqlCommand.Connection = Conn
        SqlCommand.CommandText = sql
        Try
            SqlCommand.ExecuteNonQuery()
        Catch ex As Exception
            '' 
        Finally
            ''
        End Try

        '  genero il mese YTM
        'lblStatus.Text = "CREAZIONE MESE YTM "
        'lblStatus.Refresh()
        Application.DoEvents()
        Dim tmpmese As Int16
        Dim i As Int16
        tmpmese = CInt(Mid(periodo, 5))
        For i = 1 To tmpmese
            sql = ""
            sql = sql & "insert into TC_Mesi_YTM values ("
            sql = sql & " " & periodo & ","  '' TC_Mesi_Id
            sql = sql & " " & periodo.Substring(0, 4) & i.ToString.Trim.PadLeft(2, "0") & "," '' TC_Mesi_Id
            sql = sql & " " & (CInt(periodo.Substring(0, 4)) - 1).ToString.Trim & i.ToString.Trim.PadLeft(2, "0") & ") " '' TC_Mesi_Id
            SqlCommand.Connection = Conn
            SqlCommand.CommandText = sql
            Try
                SqlCommand.ExecuteNonQuery()
            Catch ex As Exception
                '' 
            Finally
                ''
            End Try
        Next

        '  genero il mese Anno Mobile
        'lblStatus.Text = "CREAZIONE MESE ANNO MOBILE "
        'lblStatus.Refresh()
        Application.DoEvents()
        Dim tmpAnno As Int16
        'Dim i As Int16
        tmpmese = CInt(Mid(periodo, 5))
        tmpAnno = CInt(Mid(periodo, 1, 4))
        Dim tmpData As Date
        Dim tmpstrData As String
        Try
            '  tmpData = CDate("15/" & CStr(tmpmese) & "/" & CStr(tmpAnno))
            tmpData = CDate(CStr(tmpAnno) & "/" & CStr(tmpmese) & "/15")
        Catch ex22 As Exception

        End Try

        For i = 1 To 12

            tmpstrData = ((tmpData.Year * 100) + tmpData.Month).ToString
            sql = ""
            sql = sql & "insert into TC_Mesi_YM values ("
            sql = sql & " " & periodo & ","  '' TC_Mesi_Id
            sql = sql & " " & tmpstrData & "," '' TC_Mesi_Id
            sql = sql & " " & (CInt(tmpstrData) - 100).ToString & ") " '' TC_Mesi_Id
            SqlCommand.Connection = Conn
            SqlCommand.CommandText = sql
            tmpData = tmpData.AddMonths(-1)
            Try
                SqlCommand.ExecuteNonQuery()
            Catch ex As Exception
                '' 
            Finally
                ''
            End Try
        Next

        '' Year_Id

        '' tabella trimestri
        'lblStatus.Text = "CREAZIONE TRIMESTRI"
        'lblStatus.Refresh()
        Application.DoEvents()
        'Dim i As Integer
        For i = 1 To 4
            sql = ""
            sql = sql & "insert into TC_Trimestri values ("
            sql = sql & " " & LTrim(Str(Year(startdate))) & CStr(i) & ","              '' TC_Trimestri_Id
            sql = sql & "'" & Trim(Str(Year(startdate))) & " " & Trim(CStr(i)) & "° Trimestre" & "'," '' TC_Trimestri_descrizione
            If i = 1 Then
                sql = sql & " " & LTrim(Str(Year(startdate) - 1)) & "4" & ")"                     '' TC_Trimestri_Precedente
            Else
                sql = sql & " " & LTrim(Str(Year(startdate))) & Trim(CStr(i - 1)) & ")"                   '' TC_Trimestri_Precedente
            End If
            SqlCommand.Connection = Conn
            SqlCommand.CommandText = sql
            Try
                SqlCommand.ExecuteNonQuery()
            Catch ex As Exception
                '' 
            Finally
                ''
            End Try
        Next

        '' tabella Bimestri
        'lblStatus.Text = "CREAZIONE BIMESTRI"
        'lblStatus.Refresh()
        Application.DoEvents()
        For i = 1 To 6
            sql = ""
            sql = sql & "insert into TC_Bimestri values ("
            sql = sql & " " & LTrim(Str(Year(startdate))) & CStr(i) & ","              '' TC_Trimestri_Id
            sql = sql & "'" & Trim(Str(Year(startdate))) & " " & Trim(CStr(i)) & "° Bimestre" & "'," '' TC_Trimestri_descrizione
            If i = 1 Then
                sql = sql & " " & LTrim(Str(Year(startdate) - 1)) & "6" & ")"                     '' TC_Trimestri_Precedente
            Else
                sql = sql & " " & LTrim(Str(Year(startdate))) & Trim(CStr(i - 1)) & ")"                   '' TC_Trimestri_Precedente
            End If
            SqlCommand.Connection = Conn
            SqlCommand.CommandText = sql
            Try
                SqlCommand.ExecuteNonQuery()
            Catch ex As Exception
                '' 
            Finally
                ''
            End Try
        Next

        '' tabella Quadrimestri
        'lblStatus.Text = "CREAZIONE QUADRIMESTRI"
        'lblStatus.Refresh()
        Application.DoEvents()
        For i = 1 To 3
            sql = ""
            sql = sql & "insert into TC_Quadrimestri values ("
            sql = sql & " " & LTrim(Str(Year(startdate))) & CStr(i) & ","              '' TC_Quadrimestri_Id
            sql = sql & "'" & Trim(Str(Year(startdate))) & " " & Trim(CStr(i)) & "° Quadrimestre" & "'," '' TC_Quadrimestri_descrizione
            If i = 1 Then
                sql = sql & " " & LTrim(Str(Year(startdate) - 1)) & "3" & ")"                     '' TC_Quadrimestri_Precedente
            Else
                sql = sql & " " & LTrim(Str(Year(startdate))) & Trim(CStr(i - 1)) & ")"                   '' TC_Quadrimestri_Precedente
            End If
            SqlCommand.Connection = Conn
            SqlCommand.CommandText = sql
            Try
                SqlCommand.ExecuteNonQuery()
            Catch ex As Exception
                '' 
            Finally
                ''
            End Try
        Next

        'lblStatus.Text = "CREAZIONE ANNO"
        'lblStatus.Refresh()
        Application.DoEvents()
        '' tabella anni
        sql = ""
        sql = sql & "insert into TC_Anni values("
        sql = sql & " " & LTrim(Str(Year(startdate))) & ","         '' TC_Anni_Id
        sql = sql & " " & LTrim(Str(Year(startdate) - 1)) & ")"     '' TC_Anni_Precedente

        SqlCommand.Connection = Conn
        SqlCommand.CommandText = sql
        Try
            SqlCommand.ExecuteNonQuery()
        Catch ex As Exception
            '' 
        Finally
            ''
        End Try


        Conn.Close()
        Conn.Dispose()
        Conn = Nothing

    End Sub
    Shared Function insertFlusso(ByVal codSocio As String, ByVal codPolo As String, ByVal mNuovoPeriodo As String) As Boolean
        insertFlusso = True
        Dim sqlstr As String
        Dim i As Integer

        Try


            For i = 1 To 5
                'inserimento
                'lblStatus.Text = "Socio : " & codSocio & "  Polo : " & codPolo & "  Flusso " & i.ToString
                'lblStatus.Refresh()
                Application.DoEvents()
                sqlstr = "INSERT INTO TC_Flussi " & _
                              "(TC_Soci_Codice, TC_Soci_Polo, " & _
                              "TC_Flussi_Periodo, TC_Flussi_Tipo_Flussi, " & _
                              "TC_Flussi_Stato_Flusso, TC_Flussi_Periodo_Riferimento) " & _
                        "VALUES (" & codSocio & ", " & codPolo & ", " & _
                        mNuovoPeriodo.Trim & ", " & i & ", " & 1000 & ", " & mNuovoPeriodo.Trim & ")"

                If Globale_SH.EseguiComando(sqlstr) = False Then
                    insertFlusso = False
                    Exit For
                End If
            Next

        Catch ex As Exception
            'MsgBox(ex.Message, MsgBoxStyle.ApplicationModal, Me.Text)
            insertFlusso = False


        End Try

    End Function
    Public Shared Function CercaArticoloUfficialeCDA(ByVal CodiceProdotto As String, ByVal socio As String) As String
        Try
            CercaArticoloUfficialeCDA = ""

            Dim strSQL As String = Nothing

            strSQL = "select tc_articoli_codice from td_articoli where tc_soci_codice=" & socio & "and ti_articoli_codice='" & CodiceProdotto.Trim & "'" & vbCrLf


            CercaArticoloUfficialeCDA = (Globale_SH.EseguiComandoScalar(strSQL))
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Function
    Public Shared Function CercaProdottoValidoPerData(ByVal CodiceProdotto As String, ByVal connessione As String, ByVal dataperiodo As String) As String
        Dim sqlCommand As New SqlCommand
        Dim da As SqlDataAdapter = New SqlDataAdapter
        Dim ds As DataSet
        Dim dt As DataTable
        Dim dr As DataRow
        Dim camporicerca As String
        Dim tabellacodici(20) As Integer
        Dim i As Integer
        Dim indicericerca As Integer
        Dim sqlstr As String
        Dim DataConfronto As String
        'DataConfronto = "01/" & dataperiodo.Substring(4, 2) & "/" & dataperiodo.Substring(0, 4)
        'DataConfronto = Format(CDate(DataConfronto), "yyyy/MM/dd")
        DataConfronto = dataperiodo & "01"

        camporicerca = Trim(CodiceProdotto)
        'assegno il codice passato come parametro alla tabella
        tabellacodici(1) = CInt(Trim(CodiceProdotto))
        camporicerca = tabellacodici(1).ToString
        indicericerca = 1
        While True
            sqlstr = ""
            sqlstr &= " select tc_articoli.tc_articoli_codice,"
            sqlstr &= " tc_articoli.tc_articoli_codice_Padre,"
            sqlstr &= " tc_articoli.tc_articoli_codice_figlio"
            sqlstr &= " from TC_Articoli where "
            sqlstr &= " TC_Articoli.TC_articoli_Codice= " & camporicerca
            da.SelectCommand = New SqlCommand(sqlstr, New SqlConnection(connessione))
            da.TableMappings.Add("Table", "ElecoElementiTabella")
            ds = New DataSet("ElecoElementiTabella")
            da.Fill(ds)
            dt = ds.Tables("ElecoElementiTabella")
            ''leggo i dati e setto i compi
            For Each dr In dt.Rows
                '' verifico se c'è già il codice padre in tabella
                If Not IsDBNull(dr.Item("TC_Articoli_Codice_Padre")) Then
                    For i = 1 To UBound(tabellacodici)
                        If tabellacodici(i) = Nothing Then  '' non ho trovato il codice lo inserisco
                            tabellacodici(i) = dr.Item("TC_Articoli_Codice_Padre")
                            Exit For
                        Else
                            If tabellacodici(i) = dr.Item("TC_Articoli_Codice_Padre") Then
                                '' codice già presente sco dal controllo
                                Exit For
                            End If
                        End If
                    Next
                End If
                '' verifico se c'è già il codice figlio in tabella
                If Not IsDBNull(dr.Item("tc_articoli_codice_figlio")) Then
                    For i = 1 To UBound(tabellacodici)
                        If tabellacodici(i) = Nothing Then  '' non ho trovato il codice lo inserisco
                            tabellacodici(i) = dr.Item("tc_articoli_codice_figlio")
                            Exit For
                        Else
                            If tabellacodici(i) = dr.Item("tc_articoli_codice_figlio") Then
                                '' codice già presente sco dal controllo
                                Exit For
                            End If
                        End If
                    Next
                End If
            Next
            'dt = Nothing
            da.TableMappings.RemoveAt(0)
            da.SelectCommand.Connection.Close()
            da.SelectCommand.Connection.Dispose()
            da.SelectCommand.Connection = Nothing
            ''
            indicericerca = indicericerca + 1
            If indicericerca <= UBound(tabellacodici) Then
                If tabellacodici(indicericerca) = Nothing Then
                    Exit While
                Else
                    camporicerca = tabellacodici(indicericerca).ToString
                End If
            Else
                Exit While
            End If
        End While
        Dim campoIN As String
        campoIN = ""
        For i = 1 To UBound(tabellacodici)
            If tabellacodici(i) = Nothing Then
                Exit For
            Else
                campoIN = campoIN & tabellacodici(i).ToString & ","
            End If
        Next
        campoIN = campoIN.Substring(0, Len(Trim(campoIN)) - 1)
        '' cerco il record con il periodo di validità corretto rispetto alla data del flusso
        sqlstr = ""
        sqlstr &= " select tc_articoli_codice,"
        'sqlstr &=  " ISNULL(TC_Articoli_Data_Attivazione, CONVERT(smalldatetime, '1900/01/01')) AS DataValidita, "
        'sqlstr &=  " ISNULL(TC_Articoli_Data_Fine_Validita, CONVERT(smalldatetime, '2050/12/31')) AS DataScadenza "
        sqlstr &= " ISNULL(TC_Articoli_Data_Attivazione, CONVERT(smalldatetime, '19000101')) AS DataValidita, "
        sqlstr &= " ISNULL(TC_Articoli_Data_Fine_Validita, CONVERT(smalldatetime, '20501231')) AS DataScadenza "

        sqlstr &= " from tc_articoli "
        sqlstr &= " where "
        sqlstr &= " tc_articoli_codice in (" & campoIN & ")"
        sqlstr &= " AND  "
        sqlstr &= " (ISNULL(TC_Articoli_Data_Attivazione, CONVERT(smalldatetime, '19000101')) <= CONVERT(smalldatetime, '" & DataConfronto & "'))"
        sqlstr &= " AND  "
        sqlstr &= "  (ISNULL(TC_Articoli_Data_Fine_Validita, CONVERT(smalldatetime, '20501231')) >= CONVERT(smalldatetime, '" & DataConfronto & "'))"

        da.SelectCommand = New SqlCommand(sqlstr, New SqlConnection(connessione))
        da.TableMappings.Add("Table", "ElecoElementiTabella")
        ds = New DataSet("ElecoElementiTabella")
        da.Fill(ds)
        dt = ds.Tables("ElecoElementiTabella")
        ''leggo i dati e setto i compi
        CercaProdottoValidoPerData = ""
        For Each dr In dt.Rows
            CercaProdottoValidoPerData = dr.Item("TC_Articoli_Codice")
        Next
        da.TableMappings.RemoveAt(0)
        da.SelectCommand.Connection.Close()
        da.SelectCommand.Connection.Dispose()
        da.SelectCommand.Connection = Nothing

    End Function
    Public Shared Function ScriviWH_20(ByVal mIDSocio As String, ByVal dbSocio As String, ByVal datariferimento As String, ByVal Struttura_socio As Globale_SH.Str_Socio) As Boolean
        ScriviWH_20 = True
        Dim CodiceSocio As String = mIDSocio.ToString.Trim
        Dim PeriodoRiferimento As String = datariferimento

        Dim sqlCommand As New SqlCommand
        Dim sqlstr As String
        Dim CalcoloPezziSocio As Integer
        Dim SQL_TIMEOUT As Integer = 0
        'Dim colli As String = ""
        CalcoloPezziSocio = 1

        Console.Write(Now.ToLongTimeString & " Inizio Scrittura DWH  ")
        Console.Write(vbCrLf)
        strlog.Append(Now.ToLongTimeString & " Inizio Scrittura DWH  ").Append(vbCrLf)

        Application.DoEvents()
        Dim CorrettoQxC As Boolean
        Dim CorrettaCapacita As Boolean
        If Struttura_socio.CorrettoQxC = 0 Then
            CorrettoQxC = False
        Else
            CorrettoQxC = True
        End If
        If Struttura_socio.CorrettaCapacita = 0 Then
            CorrettaCapacita = False
        Else
            CorrettaCapacita = True
        End If




        Dim myReader As SqlClient.SqlDataReader
        Dim rsCommand As New SqlClient.SqlCommand

        Dim cnn2 As New SqlClient.SqlConnection
        cnn2.ConnectionString = Globale_SH.StringaDiConnessione
        Using cnn2
            cnn2.Open()
            '' eliminato. uso i dati della struttura socio

            ' ''  Leggo se il socio utilizza i QxC e Capacità corrette
            'sqlstr = ""
            'sqlstr &= " SELECT     TC_Soci_Corretto_QxC, TC_Soci_Corretta_Capacita "
            'sqlstr &= " FROM TC_Soci "
            'sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ")"
            'rsCommand.Connection = cnn2
            'rsCommand.CommandText = sqlstr
            'myReader = rsCommand.ExecuteReader()

            'While myReader.Read()
            '    If myReader("TC_Soci_Corretto_QxC") = 0 Then
            '        CorrettoQxC = False
            '    Else
            '        CorrettoQxC = True
            '    End If
            '    If myReader("TC_Soci_Corretta_Capacita") = 0 Then
            '        CorrettaCapacita = False
            '    Else
            '        CorrettaCapacita = True
            '    End If

            'End While
            'myReader.Close()

            '' faccio direttamente l'inserimento dei dati
            '''' flusso Fornitori : è già OK serve solo per definire i codici per prodotti / acq / ven
            '''' flusso Clienti : estraggo i dati e li scrivo su TW_Clienti 

            'Dim datariferimento As Integer
            Dim datariferimentoINS As Integer
            ''-- leggo il parametro da tc_flussi
            sqlstr = ""
            sqlstr &= " SELECT     TC_Flussi_Periodo_Riferimento, TC_Soci_Codice, TC_Flussi_Periodo, TC_Flussi_Tipo_Flussi,TC_Flussi_Periodo"
            sqlstr &= " FROM TC_Flussi "
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") AND (TC_Flussi_Periodo = " & PeriodoRiferimento.Trim & ") AND (TC_Flussi_Tipo_Flussi = 1)"

            rsCommand.Connection = cnn2
            rsCommand.CommandText = sqlstr
            myReader = rsCommand.ExecuteReader()
            While myReader.Read()
                datariferimento = myReader("TC_Flussi_Periodo_Riferimento")
                datariferimentoINS = myReader("TC_Flussi_Periodo")
            End While
            myReader.Close()
            '' riempio le tabelle giorni/Mesi/trimestri/anni
            calcolagiorni(PeriodoRiferimento.Trim)
            ' Inserisco i dati su TW_Clienti 
            Dim DataRiferimentoFineTW
            If datariferimento.ToString.Trim.EndsWith("01") Then
                datariferimento.ToString.Substring(0, 4)
                DataRiferimentoFineTW = (CInt(datariferimento.ToString.Substring(0, 4)) - 1).ToString.Trim & "12"
            Else
                'DataRiferimentoFineTW = Left(datariferimento, 4) & Right("0" & Trim(Str(Val(Right(datariferimento, 2)) - 1)), 2)
                DataRiferimentoFineTW = (CInt(datariferimento) - 1).ToString
            End If

            '' aprile 2021 - socio Nigro, aggiustamento dati vendita
            If CodiceSocio.Trim = "127" Then

                sqlstr = "update TI_Vendite" & vbCrLf
                sqlstr &= " set " & vbCrLf
                sqlstr &= "  TI_Vendite_Pezzi = TI_Vendite_Pezzi * TC_QXC.TC_QXC_Numero," & vbCrLf
                sqlstr &= "  TI_Vendite_Omaggi = TI_Vendite_Omaggi * TC_QXC.TC_QXC_Numero" & vbCrLf
                sqlstr &= "  FROM [TI_Vendite] " & vbCrLf
                sqlstr &= " 	  inner join td_articoli on " & vbCrLf
                sqlstr &= " 			ti_vendite.tc_soci_codice = td_articoli.tc_soci_codice" & vbCrLf
                sqlstr &= " 			and " & vbCrLf
                sqlstr &= " 			TI_Vendite.TI_Articoli_Codice = td_articoli.TI_Articoli_Codice " & vbCrLf
                sqlstr &= " 	  inner join tc_articoli on " & vbCrLf
                sqlstr &= " 			tc_articoli.Tc_Articoli_Codice = td_articoli.Tc_Articoli_Codice " & vbCrLf
                sqlstr &= " 	  inner join TC_QXC on " & vbCrLf
                sqlstr &= " 			tc_articoli.TC_QXC_Codice = TC_QXC.TC_QXC_Codice " & vbCrLf
                sqlstr &= " where " & vbCrLf
                sqlstr &= " 	TI_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
                sqlstr &= " 	And" & vbCrLf
                sqlstr &= " 	TI_Vendite.TI_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
                sqlstr &= " 	And " & vbCrLf
                sqlstr &= " 	TD_Articoli.[TI_Articoli_QxC] <=1" & vbCrLf
                sqlstr &= " 	And " & vbCrLf
                sqlstr &= " 	TD_Articoli.TI_Articoli_QxC <> TC_QXC.TC_QXC_Numero" & vbCrLf

                Dim sqlCommandTempN As New SqlCommand
                sqlCommandTempN.Connection = cnn2
                sqlCommandTempN.CommandText = sqlstr
                sqlCommandTempN.CommandType = System.Data.CommandType.Text
                strlog.Append(Now.ToLongTimeString & " Nigro - Aggiustamento dati vendite (pezzi x Qxc) ")

                Application.DoEvents()
                Try
                    sqlCommandTempN.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                End Try


                '' acquisti
                sqlstr = "update TI_acquisti" & vbCrLf
                sqlstr &= "set" & vbCrLf
                sqlstr &= "TI_Acquisti_Pezzi = TI_Acquisti_Pezzi * TC_QXC.TC_QXC_Numero," & vbCrLf
                sqlstr &= "TI_acquisti_Omaggio = TI_acquisti_Omaggio * TC_QXC.TC_QXC_Numero" & vbCrLf
                sqlstr &= "  FROM TI_acquisti " & vbCrLf
                sqlstr &= "	  inner join td_articoli on " & vbCrLf
                sqlstr &= "			TI_acquisti.tc_soci_codice = td_articoli.tc_soci_codice" & vbCrLf
                sqlstr &= "			and " & vbCrLf
                sqlstr &= "			TI_acquisti.TI_Articoli_Codice = td_articoli.TI_Articoli_Codice " & vbCrLf
                sqlstr &= "	  inner join tc_articoli on " & vbCrLf
                sqlstr &= "			tc_articoli.Tc_Articoli_Codice = td_articoli.Tc_Articoli_Codice " & vbCrLf
                sqlstr &= "	  inner join TC_QXC on " & vbCrLf
                sqlstr &= "			tc_articoli.TC_QXC_Codice = TC_QXC.TC_QXC_Codice " & vbCrLf
                sqlstr &= "where " & vbCrLf
                sqlstr &= "	TI_acquisti.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
                sqlstr &= "	and" & vbCrLf
                sqlstr &= "	TI_acquisti.TI_acquisti_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
                sqlstr &= "	and " & vbCrLf
                sqlstr &= "	TD_Articoli.TI_Articoli_QxC <=1" & vbCrLf
                sqlstr &= "	and " & vbCrLf
                sqlstr &= "	TD_Articoli.TI_Articoli_QxC <> TC_QXC.TC_QXC_Numero" & vbCrLf

                sqlCommandTempN.CommandText = sqlstr
                sqlCommandTempN.CommandType = System.Data.CommandType.Text
                strlog.Append(Now.ToLongTimeString & " Nigro - Aggiustamento dati Acquisti (pezzi x Qxc) ")

                Application.DoEvents()
                Try
                    sqlCommandTempN.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    '   sqlCommandTemp = Nothing
                    sqlCommandTempN.Dispose()
                End Try

            End If

            sqlstr = ""
            '' inserimento nuovi clienti -- su tabella TW_Clienti
            '' la data di inizio validità periodo è presa dal file TD (per lo startup forzarla poi a mano al 01/01/2004)
            '' uso la data di riferimento dei flussi per validare i clienti e la data di estrazione per identificarli sull'update

            sqlstr &= " INSERT INTO TW_Clienti (" & vbCrLf
            sqlstr &= "     TC_Soci_Codice ," & vbCrLf
            sqlstr &= "     TC_Soci_Polo ," & vbCrLf
            sqlstr &= "     TW_Clienti_Codice ," & vbCrLf
            sqlstr &= "     TW_Clienti_Codice_PDC ," & vbCrLf
            sqlstr &= "     TW_Clienti_Periodo_Inizio_Validita ," & vbCrLf
            sqlstr &= "     TW_Clienti_Periodo_Fine_Validita ," & vbCrLf
            sqlstr &= "     TW_Clienti_Cap ," & vbCrLf
            sqlstr &= "     TW_Clienti_Localita ," & vbCrLf
            sqlstr &= "     TC_Macro_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Sub_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Province_Codice ," & vbCrLf
            sqlstr &= "     TW_Clienti_Descrizione ," & vbCrLf
            sqlstr &= "     TW_Clienti_Agente ," & vbCrLf
            sqlstr &= "     TW_Clienti_Ragione_Sociale ," & vbCrLf
            sqlstr &= "     TW_Clienti_P_IVA ," & vbCrLf
            sqlstr &= "     TW_Clienti_C_Fiscale" & vbCrLf


            '' LUGLIO 2015 - nuovi campi 
            sqlstr &= "     ,TW_Clienti_Insegna " & vbCrLf
            sqlstr &= "     ,TW_Clienti_Telefono_Pdc " & vbCrLf
            sqlstr &= "     ,TW_Clienti_Fax_Pdc " & vbCrLf
            sqlstr &= "     ,TW_Clienti_EMail_Pdc " & vbCrLf
            sqlstr &= "     ,TI_Clienti_Codice " & vbCrLf
            sqlstr &= "     ,TI_Clienti_Codice_Pdc " & vbCrLf
            '' LUGLIO 2015 - nuovo campo indirizzo
            sqlstr &= "     ,TW_Clienti_Indirizzo " & vbCrLf

            sqlstr &= "     )  (" & vbCrLf

            sqlstr &= " SELECT" & vbCrLf
            sqlstr &= "      TD_Clienti.TC_Soci_Codice, " & vbCrLf
            sqlstr &= "      TD_Clienti.TC_Soci_Polo, " & vbCrLf
            sqlstr &= "      TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= "      TD_Clienti.TD_Clienti_Codice_Pdc, " & vbCrLf
            sqlstr &= "      ISNULL(TW_Clienti.TW_Clienti_Periodo_Inizio_Validita, " & datariferimentoINS & ") AS TW_Clienti_Periodo_Inizio_Validita, " & vbCrLf
            sqlstr &= "      ISNULL(TW_Clienti.TW_Clienti_Periodo_Fine_Validita, 999999)  AS TW_Clienti_Periodo_Fine_Validita, " & vbCrLf
            sqlstr &= "      TD_Clienti.TD_Clienti_Cap, TD_Clienti.TD_Clienti_Localita, " & vbCrLf
            sqlstr &= "      TC_Sub_Categoria_Clienti.TC_Macro_Categoria_Codice, " & vbCrLf
            sqlstr &= "      TC_Sub_Categoria_Clienti.TC_Categoria_Codice," & vbCrLf
            sqlstr &= "      TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice, " & vbCrLf
            sqlstr &= "      TD_Clienti.TD_Clienti_Provincia," & vbCrLf
            'sqlstr &= "      TD_Clienti.TI_Clienti_Codice," & vbCrLf
            '' LUGLIO 2015 - metto il pcd sulla descrizione
            sqlstr &= "      rtrim(TD_Clienti.TI_Clienti_Codice_PDC) as TI_Clienti_Codice_PDC," & vbCrLf

            sqlstr &= "      rtrim(TD_Clienti.TI_Clienti_Agente) as  TI_Clienti_Agente, " & vbCrLf
            sqlstr &= "      rtrim(TD_Clienti.TI_Clienti_Ragione_Sociale) as TI_Clienti_Ragione_Sociale  ," & vbCrLf
            sqlstr &= "      TD_Clienti.TI_Clienti_P_IVA ," & vbCrLf
            sqlstr &= "      TD_Clienti.TI_Clienti_C_Fiscale " & vbCrLf
            '' LUGLIO 2015 - nuovi campi - uso i valori TI fino a quando non si decide se gestirli a mano (tengo buoni quelli del socio)
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Insegna " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Telefono_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Fax_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_EMail_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Codice " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
            '' LUGLIO 2015 - nuovo campo indirizzo
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Indirizzo_Pdc " & vbCrLf

            sqlstr &= " FROM TD_Clienti_20 TD_Clienti " & vbCrLf
            sqlstr &= "      INNER JOIN TC_Sub_Categoria_Clienti ON " & vbCrLf
            sqlstr &= "         TD_Clienti.TD_Clienti_Categoria = TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice " & vbCrLf
            sqlstr &= "      LEFT OUTER JOIN TW_Clienti ON " & vbCrLf
            sqlstr &= "         TD_Clienti.TC_Soci_Codice = TW_Clienti.TC_Soci_Codice " & vbCrLf
            sqlstr &= "         And TD_Clienti.TC_Soci_Polo = TW_Clienti.TC_Soci_Polo " & vbCrLf
            sqlstr &= "         And TD_Clienti.TD_Clienti_Codice = TW_Clienti.TW_Clienti_Codice" & vbCrLf
            ''
            sqlstr &= "         And TD_Clienti.TD_Clienti_Codice_pdc = TW_Clienti.TW_Clienti_Codice_pdc" & vbCrLf

            sqlstr &= " WHERE  " & vbCrLf
            sqlstr &= "           (TD_Clienti.TD_Clienti_Stato = 0) " & vbCrLf
            sqlstr &= "       AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ")  " & vbCrLf
            sqlstr &= "       AND (TD_Clienti.TD_Clienti_Periodo = " & datariferimento & ") " & vbCrLf
            sqlstr &= "       AND (TW_Clienti.TW_Clienti_Periodo_Inizio_Validita IS NULL OR TW_Clienti.TW_Clienti_Periodo_Fine_Validita IS NULL) " & vbCrLf
            'sqlstr &= "       OR  (TD_Clienti.TD_Clienti_Stato = 0) " & vbCrLf
            'sqlstr &= "       AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ") " & vbCrLf
            'sqlstr &= "       AND (TD_Clienti.TD_Clienti_Periodo = " & datariferimento & ") " & vbCrLf
            'sqlstr &= "       AND (TW_Clienti.TW_Clienti_Periodo_Fine_Validita IS NULL)" & vbCrLf
            sqlstr &= "  )" & vbCrLf
            '

            Dim sqlCommandTemp As New SqlCommand
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandType = System.Data.CommandType.Text
            strlog.Append(Now.ToLongTimeString & " 1 - inserimento nuovi clienti tabella TW_CLIENTI : ")

            Application.DoEvents()
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                '   sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try



            ''modifica dello stato per nuovi inserimenti su TD
            '
            'sqlstr = ""
            'sqlstr &= " UPDATE    TD_Clienti_20 " & vbCrLf
            'sqlstr &= " SET              TD_Clienti_Stato = -3" & vbCrLf
            'sqlstr &= " WHERE     (TD_Clienti_Periodo = " & datariferimento & ") " & vbCrLf
            'sqlstr &= "           AND (" & vbCrLf
            'sqlstr &= "           (CAST(TC_Soci_Codice AS char(4)) + CAST(TC_Soci_Polo AS char(4)) + CAST(TC_Soci_Codice AS char(4)) + CAST(TD_Clienti_Codice AS char(8))) " & vbCrLf
            'sqlstr &= "           IN" & vbCrLf
            'sqlstr &= "           (SELECT " & vbCrLf
            'sqlstr &= "             CAST(TD_Clienti.TC_Soci_Codice AS char(4)) + CAST(TD_Clienti.TC_Soci_Polo AS char(4)) + CAST(TD_Clienti.TC_Soci_Codice AS char(4)) + CAST(TD_Clienti.TD_Clienti_Codice AS char(8)) AS Expr1" & vbCrLf
            'sqlstr &= "            FROM  TD_Clienti_20 td_clienti " & vbCrLf
            'sqlstr &= "                 INNER JOIN TC_Sub_Categoria_Clienti ON " & vbCrLf
            'sqlstr &= "                     TD_Clienti.TD_Clienti_Categoria = TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice " & vbCrLf
            'sqlstr &= "                 LEFT OUTER JOIN TW_Clienti ON " & vbCrLf
            'sqlstr &= "                     TD_Clienti.TC_Soci_Codice = TW_Clienti.TC_Soci_Codice " & vbCrLf
            'sqlstr &= "                     And TD_Clienti.TC_Soci_Polo = TW_Clienti.TC_Soci_Polo " & vbCrLf
            'sqlstr &= "                     And TD_Clienti.TD_Clienti_Codice = TW_Clienti.TW_Clienti_Codice" & vbCrLf
            ''
            'sqlstr &= "                     And TD_Clienti.TD_Clienti_Codice_pdc = TW_Clienti.TW_Clienti_Codice_pdc" & vbCrLf
            ''

            'sqlstr &= "            WHERE (" & vbCrLf
            'sqlstr &= "                  (TD_Clienti.TD_Clienti_Stato = 0) " & vbCrLf
            'sqlstr &= "                  AND (TW_Clienti.TW_Clienti_Periodo_Inizio_Validita = " & datariferimentoINS & ") " & vbCrLf
            'sqlstr &= "                  AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ") " & vbCrLf
            'sqlstr &= "                  OR  (TD_Clienti.TD_Clienti_Stato = 0) " & vbCrLf
            'sqlstr &= "                  AND (TW_Clienti.TW_Clienti_Periodo_Fine_Validita = 999999) " & vbCrLf
            'sqlstr &= "                  AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & "))))" & vbCrLf
            ''

            '''' 1 Aprile 2023 (e non è uno scherzo!!!) - modificata query per ottimizzare tempi a causa di errore su numero lock SQL SERVER 
            '''
            sqlstr = ""
            sqlstr &= " UPDATE    TD_Clienti_20 " & vbCrLf
            sqlstr &= " SET   TD_Clienti_Stato = -3" & vbCrLf
            sqlstr &= " from TD_Clienti_20" & vbCrLf
            sqlstr &= "   inner join " & vbCrLf
            sqlstr &= "           (SELECT " & vbCrLf
            sqlstr &= " 				TD_Clienti.TC_Soci_Codice ,TD_Clienti.TC_Soci_Polo,TD_Clienti.TD_Clienti_Codice,TD_Clienti.TD_Clienti_Codice_pdc" & vbCrLf
            sqlstr &= "           FROM  TD_Clienti_20 td_clienti " & vbCrLf
            sqlstr &= "                 INNER JOIN TC_Sub_Categoria_Clienti ON " & vbCrLf
            sqlstr &= "                    TD_Clienti.TD_Clienti_Categoria = TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice " & vbCrLf
            sqlstr &= "                LEFT OUTER JOIN TW_Clienti ON " & vbCrLf
            sqlstr &= "                    TD_Clienti.TC_Soci_Codice = TW_Clienti.TC_Soci_Codice " & vbCrLf
            sqlstr &= "                    And TD_Clienti.TC_Soci_Polo = TW_Clienti.TC_Soci_Polo " & vbCrLf
            sqlstr &= "                    And TD_Clienti.TD_Clienti_Codice = TW_Clienti.TW_Clienti_Codice" & vbCrLf
            sqlstr &= "                    And TD_Clienti.TD_Clienti_Codice_pdc = TW_Clienti.TW_Clienti_Codice_pdc" & vbCrLf
            sqlstr &= "           WHERE (" & vbCrLf
            sqlstr &= "                 (TD_Clienti.TD_Clienti_Stato = 0)" & vbCrLf
            sqlstr &= "                 AND (TW_Clienti.TW_Clienti_Periodo_Inizio_Validita = " & datariferimentoINS & ")" & vbCrLf
            sqlstr &= "                 AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ") " & vbCrLf
            sqlstr &= "                 OR  (TD_Clienti.TD_Clienti_Stato = 0) " & vbCrLf
            sqlstr &= "                 AND (TW_Clienti.TW_Clienti_Periodo_Fine_Validita = 999999) " & vbCrLf
            sqlstr &= "                 AND (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & "))) TD" & vbCrLf
            sqlstr &= "			  on " & vbCrLf
            sqlstr &= "			  td.TC_Soci_Codice= TD_Clienti_20.TC_Soci_Codice" & vbCrLf
            sqlstr &= "			  and" & vbCrLf
            sqlstr &= "			  td.TD_Clienti_Codice= TD_Clienti_20.TD_Clienti_Codice" & vbCrLf
            sqlstr &= "			  and" & vbCrLf
            sqlstr &= "			  td.TD_Clienti_Codice_pdc= TD_Clienti_20.TD_Clienti_Codice_pdc" & vbCrLf
            sqlstr &= " WHERE     (TD_Clienti_20.TD_Clienti_Periodo = " & datariferimento & ")" & vbCrLf
            '''
            strlog.Append(Now.ToLongTimeString & " 2 - modifica dello stato per nuovi inserimenti su TD : ")

            Application.DoEvents()
            ' Dim sqlCommandTemp As New SqlCommand
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()

            '---inserimento delle nuove istanze dei dati trovati
            sqlstr = ""
            sqlstr &= " INSERT INTO TW_Clienti (" & vbCrLf
            sqlstr &= "     TC_Soci_Codice ," & vbCrLf
            sqlstr &= "     TC_Soci_Polo ," & vbCrLf
            sqlstr &= "     TW_Clienti_Codice ," & vbCrLf
            sqlstr &= "     TW_Clienti_Codice_PDC ," & vbCrLf
            sqlstr &= "     TW_Clienti_Periodo_Inizio_Validita ," & vbCrLf
            sqlstr &= "     TW_Clienti_Periodo_Fine_Validita ," & vbCrLf
            sqlstr &= "     TW_Clienti_Cap ," & vbCrLf
            sqlstr &= "     TW_Clienti_Localita ," & vbCrLf
            sqlstr &= "     TC_Macro_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Sub_Categoria_Codice ," & vbCrLf
            sqlstr &= "     TC_Province_Codice ," & vbCrLf
            sqlstr &= "     TW_Clienti_Descrizione ," & vbCrLf
            sqlstr &= "     TW_Clienti_Agente ," & vbCrLf
            sqlstr &= "     TW_Clienti_Ragione_Sociale ," & vbCrLf
            sqlstr &= "     TW_Clienti_P_IVA ," & vbCrLf
            sqlstr &= "     TW_Clienti_C_Fiscale" & vbCrLf

            '' LUGLIO 2015 - nuovi campi 
            sqlstr &= "     ,TW_Clienti_Insegna " & vbCrLf
            sqlstr &= "     ,TW_Clienti_Telefono_Pdc " & vbCrLf
            sqlstr &= "     ,TW_Clienti_Fax_Pdc " & vbCrLf
            sqlstr &= "     ,TW_Clienti_EMail_Pdc " & vbCrLf
            sqlstr &= "     ,TI_Clienti_Codice " & vbCrLf
            sqlstr &= "     ,TI_Clienti_Codice_Pdc " & vbCrLf
            '' LUGLIO 2015 - nuovo campo indirizzo
            sqlstr &= "     ,TW_Clienti_Indirizzo " & vbCrLf

            sqlstr &= "     )  (" & vbCrLf

            sqlstr &= " SELECT     " & vbCrLf
            sqlstr &= "     TD_Clienti.TC_Soci_Codice, " & vbCrLf
            sqlstr &= "     TD_Clienti.TC_Soci_Polo, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice_Pdc, " & vbCrLf
            sqlstr &= "     " & datariferimentoINS & ", " & vbCrLf
            sqlstr &= "     999999 AS TW_Clienti_Periodo_Fine_Validita, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Cap, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Localita, " & vbCrLf
            sqlstr &= "     TC_Sub_Categoria_Clienti.TC_Macro_Categoria_Codice, " & vbCrLf
            sqlstr &= "     TC_Sub_Categoria_Clienti.TC_Categoria_Codice, " & vbCrLf
            sqlstr &= "     TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Provincia," & vbCrLf
            '' LUGLIO 2015 - metto il pcd sulla descrizione
            'sqlstr &= "     TD_Clienti.TI_Clienti_Codice," & vbCrLf
            sqlstr &= "     TD_Clienti.TI_Clienti_Codice_Pdc," & vbCrLf
            sqlstr &= "     rtrim(TD_Clienti.TI_Clienti_Agente) as TI_Clienti_Agente, " & vbCrLf
            sqlstr &= "     TD_Clienti.TI_Clienti_Ragione_Sociale ," & vbCrLf
            sqlstr &= "     TD_Clienti.TI_Clienti_P_IVA ," & vbCrLf
            sqlstr &= "     TD_Clienti.TI_Clienti_C_Fiscale " & vbCrLf
            '' LUGLIO 2015 - nuovi campi 
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Insegna " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Telefono_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Fax_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_EMail_Pdc " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Codice " & vbCrLf
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Codice_Pdc " & vbCrLf
            '' LUGLIO 2015 - nuovo campo indirizzo
            sqlstr &= "     ,TD_Clienti.TI_Clienti_Indirizzo_Pdc " & vbCrLf
            '--
            sqlstr &= " FROM   TD_Clienti_20    TD_Clienti " & vbCrLf
            sqlstr &= "              INNER JOIN TC_Sub_Categoria_Clienti ON " & vbCrLf
            sqlstr &= "                       TD_Clienti.TD_Clienti_Categoria = TC_Sub_Categoria_Clienti.TC_Sub_Categoria_Codice" & vbCrLf
            sqlstr &= "              LEFT OUTER JOIN TW_Clienti ON " & vbCrLf
            sqlstr &= "                       TD_Clienti.TD_Clienti_Periodo < TW_Clienti.TW_Clienti_Periodo_Fine_Validita  " & vbCrLf
            sqlstr &= "                       AND " & vbCrLf
            sqlstr &= "                       TD_Clienti.TD_Clienti_Periodo > TW_Clienti.TW_Clienti_Periodo_Inizio_Validita  " & vbCrLf
            sqlstr &= "                       AND " & vbCrLf
            sqlstr &= "                       TD_Clienti.TC_Soci_Codice = TW_Clienti.TC_Soci_Codice  " & vbCrLf
            sqlstr &= "                       AND " & vbCrLf
            sqlstr &= "                       TD_Clienti.TC_Soci_Polo = TW_Clienti.TC_Soci_Polo " & vbCrLf
            sqlstr &= "                       AND " & vbCrLf
            sqlstr &= "                       TD_Clienti.TD_Clienti_Codice = TW_Clienti.TW_Clienti_Codice" & vbCrLf
            sqlstr &= "                       AND " & vbCrLf
            sqlstr &= "                       TD_Clienti.TD_Clienti_Codice_pdc = TW_Clienti.TW_Clienti_Codice_pdc" & vbCrLf
            sqlstr &= " WHERE     " & vbCrLf
            sqlstr &= "         (TD_Clienti.TD_Clienti_Stato = 0) AND "
            sqlstr &= "         (TD_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
            ''  Dicembre 2021 --  corretta la condizione per esistenti su TW_Clienti -- causa doppioni e mancanti
            'sqlstr &= "         (TW_Clienti.TW_Clienti_Periodo_Fine_Validita IS NOT NULL) AND " & vbCrLf
            'sqlstr &= "         (TW_Clienti.TW_Clienti_Periodo_Inizio_Validita IS NOT NULL) AND " & vbCrLf

            sqlstr &= "         (TW_Clienti.TW_Clienti_Periodo_Fine_Validita IS NULL) AND " & vbCrLf
            sqlstr &= "         (TW_Clienti.TW_Clienti_Periodo_Inizio_Validita IS NULL) AND " & vbCrLf


            sqlstr &= "         (TD_Clienti.TD_Clienti_Periodo = " & datariferimento & ")" & vbCrLf
            sqlstr &= "  )" & vbCrLf
            '

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 3 - inserimento delle nuove istanze dei dati trovati : ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()



            ' Update categorie clienti

            sqlstr = ""
            sqlstr &= " UPDATE TD_Clienti_20" & vbCrLf


            sqlstr &= "     SET   TD_clienti_stato = 0 " & vbCrLf



            sqlstr &= " from tw_clienti" & vbCrLf
            sqlstr &= "     inner join TD_Clienti_20 td_clienti on " & vbCrLf

            sqlstr &= "         tw_clienti.tc_soci_codice = td_clienti.tc_soci_codice and " & vbCrLf
            sqlstr &= "         tw_clienti.tc_soci_polo = td_clienti.tc_soci_polo and " & vbCrLf
            sqlstr &= "         tw_clienti.tw_clienti_codice = td_clienti.td_clienti_codice  and " & vbCrLf

            sqlstr &= "         tw_clienti.tw_clienti_codice_pdc = td_clienti.td_clienti_codice_pdc  " & vbCrLf

            sqlstr &= "     inner join tc_sub_categoria_clienti on " & vbCrLf
            sqlstr &= "         tc_sub_categoria_clienti.tc_sub_categoria_codice = td_clienti.td_clienti_categoria " & vbCrLf

            sqlstr &= " WHERE tw_clienti.tc_soci_codice= " & CodiceSocio.Trim & " and " & vbCrLf
            sqlstr &= "       td_clienti.td_clienti_categoria<>tw_clienti.tc_sub_categoria_codice and " & vbCrLf
            sqlstr &= "       td_clienti.td_clienti_categoria>0 and " & vbCrLf
            sqlstr &= "       td_clienti_periodo=" & datariferimento & " " & vbCrLf

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 3 - Update Stato clienti su TD_Clienti ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " UPDATE TW_Clienti" & vbCrLf
            sqlstr &= " SET   tc_sub_categoria_codice = td_clienti.td_clienti_categoria ," & vbCrLf
            sqlstr &= "       tc_categoria_codice = tc_sub_categoria_clienti.tc_categoria_codice ," & vbCrLf
            sqlstr &= "       tc_macro_categoria_codice = tc_sub_categoria_clienti.tc_macro_categoria_codice " & vbCrLf
            sqlstr &= " from tw_clienti " & vbCrLf
            sqlstr &= "     inner join td_clienti_20 td_clienti on " & vbCrLf
            sqlstr &= "         tw_clienti.tc_soci_codice = td_clienti.tc_soci_codice " & vbCrLf
            sqlstr &= "         and " & vbCrLf
            sqlstr &= "         tw_clienti.tc_soci_polo = td_clienti.tc_soci_polo " & vbCrLf
            sqlstr &= "         and " & vbCrLf
            sqlstr &= "         Tw_Clienti.Ti_clienti_Codice = td_clienti.Ti_clienti_Codice  " & vbCrLf
            sqlstr &= "         and " & vbCrLf
            sqlstr &= "         Tw_Clienti.Ti_clienti_Codice_pdc = td_clienti.Ti_clienti_Codice_pdc  " & vbCrLf
            sqlstr &= "     inner join tc_sub_categoria_clienti on " & vbCrLf
            sqlstr &= "         tc_sub_categoria_clienti.tc_sub_categoria_codice = td_clienti.td_clienti_categoria " & vbCrLf
            sqlstr &= " WHERE tw_clienti.tc_soci_codice= " & CodiceSocio.Trim & " and " & vbCrLf
            sqlstr &= "       td_clienti.td_clienti_categoria<>tw_clienti.tc_sub_categoria_codice and " & vbCrLf
            sqlstr &= "       td_clienti.td_clienti_categoria<>0" & vbCrLf

            '' Maggio 2023
            ''  forzatura aggiornamento categorie per tutti i dati del socio indipendentemente dal periodo
            ''  
            ''
            ''  sqlstr &= "       And " & vbCrLf
            ''  sqlstr &= "       td_clienti_periodo=" & datariferimento & " " & vbCrLf


            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 3a - Update categorie clienti su TW_Clienti ")

                Application.DoEvents()
                Try
                    Dim mrecords As Integer = sqlCommandTemp.ExecuteScalar() '' .ExecuteNonQuery()
                    strlog.Append("Record aggiornati : ").Append(mrecords.ToString).Append("   -  OK").Append(vbCrLf)
                Catch ex As Exception
                    '' MsgBox(ex.Message.ToString, MsgBoxStyle.Critical, "Aggiornamento Categorie CLienti")
                    strlog.Append("*** ERRORE ** ").Append(ex.Message.ToString).Append(vbCrLf)
                End Try

            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try


            Application.DoEvents()
            sqlstr = ""

            ' marzo 2016 - forzo aggiornamento agente su tw_clienti a partire dalla TI_Clienti


            'sqlstr &= " UPDATE TW_Clienti" & vbCrLf
            'sqlstr &= "     SET   tw_clienti_agente = td_clienti.ti_clienti_agente " & vbCrLf
            'sqlstr &= " from tw_clienti " & vbCrLf
            'sqlstr &= "     inner join td_clienti_20 td_clienti on " & vbCrLf
            'sqlstr &= "         tw_clienti.tc_soci_codice = td_clienti.tc_soci_codice " & vbCrLf
            'sqlstr &= "         and " & vbCrLf
            'sqlstr &= "         tw_clienti.tc_soci_polo = td_clienti.tc_soci_polo " & vbCrLf
            'sqlstr &= "         and " & vbCrLf
            'sqlstr &= "         tw_clienti.tw_clienti_codice = td_clienti.td_clienti_codice  " & vbCrLf
            'sqlstr &= "         and " & vbCrLf
            'sqlstr &= "         tw_clienti.tw_clienti_codice_pdc = td_clienti.td_clienti_codice_pdc  " & vbCrLf

            'sqlstr &= " WHERE tw_clienti.tc_soci_codice= " & CodiceSocio.Trim & " and " & vbCrLf
            'sqlstr &= "       td_clienti.ti_clienti_agente<>tw_clienti.tw_clienti_agente  " & vbCrLf

            'sqlstr &= " UPDATE TW_Clienti" & vbCrLf
            'sqlstr &= "     SET   tw_clienti_agente = td_clienti.ti_clienti_agente " & vbCrLf
            'sqlstr &= " from tw_clienti " & vbCrLf
            'sqlstr &= "     inner join ti_clienti td_clienti on " & vbCrLf
            'sqlstr &= "     tw_clienti.tc_soci_codice = td_clienti.tc_soci_codice" & vbCrLf
            'sqlstr &= "     and " & vbCrLf
            'sqlstr &= "     tw_clienti.tc_soci_polo = td_clienti.tc_soci_polo" & vbCrLf
            'sqlstr &= "     and " & vbCrLf
            'sqlstr &= "     tw_clienti.ti_clienti_codice = td_clienti.ti_clienti_codice" & vbCrLf
            'sqlstr &= "     and " & vbCrLf
            'sqlstr &= "     tw_clienti.ti_clienti_codice_pdc = td_clienti.ti_clienti_codice_pdc" & vbCrLf

            'sqlstr &= " WHERE tw_clienti.tc_soci_codice= " & CodiceSocio.Trim & " and " & vbCrLf
            'sqlstr &= "       td_clienti.ti_clienti_agente<>tw_clienti.tw_clienti_agente  " & vbCrLf


            '' maggio 2016 -  aggiorno agenti e dati di dettaglio a partire dalla ti_clienti
            '' insegna - telefono - fax - ecc
            sqlstr &= " UPDATE TW_Clienti" & vbCrLf
            sqlstr &= "     SET   " & vbCrLf
            sqlstr &= "     tw_clienti_agente           = rtrim(td_clienti.ti_clienti_agente) " & vbCrLf
            sqlstr &= "     ,TW_Clienti_Ragione_Sociale = rtrim(TD_Clienti.TI_Clienti_Ragione_Sociale)  " & vbCrLf
            sqlstr &= "     ,TW_Clienti_P_IVA           = TD_Clienti.TI_Clienti_P_IVA   " & vbCrLf
            sqlstr &= "     ,TW_Clienti_C_Fiscale       = TD_Clienti.TI_Clienti_C_Fiscale" & vbCrLf
            sqlstr &= "     ,TW_Clienti_Insegna         = rtrim(TD_Clienti.TI_Clienti_Insegna)" & vbCrLf
            sqlstr &= "     ,TW_Clienti_Telefono_Pdc    = TD_Clienti.TI_Clienti_Telefono_Pdc" & vbCrLf
            sqlstr &= "     ,TW_Clienti_Fax_Pdc         = TD_Clienti.TI_Clienti_Fax_Pdc" & vbCrLf
            sqlstr &= "     ,TW_Clienti_EMail_Pdc       = TD_Clienti.TI_Clienti_EMail_Pdc" & vbCrLf
            sqlstr &= "     ,TW_Clienti_Indirizzo       = TD_Clienti.TI_Clienti_Indirizzo_Pdc" & vbCrLf
            sqlstr &= " from tw_clienti " & vbCrLf
            sqlstr &= "     inner join ti_clienti td_clienti on " & vbCrLf
            sqlstr &= "     tw_clienti.tc_soci_codice = td_clienti.tc_soci_codice" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     tw_clienti.tc_soci_polo = td_clienti.tc_soci_polo" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     tw_clienti.ti_clienti_codice = td_clienti.ti_clienti_codice" & vbCrLf
            sqlstr &= "     and " & vbCrLf
            sqlstr &= "     tw_clienti.ti_clienti_codice_pdc = td_clienti.ti_clienti_codice_pdc" & vbCrLf

            sqlstr &= " WHERE tw_clienti.tc_soci_codice= " & CodiceSocio.Trim & vbCrLf


            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 3b - Update Dati anagrafici clienti su TW_Clienti ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            strlog.Append(Now.ToLongTimeString & " 4 - Vendite - pulizia situazione ").Append(vbCrLf)

            Application.DoEvents()
            '' vendita
            '' ripulisco la situazione per socio periodo prima di inserire i nuovi dati
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TW_vendite_20"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") AND (TW_vendite_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 4a - Cancellazione TW_Vendite_20 ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TW_vendite"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") AND (TW_vendite_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 4b - Cancellazione TW_Vendite ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            ''''''''''''''''''''''''''''''''''''''
            '' inserimento dei valori di vendita solo per i codici articoli senza modifiche - 21/12/2005
            '' per gli articoli modificati ci sarà un giro apposito di ricerca del codice corretto
            ''
            ''
            '' ------------------ articolo non modificato : condizione --> data fine validità = null
            ''
            ''
            strlog.Append(Now.ToLongTimeString & " 5 - inserimento valori di vendita per codici articolo senza modifiche (data fine validità = null) ")

            Application.DoEvents()

            '[TC_Soci_Codice] [int] NOT NULL,
            '[TC_Soci_Polo] [int] NOT NULL,
            '[TW_Vendite_Periodo] [int] NOT NULL,
            '[TW_Clienti_Codice] [int] NOT NULL,
            '[TW_Vendite_Pdc] [int] NOT NULL,
            '[TC_Articoli_Codice] [int] NOT NULL,
            '[TW_Vendite_Data_DDT] [datetime] NOT NULL,
            '[TW_Vendite_Numero_DDT] [char](12) NOT NULL,
            '[TW_Vendite_Pezzi] [int] NULL,
            '[TW_Vendite_Valore] [float] NULL,
            '[TW_Vendite_Volume] [float] NULL,
            '[TW_Vendite_Promozione] [float] NULL,
            '[TW_Vendite_QtaPromo] [int] NULL,
            '[TW_Vendite_Colli] [float] NULL,
            '[TW_Vendite_Tipo_Doc] [char](1) NULL,
            '[TW_Vendite_Filiale] [char](8) NULL,
            '[TW_Vendite_Listino] [float] NULL,
            '[TW_Vendite_Omaggi] [int] NULL,



            sqlstr = ""
            sqlstr &= " Insert into TW_vendite_20 " & vbCrLf
            sqlstr &= " (" & vbCrLf
            sqlstr &= " TC_Soci_Codice," & vbCrLf
            sqlstr &= " TC_Soci_Polo," & vbCrLf
            sqlstr &= " TW_Vendite_Periodo," & vbCrLf
            sqlstr &= " TW_Clienti_Codice ," & vbCrLf
            sqlstr &= " TW_Vendite_Pdc ," & vbCrLf
            sqlstr &= " TC_Articoli_Codice," & vbCrLf

            sqlstr &= " TW_Vendite_Data_DDT ," & vbCrLf
            sqlstr &= " TW_Vendite_Numero_DDT ," & vbCrLf

            sqlstr &= " TW_Vendite_Pezzi," & vbCrLf
            sqlstr &= " TW_Vendite_Valore," & vbCrLf
            sqlstr &= " TW_Vendite_Volume," & vbCrLf
            sqlstr &= " TW_Vendite_Promozione," & vbCrLf
            sqlstr &= " TW_Vendite_QtaPromo," & vbCrLf
            sqlstr &= " TW_Vendite_Colli," & vbCrLf

            sqlstr &= "TW_Vendite_Tipo_Doc, " & vbCrLf
            sqlstr &= "TW_Vendite_Filiale, " & vbCrLf
            sqlstr &= "TW_Vendite_Listino, " & vbCrLf
            sqlstr &= "TW_Vendite_Omaggi, " & vbCrLf
            sqlstr &= "TI_Articoli_Codice  " & vbCrLf
            '' numero e data ordine (validi solo per soci SmartHoreca) 
            ''      sulla struttura TI_vendite i dati non sono valorizzati per WH e WH 2.0
            '' maggio 2016
            'sqlstr &= ",TW_Vendite_Id_Ordine, " & vbCrLf
            'sqlstr &= "TW_Vendite_Data_Ordine  " & vbCrLf
            '
            '
            '
            '' giugno 2022 -- inserito codice agente ordine

            sqlstr &= ",TW_Vendite_Agente_Ordine,  " & vbCrLf
            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= " TI_Clienti_Codice ," & vbCrLf
            sqlstr &= " TI_Clienti_Codice_Pdc" & vbCrLf

            sqlstr &= " ) " & vbCrLf


            sqlstr &= " SELECT " & vbCrLf
            sqlstr &= " TI_Vendite.TC_Soci_Codice, " & vbCrLf
            sqlstr &= " TI_Vendite.TC_Soci_Polo, " & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Periodo, " & vbCrLf
            sqlstr &= " TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= " TD_Clienti.TD_Clienti_Codice_Pdc, " & vbCrLf
            sqlstr &= " TD_Articoli.TC_Articoli_Codice, " & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Data_DDT ," & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Numero_DDT ," & vbCrLf


            If Struttura_socio.FattoreConversione.Trim = "2" Then
                'Confezioni
                '' luglio 2015 - gli omaggi sono già sommati in fase di import dei dati di vendita
                If CorrettoQxC Then
                    ''sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) + (TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TI_ARTICOLI_QxC )) AS Pezzi," & vbCrLf
                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) ) AS Pezzi," & vbCrLf
                Else
                    ''sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) + (TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TD_ARTICOLI_Corretto_QxC )) AS Pezzi," & vbCrLf
                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) ) AS Pezzi," & vbCrLf

                End If
            Else
                'Unità
                ''sqlstr &= " SUM(TI_Vendite.TI_Vendite_Pezzi) + SUM(TI_Vendite.TI_Vendite_Omaggi) AS Pezzi, " & vbCrLf
                sqlstr &= " SUM(TI_Vendite.TI_Vendite_Pezzi) AS Pezzi, " & vbCrLf
            End If
            sqlstr &= " SUM(TI_Vendite.TI_Vendite_Valore) AS Valore, " & vbCrLf


            sqlstr &= " 0 AS volume, " & vbCrLf
            sqlstr &= " 0 AS Promozione, " & vbCrLf
            sqlstr &= " 0 AS QTAPromozione," & vbCrLf

            sqlstr &= " 0 AS colli," & vbCrLf
            ''
            ''
            sqlstr &= "TI_Vendite.TI_Vendite_Tipo_Doc, " & vbCrLf
            sqlstr &= "TI_Vendite.TI_Vendite_Filiale, " & vbCrLf

            '' aprile 2015 - test su flag listino pezzi(1) o Confezioni(2)
            '' solo se anche il flag sui pezzi è confezioni(2)

            'sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf

            If Struttura_socio.FattoreConversione.Trim = "2" Then
                If Struttura_socio.FattoreConversioneListino.Trim = "2" Then
                    'Confezioni
                    If CorrettoQxC Then
                        sqlstr &= " avg(TI_Vendite.TI_Vendite_Listino / TD_Articoli.TI_ARTICOLI_QxC ) AS Listino, " & vbCrLf
                    Else
                        sqlstr &= " avg(TI_Vendite.TI_Vendite_Listino / TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Listino, " & vbCrLf
                    End If
                Else
                    ' unità
                    sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf
                End If
            Else
                ' unità
                sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf
            End If
            If Struttura_socio.FattoreConversione.Trim = "2" Then
                'Confezioni
                If CorrettoQxC Then
                    sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TI_ARTICOLI_QxC ) AS Omaggi " & vbCrLf
                Else
                    sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Omaggi " & vbCrLf

                End If
            Else
                'Unità
                sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi) AS Omaggi  " & vbCrLf
            End If
            sqlstr &= " ,TI_Vendite.TI_Articoli_Codice " & vbCrLf

            '' maggio 2016
            'sqlstr &= ",TI_Vendite_Id_Ordine, " & vbCrLf
            'sqlstr &= ",TI_Vendite_Data_Ordine  " & vbCrLf


            '' giugno 2022 -- inserito codice agente ordine
            sqlstr &= " ,Case when isnull(Ti_Vendite.TI_Vendite_Agente_Ordine,'') = '' then TD_Clienti.TI_Clienti_Agente else Ti_Vendite.TI_Vendite_Agente_Ordine end as Agente_ordine,"

            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= " TD_Clienti.TI_Clienti_Codice ," & vbCrLf
            sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

            sqlstr &= " FROM  TC_Articoli " & vbCrLf
            sqlstr &= " INNER JOIN  TD_Articoli ON " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf
            sqlstr &= " RIGHT OUTER JOIN TI_Vendite ON " & vbCrLf
            sqlstr &= "     TD_Articoli.TI_Articoli_Codice = TI_Vendite.TI_Articoli_Codice " & vbCrLf
            sqlstr &= "     And " & vbCrLf
            sqlstr &= "     TD_Articoli.TC_Soci_Codice = TI_Vendite.TC_Soci_Codice " & vbCrLf
            sqlstr &= "     And " & vbCrLf
            sqlstr &= "     TD_Articoli.TC_Soci_Polo = TI_Vendite.TC_Soci_Polo " & vbCrLf
            sqlstr &= " LEFT OUTER JOIN TD_Clienti_20 TD_Clienti ON " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Codice = TD_Clienti.TC_Soci_Codice" & vbCrLf
            sqlstr &= "     And " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Polo = TD_Clienti.TC_Soci_Polo  " & vbCrLf
            sqlstr &= "     And " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Clienti_Codice = TD_Clienti.TI_Clienti_Codice" & vbCrLf
            sqlstr &= "     And " & vbCrLf
            sqlstr &= "     TI_Vendite.ti_Vendite_Pdc = TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

            sqlstr &= " WHERE (" & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Pezzi <> 0  or TI_Vendite.TI_Vendite_Omaggi <> 0) AND " & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Stato <= 0) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TD_Articoli_Stato = 0) AND " & vbCrLf
            sqlstr &= "     (TC_Articoli.TC_Articoli_Data_Fine_Validita IS NULL)) " & vbCrLf
            sqlstr &= " OR" & vbCrLf
            sqlstr &= "     ((TD_Clienti.TD_Clienti_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Stato <= 0) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TD_Articoli_Stato = 0) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Valore <> 0  or TI_Vendite.TI_Vendite_Omaggi <> 0) AND " & vbCrLf
            sqlstr &= "     (TC_Articoli.TC_Articoli_Data_Fine_Validita IS NULL))" & vbCrLf
            sqlstr &= " GROUP BY " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Codice, " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Polo, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Periodo, " & vbCrLf
            sqlstr &= "     TI_Vendite_Data_DDT," & vbCrLf
            sqlstr &= "     TI_Vendite_Numero_DDT," & vbCrLf
            sqlstr &= "     TD_Articoli.TC_Articoli_Codice," & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice_Pdc," & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Tipo_Doc, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Filiale, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Pdc, " & vbCrLf
            sqlstr &= " --    TI_Vendite.TI_Vendite_Listino, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Data_Attivazione, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Data_Fine_Validita, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Codice_Padre, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Codice_Figlio," & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Articoli_Codice " & vbCrLf
            sqlstr &= "     ,Case when isnull(Ti_Vendite.TI_Vendite_Agente_Ordine,'') = '' then TD_Clienti.TI_Clienti_Agente else Ti_Vendite.TI_Vendite_Agente_Ordine end," & vbCrLf
            '' maggio 2016
            'sqlstr &= "     ,TI_Vendite_Id_Ordine, " & vbCrLf
            'sqlstr &= "     ,TI_Vendite_Data_Ordine  " & vbCrLf


            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= " TD_Clienti.TI_Clienti_Codice ," & vbCrLf
            sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            ''
            ''''' fase di verifica dei dati per codici articolo con padre /figlio impostato
            ''
            strlog.Append(Now.ToLongTimeString & " 6 - verifica dei dati per codici articolo con padre /figlio impostato ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " SELECT " & vbCrLf

            sqlstr &= " TI_Vendite.TC_Soci_Codice, " & vbCrLf
            sqlstr &= " TI_Vendite.TC_Soci_Polo, " & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Periodo, " & vbCrLf
            sqlstr &= " TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= " TD_Clienti.TD_Clienti_Codice_Pdc, " & vbCrLf
            sqlstr &= " TD_Articoli.TC_Articoli_Codice, " & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Data_DDT ," & vbCrLf
            sqlstr &= " TI_Vendite.TI_Vendite_Numero_DDT ," & vbCrLf


            If Struttura_socio.FattoreConversione.Trim = "2" Then
                'Confezioni
                '' luglio 2015 - gli omaggi sono già sommati in fase di import dei dati di vendita
                If CorrettoQxC Then
                    ''                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) + (TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TI_ARTICOLI_QxC )) AS Pezzi," & vbCrLf
                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) ) AS Pezzi," & vbCrLf
                Else
                    ''                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) + (TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TD_ARTICOLI_Corretto_QxC )) AS Pezzi," & vbCrLf
                    sqlstr &= " SUM((TI_Vendite.TI_Vendite_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) ) AS Pezzi," & vbCrLf

                End If
            Else
                'Unità
                ''sqlstr &= " SUM(TI_Vendite.TI_Vendite_Pezzi + TI_Vendite.TI_Vendite_Omaggi) AS Pezzi, " & vbCrLf
                sqlstr &= " SUM(TI_Vendite.TI_Vendite_Pezzi) AS Pezzi, " & vbCrLf
            End If
            sqlstr &= " SUM(TI_Vendite.TI_Vendite_Valore) AS Valore, " & vbCrLf


            sqlstr &= " 0 AS volume, " & vbCrLf
            sqlstr &= " 0 AS Promozione, " & vbCrLf
            sqlstr &= " 0 AS QTAPromozione," & vbCrLf

            sqlstr &= " 0 AS colli," & vbCrLf
            ''
            ''
            sqlstr &= "TI_Vendite.TI_Vendite_Tipo_Doc, " & vbCrLf
            sqlstr &= "TI_Vendite.TI_Vendite_Filiale, " & vbCrLf


            '' aprile 2015 - test su flag listino pezzi(1) o Confezioni(2)
            '' solo se anche il flag sui pezzi è confezioni(2)

            'sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf

            If Struttura_socio.FattoreConversione.Trim = "2" Then
                If Struttura_socio.FattoreConversioneListino.Trim = "2" Then
                    'Confezioni
                    If CorrettoQxC Then
                        sqlstr &= " avg(TI_Vendite.TI_Vendite_Listino / TD_Articoli.TI_ARTICOLI_QxC ) AS Listino, " & vbCrLf
                    Else
                        sqlstr &= " avg(TI_Vendite.TI_Vendite_Listino / TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Listino, " & vbCrLf

                    End If
                Else
                    ' unità
                    sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf
                End If
            Else
                ' unità
                sqlstr &= "avg(TI_Vendite.TI_Vendite_Listino) as Listino, " & vbCrLf
            End If




            If Struttura_socio.FattoreConversione.Trim = "2" Then
                'Confezioni
                If CorrettoQxC Then
                    sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TI_ARTICOLI_QxC ) AS Omaggi " & vbCrLf
                Else
                    sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Omaggi " & vbCrLf

                End If
            Else
                'Unità
                sqlstr &= " SUM(TI_Vendite.TI_Vendite_Omaggi) AS Omaggi  " & vbCrLf
            End If

            sqlstr &= " ,TI_Vendite.TI_Articoli_Codice " & vbCrLf


            sqlstr &= " ,TC_Articoli.TC_Articoli_Data_Attivazione," & vbCrLf
            sqlstr &= " TC_Articoli.TC_Articoli_Data_Fine_Validita, " & vbCrLf
            sqlstr &= " TC_Articoli.TC_Articoli_Codice_Padre, " & vbCrLf
            sqlstr &= " TC_Articoli.TC_Articoli_Codice_Figlio" & vbCrLf
            '' maggio 2016
            'sqlstr &= ",TI_Vendite_Id_Ordine, " & vbCrLf
            'sqlstr &= ",TI_Vendite_Data_Ordine  " & vbCrLf

            '' giugno 2022 -- inserito codice agente ordine
            sqlstr &= " ,Case when isnull(Ti_Vendite.TI_Vendite_Agente_Ordine,'') = '' then TD_Clienti.TI_Clienti_Agente else Ti_Vendite.TI_Vendite_Agente_Ordine end as Agente_ordine," & vbCrLf

            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= " TD_Clienti.TI_Clienti_Codice ," & vbCrLf
            sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf

            sqlstr &= " FROM         TC_Articoli " & vbCrLf
            sqlstr &= "     INNER JOIN TD_Articoli ON " & vbCrLf
            sqlstr &= "             TC_Articoli.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf
            sqlstr &= "             and TD_Articoli.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
            sqlstr &= "     RIGHT OUTER JOIN TI_Vendite ON " & vbCrLf
            sqlstr &= "             TD_Articoli.TI_Articoli_Codice = TI_Vendite.TI_Articoli_Codice AND" & vbCrLf
            sqlstr &= "             TD_Articoli.TC_Soci_Codice = TI_Vendite.TC_Soci_Codice AND " & vbCrLf
            sqlstr &= "             TD_Articoli.TC_Soci_Polo = TI_Vendite.TC_Soci_Polo " & vbCrLf
            sqlstr &= "     LEFT OUTER JOIN TD_Clienti_20 TD_Clienti ON " & vbCrLf
            sqlstr &= "             TI_Vendite.TC_Soci_Codice = TD_Clienti.TC_Soci_Codice AND" & vbCrLf
            sqlstr &= "             TI_Vendite.TC_Soci_Polo = TD_Clienti.TC_Soci_Polo AND " & vbCrLf
            sqlstr &= "             TI_Vendite.TI_Clienti_Codice = TD_Clienti.TI_Clienti_Codice" & vbCrLf
            sqlstr &= "              And " & vbCrLf
            sqlstr &= "             TI_Vendite.ti_Vendite_Pdc = TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf
            sqlstr &= " WHERE " & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Pezzi <> 0   or TI_Vendite.TI_Vendite_Omaggi <> 0) AND " & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Stato <= 0) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TD_Articoli_Stato = 0) AND " & vbCrLf
            sqlstr &= "     (TC_Articoli.TC_Articoli_Data_Fine_Validita IS NOT NULL) " & vbCrLf
            sqlstr &= "     OR" & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
            sqlstr &= "     (TD_Clienti.TD_Clienti_Stato <= 0) AND " & vbCrLf
            sqlstr &= "     (TD_Articoli.TD_Articoli_Stato = 0) AND " & vbCrLf
            sqlstr &= "     (TI_Vendite.TI_Vendite_Valore <> 0   or TI_Vendite.TI_Vendite_Omaggi <> 0) AND " & vbCrLf
            sqlstr &= "     (TC_Articoli.TC_Articoli_Data_Fine_Validita IS NOT NULL)" & vbCrLf
            sqlstr &= " GROUP BY " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Codice, " & vbCrLf
            sqlstr &= "     TI_Vendite.TC_Soci_Polo, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Periodo, " & vbCrLf
            sqlstr &= "     TI_Vendite_Data_DDT," & vbCrLf
            sqlstr &= "     TI_Vendite_Numero_DDT," & vbCrLf
            sqlstr &= "     TD_Articoli.TC_Articoli_Codice," & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice, " & vbCrLf
            sqlstr &= "     TD_Clienti.TD_Clienti_Codice_Pdc," & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Tipo_Doc, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Filiale, " & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Vendite_Pdc, " & vbCrLf
            sqlstr &= " --    TI_Vendite.TI_Vendite_Listino, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Data_Attivazione, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Data_Fine_Validita, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Codice_Padre, " & vbCrLf
            sqlstr &= "     TC_Articoli.TC_Articoli_Codice_Figlio," & vbCrLf
            sqlstr &= "     TI_Vendite.TI_Articoli_Codice " & vbCrLf
            '' giugno 2022
            sqlstr &= "     ,Case when isnull(Ti_Vendite.TI_Vendite_Agente_Ordine,'') = '' then TD_Clienti.TI_Clienti_Agente else Ti_Vendite.TI_Vendite_Agente_Ordine end,"
            '' maggio 2016
            'sqlstr &= "     ,TI_Vendite_Id_Ordine " & vbCrLf
            'sqlstr &= "     ,TI_Vendite_Data_Ordine  " & vbCrLf
            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= " TD_Clienti.TI_Clienti_Codice ," & vbCrLf
            sqlstr &= " TD_Clienti.TI_Clienti_Codice_Pdc" & vbCrLf


            Dim cnnx As New SqlClient.SqlConnection

            Dim sqlcommandXXX As New SqlCommand
            Dim CodiceArticoloRicercato As String = ""
            Dim CodiceOriginalePrecedente As Integer = 6000
            Dim myReaderTemp As SqlClient.SqlDataReader
            Dim rsCommandTemp1 As New SqlClient.SqlCommand
            cnnx.ConnectionString = Globale_SH.StringaDiConnessione

            Using cnnx
                cnnx.Open()


                rsCommandTemp1.Connection = cnnx
                rsCommandTemp1.CommandText = sqlstr
                rsCommandTemp1.CommandTimeout = SQL_TIMEOUT

                'Debug.Print(Now())
                'Try
                '    myReaderTemp = rsCommandTemp1.ExecuteReader()
                'Catch ex As Exception
                '    Debug.Print(Now())
                '    Debug.Print("errore")
                'End Try

                'Debug.Print(Now())


                myReaderTemp = rsCommandTemp1.ExecuteReader()
                While myReaderTemp.Read()

                    'If dt.Rows.Count > 0 Then
                    '    
                    '    For Each dr In dt.Rows
                    If CodiceOriginalePrecedente <> myReaderTemp.Item("TC_Articoli_Codice") Then
                        CodiceArticoloRicercato = CercaProdottoValidoPerData(myReaderTemp("TC_Articoli_Codice"), Globale_SH.StringaDiConnessione, PeriodoRiferimento.Trim)
                    End If
                    CodiceOriginalePrecedente = myReaderTemp("TC_Articoli_Codice")
                    If CodiceArticoloRicercato <> "" Then




                        sqlstr = "insert into TW_Vendite_20 "
                        sqlstr = sqlstr & "("
                        '' old version
                        'sqlstr &= " TC_Soci_Codice,"
                        'sqlstr &= " TC_Soci_Polo,"
                        'sqlstr &= " TW_Vendite_Periodo,"
                        'sqlstr &= " TW_Clienti_Codice ,"
                        'sqlstr &= " TC_Articoli_Codice,"
                        'sqlstr &= " TW_Vendite_Pezzi,"
                        'sqlstr &= " TW_Vendite_Valore,"
                        'sqlstr &= " TW_Vendite_Volume,"
                        'sqlstr &= " TW_Vendite_Promozione,"
                        'sqlstr &= " TW_Vendite_QtaPromo,"
                        'sqlstr &= " TW_Vendite_Colli"
                        sqlstr &= " TC_Soci_Codice," & vbCrLf
                        sqlstr &= " TC_Soci_Polo," & vbCrLf
                        sqlstr &= " TW_Vendite_Periodo," & vbCrLf
                        sqlstr &= " TW_Clienti_Codice ," & vbCrLf
                        sqlstr &= " TW_Vendite_Pdc ," & vbCrLf
                        sqlstr &= " TC_Articoli_Codice," & vbCrLf
                        sqlstr &= " TW_Vendite_Data_DDT ," & vbCrLf
                        sqlstr &= " TW_Vendite_Numero_DDT ," & vbCrLf
                        sqlstr &= " TW_Vendite_Pezzi," & vbCrLf
                        sqlstr &= " TW_Vendite_Valore," & vbCrLf
                        sqlstr &= " TW_Vendite_Volume," & vbCrLf
                        sqlstr &= " TW_Vendite_Promozione," & vbCrLf
                        sqlstr &= " TW_Vendite_QtaPromo," & vbCrLf
                        sqlstr &= " TW_Vendite_Colli," & vbCrLf
                        sqlstr &= " TW_Vendite_Tipo_Doc, " & vbCrLf
                        sqlstr &= " TW_Vendite_Filiale, " & vbCrLf
                        sqlstr &= " TW_Vendite_Listino, " & vbCrLf
                        sqlstr &= " TW_Vendite_Omaggi, " & vbCrLf
                        sqlstr &= " TI_Articoli_Codice " & vbCrLf
                        '' maggio 2016
                        'sqlstr &= ",TW_Vendite_Id_Ordine " & vbCrLf
                        'sqlstr &= ",TW_Vendite_Data_Ordine  " & vbCrLf


                        '' giugno 2022 -- inserito codice agente ordine
                        sqlstr &= ",TW_Vendite_Agente_Ordine,  " & vbCrLf

                        '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
                        '' servono in fase di analisi microstrategy - cli fatturazione 
                        sqlstr &= " TI_Clienti_Codice ," & vbCrLf
                        sqlstr &= " TI_Clienti_Codice_Pdc" & vbCrLf

                        sqlstr &= " ) " & vbCrLf
                        sqlstr &= " values(" & vbCrLf




                        sqlstr = sqlstr & Trim(Str(myReaderTemp("TC_Soci_Codice"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("TC_Soci_Polo"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("TI_Vendite_Periodo"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("TD_Clienti_Codice"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("TD_Clienti_Codice_Pdc"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(CodiceArticoloRicercato) & "," & vbCrLf
                        sqlstr = sqlstr & "'" & myReaderTemp("TI_Vendite_Data_DDT").ToString.Trim & "'," & vbCrLf
                        sqlstr = sqlstr & "'" & myReaderTemp("TI_Vendite_Numero_DDT").ToString.Trim & "'," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("Pezzi"))) & "," & vbCrLf
                        sqlstr = sqlstr & Trim(Str(myReaderTemp("Valore"))) & "," & vbCrLf
                        sqlstr = sqlstr & "0," & vbCrLf ' volume
                        sqlstr = sqlstr & "0," & vbCrLf ' Promozione
                        sqlstr = sqlstr & "0," & vbCrLf ' QtaPromo
                        sqlstr = sqlstr & "0, " & vbCrLf ' colli

                        sqlstr &= "'" & myReaderTemp("TI_Vendite_Tipo_Doc").ToString.Trim & "'," & vbCrLf
                        sqlstr &= "'" & myReaderTemp("TI_Vendite_Filiale").ToString.Trim & "'," & vbCrLf
                        sqlstr &= Trim(Str(myReaderTemp("Listino"))) & " ," & vbCrLf

                        sqlstr &= Trim(Str(myReaderTemp("Omaggi"))) & "," & vbCrLf
                        sqlstr &= "'" & myReaderTemp("TI_Articoli_Codice").ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                        '' maggio 2016
                        'sqlstr &= "'" & myReaderTemp("TI_Vendite_Id_Ordine").ToString.Trim.Replace("'", "''") & "'," & vbCrLf
                        'sqlstr &= "'" & myReaderTemp("TI_Vendite_Data_Ordine").ToString.Trim.Replace("'", "''") & "'" & vbCrLf


                        '' giugno 2022 -- inserito codice agente ordine
                        sqlstr &= ",'" & myReaderTemp("Agente_ordine").ToString.Trim & "'," & vbCrLf
                        '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
                        '' servono in fase di analisi microstrategy - cli fatturazione 
                        sqlstr = sqlstr & "'" & myReaderTemp("TI_Clienti_Codice").ToString.Trim & "'," & vbCrLf
                        sqlstr = sqlstr & "'" & myReaderTemp("TI_Clienti_Codice_Pdc").ToString.Trim & "'" & vbCrLf
                        sqlstr &= " ) " & vbCrLf

                        sqlcommandXXX.Connection = cnn2
                        sqlcommandXXX.CommandText = sqlstr
                        sqlcommandXXX.CommandTimeout = SQL_TIMEOUT
                        sqlcommandXXX.CommandType = CommandType.Text
                        Try
                            sqlcommandXXX.ExecuteNonQuery()
                        Catch ex As Exception
                            strlog.Append(ex.Message.Trim).Append(vbCrLf)
                            ScriviWH_20 = False

                            '' 
                        Finally

                        End Try

                    End If
                End While
                myReaderTemp.Close()
                'rsCommandTemp1 = Nothing
                rsCommandTemp1.Dispose()
            End Using

            '    Next
            'sqlCommandTemp = Nothing
            'sqlCommandTemp.Dispose()
            'End If
            'da.TableMappings.RemoveAt(0)
            'da.SelectCommand.Connection.Close()
            'da.SelectCommand.Connection.Dispose()
            'da.SelectCommand.Connection = Nothing
            '' riempio il campo Volume usando la capacità dell'articolo dalla tabella tc_articoli

            sqlstr = ""
            sqlstr &= " UPDATE TW_Vendite_20 " & vbCrLf
            sqlstr &= " SET " & vbCrLf
            sqlstr &= "     tw_vendite_Volume = TW_Vendite.TW_Vendite_Pezzi * TC_Articoli.TC_Articoli_Capacita" & vbCrLf

            sqlstr &= " FROM         TW_Vendite_20 TW_Vendite " & vbCrLf
            sqlstr &= " INNER JOIN TC_Articoli ON " & vbCrLf
            sqlstr &= "     TW_Vendite.TC_Articoli_Codice = TC_Articoli.TC_Articoli_Codice " & vbCrLf
            sqlstr &= " WHERE     " & vbCrLf
            sqlstr &= "     TW_Vendite.TC_Soci_Codice =  " & CodiceSocio.Trim & vbCrLf
            sqlstr &= "     AND " & vbCrLf
            sqlstr &= "     TW_Vendite.TW_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(vbCrLf & Now.ToLongTimeString & "7 - Aggiornamento Volumi TW_Vendite  ")
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            If CorrettaCapacita = False Then
                sqlstr = ""
                sqlstr &= " UPDATE TW_Vendite_20 " & vbCrLf
                sqlstr &= " SET tw_vendite_Volume = TW_Vendite.TW_Vendite_Pezzi * TD_Articoli.TD_Articoli_Corretta_Capacita" & vbCrLf
                sqlstr &= " FROM  TW_Vendite_20 TW_Vendite " & vbCrLf
                sqlstr &= " INNER JOIN TD_Articoli ON " & vbCrLf
                sqlstr &= "     TW_Vendite.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf
                sqlstr &= " WHERE  " & vbCrLf
                sqlstr &= " TD_Articoli.TD_Articoli_Corretta_Capacita<>0 and " & vbCrLf
                sqlstr &= " TD_Articoli.TD_Articoli_Corretta_Capacita is not null and  " & vbCrLf
                sqlstr &= " TD_Articoli.TC_Soci_Codice = " & CodiceSocio.Trim & " And " & vbCrLf
                sqlstr &= " TW_Vendite.TC_Soci_Codice = " & CodiceSocio.Trim & " And " & vbCrLf
                sqlstr &= " TW_Vendite.TW_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf

                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    strlog.Append(Now.ToLongTimeString & " 8 - Aggiornamento Volumi TW_Vendite senza Corretta Capacità ")

                    Application.DoEvents()
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    ScriviWH_20 = False
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try

                Application.DoEvents()
            End If

            Try

                Dim NumQxCCorretti As Integer = 0

                '' Aprile 2018 -  elimino calcolo correzione QxC per i run Smarthoreca
                If Not gIsSmartHoreca Then
                    sqlstr = "begin transaction"
                    sqlCommandTemp.Connection = cnn2
                    sqlCommandTemp.CommandText = sqlstr
                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                    sqlCommandTemp.CommandType = CommandType.Text

                    'If cn.State = ConnectionState.Closed Then
                    '    cn.Open()
                    '    nonchiudere = False
                    'End If
                    sqlCommandTemp.ExecuteNonQuery()
                    'conn.Close()
                    strlog.Append(Now.ToLongTimeString & "   Gestione QxC (tw_vendite_20)").Append(vbCrLf)
                    strlog.Append(Now.ToLongTimeString & "   **** PEZZI ").Append(vbCrLf)
                    Application.DoEvents()
                    'PEZZI
                    ' Nessun cliente impostato (di conseguenza anche nessun pdc)
                    sqlstr = "UPDATE TW_Vendite_20  SET " & vbCrLf
                    sqlstr &= " TW_Vendite_20.TW_Vendite_Pezzi = " & vbCrLf
                    sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                    sqlstr &= "     when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "     else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi *  TD_Correzione_QxC_QxC end " & vbCrLf
                    '' faccio la stessa cosa sugli omaggi
                    sqlstr &= " ," & vbCrLf
                    sqlstr &= " TW_Vendite_20.TW_Vendite_Omaggi = " & vbCrLf
                    sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                    sqlstr &= "     when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "     else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi *  TD_Correzione_QxC_QxC end " & vbCrLf

                    sqlstr &= " FROM TD_Correzione_QxC " & vbCrLf
                    sqlstr &= "     inner join TW_Vendite_20  on " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice  " & vbCrLf
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf
                    sqlstr &= " where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     TD_Correzione_QxC.ti_clienti_codice=''" & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al  "

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                    '' solo cliente impostato (pdc = '') -- giugno 2015
                    sqlstr = "UPDATE TW_Vendite_20  SET " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.TW_Vendite_Pezzi = " & vbCrLf
                    sqlstr &= "     case TD_Correzione_QxC_tipo_correzione" & vbCrLf
                    sqlstr &= "         when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "         else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi *  TD_Correzione_QxC_QxC end " & vbCrLf
                    '' faccio la stessa cosa sugli omaggi
                    sqlstr &= " ," & vbCrLf
                    sqlstr &= " TW_Vendite_20.TW_Vendite_Omaggi = " & vbCrLf
                    sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                    sqlstr &= "     when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "     else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi *  TD_Correzione_QxC_QxC end " & vbCrLf

                    sqlstr &= " FROM TD_Correzione_QxC" & vbCrLf
                    sqlstr &= "      inner join TW_Vendite_20 on " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice  " & vbCrLf
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.ti_clienti_codice = TW_Vendite_20.tw_clienti_codice  " & vbCrLf
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf
                    sqlstr &= " where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf

                    ''---------------------- giugno 2015 ----------------------------
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     TD_Correzione_QxC.ti_clienti_codice_pdc=''" & vbCrLf
                    ''----------------------------------------------------------------
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & " " & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al "

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                    '' sia cliente impostato  che pdc 
                    sqlstr = "UPDATE TW_Vendite_20  SET " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.TW_Vendite_Pezzi = " & vbCrLf
                    sqlstr &= "     case TD_Correzione_QxC_tipo_correzione" & vbCrLf
                    sqlstr &= "         when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "         else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Pezzi *  TD_Correzione_QxC_QxC end " & vbCrLf
                    '' faccio la stessa cosa sugli omaggi
                    sqlstr &= " ," & vbCrLf
                    sqlstr &= " TW_Vendite_20.TW_Vendite_Omaggi = " & vbCrLf
                    sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                    sqlstr &= "     when 1 then " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi /  TD_Correzione_QxC_QxC " & vbCrLf
                    sqlstr &= "     else " & vbCrLf
                    sqlstr &= "             TW_Vendite_20.TW_Vendite_Omaggi *  TD_Correzione_QxC_QxC end " & vbCrLf

                    sqlstr &= " FROM TD_Correzione_QxC" & vbCrLf
                    sqlstr &= "      inner join TW_Vendite_20 on " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice  " & vbCrLf
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.ti_clienti_codice = TW_Vendite_20.tw_clienti_codice  " & vbCrLf
                    ''---------------------- giugno 2015 ----------------------------
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.ti_clienti_codice_pdc = TW_Vendite_20.TW_Vendite_Pdc  " & vbCrLf
                    ''----------------------------------------------------------------
                    sqlstr &= "         and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf
                    sqlstr &= " where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & " " & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al "

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                    'VOLUME
                    ' Nessun cliente impostato  (di conseguenza anche nessun pdc)
                    strlog.Append(Now.ToLongTimeString & "   **** VOLUMI ").Append(vbCrLf)

                    Application.DoEvents()
                    sqlstr = "UPDATE TW_Vendite_20 SET " & vbCrLf
                    sqlstr &= "tw_vendite_Volume = TW_Vendite_20.TW_Vendite_Pezzi * TC_Articoli.TC_Articoli_Capacita " & vbCrLf
                    sqlstr &= "FROM TD_Correzione_QxC inner join TW_Vendite_20 " & vbCrLf
                    sqlstr &= "     on  TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice and " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf
                    sqlstr &= "inner join tc_Articoli on " & vbCrLf
                    sqlstr &= "         TD_Correzione_QxC.tc_Articoli_codice = tc_Articoli.tc_Articoli_codice " & vbCrLf
                    sqlstr &= "where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & " and " & vbCrLf
                    sqlstr &= "     TD_Correzione_QxC.ti_clienti_codice='' and " & vbCrLf
                    sqlstr &= "     tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & " " & vbCrLf
                    sqlstr &= " and " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al " & vbCrLf

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                    '' solo cliente impostato (pdc = '') -- giugno 2015
                    sqlstr = "UPDATE TW_Vendite_20 SET " & vbCrLf
                    sqlstr &= "     tw_vendite_Volume = TW_Vendite_20.TW_Vendite_Pezzi * TC_Articoli.TC_Articoli_Capacita " & vbCrLf
                    sqlstr &= "FROM TD_Correzione_QxC inner join TW_Vendite_20 " & vbCrLf
                    sqlstr &= "     on TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice and " & vbCrLf
                    sqlstr &= "        TD_Correzione_QxC.ti_clienti_codice = TW_Vendite_20.tw_clienti_codice and " & vbCrLf
                    sqlstr &= "        TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf
                    sqlstr &= "inner join tc_Articoli on " & vbCrLf
                    sqlstr &= "        TD_Correzione_QxC.tc_Articoli_codice = tc_Articoli.tc_Articoli_codice " & vbCrLf
                    sqlstr &= "where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                    ''---------------------- giugno 2015 ----------------------------
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     TD_Correzione_QxC.ti_clienti_codice_pdc=''" & vbCrLf
                    ''----------------------------------------------------------------
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & " " & vbCrLf
                    sqlstr &= "     and " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al " & vbCrLf

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()
                    '' sia cliente impostato  che pdc 
                    sqlstr = "UPDATE TW_Vendite_20 SET " & vbCrLf
                    sqlstr &= "     tw_vendite_Volume = TW_Vendite_20.TW_Vendite_Pezzi * TC_Articoli.TC_Articoli_Capacita " & vbCrLf
                    sqlstr &= "FROM TD_Correzione_QxC inner join TW_Vendite_20 " & vbCrLf
                    sqlstr &= "     on TD_Correzione_QxC.tc_Articoli_codice = TW_Vendite_20.tc_Articoli_codice and " & vbCrLf
                    sqlstr &= "        TD_Correzione_QxC.ti_clienti_codice = TW_Vendite_20.tw_clienti_codice and " & vbCrLf
                    ''---------------------- giugno 2015 ----------------------------
                    sqlstr &= "        TD_Correzione_QxC.ti_clienti_codice_pdc = TW_Vendite_20.TW_Vendite_Pdc  and  " & vbCrLf
                    ''----------------------------------------------------------------
                    sqlstr &= "        TD_Correzione_QxC.tc_soci_codice = TW_Vendite_20.tc_soci_codice " & vbCrLf

                    sqlstr &= "inner join tc_Articoli on " & vbCrLf
                    sqlstr &= "        TD_Correzione_QxC.tc_Articoli_codice = tc_Articoli.tc_Articoli_codice " & vbCrLf
                    sqlstr &= "where " & vbCrLf
                    sqlstr &= "     TW_Vendite_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                    sqlstr &= "     and " & vbCrLf
                    sqlstr &= "     tw_vendite_periodo between " & PeriodoRiferimento.Trim & " and  " & PeriodoRiferimento.Trim & " " & vbCrLf
                    sqlstr &= "     and " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al " & vbCrLf

                    sqlCommandTemp.CommandText = sqlstr

                    NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()
                    Application.DoEvents()
                    sqlstr = "Update TD_Correzione_QxC set TD_Correzione_QxC_applicato = 1 "
                    sqlstr &= "where "
                    sqlstr &= "TD_Correzione_QxC.tc_soci_codice=" & CodiceSocio.Trim & " "
                    sqlstr &= " and " & PeriodoRiferimento.Trim & " between TD_Correzione_QxC.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC.TD_Correzione_QxC_periodo_Al "

                    sqlCommandTemp.CommandText = sqlstr

                    sqlCommandTemp.ExecuteNonQuery()

                    sqlstr = "COMMIT TRANSACTION"
                    sqlCommandTemp.CommandText = sqlstr
                    'conn.Open()
                    sqlCommandTemp.ExecuteNonQuery()

                    'If Not nonchiudere Then
                    '    cn.Close()
                    'End If

                    If NumQxCCorretti > 0 Then
                        NumQxCCorretti = CInt(NumQxCCorretti / 2)
                        strlog.Append("QxC Corretti: " & NumQxCCorretti.ToString).Append(vbCrLf)
                    End If
                    strlog.Append(Now.ToLongTimeString & "   Gestione QxC (tw_vendite) END").Append(vbCrLf)
                End If
                Application.DoEvents()
            Catch ex As Exception
                sqlstr = "ROLLBACK TRANSACTION"
                sqlCommandTemp.CommandText = sqlstr
                'If cn.State = ConnectionState.Closed Then
                '    cn.Open()
                'End If
                sqlCommandTemp.ExecuteNonQuery()


                'If Not nonchiudere Then
                '    cn.Close()
                'End If
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False

            End Try
            ''
            '' maggio 2016 calcolo il valore lordo (pezzi * listino)
            ''
            'Application.DoEvents()
            'sqlstr = ""
            'sqlstr &= " UPDATE TW_Vendite_20 " & vbCrLf
            'sqlstr &= " SET " & vbCrLf
            'sqlstr &= "     TW_Vendite_Valore_Lordo = TW_Vendite_Pezzi * TW_Vendite_Listino" & vbCrLf
            'sqlstr &= " FROM         TW_Vendite_20  " & vbCrLf

            'sqlstr &= " WHERE     " & vbCrLf
            'sqlstr &= "     TC_Soci_Codice =  " & CodiceSocio.Trim & vbCrLf
            'sqlstr &= "     AND " & vbCrLf
            'sqlstr &= "     TW_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
            'sqlCommandTemp.Connection = cnn2
            'sqlCommandTemp.CommandText = sqlstr
            'sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            'sqlCommandTemp.CommandType = CommandType.Text
            'Try
            '    strlog.append( vbCrLf & Now.ToLongTimeString & "CALCOLO VALORE LORDO "
            '    sqlCommandTemp.ExecuteNonQuery()
            '    strlog.Append("OK").Append(vbCrLf)
            'Catch ex As Exception
            '    strlog.Append(ex.Message.Trim).Append(vbCrLf)
            '    '' 
            'Finally
            '    'sqlCommandTemp = Nothing
            '    sqlCommandTemp.Dispose()
            'End Try
            '
            'Application.DoEvents()

            '' scarico dei valori su TW_Vendite per avere i totali mensili
            sqlstr = "Insert Into TW_Vendite "
            sqlstr &= " SELECT TC_Soci_Codice" & vbCrLf
            sqlstr &= "       ,TC_Soci_Polo" & vbCrLf
            sqlstr &= "       ,TW_Vendite_Periodo" & vbCrLf
            sqlstr &= "       ,TW_Clienti_Codice" & vbCrLf

            sqlstr &= "       ,TC_Articoli_Codice" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_Pezzi)" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_Valore)" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_Volume)" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_Promozione)" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_QtaPromo)" & vbCrLf
            sqlstr &= "       ,sum(TW_Vendite_Colli)" & vbCrLf
            ' -- gennaio 2016 -- aggiunto campo dataddt come primo del mese rispetto a periodo
            sqlstr &= "      ,ltrim(rtrim(TW_Vendite_Periodo)) + '01' as dataddt" & vbCrLf
            '' -- gennaio 2016 -- inserito campo tw_vendite_pdc come campo cliente
            sqlstr &= "       ,TW_Vendite_Pdc" & vbCrLf
            '' -- maggio 2016 -- inserito campo TW_Vendite_Valore_Lordo 
            'sqlstr &= "       ,sum(TW_Vendite_Valore_Lordo)" & vbCrLf

            '' -- giugno 2022 -- inserito campo ti_articoli_Codice 
            sqlstr &= "       ,TI_Articoli_Codice" & vbCrLf
            '' -- giugno 2022 -- inserito campo TW_Vendite_Agente_Ordine 
            sqlstr &= "       ,TW_Vendite_Agente_Ordine," & vbCrLf
            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= "        TI_Clienti_Codice ," & vbCrLf
            sqlstr &= "        TI_Clienti_Codice_Pdc" & vbCrLf

            sqlstr &= "   FROM TW_Vendite_20" & vbCrLf
            sqlstr &= "   where " & vbCrLf
            sqlstr &= " 	TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
            sqlstr &= " 	and " & vbCrLf
            sqlstr &= " 	TW_Vendite_Periodo =  " & PeriodoRiferimento.Trim & vbCrLf
            sqlstr &= "   group by" & vbCrLf
            sqlstr &= " 	   TC_Soci_Codice" & vbCrLf
            sqlstr &= "       ,TC_Soci_Polo" & vbCrLf
            sqlstr &= "       ,TW_Vendite_Periodo" & vbCrLf
            sqlstr &= "       ,TW_Clienti_Codice" & vbCrLf
            sqlstr &= "       ,TW_Vendite_Pdc" & vbCrLf
            sqlstr &= "       ,TC_Articoli_Codice" & vbCrLf
            '' -- giugno 2022 -- inserito campo ti_articoli_Codice 
            sqlstr &= "       ,TI_Articoli_Codice" & vbCrLf
            '' -- giugno 2022 -- inserito campo TW_Vendite_Agente_Ordine 
            sqlstr &= "       ,TW_Vendite_Agente_Ordine," & vbCrLf
            '' novembre 2023 - inserite info relative a ti_clienti_codice e ti_clienti_codice_pdc
            '' servono in fase di analisi microstrategy - cli fatturazione 
            sqlstr &= "        TI_Clienti_Codice ," & vbCrLf
            sqlstr &= "        TI_Clienti_Codice_Pdc" & vbCrLf

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                strlog.Append(Now.ToLongTimeString & " 8x - Scarico Dati su tabella TW_Vendite (WH 1.0) ")

                Application.DoEvents()
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try


            Application.DoEvents()
            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ''''''''''''''''''''''''''''''''''''''''' acquisti '''''''''''''''''''''''''''''''''
            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ''
            '' ripulisco la situazione per socio periodo prima di inserire i nuovi dati
            ''
            strlog.Append(Now.ToLongTimeString & "   11 - pulizia situazione per socio/periodo prima di inserimento nuovi dati ").Append(vbCrLf)

            Application.DoEvents()
            ' estrazione dei periodi contenuti nel flusso
            ' devo fare + giri (1 per periodo)
            ' la delete va su tutti i periodi
            sqlstr = "select distinct substring(ti_acquisti.TI_Acquisti_Data_Bolla,1,6) as periodoVero from ti_acquisti WHERE  (TC_Soci_Codice = " & CodiceSocio.Trim & ") order by substring(ti_acquisti.TI_Acquisti_Data_Bolla,1,6)"

            Dim myReaderTempY As SqlClient.SqlDataReader
            Dim rsCommandTempY As New SqlClient.SqlCommand
            cnnx.ConnectionString = Globale_SH.StringaDiConnessione
            Dim mPeriodiAcquisti As String = ""
            Dim mVirgola As String = ""

            Using cnnx
                cnnx.Open()
                rsCommandTempY.Connection = cnnx
                rsCommandTempY.CommandText = sqlstr
                myReaderTempY = rsCommandTempY.ExecuteReader()
                CodiceOriginalePrecedente = 0
                While myReaderTempY.Read()
                    mPeriodiAcquisti &= mVirgola
                    mPeriodiAcquisti &= myReaderTempY("periodoVero").ToString.Trim
                    mVirgola = ","
                End While
                myReaderTempY.Close()
            End Using
            rsCommandTempY.Dispose()
            ''
            '' mPeriodiAcquisti = "201609,201610"
            Dim mTabPeriodiAcquisti() As String = mPeriodiAcquisti.Split(",")
            ''
            If mPeriodiAcquisti <> "" Then
                sqlstr = ""
                sqlstr &= " Delete" & vbCrLf
                sqlstr &= " FROM         TW_Acquisti_20" & vbCrLf
                sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ")  " & vbCrLf
                ''sqlstr &= " AND (TW_Acquisti_periodo = " & PeriodoRiferimento.Trim & ")"
                sqlstr &= " AND  TW_Acquisti_periodo in(" & mPeriodiAcquisti.Trim & ")" & vbCrLf
                '
                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    strlog.Append(Now.ToLongTimeString & "   11a - TW_Acquisti_20 ")

                    Application.DoEvents()
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    ScriviWH_20 = False
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try

                Application.DoEvents()
                ''
                sqlstr = ""
                sqlstr &= " Delete" & vbCrLf
                sqlstr &= " FROM         TW_Acquisti" & vbCrLf
                sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") AND  " & vbCrLf
                ''sqlstr &= " AND (TW_Acquisti_periodo = " & PeriodoRiferimento.Trim & ")"
                sqlstr &= "    TW_Acquisti_periodo in(" & mPeriodiAcquisti.Trim & ")" & vbCrLf
                '
                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    strlog.Append(Now.ToLongTimeString & "   11b - TW_Acquisti ")

                    Application.DoEvents()
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    ScriviWH_20 = False
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try
                '''' inizio il loop per tutti i periodi inclusi nel flusso acquisti
                Dim mPeridoAcquistiLoop As String = "" 'PeriodoRiferimento.Trim
                For mNumeroPeriodoAcquisti As Integer = 0 To mTabPeriodiAcquisti.Length - 1

                    mPeridoAcquistiLoop = mTabPeriodiAcquisti(mNumeroPeriodoAcquisti).ToString.Trim

                    Application.DoEvents()
                    sqlstr = ""
                    sqlstr &= " insert into TW_Acquisti_20 " & vbCrLf
                    sqlstr &= " (" & vbCrLf
                    sqlstr &= " TC_Soci_Codice," & vbCrLf
                    sqlstr &= " TC_Soci_Polo," & vbCrLf
                    sqlstr &= " TW_Acquisti_periodo," & vbCrLf
                    sqlstr &= " TC_Articoli_Codice," & vbCrLf
                    sqlstr &= " TW_Acquisti_Data_Bolla," & vbCrLf
                    sqlstr &= " TW_Acquisti_Numero_Bolla," & vbCrLf
                    sqlstr &= " TW_Acquisti_Tipo_Documento," & vbCrLf
                    sqlstr &= " TW_Acquisti_Cod_Fornitore," & vbCrLf
                    sqlstr &= " TW_Acquisti_Pezzi," & vbCrLf
                    sqlstr &= " TW_Acquisti_Valore," & vbCrLf
                    sqlstr &= " TW_acquisti_Volume," & vbCrLf
                    sqlstr &= " TW_acquisti_Colli," & vbCrLf
                    sqlstr &= " TW_Acquisti_Omaggio," & vbCrLf
                    sqlstr &= " TI_Articoli_Codice" & vbCrLf
                    'sqlstr &= " TC_Soci_Codice,"
                    'sqlstr &= " TC_Soci_Polo,"
                    'sqlstr &= " TW_Acquisti_periodo,"
                    'sqlstr &= " TC_Articoli_Codice,"
                    'sqlstr &= " TW_Acquisti_Pezzi,"
                    'sqlstr &= " TW_Acquisti_Valore,"
                    'sqlstr &= " TW_acquisti_Volume,"
                    'sqlstr &= " TW_acquisti_Colli"
                    sqlstr &= " )" & vbCrLf


                    sqlstr &= " SELECT  " & vbCrLf
                    sqlstr &= " TI_Acquisti.TC_Soci_Codice, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TC_Soci_Polo, " & vbCrLf

                    '' forzo il periodo prendendolo dalla data bolla
                    sqlstr &= mPeridoAcquistiLoop.Trim & " as TI_Acquisti_Periodo, " & vbCrLf
                    'sqlstr &= " TI_Acquisti.TI_Acquisti_Periodo, " & vbCrLf
                    sqlstr &= " TD_Articoli.TC_Articoli_Codice, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Data_Bolla," & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Numero_Bolla," & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Tipo_Documento," & vbCrLf
                    sqlstr &= " TD_Fornitori.TC_Fornitori_Codice," & vbCrLf 'TI_Acquisti.TI_Acquisti_Cod_Fornitore," & vbCrLf
                    If Struttura_socio.FattoreConversione.Trim = "2" Then
                        'Confezioni
                        '' luglio 2015 - gli omaggi sono già sommati in fase di import dei dati di acquisto
                        If CorrettoQxC Then
                            ''                        sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) + (TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TI_ARTICOLI_QxC )) AS Pezzi," & vbCrLf
                            sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) ) AS Pezzi," & vbCrLf
                        Else
                            ''                        sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC )+(TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TD_ARTICOLI_Corretto_QxC )) AS Pezzi," & vbCrLf
                            sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC )) AS Pezzi," & vbCrLf
                        End If
                    Else
                        'Unità
                        ''                    sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Pezzi+TI_Acquisti.TI_Acquisti_Omaggio) AS Pezzi, " & vbCrLf
                        sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Pezzi) AS Pezzi, " & vbCrLf
                    End If

                    sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Valore) AS Valore," & vbCrLf
                    sqlstr &= " 0 as Volume," & vbCrLf
                    sqlstr &= " 0 as Colli," & vbCrLf
                    ''  sqlstr &= " 0 as omaggio" & vbCrLf

                    If Struttura_socio.FattoreConversione.Trim = "2" Then
                        'Confezioni
                        If CorrettoQxC Then
                            sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TI_ARTICOLI_QxC ) AS Omaggio " & vbCrLf
                        Else
                            sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Omaggio " & vbCrLf
                        End If
                    Else
                        'Unità
                        sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio) AS Omaggio  " & vbCrLf
                    End If

                    sqlstr &= ",TI_Acquisti.TI_Articoli_Codice" & vbCrLf

                    ' sqlstr &= " ,TD_Fornitori.TC_Fornitori_Codice"
                    sqlstr &= " FROM   TC_Articoli " & vbCrLf
                    sqlstr &= "     INNER JOIN TD_Articoli ON " & vbCrLf
                    sqlstr &= "             TC_Articoli.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf
                    sqlstr &= "     RIGHT OUTER JOIN TI_Acquisti ON " & vbCrLf
                    sqlstr &= "             TD_Articoli.TI_Articoli_Codice = TI_Acquisti.TI_Articoli_Codice AND " & vbCrLf
                    sqlstr &= "             TD_Articoli.TC_Soci_Codice = TI_Acquisti.TC_Soci_Codice AND " & vbCrLf
                    sqlstr &= "             TD_Articoli.TC_Soci_Polo = TI_Acquisti.TC_Soci_Polo" & vbCrLf


                    sqlstr &= "     INNER JOIN TD_Fornitori ON " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TI_Fornitori_Codice = TI_Acquisti.TI_Acquisti_Cod_Fornitore AND " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TC_Soci_Codice = TI_Acquisti.TC_Soci_Codice AND " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TC_Soci_Polo = TI_Acquisti.TC_Soci_Polo" & vbCrLf

                    sqlstr &= " WHERE " & vbCrLf
                    '' inserita condizione per filtrare le sole bolle del periodo in esame
                    sqlstr &= "  substring(ti_acquisti.TI_Acquisti_Data_Bolla,1,6) = '" & mPeridoAcquistiLoop.Trim & "'" & vbCrLf
                    sqlstr &= "  and (" & vbCrLf

                    sqlstr &= "         (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Pezzi <> 0 or TI_Acquisti_Omaggio<>0) AND " & vbCrLf
                    sqlstr &= "         (TC_Articoli.TC_Articoli_Data_Fine_Validita IS NULL) " & vbCrLf
                    sqlstr &= "      OR" & vbCrLf
                    sqlstr &= "         (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Valore <> 0 or TI_Acquisti_Omaggio<>0) AND " & vbCrLf
                    sqlstr &= "         (TC_Articoli.TC_Articoli_Data_Fine_Validita IS  NULL)" & vbCrLf
                    sqlstr &= "     )" & vbCrLf
                    sqlstr &= " GROUP BY " & vbCrLf
                    sqlstr &= "     TI_Acquisti.TC_Soci_Codice, " & vbCrLf
                    sqlstr &= "     TI_Acquisti.TC_Soci_Polo, " & vbCrLf
                    ' sqlstr &= "     TI_Acquisti.TI_Acquisti_Periodo, " & vbCrLf
                    sqlstr &= "     TD_Articoli.TC_Articoli_Codice," & vbCrLf
                    sqlstr &= "     TI_Acquisti.TI_Acquisti_Data_Bolla," & vbCrLf
                    sqlstr &= "     TI_Acquisti.TI_Acquisti_Numero_Bolla," & vbCrLf
                    sqlstr &= "     TI_Acquisti.TI_Acquisti_Tipo_Documento," & vbCrLf
                    'sqlstr &= "     TI_Acquisti.TI_Acquisti_Cod_Fornitore" & vbCrLf
                    sqlstr &= "     TD_Fornitori.TC_Fornitori_Codice"

                    sqlstr &= ",TI_Acquisti.TI_Articoli_Codice" & vbCrLf

                    sqlCommandTemp.Connection = cnn2
                    sqlCommandTemp.CommandText = sqlstr
                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                    sqlCommandTemp.CommandType = CommandType.Text
                    Try
                        strlog.Append(Now.ToLongTimeString & "   12 - Inserimento su tw_acquisti_20 ")

                        Application.DoEvents()
                        sqlCommandTemp.ExecuteNonQuery()
                        strlog.Append("OK").Append(vbCrLf)

                    Catch ex As Exception
                        strlog.Append(ex.Message.Trim).Append(vbCrLf)
                        ScriviWH_20 = False
                        '' 
                    Finally
                        'sqlCommandTemp = Nothing
                        sqlCommandTemp.Dispose()
                    End Try

                    Application.DoEvents()
                    ''
                    ''
                    ''''' fase di verifica dei dati per codici articolo con padre /figlio impostato
                    ''
                    ''
                    sqlstr = ""
                    sqlstr &= " SELECT TI_Acquisti.TC_Soci_Codice, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TC_Soci_Polo, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Periodo, " & vbCrLf
                    sqlstr &= " TD_Articoli.TC_Articoli_Codice, " & vbCrLf
                    ''''''''''------------------------------------------------------------------------------------------------
                    '''''''''' Modifica Ottobre 2005 - Richiesta da cliente per problema su pezzi fornito per confezione
                    ''''''''''------------------------------------------------------------------------------------------------
                    '''''''''' verifico se il parametro di calcolo dei pezzi per il socio è impostato a CONFEZIONE (2) 
                    ''''''''''------------------------------------------------------------------------------------------------

                    If Struttura_socio.FattoreConversione.Trim = "2" Then
                        'Confezioni
                        '' luglio 2015 - gli omaggi sono già sommati in fase di import dei dati di acquisto
                        If CorrettoQxC Then
                            ''                        sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) + (TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TI_ARTICOLI_QxC )) AS Pezzi," & vbCrLf
                            sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TI_ARTICOLI_QxC ) ) AS Pezzi," & vbCrLf
                        Else
                            ''                        sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) + (TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TD_ARTICOLI_Corretto_QxC )) AS Pezzi," & vbCrLf
                            sqlstr &= " SUM((TI_Acquisti.TI_Acquisti_Pezzi * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) ) AS Pezzi," & vbCrLf
                        End If
                    Else
                        'Unità
                        '                    sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Pezzi + TI_Acquisti.TI_Acquisti_Omaggio) AS Pezzi, " & vbCrLf
                        sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Pezzi ) AS Pezzi, " & vbCrLf

                    End If
                    '''''''''' Fine Modifica Ottobre 2005 - Richiesta da cliente per problema su pezzi fornito per confezione
                    sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Valore) AS Valore," & vbCrLf
                    sqlstr &= " 0 as Volume," & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Data_Attivazione," & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Data_Fine_Validita, " & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Codice_Padre, " & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Codice_Figlio," & vbCrLf

                    '' campi WH 2.0
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Data_Bolla, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Numero_Bolla, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Tipo_Documento, " & vbCrLf

                    sqlstr &= " TD_Fornitori.TC_Fornitori_Codice," & vbCrLf 'TI_Acquisti.TI_Acquisti_Cod_Fornitore," & vbCrLf
                    ' sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio) AS Omaggio" & vbCrLf '
                    If Struttura_socio.FattoreConversione.Trim = "2" Then
                        'Confezioni
                        If CorrettoQxC Then
                            sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TI_ARTICOLI_QxC ) AS Omaggio" & vbCrLf
                        Else
                            sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio * TD_Articoli.TD_ARTICOLI_Corretto_QxC ) AS Omaggio" & vbCrLf
                        End If
                    Else
                        'Unità
                        sqlstr &= " SUM(TI_Acquisti.TI_Acquisti_Omaggio) AS Omaggio " & vbCrLf
                    End If


                    sqlstr &= ",TI_Acquisti.TI_Articoli_Codice" & vbCrLf

                    ''sqlstr &= " ,TD_Fornitori.TC_Fornitori_Codice"

                    sqlstr &= " FROM         TC_Articoli INNER JOIN" & vbCrLf
                    sqlstr &= "     TD_Articoli ON TC_Articoli.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf

                    sqlstr &= " RIGHT OUTER JOIN" & vbCrLf
                    sqlstr &= "     TI_Acquisti ON TD_Articoli.TI_Articoli_Codice = TI_Acquisti.TI_Articoli_Codice AND " & vbCrLf
                    sqlstr &= "     TD_Articoli.TC_Soci_Codice = TI_Acquisti.TC_Soci_Codice AND " & vbCrLf
                    sqlstr &= "     TD_Articoli.TC_Soci_Polo = TI_Acquisti.TC_Soci_Polo" & vbCrLf


                    sqlstr &= "     INNER JOIN TD_Fornitori ON " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TI_Fornitori_Codice = TI_Acquisti.TI_Acquisti_Cod_Fornitore AND " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TC_Soci_Codice = TI_Acquisti.TC_Soci_Codice AND " & vbCrLf
                    sqlstr &= "             TD_Fornitori.TC_Soci_Polo = TI_Acquisti.TC_Soci_Polo" & vbCrLf




                    sqlstr &= " WHERE     " & vbCrLf
                    '' inserita condizione per filtrare le sole bolle del periodo in esame
                    sqlstr &= "  substring(ti_acquisti.TI_Acquisti_Data_Bolla,1,6) = '" & mPeridoAcquistiLoop.Trim & "'" & vbCrLf
                    sqlstr &= "  and (" & vbCrLf
                    sqlstr &= "         (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Pezzi <> 0 or TI_Acquisti_Omaggio<>0) AND " & vbCrLf
                    sqlstr &= "         (TC_Articoli.TC_Articoli_Data_Fine_Validita IS not NULL) " & vbCrLf
                    sqlstr &= "      OR" & vbCrLf
                    sqlstr &= "         (TD_Articoli.TC_Articoli_Codice IS NOT NULL) AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Periodo = " & PeriodoRiferimento.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TC_Soci_Codice = " & CodiceSocio.Trim & ") AND " & vbCrLf
                    sqlstr &= "         (TI_Acquisti.TI_Acquisti_Valore <> 0 or TI_Acquisti_Omaggio<>0) AND " & vbCrLf
                    sqlstr &= "         (TC_Articoli.TC_Articoli_Data_Fine_Validita IS not NULL)" & vbCrLf
                    sqlstr &= "     )" & vbCrLf
                    sqlstr &= " GROUP BY " & vbCrLf
                    sqlstr &= " TI_Acquisti.TC_Soci_Codice, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TC_Soci_Polo, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Periodo, " & vbCrLf
                    sqlstr &= " TD_Articoli.TC_Articoli_Codice," & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Data_Attivazione, " & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Data_Fine_Validita, " & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Codice_Padre, " & vbCrLf
                    sqlstr &= " TC_Articoli.TC_Articoli_Codice_Figlio," & vbCrLf

                    sqlstr &= " TI_Acquisti.TI_Acquisti_Data_Bolla, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Numero_Bolla, " & vbCrLf
                    sqlstr &= " TI_Acquisti.TI_Acquisti_Tipo_Documento, " & vbCrLf
                    'sqlstr &= " TI_Acquisti.TI_Acquisti_Cod_Fornitore " & vbCrLf
                    sqlstr &= " TD_Fornitori.TC_Fornitori_Codice"

                    sqlstr &= ",TI_Acquisti.TI_Articoli_Codice" & vbCrLf

                    'giugno 2013:
                    strlog.Append(Now.ToLongTimeString & "   13 - verifica dei dati per codici articolo con padre /figlio impostato ")

                    Application.DoEvents()
                    Dim myReaderTempx As SqlClient.SqlDataReader
                    Dim rsCommandTempx As New SqlClient.SqlCommand
                    cnnx.ConnectionString = Globale_SH.StringaDiConnessione

                    Using cnnx
                        cnnx.Open()
                        rsCommandTempx.Connection = cnnx
                        rsCommandTempx.CommandText = sqlstr
                        myReaderTempx = rsCommandTempx.ExecuteReader()
                        CodiceOriginalePrecedente = 0
                        While myReaderTempx.Read()

                            'da.SelectCommand = New SqlCommand(sqlstr, New SqlConnection(Session.Item("DNSFULL")))
                            'da.TableMappings.Add("Table", "ElecoElementiTabella")
                            'ds = New DataSet("ElecoElementiTabella")
                            'da.Fill(ds)
                            'dt = ds.Tables("ElecoElementiTabella")
                            ''leggo i dati
                            'If dt.Rows.Count > 0 Then




                            'For Each dr In dt.Rows
                            If CodiceOriginalePrecedente <> myReaderTempx("TC_Articoli_Codice") Then
                                CodiceArticoloRicercato = CercaProdottoValidoPerData(myReaderTempx("TC_Articoli_Codice"), Globale_SH.StringaDiConnessione, mPeridoAcquistiLoop.Trim) ''Tperiodo.Text.ToString)
                            End If
                            CodiceOriginalePrecedente = myReaderTempx("TC_Articoli_Codice")
                            If CodiceArticoloRicercato <> "" Then
                                Dim numDuplicati As Int32 = 0

                                sqlstr = "select count(*) from TW_Acquisti_20 where " & vbCrLf
                                sqlstr = sqlstr & "TC_Soci_Codice = " & Trim(myReaderTempx("TC_Soci_Codice").ToString) & " AND " & vbCrLf
                                sqlstr = sqlstr & "TC_Soci_Polo = " & Trim(myReaderTempx("TC_Soci_Polo").ToString) & " AND " & vbCrLf
                                sqlstr = sqlstr & "TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & " and " & vbCrLf ' Trim(myReaderTempx("TI_Acquisti_Periodo").ToString) & " AND " & vbCrLf
                                sqlstr = sqlstr & "TC_Articoli_Codice = " & Trim(CodiceArticoloRicercato) & " and " & vbCrLf
                                '' wh 2.0
                                ' i nuovi campi non servono, mi concentro sull'articolo indipendentemente dalla bolla
                                ' si tratta di una operazione massiva sul''articolo

                                sqlstr = sqlstr & "TW_Acquisti_Data_Bolla = '" & Trim(myReaderTempx("TI_Acquisti_Data_Bolla").ToString) & "'  AND " & vbCrLf
                                sqlstr = sqlstr & "TW_Acquisti_Numero_Bolla = '" & Trim(myReaderTempx("TI_Acquisti_Numero_Bolla").ToString) & "'  AND " & vbCrLf
                                sqlstr = sqlstr & "TW_Acquisti_Tipo_Documento = '" & Trim(myReaderTempx("TI_Acquisti_Tipo_Documento").ToString) & "'  AND " & vbCrLf
                                sqlstr = sqlstr & "TW_Acquisti_Cod_Fornitore =  " & Trim(myReaderTempx("TC_Fornitori_Codice").ToString) & " " & vbCrLf

                                sqlCommandTemp.Connection = cnn2
                                sqlCommandTemp.CommandText = sqlstr
                                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                                sqlCommandTemp.CommandType = CommandType.Text
                                Try
                                    numDuplicati = sqlCommandTemp.ExecuteScalar
                                Catch ex As Exception
                                    strlog.Append("13:" & ex.Message.Trim).Append(vbCrLf)
                                    ScriviWH_20 = False
                                    '' 
                                Finally
                                    'sqlCommandTemp = Nothing
                                    sqlCommandTemp.Dispose()
                                End Try

                                Application.DoEvents()
                                If numDuplicati = 0 Then


                                    'sqlstr = "insert into TW_Acquisti "


                                    'sqlstr &= " ("
                                    'sqlstr &= " TC_Soci_Codice,"
                                    'sqlstr &= " TC_Soci_Polo,"
                                    'sqlstr &= " TW_Acquisti_periodo,"
                                    'sqlstr &= " TC_Articoli_Codice,"
                                    'sqlstr &= " TW_Acquisti_Pezzi,"
                                    'sqlstr &= " TW_Acquisti_Valore,"
                                    'sqlstr &= " TW_acquisti_Volume,"
                                    'sqlstr &= " TW_acquisti_Colli"
                                    'sqlstr &= " )"


                                    sqlstr = " insert into TW_Acquisti_20 " & vbCrLf
                                    sqlstr &= " (" & vbCrLf
                                    sqlstr &= " TC_Soci_Codice," & vbCrLf
                                    sqlstr &= " TC_Soci_Polo," & vbCrLf
                                    sqlstr &= " TW_Acquisti_periodo," & vbCrLf
                                    sqlstr &= " TC_Articoli_Codice," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Data_Bolla," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Numero_Bolla," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Tipo_Documento," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Cod_Fornitore," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Pezzi," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Valore," & vbCrLf
                                    sqlstr &= " TW_acquisti_Volume," & vbCrLf
                                    sqlstr &= " TW_acquisti_Colli," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Omaggio," & vbCrLf

                                    sqlstr &= " TI_Acquisti.TI_Articoli_Codice" & vbCrLf

                                    sqlstr &= " )" & vbCrLf
                                    sqlstr &= " values(" & vbCrLf
                                    sqlstr = sqlstr & myReaderTempx("TC_Soci_Codice").ToString.Trim & "," & vbCrLf
                                    sqlstr = sqlstr & myReaderTempx("TC_Soci_Polo").ToString.Trim & "," & vbCrLf
                                    ''sqlstr = sqlstr & myReaderTempx("TI_Acquisti_Periodo").ToString.Trim & "," & vbCrLf
                                    sqlstr &= mPeridoAcquistiLoop.Trim & ", " & vbCrLf



                                    sqlstr = sqlstr & CodiceArticoloRicercato.ToString.Trim & "," & vbCrLf
                                    '' wh 2.0
                                    sqlstr = sqlstr & "'" & myReaderTempx("TI_Acquisti_Data_Bolla").ToString.Trim & "'," & vbCrLf
                                    sqlstr = sqlstr & "'" & myReaderTempx("TI_Acquisti_Numero_Bolla").ToString.Trim & "'," & vbCrLf
                                    sqlstr = sqlstr & "'" & myReaderTempx("TI_Acquisti_Tipo_Documento").ToString.Trim & "'," & vbCrLf
                                    sqlstr = sqlstr & " " & myReaderTempx("TC_Fornitori_Codice").ToString.Trim & " ," & vbCrLf

                                    sqlstr = sqlstr & myReaderTempx("Pezzi").ToString.Trim & "," & vbCrLf
                                    sqlstr = sqlstr & myReaderTempx("Valore").ToString.Trim.Replace(",", ".") & "," & vbCrLf
                                    sqlstr = sqlstr & "0," & vbCrLf ' volume
                                    sqlstr = sqlstr & "0," & vbCrLf ' colli
                                    sqlstr = sqlstr & myReaderTempx("Omaggio").ToString.Trim.Replace(",", ".") & "," & vbCrLf

                                    sqlstr &= "'" & myReaderTempx("TI_Articoli_Codice").ToString.Trim.Replace("'", "''") & "'" & vbCrLf
                                    sqlstr = sqlstr & ")"
                                    sqlCommandTemp.Connection = cnn2
                                    sqlCommandTemp.CommandText = sqlstr
                                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                                    sqlCommandTemp.CommandType = CommandType.Text
                                    Try
                                        sqlCommandTemp.ExecuteNonQuery()
                                    Catch ex As Exception
                                        strlog.Append("13a:" & ex.Message.Trim).Append(vbCrLf)
                                        ScriviWH_20 = False

                                        Application.DoEvents()
                                        '' 
                                    Finally
                                        'sqlCommandTemp = Nothing
                                        sqlCommandTemp.Dispose()
                                    End Try

                                Else
                                    sqlstr = "Update TW_Acquisti_20 SET " & vbCrLf
                                    sqlstr &= " TW_Acquisti_Pezzi = TW_Acquisti_Pezzi + " & myReaderTempx("Pezzi").ToString.Trim.Replace(",", ".") & "," & vbCrLf
                                    sqlstr &= " TW_Acquisti_Valore = TW_Acquisti_Valore + " & myReaderTempx("Valore").ToString.Trim.Replace(",", ".") & ", " & vbCrLf
                                    sqlstr &= " TW_Acquisti_Omaggio = TW_Acquisti_Omaggio + " & myReaderTempx("Omaggio").ToString.Trim.Replace(",", ".") & " " & vbCrLf
                                    sqlstr &= " WHERE " & vbCrLf
                                    sqlstr = sqlstr & "TC_Soci_Codice = " & Trim(Str(myReaderTempx("TC_Soci_Codice"))) & " AND " & vbCrLf
                                    sqlstr = sqlstr & "TC_Soci_Polo = " & Trim(Str(myReaderTempx("TC_Soci_Polo"))) & " AND " & vbCrLf
                                    '' sqlstr = sqlstr & "TW_Acquisti_Periodo = " & Trim(Str(myReaderTempx("TI_Acquisti_Periodo"))) & " AND " & vbCrLf
                                    sqlstr = sqlstr & "TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & " AND " & vbCrLf
                                    sqlstr = sqlstr & "TC_Articoli_Codice = " & Trim(CodiceArticoloRicercato) & " AND " & vbCrLf


                                    '' wh 2.0
                                    sqlstr = sqlstr & "TW_Acquisti_Data_Bolla = '" & myReaderTempx("TI_Acquisti_Data_Bolla").ToString.Trim & "'  AND " & vbCrLf
                                    sqlstr = sqlstr & "TW_Acquisti_Numero_Bolla = '" & myReaderTempx("TI_Acquisti_Numero_Bolla").ToString.Trim & "'  AND " & vbCrLf
                                    sqlstr = sqlstr & "TW_Acquisti_Tipo_Documento = '" & myReaderTempx("TI_Acquisti_Tipo_Documento").ToString.Trim & "'  AND " & vbCrLf
                                    sqlstr = sqlstr & "TW_Acquisti_Cod_Fornitore = '" & Trim(Str(myReaderTempx("TC_Fornitori_Codice"))) & "' " & vbCrLf


                                    sqlCommandTemp.Connection = cnn2
                                    sqlCommandTemp.CommandText = sqlstr
                                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                                    sqlCommandTemp.CommandType = CommandType.Text
                                    Try
                                        sqlCommandTemp.ExecuteNonQuery()
                                    Catch ex As Exception
                                        strlog.Append("13b:" & ex.Message.Trim).Append(vbCrLf)
                                        ScriviWH_20 = False
                                        Application.DoEvents()
                                        '' 
                                    Finally
                                        'sqlCommandTemp = Nothing
                                        sqlCommandTemp.Dispose()
                                    End Try
                                End If


                            End If
                            'Next
                            'End If

                        End While
                    End Using
                    strlog.Append(vbCrLf & Now.ToLongTimeString & "  14 - Aggiornamento volumi (tw_acquisti) ")

                    Application.DoEvents()
                    '' riempio il campo Volume usando la capacità dell'articolo dalla tabella tc_articoli
                    sqlstr = ""
                    sqlstr &= " UPDATE TW_Acquisti_20 " & vbCrLf
                    sqlstr &= " SET tw_Acquisti_Volume = TW_Acquisti_20.TW_Acquisti_Pezzi * TC_Articoli.TC_Articoli_Capacita" & vbCrLf
                    sqlstr &= " FROM  TW_Acquisti_20 INNER JOIN" & vbCrLf
                    sqlstr &= " TC_Articoli ON TW_Acquisti_20.TC_Articoli_Codice = TC_Articoli.TC_Articoli_Codice " & vbCrLf
                    sqlstr &= " WHERE    " & vbCrLf
                    sqlstr &= "     TW_Acquisti_20.TC_Soci_Codice =  " & CodiceSocio.Trim & vbCrLf
                    sqlstr &= "  AND " & vbCrLf
                    '' sqlstr &= "     TW_Acquisti.TW_Acquisti_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
                    sqlstr &= "     TW_Acquisti_20.TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & vbCrLf

                    sqlCommandTemp.Connection = cnn2
                    sqlCommandTemp.CommandText = sqlstr
                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                    sqlCommandTemp.CommandType = CommandType.Text
                    Try
                        sqlCommandTemp.ExecuteNonQuery()
                        strlog.Append("OK").Append(vbCrLf)
                    Catch ex As Exception
                        strlog.Append(ex.Message.Trim).Append(vbCrLf)
                        ScriviWH_20 = False
                        '' 
                    Finally
                        'sqlCommandTemp = Nothing
                        sqlCommandTemp.Dispose()
                    End Try

                    Application.DoEvents()
                    If CorrettaCapacita = False Then
                        strlog.Append("15 - Aggiornamento volumi (tw_acquisti) Errata Capacità ")

                        Application.DoEvents()
                        sqlstr = ""
                        sqlstr &= " UPDATE TW_Acquisti_20 " & vbCrLf
                        sqlstr &= " SET tw_Acquisti_Volume = TW_Acquisti.TW_Acquisti_Pezzi * TD_Articoli.TD_Articoli_Corretta_Capacita" & vbCrLf
                        sqlstr &= " FROM         TW_Acquisti_20 TW_Acquisti INNER JOIN" & vbCrLf
                        sqlstr &= " TD_Articoli ON TW_Acquisti.TC_Articoli_Codice = TD_Articoli.TC_Articoli_Codice " & vbCrLf
                        sqlstr &= " WHERE " & vbCrLf
                        sqlstr &= " TD_Articoli.TD_Articoli_Corretta_Capacita<>0 and " & vbCrLf
                        sqlstr &= " TD_Articoli.TD_Articoli_Corretta_Capacita is not null and  " & vbCrLf
                        sqlstr &= " TD_Articoli.TC_Soci_Codice = " & CodiceSocio.Trim & " AND " & vbCrLf
                        sqlstr &= " TW_Acquisti.TC_Soci_Polo =  " & Struttura_socio.PoloID.Trim & " AND " & vbCrLf
                        ''sqlstr &= " TW_Acquisti.TW_Acquisti_Periodo = " & PeriodoRiferimento.Trim
                        sqlstr &= "     TW_Acquisti.TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & vbCrLf

                        sqlCommandTemp.Connection = cnn2
                        sqlCommandTemp.CommandText = sqlstr
                        sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                        sqlCommandTemp.CommandType = CommandType.Text
                        Try
                            Dim api As Integer = sqlCommandTemp.ExecuteNonQuery()
                            strlog.Append("OK").Append(vbCrLf)
                        Catch ex As Exception
                            strlog.Append(ex.Message.Trim).Append(vbCrLf)
                            ScriviWH_20 = False
                            '' 
                        Finally
                            'sqlCommandTemp = Nothing
                            sqlCommandTemp.Dispose()
                        End Try
                    End If

                    Application.DoEvents()
                    '' -------------------------------------------------------
                    ''     gennaio 2017 - gestione tabella QXC_Acquisti --- INIZIO
                    '' ------------------------------------------------------- 
                    Try

                        Dim NumQxCCorretti As Integer = 0

                        sqlstr = "begin transaction"
                        sqlCommandTemp.Connection = cnn2
                        sqlCommandTemp.CommandText = sqlstr
                        sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                        sqlCommandTemp.CommandType = CommandType.Text

                        'If cn.State = ConnectionState.Closed Then
                        '    cn.Open()
                        '    nonchiudere = False
                        'End If
                        sqlCommandTemp.ExecuteNonQuery()
                        'conn.Close()
                        strlog.Append(Now.ToLongTimeString & "   Gestione QxC (tw_Acquisti_20)").Append(vbCrLf)
                        strlog.Append(Now.ToLongTimeString & "   **** PEZZI ").Append(vbCrLf)

                        Application.DoEvents()
                        'PEZZI
                        ' Nessun cliente impostato (di conseguenza anche nessun pdc)
                        sqlstr = "UPDATE TW_Acquisti_20  SET " & vbCrLf
                        sqlstr &= " TW_Acquisti_20.TW_Acquisti_Pezzi = " & vbCrLf
                        sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                        sqlstr &= "     when 1 then " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Pezzi /  TD_Correzione_QxC_QxC " & vbCrLf
                        sqlstr &= "     else " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Pezzi *  TD_Correzione_QxC_QxC end " & vbCrLf
                        '' faccio la stessa cosa sugli omaggi
                        sqlstr &= " ," & vbCrLf
                        sqlstr &= " TW_Acquisti_20.TW_Acquisti_Omaggio = " & vbCrLf
                        sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                        sqlstr &= "     when 1 then " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Omaggio /  TD_Correzione_QxC_QxC " & vbCrLf
                        sqlstr &= "     else " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Omaggio *  TD_Correzione_QxC_QxC end " & vbCrLf

                        sqlstr &= " FROM TD_Correzione_QxC_Acquisti " & vbCrLf
                        sqlstr &= "     inner join TW_Acquisti_20  on " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_Acquisti.tc_Articoli_codice = TW_Acquisti_20.tc_Articoli_codice  " & vbCrLf
                        sqlstr &= "         and " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_Acquisti.tc_soci_codice = TW_Acquisti_20.tc_soci_codice " & vbCrLf
                        sqlstr &= " where " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     TD_Correzione_QxC_Acquisti.tC_fornitori_codice=''" & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tw_acquisti_periodo between " & mPeridoAcquistiLoop & " and  " & mPeridoAcquistiLoop & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     " & mPeridoAcquistiLoop & " between TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_Al  "

                        sqlCommandTemp.CommandText = sqlstr

                        NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                        '' solo fornitore impostato -- gennaio 2017
                        sqlstr = "UPDATE TW_Acquisti_20  SET " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.TW_Acquisti_Pezzi = " & vbCrLf
                        sqlstr &= "     case TD_Correzione_QxC_tipo_correzione" & vbCrLf
                        sqlstr &= "         when 1 then " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Pezzi /  TD_Correzione_QxC_QxC " & vbCrLf
                        sqlstr &= "         else " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Pezzi *  TD_Correzione_QxC_QxC end " & vbCrLf
                        '' faccio la stessa cosa sugli omaggi
                        sqlstr &= " ," & vbCrLf
                        sqlstr &= " TW_Acquisti_20.TW_Acquisti_Omaggio = " & vbCrLf
                        sqlstr &= " case TD_Correzione_QxC_tipo_correzione " & vbCrLf
                        sqlstr &= "     when 1 then " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Omaggio /  TD_Correzione_QxC_QxC " & vbCrLf
                        sqlstr &= "     else " & vbCrLf
                        sqlstr &= "             TW_Acquisti_20.TW_Acquisti_Omaggio *  TD_Correzione_QxC_QxC end " & vbCrLf

                        sqlstr &= " FROM TD_Correzione_QxC_Acquisti" & vbCrLf
                        sqlstr &= "      inner join TW_Acquisti_20 on " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_Acquisti.tc_Articoli_codice = TW_Acquisti_20.tc_Articoli_codice  " & vbCrLf
                        sqlstr &= "         and " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_Acquisti.tc_fornitori_codice = TW_Acquisti_20.TW_Acquisti_Cod_Fornitore  " & vbCrLf
                        sqlstr &= "         and " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_Acquisti.tc_soci_codice = TW_Acquisti_20.tc_soci_codice " & vbCrLf
                        sqlstr &= " where " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tw_acquisti_periodo between " & mPeridoAcquistiLoop & " and  " & mPeridoAcquistiLoop & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     " & mPeridoAcquistiLoop & " between TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_Al  " & vbCrLf

                        sqlCommandTemp.CommandText = sqlstr

                        NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()


                        'VOLUME
                        ' Nessun fornitore impostato  
                        strlog.Append(Now.ToLongTimeString & "   **** VOLUMI ").Append(vbCrLf)


                        Application.DoEvents()
                        sqlstr = "UPDATE TW_Acquisti_20 SET " & vbCrLf
                        sqlstr &= "tw_acquisti_Volume = TW_Acquisti_20.TW_acquisti_Pezzi * TC_Articoli.TC_Articoli_Capacita " & vbCrLf
                        sqlstr &= "FROM TD_Correzione_QxC_acquisti inner join TW_Acquisti_20 " & vbCrLf
                        sqlstr &= "     on  TD_Correzione_QxC_acquisti.tc_Articoli_codice = TW_Acquisti_20.tc_Articoli_codice and " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_acquisti.tc_soci_codice = TW_Acquisti_20.tc_soci_codice " & vbCrLf
                        sqlstr &= "inner join tc_Articoli on " & vbCrLf
                        sqlstr &= "         TD_Correzione_QxC_acquisti.tc_Articoli_codice = tc_Articoli.tc_Articoli_codice " & vbCrLf
                        sqlstr &= "where " & vbCrLf
                        sqlstr &= "     TD_Correzione_QxC_acquisti.tc_soci_codice=" & CodiceSocio.Trim & " and " & vbCrLf
                        sqlstr &= "     isnull(TD_Correzione_QxC_acquisti.tc_fornitori_codice,0)=0 and " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tw_acquisti_periodo between " & mPeridoAcquistiLoop & " and  " & mPeridoAcquistiLoop & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     " & mPeridoAcquistiLoop & " between TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_Al  "

                        sqlCommandTemp.CommandText = sqlstr

                        NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                        '' solo fornitore impostato 
                        sqlstr = "UPDATE TW_Acquisti_20 SET " & vbCrLf
                        sqlstr &= "     tw_Acquisti_Volume = TW_Acquisti_20.TW_Acquisti_Pezzi * TC_Articoli.TC_Articoli_Capacita " & vbCrLf
                        sqlstr &= "FROM TD_Correzione_QxC_acquisti inner join TW_Acquisti_20 " & vbCrLf
                        sqlstr &= "     on TD_Correzione_QxC_acquisti.tc_Articoli_codice = TW_Acquisti_20.tc_Articoli_codice and " & vbCrLf
                        sqlstr &= "        TD_Correzione_QxC_acquisti.tc_fornitori_codice = TW_Acquisti_20.TW_Acquisti_Cod_Fornitore and " & vbCrLf
                        sqlstr &= "        TD_Correzione_QxC_acquisti.tc_soci_codice = TW_Acquisti_20.tc_soci_codice " & vbCrLf
                        sqlstr &= "inner join tc_Articoli on " & vbCrLf
                        sqlstr &= "        TD_Correzione_QxC_acquisti.tc_Articoli_codice = tc_Articoli.tc_Articoli_codice " & vbCrLf
                        sqlstr &= "where " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tc_soci_codice=" & CodiceSocio.Trim & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     TW_Acquisti_20.tw_acquisti_periodo between " & mPeridoAcquistiLoop & " and  " & mPeridoAcquistiLoop & vbCrLf
                        sqlstr &= "     and " & vbCrLf
                        sqlstr &= "     " & mPeridoAcquistiLoop & " between TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_Al  " & vbCrLf

                        sqlCommandTemp.CommandText = sqlstr

                        NumQxCCorretti = NumQxCCorretti + sqlCommandTemp.ExecuteNonQuery()

                        Application.DoEvents()
                        sqlstr = "Update TD_Correzione_QxC_acquisti set TD_Correzione_QxC_applicato = 1 "
                        sqlstr &= "where "
                        sqlstr &= "TD_Correzione_QxC_acquisti.tc_soci_codice=" & CodiceSocio.Trim & " "
                        sqlstr &= " and " & mPeridoAcquistiLoop & " between TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_dal and TD_Correzione_QxC_Acquisti.TD_Correzione_QxC_periodo_Al  "

                        sqlCommandTemp.CommandText = sqlstr

                        sqlCommandTemp.ExecuteNonQuery()

                        sqlstr = "COMMIT TRANSACTION"
                        sqlCommandTemp.CommandText = sqlstr
                        'conn.Open()
                        sqlCommandTemp.ExecuteNonQuery()

                        'If Not nonchiudere Then
                        '    cn.Close()
                        'End If

                        If NumQxCCorretti > 0 Then
                            NumQxCCorretti = CInt(NumQxCCorretti / 2)
                            strlog.Append("QxC Corretti: " & NumQxCCorretti.ToString).Append(vbCrLf)

                        End If
                        strlog.Append(Now.ToLongTimeString & "   Gestione QxC (tw_acquisti) END").Append(vbCrLf)


                        Application.DoEvents()
                    Catch ex As Exception
                        sqlstr = "ROLLBACK TRANSACTION"
                        sqlCommandTemp.CommandText = sqlstr
                        'If cn.State = ConnectionState.Closed Then
                        '    cn.Open()
                        'End If
                        sqlCommandTemp.ExecuteNonQuery()


                        'If Not nonchiudere Then
                        '    cn.Close()
                        'End If
                        strlog.Append(ex.Message.Trim).Append(vbCrLf)
                        ScriviWH_20 = False
                    End Try
                    '' -------------------------------------------------------
                    ''     gennaio 2017 - gestione tabella QXC_Acquisti --- FINE 
                    '' -------------------------------------------------------

                    '' scarico dei valori su TW_Acquisti per avere i totali mensili


                    'sqlstr = "insert into TW_Acquisti "


                    'sqlstr &= " ("
                    'sqlstr &= " TC_Soci_Codice,"
                    'sqlstr &= " TC_Soci_Polo,"
                    'sqlstr &= " TW_Acquisti_periodo,"
                    'sqlstr &= " TC_Articoli_Codice,"
                    'sqlstr &= " TW_Acquisti_Pezzi,"
                    'sqlstr &= " TW_Acquisti_Valore,"
                    'sqlstr &= " TW_acquisti_Volume,"
                    'sqlstr &= " TW_acquisti_Colli"
                    'sqlstr &= " )"

                    sqlstr = "Insert Into TW_Acquisti " & vbCrLf
                    sqlstr &= " SELECT TC_Soci_Codice" & vbCrLf
                    sqlstr &= "       ,TC_Soci_Polo" & vbCrLf
                    sqlstr &= "       ,TW_Acquisti_periodo"
                    sqlstr &= "       ,TC_Articoli_Codice"
                    sqlstr &= "       ,sum(TW_Acquisti_Pezzi)" & vbCrLf
                    sqlstr &= "       ,sum(TW_Acquisti_Valore)" & vbCrLf
                    sqlstr &= "       ,sum(TW_acquisti_Volume)" & vbCrLf
                    sqlstr &= "       ,sum(TW_acquisti_Colli)" & vbCrLf
                    '
                    sqlstr &= "   FROM TW_Acquisti_20" & vbCrLf
                    sqlstr &= "   where " & vbCrLf
                    sqlstr &= " 	    TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
                    sqlstr &= " 	and " & vbCrLf
                    ' sqlstr &= " 	TW_Acquisti_Periodo =  " & PeriodoRiferimento.Trim & vbCrLf
                    sqlstr &= "         TW_Acquisti_20.TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & vbCrLf

                    sqlstr &= "   group by" & vbCrLf
                    sqlstr &= " 	   TC_Soci_Codice" & vbCrLf
                    sqlstr &= "       ,TC_Soci_Polo" & vbCrLf
                    sqlstr &= "       ,TW_Acquisti_Periodo" & vbCrLf
                    sqlstr &= "       ,TC_Articoli_Codice" & vbCrLf

                    sqlCommandTemp.Connection = cnn2
                    sqlCommandTemp.CommandText = sqlstr
                    sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                    sqlCommandTemp.CommandType = CommandType.Text
                    Try
                        strlog.Append(Now.ToLongTimeString & " 15x - Scarico Dati su tabella TW_Acquisti (WH 1.0) ")

                        Application.DoEvents()
                        sqlCommandTemp.ExecuteNonQuery()
                        strlog.Append("OK").Append(vbCrLf)
                    Catch ex As Exception
                        strlog.Append(ex.Message.Trim).Append(vbCrLf)
                        ScriviWH_20 = False
                        '' 
                    Finally
                        'sqlCommandTemp = Nothing
                        sqlCommandTemp.Dispose()
                    End Try


                    Application.DoEvents()

                    '''' aggiornamento colli

                    Try

                        Dim NumQxCCorretti As Integer = 0

                        sqlstr = "begin transaction"
                        sqlCommandTemp.Connection = cnn2
                        sqlCommandTemp.CommandText = "begin transaction"
                        sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                        sqlCommandTemp.CommandType = CommandType.Text


                        sqlCommandTemp.ExecuteNonQuery()

                        strlog.Append(Now.ToLongTimeString & "   **** ACQUISTI 1.0 Periodo " & mPeridoAcquistiLoop.Trim).Append(vbCrLf)
                        sqlstr = ""
                        sqlstr &= " UPDATE TW_acquisti " & vbCrLf
                        sqlstr &= " SET TW_acquisti_Colli = round(cast(TW_Acquisti_Pezzi as float) / [TC_Articoli].TC_QXC_Codice,4)" & vbCrLf
                        sqlstr &= " FROM TW_acquisti" & vbCrLf
                        sqlstr &= " JOIN [TC_Articoli] ON " & vbCrLf
                        sqlstr &= " 		TW_acquisti.TC_Articoli_Codice = [TC_Articoli].TC_Articoli_Codice" & vbCrLf
                        sqlstr &= " WHERE  " & vbCrLf
                        sqlstr &= "         TW_acquisti.TC_Soci_Codice =  " & CodiceSocio.Trim & vbCrLf
                        'sqlstr &= " AND TW_acquisti.TW_acquisti_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
                        sqlstr &= "         AND   " & vbCrLf
                        sqlstr &= "         TW_Acquisti.TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & vbCrLf


                        sqlCommandTemp.CommandText = sqlstr
                        Try
                            sqlCommandTemp.ExecuteNonQuery()
                        Catch ex As Exception
                            strlog.Append(ex.Message.Trim).Append(vbCrLf)
                            ScriviWH_20 = False
                        End Try

                        strlog.Append(Now.ToLongTimeString & "   **** ACQUISTI 2.0 Periodo " & mPeridoAcquistiLoop.Trim).Append(vbCrLf)
                        sqlstr = ""
                        sqlstr &= " UPDATE TW_acquisti_20 " & vbCrLf
                        sqlstr &= " SET TW_acquisti_Colli = round(cast(TW_Acquisti_Pezzi as float) / [TC_Articoli].TC_QXC_Codice,4)" & vbCrLf
                        sqlstr &= " FROM TW_acquisti_20" & vbCrLf
                        sqlstr &= " JOIN [TC_Articoli] ON " & vbCrLf
                        sqlstr &= " 		TW_acquisti_20.TC_Articoli_Codice = [TC_Articoli].TC_Articoli_Codice" & vbCrLf
                        ''sqlstr &= " WHERE     TW_acquisti_20.TC_Soci_Codice =  " & CodiceSocio.Trim & " AND TW_acquisti_20.TW_acquisti_Periodo = " & PeriodoRiferimento.Trim & vbCrLf
                        sqlstr &= " WHERE  " & vbCrLf
                        sqlstr &= "         TW_acquisti_20.TC_Soci_Codice =  " & CodiceSocio.Trim & vbCrLf
                        sqlstr &= "         AND   " & vbCrLf
                        sqlstr &= "         TW_acquisti_20.TW_Acquisti_Periodo = " & mPeridoAcquistiLoop.Trim & vbCrLf

                        sqlCommandTemp.CommandText = sqlstr
                        Try
                            sqlCommandTemp.ExecuteNonQuery()
                        Catch ex As Exception
                            strlog.Append(ex.Message.Trim).Append(vbCrLf)
                            ScriviWH_20 = False
                        End Try

                        sqlCommandTemp.CommandText = "COMMIT TRANSACTION"
                        sqlCommandTemp.ExecuteNonQuery()

                        strlog.Append(Now.ToLongTimeString & "   Aggiornamento COLLI END").Append(vbCrLf)

                        Application.DoEvents()
                    Catch ex As Exception
                        sqlstr = "ROLLBACK TRANSACTION"
                        sqlCommandTemp.CommandText = sqlstr

                        sqlCommandTemp.ExecuteNonQuery()

                        strlog.Append(ex.Message.Trim).Append(vbCrLf)
                        ScriviWH_20 = False
                    End Try

                Next mNumeroPeriodoAcquisti
            End If  ''If mPeriodiAcquisti <> "" Then




            '' Aggiornamento Colli Vendite - Giugno 2022 (prima stava nel giro acquisti)



            strlog.Append(Now.ToLongTimeString & "   Aggiornamento COLLI ").Append(vbCrLf)
                strlog.Append(Now.ToLongTimeString & "   **** VENDITE 1.0").Append(vbCrLf)
            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " UPDATE TW_Vendite " & vbCrLf
            sqlstr &= " set  TW_Vendite_Colli  = round(cast(TW_Vendite_Pezzi as float) / [TC_Articoli].TC_QXC_Codice,4)" & vbCrLf
            sqlstr &= " FROM         TW_Vendite INNER JOIN" & vbCrLf
            sqlstr &= " TC_Articoli ON TW_Vendite.TC_Articoli_Codice = TC_Articoli.TC_Articoli_Codice " & vbCrLf
            sqlstr &= " WHERE     TW_Vendite.TC_Soci_Codice =  " & CodiceSocio.Trim & " AND TW_Vendite.TW_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf

            sqlCommandTemp.CommandText = sqlstr
            Try
                sqlCommandTemp.ExecuteNonQuery()
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
            End Try

            strlog.Append(Now.ToLongTimeString & "   **** VENDITE 2.0").Append(vbCrLf)

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " UPDATE TW_Vendite_20 " & vbCrLf
            sqlstr &= " set  TW_Vendite_Colli  = round(cast(TW_Vendite_Pezzi as float) / [TC_Articoli].TC_QXC_Codice,4)" & vbCrLf
            sqlstr &= " FROM         TW_Vendite_20  INNER JOIN" & vbCrLf
            sqlstr &= " TC_Articoli ON TW_Vendite_20.TC_Articoli_Codice = TC_Articoli.TC_Articoli_Codice " & vbCrLf
            sqlstr &= " WHERE     TW_Vendite_20.TC_Soci_Codice =  " & CodiceSocio.Trim & " AND TW_Vendite_20.TW_Vendite_Periodo = " & PeriodoRiferimento.Trim & vbCrLf

            sqlCommandTemp.CommandText = sqlstr

            Try
                sqlCommandTemp.ExecuteNonQuery()
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
            End Try


            '' fine aggiornamento colli Vendite


            '' Marzo 2021 -- aggiornamento valori per vendite su categorie sconti - Canvass - Abbuoni
            '' gli importi venfgono forzati come negativi



            strlog.Append(Now.ToLongTimeString & "   15 Ya - Aggiornamento Importi Canvass/Abbuoni periodo / socio TW_Vendite_20")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " update twv" & vbCrLf
            sqlstr &= " set twv.TW_Vendite_Valore = abs(twv.TW_Vendite_Valore) * -1" & vbCrLf
            sqlstr &= " FROM TW_Vendite_20 twv" & vbCrLf
            sqlstr &= " 	inner join TC_Articoli on " & vbCrLf
            sqlstr &= "            twv.TC_Articoli_Codice = TC_Articoli.TC_Articoli_Codice" & vbCrLf
            sqlstr &= " where [TC_Categorie_Merceologiche_Codice] =  99" & vbCrLf

            sqlstr &= " and TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf
            sqlstr &= " and [TW_Vendite_Periodo]=" & PeriodoRiferimento.Trim & vbCrLf


            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            strlog.Append(Now.ToLongTimeString & "   15 Yb - Aggiornamento Importi Canvass/Abbuoni periodo / socio TW_Vendite")

            Application.DoEvents()
            sqlstr = sqlstr.Replace("TW_Vendite_20", "TW_Vendite")

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()

            '''' fine loop per acqusiti su tutti i periodi del flusso


            'If lblstato1.Text <> "" Then
            '    lblstato1.Visible = True
            'Else
            'End If
            '''''''''''

            '*******
            '*******
            ' Aggiornamento stato del periodo / socio 
            strlog.Append(Now.ToLongTimeString & "   16 -Aggiornamento stato del periodo / socio ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Update  TC_Flussi set  TC_Flussi_Stato_Flusso = 0 "
            sqlstr &= " WHERE  (TC_Soci_Codice = " & CodiceSocio.Trim & ") AND (TC_Flussi_Periodo = " & PeriodoRiferimento.Trim & " and TC_Flussi_Stato_Flusso = 1)"

            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                ScriviWH_20 = False
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()

            '' Giugno 2022 -- 
            '' eliminato blocco aggiornamento tabelle agenti.
            '' 
            '' la fase viene eseguita dalla procedura "INTEGRATION" che gira prima, se lasciato il blocco cancella i dati anagrafici
            '' 

            'strlog.Append("----------------------------------------------").Append(vbCrLf)
            'strlog.Append(Now.ToLongTimeString & "   Valorizzazione TW_AGENTI ").Append(vbCrLf)

            'strlog.Append(Now.ToLongTimeString & "   Cancellazione - ")

            'Application.DoEvents()
            'sqlstr = ""
            'sqlstr &= " Delete"
            'sqlstr &= " FROM         tw_agenti"
            'sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") "
            ''
            'sqlCommandTemp.Connection = cnn2
            'sqlCommandTemp.CommandText = sqlstr
            'sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            'sqlCommandTemp.CommandType = CommandType.Text
            'Try
            '    sqlCommandTemp.ExecuteNonQuery()
            '    strlog.Append("OK").Append(vbCrLf)
            'Catch ex As Exception
            '    strlog.Append(ex.Message.Trim).Append(vbCrLf)
            '    ScriviWH_20 = False
            '    '' 
            'Finally
            '    'sqlCommandTemp = Nothing
            '    sqlCommandTemp.Dispose()
            'End Try

            'Application.DoEvents()
            'strlog.Append(Now.ToLongTimeString & "   Inserimento - ")


            'Application.DoEvents()
            'sqlstr = ""
            'sqlstr &= " insert into tw_agenti "
            'sqlstr &= " 	(TC_Soci_Codice,TC_Soci_Polo,TW_Clienti_Agente,TW_Clienti_Agente_Descrizione)"
            'sqlstr &= " 	SELECT distinct "
            'sqlstr &= " 		[TC_Soci_Codice]"
            'sqlstr &= " 		,[TC_Soci_Polo]"
            'sqlstr &= " 		,rtrim([TW_Clienti_Agente]) as TW_Clienti_Agente"
            'sqlstr &= " 		,cast([TC_Soci_Codice] as varchar(3)) + ' ' + cast([TC_Soci_Polo] as varchar(3)) + ' ' + RTRIM(ltrim([TW_Clienti_Agente])) as descrip"
            'sqlstr &= " 	FROM [TW_Clienti]"
            'sqlstr &= "     WHERE     (TW_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & ") "
            ''
            'sqlCommandTemp.Connection = cnn2
            'sqlCommandTemp.CommandText = sqlstr
            'sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            'sqlCommandTemp.CommandType = CommandType.Text
            'Try
            '    sqlCommandTemp.ExecuteNonQuery()
            '    strlog.Append("OK").Append(vbCrLf)
            'Catch ex As Exception
            '    strlog.Append(ex.Message.Trim).Append(vbCrLf)
            '    ScriviWH_20 = False
            '    '' 
            'Finally
            '    'sqlCommandTemp = Nothing
            '    sqlCommandTemp.Dispose()
            'End Try

            '' Giugno 2022 -- FINE
            '' eliminato blocco aggiornamento tabelle agenti.

            Application.DoEvents()
            '' agosto 2023 -- scarico i dati sulla tabella tw_fatturazione solo per i soci NON smartHoreca (non passerà praticamente mai a qui, ma nel caso vengono gestiti
            If AzioneDaEseguire = "RICEZIONEFLUSSI" Then
                strlog.Append("----------------------------------------------").Append(vbCrLf)
                strlog.Append(Now.ToLongTimeString & "   Scrittura Anagrafica Clienti Fatturazione").Append(vbCrLf)

                strlog.Append(Now.ToLongTimeString & "   Inserimento Nuovi Clienti ")
                sqlstr = ""
                sqlstr &= "insert into tw_fatturazione" & vbCrLf
                sqlstr &= "SELECT distinct " & vbCrLf
                sqlstr &= "TI_Clienti.[TC_Soci_Codice]" & vbCrLf
                sqlstr &= ",TI_Clienti.[TC_Soci_Polo]" & vbCrLf
                sqlstr &= ",null as [TW_Clienti_Codice]" & vbCrLf
                sqlstr &= ",'' as [TW_Clienti_Descrizione]" & vbCrLf
                sqlstr &= " ,TI_Clienti.[TI_Clienti_Ragione_Sociale]" & vbCrLf
                sqlstr &= ",TI_Clienti.[TI_Clienti_P_IVA]" & vbCrLf
                sqlstr &= " ,TI_Clienti.[TI_Clienti_Insegna]" & vbCrLf
                sqlstr &= " ,TI_Clienti.[TI_Clienti_Codice]" & vbCrLf
                sqlstr &= "FROM TI_Clienti " & vbCrLf
                sqlstr &= "left join TW_Fatturazione on" & vbCrLf
                sqlstr &= "TW_Fatturazione.TC_Soci_Codice = TI_Clienti.TC_Soci_Codice" & vbCrLf
                sqlstr &= "and" & vbCrLf
                sqlstr &= "TW_Fatturazione.TC_Soci_Polo = TI_Clienti.TC_Soci_Polo" & vbCrLf
                sqlstr &= "and " & vbCrLf
                sqlstr &= "TW_Fatturazione.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice" & vbCrLf
                sqlstr &= "and " & vbCrLf
                sqlstr &= "TW_Fatturazione.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice_pdc" & vbCrLf
                sqlstr &= "where " & vbCrLf

                sqlstr &= "TW_Fatturazione.TC_Soci_Codice is null" & vbCrLf
                sqlstr &= "and" & vbCrLf
                sqlstr &= "TI_Clienti.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice_pdc" & vbCrLf
                sqlstr &= "and TI_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf

                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try
                '' update dati anangrafici clienti esistenti
                strlog.Append(Now.ToLongTimeString & "   Update Clienti Esistenti")
                sqlstr = ""
                sqlstr &= "update  tw_fatturazione" & vbCrLf
                sqlstr &= "Set" & vbCrLf
                sqlstr &= "  TW_Fatturazione.TW_Clienti_Ragione_Sociale = TI_Clienti.TI_Clienti_Ragione_Sociale," & vbCrLf
                sqlstr &= "  TW_Fatturazione.TW_Clienti_P_IVA = TI_Clienti.TI_Clienti_P_IVA," & vbCrLf
                sqlstr &= "  TW_Fatturazione.TW_Clienti_Insegna = TI_Clienti.TI_Clienti_Insegna" & vbCrLf
                sqlstr &= "From TI_Clienti " & vbCrLf
                sqlstr &= "  inner Join TW_Fatturazione On" & vbCrLf
                sqlstr &= "     TW_Fatturazione.TC_Soci_Codice = TI_Clienti.TC_Soci_Codice" & vbCrLf
                sqlstr &= "     And" & vbCrLf
                sqlstr &= "	    TW_Fatturazione.TC_Soci_Polo = TI_Clienti.TC_Soci_Polo" & vbCrLf
                sqlstr &= "	    And " & vbCrLf
                sqlstr &= "	    TW_Fatturazione.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice" & vbCrLf
                sqlstr &= "	    And " & vbCrLf
                sqlstr &= "	    TW_Fatturazione.TI_Clienti_Codice = TI_Clienti.TI_Clienti_Codice_pdc" & vbCrLf
                sqlstr &= " where  TI_Clienti.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf

                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try




                '' Assegnazione codici interni cda presi da TD_clienti_20 quando esistono
                strlog.Append(Now.ToLongTimeString & "   Assegna codici interni Clienti fatturazione  ")

                sqlstr = ""
                sqlstr &= "update TW_Fatturazione" & vbCrLf
                sqlstr &= "	    set TW_Fatturazione.TW_Clienti_Codice = TD_Clienti_20.TD_Clienti_Codice" & vbCrLf
                sqlstr &= "FROM TW_Fatturazione" & vbCrLf
                sqlstr &= "			inner join TD_Clienti_20 on" & vbCrLf
                sqlstr &= "				TD_Clienti_20.TC_Soci_Codice = TW_Fatturazione.TC_Soci_Codice" & vbCrLf
                sqlstr &= "			and " & vbCrLf
                sqlstr &= "				TD_Clienti_20.TC_Soci_Polo = TW_Fatturazione.TC_Soci_Polo" & vbCrLf
                sqlstr &= "			and " & vbCrLf
                sqlstr &= "				TD_Clienti_20.Ti_Clienti_Codice = TW_Fatturazione.Ti_Clienti_Codice" & vbCrLf
                sqlstr &= " And " & vbCrLf
                sqlstr &= "				TD_Clienti_20.TI_Clienti_Codice_Pdc = TW_Fatturazione.Ti_Clienti_Codice" & vbCrLf
                sqlstr &= " where  TW_Fatturazione.TC_Soci_Codice = " & CodiceSocio.Trim & vbCrLf

                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = sqlstr
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try
            End If
            '*******
            '*******
            '''''''''''''''''''
            '''''''''''''''''''
            '''''''' fase di cancellazione dei dati dalle tabelle TI per il socio/periodo chiuso
            '''''''''''''''''''
            '''''''
            strlog.Append("----------------------------------------------").Append(vbCrLf)
            strlog.Append(Now.ToLongTimeString & "   PULIZIA TABELLE TI per il socio/periodo chiuso").Append(vbCrLf)

            '''''''''''''
            '' Clienti
            '''''''''''''



            strlog.Append(Now.ToLongTimeString & "   17 - CLIENTI ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TI_Clienti"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") And (TI_Clienti_periodo = " & datariferimento & ")"


            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try



            Application.DoEvents()
            '''''''''''''
            '' Fornitori
            '''''''''''''
            strlog.Append(Now.ToLongTimeString & "   18 - FORNITORI ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TI_Fornitori"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") And (TI_Fornitori_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            '''''''''''''
            '' Articoli
            '''''''''''''
            strlog.Append(Now.ToLongTimeString & "   19 - ARTICOLI ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TI_Articoli"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") And (TI_Articoli_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try

            Application.DoEvents()
            '''''''''''''
            '' Acquisti
            '''''''''''''
            strlog.Append(Now.ToLongTimeString & "   20 - ACQUISTI ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TI_Acquisti"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") And (TI_Acquisti_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try
            '''''''''''''
            '' Vendite
            '''''''''''''
            strlog.Append(Now.ToLongTimeString & "   21 - VENDITE ")

            Application.DoEvents()
            sqlstr = ""
            sqlstr &= " Delete"
            sqlstr &= " FROM         TI_Vendite"
            sqlstr &= " WHERE     (TC_Soci_Codice = " & CodiceSocio.Trim & ") And (TI_Vendite_periodo = " & PeriodoRiferimento.Trim & ")"
            '
            sqlCommandTemp.Connection = cnn2
            sqlCommandTemp.CommandText = sqlstr
            sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            sqlCommandTemp.CommandType = CommandType.Text
            Try
                sqlCommandTemp.ExecuteNonQuery()
                strlog.Append("OK").Append(vbCrLf)
            Catch ex As Exception
                strlog.Append(ex.Message.Trim).Append(vbCrLf)
                '' 
            Finally
                'sqlCommandTemp = Nothing
                sqlCommandTemp.Dispose()
            End Try
            ''   

            strlog.Append(Now.ToLongTimeString & "   PULIZIA TABELLE TI per il socio/periodo chiuso End").Append(vbCrLf)
            strlog.Append("---------------------------------------------------------------------------------------------").Append(vbCrLf)

            Application.DoEvents()

            'strlog.append( "22 - GESTIONE CLIENTI CON CATEGORIA NON CODIFICATA " & vbCrLf
            ''''  GESTIONE CLIENTI CON CATEGORIA NON CODIFICATA


            'sqlCommandTemp.Connection = cnn2
            'sqlCommandTemp.CommandText = "exec dbo.CorreggiClienti"
            'sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
            'sqlCommandTemp.CommandType = CommandType.Text
            'Try
            '    sqlCommandTemp.ExecuteNonQuery()
            'Catch ex As Exception
            '    strlog.append( "22:" & ex.Message.Trim & vbCrLf
            '    '' 
            'Finally
            '    'sqlCommandTemp = Nothing
            '    sqlCommandTemp.Dispose()
            'End Try


            ''''  GESTIONE CLIENTI CON CATEGORIA NON CODIFICATA

            'strlog.append( "22 - FUNZIONE ELIMINATA DA RUN" & vbCrLf


            ''******************************************************************
            ''                       GESTIONE NARROWCAST
            ''******************************************************************

            '
            '' maggio 2021 - scrivo su narrowcast solo per la ricezione flussi. NON inserico i soci SmartHoreca

            If AzioneDaEseguire <> "RICEZIONE" Then
                strlog.Append(Now.ToLongTimeString & "   23 - GESTIONE NARROWCAST ").Append(vbCrLf)
                strlog.Append(Now.ToLongTimeString & "   *** Selezione POLO ")

                Application.DoEvents()

                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = "SELECT TC_Soci_Polo FROM TC_Soci Where TC_Soci_Codice = " & CodiceSocio.Trim & " "
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try

                strlog.Append(Now.ToLongTimeString & "   *** PULIZIA TW_NARROWCAST  ")

                Application.DoEvents()
                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = "DELETE FROM TW_NARROWCAST WHERE TC_Soci_Codice=" & CodiceSocio.Trim & " and TC_Soci_polo=" & Struttura_socio.PoloID.Trim & " and TW_narrowcast_periodo= " & PeriodoRiferimento.Trim & " And TW_Narrowcast_import='I' and tw_narrowcast_stato = 1 "
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try


                strlog.Append(Now.ToLongTimeString & "   *** AGGIUNTA SOCIO  ")

                Application.DoEvents()
                sqlCommandTemp.Connection = cnn2
                sqlCommandTemp.CommandText = "INSERT INTO TW_NARROWCAST VALUES (" & CodiceSocio.Trim & "," & Struttura_socio.PoloID.Trim & ", " & PeriodoRiferimento.Trim & ",'I',1)"
                sqlCommandTemp.CommandTimeout = SQL_TIMEOUT
                sqlCommandTemp.CommandType = CommandType.Text
                Try
                    sqlCommandTemp.ExecuteNonQuery()
                    strlog.Append("OK").Append(vbCrLf)
                Catch ex As Exception
                    strlog.Append(ex.Message.Trim).Append(vbCrLf)
                    '' 
                Finally
                    'sqlCommandTemp = Nothing
                    sqlCommandTemp.Dispose()
                End Try
                strlog.Append(Now.ToLongTimeString & "   23 FINE GESTIONE NARROWCAST ").Append(vbCrLf)
            End If
            Application.DoEvents()

            ''******************************************************************
            ''                       GESTIONE NARROWCAST
            ''******************************************************************
            '' eliminata in via preliminare. da definire se ripristinare
            ''******************************************************************
            ''******************************************************************


        End Using
        strlog.Append("****************************************************").Append(vbCrLf)
        strlog.Append("                 FINE ELABORAZIONE ").Append(vbCrLf)
        strlog.Append("                 " & Now.ToString).Append(vbCrLf)
        strlog.Append("****************************************************").Append(vbCrLf)

        Application.DoEvents()
        'FINE NUOVA VERSIONE


        'MsgBox("FASE TERMINATA - VERIFICARE IL LOG", MsgBoxStyle.Information, "PASSAGGIO WH")

    End Function
    Public Shared Function periodoRiferimento(ByVal SocioID As String, ByVal PoloID As String, ByVal datariferimento As String) As String

        Dim strSQL As String = Nothing
        strSQL = "SELECT TC_Flussi_Periodo_Riferimento "
        strSQL = strSQL & " FROM TC_Flussi "
        strSQL = strSQL & " WHERE TC_Soci_Codice = " & SocioID.ToString
        strSQL = strSQL & " AND TC_Soci_Polo = " & PoloID.ToString
        strSQL = strSQL & " AND TC_Flussi_Periodo = " & datariferimento.Trim
        strSQL = strSQL & " AND TC_Flussi_Tipo_Flussi = 1 " '1 = tipoClienti
        Try

            periodoRiferimento = Globale_SH.EseguiComandoScalar(strSQL)

        Catch ex As Exception

            periodoRiferimento = datariferimento
        End Try

    End Function
    Public Shared Function SendMail(ByVal strlog As StringBuilder, ByVal daDove As String) As String
        'server(smtp) : news.cdaweb.it
        'email:  smarthoreca.alert@news.cdaweb.it
        'utente: smarthoreca.alert@news.cdaweb.it
        'password: 1t4ly5b5
        'Dim mTo As String = "m_fusetto@hotmail.com"
        'Dim mCc As String = "max_play@yahoo.it"
        Dim mTo As String = "dwh@cdaweb.it"
        Dim mCc As String = "susanna.mojoli@cdaweb.it"

        ' Dim mTo As String = "martino.mezzero@cdaweb.it;susanna.mojoli@cdaweb.it"
        SendMail = ""

        'If MsgBox("Confermi Invio Mail?", MsgBoxStyle.Question + MsgBoxStyle.YesNo, "MAIL CLIENTE") = MsgBoxResult.Yes Then
        'SendEmail.SendMessage(TOggettoMail.Text.Trim, TTestomail.Text.Trim, My.Settings.User, TClienteMail.Text.Trim, "", My.Settings.SmtpServer)
        ''Globale.GetSetup()

        Dim testo As String = "Si è verificato un problema in fase di " & daDove & vbCrLf & vbCrLf &
                              "Verificare le informazioni riportate di seguito" & vbCrLf & vbCrLf &
                              strlog.ToString

        Try
            Dim SmtpServer As New SmtpClient()
            Dim mail As New MailMessage()
            SmtpServer.Credentials = New _
            Net.NetworkCredential("smarthoreca.alert@news.cdaweb.it", "1t4ly5b5")
            SmtpServer.Port = 25
            SmtpServer.Host = "news.cdaweb.it" '"smtp.gmail.com"
            mail = New MailMessage()
            mail.From = New MailAddress("ricezionedati.alert@news.cdaweb.it")
            mail.To.Add(mTo)
            mail.CC.Add(mCc)
            mail.Subject = "Anomalia " & daDove
            mail.Body = testo
            SmtpServer.Send(mail)
            'MsgBox("mail send")
        Catch ex As Net.Mail.SmtpException
            strlog.Append("Invio Mail Fallito.").Append(vbCrLf).Append(ex.Message).Append(vbCrLf)
            SendMail = ex.Message
            'strlog.AppendLine(ex.Message).AppendLine()
        End Try


        'Try
        '    'Creo la mail
        '    Dim mail As New MailMessage("ricezionedati.alert@news.cdaweb.it", _
        '                                 mTo, _
        '                                "Anomalia " & daDove, _
        '                                testo)
        '    'Dim mail_COPIA As New MailMessage("smarthoreca.alert@news.cdaweb.it", _
        '    '                            "smarthoreca.alert@news.cdaweb.it", _
        '    '                             IIf(Globale.gRagioneSocialeSocio.Trim = "", "", Globale.gRagioneSocialeSocio & "  ") & "Anomalia " & daDove, _
        '    '                            "MAIL INVIATA A : " & Globale.gEMailAdmin & vbCrLf & vbCrLf & testo)
        '    'Istanzio l'smtp 
        '    Dim SmtpC As New SmtpClient("news.cdaweb.it", "25")
        '    '****
        '    SmtpC.Credentials = New System.Net.NetworkCredential("smarthoreca.alert@news.cdaweb.it", "1t4ly5b5")
        '    'Invio la mail
        '    SmtpC.Send(mail)
        '    ''Invio la mail di copia
        '    'SmtpC.Send(mail_COPIA)
        'Catch ex As Net.Mail.SmtpException 'Exception
        '    'If Not Globale.EsecuzioneAutomatica Then
        '    '    MsgBox("Invio Mail Fallito." & vbCrLf & ex.Message, MsgBoxStyle.Critical, "MAIL SOCIO")
        '    'End If
        '    strlog.Append("Invio Mail Fallito.").Append(vbCrLf).Append(ex.Message).Append(vbCrLf)
        '    SendMail = ex.Message
        '    'strlog.AppendLine(ex.Message).AppendLine()
        'End Try

        'End If
    End Function
    Public Shared Function SendMailMancataRicezioneSH(ByVal Default_Socio As Globale_SH.Str_Socio, ByVal socio As String) As String
        'server(smtp) : news.cdaweb.it
        'email:  smarthoreca.alert@news.cdaweb.it
        'utente: smarthoreca.alert@news.cdaweb.it
        'password: 1t4ly5b5
        'Dim mTo As String = "m_fusetto@hotmail.com"
        'Dim mCc As String = "max_play@yahoo.it"
        Dim mTo As String = "dwh@cdaweb.it"
        '' Dim mCc As String = "m_fusetto@hotmail.com"
        '' Dim mCc As String = "susanna.mojoli@cdaweb.it"
        ''Dim mCc1 As String = "n.cardellini@cdaweb.it"


        SendMailMancataRicezioneSH = ""



        Dim testo As String = "I dati del socio  " & socio & vbCrLf &
            "non risultano aggiornati, di seguito i valori presenti" & vbCrLf & vbCrLf &
            "ID   ultima Consegna " & Default_Socio.Last_Id_Consegna & vbCrLf & vbCrLf &
            "Data ultima bolla    " & Default_Socio.Last_doc_trasporto_data & vbCrLf & vbCrLf &
            "Data ultima COnsegna " & Default_Socio.Last_data_consegna

        Try
            Dim SmtpServer As New SmtpClient()
            Dim mail As New MailMessage()
            SmtpServer.Credentials = New _
            Net.NetworkCredential("smarthoreca.alert@news.cdaweb.it", "1t4ly5b5")
            SmtpServer.Port = 25
            SmtpServer.Host = "news.cdaweb.it" '"smtp.gmail.com"
            mail = New MailMessage()
            mail.From = New MailAddress("ricezionedati.alert@news.cdaweb.it")
            mail.To.Add(mTo)
            ''  mail.CC.Add(mCc)
            '' mail.CC.Add(mCc1)
            mail.Subject = "Anomalia Ricezione Dati SH socio : " & socio
            mail.Body = testo
            SmtpServer.Send(mail)
            'MsgBox("mail send")
        Catch ex As Net.Mail.SmtpException
            strlog.Append("Invio Mail SH Fallito.").Append(vbCrLf).Append(ex.Message).Append(vbCrLf)
            SendMailMancataRicezioneSH = ex.Message
            'strlog.AppendLine(ex.Message).AppendLine()
        End Try


        'Try
        '    'Creo la mail
        '    Dim mail As New MailMessage("ricezionedati.alert@news.cdaweb.it", _
        '                                 mTo, _
        '                                "Anomalia " & daDove, _
        '                                testo)
        '    'Dim mail_COPIA As New MailMessage("smarthoreca.alert@news.cdaweb.it", _
        '    '                            "smarthoreca.alert@news.cdaweb.it", _
        '    '                             IIf(Globale.gRagioneSocialeSocio.Trim = "", "", Globale.gRagioneSocialeSocio & "  ") & "Anomalia " & daDove, _
        '    '                            "MAIL INVIATA A : " & Globale.gEMailAdmin & vbCrLf & vbCrLf & testo)
        '    'Istanzio l'smtp 
        '    Dim SmtpC As New SmtpClient("news.cdaweb.it", "25")
        '    '****
        '    SmtpC.Credentials = New System.Net.NetworkCredential("smarthoreca.alert@news.cdaweb.it", "1t4ly5b5")
        '    'Invio la mail
        '    SmtpC.Send(mail)
        '    ''Invio la mail di copia
        '    'SmtpC.Send(mail_COPIA)
        'Catch ex As Net.Mail.SmtpException 'Exception
        '    'If Not Globale.EsecuzioneAutomatica Then
        '    '    MsgBox("Invio Mail Fallito." & vbCrLf & ex.Message, MsgBoxStyle.Critical, "MAIL SOCIO")
        '    'End If
        '    strlog.Append("Invio Mail Fallito.").Append(vbCrLf).Append(ex.Message).Append(vbCrLf)
        '    SendMail = ex.Message
        '    'strlog.AppendLine(ex.Message).AppendLine()
        'End Try

        'End If
    End Function
End Class
