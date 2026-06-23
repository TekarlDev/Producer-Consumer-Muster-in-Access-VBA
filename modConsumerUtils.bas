Attribute VB_Name = "modConsumerUtils"
Option Compare Database
Option Explicit

' -- Windows API ------------
#If VBA7 Then
    Private Declare PtrSafe Function apiGetCurrentProcessId Lib "kernel32" _
        Alias "GetCurrentProcessId" () As Long
    Private Declare PtrSafe Function apiGetTickCount Lib "kernel32" _
        Alias "GetTickCount" () As Long
#Else
    Private Declare Function apiGetCurrentProcessId Lib "kernel32" _
        Alias "GetCurrentProcessId" () As Long
    Private Declare Function apiGetTickCount Lib "kernel32" _
        Alias "GetTickCount" () As Long
#End If

Public Sub InitProducerPath()
    PRODUCER_PATH = CurrentProject.Path & "\Producer.accdb"
    
    ' Pruefen, ob Datei existiert
    If Dir(PRODUCER_PATH) = "" Then
        ' Alles schlieﬂen
        Application.Quit acQuitSaveNone
    End If
End Sub

Public Function GetCurrentProcessId() As Long
    GetCurrentProcessId = apiGetCurrentProcessId()
End Function

Public Function GetTickCount() As Long
    GetTickCount = apiGetTickCount()
End Function

' Initialisierungssequenz des Consumers
Public Sub InitConsumer()
    On Error GoTo errHandler
    
    InitProducerPath
    
    InitConnections
    
    WriteHeartbeatDirect "STARTING", False, True

    ' Verwaiste PROCESSING-Commands aus abgestuerzter Vorsession zuruecksetzen
    If Not gdbProducer Is Nothing Then
        gdbProducer.Execute _
            "UPDATE _tblCmdQueue SET Status='PENDING' WHERE Status='PROCESSING'", _
            dbFailOnError
    End If

    CleanupLogs

    gTickCounter = 0
    gRunning = True

    WriteHeartbeatDirect "IDLE", True
    Exit Sub

errHandler:
    MsgBox "Consumer InitConsumer Fehler: " & Err.Description, vbCritical
    DoCmd.Quit acQuitSaveNone
End Sub

' Heartbeat schreiben - Standard (respektiert HEARTBEAT_EVERY_N)
Public Sub WriteHeartbeat(ByVal state As String)
    If gTickCounter Mod HEARTBEAT_EVERY_N <> 0 Then Exit Sub
    WriteHeartbeatDirect state, True
End Sub

' Direkt schreiben (ohne Tick-Check) - fuer Zustandsuebergaenge wie SYNCING, BUSY
Public Sub WriteHeartbeatDirect(ByVal state As String, ByVal isAlive As Boolean, _
                                        Optional ByVal updateStartAt As Boolean = False)
    If gdbProducer Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    Dim sql As String
    sql = "UPDATE _tblHeartbeat SET " & _
          "isAlive=" & IIf(isAlive, "True", "False") & ", " & _
          "lastBeat=Now(), " & _
          "consumerPID=" & GetCurrentProcessId() & ", " & _
          "consumerState='" & EscSQL(state) & "' "
          
    ' Optionale Aktualisierung des Feldes StartedAt
    If updateStartAt Then
        sql = sql & ", StartedAt=Now() "
    End If
    
    sql = sql & "WHERE heartbeatid=1"
    
    gdbProducer.Execute sql, dbFailOnError
    
    On Error GoTo 0
End Sub

' Sync-Vorgang protokollieren
Public Sub LogSync(ByVal localTable As String, _
                    ByVal syncMode As String, _
                    ByVal recCount As Long, _
                    ByVal DurationMs As Long, _
                    ByVal status As String, _
                    ByVal errMsg As String)
    On Error Resume Next
    gdbProducer.Execute _
        "INSERT INTO _tblSyncLog (LogTime, LocalTable, SyncMode, RecordsRead, DurationMs, Status, ErrMsg) " & _
        "VALUES (Now(), '" & EscSQL(localTable) & "', '" & EscSQL(syncMode) & "', " & _
        recCount & ", " & DurationMs & ", '" & EscSQL(status) & "', '" & EscSQL(errMsg) & "')", _
        dbFailOnError
    On Error GoTo 0
End Sub

' Log-Tabellen bei ueberschreitung bereinigen
Public Sub CleanupLogs()
    If gdbProducer Is Nothing Then Exit Sub

    CleanupTable "_tblSyncLog", "LogID", SYNCLOG_MAX_ROWS, SYNCLOG_TRIM_TO
    CleanupTable "_tblCmdLog", "LogID", CMDLOG_MAX_ROWS, CMDLOG_TRIM_TO
End Sub

Private Sub CleanupTable(ByVal tblName As String, _
                           ByVal pkField As String, _
                           ByVal maxRows As Long, _
                           ByVal trimTo As Long)
    On Error Resume Next
    Dim rs As DAO.Recordset
    Set rs = gdbProducer.OpenRecordset( _
        "SELECT COUNT(*) AS cnt FROM " & tblName, dbOpenForwardOnly, dbReadOnly)
    If rs.EOF Then rs.Close: Exit Sub

    Dim cnt As Long
    cnt = CLng(rs!cnt)
    rs.Close

    If cnt > maxRows Then
        Dim deleteCount As Long
        deleteCount = cnt - trimTo
        gdbProducer.Execute _
            "DELETE FROM " & tblName & " WHERE " & pkField & " IN " & _
            "(SELECT TOP " & deleteCount & " " & pkField & " FROM " & tblName & _
            " ORDER BY " & pkField & " ASC)", dbFailOnError
    End If
    On Error GoTo 0
End Sub

Public Function EscSQL(ByVal s As String) As String
    EscSQL = Replace(s, "'", "''")
End Function

' Hilfsfunktion:  Prueft, ob eine Tabelle in einer DAO.Database existiert
Public Function TableExists(ByVal db As DAO.Database, ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = db.TableDefs(tableName)
    TableExists = (Err.Number = 0)
    On Error GoTo 0
End Function

