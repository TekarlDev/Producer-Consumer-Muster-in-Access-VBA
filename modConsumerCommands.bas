Attribute VB_Name = "modConsumerCommands"
Option Compare Database
Option Explicit

' ALLE PENDING-Commands einer Prioritaet verarbeiten
Public Sub ProcessAllPendingCommands(ByVal priority As Integer)
    ' Alle PENDING dieser Prioritaet auf einmal claimen
    gdbProducer.Execute _
        "UPDATE _tblCmdQueue SET Status='PROCESSING' " & _
        "WHERE Status='PENDING' AND Priority=" & priority, dbFailOnError
    
    ' RecordsAffected = 0: Bereits von anderer Instanz geclaimed -> ueberspringen
    If gdbProducer.RecordsAffected = 0 Then Exit Sub

    ' Genau die soeben geclaimten Commands lesen
    Dim rs    As DAO.Recordset
    Dim cmds() As CmdQueueEntry
    Dim count  As Long

    Set rs = gdbProducer.OpenRecordset( _
        "SELECT CmdID,CmdType,TargetDB,Payload,Params,Priority,MaxRetries,RetryCount " & _
        "FROM _tblCmdQueue WHERE Status='PROCESSING' AND Priority=" & priority & _
        " ORDER BY CmdID ASC", dbOpenForwardOnly, dbReadOnly)

    Do While Not rs.EOF
        ReDim Preserve cmds(count)
        With cmds(count)
            .CmdID = CLng(rs!CmdID)
            .CmdType = Nz(rs!CmdType, "")
            .TargetDB = Nz(rs!TargetDB, "")
            .Payload = Nz(rs!Payload, "")
            .Params = Nz(rs!Params, "")
            .priority = CInt(Nz(rs!priority, priority))
            .MaxRetries = CInt(Nz(rs!MaxRetries, 3))
            .RetryCount = CInt(Nz(rs!RetryCount, 0))
        End With
        count = count + 1
        rs.MoveNext
    Loop
    rs.Close

    Dim i As Long
    For i = 0 To count - 1
        DispatchCommand cmds(i)
    Next i
End Sub

' RETRY-Commands pruefen und zurueck auf PENDING setzen
Public Sub ProcessRetryCommands()
    gdbProducer.Execute _
        "UPDATE _tblCmdQueue SET Status='PENDING' " & _
        "WHERE Status='RETRY' AND NextRetryAt <= Now()", dbFailOnError
End Sub

' Command dispatchen
Private Sub DispatchCommand(ByRef cmd As CmdQueueEntry)
    Dim startTick As Long
    startTick = GetTickCount()
    WriteHeartbeatDirect "BUSY", True

    On Error GoTo dispatchErr
    Select Case cmd.CmdType
        Case "EXEC_SQL":   HandleExecSQL cmd, startTick
        Case "FULL_LOAD":  HandleFullLoad cmd, startTick
        Case "FORCE_SYNC": HandleForceSync cmd, startTick
        Case "SYS_CMD":    HandleSysCmd cmd, startTick
        Case "RELOAD_CFG": HandleReloadCfg cmd, startTick
        Case "SHUTDOWN":   HandleShutdown cmd, startTick
        Case Else:         MarkCommandError cmd, "Unbekannter CmdType: " & cmd.CmdType, startTick
    End Select
    Exit Sub
dispatchErr:
    MarkCommandRetry cmd, Err.Description, startTick
End Sub

' -- EXEC_SQL
Private Sub HandleExecSQL(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    If Not ValidateSQL(cmd.Payload, cmd.TargetDB) Then
        MarkCommandError cmd, "SQL-Validierung fehlgeschlagen: " & Left(cmd.Payload, 100), startTick
        Exit Sub
    End If

    Dim srcDB As DAO.Database
    Set srcDB = GetSourceDB(cmd.TargetDB)
    If srcDB Is Nothing Then
        MarkCommandRetry cmd, "Source nicht erreichbar: " & cmd.TargetDB, startTick
        Exit Sub
    End If

    On Error GoTo execErr
    srcDB.Execute cmd.Payload, dbFailOnError
    MarkCommandDone cmd, "OK. RecordsAffected: " & srcDB.RecordsAffected, startTick
    Exit Sub

execErr:
    MarkCommandRetry cmd, "EXEC_SQL Fehler: " & Err.Description, startTick
End Sub

' -- FULL_LOAD
Private Sub HandleFullLoad(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    If FullLoadTable(cmd.Payload) Then
        MarkCommandDone cmd, "FULL_LOAD OK: " & cmd.Payload, startTick
    Else
        MarkCommandRetry cmd, "Tabelle nicht gefunden: " & cmd.Payload, startTick
    End If
End Sub

' -- FORCE_SYNC
Private Sub HandleForceSync(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    On Error GoTo syncErr
    Dim i As Long
    For i = 0 To gSyncConfigCount - 1
        If gSyncConfigs(i).localTable = cmd.Payload Then
            
            If gSyncConfigs(i).syncMode = "FULL" Then
                SyncTableFull gSyncConfigs(i)
            Else
                If gSyncConfigs(i).TimestampField <> "" Then
                    SyncTableIncremental gSyncConfigs(i)
                End If
            End If
            
            MarkCommandDone cmd, "FORCE_SYNC OK: " & cmd.Payload, startTick
            Exit Sub
        End If
    Next i
    MarkCommandError cmd, "FORCE_SYNC: Tabelle nicht gefunden: " & cmd.Payload, startTick
    Exit Sub

syncErr:
    MarkCommandRetry cmd, "FORCE_SYNC Fehler: " & Err.Description, startTick
End Sub

' -- SYS_CMD
Private Sub HandleSysCmd(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    On Error GoTo sysErr
    Select Case UCase(cmd.Payload)
        Case "CLEANUP_LOGS"
            CleanupLogs
            MarkCommandDone cmd, "CleanupLogs OK", startTick
        Case Else
            MarkCommandError cmd, "Unbekannter SYS_CMD: " & Payload, startTick
    End Select
    Exit Sub

sysErr:
    MarkCommandRetry cmd, "SYS_CMD Fehler: " & Err.Description, startTick
End Sub

' -- RELOAD_CFG
Private Sub HandleReloadCfg(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    On Error GoTo cfgErr
    ReloadConfig
    MarkCommandDone cmd, "RELOAD_CFG OK", startTick
    Exit Sub
cfgErr:
    MarkCommandDone cmd, "RELOAD_CFG Fehler: " & Err.Description, startTick
End Sub

' -- SHUTDOWN
Private Sub HandleShutdown(ByRef cmd As CmdQueueEntry, ByVal startTick As Long)
    gRunning = False

    ' Command archivieren waehrend gdbProducer noch offen
    MarkCommandDone cmd, "SHUTDOWN eingeleitet", startTick

    ' Finalen Heartbeat ueber bestehende Verbindung
    On Error Resume Next
    gdbProducer.Execute _
        "UPDATE _tblHeartbeat SET IsAlive=False, ConsumerState='OFFLINE', " & _
        "LastBeat=Now() WHERE HeartbeatID=1", dbFailOnError
    On Error GoTo 0

    CloseConnections
    DoCmd.Quit acQuitSaveNone
End Sub

' Status-Schreibfunktionen
Public Sub MarkCommandDone(ByRef cmd As CmdQueueEntry, ByVal resultMsg As String, ByVal startTick As Long)
    gdbProducer.Execute _
        "INSERT INTO _tblCmdLog " & _
        "(LogTime,CmdID,CmdType,TargetDB,Payload,Params,FinalStatus,ResultMsg,DurationMs,RetryCount)" & _
        " VALUES (Now()," & cmd.CmdID & ",'" & EscSQL(cmd.CmdType) & "','" & _
        EscSQL(cmd.TargetDB) & "','" & EscSQL(cmd.Payload) & "','" & _
        EscSQL(cmd.Params) & "','DONE','" & EscSQL(resultMsg) & "'," & _
        (GetTickCount() - startTick) & "," & cmd.RetryCount & ")", dbFailOnError

    gdbProducer.Execute "DELETE FROM _tblCmdQueue WHERE CmdID=" & cmd.CmdID, dbFailOnError
End Sub

Public Sub MarkCommandRetry(ByRef cmd As CmdQueueEntry, ByVal errMsg As String, ByVal startTick As Long)
    Dim newCount As Integer
    newCount = cmd.RetryCount + 1

    If newCount >= cmd.MaxRetries Then
        MarkCommandError cmd, errMsg, startTick
        Exit Sub
    End If

    Dim delaySec As Long
    delaySec = (2 ^ cmd.RetryCount) * MAX_RETRY_BASE_SEC

    gdbProducer.Execute _
        "UPDATE _tblCmdQueue SET Status='RETRY', RetryCount=" & newCount & _
        ", LastError='" & EscSQL(errMsg) & "'" & _
        ", NextRetryAt=DateAdd('s'," & delaySec & ",Now())" & _
        " WHERE CmdID=" & cmd.CmdID, dbFailOnError
End Sub

Public Sub MarkCommandError(ByRef cmd As CmdQueueEntry, ByVal errMsg As String, ByVal startTick As Long)
    gdbProducer.Execute _
        "INSERT INTO _tblCmdLog " & _
        "(LogTime,CmdID,CmdType,TargetDB,Payload,Params,FinalStatus,ResultMsg,DurationMs,RetryCount)" & _
        " VALUES (Now()," & cmd.CmdID & ",'" & EscSQL(cmd.CmdType) & "','" & _
        EscSQL(cmd.TargetDB) & "','" & EscSQL(cmd.Payload) & "','" & _
        EscSQL(cmd.Params) & "','ERROR','" & EscSQL(errMsg) & "'," & _
        (GetTickCount() - startTick) & "," & cmd.RetryCount & ")", dbFailOnError

    gdbProducer.Execute _
        "DELETE FROM _tblCmdQueue WHERE CmdID=" & cmd.CmdID, dbFailOnError

    NotifyAdmin cmd.CmdID, errMsg, cmd.RetryCount
End Sub

