Attribute VB_Name = "Form_frmConsumerEngine"
Option Compare Database
Option Explicit

' Form-Eigenschaften (per Design gesetzt):
'   Zeitgeberintervall                  = 500
'   Bildlaufleisten                     = Keine
'   Datensatzmarkierer                  = Nein
'   Navigationsschaltflaechen            = Nein
'   Maximieren/Minimieren-Schaltflaechen = Keine

Private Sub Form_Load()
    InitConsumer
    ' TimerInterval sicherheitshalber nochmals setzen
    Me.TimerInterval = TIMER_INTERVAL_MS
End Sub

' Zentraler Timer-Takt - alle 500ms
Private Sub Form_Timer()
    If Not gRunning Then Exit Sub

    On Error GoTo timerErr

    gTickCounter = gTickCounter + 1

    ' -- 1. High-Priority-Commands (alle auf einmal)
    ProcessAllPendingCommands 1

    ' -- 2. Tabellen synchronisieren
    SyncTables gTickCounter

    ' -- 3. Normal-Priority-Commands
    ProcessAllPendingCommands 5

    ' -- 4. Retry-Commands faelligstellen
    ProcessRetryCommands

    ' -- 5. Heartbeat (nur alle HEARTBEAT_EVERY_N Ticks)
    If gTickCounter Mod HEARTBEAT_EVERY_N = 0 Then
        WriteHeartbeat "IDLE"
    End If

    Exit Sub

timerErr:
    ' Timer-Fehler duerfen den Consumer nicht killen -> nur loggen
    On Error Resume Next
    WriteHeartbeatDirect "ERROR", True
    gdbProducer.Execute "INSERT INTO _tblCmdLog (LogTime, CmdType, FinalStatus, ResultMsg) " & _
                        "VALUES (Now(), 'SYS_TIMER', 'ERROR', 'Kritischer Timer-Fehler: " & EscSQL(Err.Description) & "')"
    On Error GoTo 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Sicherheitsnetz: falls Quit nicht via HandleShutdown laeuft
    gRunning = False
    On Error Resume Next
    CloseConnections
End Sub
