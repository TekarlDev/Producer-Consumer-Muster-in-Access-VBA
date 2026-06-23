Attribute VB_Name = "modConsumerBridge"
Option Compare Database
Option Explicit

' -- Globale Zustandsvariablen -----------------------
Public gConsumerPID         As Long    ' PID des laufenden Consumer-Prozesses
Private gLastHeartbeatRead  As Date    ' Wann zuletzt _tblHeartbeat gelesen
Private gLastBusyLogTime    As Date    ' Wann zuletzt BUSY-Warnung geloggt

#If VBA7 Then
    Private Declare PtrSafe Function GetTickCountBridge Lib "kernel32" _
        Alias "GetTickCount" () As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetTickCountBridge Lib "kernel32" _
        Alias "GetTickCount" () As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

' Consumer starten
Public Function StartConsumer() As Boolean
    ResetHeartbeat

    Dim cmdLine As String
    cmdLine = """" & AccessExePath() & """ """ & CONSUMER_PATH & """ /nostartup"

    Dim pid As Long
    pid = Shell(cmdLine, vbHide)

    If pid = 0 Then Exit Function

    gConsumerPID = pid
    StartConsumer = True
End Function

' Consumer geordnet stoppen
Public Sub StopConsumer()
    If gConsumerPID <= 0 Then Exit Sub

    If Not IsProcessRunning(gConsumerPID) Then
        gConsumerPID = 0   ' Prozess schon tot -> sofort fertig
        Exit Sub
    End If

    SendCommand "SHUTDOWN", "", "", "", 1

    Dim db        As DAO.Database
    Dim rs        As DAO.Recordset
    Dim startTick As Long
    Set db = CurrentDb()
    startTick = GetTickCountBridge()

    Do While (GetTickCountBridge() - startTick) < 10000
        Sleep 300
        DoEvents
        If Not IsProcessRunning(gConsumerPID) Then Exit Do
        Set rs = db.OpenRecordset( _
            "SELECT IsAlive FROM _tblHeartbeat WHERE HeartbeatID=1", dbOpenForwardOnly, dbReadOnly)
        If Not rs.EOF Then
            If rs!IsAlive = False Then rs.Close: Exit Do
        End If
        rs.Close
    Loop

    gConsumerPID = 0
End Sub

Public Sub RestartConsumer()
    StopConsumer
    Sleep 1000
    DoEvents
    StartConsumer
End Sub

' Prueft ob Consumer lebt - primaer via Windows-API, DB-Read nur alle 60 Sekunden
Public Function IsConsumerAlive() As Boolean
    If gConsumerPID <= 0 Then Exit Function

    If Not IsProcessRunning(gConsumerPID) Then
        gConsumerPID = 0
        Exit Function
    End If

    If DateDiff("s", gLastHeartbeatRead, Now()) >= 60 Then
        ReadAndEvaluateHeartbeat
        gLastHeartbeatRead = Now()
    End If

    IsConsumerAlive = True
End Function

' Vorinstanz pruefen und behandeln - wird VOR StartConsumer aufgerufen
Public Sub HandleExistingConsumer()
    If gConsumerPID <= 0 Then Exit Sub   ' Keine gespeicherte PID -> nichts zu tun

    If Not IsProcessRunning(gConsumerPID) Then
        ' Prozess tot - stilles Cleanup (sauberer Shutdown in letzter Session)
        ResetHeartbeat
        gConsumerPID = 0
        Exit Sub
    End If

    ' Prozess lebt noch -> Heartbeat lesen
    Dim state    As String
    Dim lastBeat As Variant
    ReadHeartbeatState state, lastBeat

    Dim beatAge As Long
    beatAge = IIf(IsNull(lastBeat), 99999, DateDiff("s", lastBeat, Now()))

    Select Case state

        Case "IDLE", "SYNCING", "STARTING"
            ' Consumer gesund, nur Producer neu gestartet - einfach reconnecten
            MsgBox "Eine Consumer-Sitzung laeuft bereits (PID " & gConsumerPID & ")." & vbCrLf & _
                   "Die Verbindung wird wiederhergestellt.", vbInformation, "Consumer aktiv"
            gLastHeartbeatRead = Now()
            ' gConsumerPID bleibt gesetzt -> kein Neustart

        Case "BUSY"
            If beatAge >= 30 Then
                ' Eingefroren
                Dim ans As Integer
                ans = MsgBox( _
                    "Der Consumer-Prozess (PID " & gConsumerPID & ") ist seit " & _
                    beatAge & " Sekunden eingefroren (Status: BUSY)." & vbCrLf & vbCrLf & _
                    "Soll der Prozess beendet und neu gestartet werden?", _
                    vbYesNo + vbExclamation + vbDefaultButton1, _
                    "Consumer eingefroren")
                If ans = vbYes Then
                    KillProcess gConsumerPID
                    ResetHeartbeat
                    gConsumerPID = 0   ' -> StartConsumer folgt in InitProducer
                Else
                    gLastHeartbeatRead = Now()
                End If
            Else
                ' BUSY aber frischer Heartbeat -> legitim beschaeftigt, reconnecten
                MsgBox "Eine Consumer-Sitzung laeuft bereits (PID " & gConsumerPID & ", Status: BUSY)." & vbCrLf & _
                       "Die Verbindung wird wiederhergestellt.", vbInformation, "Consumer aktiv"
                gLastHeartbeatRead = Now()
            End If

        Case Else   ' STOPPING, OFFLINE, leer
            Dim ans2 As Integer
            ans2 = MsgBox( _
                "Ein Consumer-Prozess (PID " & gConsumerPID & ") ist aktiv," & vbCrLf & _
                "befindet sich aber in einem ungueltigen Zustand (""" & state & """)." & vbCrLf & vbCrLf & _
                "Soll der Prozess beendet und neu gestartet werden?", _
                vbYesNo + vbQuestion + vbDefaultButton1, _
                "Consumer - ungueltiger Zustand")
            If ans2 = vbYes Then
                KillProcess gConsumerPID
                ResetHeartbeat
                gConsumerPID = 0
            End If

    End Select
End Sub

' -- Hilfsfunktionen ----------------------------------------------------------
Private Sub ReadHeartbeatState(ByRef state As String, ByRef lastBeat As Variant)
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT ConsumerState, LastBeat FROM _tblHeartbeat WHERE HeartbeatID=1", _
        dbOpenForwardOnly, dbReadOnly)
    If Not rs.EOF Then
        state = Nz(rs!ConsumerState, "")
        lastBeat = rs!lastBeat
    End If
    rs.Close
End Sub

Private Sub ResetHeartbeat()
    On Error Resume Next
    CurrentDb().Execute _
        "UPDATE _tblHeartbeat SET IsAlive=False, ConsumerState='OFFLINE', " & _
        "ConsumerPID=0 WHERE HeartbeatID=1", dbFailOnError
    On Error GoTo 0
End Sub

Private Sub ReadAndEvaluateHeartbeat()
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb()

    On Error GoTo errHandler
    Set rs = db.OpenRecordset( _
        "SELECT ConsumerState, LastBeat FROM _tblHeartbeat WHERE HeartbeatID=1", _
        dbOpenForwardOnly, dbReadOnly)

    If rs.EOF Then rs.Close: Exit Sub

    Dim state    As String
    Dim lastBeat As Variant
    state = Nz(rs!ConsumerState, "")
    lastBeat = rs!lastBeat
    rs.Close

    ' Consumer seit ueber 30s BUSY und schreibt keinen Heartbeat mehr -> Warnung
    If state = "BUSY" And Not IsNull(lastBeat) Then
        If DateDiff("s", lastBeat, Now()) > 30 Then
            If DateDiff("s", gLastBusyLogTime, Now()) > 60 Then
                db.Execute "INSERT INTO _tblCmdLog (LogTime, CmdType, FinalStatus, ResultMsg) VALUES " & _
                    "(Now(), 'SYS', 'ERROR', 'Consumer BUSY zu lange. LastBeat: " & _
                    Format(lastBeat, "yyyy-mm-dd hh:nn:ss") & "')", dbFailOnError
                gLastBusyLogTime = Now()
            End If
        End If
    End If
    Exit Sub
errHandler:
    Debug.Print "ReadAndEvaluateHeartbeat: " & Err.Description
End Sub

' Command in Queue einstellen - Fire and forget
Public Function SendCommand(ByVal cmdType As String, _
                             ByVal targetDB As String, _
                             ByVal payload As String, _
                             ByVal params As String, _
                             ByVal priority As Integer) As Long
    Dim db As DAO.Database
    Set db = CurrentDb()
    db.Execute _
        "INSERT INTO _tblCmdQueue " & _
        "(CmdType,TargetDB,Payload,Params,Priority,Status,RetryCount,MaxRetries,CreatedAt)" & _
        " VALUES ('" & EscSQL(cmdType) & "','" & EscSQL(targetDB) & "','" & _
        EscSQL(payload) & "','" & EscSQL(params) & "'," & priority & _
        ",'PENDING',0,3,Now())", dbFailOnError

    ' Consumer-Lebendigkeit pruefen - ggf. neustarten
    If Not IsConsumerAlive() Then RestartConsumer
End Function

' Non-blocking warten bis Command abgeschlossen oder Timeout
Public Function WaitForCommand(ByVal cmdType As String, _
                                 ByVal targetDB As String, _
                                 ByVal payload As String, _
                                 ByVal params As String, _
                                 ByVal priority As Integer, _
                                 ByVal timeoutMs As Long) As String
    Dim db As DAO.Database
    Set db = CurrentDb()

    db.Execute _
        "INSERT INTO _tblCmdQueue " & _
        "(CmdType,TargetDB,Payload,Params,Priority,Status,RetryCount,MaxRetries,CreatedAt)" & _
        " VALUES ('" & EscSQL(cmdType) & "','" & EscSQL(targetDB) & "','" & _
        EscSQL(payload) & "','" & EscSQL(params) & "'," & priority & _
        ",'PENDING',0,3,Now())", dbFailOnError

    ' CmdID intern holen
    Dim rsID As DAO.Recordset
    Set rsID = db.OpenRecordset("SELECT @@IDENTITY AS NewID", dbOpenForwardOnly, dbReadOnly)
    Dim cmdID As Long
    cmdID = CLng(rsID!NewID)
    rsID.Close

    If Not IsConsumerAlive() Then RestartConsumer

    Dim startTick As Long
    startTick = GetTickCountBridge()
    Dim rs As DAO.Recordset

    Do
        Sleep 250
        DoEvents
        Set rs = db.OpenRecordset( _
            "SELECT FinalStatus, ResultMsg FROM _tblCmdLog WHERE CmdID=" & cmdID, _
            dbOpenForwardOnly, dbReadOnly)
        If Not rs.EOF Then
            WaitForCommand = Nz(rs!ResultMsg, Nz(rs!FinalStatus, "DONE"))
            rs.Close
            Exit Function
        End If
        rs.Close
    Loop While (GetTickCountBridge() - startTick) < timeoutMs

    WaitForCommand = "TIMEOUT"
End Function

' Oeffentliche Wrapper-Funktionen
Public Function RequestFullLoad(ByVal localTable As String) As String
    ' Ladedialog oeffnen (frmLoading muss im Producer existieren)
    On Error Resume Next
    DoCmd.OpenForm "frmLoading"
  
    DoEvents
    
    If CurrentProject.AllForms("frmLoading").IsLoaded Then
        Forms!frmLoading!lblStatus.Caption = "Lade " & Nz(localTable, "Daten") & " - bitte warten..."
        Forms!frmLoading.Repaint ' Erzwingt das sofortige Neuzeichnen der Oberflaeche
    End If
    
    On Error GoTo 0
    
    ' 2. Auf Consumer warten (Timeout 60 Sekunden)
    Dim result As String
    result = WaitForCommand("FULL_LOAD", "", localTable, "", 1, 60000)
    
    ' 4. Ladeanzeige schließen
    On Error Resume Next
    DoCmd.Close acForm, "frmLoading"
    On Error GoTo 0

    RequestFullLoad = result
End Function

Public Sub RequestForceSync(ByVal localTable As String)
    SendCommand "FORCE_SYNC", "", localTable, "", 1
End Sub

Public Sub SendExecSQL(ByVal targetDB As String, ByVal sql As String)
    SendCommand "EXEC_SQL", targetDB, sql, "", 1
End Sub
