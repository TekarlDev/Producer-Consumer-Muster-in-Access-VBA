Attribute VB_Name = "modSetup"
Option Compare Database
Option Explicit

Public CONSUMER_PATH As String

Public Sub InitConsumerPath()
    CONSUMER_PATH = CurrentProject.Path & "\Consumer.accdb"
    
    If Dir(CONSUMER_PATH) = "" Then
        MsgBox "Synchronisationsdatei '" & CONSUMER_PATH & "' wurde nicht gefunden. Admin kontaktieren.", vbCritical
    End If
End Sub

' Einstiegspunkt - wird im Form_Load aufgerufen
Public Sub InitProducer()
    On Error GoTo Err_Init
    InitConsumerPath
    EnsureIPCTablesExist
    EnsureLocalTablesExist
    LoadConsumerPIDFromHeartbeat

    ' Alte laufende Vorinstanz behandeln
    HandleExistingConsumer

    ' Nur starten wenn kein (wiederverwendbarer) Consumer laeuft
    If gConsumerPID = 0 Then
        If Not StartConsumer() Then
            MsgBox "Der Consumer-Prozess konnte nicht gestartet werden." & vbCrLf & _
                   "Bitte Pfad pruefen: " & CONSUMER_PATH, vbCritical, "Startfehler"
        End If
    End If
    
   Exit Sub
Err_Init:
    MsgBox "Fehler bei der Producer-Initialisierung: " & Err.Description, vbCritical, "System-Start"
End Sub

Private Sub LoadConsumerPIDFromHeartbeat()
    Dim rs As DAO.Recordset
    On Error GoTo errHandler
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT ConsumerPID FROM _tblHeartbeat WHERE HeartbeatID=1", dbOpenForwardOnly, dbReadOnly)
    If Not rs.EOF Then
        If Not IsNull(rs!ConsumerPID) Then gConsumerPID = CLng(rs!ConsumerPID)
    End If
    rs.Close
    Exit Sub
errHandler:
    ' Heartbeat-Tabelle noch nicht vorhanden - kein Problem beim Erststart
End Sub

' IPC-Tabellen anlegen falls nicht vorhanden
Public Sub EnsureIPCTablesExist()
    Dim db As DAO.Database
    Set db = CurrentDb()

    ' _tblSourceConfig
    If Not TableExists(db, "_tblSourceConfig") Then
        db.Execute _
            "CREATE TABLE _tblSourceConfig (" & _
            "SourceKey TEXT(50) CONSTRAINT PK_SourceConfig PRIMARY KEY," & _
            "FilePath TEXT(255)," & _
            "IsConnected YESNO," & _
            "LastConnectAt DATETIME," & _
            "LastError MEMO)"
    End If

    ' _tblSyncConfig
    If Not TableExists(db, "_tblSyncConfig") Then
        db.Execute _
            "CREATE TABLE _tblSyncConfig (" & _
            "ConfigID AUTOINCREMENT CONSTRAINT PK_SyncConfig PRIMARY KEY," & _
            "LocalTable TEXT(100)," & _
            "SourceKey TEXT(50)," & _
            "SourceTable TEXT(100)," & _
            "IsActive YESNO," & _
            "SyncMode TEXT(15)," & _
            "TimestampField TEXT(100)," & _
            "FilterSQL MEMO," & _
            "SyncEveryN INTEGER," & _
            "SortOrder INTEGER," & _
            "LastSyncAt DATETIME," & _
            "LastSyncStatus TEXT(10))"
    End If

    ' _tblCmdQueue
    If Not TableExists(db, "_tblCmdQueue") Then
        db.Execute _
            "CREATE TABLE _tblCmdQueue (" & _
            "CmdID AUTOINCREMENT CONSTRAINT PK_CmdQueue PRIMARY KEY," & _
            "CmdType TEXT(20)," & _
            "TargetDB TEXT(50)," & _
            "Payload MEMO," & _
            "Params MEMO," & _
            "Priority INTEGER," & _
            "Status TEXT(15)," & _
            "RetryCount INTEGER," & _
            "MaxRetries INTEGER," & _
            "LastError MEMO," & _
            "NextRetryAt DATETIME," & _
            "CreatedAt DATETIME," & _
            "ProcessedAt DATETIME)"
        db.Execute _
            "CREATE INDEX idxStatusPriority ON _tblCmdQueue (Status, Priority)"
    End If

    ' _tblHeartbeat
    If Not TableExists(db, "_tblHeartbeat") Then
        db.Execute _
            "CREATE TABLE _tblHeartbeat (" & _
            "HeartbeatID LONG CONSTRAINT PK_Heartbeat PRIMARY KEY," & _
            "IsAlive YESNO," & _
            "LastBeat DATETIME," & _
            "ConsumerPID LONG," & _
            "ConsumerState TEXT(20)," & _
            "StartedAt DATETIME)"
        db.Execute _
            "INSERT INTO _tblHeartbeat (HeartbeatID,IsAlive,ConsumerState) VALUES (1,False,'OFFLINE')"
    End If

    ' _tblSyncLog
    If Not TableExists(db, "_tblSyncLog") Then
        db.Execute _
            "CREATE TABLE _tblSyncLog (" & _
            "LogID AUTOINCREMENT CONSTRAINT PK_SyncLog PRIMARY KEY," & _
            "LogTime DATETIME," & _
            "LocalTable TEXT(100)," & _
            "SyncMode TEXT(15)," & _
            "RecordsRead LONG," & _
            "DurationMs LONG," & _
            "Status TEXT(10)," & _
            "ErrMsg MEMO)"
    End If

    ' _tblCmdLog
    If Not TableExists(db, "_tblCmdLog") Then
        db.Execute _
            "CREATE TABLE _tblCmdLog (" & _
            "LogID AUTOINCREMENT CONSTRAINT PK_CmdLog PRIMARY KEY," & _
            "LogTime DATETIME," & _
            "CmdID LONG," & _
            "CmdType TEXT(20)," & _
            "TargetDB TEXT(50)," & _
            "Payload MEMO," & _
            "Params MEMO," & _
            "FinalStatus TEXT(10)," & _
            "ResultMsg MEMO," & _
            "DurationMs LONG," & _
            "RetryCount INTEGER)"
    End If
End Sub

' Lokale Tabellenkopien anlegen anhand Source-Struktur
Public Sub EnsureLocalTablesExist()
    Dim db As DAO.Database
    Set db = CurrentDb()

    If Not TableExists(db, "_tblSyncConfig") Or Not TableExists(db, "_tblSourceConfig") Then
        Exit Sub
    End If

    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset( _
        "SELECT sc.LocalTable, sc.SourceTable, src.FilePath " & _
        "FROM _tblSyncConfig sc " & _
        "INNER JOIN _tblSourceConfig src ON sc.SourceKey=src.SourceKey " & _
        "WHERE sc.IsActive=True ORDER BY sc.SortOrder", dbOpenForwardOnly, dbReadOnly)

    Do While Not rs.EOF
        Dim localTable  As String
        Dim sourceTable As String
        Dim filePath    As String
        localTable = Nz(rs!localTable, "")
        sourceTable = Nz(rs!sourceTable, "")
        filePath = Nz(rs!filePath, "")

        If localTable <> "" And sourceTable <> "" And filePath <> "" Then
            If Not TableExists(db, localTable) Then
                CreateLocalTableFromSource db, localTable, sourceTable, filePath
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub CreateLocalTableFromSource(ByVal db As DAO.Database, _
                                        ByVal localTable As String, _
                                        ByVal sourceTable As String, _
                                        ByVal filePath As String)
    Dim srcDB  As DAO.Database
    Dim srcTdf As DAO.TableDef
    On Error GoTo errHandler
    Set srcDB = DBEngine.OpenDatabase(filePath, False, True)   ' ReadOnly
    Set srcTdf = srcDB.TableDefs(sourceTable)

    Dim newTdf As DAO.TableDef
    Set newTdf = db.CreateTableDef(localTable)

    ' 1. Felder kopieren
    Dim srcFld As DAO.Field
    Dim newFld As DAO.Field
    For Each srcFld In srcTdf.Fields
        Set newFld = IIf(srcFld.Type = dbMemo, _
            newTdf.CreateField(srcFld.name, dbMemo), _
            newTdf.CreateField(srcFld.name, srcFld.Type, srcFld.size))
        
        ' dbAutoIncrField wird hier entfernt
        newFld.Attributes = srcFld.Attributes And (Not dbAutoIncrField)
        newTdf.Fields.Append newFld
    Next srcFld

    newTdf.Fields.Append newTdf.CreateField("_SyncedAt", dbDate)

    ' 2. Indizes und Primaerschluessel kopieren
    Dim srcIdx As DAO.Index
    Dim newIdx As DAO.Index
    Dim idxFld As DAO.Field
    
    For Each srcIdx In srcTdf.Indexes
        ' Neuen Index erstellen
        Set newIdx = newTdf.CreateIndex(srcIdx.name)
        newIdx.Primary = srcIdx.Primary
        newIdx.Unique = srcIdx.Unique
        newIdx.IgnoreNulls = srcIdx.IgnoreNulls
        
        ' Felder des Index zuweisen
        For Each idxFld In srcIdx.Fields
            newIdx.Fields.Append newIdx.CreateField(idxFld.name)
        Next idxFld
        
        ' Index der neuen Tabelle hinzufuegen
        newTdf.Indexes.Append newIdx
    Next srcIdx

    ' Tabelle in der lokalen DB speichern
    db.TableDefs.Append newTdf
    srcDB.Close
    Exit Sub
errHandler:
    Debug.Print "CreateLocalTableFromSource [" & localTable & "]: " & Err.Description
    On Error Resume Next
    srcDB.Close
End Sub
