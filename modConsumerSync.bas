Attribute VB_Name = "modConsumerSync"
Option Compare Database
Option Explicit

' Alle faelligen Tabellen synchronisieren
Public Sub SyncTables(ByVal tickCounter As Long)
    Dim i As Long
    For i = 0 To gSyncConfigCount - 1
        Dim cfg As SyncConfigEntry
        cfg = gSyncConfigs(i)

        If Not cfg.IsActive Then GoTo NextCfg
        If (tickCounter Mod cfg.SyncEveryN) <> 0 Then GoTo NextCfg
        
        If cfg.syncMode = "FULL" Then
            SyncTableFull cfg
        Else
            If cfg.TimestampField <> "" Then
                SyncTableIncremental cfg
            End If
        End If

NextCfg:
    Next i
End Sub

' FULL-Sync: alles loeschen, alles neu laden (eine atomare Transaktion)
Public Sub SyncTableFull(ByRef cfg As SyncConfigEntry)
    Dim srcDB      As DAO.Database
    Dim rsSrc      As DAO.Recordset
    Dim rsDest     As DAO.Recordset
    Dim recCount   As Long
    Dim startTick  As Long
    Dim DurationMs As Long
    Dim errMsg     As String

    startTick = GetTickCount()
    Set srcDB = GetSourceDB(cfg.sourceKey)
    If srcDB Is Nothing Then
        LogSync cfg.localTable, "FULL", 0, 0, "ERROR", "Source nicht erreichbar: " & cfg.sourceKey
        UpdateLastSyncAt cfg, "ERROR"
        Exit Sub
    End If

    ' Source-Query aufbauen
    Dim sql As String
    sql = "SELECT * FROM [" & cfg.SourceTable & "]"
    If cfg.FilterSQL <> "" Then sql = sql & " WHERE " & cfg.FilterSQL
    
    ' "FULL-SYNC" melden
    WriteHeartbeatDirect "SYNCING FULL", True
    
    On Error GoTo errHandler
    DBEngine.Workspaces(0).BeginTrans

        ' Lokale Kopie leeren
        gdbProducer.Execute "DELETE FROM [" & cfg.localTable & "]", dbFailOnError

        ' Source einlesen (ForwardOnly fuer Effizienz)
        Set rsSrc = srcDB.OpenRecordset(sql, dbOpenForwardOnly, dbReadOnly)

        ' dbOpenTable ist fuer lokale Jet-Tabellen am schnellsten bei reinen Appends
        Set rsDest = gdbProducer.OpenRecordset(cfg.localTable, dbOpenTable)

        recCount = 0
        Do While Not rsSrc.EOF
            rsDest.AddNew
            CopyFields rsSrc, rsDest
            rsDest![_SyncedAt] = Now()
            rsDest.Update
            recCount = recCount + 1
            rsSrc.MoveNext
        Loop

        rsSrc.Close
        rsDest.Close

    DBEngine.Workspaces(0).CommitTrans

    DurationMs = GetTickCount() - startTick
    If recCount > 0 Then
        LogSync cfg.localTable, "FULL", recCount, DurationMs, "OK", ""
        UpdateLastSyncAt cfg, "OK"
    End If
    Exit Sub

errHandler:
    On Error Resume Next
    DBEngine.Workspaces(0).Rollback
    If Not rsSrc Is Nothing Then rsSrc.Close
    If Not rsDest Is Nothing Then rsDest.Close
    On Error GoTo 0
    errMsg = Err.Description
    DurationMs = GetTickCount() - startTick
    LogSync cfg.localTable, "FULL", recCount, DurationMs, "ERROR", errMsg
    UpdateLastSyncAt cfg, "ERROR"
End Sub

' INCREMENTAL-Sync: nur geaenderte Records seit LastSyncAt
Public Sub SyncTableIncremental(ByRef cfg As SyncConfigEntry)
    Dim srcDB      As DAO.Database
    Dim rsSrc      As DAO.Recordset
    Dim recCount   As Long
    Dim startTick  As Long
    Dim DurationMs As Long
    Dim errMsg     As String

    startTick = GetTickCount()
    Set srcDB = GetSourceDB(cfg.sourceKey)
    If srcDB Is Nothing Then
        LogSync cfg.localTable, "INCREMENTAL", 0, 0, "ERROR", "Source nicht erreichbar: " & cfg.sourceKey
        UpdateLastSyncAt cfg, "ERROR"
        Exit Sub
    End If

    ' Bei Null-LastSyncAt: Epoche als Default (effektiv alle Records)
    Dim lastSync As Date
    If IsNull(cfg.LastSyncAt) Or cfg.LastSyncAt = 0 Then
        lastSync = DateSerial(1900, 1, 1)
    Else
        lastSync = CDate(cfg.LastSyncAt)
    End If

    ' Primaerschluesselfeld ermitteln
    If cfg.pkField = "" Then
        LogSync cfg.localTable, "INCREMENTAL", 0, 0, "SKIP", "Kein Primaerschluessel definiert"
        UpdateLastSyncAt cfg, "SKIP"
        'Alternative: FULL-Sync als sicherer Fallback, statt "SKIP"
        'SyncTableFull cfg
        Exit Sub
    End If

    ' -- Geaenderte / neue Records upserten
    Dim sql As String
    sql = "SELECT * FROM [" & cfg.SourceTable & "] WHERE [" & cfg.TimestampField & "] > " & _
          SqlDate(lastSync)
    If cfg.FilterSQL <> "" Then sql = sql & " AND (" & cfg.FilterSQL & ")"

    On Error GoTo errHandler
    Set rsSrc = srcDB.OpenRecordset(sql, dbOpenForwardOnly, dbReadOnly)

    Dim batchCount As Long
    batchCount = 0
    recCount = 0
    
    ' "SYNCING" nur dann melden, wenn was zu tun ist.
    If Not rsSrc.EOF Then WriteHeartbeatDirect "SYNCING INCREMENTAL", True

    DBEngine.Workspaces(0).BeginTrans

    Do While Not rsSrc.EOF
        UpsertRecord cfg.localTable, cfg.pkField, rsSrc

        recCount = recCount + 1
        batchCount = batchCount + 1

        ' Batch-Transaktion alle 200 Records
        If batchCount >= 200 Then
            DBEngine.Workspaces(0).CommitTrans
            DBEngine.Workspaces(0).BeginTrans
            batchCount = 0
        End If
        rsSrc.MoveNext
    Loop

    DBEngine.Workspaces(0).CommitTrans
    rsSrc.Close
    
    DurationMs = GetTickCount() - startTick
    If recCount > 0 Then
        LogSync cfg.localTable, "INCREMENTAL", recCount, DurationMs, "OK", ""
        UpdateLastSyncAt cfg, "OK"
    End If
    
    ' -- Geloeschte Records entfernen
    HandleDeletedRecords cfg, lastSync

    Exit Sub

errHandler:
    On Error Resume Next
    DBEngine.Workspaces(0).Rollback
    If Not rsSrc Is Nothing Then rsSrc.Close
    On Error GoTo 0
    errMsg = Err.Description
    DurationMs = GetTickCount() - startTick
    LogSync cfg.localTable, "INCREMENTAL", recCount, DurationMs, "ERROR", errMsg
    UpdateLastSyncAt cfg, "ERROR"
End Sub

' Logisch geloeschte Records aus lokaler Kopie entfernen
Private Sub HandleDeletedRecords(ByRef cfg As SyncConfigEntry, ByVal lastSync As Date)
    Dim srcDB As DAO.Database
    Set srcDB = GetSourceDB(cfg.sourceKey)
    If srcDB Is Nothing Then Exit Sub

    Dim sql As String
    sql = "SELECT [" & cfg.pkField & "] FROM [" & cfg.SourceTable & "] " & _
          "WHERE IsDeleted=True AND DeletedAt > " & SqlDate(lastSync)
    If cfg.FilterSQL <> "" Then sql = sql & " AND (" & cfg.FilterSQL & ")"

    Dim rs As DAO.Recordset
    On Error GoTo errExit
    Set rs = srcDB.OpenRecordset(sql, dbOpenForwardOnly, dbReadOnly)
    
    ' "SYNCING" nur dann melden, wenn was zu tun ist.
    If Not rs.EOF Then WriteHeartbeatDirect "SYNCING DELETED", True
    
    Dim batchCount As Long
    batchCount = 0
    DBEngine.Workspaces(0).BeginTrans

    Do While Not rs.EOF
        Dim pkVal As Variant
        pkVal = rs.Fields(cfg.pkField).Value
        gdbProducer.Execute _
            "DELETE FROM [" & cfg.localTable & "] WHERE [" & cfg.pkField & "]=" & _
            FieldValueSQL(rs.Fields(cfg.pkField)), dbFailOnError

        batchCount = batchCount + 1
        If batchCount >= 200 Then
            DBEngine.Workspaces(0).CommitTrans
            DBEngine.Workspaces(0).BeginTrans
            batchCount = 0
        End If
        rs.MoveNext
    Loop

    DBEngine.Workspaces(0).CommitTrans
    rs.Close
    Exit Sub
errExit:
    On Error Resume Next
    DBEngine.Workspaces(0).Rollback
    If Not rs Is Nothing Then rs.Close
End Sub

' UPSERT: UPDATE wenn PK vorhanden, sonst INSERT
Public Sub UpsertRecord(ByVal localTable As String, ByVal pkField As String, ByVal rsSrc As DAO.Recordset)
    Dim pkVal As String
    pkVal = FieldValueSQL(rsSrc.Fields(pkField))

    ' Schneller Existenz-Check - nur PK-Feld lesen
    Dim rsChk As DAO.Recordset
    Set rsChk = gdbProducer.OpenRecordset( _
        "SELECT [" & pkField & "] FROM [" & localTable & "] WHERE [" & pkField & "]=" & pkVal, _
        dbOpenForwardOnly, dbReadOnly)
    Dim exists As Boolean
    exists = Not rsChk.EOF
    rsChk.Close

    Dim fld       As DAO.Field
    Dim parts()   As String
    Dim count     As Long

    If exists Then
        ' UPDATE: nur non-PK Felder
        ReDim parts(rsSrc.Fields.count)
        count = 0
        For Each fld In rsSrc.Fields
            If UCase(fld.Name) <> UCase(pkField) Then
                parts(count) = "[" & fld.Name & "]=" & FieldValueSQL(fld)
                count = count + 1
            End If
        Next fld
        parts(count) = "[_SyncedAt]=Now()"
        ReDim Preserve parts(count)
        gdbProducer.Execute _
            "UPDATE [" & localTable & "] SET " & Join(parts, ",") & _
            " WHERE [" & pkField & "]=" & pkVal, dbFailOnError
    Else
        ' INSERT: alle Felder
        Dim cols()  As String
        Dim vals()  As String
        ReDim cols(rsSrc.Fields.count)
        ReDim vals(rsSrc.Fields.count)
        count = 0
        For Each fld In rsSrc.Fields
            cols(count) = "[" & fld.Name & "]"
            vals(count) = FieldValueSQL(fld)
            count = count + 1
        Next fld
        cols(count) = "[_SyncedAt]"
        vals(count) = "Now()"
        ReDim Preserve cols(count)
        ReDim Preserve vals(count)
        gdbProducer.Execute _
            "INSERT INTO [" & localTable & "] (" & Join(cols, ",") & _
            ") VALUES (" & Join(vals, ",") & ")", dbFailOnError
    End If
End Sub

' FullLoadTable - fuer FULL_LOAD-Command (identisch mit SyncTableFull,
' sucht Config anhand LocalTable-Name)

Public Function FullLoadTable(ByVal localTable As String) As Boolean
    Dim i As Long
    For i = 0 To gSyncConfigCount - 1
        If gSyncConfigs(i).localTable = localTable Then
            SyncTableFull gSyncConfigs(i)
            FullLoadTable = True
            Exit Function
        End If
    Next i
    ' Nicht in Config -> als Sync-Fehler loggen
    LogSync localTable, "FULL", 0, 0, "ERROR", "Tabelle nicht in _tblSyncConfig gefunden"
    FullLoadTable = False
End Function

' Hilfsfunktionen
Public Function GetPrimaryKeyField(ByVal db As DAO.Database, ByVal tableName As String) As String
    Dim tdf As DAO.TableDef
    Dim idx As DAO.Index
    On Error GoTo errExit
    Set tdf = db.TableDefs(tableName)
    For Each idx In tdf.Indexes
        If idx.Primary Then
            GetPrimaryKeyField = idx.Fields(0).Name
            Exit Function
        End If
    Next idx
errExit:
End Function

' Feldwert als SQL-Literal formatieren
Public Function FieldValueSQL(ByVal fld As DAO.Field) As String
    If IsNull(fld.Value) Then
        FieldValueSQL = "NULL"
        Exit Function
    End If
    Select Case fld.Type
        Case dbText, dbMemo
            FieldValueSQL = "'" & EscSQL(CStr(fld.Value)) & "'"
        Case dbDate
            FieldValueSQL = "#" & Format(fld.Value, "yyyy-mm-dd hh:nn:ss") & "#"
        Case dbBoolean
            FieldValueSQL = IIf(fld.Value, "True", "False")
        Case dbDouble, dbSingle, dbCurrency
            FieldValueSQL = Trim(Str(fld.Value))
        Case Else
            FieldValueSQL = CStr(fld.Value)
    End Select
End Function

' Datum als Jet-SQL-Literal formatieren
Private Function SqlDate(ByVal d As Date) As String
    SqlDate = "#" & Format(d, "yyyy-mm-dd hh:nn:ss") & "#"
End Function

' Alle Felder aus Source-RS in Ziel-RS kopieren (fuer FULL-Sync AddNew)
Private Sub CopyFields(ByVal rsSrc As DAO.Recordset, ByVal rsDest As DAO.Recordset)
    Dim fld As DAO.Field
    For Each fld In rsSrc.Fields
        On Error Resume Next      ' Feld evtl. nicht in Dest (sollte nicht passieren)
        rsDest.Fields(fld.Name).Value = fld.Value
        On Error GoTo 0
    Next fld
End Sub

