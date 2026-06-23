Attribute VB_Name = "modConsumerDAO"
Option Compare Database
Option Explicit

' Alle Verbindungen oeffnen + Konfiguration einlesen
Public Sub InitConnections()
    On Error GoTo errHandler

    ' Producer.accdb oeffnen
    If Not gdbProducer Is Nothing Then
        On Error Resume Next
        gdbProducer.Close
        On Error GoTo errHandler
    End If
    Set gdbProducer = DBEngine.OpenDatabase(PRODUCER_PATH, False, False)

    ' Source-Verbindungen aufbauen + Sync-Config laden
    ReloadConfig
    Exit Sub

errHandler:
    Err.Raise Err.Number, "InitConnections", Err.Description
End Sub

' Konfiguration neu einlesen (nach RELOAD_CFG oder bei Init)
Public Sub ReloadConfig()
    On Error GoTo errHandler

    ' Bestehende Source-Verbindungen schlieﬂen
    Dim key As Variant
    For Each key In gdbSources
        On Error Resume Next: gdbSources(key).Close: On Error GoTo errHandler
    Next key
    Set gdbSources = New Collection

    ' _tblSourceConfig lesen und verbinden
    Dim rs As DAO.Recordset
    Set rs = gdbProducer.OpenRecordset( _
        "SELECT SourceKey, FilePath FROM _tblSourceConfig", dbOpenForwardOnly, dbReadOnly)

    Do While Not rs.EOF
        Dim srcKey  As String
        Dim srcPath As String
        srcKey = Nz(rs!sourceKey, "")
        srcPath = Nz(rs!filePath, "")

        If srcKey <> "" And srcPath <> "" Then
            On Error Resume Next
            Dim srcDB As DAO.Database
            Set srcDB = DBEngine.OpenDatabase(srcPath, False, False)
            If Err.Number = 0 Then
                gdbSources.Add srcDB, srcKey
                gdbProducer.Execute _
                    "UPDATE _tblSourceConfig SET IsConnected=True, LastConnectAt=Now(), LastError=''" & _
                    " WHERE SourceKey='" & EscSQL(srcKey) & "'", dbFailOnError
            Else
                gdbProducer.Execute _
                    "UPDATE _tblSourceConfig SET IsConnected=False, LastError='" & _
                    EscSQL(Err.Description) & "' WHERE SourceKey='" & EscSQL(srcKey) & "'", dbFailOnError
            End If
            On Error GoTo errHandler
        End If
        rs.MoveNext
    Loop
    rs.Close

    ' Sync-Config in Array laden (nach SortOrder)
    LoadSyncConfig
    Exit Sub

errHandler:
    Debug.Print "ReloadConfig: " & Err.Description
End Sub

Private Sub LoadSyncConfig()
    Dim rs As DAO.Recordset
    Set rs = gdbProducer.OpenRecordset( _
        "SELECT * FROM _tblSyncConfig WHERE IsActive=True ORDER BY SortOrder", dbOpenForwardOnly, dbReadOnly)

    gSyncConfigCount = 0
    ReDim gSyncConfigs(0)

    Do While Not rs.EOF
        ReDim Preserve gSyncConfigs(gSyncConfigCount)
        With gSyncConfigs(gSyncConfigCount)
            .configID = CLng(rs!configID)
            .localTable = Nz(rs!localTable, "")
            .sourceKey = Nz(rs!sourceKey, "")
            .SourceTable = Nz(rs!SourceTable, "")
            .IsActive = (rs!IsActive = True)
            .syncMode = Nz(rs!syncMode, "FULL")
            .TimestampField = Nz(rs!TimestampField, "")
            .FilterSQL = Nz(rs!FilterSQL, "")
            .SyncEveryN = CInt(Nz(rs!SyncEveryN, 1))
            .SortOrder = CInt(Nz(rs!SortOrder, 10))
            .LastSyncAt = rs!LastSyncAt
            .LastSyncStatus = Nz(rs!LastSyncStatus, "")
            If TableExists(gdbProducer, .localTable) Then
                .pkField = GetPrimaryKeyField(gdbProducer, .localTable)
            Else
                .pkField = ""
            End If
        End With
        gSyncConfigCount = gSyncConfigCount + 1
        rs.MoveNext
    Loop
    rs.Close
End Sub

' Source-Datenbank abrufen - bei Fehler Reconnect-Versuch
Public Function GetSourceDB(ByVal srcKey As String) As DAO.Database
    Dim db As DAO.Database
    On Error GoTo tryReconnect
    Set db = gdbSources(srcKey)
    Set GetSourceDB = db
    Exit Function

tryReconnect:
    On Error GoTo errHandler
    ' Verbindungspfad nachschlagen
    Dim rs As DAO.Recordset
    Set rs = gdbProducer.OpenRecordset( _
        "SELECT FilePath FROM _tblSourceConfig WHERE SourceKey='" & EscSQL(srcKey) & "'", _
        dbOpenForwardOnly, dbReadOnly)
    If rs.EOF Then rs.Close: Set GetSourceDB = Nothing: Exit Function
    Dim filePath As String
    filePath = Nz(rs!filePath, "")
    rs.Close
    If filePath = "" Then Set GetSourceDB = Nothing: Exit Function

    Set db = DBEngine.OpenDatabase(filePath, False, False)
    ' Alte Referenz entfernen falls vorhanden
    On Error Resume Next
    gdbSources.Remove srcKey
    On Error GoTo errHandler
    gdbSources.Add db, srcKey
    Set GetSourceDB = db
    Exit Function

errHandler:
    gdbProducer.Execute _
        "UPDATE _tblSourceConfig SET IsConnected=False, LastError='" & _
        EscSQL(Err.Description) & "' WHERE SourceKey='" & EscSQL(srcKey) & "'", dbFailOnError
    Set GetSourceDB = Nothing
End Function

' Alle Verbindungen geordnet schlieﬂen
Public Sub CloseConnections()
    Dim key As Variant
    For Each key In gdbSources
        On Error Resume Next
        gdbSources(key).Close
    Next key
    Set gdbSources = New Collection

    On Error Resume Next
    If Not gdbProducer Is Nothing Then gdbProducer.Close
    Set gdbProducer = Nothing
    On Error GoTo 0
End Sub

' Hilfsfunktion: LastSyncAt eines bestimmten Eintrags aktualisieren
Public Sub UpdateLastSyncAt(ByRef cfg As SyncConfigEntry, ByVal status As String, Optional ByVal forceNow As Boolean = False)
    Dim i As Long
    On Error GoTo errHandler
    If cfg.TimestampField <> "" Or Not forceNow Then
        Dim rs As DAO.Recordset
        'Neustes Timestamp der Tabelle laden
        Set rs = gdbProducer.OpenRecordset( _
            "SELECT MAX(" & cfg.TimestampField & ") AS LastTimestamp FROM " & cfg.localTable & _
            " WHERE " & cfg.TimestampField & " IS NOT NULL;", dbOpenForwardOnly, dbReadOnly)
        
        Dim lastTimestamp As Date
        If rs.EOF Then
            ' Auch wenn Tabelle leer oder gar keine Timestamps vorhanden, Synchronisationsversuch anmerken
            lastTimestamp = Now
        Else
            lastTimestamp = rs!lastTimestamp
        End If
         
        rs.Close: Set rs = Nothing
        
        Dim lastTimestampFormatiert As String
        lastTimestampFormatiert = Format(lastTimestamp, "yyyy-mm-dd hh:nn:ss")
        
        gdbProducer.Execute _
            "UPDATE _tblSyncConfig SET LastSyncAt= '" & lastTimestampFormatiert & "' , LastSyncStatus='" & _
            EscSQL(status) & "' " & "WHERE ConfigID=" & cfg.configID, dbFailOnError

        ' Cache aktualisieren
        i = 0
        For i = 0 To gSyncConfigCount - 1
            If gSyncConfigs(i).configID = cfg.configID Then
                gSyncConfigs(i).LastSyncAt = lastTimestampFormatiert
                gSyncConfigs(i).LastSyncStatus = status
                Exit For
            End If
        Next i
    
    Else
        ' Kein Timestampfield vorhanden -> FULL-SYNC wurde vorgenommen
        gdbProducer.Execute _
            "UPDATE _tblSyncConfig SET LastSyncAt=Now(), LastSyncStatus='" & EscSQL(status) & "' " & _
            "WHERE ConfigID=" & cfg.configID, dbFailOnError

        ' Cache aktualisieren
        i = 0
        For i = 0 To gSyncConfigCount - 1
            If gSyncConfigs(i).configID = cfg.configID Then
                gSyncConfigs(i).LastSyncAt = Now()
                gSyncConfigs(i).LastSyncStatus = status
                Exit For
            End If
        Next i
    End If
    
    Exit Sub
    
errHandler:
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
End Sub

