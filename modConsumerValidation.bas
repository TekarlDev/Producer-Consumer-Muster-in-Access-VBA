Attribute VB_Name = "modConsumerValidation"
Option Compare Database
Option Explicit

' SQL-Validierung fuer EXEC_SQL-Commands
' Reihenfolge: 1. Praefix-Whitelist  2. DDL-Blacklist  3. Tabellen-Whitelist
Public Function ValidateSQL(ByVal sql As String, ByVal sourceKey As String) As Boolean
    Dim sqlUpper As String
    sqlUpper = UCase(Trim(sql))

    ' -- 1. Praefix-Whitelist
    If Not (sqlUpper Like "UPDATE *" Or _
            sqlUpper Like "INSERT *" Or _
            sqlUpper Like "DELETE *") Then
        Exit Function   ' False
    End If

    ' -- 2. DDL-Blacklist
    Dim ddlKeywords As Variant
    ddlKeywords = Array("DROP ", "CREATE ", "ALTER ", "TRUNCATE ", "EXEC ", "EXECUTE ")

    Dim kw As Variant
    For Each kw In ddlKeywords
        If InStr(sqlUpper, kw) > 0 Then Exit Function   ' False
    Next kw

    ' -- 3. Tabellen-Whitelist
    Dim allowedTables() As String
    allowedTables = GetAllowedTables(sourceKey)

    ' Sentinel-Wert "" im ersten Element signalisiert "keine Tabellen"
    If allowedTables(0) = "" Then
        Exit Function
    End If

    Dim found As Boolean
    Dim i     As Long
    For i = 0 To UBound(allowedTables)
        If InStr(sqlUpper, UCase(allowedTables(i))) > 0 Then
            found = True
            Exit For
        End If
    Next i

    ValidateSQL = found
End Function

' Alle erlaubten Tabellennamen eines SourceKey aus dem Config-Cache
Public Function GetAllowedTables(ByVal sourceKey As String) As String()
    Dim result() As String
    Dim count    As Long

    ReDim result(0)     ' Immer mindestens ein Element
    result(0) = ""      ' Sentinel: "leer" bis echte Eintraege gefunden werden

    Dim i As Long
    For i = 0 To gSyncConfigCount - 1
        If UCase(gSyncConfigs(i).sourceKey) = UCase(sourceKey) Then
            result(count) = gSyncConfigs(i).SourceTable
            count = count + 1
            ReDim Preserve result(count)  ' Platz fuer naechsten Eintrag
            result(count) = ""            ' Naechster Slot vorbelegt mit Sentinel
        End If
    Next i

    ' Letzten leeren Slot abschneiden - aber nur wenn wirklich was gefunden
    If count > 0 Then ReDim Preserve result(count - 1)
    ' Bei count = 0: result(0) = "" bleibt -> ValidateSQL erkennt "keine Tabellen"

    GetAllowedTables = result
End Function

