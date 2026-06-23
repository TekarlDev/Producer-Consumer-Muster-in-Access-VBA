Attribute VB_Name = "modProducerUtils"
Option Compare Database
Option Explicit

' -- Windows API ----------------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Function OpenProcess Lib "kernel32" _
        (ByVal dwAccess As Long, ByVal fInherit As Long, ByVal dwProcId As Long) As Long
    Private Declare PtrSafe Function GetExitCodeProcess Lib "kernel32" _
        (ByVal hProcess As Long, lpExitCode As Long) As Long
    Private Declare PtrSafe Function CloseHandle Lib "kernel32" _
        (ByVal hObject As Long) As Long
    Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Function TerminateProcess Lib "kernel32" _
        (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
#Else
    Private Declare Function OpenProcess Lib "kernel32" _
        (ByVal dwAccess As Long, ByVal fInherit As Long, ByVal dwProcId As Long) As Long
    Private Declare Function GetExitCodeProcess Lib "kernel32" _
        (ByVal hProcess As Long, lpExitCode As Long) As Long
    Private Declare Function CloseHandle Lib "kernel32" _
        (ByVal hObject As Long) As Long
    Public Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Function TerminateProcess Lib "kernel32" _
        (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
#End If


Private Const PROCESS_QUERY_INFORMATION As Long = &H400
Private Const STILL_ACTIVE              As Long = 259
Private Const PROCESS_TERMINATE As Long = &H1

' ------------------------------------------------------------------------

Public Function IsProcessRunning(ByVal pid As Long) As Boolean
    Dim hProcess  As Long
    Dim exitCode  As Long

    If pid <= 0 Then Exit Function

    hProcess = OpenProcess(PROCESS_QUERY_INFORMATION, 0, pid)
    If hProcess = 0 Then Exit Function    ' Process not found -> False

    GetExitCodeProcess hProcess, exitCode
    CloseHandle hProcess

    IsProcessRunning = (exitCode = STILL_ACTIVE)
End Function

' Prueft, ob eine Tabelle in einer DAO.Database existiert
Public Function TableExists(ByVal db As DAO.Database, ByVal tableName As String) As Boolean
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = db.TableDefs(tableName)
    TableExists = (Err.Number = 0)
    On Error GoTo 0
End Function

' Escapt einfache Anfuehrungszeichen fuer SQL-Strings
Public Function EscSQL(ByVal s As String) As String
    EscSQL = Replace(s, "'", "''")
End Function

' Pfad zur laufenden MSACCESS.EXE ermitteln
Public Function AccessExePath() As String
    AccessExePath = SysCmd(acSysCmdAccessDir) & "msaccess.exe"
End Function

Public Sub KillProcess(ByVal pid As Long)
    Dim hProcess As Long
    hProcess = OpenProcess(PROCESS_TERMINATE, 0, pid)
    If hProcess <> 0 Then
        TerminateProcess hProcess, 1
        CloseHandle hProcess
    End If
End Sub

