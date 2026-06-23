Attribute VB_Name = "modConsumerGlobal"
Option Compare Database
Option Explicit

Public PRODUCER_PATH            As String

' -- Globale DAO-Verbindungen ---------
Public gdbProducer  As DAO.Database    ' Producer.accdb - Kopien + IPC
Public gdbSources   As New Collection  ' Key=SourceKey, Value=DAO.Database

' -- Laufzeitstatus -------------------
Public gRunning     As Boolean
Public gTickCounter As Long

' -- Konfigurationscache (beim Start und bei RELOAD_CFG befuellt)
Public Type SyncConfigEntry
    configID        As Long
    localTable      As String
    sourceKey       As String
    SourceTable     As String
    IsActive        As Boolean
    syncMode        As String        ' FULL | INCREMENTAL
    TimestampField  As String
    FilterSQL       As String
    SyncEveryN      As Integer
    SortOrder       As Integer
    LastSyncAt      As Variant       ' Nullable Date
    LastSyncStatus  As String
    pkField         As String
End Type

Public gSyncConfigs()   As SyncConfigEntry
Public gSyncConfigCount As Long

' -- Konstanten --------------------------
Public Const TIMER_INTERVAL_MS  As Long = 500
Public Const HEARTBEAT_EVERY_N  As Long = 5
Public Const MAX_RETRY_BASE_SEC As Long = 5
Public Const SYNCLOG_MAX_ROWS   As Long = 50000
Public Const SYNCLOG_TRIM_TO    As Long = 40000
Public Const CMDLOG_MAX_ROWS    As Long = 10000
Public Const CMDLOG_TRIM_TO     As Long = 8000


Public Type CmdQueueEntry
    CmdID      As Long
    CmdType    As String
    TargetDB   As String
    Payload    As String
    Params     As String
    priority   As Integer
    MaxRetries As Integer
    RetryCount As Integer
End Type
