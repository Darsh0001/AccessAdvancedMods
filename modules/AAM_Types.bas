Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_Types.bas  |  AccessAdvancedMods  |  Shared Type Definitions
'  Version : 1.1
'
'  Changes from v1.0
'  -----------------
'  - AAM_DepCheckResult added: represents one environment check result from
'    the Dependency Doctor (Mod #4).
'  - AAM_DepReport added: aggregate summary from a full Dependency Doctor run.
'
'  Purpose
'  -------
'  Central declaration module for all Public Type structures used across
'  the AAM framework. VBA requires that any Type used as a procedure
'  parameter be declared Public in a standard module to be visible
'  across the call stack at compile time.
'
'  Rules
'  -----
'  - No functions, no subs, no logic of any kind in this module.
'  - Only Public Type declarations and Public Const values that are
'    genuinely shared across multiple mods.
'  - Every new mod that needs a shared structure adds it here.
'  - This module must be imported BEFORE any other AAM module.
' =============================================================================


' ---------------------------------------------------------------------------
'  AAM_ConfigRow
'  Mirrors one row of AAM_tbl_FrameworkConfig.
'  Used by AAM_Bootstrap to hold the in-memory config cache.
' ---------------------------------------------------------------------------
Public Type AAM_ConfigRow
    modName      As String
    configKey    As String
    configValue  As String      ' already decrypted if IsEncrypted was True
    isEncrypted  As Boolean
    LastModified As Date
End Type


' ---------------------------------------------------------------------------
'  AAM_ModRecord
'  Represents one mod's registry entry during Bootstrap's startup sequence.
'  Used by AAM_Bootstrap to sort, resolve dependencies, and call Initialize_.
' ---------------------------------------------------------------------------
Public Type AAM_ModRecord
    ModID      As String
    Version    As String
    IsEnabled  As Boolean
    TierReq    As Integer
    DependsOn  As String        ' comma-separated list of ModIDs
    InitOrder  As Integer
    CanRun     As Boolean       ' resolved after tier + dependency check
End Type


' ---------------------------------------------------------------------------
'  AAM_ErrorRecord
'  Structured error payload written to AAM_tbl_ErrorLog.
'  Used by AAM_ErrorLogger (Mod #3) and referenced by all other mods.
' ---------------------------------------------------------------------------
Public Type AAM_ErrorRecord
    LogTimestamp  As Date
    modName       As String
    FunctionName  As String
    ErrNumber     As Long
    ErrDescription As String
    StackTrace    As String
    Username      As String
    Severity      As String     ' INFO / WARNING / ERROR / CRITICAL
End Type


' ---------------------------------------------------------------------------
'  AAM_ConfigWriteResult
'  Return value from config write operations — lets callers check outcome
'  without relying solely on error handling.
' ---------------------------------------------------------------------------
Public Type AAM_ConfigWriteResult
    Success      As Boolean
    WasInsert    As Boolean     ' True=new row, False=updated existing
    ErrNumber    As Long
    ErrDescription As String
End Type


' ---------------------------------------------------------------------------
'  AAM_DepCheckResult
'  Represents one environment check performed by the Dependency Doctor (Mod #4).
'  One instance per check (Access version, DAO, MSXML, net path, etc.).
'  Used by AAM_DepDoctor to hold the in-memory result cache and surface
'  results to callers via AAM_DepDoctor_GetResults().
' ---------------------------------------------------------------------------
Public Type AAM_DepCheckResult
    CheckID    As String        ' e.g. "CHK_DAO", "CHK_NET_PATH_1"
    Status     As String        ' "PASS" / "WARN" / "FAIL"
    Detail     As String        ' human-readable description
    IsFatal    As Boolean       ' True if this failure blocks startup
    CheckedAt  As Date          ' timestamp of the check
End Type


' ---------------------------------------------------------------------------
'  AAM_DepReport
'  Aggregate summary returned by AAM_DepDoctor after a full check run.
'  Holds scalar counts for programmatic inspection by callers
'  (e.g. startup form, Mod Manager UI).
' ---------------------------------------------------------------------------
Public Type AAM_DepReport
    RunAt      As Date          ' when RunChecks was last called
    PassCount  As Integer
    WarnCount  As Integer
    FailCount  As Integer
    HasFatal   As Boolean       ' True if any FAIL with IsFatal=True exists
    summary    As String        ' e.g. "PASS|W:1|F:0"
End Type


' ---------------------------------------------------------------------------
'  AAM_AuditRecord
'  Represents one row of AAM_tbl_AuditLog.
'  Used by AAM_AuditTrail (Mod #9) for GetRecent() return values.
' ---------------------------------------------------------------------------
Public Type AAM_AuditRecord
    AuditID      As Long
    LogTimestamp As String
    Username     As String
    UserRole     As String
    EventType    As String
    TableName    As String
    RecordID     As String
    Notes        As String
    ChainHash    As String
End Type