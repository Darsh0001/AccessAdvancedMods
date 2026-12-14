Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_DepDoctor.bas  |  AccessAdvancedMods  |  Mod #4 - Dependency Doctor
'  Tier    : 1 - Core
'  Version : 1.0  (production-verified)
'
'  Startup Position : Step 4 (after Error Logger, before Auto-Backup)
'  Depends On       : AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger
'  Registry ModID   : DEP_DOCTOR
'  Called By        : AAM_Bootstrap_Run (via Application.Run)
'
'  Purpose
'  -------
'  Environment validation layer. Runs once per session immediately after the
'  Error Logger comes online. Checks every dependency the host application
'  needs before committing to the full startup sequence. Results are stored
'  in the config table AND held in a module-level structured report so any
'  mod can query the environment state without hitting the table again.
'
'  What It Checks
'  --------------
'  1. ACCESS VERSION       - ACE engine version reported by Application.Version.
'  2. DAO AVAILABILITY     - DAO.DBEngine object can be created (late-bound).
'  3. MSXML AVAILABILITY   - MSXML2.DOMDocument can be created (required by Vault).
'  4. SCRIPTING RUNTIME    - Scripting.FileSystemObject available.
'  5. DISK SPACE           - Free space on the drive hosting the current database
'                            checked against the configured LOW_DISK_MB floor.
'  6. REQUIRED MODS        - Every ModID listed in DEP_DOCTOR / REQUIRED_MODS is
'                            verified to have IS_ENABLED=True in the Bootstrap registry.
'  7. BACKEND FILE LOCK    - If a backend MDB/ACCDB path is registered under
'                            DEP_DOCTOR / BACKEND_PATH, the doctor attempts to
'                            open it read-only to detect an exclusive lock.
'  8. NETWORK PATHS        - Every path registered under DEP_DOCTOR / NET_PATH_n
'                            is tested for reachability via Dir().
'
'  Severity Model
'  --------------
'  FATAL (blocks startup) : DAO unavailable, MSXML unavailable,
'                            required mod missing or disabled.
'  WARNING (non-fatal)    : Access version below 14, low disk space,
'                            FSO unavailable, backend locked, network path
'                            unreachable. Transient conditions that may recover.
'
'  Config Keys provisioned in AAM_tbl_FrameworkConfig
'  ---------------------------------------------------
'  ModName = "DEP_DOCTOR"
'  ConfigKey = "VERSION"           ConfigValue = "1.0"        IsEncrypted = False
'  ConfigKey = "IS_ENABLED"        ConfigValue = "True"       IsEncrypted = False
'  ConfigKey = "LOW_DISK_MB"       ConfigValue = "100"        IsEncrypted = False
'  ConfigKey = "REQUIRED_MODS"     ConfigValue = "VAULT,ERROR_LOGGER"
'                                                             IsEncrypted = False
'  ConfigKey = "BACKEND_PATH"      ConfigValue = ""           IsEncrypted = False
'  ConfigKey = "NET_PATH_COUNT"    ConfigValue = "0"          IsEncrypted = False
'  ConfigKey = "LAST_INIT"         ConfigValue = <timestamp>  IsEncrypted = False
'  ConfigKey = "LAST_RESULT"       ConfigValue = "PASS|W:0|F:0" IsEncrypted = False
'  ConfigKey = "RESULT_<CheckID>"  ConfigValue = "PASS|<detail>" per check
'
'  Optional — register network paths at runtime or via admin UI:
'      AAM_DepDoctor_RegisterNetPath "\\fileserver\share"
'
'  Public API quick-reference
'  --------------------------
'  AAM_DepDoctor_RunChecks()             -> Boolean  (True = no fatals)
'  AAM_DepDoctor_HasFatal()              -> Boolean
'  AAM_DepDoctor_GetReport()             -> String   (formatted summary)
'  AAM_DepDoctor_GetResults(aOut())      -> Integer  (count; fills aOut array)
'  AAM_DepDoctor_CheckNetPath(sPath)     -> Boolean  (True = reachable)
'  AAM_DepDoctor_CheckBackendLock(sPath) -> Boolean  (True = NOT locked)
'  AAM_DepDoctor_RegisterNetPath(sPath)  -> registers path in config
'  AAM_DepDoctor_SetBackendPath(sPath)   -> sets BACKEND_PATH in config
'  AAM_DepDoctor_DebugDump               -> prints report to Immediate Window
'  AAM_DepDoctor_IsEnabled()             -> Boolean
'  AAM_DepDoctor_GetVersion()            -> String
'  AAM_DepDoctor_IsInitialised()         -> Boolean
'  AAM_Initialize_DEP_DOCTOR             (called by Bootstrap only)
'
'  Deployment Checklist
'  --------------------
'  1. Import AFTER AAM_Types.bas, AAM_Vault.bas, AAM_Bootstrap.bas,
'     AAM_ErrorLogger.bas.
'  2. Do NOT call AAM_Initialize_DEP_DOCTOR directly — Bootstrap owns this.
'  3. To register a network path: AAM_DepDoctor_RegisterNetPath "\\server\share"
'  4. To register a backend DB: AAM_DepDoctor_SetBackendPath "\\server\app.accdb"
'  5. After any edit: Debug > Compile, then save and reopen the database.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const DD_MOD_NAME     As String = "DEP_DOCTOR"
Private Const DD_VERSION      As String = "1.0"

' Check ID strings — used as ConfigKey suffixes for RESULT_ persistence
Private Const CHK_ACCESS_VER  As String = "CHK_ACCESS_VERSION"
Private Const CHK_DAO         As String = "CHK_DAO"
Private Const CHK_MSXML       As String = "CHK_MSXML"
Private Const CHK_FSO         As String = "CHK_FSO"
Private Const CHK_DISK        As String = "CHK_DISK_SPACE"
Private Const CHK_REQ_MODS    As String = "CHK_REQUIRED_MODS"
Private Const CHK_BACKEND     As String = "CHK_BACKEND_LOCK"
Private Const CHK_NET_PREFIX  As String = "CHK_NET_PATH_"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised  As Boolean
Private m_IsEnabled    As Boolean
Private m_HasFatal     As Boolean

Private m_Results()    As AAM_DepCheckResult   ' type declared in AAM_Types.bas
Private m_ResultCount  As Integer

Private m_PassCount    As Integer
Private m_WarnCount    As Integer
Private m_FailCount    As Integer


' =============================================================================
'  SECTION 1 - INITIALISATION
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Initialize_DEP_DOCTOR
'  Called by Bootstrap Orchestrator as Step 4.
'  Safe to call manually from the Immediate Window during development.
' ---------------------------------------------------------------------------
Public Sub AAM_Initialize_DEP_DOCTOR()
    On Error GoTo ErrHandler

    ' Seed config keys (idempotent — skips keys already present)
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "VERSION", DD_VERSION, False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "LOW_DISK_MB", "100", False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "REQUIRED_MODS", "VAULT,ERROR_LOGGER", False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "BACKEND_PATH", "", False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "NET_PATH_COUNT", "0", False
    AAM_Bootstrap_UpsertConfig DD_MOD_NAME, "LAST_RESULT", "PENDING", False

    m_IsEnabled = (UCase(Trim( _
        AAM_Bootstrap_GetConfig(DD_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")

    If Not m_IsEnabled Then
        AAM_ErrLog_Info DD_MOD_NAME, "AAM_Initialize_DEP_DOCTOR", _
            "Dependency Doctor is disabled — skipping all checks."
        m_Initialised = True
        Exit Sub
    End If

    Dim bClean As Boolean
    bClean = AAM_DepDoctor_RunChecks()

    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "LAST_INIT", _
        Format(Now(), "yyyy-mm-dd hh:nn:ss"), False

    Dim sSummary As String
    If bClean Then
        sSummary = "PASS"
    Else
        sSummary = "FAIL"
    End If
    sSummary = sSummary & "|W:" & m_WarnCount & "|F:" & m_FailCount
    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "LAST_RESULT", sSummary, False

    m_Initialised = True
    Debug.Print "[AAM_DepDoctor] Initialised at " & Now() & " - " & sSummary

    AAM_ErrLog_Info DD_MOD_NAME, "AAM_Initialize_DEP_DOCTOR", _
        "Dependency Doctor v" & DD_VERSION & " complete. " & sSummary

    Exit Sub

ErrHandler:
    m_Initialised = False
    AAM_ErrLog_Write DD_MOD_NAME, "AAM_Initialize_DEP_DOCTOR", _
        Err.Number, Err.Description, "CRITICAL"
    Debug.Print "[AAM_DepDoctor] CRITICAL: Init failed. " & Err.Number & ": " & Err.Description
End Sub


' =============================================================================
'  SECTION 2 - CORE CHECK SUITE
' =============================================================================

Public Function AAM_DepDoctor_RunChecks() As Boolean
    On Error GoTo ErrHandler

    m_HasFatal = False
    m_PassCount = 0
    m_WarnCount = 0
    m_FailCount = 0
    m_ResultCount = 0
    ReDim m_Results(0)

    AAM_DD_CheckAccessVersion
    AAM_DD_CheckDAO
    AAM_DD_CheckMSXML
    AAM_DD_CheckFSO
    AAM_DD_CheckDiskSpace
    AAM_DD_CheckRequiredMods
    AAM_DD_CheckBackendFile
    AAM_DD_CheckNetworkPaths

    AAM_DepDoctor_RunChecks = Not m_HasFatal
    Exit Function

ErrHandler:
    AAM_ErrLog_Write DD_MOD_NAME, "AAM_DepDoctor_RunChecks", _
        Err.Number, Err.Description, "ERROR"
    AAM_DepDoctor_RunChecks = False
End Function


' =============================================================================
'  SECTION 3 - INDIVIDUAL CHECKS  (Private)
' =============================================================================

Private Sub AAM_DD_CheckAccessVersion()
    On Error GoTo ErrHandler

    Dim sVer   As String
    Dim iMajor As Integer

    sVer = Application.Version
    On Error Resume Next
    iMajor = CInt(Split(sVer, ".")(0))
    On Error GoTo ErrHandler

    If iMajor >= 14 Then
        AAM_DD_RecordResult CHK_ACCESS_VER, "PASS", _
            "Access v" & sVer & " (major=" & iMajor & ") - OK", False
    Else
        AAM_DD_RecordResult CHK_ACCESS_VER, "WARN", _
            "Access v" & sVer & " - framework tested on Access 2010+ (v14+).", False
        m_WarnCount = m_WarnCount + 1
    End If
    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_ACCESS_VER, "WARN", _
        "Could not read Application.Version: " & Err.Description, False
    m_WarnCount = m_WarnCount + 1
End Sub


' ---------------------------------------------------------------------------
'  CHECK 2 — DAO  (FATAL if unavailable)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckDAO()
    On Error GoTo ErrHandler

    Dim oDAO As Object
    Set oDAO = CreateObject("DAO.DBEngine.120")
    Set oDAO = Nothing

    AAM_DD_RecordResult CHK_DAO, "PASS", "DAO.DBEngine.120 available.", False
    Exit Sub

ErrHandler:
    On Error Resume Next
    Dim oDAO2 As Object
    Set oDAO2 = CreateObject("DAO.DBEngine.36")
    If Err.Number = 0 Then
        Set oDAO2 = Nothing
        AAM_DD_RecordResult CHK_DAO, "WARN", _
            "DAO.DBEngine.36 found (older version). Framework prefers 120.", False
        m_WarnCount = m_WarnCount + 1
    Else
        AAM_DD_RecordResult CHK_DAO, "FAIL", _
            "DAO.DBEngine not available. Framework cannot run without DAO.", True
        m_FailCount = m_FailCount + 1
        m_HasFatal = True
        AAM_ErrLog_Critical DD_MOD_NAME, "AAM_DD_CheckDAO", 0, _
            "DAO unavailable - framework cannot initialise.", CHK_DAO
    End If
    On Error GoTo 0
End Sub


' ---------------------------------------------------------------------------
'  CHECK 3 — MSXML  (FATAL if unavailable — Vault Base64 requires it)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckMSXML()
    On Error GoTo ErrHandler

    Dim oXML As Object
    Set oXML = CreateObject("MSXML2.DOMDocument")
    Set oXML = Nothing

    AAM_DD_RecordResult CHK_MSXML, "PASS", "MSXML2.DOMDocument available.", False
    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_MSXML, "FAIL", _
        "MSXML2.DOMDocument not available. Vault encryption will fail.", True
    m_FailCount = m_FailCount + 1
    m_HasFatal = True
    AAM_ErrLog_Critical DD_MOD_NAME, "AAM_DD_CheckMSXML", Err.Number, _
        "MSXML2.DOMDocument unavailable - Vault cannot encrypt/decrypt.", CHK_MSXML
End Sub


' ---------------------------------------------------------------------------
'  CHECK 4 — FSO  (WARNING if unavailable)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckFSO()
    On Error GoTo ErrHandler

    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    Set oFSO = Nothing

    AAM_DD_RecordResult CHK_FSO, "PASS", "Scripting.FileSystemObject available.", False
    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_FSO, "WARN", _
        "Scripting.FileSystemObject not available. File operations will be skipped.", False
    m_WarnCount = m_WarnCount + 1
    AAM_ErrLog_Warning DD_MOD_NAME, "AAM_DD_CheckFSO", _
        "Scripting.FileSystemObject unavailable."
End Sub


' ---------------------------------------------------------------------------
'  CHECK 5 — Disk Space  (WARNING if below threshold)
'
'  FIX v1.0: Uses Application.CurrentProject.Path instead of CurrentDb().Name.
'  CurrentDb() inside the Bootstrap call chain on OneDrive/long paths caused
'  FSO's AvailableSpace to overflow before the Double cast could protect it.
'  Application.CurrentProject.Path returns the folder without opening a second
'  DB object and resolves correctly on all path types including OneDrive.
'
'  FIX v1.0: AvailableSpace captured into Double variable BEFORE any arithmetic.
'  The Variant returned by FSO must be stored as Double first; performing
'  arithmetic directly on the Variant causes Overflow on drives > ~2 GB
'  because VBA evaluates the expression in Integer context before widening.
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckDiskSpace()
    On Error GoTo ErrHandler

    Dim oFSO      As Object
    Dim oDrive    As Object
    Dim sDbPath   As String
    Dim sDriveLet As String
    Dim dFree     As Double
    Dim lFreeMB   As Long
    Dim lThreshMB As Long

    lThreshMB = CLng(AAM_Bootstrap_GetConfig(DD_MOD_NAME, "LOW_DISK_MB", "100"))

    Set oFSO = CreateObject("Scripting.FileSystemObject")

    ' Use CurrentProject.Path — avoids opening a second DB object inside
    ' the Bootstrap call chain, which causes Overflow on OneDrive paths.
    sDbPath = Application.CurrentProject.Path
    sDriveLet = oFSO.GetDriveName(sDbPath)
    Set oDrive = oFSO.GetDrive(sDriveLet)

    ' Capture into Double BEFORE arithmetic to prevent Overflow on large drives
    dFree = CDbl(oDrive.AvailableSpace)
    lFreeMB = CLng(dFree / 1024 / 1024)

    Set oDrive = Nothing
    Set oFSO = Nothing

    If lFreeMB >= lThreshMB Then
        AAM_DD_RecordResult CHK_DISK, "PASS", _
            "Disk free: " & lFreeMB & " MB on " & sDriveLet & _
            " (threshold=" & lThreshMB & " MB).", False
    Else
        AAM_DD_RecordResult CHK_DISK, "WARN", _
            "LOW DISK SPACE: " & lFreeMB & " MB free on " & sDriveLet & _
            " (threshold=" & lThreshMB & " MB). Consider freeing space.", False
        m_WarnCount = m_WarnCount + 1
        AAM_ErrLog_Warning DD_MOD_NAME, "AAM_DD_CheckDiskSpace", _
            "Low disk space: " & lFreeMB & " MB free on " & sDriveLet & "."
    End If

    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_DISK, "WARN", _
        "Disk space check skipped: " & Err.Description, False
    m_WarnCount = m_WarnCount + 1
    Set oDrive = Nothing
    Set oFSO = Nothing
End Sub


' ---------------------------------------------------------------------------
'  CHECK 6 — Required Mods  (FATAL if any listed mod is absent or disabled)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckRequiredMods()
    On Error GoTo ErrHandler

    Dim sReqList   As String
    Dim aReqMods() As String
    Dim i          As Integer
    Dim sModID     As String
    Dim sEnabled   As String
    Dim bAllOK     As Boolean

    sReqList = AAM_Bootstrap_GetConfig(DD_MOD_NAME, "REQUIRED_MODS", "")
    If Len(Trim(sReqList)) = 0 Then
        AAM_DD_RecordResult CHK_REQ_MODS, "PASS", "No required mods configured.", False
        Exit Sub
    End If

    aReqMods = Split(sReqList, ",")
    bAllOK = True

    For i = 0 To UBound(aReqMods)
        sModID = Trim(aReqMods(i))
        If Len(sModID) = 0 Then GoTo NextMod

        sEnabled = AAM_Bootstrap_GetConfig("REGISTRY", sModID & "_IS_ENABLED", "")

        If Len(sEnabled) = 0 Then
            AAM_DD_RecordResult CHK_REQ_MODS & "_" & sModID, "FAIL", _
                "Required mod '" & sModID & "' not found in registry.", True
            m_FailCount = m_FailCount + 1
            m_HasFatal = True
            bAllOK = False
            AAM_ErrLog_Critical DD_MOD_NAME, "AAM_DD_CheckRequiredMods", 0, _
                "Required mod '" & sModID & "' missing from registry.", CHK_REQ_MODS
        ElseIf UCase(Trim(sEnabled)) <> "TRUE" Then
            AAM_DD_RecordResult CHK_REQ_MODS & "_" & sModID, "FAIL", _
                "Required mod '" & sModID & "' is registered but IS_ENABLED=False.", True
            m_FailCount = m_FailCount + 1
            m_HasFatal = True
            bAllOK = False
            AAM_ErrLog_Critical DD_MOD_NAME, "AAM_DD_CheckRequiredMods", 0, _
                "Required mod '" & sModID & "' is disabled.", CHK_REQ_MODS
        Else
            AAM_DD_RecordResult CHK_REQ_MODS & "_" & sModID, "PASS", _
                "Required mod '" & sModID & "' is enabled.", False
        End If

NextMod:
    Next i

    If bAllOK Then
        AAM_DD_RecordResult CHK_REQ_MODS, "PASS", _
            "All required mods verified: " & sReqList, False
    End If

    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_REQ_MODS, "WARN", _
        "Required mods check failed: " & Err.Description, False
    m_WarnCount = m_WarnCount + 1
End Sub


' ---------------------------------------------------------------------------
'  CHECK 7 — Backend File Lock  (WARNING — lock may be transient)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckBackendFile()
    On Error GoTo ErrHandler

    Dim sPath As String
    sPath = Trim(AAM_Bootstrap_GetConfig(DD_MOD_NAME, "BACKEND_PATH", ""))

    If Len(sPath) = 0 Then
        AAM_DD_RecordResult CHK_BACKEND, "PASS", "No backend path configured - skipped.", False
        Exit Sub
    End If

    ' Step 1: Does the file exist?
    Dim sCheck  As String
    Dim lDirErr As Long
    On Error Resume Next
    sCheck = Dir(sPath)
    lDirErr = Err.Number
    On Error GoTo ErrHandler

    If lDirErr <> 0 Or Len(sCheck) = 0 Then
        AAM_DD_RecordResult CHK_BACKEND, "WARN", _
            "Backend file not found or unreachable: " & sPath, False
        m_WarnCount = m_WarnCount + 1
        AAM_ErrLog_Warning DD_MOD_NAME, "AAM_DD_CheckBackendFile", _
            "Backend path not found: " & sPath
        Exit Sub
    End If

    ' Step 2: Attempt read-only open to detect exclusive lock
    Dim oEngine As Object
    Dim oExtDB  As Object
    Dim bLocked As Boolean
    bLocked = False

    On Error Resume Next
    Set oEngine = CreateObject("DAO.DBEngine.120")
    If Err.Number <> 0 Then
        Err.Clear
        Set oEngine = CreateObject("DAO.DBEngine.36")
    End If

    If Not oEngine Is Nothing Then
        Err.Clear
        Set oExtDB = oEngine.OpenDatabase(sPath, False, True)
        bLocked = (Err.Number <> 0)
        If Not oExtDB Is Nothing Then
            oExtDB.Close
            Set oExtDB = Nothing
        End If
    End If
    Set oEngine = Nothing
    On Error GoTo ErrHandler

    If bLocked Then
        AAM_DD_RecordResult CHK_BACKEND, "WARN", _
            "Backend file may be exclusively locked: " & sPath, False
        m_WarnCount = m_WarnCount + 1
        AAM_ErrLog_Warning DD_MOD_NAME, "AAM_DD_CheckBackendFile", _
            "Backend exclusively locked: " & sPath
    Else
        AAM_DD_RecordResult CHK_BACKEND, "PASS", _
            "Backend file accessible: " & sPath, False
    End If

    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_BACKEND, "WARN", _
        "Backend lock check error: " & Err.Description, False
    m_WarnCount = m_WarnCount + 1
    Set oExtDB = Nothing
    Set oEngine = Nothing
End Sub


' ---------------------------------------------------------------------------
'  CHECK 8 — Network Paths  (WARNING — connectivity is transient)
' ---------------------------------------------------------------------------
Private Sub AAM_DD_CheckNetworkPaths()
    On Error GoTo ErrHandler

    Dim nPaths As Integer
    Dim i      As Integer
    Dim sPath  As String
    Dim sKey   As String

    nPaths = CInt(AAM_Bootstrap_GetConfig(DD_MOD_NAME, "NET_PATH_COUNT", "0"))

    If nPaths = 0 Then
        AAM_DD_RecordResult CHK_NET_PREFIX & "SUMMARY", "PASS", _
            "No network paths configured - skipped.", False
        Exit Sub
    End If

    Dim nOK   As Integer
    Dim nFail As Integer
    nOK = 0
    nFail = 0

    For i = 1 To nPaths
        sKey = "NET_PATH_" & i
        sPath = Trim(AAM_Bootstrap_GetConfig(DD_MOD_NAME, sKey, ""))
        If Len(sPath) = 0 Then GoTo NextPath

        Dim sResult As String
        Dim lErr    As Long
        On Error Resume Next
        sResult = Dir(sPath, vbDirectory)
        lErr = Err.Number
        On Error GoTo ErrHandler

        If lErr <> 0 Or Len(sResult) = 0 Then
            AAM_DD_RecordResult CHK_NET_PREFIX & i, "WARN", _
                "Network path UNREACHABLE: " & sPath, False
            m_WarnCount = m_WarnCount + 1
            nFail = nFail + 1
            AAM_ErrLog_Warning DD_MOD_NAME, "AAM_DD_CheckNetworkPaths", _
                "Unreachable: " & sPath
        Else
            AAM_DD_RecordResult CHK_NET_PREFIX & i, "PASS", _
                "Network path reachable: " & sPath, False
            nOK = nOK + 1
        End If

NextPath:
    Next i

    Dim sSummMsg As String
    sSummMsg = "Network paths: " & nOK & " reachable, " & nFail & _
               " unreachable of " & nPaths & " configured."
    If nFail = 0 Then
        AAM_DD_RecordResult CHK_NET_PREFIX & "SUMMARY", "PASS", sSummMsg, False
    Else
        AAM_DD_RecordResult CHK_NET_PREFIX & "SUMMARY", "WARN", sSummMsg, False
    End If

    Exit Sub

ErrHandler:
    AAM_DD_RecordResult CHK_NET_PREFIX & "SUMMARY", "WARN", _
        "Network path check error: " & Err.Description, False
    m_WarnCount = m_WarnCount + 1
End Sub


' =============================================================================
'  SECTION 4 - RESULT RECORDING  (Private)
' =============================================================================

Private Sub AAM_DD_RecordResult(sCheckID As String, sStatus As String, _
                                 sDetail As String, bFatal As Boolean)
    On Error Resume Next    ' must never crash

    ReDim Preserve m_Results(m_ResultCount)

    With m_Results(m_ResultCount)
        .CheckID = sCheckID
        .Status = UCase(Trim(sStatus))
        .Detail = sDetail
        .IsFatal = bFatal
        .CheckedAt = Now()
    End With

    If UCase(Trim(sStatus)) = "PASS" Then
        m_PassCount = m_PassCount + 1
    End If

    m_ResultCount = m_ResultCount + 1

    ' Persist individual result to config table for later audit
    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "RESULT_" & sCheckID, _
        UCase(Trim(sStatus)) & "|" & Left(sDetail, 200), False

End Sub


' =============================================================================
'  SECTION 5 - PUBLIC API
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_DepDoctor_HasFatal
'  Returns True if any FATAL check failed during the last RunChecks call.
'  Gate on this in your startup form before allowing the app to open.
'
'  Example:
'      If AAM_DepDoctor_HasFatal() Then
'          MsgBox "Critical environment error. Check logs.", vbCritical
'          Cancel = True
'      End If
' ---------------------------------------------------------------------------
Public Function AAM_DepDoctor_HasFatal() As Boolean
    AAM_DepDoctor_HasFatal = m_HasFatal
End Function


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_GetReport
'  Returns a formatted multi-line string suitable for MsgBox or Debug.Print.
' ---------------------------------------------------------------------------
Public Function AAM_DepDoctor_GetReport() As String
    Dim i   As Integer
    Dim sb  As String
    Dim rec As AAM_DepCheckResult

    sb = "=== AAM Dependency Doctor Report ===" & vbCrLf
    sb = sb & "Run at : " & Now() & vbCrLf
    sb = sb & "Result : PASS=" & m_PassCount & _
              "  WARN=" & m_WarnCount & _
              "  FAIL=" & m_FailCount & vbCrLf
    If m_HasFatal Then
        sb = sb & "STATUS : *** FATAL ERRORS DETECTED ***" & vbCrLf
    Else
        sb = sb & "STATUS : OK (no fatal errors)" & vbCrLf
    End If
    sb = sb & String(50, "-") & vbCrLf

    For i = 0 To m_ResultCount - 1
        rec = m_Results(i)
        sb = sb & Left("[" & rec.Status & "]  " & Space(6), 8) & _
                  Left(rec.CheckID & Space(35), 35) & " " & rec.Detail & vbCrLf
    Next i

    sb = sb & String(50, "-")
    AAM_DepDoctor_GetReport = sb
End Function


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_GetResults
'  Returns the raw AAM_DepCheckResult array for programmatic inspection.
'  Returns count; fills aOut() with individual results.
' ---------------------------------------------------------------------------
Public Function AAM_DepDoctor_GetResults(aOut() As AAM_DepCheckResult) As Integer
    On Error Resume Next
    If m_ResultCount = 0 Then
        AAM_DepDoctor_GetResults = 0
        Exit Function
    End If
    ReDim aOut(m_ResultCount - 1)
    Dim i As Integer
    For i = 0 To m_ResultCount - 1
        aOut(i) = m_Results(i)
    Next i
    AAM_DepDoctor_GetResults = m_ResultCount
End Function


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_CheckNetPath
'  On-demand check of a single network path. Returns True if reachable.
' ---------------------------------------------------------------------------
Public Function AAM_DepDoctor_CheckNetPath(ByVal sPath As String) As Boolean
    On Error Resume Next
    Dim sResult As String
    sResult = Dir(sPath, vbDirectory)
    AAM_DepDoctor_CheckNetPath = (Err.Number = 0 And Len(sResult) > 0)
    On Error GoTo 0
End Function


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_CheckBackendLock
'  On-demand lock check. Returns True if the file is accessible (NOT locked).
'  Can be polled from a form while waiting for a lock to clear.
' ---------------------------------------------------------------------------
Public Function AAM_DepDoctor_CheckBackendLock(ByVal sPath As String) As Boolean
    On Error Resume Next

    Dim oEngine As Object
    Dim oExtDB  As Object
    Dim bOK     As Boolean

    bOK = False
    Set oEngine = CreateObject("DAO.DBEngine.120")
    If Err.Number <> 0 Then
        Err.Clear
        Set oEngine = CreateObject("DAO.DBEngine.36")
    End If

    If Not oEngine Is Nothing Then
        Err.Clear
        Set oExtDB = oEngine.OpenDatabase(sPath, False, True)
        bOK = (Err.Number = 0)
        If Not oExtDB Is Nothing Then
            oExtDB.Close
            Set oExtDB = Nothing
        End If
    End If

    Set oEngine = Nothing
    On Error GoTo 0
    AAM_DepDoctor_CheckBackendLock = bOK
End Function


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_RegisterNetPath
'  Adds a network path to the config table for checking on next startup.
'  Increments NET_PATH_COUNT automatically.
'
'  Example:
'      AAM_DepDoctor_RegisterNetPath "\\fileserver\share\data"
' ---------------------------------------------------------------------------
Public Sub AAM_DepDoctor_RegisterNetPath(ByVal sPath As String)
    On Error GoTo ErrHandler

    Dim nCurrent As Integer
    nCurrent = CInt(AAM_Bootstrap_GetConfig(DD_MOD_NAME, "NET_PATH_COUNT", "0"))
    nCurrent = nCurrent + 1

    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "NET_PATH_" & nCurrent, sPath, False
    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "NET_PATH_COUNT", CStr(nCurrent), False

    Debug.Print "[AAM_DepDoctor] Registered net path #" & nCurrent & ": " & sPath
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write DD_MOD_NAME, "AAM_DepDoctor_RegisterNetPath", _
        Err.Number, Err.Description, "ERROR"
End Sub


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_SetBackendPath
'  Sets or updates the BACKEND_PATH config key.
'  Takes effect on the next startup or next RunChecks call.
' ---------------------------------------------------------------------------
Public Sub AAM_DepDoctor_SetBackendPath(ByVal sPath As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig DD_MOD_NAME, "BACKEND_PATH", sPath, False
    Debug.Print "[AAM_DepDoctor] Backend path set to: " & sPath
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write DD_MOD_NAME, "AAM_DepDoctor_SetBackendPath", _
        Err.Number, Err.Description, "ERROR"
End Sub


' ---------------------------------------------------------------------------
'  AAM_DepDoctor_DebugDump
'  Prints the full last report to the Immediate Window.
'  Usage: AAM_DepDoctor_DebugDump
' ---------------------------------------------------------------------------
Public Sub AAM_DepDoctor_DebugDump()
    Debug.Print AAM_DepDoctor_GetReport()
End Sub


' =============================================================================
'  SECTION 6 - PUBLIC CONTRACT
' =============================================================================

Public Function AAM_DepDoctor_IsEnabled() As Boolean
    AAM_DepDoctor_IsEnabled = m_IsEnabled
End Function

Public Function AAM_DepDoctor_GetVersion() As String
    AAM_DepDoctor_GetVersion = DD_VERSION
End Function

Public Function AAM_DepDoctor_IsInitialised() As Boolean
    AAM_DepDoctor_IsInitialised = m_Initialised
End Function


' =============================================================================
'  FORM HOOK  -  Usage patterns
' =============================================================================
'
'  Gate the startup form on fatal environment errors:
'
'      Private Sub Form_Open(Cancel As Integer)
'          If Not AAM_Bootstrap_Run() Then
'              MsgBox "Framework startup failed.", vbCritical, "AAM"
'              Cancel = True
'              Exit Sub
'          End If
'          If AAM_DepDoctor_HasFatal() Then
'              MsgBox "Critical environment error detected." & vbCrLf & _
'                     "Contact your administrator.", vbCritical, "AAM"
'              Cancel = True
'          End If
'      End Sub
'
'  Poll a backend lock from a "waiting" form:
'
'      Private Sub cmdRetry_Click()
'          If AAM_DepDoctor_CheckBackendLock( _
'                  AAM_Bootstrap_GetConfig("DEP_DOCTOR", "BACKEND_PATH", "")) Then
'              MsgBox "Backend is now available.", vbInformation
'          Else
'              MsgBox "Backend is still locked. Try again shortly.", vbExclamation
'          End If
'      End Sub
'
'  Register a network share from an admin form:
'      AAM_DepDoctor_RegisterNetPath "\\fileserver\share\data"
'
'  Dump environment state to Immediate Window:
'      AAM_DepDoctor_DebugDump
' =============================================================================