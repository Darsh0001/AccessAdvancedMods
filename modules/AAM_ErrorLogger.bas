Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_ErrorLogger.bas  |  AccessAdvancedMods  |  Mod #3 - Global Error Logger
'  Tier    : 1 - Core
'  Version : 1.1
'
'  Changes from v1.0
'  -----------------
'  - All field references aligned to the production AAM_tbl_ErrorLog schema
'    (originally created by AAM_Vault). Fields corrected:
'      ErrNumber     -> ErrorNumber
'      ErrDescription -> ErrorDescription
'      ErrorTime      -> LogTimestamp  (Vault's original datetime field)
'      StackTrace     -> StackTrace    (Memo — added by v1.1 migration)
'      UserName       -> UserName      (Text 100 — added by v1.1 migration)
'  - PurgeOld: date literal format changed to mm/dd/yyyy for ACE compatibility.
'  - DebugDump: removed ORDER BY ErrorID (no index on Vault-created table —
'    caused Access freeze). Now orders by LogTimestamp DESC. Memo field
'    (StackTrace) fetched separately per row to avoid full-scan hang.
'  - WriteRecord: On Error Resume Next scope tightened — table write errors
'    now echo to Debug.Print rather than silently vanishing.
'
'  Startup Position : Step 3 (after Bootstrap, before Dependency Doctor)
'  Depends On       : AAM_Types, AAM_Vault, AAM_Bootstrap
'  Registry ModID   : ERROR_LOGGER
'
'  Purpose
'  -------
'  Canonical logging surface for all AAM mods post-startup. Replaces the
'  raw AAM_LogError stub in Vault as the primary write path once the
'  framework is initialised. Every mod calls AAM_ErrLog_Write or the
'  typed AAM_ErrLog_WriteRecord after the startup sequence completes.
'
'  Key Design Points
'  -----------------
'  - Table contract: writes to AAM_tbl_ErrorLog using the schema that
'    AAM_Vault creates, extended by the v1.1 migration (StackTrace, UserName).
'  - Severity levels: INFO / WARNING / ERROR / CRITICAL stored as a JSON
'    payload inside the StackTrace (Memo) field alongside call-stack context.
'  - In-memory ring buffer: the last AAM_ERRLOG_BUFFER_SIZE entries are held
'    in m_LogBuffer so callers can query recent errors without hitting the
'    table (e.g. Dependency Doctor, admin UI).
'  - Never recurse: all internal helpers use On Error Resume Next and write
'    to Debug.Print only when the table write itself fails.
'  - Graceful degradation: if IsEnabled = False every public write function
'    returns silently rather than raising an error.
'  - Vault fallback: AAM_LogError in Vault.bas continues to work for errors
'    that occur before this mod initialises (Mod #1 / #2 startup window).
'    Once AAM_Initialize_ERROR_LOGGER completes, all new writes route here.
'
'  AAM_tbl_ErrorLog canonical field list (post v1.1 migration)
'  -----------------------------------------------------------
'  ErrorID          AutoNumber   PK
'  LogTimestamp     DateTime     Original Vault field — always written
'  ErrorTime        DateTime     Written by Bootstrap LogStep
'  ModName          Text(50)
'  FunctionName     Text(100)
'  ErrorNumber      Long
'  ErrorDescription Text(255)
'  StackHint        Text(255)    Original Vault field — kept
'  StackTrace       Memo         JSON payload — added by v1.1 migration
'  UserName         Text(100)    Added by v1.1 migration
'
'  Config Keys provisioned in AAM_tbl_FrameworkConfig
'  ---------------------------------------------------
'  ModName = "ERROR_LOGGER"
'  ConfigKey = "VERSION"           ConfigValue = "1.1"        IsEncrypted = False
'  ConfigKey = "IS_ENABLED"        ConfigValue = "True"       IsEncrypted = False
'  ConfigKey = "MIN_SEVERITY"      ConfigValue = "INFO"       IsEncrypted = False
'  ConfigKey = "BUFFER_SIZE"       ConfigValue = "200"        IsEncrypted = False
'  ConfigKey = "PURGE_AFTER_DAYS"  ConfigValue = "90"         IsEncrypted = False
'  ConfigKey = "LAST_INIT"         ConfigValue = <timestamp>  IsEncrypted = False
'
'  Public API quick-reference
'  --------------------------
'  AAM_ErrLog_Write        sModName, sFuncName, lErrNum, sErrDesc
'                          [, sSeverity] [, sStackHint]
'  AAM_ErrLog_WriteRecord  rec As AAM_ErrorRecord
'  AAM_ErrLog_Info         sModName, sFuncName, sMessage
'  AAM_ErrLog_Warning      sModName, sFuncName, sMessage
'  AAM_ErrLog_Critical     sModName, sFuncName, lErrNum, sErrDesc [, sStackHint]
'  AAM_ErrLog_GetRecent    n -> AAM_ErrorRecord() from ring buffer
'  AAM_ErrLog_GetRecentBySeverity n, sSeverity -> AAM_ErrorRecord()
'  AAM_ErrLog_PurgeOld     [daysToKeep] -> rows deleted
'  AAM_ErrLog_GetCount     -> Long
'  AAM_ErrLog_SetMinSeverity sSeverity
'  AAM_ErrLog_SetEnabled   bEnabled
'  AAM_ErrLog_DebugDump    [nRows]
'  AAM_ErrorLogger_IsEnabled()      -> Boolean
'  AAM_ErrorLogger_GetVersion()     -> String
'  AAM_ErrorLogger_IsInitialised()  -> Boolean
'  AAM_Initialize_ERROR_LOGGER      (called by Bootstrap only)
'
'  Deployment checklist
'  --------------------
'  1. Import AFTER AAM_Types.bas, AAM_Vault.bas, AAM_Bootstrap.bas.
'  2. Run AAM_MigrateErrorLog_v1 once on any database created before v1.1.
'  3. Do NOT call AAM_Initialize_ERROR_LOGGER directly — Bootstrap owns this.
'  4. After any edit: Debug > Compile, then save and reopen the database.
'  5. In form error handlers, call AAM_ErrLog_Write, never MsgBox raw errors.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const EL_MOD_NAME     As String = "ERROR_LOGGER"
Private Const EL_VERSION      As String = "1.1"
Private Const EL_ERROR_TABLE  As String = "AAM_tbl_ErrorLog"
Private Const EL_CONFIG_TABLE As String = "AAM_tbl_FrameworkConfig"

' Severity rank — used to filter writes below the configured minimum
Private Const SEV_INFO     As Integer = 1
Private Const SEV_WARNING  As Integer = 2
Private Const SEV_ERROR    As Integer = 3
Private Const SEV_CRITICAL As Integer = 4

' Default ring-buffer capacity — overridden at init from config
Private Const AAM_ERRLOG_BUFFER_SIZE As Integer = 200


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised    As Boolean
Private m_IsEnabled      As Boolean
Private m_MinSevRank     As Integer            ' numeric floor from MIN_SEVERITY
Private m_BufferSize     As Integer            ' capacity of ring buffer
Private m_PurgeAfterDays As Long               ' 0 = never auto-purge

' Ring buffer — fixed-size array, wraps on overflow
Private m_LogBuffer()    As AAM_ErrorRecord    ' type from AAM_Types.bas
Private m_BufferHead     As Integer            ' next write slot
Private m_BufferFilled   As Boolean            ' True once buffer has wrapped


' =============================================================================
'  SECTION 1 - INITIALISATION
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Initialize_ERROR_LOGGER
'  Called by Bootstrap Orchestrator as Step 3 of startup.
'  Safe to call manually during development via Immediate Window.
' ---------------------------------------------------------------------------
Public Sub AAM_Initialize_ERROR_LOGGER()
    On Error GoTo ErrHandler

    ' Seed config keys (idempotent — skip if already present)
    AAM_Bootstrap_UpsertConfig EL_MOD_NAME, "VERSION", EL_VERSION, False
    AAM_Bootstrap_UpsertConfig EL_MOD_NAME, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig EL_MOD_NAME, "MIN_SEVERITY", "INFO", False
    AAM_Bootstrap_UpsertConfig EL_MOD_NAME, "BUFFER_SIZE", "200", False
    AAM_Bootstrap_UpsertConfig EL_MOD_NAME, "PURGE_AFTER_DAYS", "90", False

    ' Read live config into module state
    m_IsEnabled = (UCase(Trim(AAM_Bootstrap_GetConfig(EL_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")
    m_MinSevRank = AAM_ErrLog_SeverityRank(AAM_Bootstrap_GetConfig(EL_MOD_NAME, "MIN_SEVERITY", "INFO"))
    m_BufferSize = CInt(AAM_Bootstrap_GetConfig(EL_MOD_NAME, "BUFFER_SIZE", "200"))
    m_PurgeAfterDays = CLng(AAM_Bootstrap_GetConfig(EL_MOD_NAME, "PURGE_AFTER_DAYS", "90"))

    If m_BufferSize < 10 Then m_BufferSize = 10
    If m_BufferSize > 500 Then m_BufferSize = 500

    ' Allocate ring buffer
    ReDim m_LogBuffer(m_BufferSize - 1)
    m_BufferHead = 0
    m_BufferFilled = False

    ' Auto-purge on startup if configured
    If m_PurgeAfterDays > 0 Then
        Dim nPurged As Long
        nPurged = AAM_ErrLog_PurgeOld(m_PurgeAfterDays)
        If nPurged > 0 Then
            Debug.Print "[AAM_ErrorLogger] Auto-purged " & nPurged & " old log rows."
        End If
    End If

    ' Stamp last init
    AAM_Bootstrap_WriteConfig EL_MOD_NAME, "LAST_INIT", _
        Format(Now(), "yyyy-mm-dd hh:nn:ss"), False

    ' Force update VERSION to 1.1 in case this database had 1.0 seeded
    AAM_Bootstrap_WriteConfig EL_MOD_NAME, "VERSION", EL_VERSION, False

    m_Initialised = True
    Debug.Print "[AAM_ErrorLogger] Initialised successfully at " & Now()

    ' First operational log entry — confirms the logger is live
    AAM_ErrLog_Info EL_MOD_NAME, "AAM_Initialize_ERROR_LOGGER", _
        "Error Logger v" & EL_VERSION & " online. MinSeverity=" & _
        AAM_Bootstrap_GetConfig(EL_MOD_NAME, "MIN_SEVERITY", "INFO") & _
        " BufferSize=" & m_BufferSize & _
        " PurgeAfterDays=" & m_PurgeAfterDays

    Exit Sub

ErrHandler:
    ' Cannot use this logger to log its own init failure — fall back to Debug
    m_Initialised = False
    Debug.Print "[AAM_ErrorLogger] CRITICAL: Init failed. Err " & _
                Err.Number & ": " & Err.Description
End Sub


' =============================================================================
'  SECTION 2 - PRIMARY PUBLIC WRITE API
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_ErrLog_Write
'  Main entry point for all mods. Accepts flat parameters for convenience.
'  sSeverity: "INFO" / "WARNING" / "ERROR" / "CRITICAL"  (default = "ERROR")
'  sStackHint: optional free-text call-stack reconstruction.
'
'  Example:
'      On Error GoTo ErrHandler
'      ...
'  ErrHandler:
'      AAM_ErrLog_Write "AI_ENGINE", "AAM_AI_SendPrompt", _
'                       Err.Number, Err.Description, "ERROR", "BuildPayload>SendPrompt"
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_Write(ByVal sModName As String, _
                             ByVal sFuncName As String, _
                             ByVal lErrNum As Long, _
                             ByVal sErrDesc As String, _
                             Optional ByVal sSeverity As String = "ERROR", _
                             Optional ByVal sStackHint As String = "")
    If Not m_IsEnabled Then Exit Sub
    If AAM_ErrLog_SeverityRank(sSeverity) < m_MinSevRank Then Exit Sub

    Dim rec As AAM_ErrorRecord
    rec.LogTimestamp = Now()
    rec.modName = sModName
    rec.FunctionName = sFuncName
    rec.ErrNumber = lErrNum
    rec.ErrDescription = sErrDesc
    rec.StackTrace = sStackHint
    rec.Username = Environ("USERNAME")
    rec.Severity = UCase(Trim(sSeverity))

    AAM_ErrLog_WriteRecord rec
End Sub


' ---------------------------------------------------------------------------
'  AAM_ErrLog_WriteRecord
'  Typed overload — accepts a fully populated AAM_ErrorRecord.
'  All other write functions funnel into this one method.
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_WriteRecord(rec As AAM_ErrorRecord)
    On Error GoTo WriteErr

    If Not m_IsEnabled Then Exit Sub
    If Not m_Initialised Then
        ' Pre-init fallback: write through Vault's raw logger
        AAM_LogError rec.modName, rec.FunctionName, rec.ErrNumber, rec.ErrDescription
        Exit Sub
    End If
    If AAM_ErrLog_SeverityRank(rec.Severity) < m_MinSevRank Then Exit Sub

    ' Build structured JSON payload for StackTrace field
    Dim sJson As String
    sJson = AAM_ErrLog_BuildJson(rec)

    ' Write to table
    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(EL_ERROR_TABLE, 2)   ' dbOpenDynaset=2
    rs.AddNew
    rs!LogTimestamp = rec.LogTimestamp              ' original Vault field
    rs!modName = Left(rec.modName, 50)
    rs!FunctionName = Left(rec.FunctionName, 100)
    rs!ErrorNumber = rec.ErrNumber
    rs!ErrorDescription = Left(rec.ErrDescription, 255)
    rs!stackHint = Left(rec.StackTrace, 255)        ' original Vault field
    rs!StackTrace = sJson                           ' full JSON in Memo field
    rs!Username = Left(rec.Username, 100)
    rs.Update
    rs.Close
    Set rs = Nothing
    Set db = Nothing

    ' Push into ring buffer
    AAM_ErrLog_BufferPush rec

    ' Immediate Window echo for ERROR and CRITICAL
    If rec.Severity = "CRITICAL" Or rec.Severity = "ERROR" Then
        Debug.Print "[AAM_ErrLog|" & rec.Severity & "] " & rec.modName & "." & _
                    rec.FunctionName & " #" & rec.ErrNumber & ": " & rec.ErrDescription
    End If

    Exit Sub

WriteErr:
    ' Never crash the calling mod — echo to Debug and buffer only
    Debug.Print "[AAM_ErrLog] WriteRecord failed: " & Err.Number & " " & Err.Description
    On Error Resume Next
    AAM_ErrLog_BufferPush rec
    On Error GoTo 0
End Sub


' ---------------------------------------------------------------------------
'  AAM_ErrLog_Info
'  Convenience wrapper for informational/diagnostic messages (ErrNumber = 0).
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_Info(ByVal sModName As String, _
                            ByVal sFuncName As String, _
                            ByVal sMessage As String)
    AAM_ErrLog_Write sModName, sFuncName, 0, sMessage, "INFO"
End Sub


' ---------------------------------------------------------------------------
'  AAM_ErrLog_Warning
'  Convenience wrapper for non-fatal warnings (ErrNumber = 0).
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_Warning(ByVal sModName As String, _
                               ByVal sFuncName As String, _
                               ByVal sMessage As String)
    AAM_ErrLog_Write sModName, sFuncName, 0, sMessage, "WARNING"
End Sub


' ---------------------------------------------------------------------------
'  AAM_ErrLog_Critical
'  Convenience wrapper for critical failures. Bypasses MIN_SEVERITY filter —
'  always written regardless of configured floor.
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_Critical(ByVal sModName As String, _
                                ByVal sFuncName As String, _
                                ByVal lErrNum As Long, _
                                ByVal sErrDesc As String, _
                                Optional ByVal sStackHint As String = "")
    Dim savedRank As Integer
    savedRank = m_MinSevRank
    m_MinSevRank = SEV_INFO
    AAM_ErrLog_Write sModName, sFuncName, lErrNum, sErrDesc, "CRITICAL", sStackHint
    m_MinSevRank = savedRank
End Sub


' =============================================================================
'  SECTION 3 - RING BUFFER  (in-memory recent-error access)
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_ErrLog_GetRecent
'  Returns up to n recent log records from the in-memory ring buffer.
'  Order: most-recent first. No table hit.
' ---------------------------------------------------------------------------
Public Function AAM_ErrLog_GetRecent(ByVal n As Integer) As AAM_ErrorRecord()
    On Error GoTo ErrFallback

    Dim total    As Integer
    Dim result() As AAM_ErrorRecord

    If n < 1 Then n = 1
    If Not m_Initialised Or m_BufferSize = 0 Then
        ReDim result(0)
        AAM_ErrLog_GetRecent = result
        Exit Function
    End If

    If m_BufferFilled Then
        total = m_BufferSize
    Else
        total = m_BufferHead
    End If

    If total = 0 Then
        ReDim result(0)
        AAM_ErrLog_GetRecent = result
        Exit Function
    End If

    If n > total Then n = total
    ReDim result(n - 1)

    Dim i   As Integer
    Dim idx As Integer
    For i = 0 To n - 1
        idx = (m_BufferHead - 1 - i + m_BufferSize) Mod m_BufferSize
        result(i) = m_LogBuffer(idx)
    Next i

    AAM_ErrLog_GetRecent = result
    Exit Function

ErrFallback:
    ReDim result(0)
    AAM_ErrLog_GetRecent = result
End Function


' ---------------------------------------------------------------------------
'  AAM_ErrLog_GetRecentBySeverity
'  Filters the ring buffer to a specific severity level.
' ---------------------------------------------------------------------------
Public Function AAM_ErrLog_GetRecentBySeverity(ByVal n As Integer, _
                                                ByVal sSeverity As String) As AAM_ErrorRecord()
    On Error GoTo ErrFallback

    Dim all()      As AAM_ErrorRecord
    Dim filtered() As AAM_ErrorRecord
    Dim count      As Integer
    Dim i          As Integer
    Dim sSevUC     As String

    sSevUC = UCase(Trim(sSeverity))
    all = AAM_ErrLog_GetRecent(m_BufferSize)
    count = 0

    For i = 0 To UBound(all)
        If UCase(Trim(all(i).Severity)) = sSevUC Then count = count + 1
        If count = n Then Exit For
    Next i

    If count = 0 Then
        ReDim filtered(0)
        AAM_ErrLog_GetRecentBySeverity = filtered
        Exit Function
    End If

    ReDim filtered(count - 1)
    Dim j As Integer: j = 0
    For i = 0 To UBound(all)
        If UCase(Trim(all(i).Severity)) = sSevUC Then
            filtered(j) = all(i)
            j = j + 1
            If j = count Then Exit For
        End If
    Next i

    AAM_ErrLog_GetRecentBySeverity = filtered
    Exit Function

ErrFallback:
    ReDim filtered(0)
    AAM_ErrLog_GetRecentBySeverity = filtered
End Function


' =============================================================================
'  SECTION 4 - TABLE MAINTENANCE
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_ErrLog_PurgeOld
'  Deletes log rows older than daysToKeep. Returns rows deleted.
'  ACE requires mm/dd/yyyy date literals inside # # delimiters.
'  Backslash-escaped / forces literal slashes regardless of regional settings.
' ---------------------------------------------------------------------------
Public Function AAM_ErrLog_PurgeOld(Optional ByVal daysToKeep As Long = 0) As Long
    On Error GoTo ErrHandler

    If daysToKeep <= 0 Then daysToKeep = m_PurgeAfterDays
    If daysToKeep <= 0 Then
        AAM_ErrLog_PurgeOld = 0
        Exit Function
    End If

    Dim db     As Object
    Dim cutoff As String
    Dim sql    As String

    Set db = CurrentDb()
    ' ACE/Jet requires mm/dd/yyyy inside # # date literals.
    ' Backslash-escaped / forces literal slashes regardless of regional settings.
    cutoff = Format(Now() - daysToKeep, "mm\/dd\/yyyy hh:nn:ss")
    sql = "DELETE FROM " & EL_ERROR_TABLE & _
             " WHERE LogTimestamp < #" & cutoff & "#"

    db.Execute sql, 128
    AAM_ErrLog_PurgeOld = db.RecordsAffected

    Set db = Nothing
    Exit Function

ErrHandler:
    Debug.Print "[AAM_ErrorLogger] PurgeOld failed: " & Err.Number & " " & Err.Description
    AAM_ErrLog_PurgeOld = 0
    Set db = Nothing
End Function


' ---------------------------------------------------------------------------
'  AAM_ErrLog_GetCount
'  Returns total row count of AAM_tbl_ErrorLog.
' ---------------------------------------------------------------------------
Public Function AAM_ErrLog_GetCount() As Long
    On Error Resume Next
    AAM_ErrLog_GetCount = DCount("ErrorID", EL_ERROR_TABLE)
    If Err.Number <> 0 Then AAM_ErrLog_GetCount = -1
    On Error GoTo 0
End Function


' =============================================================================
'  SECTION 5 - RUNTIME CONFIG
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_ErrLog_SetMinSeverity
'  Changes the minimum severity floor at runtime and persists to config.
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_SetMinSeverity(ByVal sSeverity As String)
    On Error Resume Next
    Dim sUC As String
    sUC = UCase(Trim(sSeverity))
    Select Case sUC
        Case "INFO", "WARNING", "ERROR", "CRITICAL"
            m_MinSevRank = AAM_ErrLog_SeverityRank(sUC)
            AAM_Bootstrap_WriteConfig EL_MOD_NAME, "MIN_SEVERITY", sUC, False
            Debug.Print "[AAM_ErrorLogger] MinSeverity set to " & sUC
        Case Else
            Debug.Print "[AAM_ErrorLogger] SetMinSeverity: invalid value '" & sSeverity & "'"
    End Select
End Sub


' ---------------------------------------------------------------------------
'  AAM_ErrLog_SetEnabled
'  Enables or disables the logger at runtime. Persisted to config.
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_SetEnabled(ByVal bEnabled As Boolean)
    On Error Resume Next
    m_IsEnabled = bEnabled
    AAM_Bootstrap_WriteConfig EL_MOD_NAME, "IS_ENABLED", CStr(bEnabled), False
    Debug.Print "[AAM_ErrorLogger] IsEnabled=" & CStr(bEnabled)
End Sub


' =============================================================================
'  SECTION 6 - PRIVATE HELPERS
' =============================================================================

Private Sub AAM_ErrLog_BufferPush(rec As AAM_ErrorRecord)
    On Error Resume Next
    If m_BufferSize = 0 Then Exit Sub
    m_LogBuffer(m_BufferHead) = rec
    m_BufferHead = (m_BufferHead + 1) Mod m_BufferSize
    If m_BufferHead = 0 Then m_BufferFilled = True
End Sub


Private Function AAM_ErrLog_SeverityRank(ByVal sSeverity As String) As Integer
    Select Case UCase(Trim(sSeverity))
        Case "INFO": AAM_ErrLog_SeverityRank = SEV_INFO
        Case "WARNING": AAM_ErrLog_SeverityRank = SEV_WARNING
        Case "ERROR": AAM_ErrLog_SeverityRank = SEV_ERROR
        Case "CRITICAL": AAM_ErrLog_SeverityRank = SEV_CRITICAL
        Case Else: AAM_ErrLog_SeverityRank = SEV_ERROR
    End Select
End Function


' ---------------------------------------------------------------------------
'  Builds a JSON string from an AAM_ErrorRecord for the StackTrace Memo field.
'  Hand-rolled — no COM/library dependency (late-binding mandate).
'
'  Output shape:
'  {
'    "severity"  : "ERROR",
'    "stackHint" : "BuildPayload>SendPrompt",
'    "userName"  : "jsmith",
'    "errNumber" : 91,
'    "timestamp" : "2025-08-14 09:32:17"
'  }
' ---------------------------------------------------------------------------
Private Function AAM_ErrLog_BuildJson(rec As AAM_ErrorRecord) As String
    Dim j As String
    j = "{" & vbCrLf
    j = j & "  " & AAM_ErrLog_JsonPair("severity", rec.Severity) & "," & vbCrLf
    j = j & "  " & AAM_ErrLog_JsonPair("stackHint", rec.StackTrace) & "," & vbCrLf
    j = j & "  " & AAM_ErrLog_JsonPair("userName", rec.Username) & "," & vbCrLf
    j = j & "  ""errNumber"" : " & rec.ErrNumber & "," & vbCrLf
    j = j & "  " & AAM_ErrLog_JsonPair("timestamp", _
                    Format(rec.LogTimestamp, "yyyy-mm-dd hh:nn:ss")) & vbCrLf
    j = j & "}"
    AAM_ErrLog_BuildJson = j
End Function

Private Function AAM_ErrLog_JsonPair(ByVal sKey As String, _
                                      ByVal sVal As String) As String
    sVal = Replace(sVal, "\", "\\")
    sVal = Replace(sVal, Chr(34), "\" & Chr(34))
    AAM_ErrLog_JsonPair = Chr(34) & sKey & Chr(34) & " : " & Chr(34) & sVal & Chr(34)
End Function


' =============================================================================
'  SECTION 7 - PUBLIC CONTRACT
' =============================================================================

Public Function AAM_ErrorLogger_IsEnabled() As Boolean
    AAM_ErrorLogger_IsEnabled = m_IsEnabled
End Function

Public Function AAM_ErrorLogger_GetVersion() As String
    AAM_ErrorLogger_GetVersion = EL_VERSION
End Function

Public Function AAM_ErrorLogger_IsInitialised() As Boolean
    AAM_ErrorLogger_IsInitialised = m_Initialised
End Function


' =============================================================================
'  SECTION 8 - DEBUG UTILITY
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_ErrLog_DebugDump
'  Prints the last n rows to the Immediate Window.
'  Orders by LogTimestamp DESC — no ErrorID index required.
'  Fetches StackTrace separately per row to avoid Memo field scan hang.
'  Usage:  AAM_ErrLog_DebugDump 20
' ---------------------------------------------------------------------------
Public Sub AAM_ErrLog_DebugDump(Optional ByVal nRows As Integer = 20)
    On Error Resume Next
    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object

    ' Select non-Memo fields only — avoids full-table Memo scan
    Set rs = db.OpenRecordset( _
        "SELECT TOP " & nRows & " ErrorID, LogTimestamp, ModName, FunctionName, " & _
        "ErrorNumber, ErrorDescription FROM " & EL_ERROR_TABLE & _
        " ORDER BY LogTimestamp DESC", 2)

    Debug.Print String(80, "-")
    Debug.Print "AAM_tbl_ErrorLog — last " & nRows & " rows (most recent first)"
    Debug.Print String(80, "-")

    Dim sTrace As String
    Do While Not rs.EOF
        Debug.Print Nz(rs!LogTimestamp, "") & " | " & _
                    Left(Nz(rs!modName, "") & Space(15), 15) & " | " & _
                    Left(Nz(rs!FunctionName, "") & Space(25), 25) & " | " & _
                    "#" & Nz(rs!ErrorNumber, 0) & " " & _
                    Left(Nz(rs!ErrorDescription, ""), 50)

        ' Fetch StackTrace separately by PK to avoid Memo scan in main query
        sTrace = Nz(DLookup("StackTrace", EL_ERROR_TABLE, "ErrorID=" & rs!ErrorID), "")
        If Len(sTrace) > 0 Then
            Debug.Print "  JSON: " & Left(sTrace, 120)
        End If

        rs.MoveNext
    Loop

    Debug.Print String(80, "-")
    rs.Close
    Set rs = Nothing: Set db = Nothing
End Sub


' =============================================================================
'  FORM HOOK  -  Usage patterns for mod authors
'  ============================================================
'
'  Standard error handler pattern (copy into every mod):
'
'      Public Sub AAM_MyMod_DoSomething()
'          On Error GoTo ErrHandler
'          ' ... business logic ...
'          Exit Sub
'      ErrHandler:
'          AAM_ErrLog_Write "MY_MOD", "AAM_MyMod_DoSomething", _
'                           Err.Number, Err.Description, "ERROR", _
'                           "CallerFunction>DoSomething"
'      End Sub
'
'  Informational log (no error):
'      AAM_ErrLog_Info "GATEKEEPER", "AAM_GK_Login", "User 'jsmith' authenticated."
'
'  Warning:
'      AAM_ErrLog_Warning "AUTO_BACKUP", "AAM_AB_Run", "Destination unreachable."
'
'  Critical (bypasses MIN_SEVERITY filter):
'      AAM_ErrLog_Critical "LICENSE_LOCK", "AAM_LL_Validate", _
'                           Err.Number, Err.Description, "ValidateSig>ParsePayload"
'
'  Read recent errors from ring buffer (no table hit):
'      Dim aRecs() As AAM_ErrorRecord
'      aRecs = AAM_ErrLog_GetRecent(10)
'
'  Purge old rows manually:
'      AAM_ErrLog_PurgeOld 30
'
'  Dump table to Immediate Window:
'      AAM_ErrLog_DebugDump 20
' =============================================================================