Attribute VB_Name = "AAM_ReportAutomator"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_ReportAutomator.bas  |  AccessAdvancedMods  |  Mod #21
'  ModID      : REPORT_AUTO
'  Version    : 1.1
'  Tier       : 3 - Business
'  INIT_ORDER : 21
'  Depends On : EMAIL_ENGINE (runtime: AAM_Email_Enqueue / AAM_Email_SendQueued)
'               EXPORT_MASTER (runtime: AAM_Export_RunProfile / AAM_Export_GetProfile)
'
'  Changelog
'  ---------
'  1.1  AAM_Report_DeleteJob: AAM_Bootstrap_RefreshCacheEntry was called
'       with 3 of its 4 required arguments (bEncrypted omitted). This is a
'       COMPILE-time error, so the whole VBA project failed to compile and
'       AAM_Bootstrap_CallInitialize could not dispatch via Application.Run
'       to ANY mod above INIT_ORDER 6. Presented as mods #7-#23 silently
'       not existing. Fixed by passing False explicitly on both calls.
'  1.0  Initial release.
'
'  Purpose
'  -------
'  Scheduling and delivery orchestration over two already-verified engines.
'  This mod produces no output of its own: a job names an Export Master
'  profile, a schedule, and a set of recipients. When the job is due,
'  Report Automator asks Export Master for the file and hands the path to
'  Email Engine as an attachment.
'
'  Dry-run preview (AAM_Report_DryRun) resolves the whole job - profile,
'  schedule, recipients, expanded subject/body - and reports exactly what
'  would happen, without touching the export engine or the mail queue.
'
'  NO NEW TABLE: jobs and per-job run state live in AAM_tbl_FrameworkConfig.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  -----------------------------------------
'  ModName = "REPORT_AUTO"  own settings (IS_ENABLED, RUN_ON_STARTUP, ...)
'  ModName = "RPT_JOBS"     one row per job definition
'    ConfigKey   = <JOBNAME>
'    ConfigValue = pipe-delimited KEY=VALUE tokens (same convention as
'                  EXP_PROFILES / OSR_TARGETS):
'      PROFILE=<export profile name>      (required)
'      TO=<addr;addr;...>                 (required, semicolon-delimited)
'      CC=<addr;addr;...>                 (optional)
'      SUBJECT=<text, macros allowed>     (optional)
'      BODY=<text, macros allowed>        (optional)
'      HTML=1|0                           (optional, default 0)
'      FREQ_HOURS=<n>                     (optional, default DEFAULT_FREQ_HOURS)
'                                          0 or less = manual only, never due
'      DAYS=<1..7 csv>                    (optional, 1=Sunday .. 7=Saturday)
'      HOUR=<0..23>                       (optional, earliest hour of day)
'      FOLDER=<output folder override>    (optional, passed to Export Master)
'      ROLE=<required role>               (optional, default ANY)
'      ENABLED=1|0                        (optional, default 1)
'
'  ModName = "RPT_STATE"    one row per job, run state only
'    ConfigKey   = <JOBNAME>
'    ConfigValue = LAST_RUN=<date serial>|LAST_RESULT=<code>|LAST_FILE=<path>|RUNS=<n>
'  State is kept in its own namespace so a run never rewrites the job
'  definition - job specs stay stable and portable.
'
'  Subject / body macros
'  ---------------------
'  {JOB} {PROFILE} {DATE} {TIME} {DATETIME} {FILE} {USER}
'
'  Public API
'  ----------
'  AAM_Initialize_REPORT_AUTO()
'  AAM_Report_SetJob(sJobName, sJobSpec)          As Boolean
'  AAM_Report_GetJob(sJobName)                    As String
'  AAM_Report_DeleteJob(sJobName)                 As Boolean
'  AAM_Report_ListJobs()                          As String  (CSV of job names)
'  AAM_Report_SetJobEnabled(sJobName, bEnabled)   As Boolean
'  AAM_Report_IsDue(sJobName)                     As Boolean
'  AAM_Report_DryRun(sJobName)                    As String  (multi-line preview)
'  AAM_Report_RunJob(sJobName, [bForce])          As Boolean
'  AAM_Report_RunDue()                            As Long    (jobs actually run)
'  AAM_Report_GetJobState(sJobName)               As String
'  AAM_Report_ResetJob(sJobName)                  As Boolean
'  AAM_Report_GetStatus()                         As String
'  AAM_Report_HookForm(frm)
'  AAM_ReportAuto_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_Report_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - Date serials stored locale-invariantly via Trim(Str(CDbl(Now()))) and
'    read back with Val(), matching AAM_AutoBackup.
'  - LAST_RUN is stamped BEFORE the export is attempted, not after. A job
'    that fails therefore waits out its full interval instead of re-firing
'    on every sweep - this is the deliberate fix for the over-firing class
'    of scheduling bug parked against Auto-Backup (Guide Section 10.5).
'  - FREQ_HOURS <= 0 means manual-only. There is no "every startup" magic
'    value; startup sweeps are governed solely by RUN_ON_STARTUP.
'  - RunDue reads all job names into an array before running anything,
'    because running a job writes back to AAM_tbl_FrameworkConfig and an
'    open recordset over the same table must not be live during the write.
'  - Recordsets are dbOpenSnapshot (4), read-only; deletes go through
'    db.Execute, so no dbSeeChanges / Error 3001 exposure.
'  - Nullable config reads use explicit If/Else, never IIf (IIf evaluates
'    both branches eagerly).
'  - Gatekeeper role gate is soft-optional: with no authenticated session
'    the gate fails open, consistent with MAINT_LOCK / AESTHETIC_ENG.
'  - Init sub does not read its own IS_ENABLED key; Bootstrap owns that gate.
' =============================================================================

Private Const RA_MOD_ID     As String = "REPORT_AUTO"
Private Const RA_MOD_FILE   As String = "AAM_ReportAutomator"
Private Const RA_VERSION    As String = "1.1"
Private Const RA_JOBS_NS    As String = "RPT_JOBS"
Private Const RA_STATE_NS   As String = "RPT_STATE"

Private Const RA_KEY_ENABLED   As String = "IS_ENABLED"
Private Const RA_KEY_STARTUP   As String = "RUN_ON_STARTUP"
Private Const RA_KEY_MAXJOBS   As String = "MAX_JOBS"
Private Const RA_KEY_FREQ      As String = "DEFAULT_FREQ_HOURS"
Private Const RA_KEY_SUBJPFX   As String = "SUBJECT_PREFIX"
Private Const RA_KEY_SUBJECT   As String = "DEFAULT_SUBJECT"
Private Const RA_KEY_BODY      As String = "DEFAULT_BODY"
Private Const RA_KEY_SENDNOW   As String = "SEND_AFTER_ENQUEUE"
Private Const RA_KEY_NOTIFY    As String = "NOTIFY_ON_FAIL"
Private Const RA_KEY_AUDIT     As String = "LOG_TO_AUDIT"
Private Const RA_KEY_LASTSWEEP As String = "LAST_SWEEP_ON"
Private Const RA_KEY_LASTJOB   As String = "LAST_JOB"
Private Const RA_KEY_LASTSTAT  As String = "LAST_STATUS"

Private Const RA_DEF_SUBJECT As String = "{JOB} - {DATE}"
Private Const RA_DEF_BODY    As String = "Automated report {JOB} generated {DATETIME}. File attached."

Private m_bInitialised As Boolean


' =============================================================================
'  SECTION 1 - INITIALIZATION
' =============================================================================

' M21-S001: AAM_Initialize_REPORT_AUTO
Public Sub AAM_Initialize_REPORT_AUTO()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_ENABLED, "True", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_STARTUP, "False", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_MAXJOBS, "50", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_FREQ, "24", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_SUBJPFX, "", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_SUBJECT, RA_DEF_SUBJECT, False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_BODY, RA_DEF_BODY, False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_SENDNOW, "True", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_NOTIFY, "True", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_AUDIT, "False", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_LASTSWEEP, "", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_LASTJOB, "", False
    AAM_Bootstrap_UpsertConfig RA_MOD_ID, RA_KEY_LASTSTAT, "IDLE", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep RA_MOD_ID, "Initialize", _
        "REPORT_AUTO v" & RA_VERSION & " ready."

    If RA_BoolConfig(RA_KEY_STARTUP, False) Then
        AAM_Report_RunDue
    End If
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Initialize_REPORT_AUTO", _
        Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 - PRIVATE HELPERS
' =============================================================================

' M21-F001: RA_IsEnabled
Private Function RA_IsEnabled() As Boolean
    RA_IsEnabled = (UCase(Trim(AAM_Bootstrap_GetConfig(RA_MOD_ID, RA_KEY_ENABLED))) = "TRUE")
End Function

' M21-F002: RA_Ready
Private Function RA_Ready() As Boolean
    RA_Ready = False
    If Not m_bInitialised Then Exit Function
    If Not RA_IsEnabled() Then Exit Function
    RA_Ready = True
End Function

' M21-F003: RA_StrConfig
Private Function RA_StrConfig(ByVal sKey As String, ByVal sDefault As String) As String
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(RA_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        RA_StrConfig = sDefault
    Else
        RA_StrConfig = sVal
    End If
End Function

' M21-F004: RA_LngConfig
Private Function RA_LngConfig(ByVal sKey As String, ByVal lDefault As Long) As Long
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(RA_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        RA_LngConfig = lDefault
    ElseIf Not IsNumeric(sVal) Then
        RA_LngConfig = lDefault
    Else
        RA_LngConfig = CLng(Val(sVal))
    End If
End Function

' M21-F005: RA_BoolConfig
Private Function RA_BoolConfig(ByVal sKey As String, ByVal bDefault As Boolean) As Boolean
    Dim sVal As String
    sVal = UCase(Trim(AAM_Bootstrap_GetConfig(RA_MOD_ID, sKey)))
    If sVal = "TRUE" Or sVal = "1" Then
        RA_BoolConfig = True
    ElseIf sVal = "FALSE" Or sVal = "0" Then
        RA_BoolConfig = False
    Else
        RA_BoolConfig = bDefault
    End If
End Function

' M21-F006: RA_Token
'  Pulls a KEY=VALUE token out of a pipe-delimited spec string.
Private Function RA_Token(ByVal sSpec As String, ByVal sKey As String, _
                          ByVal sDefault As String) As String
    Dim aTok() As String
    Dim i      As Long
    Dim nPos   As Long
    Dim sTok   As String

    RA_Token = sDefault
    If Len(sSpec) = 0 Then Exit Function

    aTok = Split(sSpec, "|")
    For i = 0 To UBound(aTok)
        sTok = Trim(aTok(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sKey) Then
                RA_Token = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' M21-F007: RA_TokenBool
Private Function RA_TokenBool(ByVal sSpec As String, ByVal sKey As String, _
                              ByVal bDefault As Boolean) As Boolean
    Dim sVal As String
    sVal = UCase(Trim(RA_Token(sSpec, sKey, "")))
    If sVal = "1" Or sVal = "TRUE" Or sVal = "YES" Then
        RA_TokenBool = True
    ElseIf sVal = "0" Or sVal = "FALSE" Or sVal = "NO" Then
        RA_TokenBool = False
    Else
        RA_TokenBool = bDefault
    End If
End Function

' M21-F008: RA_NormName
Private Function RA_NormName(ByVal sName As String) As String
    RA_NormName = UCase(Trim(sName))
End Function

' M21-F009: RA_GetState
Private Function RA_GetState(ByVal sJobName As String) As String
    RA_GetState = AAM_Bootstrap_GetConfig(RA_STATE_NS, RA_NormName(sJobName))
End Function

' M21-S002: RA_SetState
Private Sub RA_SetState(ByVal sJobName As String, ByVal sLastRunSerial As String, _
                        ByVal sResult As String, ByVal sFile As String, _
                        ByVal lRuns As Long)
    Dim sSpec As String
    sSpec = "LAST_RUN=" & sLastRunSerial & _
            "|LAST_RESULT=" & sResult & _
            "|LAST_FILE=" & sFile & _
            "|RUNS=" & CStr(lRuns)
    AAM_Bootstrap_WriteConfig RA_STATE_NS, RA_NormName(sJobName), sSpec, False
End Sub

' M21-F010: RA_RoleOK
'  Soft-optional Gatekeeper gate: with no authenticated session the gate
'  fails open, so scheduled/unattended runs are never blocked.
Private Function RA_RoleOK(ByVal sRequiredRole As String) As Boolean
    On Error GoTo Fail
    Dim sNeed As String
    Dim sHave As String

    RA_RoleOK = True
    sNeed = UCase(Trim(sRequiredRole))
    If Len(sNeed) = 0 Or sNeed = "ANY" Then Exit Function

    If Not AAM_Gatekeeper_IsInitialised() Then Exit Function
    If Not AAM_GK_IsAuthenticated() Then Exit Function

    sHave = UCase(Trim(AAM_GK_CurrentRole()))
    If sHave = "ADMIN" Then Exit Function
    RA_RoleOK = (sHave = sNeed)
    Exit Function
Fail:
    RA_RoleOK = True
End Function

' M21-F011: RA_Expand
'  Substitutes the subject/body macros.
Private Function RA_Expand(ByVal sText As String, ByVal sJobName As String, _
                           ByVal sProfile As String, ByVal sFile As String) As String
    Dim s As String
    s = sText
    s = Replace(s, "{JOB}", sJobName)
    s = Replace(s, "{PROFILE}", sProfile)
    s = Replace(s, "{DATE}", Format(Now(), "yyyy-mm-dd"))
    s = Replace(s, "{TIME}", Format(Now(), "hh:nn:ss"))
    s = Replace(s, "{DATETIME}", Format(Now(), "yyyy-mm-dd hh:nn:ss"))
    s = Replace(s, "{FILE}", sFile)
    s = Replace(s, "{USER}", RA_CurrentUser())
    RA_Expand = s
End Function

' M21-F012: RA_CurrentUser
Private Function RA_CurrentUser() As String
    On Error Resume Next
    Dim sUser As String
    sUser = ""
    If AAM_Gatekeeper_IsInitialised() Then
        If AAM_GK_IsAuthenticated() Then sUser = AAM_GK_CurrentUser()
    End If
    If Len(Trim(sUser)) = 0 Then sUser = Environ$("USERNAME")
    RA_CurrentUser = sUser
End Function

' M21-F013: RA_JobNames
'  Reads every job name into an array. Callers must snapshot the list this
'  way before running jobs, because a run writes back to the same table.
Private Function RA_JobNames(ByRef aOut() As String) As Long
    On Error GoTo Fail
    Dim db    As Object
    Dim rs    As Object
    Dim sql   As String
    Dim lCnt  As Long

    lCnt = 0
    ReDim aOut(0 To 0)

    sql = "SELECT ConfigKey FROM " & AAM_CONFIG_TABLE & _
          " WHERE ModName='" & RA_JOBS_NS & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 4)
    Do While Not rs.EOF
        ReDim Preserve aOut(0 To lCnt)
        aOut(lCnt) = Nz(rs!ConfigKey, "")
        lCnt = lCnt + 1
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Set db = Nothing

    RA_JobNames = lCnt
    Exit Function
Fail:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    AAM_ErrLog_Write RA_MOD_FILE, "RA_JobNames", Err.Number, Err.Description, "ERROR", ""
    RA_JobNames = 0
End Function

' M21-S003: RA_SetLast
Private Sub RA_SetLast(ByVal sJobName As String, ByVal sStatus As String)
    AAM_Bootstrap_WriteConfig RA_MOD_ID, RA_KEY_LASTJOB, sJobName, False
    AAM_Bootstrap_WriteConfig RA_MOD_ID, RA_KEY_LASTSTAT, sStatus, False
End Sub


' =============================================================================
'  SECTION 3 - JOB CRUD
' =============================================================================

' M21-F014: AAM_Report_SetJob
Public Function AAM_Report_SetJob(ByVal sJobName As String, _
                                  ByVal sJobSpec As String) As Boolean
    On Error GoTo Fail
    Dim sName  As String
    Dim aNames() As String
    Dim lCnt   As Long
    Dim lMax   As Long

    AAM_Report_SetJob = False
    If Not RA_Ready() Then Exit Function

    sName = RA_NormName(sJobName)
    If Len(sName) = 0 Then
        AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_SetJob", "Rejected - blank job name."
        Exit Function
    End If

    If Len(Trim(RA_Token(sJobSpec, "PROFILE", ""))) = 0 Then
        AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_SetJob", _
            "Rejected - job '" & sName & "' has no PROFILE token."
        Exit Function
    End If

    If Len(Trim(RA_Token(sJobSpec, "TO", ""))) = 0 Then
        AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_SetJob", _
            "Rejected - job '" & sName & "' has no TO token."
        Exit Function
    End If

    ' Cap only applies to genuinely new jobs; an edit of an existing job
    ' never trips MAX_JOBS.
    If Len(Trim(AAM_Bootstrap_GetConfig(RA_JOBS_NS, sName))) = 0 Then
        lMax = RA_LngConfig(RA_KEY_MAXJOBS, 50)
        lCnt = RA_JobNames(aNames)
        If lCnt >= lMax Then
            AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_SetJob", _
                "Rejected - MAX_JOBS (" & CStr(lMax) & ") reached."
            Exit Function
        End If
    End If

    AAM_Bootstrap_WriteConfig RA_JOBS_NS, sName, sJobSpec, False
    AAM_Report_SetJob = True
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_SetJob", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_SetJob = False
End Function

' M21-F015: AAM_Report_GetJob
Public Function AAM_Report_GetJob(ByVal sJobName As String) As String
    On Error GoTo Fail
    AAM_Report_GetJob = AAM_Bootstrap_GetConfig(RA_JOBS_NS, RA_NormName(sJobName))
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_GetJob", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_GetJob = ""
End Function

' M21-F016: AAM_Report_DeleteJob
Public Function AAM_Report_DeleteJob(ByVal sJobName As String) As Boolean
    On Error GoTo Fail
    Dim db    As Object
    Dim sName As String

    AAM_Report_DeleteJob = False
    If Not RA_Ready() Then Exit Function

    sName = RA_NormName(sJobName)
    If Len(sName) = 0 Then Exit Function

    Set db = CurrentDb()
    db.Execute "DELETE FROM " & AAM_CONFIG_TABLE & " WHERE ModName='" & RA_JOBS_NS & _
               "' AND ConfigKey='" & Replace(sName, "'", "''") & "'", 128
    db.Execute "DELETE FROM " & AAM_CONFIG_TABLE & " WHERE ModName='" & RA_STATE_NS & _
               "' AND ConfigKey='" & Replace(sName, "'", "''") & "'", 128
    Set db = Nothing

    AAM_Bootstrap_RefreshCacheEntry RA_JOBS_NS, sName, "", False
    AAM_Bootstrap_RefreshCacheEntry RA_STATE_NS, sName, "", False

    AAM_Report_DeleteJob = True
    Exit Function
Fail:
    Set db = Nothing
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_DeleteJob", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_DeleteJob = False
End Function

' M21-F017: AAM_Report_ListJobs
Public Function AAM_Report_ListJobs() As String
    On Error GoTo Fail
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sOut     As String

    lCnt = RA_JobNames(aNames)
    For i = 0 To lCnt - 1
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & aNames(i)
    Next i
    AAM_Report_ListJobs = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_ListJobs", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_ListJobs = ""
End Function

' M21-F018: AAM_Report_SetJobEnabled
Public Function AAM_Report_SetJobEnabled(ByVal sJobName As String, _
                                         ByVal bEnabled As Boolean) As Boolean
    On Error GoTo Fail
    Dim sSpec As String
    Dim aTok() As String
    Dim i      As Long
    Dim sOut   As String
    Dim sTok   As String
    Dim nPos   As Long
    Dim sFlag  As String

    AAM_Report_SetJobEnabled = False
    If Not RA_Ready() Then Exit Function

    sSpec = AAM_Report_GetJob(sJobName)
    If Len(sSpec) = 0 Then Exit Function

    If bEnabled Then
        sFlag = "1"
    Else
        sFlag = "0"
    End If

    aTok = Split(sSpec, "|")
    For i = 0 To UBound(aTok)
        sTok = Trim(aTok(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = "ENABLED" Then sTok = ""
        End If
        If Len(sTok) > 0 Then
            If Len(sOut) > 0 Then sOut = sOut & "|"
            sOut = sOut & sTok
        End If
    Next i
    If Len(sOut) > 0 Then sOut = sOut & "|"
    sOut = sOut & "ENABLED=" & sFlag

    AAM_Bootstrap_WriteConfig RA_JOBS_NS, RA_NormName(sJobName), sOut, False
    AAM_Report_SetJobEnabled = True
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_SetJobEnabled", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_SetJobEnabled = False
End Function


' =============================================================================
'  SECTION 4 - SCHEDULING
' =============================================================================

' M21-F019: AAM_Report_IsDue
'  A job is due when: it exists, it is enabled, FREQ_HOURS > 0, the elapsed
'  hours since LAST_RUN meet or exceed FREQ_HOURS, today's weekday is in
'  DAYS (when DAYS is present), and the current hour is at or past HOUR
'  (when HOUR is present).
Public Function AAM_Report_IsDue(ByVal sJobName As String) As Boolean
    On Error GoTo Fail
    Dim sSpec  As String
    Dim sState As String
    Dim dFreq  As Double
    Dim dLast  As Double
    Dim sLast  As String
    Dim sDays  As String
    Dim sHour  As String
    Dim lToday As Long

    AAM_Report_IsDue = False
    If Not RA_Ready() Then Exit Function

    sSpec = AAM_Report_GetJob(sJobName)
    If Len(sSpec) = 0 Then Exit Function
    If Not RA_TokenBool(sSpec, "ENABLED", True) Then Exit Function

    dFreq = Val(RA_Token(sSpec, "FREQ_HOURS", CStr(RA_LngConfig(RA_KEY_FREQ, 24))))
    If dFreq <= 0 Then Exit Function          ' manual-only job

    sDays = Trim(RA_Token(sSpec, "DAYS", ""))
    If Len(sDays) > 0 Then
        lToday = Weekday(Now(), vbSunday)
        If InStr(1, "," & Replace(sDays, " ", "") & ",", "," & CStr(lToday) & ",", _
                 vbBinaryCompare) = 0 Then
            Exit Function
        End If
    End If

    sHour = Trim(RA_Token(sSpec, "HOUR", ""))
    If Len(sHour) > 0 Then
        If IsNumeric(sHour) Then
            If Hour(Now()) < CLng(Val(sHour)) Then Exit Function
        End If
    End If

    sState = RA_GetState(sJobName)
    sLast = Trim(RA_Token(sState, "LAST_RUN", ""))
    If Len(sLast) = 0 Then
        AAM_Report_IsDue = True               ' never run
        Exit Function
    End If

    dLast = Val(sLast)
    If dLast <= 0 Then
        AAM_Report_IsDue = True
        Exit Function
    End If

    AAM_Report_IsDue = (((CDbl(Now()) - dLast) * 24#) >= dFreq)
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_IsDue", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_IsDue = False                  ' on doubt, do not fire
End Function


' =============================================================================
'  SECTION 5 - DRY RUN
' =============================================================================

' M21-F020: AAM_Report_DryRun
'  Resolves the job completely and reports what a real run would do.
'  Touches neither Export Master nor the mail queue.
Public Function AAM_Report_DryRun(ByVal sJobName As String) As String
    On Error GoTo Fail
    Dim sSpec    As String
    Dim sState   As String
    Dim sProfile As String
    Dim sExpSpec As String
    Dim sTo      As String
    Dim sCC      As String
    Dim sRole    As String
    Dim sLast    As String
    Dim dLast    As Double
    Dim sb       As String
    Dim sName    As String

    sName = RA_NormName(sJobName)
    sb = "=== REPORT_AUTO DRY RUN: " & sName & " ===" & vbCrLf

    If Not m_bInitialised Then
        AAM_Report_DryRun = sb & "BLOCKED: module not initialised." & vbCrLf
        Exit Function
    End If
    If Not RA_IsEnabled() Then
        AAM_Report_DryRun = sb & "BLOCKED: REPORT_AUTO IS_ENABLED is False." & vbCrLf
        Exit Function
    End If

    sSpec = AAM_Report_GetJob(sName)
    If Len(sSpec) = 0 Then
        AAM_Report_DryRun = sb & "BLOCKED: no such job." & vbCrLf
        Exit Function
    End If

    sProfile = Trim(RA_Token(sSpec, "PROFILE", ""))
    sTo = Trim(RA_Token(sSpec, "TO", ""))
    sCC = Trim(RA_Token(sSpec, "CC", ""))
    sRole = Trim(RA_Token(sSpec, "ROLE", "ANY"))
    sState = RA_GetState(sName)

    sb = sb & "Spec         : " & sSpec & vbCrLf
    sb = sb & "Job enabled  : " & CStr(RA_TokenBool(sSpec, "ENABLED", True)) & vbCrLf
    sb = sb & "Export profile: " & sProfile & vbCrLf

    sExpSpec = ""
    On Error Resume Next
    sExpSpec = AAM_Export_GetProfile(sProfile)
    On Error GoTo Fail

    If Len(Trim(sExpSpec)) = 0 Then
        sb = sb & "  -> WARNING: profile not found in EXP_PROFILES." & vbCrLf
    Else
        sb = sb & "  -> resolves to: " & sExpSpec & vbCrLf
    End If

    sb = sb & "Recipients   : " & sTo & vbCrLf
    If Len(sCC) > 0 Then sb = sb & "CC           : " & sCC & vbCrLf
    sb = sb & "Subject      : " & _
        RA_Expand(RA_StrConfig(RA_KEY_SUBJPFX, "") & _
                  RA_Token(sSpec, "SUBJECT", RA_StrConfig(RA_KEY_SUBJECT, RA_DEF_SUBJECT)), _
                  sName, sProfile, "<pending>") & vbCrLf
    sb = sb & "Body         : " & _
        RA_Expand(RA_Token(sSpec, "BODY", RA_StrConfig(RA_KEY_BODY, RA_DEF_BODY)), _
                  sName, sProfile, "<pending>") & vbCrLf
    sb = sb & "HTML body    : " & CStr(RA_TokenBool(sSpec, "HTML", False)) & vbCrLf
    sb = sb & "Folder ovr   : " & RA_Token(sSpec, "FOLDER", "(module default)") & vbCrLf
    sb = sb & "Required role: " & sRole & " (gate passes: " & CStr(RA_RoleOK(sRole)) & ")" & vbCrLf
    sb = sb & "Frequency    : " & RA_Token(sSpec, "FREQ_HOURS", _
                                  CStr(RA_LngConfig(RA_KEY_FREQ, 24))) & " hour(s)" & vbCrLf
    sb = sb & "Days filter  : " & RA_Token(sSpec, "DAYS", "(any)") & vbCrLf
    sb = sb & "Hour gate    : " & RA_Token(sSpec, "HOUR", "(none)") & vbCrLf

    sLast = Trim(RA_Token(sState, "LAST_RUN", ""))
    If Len(sLast) = 0 Then
        sb = sb & "Last run     : never" & vbCrLf
    Else
        dLast = Val(sLast)
        If dLast > 0 Then
            sb = sb & "Last run     : " & Format(CDate(dLast), "yyyy-mm-dd hh:nn:ss") & vbCrLf
        Else
            sb = sb & "Last run     : never" & vbCrLf
        End If
    End If
    sb = sb & "Last result  : " & RA_Token(sState, "LAST_RESULT", "(none)") & vbCrLf
    sb = sb & "Last file    : " & RA_Token(sState, "LAST_FILE", "(none)") & vbCrLf
    sb = sb & "Total runs   : " & RA_Token(sState, "RUNS", "0") & vbCrLf
    sb = sb & "Due now      : " & CStr(AAM_Report_IsDue(sName)) & vbCrLf
    sb = sb & "Send on run  : " & CStr(RA_BoolConfig(RA_KEY_SENDNOW, True)) & vbCrLf
    sb = sb & "NOTHING WAS EXPORTED OR QUEUED." & vbCrLf
    sb = sb & "======================================="

    AAM_Report_DryRun = sb
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_DryRun", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_DryRun = sb & "ERROR " & CStr(Err.Number) & ": " & Err.Description
End Function


' =============================================================================
'  SECTION 6 - EXECUTION
' =============================================================================

' M21-F021: AAM_Report_RunJob
'  bForce skips only the schedule test; the enabled and role gates still apply.
Public Function AAM_Report_RunJob(ByVal sJobName As String, _
                                  Optional ByVal bForce As Boolean = False) As Boolean
    On Error GoTo Fail
    Dim sName    As String
    Dim sSpec    As String
    Dim sState   As String
    Dim sProfile As String
    Dim sFolder  As String
    Dim sTo      As String
    Dim sCC      As String
    Dim sSubject As String
    Dim sBody    As String
    Dim bHtml    As Boolean
    Dim sFile    As String
    Dim lRuns    As Long
    Dim sStamp   As String

    AAM_Report_RunJob = False
    If Not RA_Ready() Then Exit Function

    sName = RA_NormName(sJobName)
    sSpec = AAM_Report_GetJob(sName)
    If Len(sSpec) = 0 Then
        AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_RunJob", "No such job: " & sName
        Exit Function
    End If

    If Not RA_TokenBool(sSpec, "ENABLED", True) Then Exit Function

    If Not RA_RoleOK(Trim(RA_Token(sSpec, "ROLE", "ANY"))) Then
        AAM_ErrLog_Warning RA_MOD_FILE, "AAM_Report_RunJob", _
            "Role denied for job: " & sName
        RA_SetLast sName, "DENIED"
        Exit Function
    End If

    If Not bForce Then
        If Not AAM_Report_IsDue(sName) Then Exit Function
    End If

    sState = RA_GetState(sName)
    lRuns = CLng(Val(RA_Token(sState, "RUNS", "0"))) + 1

    ' Stamp the attempt BEFORE doing the work. A failed run then waits out
    ' its full interval instead of re-firing on every sweep.
    sStamp = Trim(Str(CDbl(Now())))
    RA_SetState sName, sStamp, "RUNNING", RA_Token(sState, "LAST_FILE", ""), lRuns

    sProfile = Trim(RA_Token(sSpec, "PROFILE", ""))
    sFolder = Trim(RA_Token(sSpec, "FOLDER", ""))

    If Len(sFolder) > 0 Then
        sFile = AAM_Export_RunProfile(sProfile, sFolder)
    Else
        sFile = AAM_Export_RunProfile(sProfile)
    End If

    If Len(Trim(sFile)) = 0 Then
        RA_SetState sName, sStamp, "FAIL_EXPORT", "", lRuns
        RA_SetLast sName, "FAIL_EXPORT"
        AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_RunJob", 0, _
            "Export returned no file for job '" & sName & "' (profile: " & sProfile & ").", _
            "ERROR", ""
        RA_NotifyFailure sName, "Export step produced no file."
        Exit Function
    End If

    sTo = Trim(RA_Token(sSpec, "TO", ""))
    sCC = Trim(RA_Token(sSpec, "CC", ""))
    bHtml = RA_TokenBool(sSpec, "HTML", False)

    sSubject = RA_Expand(RA_StrConfig(RA_KEY_SUBJPFX, "") & _
        RA_Token(sSpec, "SUBJECT", RA_StrConfig(RA_KEY_SUBJECT, RA_DEF_SUBJECT)), _
        sName, sProfile, sFile)

    sBody = RA_Expand(RA_Token(sSpec, "BODY", RA_StrConfig(RA_KEY_BODY, RA_DEF_BODY)), _
        sName, sProfile, sFile)

    If Not AAM_Email_Enqueue(sTo, sSubject, sBody, sCC, bHtml, sFile) Then
        RA_SetState sName, sStamp, "FAIL_ENQUEUE", sFile, lRuns
        RA_SetLast sName, "FAIL_ENQUEUE"
        AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_RunJob", 0, _
            "Email Engine rejected the message for job '" & sName & "'.", "ERROR", ""
        RA_NotifyFailure sName, "File exported but the message was rejected by Email Engine."
        Exit Function
    End If

    If RA_BoolConfig(RA_KEY_SENDNOW, True) Then AAM_Email_SendQueued

    RA_SetState sName, sStamp, "OK", sFile, lRuns
    RA_SetLast sName, "OK"

    If RA_BoolConfig(RA_KEY_AUDIT, False) Then
        On Error Resume Next
        AAM_Audit_LogSimple "REPORT_RUN", _
            "Job=" & sName & "; Profile=" & sProfile & "; File=" & sFile & "; To=" & sTo
        On Error GoTo Fail
    End If

    AAM_Report_RunJob = True
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_RunJob", Err.Number, Err.Description, "ERROR", ""
    RA_SetLast sJobName, "ERROR"
    AAM_Report_RunJob = False
End Function

' M21-S004: RA_NotifyFailure
Private Sub RA_NotifyFailure(ByVal sJobName As String, ByVal sReason As String)
    On Error Resume Next
    If Not RA_BoolConfig(RA_KEY_NOTIFY, True) Then Exit Sub
    If Not AAM_NotifyMe_IsInitialised() Then Exit Sub
    AAM_Notify_Create "Scheduled report failed: " & sJobName, sReason, "HIGH"
End Sub

' M21-F022: AAM_Report_RunDue
'  Sweeps every job and runs the due ones. Returns the number actually run.
Public Function AAM_Report_RunDue() As Long
    On Error GoTo Fail
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim lRan     As Long

    AAM_Report_RunDue = 0
    If Not RA_Ready() Then Exit Function

    lCnt = RA_JobNames(aNames)          ' snapshot first - runs write to this table
    lRan = 0
    For i = 0 To lCnt - 1
        If Len(Trim(aNames(i))) > 0 Then
            If AAM_Report_IsDue(aNames(i)) Then
                If AAM_Report_RunJob(aNames(i), False) Then lRan = lRan + 1
            End If
        End If
    Next i

    AAM_Bootstrap_WriteConfig RA_MOD_ID, RA_KEY_LASTSWEEP, _
        Format(Now(), "yyyy-mm-dd hh:nn:ss"), False

    AAM_Bootstrap_LogStep RA_MOD_ID, "AAM_Report_RunDue", _
        "Sweep complete - " & CStr(lRan) & " of " & CStr(lCnt) & " job(s) run."

    AAM_Report_RunDue = lRan
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_RunDue", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_RunDue = 0
End Function

' M21-F023: AAM_Report_ResetJob
'  Clears run state so the job is treated as never run.
Public Function AAM_Report_ResetJob(ByVal sJobName As String) As Boolean
    On Error GoTo Fail
    AAM_Report_ResetJob = False
    If Not RA_Ready() Then Exit Function
    If Len(AAM_Report_GetJob(sJobName)) = 0 Then Exit Function

    RA_SetState sJobName, "", "RESET", "", 0
    AAM_Report_ResetJob = True
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_ResetJob", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_ResetJob = False
End Function


' =============================================================================
'  SECTION 7 - FORM HOOK
' =============================================================================

' M21-S005: AAM_Report_HookForm
'  Call from a switchboard/startup form's Open or Timer event:
'      Private Sub Form_Open(Cancel As Integer)
'          AAM_Report_HookForm Me
'      End Sub
'  Runs the due sweep. Never cancels the form and never raises to the caller.
Public Sub AAM_Report_HookForm(ByVal frm As Object)
    On Error Resume Next
    If frm Is Nothing Then Exit Sub
    If Not RA_Ready() Then Exit Sub
    AAM_Report_RunDue
End Sub


' =============================================================================
'  SECTION 8 - STATUS / LIFECYCLE / DIAGNOSTICS
' =============================================================================

' M21-F024: AAM_Report_GetJobState
Public Function AAM_Report_GetJobState(ByVal sJobName As String) As String
    On Error GoTo Fail
    AAM_Report_GetJobState = RA_GetState(sJobName)
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_GetJobState", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_GetJobState = ""
End Function

' M21-F025: AAM_Report_GetStatus
Public Function AAM_Report_GetStatus() As String
    On Error GoTo Fail
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim lDue     As Long

    lCnt = RA_JobNames(aNames)
    For i = 0 To lCnt - 1
        If AAM_Report_IsDue(aNames(i)) Then lDue = lDue + 1
    Next i

    AAM_Report_GetStatus = "REPORT_AUTO v" & RA_VERSION & _
        " - jobs: " & CStr(lCnt) & _
        ", due now: " & CStr(lDue) & _
        ", last job: " & RA_StrConfig(RA_KEY_LASTJOB, "(none)") & _
        ", last status: " & RA_StrConfig(RA_KEY_LASTSTAT, "IDLE") & _
        ", last sweep: " & RA_StrConfig(RA_KEY_LASTSWEEP, "(never)")
    Exit Function
Fail:
    AAM_ErrLog_Write RA_MOD_FILE, "AAM_Report_GetStatus", Err.Number, Err.Description, "ERROR", ""
    AAM_Report_GetStatus = "REPORT_AUTO v" & RA_VERSION & " - status unavailable"
End Function

' M21-F026: AAM_ReportAuto_IsEnabled
Public Function AAM_ReportAuto_IsEnabled() As Boolean
    AAM_ReportAuto_IsEnabled = RA_IsEnabled()
End Function

' M21-F027: AAM_ReportAuto_IsInitialised
Public Function AAM_ReportAuto_IsInitialised() As Boolean
    AAM_ReportAuto_IsInitialised = m_bInitialised
End Function

' M21-F028: AAM_ReportAuto_GetVersion
Public Function AAM_ReportAuto_GetVersion() As String
    AAM_ReportAuto_GetVersion = RA_VERSION
End Function

' M21-S006: AAM_Report_DebugDump
Public Sub AAM_Report_DebugDump()
    On Error Resume Next
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sSpec    As String

    Debug.Print "=== REPORT_AUTO DEBUG DUMP ==="
    Debug.Print "Version       : " & RA_VERSION
    Debug.Print "Initialised   : " & m_bInitialised
    Debug.Print "IS_ENABLED    : " & RA_IsEnabled()
    Debug.Print "RunOnStartup  : " & RA_BoolConfig(RA_KEY_STARTUP, False)
    Debug.Print "MaxJobs       : " & RA_LngConfig(RA_KEY_MAXJOBS, 50)
    Debug.Print "DefaultFreqHrs: " & RA_LngConfig(RA_KEY_FREQ, 24)
    Debug.Print "SubjectPrefix : [" & RA_StrConfig(RA_KEY_SUBJPFX, "") & "]"
    Debug.Print "SendAfterEnq  : " & RA_BoolConfig(RA_KEY_SENDNOW, True)
    Debug.Print "NotifyOnFail  : " & RA_BoolConfig(RA_KEY_NOTIFY, True)
    Debug.Print "LogToAudit    : " & RA_BoolConfig(RA_KEY_AUDIT, False)
    Debug.Print "Last sweep    : " & RA_StrConfig(RA_KEY_LASTSWEEP, "(never)")
    Debug.Print "--- Jobs ---"

    lCnt = RA_JobNames(aNames)
    If lCnt = 0 Then
        Debug.Print "  (none)"
    Else
        For i = 0 To lCnt - 1
            sSpec = AAM_Report_GetJob(aNames(i))
            Debug.Print "  " & aNames(i) & _
                "  due=" & AAM_Report_IsDue(aNames(i)) & _
                "  spec=" & sSpec
            Debug.Print "      state=" & RA_GetState(aNames(i))
        Next i
    End If
    Debug.Print "Status        : " & AAM_Report_GetStatus()
    Debug.Print "=============================="
End Sub
