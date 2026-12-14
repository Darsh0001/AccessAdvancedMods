Option Compare Binary
Option Explicit

' =============================================================================
'  M14: AAM_Heartbeat.bas  |  AccessAdvancedMods  |  Mod #14 - Silent Heartbeat
'  ModID      : HEARTBEAT
'  Version    : 1.0
'  Tier       : 3 - Business
'  INIT_ORDER : 14
'  Depends On : LICENSE_LOCK (soft-optional)
'
'  Purpose
'  -------
'  Background health + license ping in one HTTP call. Pings a configurable
'  endpoint on a schedule, reports the currently licensed tier (resolved by
'  Bootstrap), and tracks offline duration against a configurable grace
'  window (default 72h). Never blocks startup.
'
'  Single-table rule preserved: all state lives in AAM_tbl_FrameworkConfig
'  under ModName=HEARTBEAT. No new table.
'
'  Key config entries (AAM_tbl_FrameworkConfig, ModName=HEARTBEAT)
'  -----------------------------------------------------------------
'  ENDPOINT_URL     - heartbeat endpoint (blank = disabled no-op)
'  CLIENT_ID        - identifier sent with each ping
'  FREQ_HOURS       - ping interval (default 1)
'  HTTP_TIMEOUT_MS  - default 8000
'  GRACE_HOURS      - offline tolerance before EXPIRED (default 72)
'  LAST_PING        - locale-invariant serial (Str/Val pattern)
'  LAST_PING_DISP   - human-readable timestamp
'  LAST_RESULT      - PENDING | OK | FAIL
'  OFFLINE_SINCE    - serial of first consecutive failure; "" when online
'
'  Public API
'  ----------
'  AAM_Heartbeat_RunPing([bForce])       As Boolean
'  AAM_Heartbeat_IsDue()                 As Boolean
'  AAM_Heartbeat_GetStatus()             As String  (ONLINE|OFFLINE_GRACE|OFFLINE_EXPIRED|DISABLED)
'  AAM_Heartbeat_IsWithinGrace()         As Boolean
'  AAM_Heartbeat_HoursOffline()          As Double
'  AAM_Heartbeat_GetLicensedTier()       As Integer
'  AAM_Heartbeat_GetReport() / _DebugDump
'  AAM_Heartbeat_SetEndpointUrl/_SetClientId/_SetFrequency/_SetGraceHours/_SetTimeout
'  AAM_Heartbeat_HookForm(frm, [sCtlName])
'  AAM_Heartbeat_IsEnabled/_IsInitialised/_GetVersion
'
'  VBA / ACE notes
'  ---------------
'  - OFFLINE_SINCE is Nullable-in-spirit (blank string, not Null); never IIf
'    on date-serial comparisons - explicit If/Else only.
'  - Locale-invariant date serials (Str/Val), same pattern as Auto-Backup /
'    Version Control.
'  - Late-bound MSXML2.ServerXMLHTTP; no early binding, no registry use.
'
'  Import Order
'  ------------
'  AAM_Types > AAM_Crypto > AAM_Vault > AAM_Bootstrap > AAM_ErrorLogger >
'  AAM_DepDoctor > AAM_AutoBackup > AAM_VersionCtrl > [AAM_LicenseLock] >
'  AAM_Gatekeeper > AAM_Heartbeat  <- this file
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const HB_MOD     As String = "HEARTBEAT"
Private Const HB_VERSION As String = "1.0"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised As Boolean
Private m_IsEnabled   As Boolean


' =============================================================================
'  SECTION 1 - INITIALISATION
' =============================================================================

' M14-S001: AAM_Initialize_HEARTBEAT
' Called by Bootstrap at INIT_ORDER 14. Bootstrap only calls this sub when
' the mod is enabled in the REGISTRY - no self-gating on a local IS_ENABLED
' key.
Public Sub AAM_Initialize_HEARTBEAT()
    On Error GoTo ErrHandler

    m_IsEnabled = True

    AAM_Bootstrap_UpsertConfig HB_MOD, "VERSION", HB_VERSION, False
    AAM_Bootstrap_UpsertConfig HB_MOD, "ENDPOINT_URL", "", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "CLIENT_ID", "", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "FREQ_HOURS", "1", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "HTTP_TIMEOUT_MS", "8000", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "GRACE_HOURS", "72", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "LAST_PING", "", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "LAST_PING_DISP", "", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "LAST_RESULT", "PENDING", False
    AAM_Bootstrap_UpsertConfig HB_MOD, "OFFLINE_SINCE", "", False

    ' Never block startup - run only if due, swallow any failure.
    AAM_Heartbeat_RunPing False

    m_Initialised = True
    AAM_ErrLog_Info HB_MOD, "AAM_Initialize_HEARTBEAT", _
        "HEARTBEAT v" & HB_VERSION & " online. status=" & AAM_Heartbeat_GetStatus()
    Exit Sub

ErrHandler:
    m_Initialised = False
    AAM_ErrLog_Write HB_MOD, "AAM_Initialize_HEARTBEAT", _
        Err.Number, Err.Description, "CRITICAL"
End Sub


' =============================================================================
'  SECTION 2 - SCHEDULING + ENGINE
' =============================================================================

' M14-F001: AAM_Heartbeat_IsDue
Public Function AAM_Heartbeat_IsDue() As Boolean
    On Error GoTo ErrHandler

    If Not m_IsEnabled Then
        AAM_Heartbeat_IsDue = False
        Exit Function
    End If

    Dim dFreq As Double, sLast As String
    dFreq = Val(AAM_Bootstrap_GetConfig(HB_MOD, "FREQ_HOURS", "1"))
    sLast = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "LAST_PING", ""))

    If Len(sLast) = 0 Then
        AAM_Heartbeat_IsDue = True
        Exit Function
    End If
    If dFreq <= 0 Then
        AAM_Heartbeat_IsDue = True
        Exit Function
    End If

    AAM_Heartbeat_IsDue = (((CDbl(Now()) - Val(sLast)) * 24#) >= dFreq)
    Exit Function

ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_IsDue", Err.Number, Err.Description, "WARNING"
    AAM_Heartbeat_IsDue = False
End Function


' M14-F002: AAM_Heartbeat_RunPing
' Sends the heartbeat + license ping. bForce ignores the schedule. Returns
' True only on a confirmed HTTP 200; False on skip/disable/failure.
Public Function AAM_Heartbeat_RunPing(Optional ByVal bForce As Boolean = False) As Boolean
    On Error GoTo ErrHandler

    AAM_Heartbeat_RunPing = False

    If Not m_IsEnabled Then Exit Function
    If Not bForce Then
        If Not AAM_Heartbeat_IsDue() Then Exit Function
    End If

    Dim sUrl As String
    sUrl = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "ENDPOINT_URL", ""))
    If Len(sUrl) = 0 Then
        AAM_ErrLog_Warning HB_MOD, "AAM_Heartbeat_RunPing", _
            "ENDPOINT_URL is blank - heartbeat skipped."
        Exit Function
    End If

    Dim sClient As String, iTier As Integer, sFull As String
    sClient = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "CLIENT_ID", ""))
    iTier = AAM_Bootstrap_GetLicensedTier()

    sFull = sUrl & "?client=" & HB_UrlEncode(sClient) & _
            "&tier=" & CStr(iTier) & _
            "&ts=" & CStr(CDbl(Now()))

    If HB_Ping(sFull) Then
        HB_StampResult "OK"
        AAM_Bootstrap_WriteConfig HB_MOD, "OFFLINE_SINCE", "", False
        AAM_ErrLog_Info HB_MOD, "AAM_Heartbeat_RunPing", _
            "Heartbeat OK. client=" & sClient & ", tier=" & iTier
        AAM_Heartbeat_RunPing = True
    Else
        HB_RecordFailure
    End If
    Exit Function

ErrHandler:
    HB_RecordFailure
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_RunPing", Err.Number, Err.Description, "WARNING"
    AAM_Heartbeat_RunPing = False
End Function


' M14-S002: HB_RecordFailure (private)
' Stamps FAIL, sets OFFLINE_SINCE on the first consecutive failure only,
' and escalates the log severity once grace has been exceeded.
Private Sub HB_RecordFailure()
    On Error Resume Next
    HB_StampResult "FAIL"

    Dim sOfflineSince As String
    sOfflineSince = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "OFFLINE_SINCE", ""))
    If Len(sOfflineSince) = 0 Then
        AAM_Bootstrap_WriteConfig HB_MOD, "OFFLINE_SINCE", Trim(Str(CDbl(Now()))), False
    End If

    If AAM_Heartbeat_IsWithinGrace() Then
        AAM_ErrLog_Warning HB_MOD, "AAM_Heartbeat_RunPing", _
            "Heartbeat failed. Hours offline=" & Format(AAM_Heartbeat_HoursOffline(), "0.0")
    Else
        AAM_ErrLog_Critical HB_MOD, "AAM_Heartbeat_RunPing", 0, _
            "Heartbeat offline beyond grace window (" & _
            AAM_Bootstrap_GetConfig(HB_MOD, "GRACE_HOURS", "72") & "h). Hours offline=" & _
            Format(AAM_Heartbeat_HoursOffline(), "0.0")
    End If
End Sub


' M14-S003: HB_StampResult (private)
Private Sub HB_StampResult(ByVal sResult As String)
    On Error Resume Next
    AAM_Bootstrap_WriteConfig HB_MOD, "LAST_PING", Trim(Str(CDbl(Now()))), False
    AAM_Bootstrap_WriteConfig HB_MOD, "LAST_PING_DISP", Format(Now(), "yyyy-mm-dd hh:nn:ss"), False
    AAM_Bootstrap_WriteConfig HB_MOD, "LAST_RESULT", sResult, False
End Sub


' =============================================================================
'  SECTION 3 - TRANSPORT (late-bound)
' =============================================================================

' M14-F003: HB_Ping (private)
' HTTP GET via late-bound MSXML2.ServerXMLHTTP. True only on HTTP 200.
Private Function HB_Ping(ByVal sUrl As String) As Boolean
    On Error GoTo ErrHandler

    HB_Ping = False

    Dim lTo As Long
    lTo = CLng(Val(AAM_Bootstrap_GetConfig(HB_MOD, "HTTP_TIMEOUT_MS", "8000")))
    If lTo <= 0 Then lTo = 8000

    Dim oHttp As Object
    Set oHttp = CreateObject("MSXML2.ServerXMLHTTP")

    On Error Resume Next
    oHttp.SetOption 2, 2048          ' SXH_OPTION_SECURE_PROTOCOLS = TLS 1.2
    oHttp.setTimeouts lTo, lTo, lTo, lTo
    On Error GoTo ErrHandler

    oHttp.Open "GET", sUrl, False
    oHttp.send

    HB_Ping = (oHttp.Status = 200)
    If Not HB_Ping Then
        AAM_ErrLog_Warning HB_MOD, "HB_Ping", "HTTP " & oHttp.Status & " from " & sUrl
    End If

    Set oHttp = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write HB_MOD, "HB_Ping", Err.Number, Err.Description, "WARNING"
    Set oHttp = Nothing
    HB_Ping = False
End Function

' M14-F004: HB_UrlEncode (private)
' Minimal query-safe encoding - no external dependency.
Private Function HB_UrlEncode(ByVal s As String) As String
    Dim sOut As String
    sOut = s
    sOut = Replace(sOut, "%", "%25")
    sOut = Replace(sOut, " ", "%20")
    sOut = Replace(sOut, "&", "%26")
    sOut = Replace(sOut, "=", "%3D")
    sOut = Replace(sOut, "+", "%2B")
    sOut = Replace(sOut, "#", "%23")
    HB_UrlEncode = sOut
End Function


' =============================================================================
'  SECTION 4 - STATUS / GRACE WINDOW
' =============================================================================

' M14-F005: AAM_Heartbeat_HoursOffline
Public Function AAM_Heartbeat_HoursOffline() As Double
    On Error Resume Next
    Dim sSince As String
    sSince = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "OFFLINE_SINCE", ""))
    If Len(sSince) = 0 Then
        AAM_Heartbeat_HoursOffline = 0
    Else
        AAM_Heartbeat_HoursOffline = (CDbl(Now()) - Val(sSince)) * 24#
    End If
End Function


' M14-F006: AAM_Heartbeat_IsWithinGrace
Public Function AAM_Heartbeat_IsWithinGrace() As Boolean
    Dim sSince As String
    sSince = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "OFFLINE_SINCE", ""))
    If Len(sSince) = 0 Then
        AAM_Heartbeat_IsWithinGrace = True
        Exit Function
    End If

    Dim dGrace As Double
    dGrace = Val(AAM_Bootstrap_GetConfig(HB_MOD, "GRACE_HOURS", "72"))
    AAM_Heartbeat_IsWithinGrace = (AAM_Heartbeat_HoursOffline() < dGrace)
End Function


' M14-F007: AAM_Heartbeat_GetStatus
Public Function AAM_Heartbeat_GetStatus() As String
    If Not m_IsEnabled Then
        AAM_Heartbeat_GetStatus = "DISABLED"
        Exit Function
    End If

    Dim sSince As String
    sSince = Trim(AAM_Bootstrap_GetConfig(HB_MOD, "OFFLINE_SINCE", ""))
    If Len(sSince) = 0 Then
        AAM_Heartbeat_GetStatus = "ONLINE"
    ElseIf AAM_Heartbeat_IsWithinGrace() Then
        AAM_Heartbeat_GetStatus = "OFFLINE_GRACE"
    Else
        AAM_Heartbeat_GetStatus = "OFFLINE_EXPIRED"
    End If
End Function


' M14-F008: AAM_Heartbeat_GetLicensedTier
' Wraps Bootstrap's already-resolved, HMAC-verified tier - Heartbeat does
' not re-verify licenses itself.
Public Function AAM_Heartbeat_GetLicensedTier() As Integer
    AAM_Heartbeat_GetLicensedTier = AAM_Bootstrap_GetLicensedTier()
End Function


' =============================================================================
'  SECTION 5 - FORM HOOK
' =============================================================================

' M14-S004: AAM_Heartbeat_HookForm
' Call from Form_Open/Form_Load to reflect status on a label/textbox.
'
'   Private Sub Form_Load()
'       AAM_Heartbeat_HookForm Me, "lblHeartbeatStatus"
'   End Sub
Public Sub AAM_Heartbeat_HookForm(ByVal frm As Object, Optional ByVal sCtlName As String = "lblHeartbeatStatus")
    If Not m_IsEnabled Or Not m_Initialised Then Exit Sub
    On Error Resume Next
    frm.Controls(sCtlName).caption = "Status: " & AAM_Heartbeat_GetStatus()
    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 6 - REPORT / DEBUG
' =============================================================================

' M14-F009: AAM_Heartbeat_GetReport
Public Function AAM_Heartbeat_GetReport() As String
    On Error Resume Next
    Dim sb As String
    sb = "=== AAM Silent Heartbeat Report ===" & vbCrLf
    sb = sb & "Version      : " & HB_VERSION & vbCrLf
    sb = sb & "Enabled      : " & m_IsEnabled & vbCrLf
    sb = sb & "Endpoint     : " & AAM_Bootstrap_GetConfig(HB_MOD, "ENDPOINT_URL", "") & vbCrLf
    sb = sb & "Client ID    : " & AAM_Bootstrap_GetConfig(HB_MOD, "CLIENT_ID", "") & vbCrLf
    sb = sb & "Frequency    : every " & AAM_Bootstrap_GetConfig(HB_MOD, "FREQ_HOURS", "1") & " hour(s)" & vbCrLf
    sb = sb & "Grace window : " & AAM_Bootstrap_GetConfig(HB_MOD, "GRACE_HOURS", "72") & " hour(s)" & vbCrLf
    sb = sb & "Last ping    : " & AAM_Bootstrap_GetConfig(HB_MOD, "LAST_PING_DISP", "(never)") & vbCrLf
    sb = sb & "Last result  : " & AAM_Bootstrap_GetConfig(HB_MOD, "LAST_RESULT", "PENDING") & vbCrLf
    sb = sb & "Status       : " & AAM_Heartbeat_GetStatus() & vbCrLf
    sb = sb & "Hours offline: " & Format(AAM_Heartbeat_HoursOffline(), "0.0") & vbCrLf
    sb = sb & "Licensed tier: " & AAM_Heartbeat_GetLicensedTier() & vbCrLf
    sb = sb & "Due now      : " & AAM_Heartbeat_IsDue()
    AAM_Heartbeat_GetReport = sb
End Function


' M14-S005: AAM_Heartbeat_DebugDump
Public Sub AAM_Heartbeat_DebugDump()
    Debug.Print AAM_Heartbeat_GetReport()
End Sub


' =============================================================================
'  SECTION 7 - ADMIN SETTERS
' =============================================================================

' M14-S006: AAM_Heartbeat_SetEndpointUrl
Public Sub AAM_Heartbeat_SetEndpointUrl(ByVal sUrl As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig HB_MOD, "ENDPOINT_URL", Trim(sUrl), False
    Debug.Print "[AAM_Heartbeat] Endpoint set to: " & sUrl
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_SetEndpointUrl", Err.Number, Err.Description, "ERROR"
End Sub

' M14-S007: AAM_Heartbeat_SetClientId
Public Sub AAM_Heartbeat_SetClientId(ByVal sId As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig HB_MOD, "CLIENT_ID", Trim(sId), False
    Debug.Print "[AAM_Heartbeat] Client ID set to: " & sId
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_SetClientId", Err.Number, Err.Description, "ERROR"
End Sub

' M14-S008: AAM_Heartbeat_SetFrequency
Public Sub AAM_Heartbeat_SetFrequency(ByVal lHours As Long)
    On Error GoTo ErrHandler
    If lHours < 0 Then lHours = 0
    AAM_Bootstrap_WriteConfig HB_MOD, "FREQ_HOURS", CStr(lHours), False
    Debug.Print "[AAM_Heartbeat] Frequency set to every " & lHours & " hour(s)."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_SetFrequency", Err.Number, Err.Description, "ERROR"
End Sub

' M14-S009: AAM_Heartbeat_SetGraceHours
Public Sub AAM_Heartbeat_SetGraceHours(ByVal lHours As Long)
    On Error GoTo ErrHandler
    If lHours < 0 Then lHours = 0
    AAM_Bootstrap_WriteConfig HB_MOD, "GRACE_HOURS", CStr(lHours), False
    Debug.Print "[AAM_Heartbeat] Grace window set to " & lHours & " hour(s)."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_SetGraceHours", Err.Number, Err.Description, "ERROR"
End Sub

' M14-S010: AAM_Heartbeat_SetTimeout
Public Sub AAM_Heartbeat_SetTimeout(ByVal lMs As Long)
    On Error GoTo ErrHandler
    If lMs <= 0 Then lMs = 8000
    AAM_Bootstrap_WriteConfig HB_MOD, "HTTP_TIMEOUT_MS", CStr(lMs), False
    Debug.Print "[AAM_Heartbeat] Timeout set to " & lMs & " ms."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write HB_MOD, "AAM_Heartbeat_SetTimeout", Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 8 - STATE ACCESSORS  (standard mod surface)
' =============================================================================

' M14-F010: AAM_Heartbeat_IsEnabled
Public Function AAM_Heartbeat_IsEnabled() As Boolean
    AAM_Heartbeat_IsEnabled = m_IsEnabled
End Function

' M14-F011: AAM_Heartbeat_IsInitialised
Public Function AAM_Heartbeat_IsInitialised() As Boolean
    AAM_Heartbeat_IsInitialised = m_Initialised
End Function

' M14-F012: AAM_Heartbeat_GetVersion
Public Function AAM_Heartbeat_GetVersion() As String
    AAM_Heartbeat_GetVersion = HB_VERSION
End Function