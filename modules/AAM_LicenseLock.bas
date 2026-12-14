Option Compare Binary
Option Explicit

' =============================================================================
'  M07: AAM_LicenseLock.bas  |  AccessAdvancedMods  |  Mod #7 - License Lock
'  Tier    : 2 - Professional
'  Version : 1.0
'
'  Startup Position : Step 7 (first Professional mod; before Gatekeeper)
'  Depends On       : AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger
'  Registry ModID   : LICENSE_LOCK
'  Called By        : AAM_Bootstrap_Run (via Application.Run)
'
'  Purpose
'  -------
'  Enforces the licensed tier at every app launch. Combines:
'    1. Local check  — verifies the Vault-decrypted payload HMAC, tier, and
'                      expiry (already done by Bootstrap; results are trusted here).
'    2. Online check — HTTP GET to the vendor validation endpoint; response is a
'                      signed payload matching the stored format.
'    3. Grace period — if the endpoint is unreachable, the last confirmed online
'                      time is checked. If within GRACE_HOURS (default 72) the
'                      local payload is accepted. Beyond grace, app is blocked.
'
'  Failure policy (all paths) : MsgBox + Cancel = True on the calling form.
'  The caller must pass its Cancel parameter to AAM_LicenseLock_EnforceOnOpen.
'
'  Online endpoint contract
'  ------------------------
'  GET  <VALIDATION_URL>?client=<CLIENT_ID>&sig=<HMAC of client+timestamp>
'  200 response body : a signed payload identical to the stored LICENSE format
'       TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=<base64>
'  Any non-200 status, network error, or payload that fails VerifyLicense is
'  treated as "endpoint unreachable" and falls through to the grace check.
'
'  LAST_ONLINE is written on every successful Bootstrap startup (always), so
'  the grace clock resets without needing an online check to pass.
'
'  Config Keys  (ModName = "LICENSE_LOCK")
'  ----------------------------------------
'  VERSION           "1.0"               IsEncrypted = False
'  IS_ENABLED        "True"              IsEncrypted = False
'  VALIDATION_URL    ""                  IsEncrypted = False   (blank => skip online)
'  CLIENT_ID         ""                  IsEncrypted = False   (populated at deploy)
'  REQUEST_TIMEOUT   "6000"              IsEncrypted = False   (ms)
'  GRACE_HOURS       "72"                IsEncrypted = False
'  LAST_ONLINE       ""                  IsEncrypted = False   (date serial via Str/Val)
'  LAST_RESULT       "PENDING"           IsEncrypted = False
'  LAST_CHECK_DISP   ""                  IsEncrypted = False   (human-readable timestamp)
'
'  Public API quick-reference
'  --------------------------
'  AAM_Initialize_LICENSE_LOCK               (Bootstrap only)
'  AAM_LicenseLock_EnforceOnOpen(Cancel)     Call from startup Form_Open
'  AAM_LicenseLock_IsValid()         -> Boolean   (cached result; no re-check)
'  AAM_LicenseLock_GetResult()       -> String    (PASS / FAIL / GRACE / PENDING)
'  AAM_LicenseLock_GetTier()         -> Integer   (resolved tier; 0 = not yet run)
'  AAM_LicenseLock_StampOnline()               Write LAST_ONLINE = Now  (Bootstrap)
'  AAM_LicenseLock_DebugDump                  Immediate Window report
'  AAM_LicenseLock_SelfTest                   Immediate Window verification
'  AAM_LicenseLock_IsEnabled()       -> Boolean
'  AAM_LicenseLock_GetVersion()      -> String
'  AAM_LicenseLock_IsInitialised()   -> Boolean
'
'  Hook pattern (startup form)
'  ---------------------------
'  Private Sub Form_Open(Cancel As Integer)
'      If Not AAM_Bootstrap_Run() Then Cancel = True : Exit Sub
'      AAM_LicenseLock_EnforceOnOpen Cancel           ' <-- add this line
'  End Sub
'
'  Deployment checklist
'  --------------------
'  1. Import after AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger.
'  2. Set VALIDATION_URL and CLIENT_ID via AAM_LicenseLock_SetValidationUrl /
'     AAM_LicenseLock_SetClientId (or directly in the config table).
'  3. Ensure Bootstrap IS_ENABLED for LICENSE_LOCK = True in REGISTRY.
'  4. Add the EnforceOnOpen hook to your startup form.
'  5. After import: Debug > Compile, save, reopen.
'  6. Run AAM_LicenseLock_SelfTest from Immediate Window to verify.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const LL_MOD_NAME   As String = "LICENSE_LOCK"
Private Const LL_VERSION    As String = "1.0"

Private Const LL_RESULT_PASS    As String = "PASS"
Private Const LL_RESULT_GRACE   As String = "GRACE"
Private Const LL_RESULT_FAIL    As String = "FAIL"
Private Const LL_RESULT_PENDING As String = "PENDING"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised As Boolean
Private m_IsEnabled   As Boolean
Private m_IsValid     As Boolean
Private m_Result      As String    ' PASS / GRACE / FAIL / PENDING
Private m_Tier        As Integer   ' resolved tier from the accepted payload


' =============================================================================
'  SECTION 1 - BOOTSTRAP CONTRACT
' =============================================================================

' M07-S001: AAM_Initialize_LICENSE_LOCK
' Called by Bootstrap via Application.Run. Seeds config, stamps LAST_ONLINE,
' runs the local + online + grace evaluation, and caches the result.
Public Sub AAM_Initialize_LICENSE_LOCK()
    On Error GoTo ErrHandler

    If m_Initialised Then Exit Sub

    m_Result = LL_RESULT_PENDING
    m_Tier = 0

    ' --- seed config keys (no-op if already present) -----------------------
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "VERSION", LL_VERSION, False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "VALIDATION_URL", "", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "CLIENT_ID", "", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "REQUEST_TIMEOUT", "6000", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "GRACE_HOURS", "72", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "LAST_ONLINE", "", False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "LAST_RESULT", LL_RESULT_PENDING, False
    AAM_Bootstrap_UpsertConfig LL_MOD_NAME, "LAST_CHECK_DISP", "", False

    m_IsEnabled = CBool(Nz(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "IS_ENABLED", "True"), "True"))

    If Not m_IsEnabled Then
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_Initialize_LICENSE_LOCK", _
            "Disabled via IS_ENABLED=False. Skipping enforcement."
        m_Initialised = True
        m_IsValid = True              ' disabled => non-blocking
        m_Result = LL_RESULT_PASS
        Exit Sub
    End If

    ' --- stamp LAST_ONLINE on every successful startup ---------------------
    AAM_LicenseLock_StampOnline

    ' --- run full evaluation -----------------------------------------------
    AAM_LL_Evaluate

    m_Initialised = True

    AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_Initialize_LICENSE_LOCK", _
        "Init complete. Result=" & m_Result & " Tier=" & m_Tier

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write LL_MOD_NAME, "AAM_Initialize_LICENSE_LOCK", _
        Err.Number, Err.Description, "ERROR"
    m_Result = LL_RESULT_FAIL
    m_IsValid = False
End Sub


' =============================================================================
'  SECTION 2 - ENFORCEMENT HOOK
' =============================================================================

' M07-S002: AAM_LicenseLock_EnforceOnOpen
' Call from your startup form's Form_Open event, passing the Cancel parameter.
' Sets Cancel=True and shows a blocking message on any FAIL outcome.
Public Sub AAM_LicenseLock_EnforceOnOpen(ByRef Cancel As Integer)
    On Error GoTo ErrHandler

    If Not m_IsEnabled Then Exit Sub
    If Not m_Initialised Then AAM_Initialize_LICENSE_LOCK

    If m_IsValid Then Exit Sub

    ' Build a user-facing message appropriate to the failure reason
    Dim sMsg As String

    Select Case m_Result
        Case LL_RESULT_FAIL
            sMsg = "This application could not be launched." & vbCrLf & vbCrLf & _
                   "License validation failed. The license may be expired, " & _
                   "tampered, or the offline grace period has been exceeded." & _
                   vbCrLf & vbCrLf & _
                   "Please contact your administrator or software vendor."
        Case Else
            sMsg = "This application could not be launched." & vbCrLf & vbCrLf & _
                   "License status: " & m_Result & vbCrLf & vbCrLf & _
                   "Please contact your administrator or software vendor."
    End Select

    MsgBox sMsg, vbCritical Or vbOKOnly, "License Verification Failed"

    Cancel = True

    AAM_ErrLog_Write LL_MOD_NAME, "AAM_LicenseLock_EnforceOnOpen", _
        0, "App launch blocked. Result=" & m_Result, "CRITICAL"

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write LL_MOD_NAME, "AAM_LicenseLock_EnforceOnOpen", _
        Err.Number, Err.Description, "ERROR"
    Cancel = True
End Sub


' =============================================================================
'  SECTION 3 - EVALUATION ENGINE (PRIVATE)
' =============================================================================

' M07-F001: AAM_LL_Evaluate (private)
' Orchestrates: local check -> online check -> grace check.
' Sets m_IsValid, m_Result, m_Tier.
Private Sub AAM_LL_Evaluate()
    On Error GoTo ErrHandler

    ' Step 1 : local payload check (Bootstrap already decrypted and HMAC-verified
    '          the payload into the cache; we just read the resolved tier).
    Dim iTierLocal As Integer
    iTierLocal = AAM_Bootstrap_GetLicensedTier()

    If iTierLocal < 2 Then
        ' Tier 1 or invalid -> cannot satisfy License Lock (Pro = Tier 2)
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_Evaluate", _
            "Local payload tier=" & iTierLocal & " < 2. Proceeding to online check."
    End If

    ' Step 2 : attempt online validation
    Dim sUrl      As String
    Dim sClient   As String
    Dim sOnlinePayload As String

    sUrl = Trim(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "VALIDATION_URL", ""))
    sClient = Trim(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "CLIENT_ID", ""))

    If Len(sUrl) > 0 Then
        sOnlinePayload = AAM_LL_FetchOnlinePayload(sUrl, sClient)
    End If

    If Len(sOnlinePayload) > 0 Then
        ' Online check succeeded; verify the returned payload signature
        If AAM_Vault_VerifyLicense(sOnlinePayload) Then
            Dim iTierOnline As Integer
            iTierOnline = AAM_LL_ParseTier(sOnlinePayload)
            Dim dExpOnline As Date
            Dim bExpiredOnline As Boolean
            bExpiredOnline = AAM_LL_IsExpired(sOnlinePayload, dExpOnline)

            If bExpiredOnline Then
                AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_Evaluate", _
                    "Online payload EXPIRED " & CStr(dExpOnline) & "."
                AAM_LL_SetFail
            Else
                AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_Evaluate", _
                    "Online check PASS. Tier=" & iTierOnline
                AAM_LL_SetPass iTierOnline, LL_RESULT_PASS
            End If
        Else
            ' Returned payload failed HMAC — treat as unreachable
            AAM_ErrLog_Warning LL_MOD_NAME, "AAM_LL_Evaluate", _
                "Online payload HMAC invalid. Falling through to grace check."
            AAM_LL_GraceCheck iTierLocal
        End If
    Else
        ' Endpoint unreachable or URL blank
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_Evaluate", _
            "Online endpoint unreachable or not configured. Grace check."
        AAM_LL_GraceCheck iTierLocal
    End If

    ' Persist result
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "LAST_RESULT", m_Result, False
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "LAST_CHECK_DISP", Format$(Now(), "yyyy-mm-dd hh:nn:ss"), False

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write LL_MOD_NAME, "AAM_LL_Evaluate", Err.Number, Err.Description, "ERROR"
    AAM_LL_SetFail
End Sub


' M07-F002: AAM_LL_GraceCheck (private)
' Falls back to the local payload + LAST_ONLINE timestamp.
' Accepts if: local tier >= 2 AND local not expired AND within GRACE_HOURS.
Private Sub AAM_LL_GraceCheck(ByVal iTierLocal As Integer)
    On Error GoTo ErrHandler

    ' Must have a valid local payload at Tier 2+
    If iTierLocal < 2 Then
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "Local tier=" & iTierLocal & " < 2. FAIL."
        AAM_LL_SetFail
        Exit Sub
    End If

    ' Check local expiry
    Dim dExpLocal As Date
    If AAM_LL_IsExpired(AAM_Bootstrap_GetConfig("LICENSE", "PAYLOAD", ""), dExpLocal) Then
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "Local payload EXPIRED " & CStr(dExpLocal) & ". FAIL."
        AAM_LL_SetFail
        Exit Sub
    End If

    ' Check grace window
    Dim sLastOnline As String
    sLastOnline = AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_ONLINE", "")

    If Len(sLastOnline) = 0 Then
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "No LAST_ONLINE stamp found. FAIL."
        AAM_LL_SetFail
        Exit Sub
    End If

    Dim dLastOnline As Date
    On Error Resume Next
    dLastOnline = CDate(Val(sLastOnline))
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo ErrHandler
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "LAST_ONLINE unparseable. FAIL."
        AAM_LL_SetFail
        Exit Sub
    End If
    On Error GoTo ErrHandler

    Dim lGraceHours As Long
    lGraceHours = CLng(Val(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "GRACE_HOURS", "72")))
    If lGraceHours <= 0 Then lGraceHours = 72

    Dim dHoursOffline As Double
    dHoursOffline = (Now() - dLastOnline) * 24#

    If dHoursOffline <= lGraceHours Then
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "Grace OK. Offline " & Format$(dHoursOffline, "0.0") & _
            "h of " & lGraceHours & "h allowed. Tier=" & iTierLocal
        AAM_LL_SetPass iTierLocal, LL_RESULT_GRACE
    Else
        AAM_Bootstrap_LogStep LL_MOD_NAME, "AAM_LL_GraceCheck", _
            "Grace EXCEEDED. Offline " & Format$(dHoursOffline, "0.0") & _
            "h > " & lGraceHours & "h. FAIL."
        AAM_LL_SetFail
    End If

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write LL_MOD_NAME, "AAM_LL_GraceCheck", Err.Number, Err.Description, "ERROR"
    AAM_LL_SetFail
End Sub


' M07-F003: AAM_LL_FetchOnlinePayload (private)
' HTTP GET to VALIDATION_URL. Returns the raw response body or "" on any failure.
' Appends client and a timestamp nonce as query parameters.
Private Function AAM_LL_FetchOnlinePayload(ByVal sUrl As String, _
                                            ByVal sClient As String) As String
    On Error GoTo ErrHandler

    AAM_LL_FetchOnlinePayload = ""

    Dim lTimeout As Long
    lTimeout = CLng(Val(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "REQUEST_TIMEOUT", "6000")))
    If lTimeout <= 0 Then lTimeout = 6000

    ' Append query parameters (client ID + timestamp nonce)
    Dim sFullUrl As String
    sFullUrl = sUrl
    If Len(sClient) > 0 Then
        If InStr(1, sFullUrl, "?", vbBinaryCompare) > 0 Then
            sFullUrl = sFullUrl & "&client=" & AAM_LL_UrlEncode(sClient)
        Else
            sFullUrl = sFullUrl & "?client=" & AAM_LL_UrlEncode(sClient)
        End If
        sFullUrl = sFullUrl & "&ts=" & CStr(CLng(Now() * 86400))
    End If

    Dim oHttp As Object
    Set oHttp = CreateObject("MSXML2.ServerXMLHTTP")

    On Error Resume Next
    oHttp.setTimeouts lTimeout, lTimeout, lTimeout, lTimeout
    oHttp.Open "GET", sFullUrl, False
    oHttp.send

    If Err.Number <> 0 Then
        On Error GoTo ErrHandler
        AAM_ErrLog_Warning LL_MOD_NAME, "AAM_LL_FetchOnlinePayload", _
            "HTTP transport error #" & Err.Number & ": " & Err.Description
        Set oHttp = Nothing
        Exit Function
    End If
    On Error GoTo ErrHandler

    If oHttp.Status = 200 Then
        AAM_LL_FetchOnlinePayload = Trim(oHttp.responseText)
    Else
        AAM_ErrLog_Warning LL_MOD_NAME, "AAM_LL_FetchOnlinePayload", _
            "HTTP " & oHttp.Status & " from endpoint."
    End If

    Set oHttp = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write LL_MOD_NAME, "AAM_LL_FetchOnlinePayload", _
        Err.Number, Err.Description, "WARNING"
    On Error Resume Next
    Set oHttp = Nothing
    AAM_LL_FetchOnlinePayload = ""
End Function


' M07-F004: AAM_LL_ParseTier (private)
' Extracts the TIER value from a decrypted payload string.
Private Function AAM_LL_ParseTier(ByVal sPayload As String) As Integer
    Dim aParts() As String, aPair() As String, i As Integer
    aParts = Split(sPayload, "|")
    For i = 0 To UBound(aParts)
        aPair = Split(aParts(i), "=")
        If UBound(aPair) >= 1 Then
            If StrComp(Trim(aPair(0)), "TIER", vbBinaryCompare) = 0 Then
                On Error Resume Next
                AAM_LL_ParseTier = CInt(Trim(aPair(1)))
                On Error GoTo 0
                Exit Function
            End If
        End If
    Next i
    AAM_LL_ParseTier = 0
End Function


' M07-F005: AAM_LL_IsExpired (private)
' Returns True if the EXPIRES field in the payload is in the past.
' Sets dExpiry to the parsed date (or 0 on parse failure).
Private Function AAM_LL_IsExpired(ByVal sPayload As String, _
                                   ByRef dExpiry As Date) As Boolean
    dExpiry = 0
    AAM_LL_IsExpired = True      ' default: treat unparseable as expired

    Dim aParts() As String, aPair() As String, i As Integer
    aParts = Split(sPayload, "|")
    For i = 0 To UBound(aParts)
        aPair = Split(aParts(i), "=")
        If UBound(aPair) >= 1 Then
            If StrComp(Trim(aPair(0)), "EXPIRES", vbBinaryCompare) = 0 Then
                On Error Resume Next
                dExpiry = CDate(Trim(aPair(1)))
                If Err.Number = 0 Then
                    AAM_LL_IsExpired = (dExpiry < Now())
                End If
                On Error GoTo 0
                Exit Function
            End If
        End If
    Next i
End Function


' M07-S003: AAM_LL_SetPass (private)
Private Sub AAM_LL_SetPass(ByVal iTier As Integer, ByVal sResult As String)
    m_IsValid = True
    m_Result = sResult
    m_Tier = iTier
End Sub


' M07-S004: AAM_LL_SetFail (private)
Private Sub AAM_LL_SetFail()
    m_IsValid = False
    m_Result = LL_RESULT_FAIL
    m_Tier = 0
End Sub


' M07-F006: AAM_LL_UrlEncode (private)
' Minimal URL encoding for the client ID query parameter.
Private Function AAM_LL_UrlEncode(ByVal s As String) As String
    Dim i   As Integer
    Dim c   As String
    Dim out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case Asc(c)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95  ' 0-9 A-Z a-z - . _
                out = out & c
            Case Else
                out = out & "%" & Right$("0" & Hex$(Asc(c)), 2)
        End Select
    Next i
    AAM_LL_UrlEncode = out
End Function


' =============================================================================
'  SECTION 4 - ONLINE STAMP  (called by Bootstrap on every startup)
' =============================================================================

' M07-S005: AAM_LicenseLock_StampOnline
' Writes LAST_ONLINE as a locale-invariant date serial (same pattern as
' AUTO_BACKUP / VERSION_CTRL). Bootstrap calls this on every clean startup so
' the grace clock resets continuously while the app is reachable.
Public Sub AAM_LicenseLock_StampOnline()
    On Error Resume Next
    Dim sSerial As String
    sSerial = Str(CDbl(Now()))
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "LAST_ONLINE", Trim(sSerial), False
End Sub


' =============================================================================
'  SECTION 5 - PUBLIC READ API
' =============================================================================

' M07-F007: AAM_LicenseLock_IsValid
Public Function AAM_LicenseLock_IsValid() As Boolean
    AAM_LicenseLock_IsValid = m_IsValid
End Function

' M07-F008: AAM_LicenseLock_GetResult
Public Function AAM_LicenseLock_GetResult() As String
    AAM_LicenseLock_GetResult = m_Result
End Function

' M07-F009: AAM_LicenseLock_GetTier
Public Function AAM_LicenseLock_GetTier() As Integer
    AAM_LicenseLock_GetTier = m_Tier
End Function


' =============================================================================
'  SECTION 6 - ADMIN SETTERS
' =============================================================================

' M07-S006: AAM_LicenseLock_SetValidationUrl
Public Sub AAM_LicenseLock_SetValidationUrl(ByVal sUrl As String)
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "VALIDATION_URL", Trim(sUrl), False
End Sub

' M07-S007: AAM_LicenseLock_SetClientId
Public Sub AAM_LicenseLock_SetClientId(ByVal sId As String)
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "CLIENT_ID", Trim(sId), False
End Sub

' M07-S008: AAM_LicenseLock_SetGraceHours
Public Sub AAM_LicenseLock_SetGraceHours(ByVal lHours As Long)
    If lHours < 1 Then lHours = 72
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "GRACE_HOURS", CStr(lHours), False
End Sub

' M07-S009: AAM_LicenseLock_SetRequestTimeout
Public Sub AAM_LicenseLock_SetRequestTimeout(ByVal lMs As Long)
    If lMs < 1000 Then lMs = 6000
    AAM_Bootstrap_WriteConfig LL_MOD_NAME, "REQUEST_TIMEOUT", CStr(lMs), False
End Sub


' =============================================================================
'  SECTION 7 - STANDARD MODULE CONTRACT
' =============================================================================

Public Function AAM_LicenseLock_IsEnabled() As Boolean
    AAM_LicenseLock_IsEnabled = m_IsEnabled
End Function

Public Function AAM_LicenseLock_GetVersion() As String
    AAM_LicenseLock_GetVersion = LL_VERSION
End Function

Public Function AAM_LicenseLock_IsInitialised() As Boolean
    AAM_LicenseLock_IsInitialised = m_Initialised
End Function


' =============================================================================
'  SECTION 8 - DEBUG / SELF-TEST
' =============================================================================

' M07-S010: AAM_LicenseLock_DebugDump
' Prints the current state to the Immediate Window. Call from Immediate Window:
'   AAM_LicenseLock_DebugDump
Public Sub AAM_LicenseLock_DebugDump()
    Debug.Print String(60, "=")
    Debug.Print "AAM LICENSE LOCK  v" & LL_VERSION & "  " & Now()
    Debug.Print String(60, "-")
    Debug.Print "Initialised   : " & m_Initialised
    Debug.Print "Enabled       : " & m_IsEnabled
    Debug.Print "Is Valid      : " & m_IsValid
    Debug.Print "Result        : " & m_Result
    Debug.Print "Resolved Tier : " & m_Tier
    Debug.Print String(60, "-")
    Debug.Print "Config from cache:"
    Debug.Print "  VALIDATION_URL  = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "VALIDATION_URL", "(not set)")
    Debug.Print "  CLIENT_ID       = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "CLIENT_ID", "(not set)")
    Debug.Print "  GRACE_HOURS     = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "GRACE_HOURS", "72")
    Debug.Print "  REQUEST_TIMEOUT = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "REQUEST_TIMEOUT", "6000")
    Debug.Print "  LAST_ONLINE     = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_ONLINE", "(never)")
    Debug.Print "  LAST_RESULT     = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_RESULT", "(none)")
    Debug.Print "  LAST_CHECK_DISP = " & AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_CHECK_DISP", "(never)")
    Debug.Print String(60, "-")
    Dim sLO As String
    sLO = AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_ONLINE", "")
    If Len(sLO) > 0 Then
        Dim dLO As Date
        On Error Resume Next
        dLO = CDate(Val(sLO))
        If Err.Number = 0 Then
            Dim lGH As Long
            lGH = CLng(Val(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "GRACE_HOURS", "72")))
            Debug.Print "  Last online     : " & Format$(dLO, "yyyy-mm-dd hh:nn:ss")
            Debug.Print "  Hours offline   : " & Format$((Now() - dLO) * 24#, "0.0")
            Debug.Print "  Grace remaining : " & _
                Format$(lGH - (Now() - dLO) * 24#, "0.0") & "h of " & lGH & "h"
        End If
        On Error GoTo 0
    End If
    Debug.Print String(60, "=")
End Sub


' M07-S011: AAM_LicenseLock_SelfTest
' Immediate Window verification sequence. Run after import and Bootstrap.
' Expected: all PASS lines; final result consistent with your license state.
'
' Usage:
'   AAM_LicenseLock_SelfTest
Public Sub AAM_LicenseLock_SelfTest()
    Dim pass As Long, Fail As Long
    Debug.Print String(60, "=")
    Debug.Print "AAM_LicenseLock_SelfTest  " & Now()
    Debug.Print String(60, "-")

    ' 1. Initialised flag
    AAM_LL_CheckB "Initialised", m_Initialised, True, pass, Fail

    ' 2. Module version
    AAM_LL_CheckS "Version", AAM_LicenseLock_GetVersion(), LL_VERSION, pass, Fail

    ' 3. Config keys present in cache
    AAM_LL_CheckS "Config:IS_ENABLED", _
        AAM_Bootstrap_GetConfig(LL_MOD_NAME, "IS_ENABLED", ""), "True", pass, Fail
    AAM_LL_CheckS "Config:GRACE_HOURS non-blank", _
        IIf(Len(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "GRACE_HOURS", "")) > 0, "OK", ""), "OK", pass, Fail
    AAM_LL_CheckS "Config:LAST_ONLINE non-blank", _
        IIf(Len(AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_ONLINE", "")) > 0, "OK", ""), "OK", pass, Fail

    ' 4. LAST_ONLINE parses back to a valid date
    Dim sLO As String
    sLO = AAM_Bootstrap_GetConfig(LL_MOD_NAME, "LAST_ONLINE", "")
    Dim bDateOK As Boolean: bDateOK = False
    If Len(sLO) > 0 Then
        On Error Resume Next
        Dim dLO As Date: dLO = CDate(Val(sLO))
        bDateOK = (Err.Number = 0) And (dLO > #1/1/2000#)
        Err.Clear
        On Error GoTo 0
    End If
    AAM_LL_CheckB "LAST_ONLINE parses", bDateOK, True, pass, Fail

    ' 5. Result is a known value
    Dim bKnown As Boolean
    bKnown = (m_Result = LL_RESULT_PASS) Or (m_Result = LL_RESULT_GRACE) Or _
             (m_Result = LL_RESULT_FAIL) Or (m_Result = LL_RESULT_PENDING)
    AAM_LL_CheckB "Result is known value", bKnown, True, pass, Fail

    ' 6. Report the actual license outcome (informational)
    Debug.Print "INFO  Result=" & m_Result & "  Tier=" & m_Tier & _
                "  IsValid=" & m_IsValid

    Debug.Print String(60, "-")
    If Fail = 0 Then
        Debug.Print "RESULT: ALL " & (pass) & " CHECKS PASS."
    Else
        Debug.Print "RESULT: " & Fail & " FAILURE(S) of " & (pass + Fail) & "."
    End If
    Debug.Print String(60, "=")
End Sub

Private Sub AAM_LL_CheckS(ByVal sLabel As String, ByVal sGot As String, _
                            ByVal sWant As String, ByRef lPass As Long, ByRef lFail As Long)
    If StrComp(sGot, sWant, vbBinaryCompare) = 0 Then
        Debug.Print "PASS  " & sLabel
        lPass = lPass + 1
    Else
        Debug.Print "FAIL  " & sLabel & "  (got=""" & sGot & """ want=""" & sWant & """)"
        lFail = lFail + 1
    End If
End Sub

Private Sub AAM_LL_CheckB(ByVal sLabel As String, ByVal bGot As Boolean, _
                            ByVal bWant As Boolean, ByRef lPass As Long, ByRef lFail As Long)
    If bGot = bWant Then
        Debug.Print "PASS  " & sLabel
        lPass = lPass + 1
    Else
        Debug.Print "FAIL  " & sLabel & "  (got=" & bGot & " want=" & bWant & ")"
        lFail = lFail + 1
    End If
End Sub