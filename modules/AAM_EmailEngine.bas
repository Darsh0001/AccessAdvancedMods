Attribute VB_Name = "AAM_EmailEngine"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_EmailEngine.bas  |  AccessAdvancedMods  |  Mod #19
'  ModID      : EMAIL_ENGINE
'  Version    : 1.2
'  Tier       : 3 - Business
'  INIT_ORDER : 19
'  Depends On : ERROR_LOGGER
'
'  Purpose
'  -------
'  Async email send queue. Callers enqueue a message and return immediately;
'  AAM_Email_SendQueued() (called from a timer, a button, or the next
'  session's startup) works the queue via a pluggable transport and stores a
'  per-item result code/description back onto the item itself, so a transient
'  failure on one message never blocks or loses the others.
'
'  NO NEW TABLE: the queue and all settings are scalar/text, so they live
'  entirely in AAM_tbl_FrameworkConfig under ModName=EMAIL_ENGINE, consistent
'  with the single-table rule.
'
'  CHANGES IN v1.1
'  ---------------
'  1. ATTACHMENTS. AAM_Email_Enqueue takes an optional semicolon-delimited
'     path list. Paths are existence-checked with Dir() at enqueue time so a
'     bad path fails immediately instead of after MAX_RETRY send passes. Files
'     are read at SEND time, not enqueue time - a file deleted between the two
'     fails that item.
'  2. TRANSPORT DISPATCHER. New TRANSPORT config key: CDO | OUTLOOK | AUTO.
'     - CDO     : late-bound CDO.Message direct SMTP. Headless, no Outlook
'                 required, but needs credentials + outbound SMTP unblocked.
'     - OUTLOOK : late-bound Outlook.Application via the local profile. No
'                 credentials stored, mail lands in Sent Items, ignores
'                 SMTP_SERVER / SMTP_USERNAME / SMTP_PASSWORD / FROM_ADDRESS
'                 entirely (Outlook uses its own profile identity).
'     - AUTO    : (default) try CDO; fall back to Outlook when CDO is absent
'                 (Err 429) or when SMTP_SERVER/FROM_ADDRESS are unconfigured.
'     ResultDesc is prefixed with the transport actually used, so a client's
'     error log shows what was attempted.
'  3. DEFAULT PORT 587 -> 465. CDO's smtpusessl flag means IMPLICIT SSL, which
'     is port 465's protocol, not 587's STARTTLS. The old 587 default shipped
'     a configuration that could not connect. Note UpsertConfig is insert-only
'     so this only affects fresh installs; existing rows keep their value.
'  4. SETTINGS HOISTED OUT OF THE PER-ITEM LOOP. v1.0 called AAM_RetrieveSecret
'     twice per message - two full PBKDF2 derivations each. A 200-item pass
'     cost 400 derivations. Settings are now read once per SendQueued call.
'  5. BOUNDS-SAFE FIELD ACCESS. EE_Fld() replaces raw aFld(n) indexing, so a
'     short or malformed queue record can no longer raise Error 9 in the
'     read-only accessors (which had no error traps in v1.0). Also makes the
'     10-field v1.0 -> 11-field v1.1 queue upgrade transparent: records
'     written by v1.0 are read and normalised without migration.
'  6. Error traps added to GetQueueCount / GetPendingCount / GetQueueSnapshot
'     / GetStatus.
'
'  Key config entries (AAM_tbl_FrameworkConfig, ModName=EMAIL_ENGINE)
'  -------------------------------------------------------------------
'  IS_ENABLED       - Boolean gate (owned by Bootstrap REGISTRY, not this mod)
'  TRANSPORT        - "CDO" | "OUTLOOK" | "AUTO"; default "AUTO"
'  SMTP_SERVER      - SMTP host (CDO transport only)
'  SMTP_PORT        - default 465
'  SMTP_USE_SSL     - "1"/"0", default "1"
'  SMTP_TIMEOUT_MS  - stored in ms; divided by 1000 for CDO's seconds-based
'                     smtpconnectiontimeout. Default 30000 (= 30s).
'  SMTP_USERNAME    - Vault Seal A; set only through AAM_Email_SetCredentials,
'                     never seeded blank
'  SMTP_PASSWORD    - Vault Seal B (v1.2): sealed with the code pepper PLUS the
'                     license-server fragment, so it is unreadable without an
'                     activated session. Set only through
'                     AAM_Email_SetCredentials, never seeded blank
'  FROM_ADDRESS     - envelope From (CDO transport only)
'  FROM_NAME        - optional display name for From (CDO transport only)
'  QUEUE            - pending/failed/dead items, Chr(30)-delimited records of
'                      Chr(31)-delimited fields:
'                      EnqueuedOn|To|CC|Subject|Body|IsHtml|Status|Attempts|
'                      ResultCode|ResultDesc|Attachments
'                      Status: PENDING | FAILED | DEAD  (SENT items are
'                      dropped from the queue immediately, not tracked)
'  MAX_QUEUE_SIZE   - cap on items held; oldest dropped (FIFO) beyond it
'  MAX_RETRY        - attempts allowed before a FAILED item is marked DEAD
'  LAST_SEND_ON     - locale-invariant date serial (Str/Val pattern)
'  LAST_SEND_STATUS - "NEVER" / "SUCCESS" / "PARTIAL" / "FAILED"
'
'  Public API
'  ----------
'  AAM_Initialize_EMAIL_ENGINE()
'  AAM_Email_Enqueue(sTo, sSubject, sBody, [sCC], [bIsHtml], [sAttachments])
'  AAM_Email_SendQueued()                                      As Long
'  AAM_Email_GetQueueCount() / _GetPendingCount()               As Long
'  AAM_Email_GetQueueSnapshot(aOut())                           As Long
'  AAM_Email_GetStatus()                                        As String
'  AAM_Email_ClearQueue()                                       As Boolean
'  AAM_Email_SetTransport(sTransport)                           As Boolean
'  AAM_Email_SetSmtpServer(sServer, [lPort], [bUseSsl])         As Boolean
'  AAM_Email_SetCredentials(sUsername, sPassword)               As Boolean
'  AAM_Email_SetFromAddress(sAddress, [sName])                  As Boolean
'  AAM_Email_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_Email_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - Chr(30)/Chr(31) (ASCII record/unit separators) delimit the queue, same
'    convention as AAM_TelemetryWebhook and AAM_OmniSearch; free-text Subject,
'    Body and attachment paths are stripped of stray Chr(30)/Chr(31) before
'    enqueueing.
'  - Late binding throughout (CreateObject only), per the late-binding mandate.
'  - CDO ships with Windows (cdosys.dll) on effectively every desktop install,
'    but can be absent on hardened or unusual server builds. A missing
'    component raises Err 429 at CreateObject - caught, logged with the real
'    error number, and under AUTO transport triggers the Outlook fallback.
'  - Outlook automation can be blocked or prompt-gated by strict security
'    policy. That surfaces as a normal FAILED item with the real error number.
'  - Never loops or blocks waiting to retry - exactly one send attempt per
'    eligible item per AAM_Email_SendQueued call.
'  - AAM_Email_SetCredentials stores through AAM_StoreSecret (direct Vault
'    table write), not AAM_Bootstrap_WriteConfig - read secrets back with
'    AAM_RetrieveSecret, never AAM_Bootstrap_GetConfig, since a Vault-level
'    write does not refresh Bootstrap's in-memory config cache.
'
'  Changes in v1.2 - Seal B credentials
'  ------------------------------------
'  - The SMTP password is now stored at Vault Seal B (AAM_SEAL_B). It cannot
'    be written or read without the license-server fragment in session, so a
'    stolen copy of the database yields no usable mail credentials.
'  - AAM_Email_SetCredentials refuses the whole call (returns False, logs WARN)
'    when no fragment is present, rather than writing a username with a
'    password it could not seal.
'  - AAM_Email_SendQueued will not start a pass it cannot authenticate: if the
'    password is present but locked and the pass would run through CDO, the
'    queue is left completely intact, nothing is attempted, no retry counters
'    move, and LAST_SEND_STATUS is set to LOCKED. Sending an empty password to
'    CDO would surface as an SMTP auth failure and burn every item's retry
'    budget toward DEAD for a reason that has nothing to do with the mail.
'  - Outlook transport is unaffected - it never uses these credentials. An
'    AUTO pass with no SMTP server configured still routes to Outlook.
'  - No password stored at all is NOT locked: an unauthenticated relay works
'    exactly as before.
'  - EE_ValidateAddress is a pragmatic sanity check (requires "@" and a "."
'    after it), not an RFC 5322 validator.
' =============================================================================


' =============================================================================
'  SECTION 1 - CONSTANTS & MODULE STATE
' =============================================================================

' M19: Module constants
Private Const EE_MOD     As String = "EMAIL_ENGINE"
Private Const EE_VERSION As String = "1.2"

' Config keys
Private Const EE_KEY_TRANSPORT    As String = "TRANSPORT"
Private Const EE_KEY_SMTP_SERVER  As String = "SMTP_SERVER"
Private Const EE_KEY_SMTP_PORT    As String = "SMTP_PORT"
Private Const EE_KEY_SMTP_SSL     As String = "SMTP_USE_SSL"
Private Const EE_KEY_SMTP_TIMEOUT As String = "SMTP_TIMEOUT_MS"
Private Const EE_KEY_SMTP_USER    As String = "SMTP_USERNAME"
Private Const EE_KEY_SMTP_PASS    As String = "SMTP_PASSWORD"
Private Const EE_KEY_FROM_ADDR    As String = "FROM_ADDRESS"
Private Const EE_KEY_FROM_NAME    As String = "FROM_NAME"
Private Const EE_KEY_QUEUE        As String = "QUEUE"
Private Const EE_KEY_MAX_QUEUE    As String = "MAX_QUEUE_SIZE"
Private Const EE_KEY_MAX_RETRY    As String = "MAX_RETRY"
Private Const EE_KEY_LAST_SEND_ON As String = "LAST_SEND_ON"
Private Const EE_KEY_LAST_STATUS  As String = "LAST_SEND_STATUS"

' Transport values
Private Const EE_TRANSPORT_CDO     As String = "CDO"
Private Const EE_TRANSPORT_OUTLOOK As String = "OUTLOOK"
Private Const EE_TRANSPORT_AUTO    As String = "AUTO"

Private Const EE_DEFAULT_PORT      As String = "465"
Private Const EE_DEFAULT_MAX_QUEUE As String = "200"
Private Const EE_DEFAULT_MAX_RETRY As String = "3"
Private Const EE_DEFAULT_TIMEOUT   As String = "30000"

' Attachment path list delimiter (user-facing, unlike the Chr(30)/Chr(31)
' queue delimiters which are internal).
Private Const EE_ATTACH_DELIM As String = ";"

' Queue record field count and 0-based field order
'  0 EnqueuedOn  1 To  2 CC  3 Subject  4 Body  5 IsHtml
'  6 Status      7 Attempts  8 ResultCode  9 ResultDesc  10 Attachments
Private Const EE_FIELD_COUNT As Long = 11

' Delimiters: Chr(31)/Chr(30) can't be written as literals in a Const, so
' they're returned by EE_FieldDelim()/EE_RecDelim() in Section 3 instead.

' Resolved-once-per-pass settings, so the per-item loop never re-runs PBKDF2.
Private Type EE_Settings
    Transport  As String
    Server     As String
    Port       As Long
    UseSsl     As Boolean
    TimeoutSec As Long
    SmtpUser   As String
    SmtpPass   As String
    PassLocked As Boolean   ' password is sealed to the server and unreadable now
    FromAddr   As String
    FromName   As String
End Type

' Module state
Private m_IsEnabled   As Boolean
Private m_Initialised As Boolean


' =============================================================================
'  SECTION 2 - INITIALISATION
' =============================================================================

' M19-S001: AAM_Initialize_EMAIL_ENGINE
' Called by Bootstrap at INIT_ORDER 19.
Public Sub AAM_Initialize_EMAIL_ENGINE()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    m_IsEnabled = True

    ' Seed default config keys (idempotent - UpsertConfig inserts only if absent)
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_TRANSPORT, EE_TRANSPORT_AUTO, False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_SMTP_SERVER, "", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_SMTP_PORT, EE_DEFAULT_PORT, False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_SMTP_SSL, "1", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_SMTP_TIMEOUT, EE_DEFAULT_TIMEOUT, False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_FROM_ADDR, "", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_FROM_NAME, "", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_QUEUE, "", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_MAX_QUEUE, EE_DEFAULT_MAX_QUEUE, False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_MAX_RETRY, EE_DEFAULT_MAX_RETRY, False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_LAST_SEND_ON, "", False, False
    AAM_Bootstrap_UpsertConfig EE_MOD, EE_KEY_LAST_STATUS, "NEVER", False, False

    ' SMTP_USERNAME / SMTP_PASSWORD are never seeded here - they only exist
    ' once AAM_Email_SetCredentials writes them via AAM_StoreSecret, so an
    ' unconfigured deployment has no stray encrypted empty-string row.

    m_Initialised = True
    AAM_Bootstrap_LogStep EE_MOD, "AAM_Initialize_EMAIL_ENGINE", "OK v" & EE_VERSION
    Exit Sub

ErrExit:
    m_Initialised = False
    AAM_ErrLog_Write EE_MOD, "AAM_Initialize_EMAIL_ENGINE", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 3 - DELIMITER / FIELD / VALIDATION HELPERS
' =============================================================================

' M19-F001: EE_FieldDelim (private) - Chr(31), unit separator
Private Function EE_FieldDelim() As String
    EE_FieldDelim = Chr(31)
End Function

' M19-F002: EE_RecDelim (private) - Chr(30), record separator
Private Function EE_RecDelim() As String
    EE_RecDelim = Chr(30)
End Function

' M19-F003: EE_Sanitize (private)
' Strips delimiter characters from free-text input before enqueueing.
Private Function EE_Sanitize(ByVal s As String) As String
    Dim sOut As String
    sOut = Replace(s, EE_FieldDelim(), " ")
    sOut = Replace(sOut, EE_RecDelim(), " ")
    EE_Sanitize = sOut
End Function

' M19-F004: EE_Fld (private)
' Bounds-safe field read. Returns "" for an index past the end of the record,
' which is what makes a 10-field v1.0 queue record readable by v1.1 without
' any migration step, and what stops a malformed record raising Error 9.
Private Function EE_Fld(ByRef aFld() As String, ByVal idx As Long) As String
    On Error GoTo ErrExit
    If idx < LBound(aFld) Or idx > UBound(aFld) Then
        EE_Fld = ""
    Else
        EE_Fld = aFld(idx)
    End If
    Exit Function
ErrExit:
    EE_Fld = ""
End Function

' M19-F005: EE_NormalizeRecord (private)
' Expands a split record to the full EE_FIELD_COUNT width, padding missing
' trailing fields with "". Returns a fixed-width array ready to Join.
Private Function EE_NormalizeRecord(ByRef aFld() As String) As String()
    Dim aOut() As String
    Dim j      As Long

    ReDim aOut(EE_FIELD_COUNT - 1)
    For j = 0 To EE_FIELD_COUNT - 1
        aOut(j) = EE_Fld(aFld, j)
    Next j
    EE_NormalizeRecord = aOut
End Function

' M19-F006: EE_ValidateAddress (private)
' Pragmatic sanity check - requires "@" and a "." after it. Not an RFC 5322
' validator; good enough to reject obviously malformed input before it wastes
' a queue slot or a send attempt.
Private Function EE_ValidateAddress(ByVal sAddr As String) As Boolean
    Dim sA   As String
    Dim nAt  As Long
    Dim nDot As Long

    EE_ValidateAddress = False
    sA = Trim(sAddr)
    If Len(sA) = 0 Then Exit Function

    nAt = InStr(sA, "@")
    If nAt <= 1 Then Exit Function

    nDot = InStr(nAt, sA, ".")
    If nDot <= nAt + 1 Then Exit Function
    If nDot >= Len(sA) Then Exit Function

    EE_ValidateAddress = True
End Function

' M19-F007: EE_ValidateAttachments (private)
' Existence-checks every path in a semicolon-delimited list. Returns True only
' if all paths resolve; sBadPath carries the first failure for the log.
Private Function EE_ValidateAttachments(ByVal sList As String, _
                                         ByRef sBadPath As String) As Boolean
    On Error GoTo ErrExit
    Dim aPaths() As String
    Dim i        As Long
    Dim sP       As String

    EE_ValidateAttachments = True
    sBadPath = ""
    If Len(Trim(sList)) = 0 Then Exit Function

    aPaths = Split(sList, EE_ATTACH_DELIM)
    For i = 0 To UBound(aPaths)
        sP = Trim(aPaths(i))
        If Len(sP) > 0 Then
            ' Wildcards would make Dir() match something the caller did not
            ' name, so reject them outright rather than silently attaching.
            If InStr(sP, "*") > 0 Or InStr(sP, "?") > 0 Then
                sBadPath = sP
                EE_ValidateAttachments = False
                Exit Function
            End If
            If Len(Dir(sP)) = 0 Then
                sBadPath = sP
                EE_ValidateAttachments = False
                Exit Function
            End If
        End If
    Next i
    Exit Function

ErrExit:
    ' Dir() raises on a malformed or unreachable path - treat as invalid.
    sBadPath = sP
    EE_ValidateAttachments = False
End Function


' =============================================================================
'  SECTION 4 - SETTINGS (resolved once per send pass)
' =============================================================================

' M19-F008: EE_LoadSettings (private)
' Reads every transport setting once. The two AAM_RetrieveSecret calls each
' run a full PBKDF2 derivation, which is exactly why this must never be
' called from inside the per-item loop.
Private Function EE_LoadSettings() As EE_Settings
    Dim s As EE_Settings

    s.Transport = UCase(Trim(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_TRANSPORT, EE_TRANSPORT_AUTO)))
    Select Case s.Transport
        Case EE_TRANSPORT_CDO, EE_TRANSPORT_OUTLOOK, EE_TRANSPORT_AUTO
            ' recognised
        Case Else
            s.Transport = EE_TRANSPORT_AUTO
    End Select

    s.Server = Trim(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_SERVER, ""))
    s.Port = CLng(Val(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_PORT, EE_DEFAULT_PORT)))
    s.UseSsl = (AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_SSL, "1") = "1")
    s.TimeoutSec = CLng(Val(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_TIMEOUT, EE_DEFAULT_TIMEOUT)) / 1000)
    If s.TimeoutSec <= 0 Then s.TimeoutSec = 30

    ' Secrets only matter to the CDO transport; skip the PBKDF2 cost entirely
    ' when the pass will run through Outlook.
    If s.Transport <> EE_TRANSPORT_OUTLOOK Then
        s.SmtpUser = AAM_RetrieveSecret(EE_MOD, EE_KEY_SMTP_USER)
        s.SmtpPass = AAM_RetrieveSecret(EE_MOD, EE_KEY_SMTP_PASS)
        ' LOCKED means a password IS stored but is sealed to the license
        ' server and there is no fragment in this session. MISSING means no
        ' password was ever set, which is a valid unauthenticated relay.
        s.PassLocked = (AAM_Vault_LastSecretState() = "LOCKED")
    Else
        s.SmtpUser = ""
        s.SmtpPass = ""
        s.PassLocked = False
    End If

    s.FromAddr = Trim(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_FROM_ADDR, ""))
    s.FromName = Trim(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_FROM_NAME, ""))

    EE_LoadSettings = s
End Function


' =============================================================================
'  SECTION 5 - QUEUE LOAD / SAVE
' =============================================================================

' M19-F009: EE_LoadQueue (private)
' Returns the pending queue as an array of records; n = element count (0 if empty).
Private Function EE_LoadQueue(ByRef n As Long) As String()
    On Error GoTo ErrExit
    Dim sQueue As String
    Dim aOut() As String

    sQueue = AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_QUEUE, "")

    If Len(sQueue) = 0 Then
        n = 0
        ReDim aOut(0)
        EE_LoadQueue = aOut
        Exit Function
    End If

    aOut = Split(sQueue, EE_RecDelim())
    n = UBound(aOut) - LBound(aOut) + 1
    EE_LoadQueue = aOut
    Exit Function

ErrExit:
    n = 0
    ReDim aOut(0)
    EE_LoadQueue = aOut
End Function


' M19-S002: EE_SaveQueue (private)
' Joins an array of records back into the QUEUE config value.
Private Sub EE_SaveQueue(ByRef aRecs() As String, ByVal n As Long)
    Dim aTrim() As String
    Dim i       As Long

    If n <= 0 Then
        AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_QUEUE, "", False
        Exit Sub
    End If

    ReDim aTrim(n - 1)
    For i = 0 To n - 1
        aTrim(i) = aRecs(i)
    Next i

    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_QUEUE, Join(aTrim, EE_RecDelim()), False
End Sub


' =============================================================================
'  SECTION 6 - ENQUEUE
' =============================================================================

' M19-S003: AAM_Email_Enqueue
' Enqueues a message. Persists immediately; does not attempt to send.
' Caps at MAX_QUEUE_SIZE, dropping the oldest item(s) first (FIFO).
' sAttachments is a semicolon-delimited path list, existence-checked here.
Public Function AAM_Email_Enqueue(ByVal sTo As String, _
                                   ByVal sSubject As String, _
                                   ByVal sBody As String, _
                                   Optional ByVal sCC As String = "", _
                                   Optional ByVal bIsHtml As Boolean = False, _
                                   Optional ByVal sAttachments As String = "") As Boolean
    On Error GoTo ErrExit
    Dim sRecord  As String
    Dim aQueue() As String
    Dim n        As Long
    Dim lMax     As Long
    Dim lDrop    As Long
    Dim aKept()  As String
    Dim i        As Long
    Dim sBadPath As String

    AAM_Email_Enqueue = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function

    If Not EE_ValidateAddress(sTo) Then
        AAM_ErrLog_Warning EE_MOD, "AAM_Email_Enqueue", "Rejected - invalid To address: " & sTo
        Exit Function
    End If

    If Not EE_ValidateAttachments(sAttachments, sBadPath) Then
        AAM_ErrLog_Warning EE_MOD, "AAM_Email_Enqueue", _
                            "Rejected - attachment not found: " & sBadPath
        Exit Function
    End If

    sRecord = Trim(Str(CDbl(Now()))) & EE_FieldDelim() & _
              EE_Sanitize(Trim(sTo)) & EE_FieldDelim() & _
              EE_Sanitize(Trim(sCC)) & EE_FieldDelim() & _
              EE_Sanitize(sSubject) & EE_FieldDelim() & _
              EE_Sanitize(sBody) & EE_FieldDelim() & _
              IIf(bIsHtml, "1", "0") & EE_FieldDelim() & _
              "PENDING" & EE_FieldDelim() & _
              "0" & EE_FieldDelim() & _
              "" & EE_FieldDelim() & _
              "" & EE_FieldDelim() & _
              EE_Sanitize(Trim(sAttachments))

    aQueue = EE_LoadQueue(n)

    ReDim Preserve aQueue(n)
    aQueue(n) = sRecord
    n = n + 1

    lMax = CLng(Val(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_MAX_QUEUE, EE_DEFAULT_MAX_QUEUE)))
    If lMax <= 0 Then lMax = CLng(Val(EE_DEFAULT_MAX_QUEUE))

    If n > lMax Then
        lDrop = n - lMax
        ReDim aKept(lMax - 1)
        For i = 0 To lMax - 1
            aKept(i) = aQueue(i + lDrop)
        Next i
        aQueue = aKept
        n = lMax
        AAM_ErrLog_Warning EE_MOD, "AAM_Email_Enqueue", _
                            "Queue cap reached - dropped " & lDrop & " oldest item(s)"
    End If

    EE_SaveQueue aQueue, n
    AAM_Email_Enqueue = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_Enqueue", Err.Number, Err.Description, "ERROR"
    AAM_Email_Enqueue = False
End Function


' =============================================================================
'  SECTION 7 - TRANSPORTS
' =============================================================================

' M19-F010: EE_SendViaCDO (private)
' Late-bound CDO.Message / CDO.Configuration direct SMTP.
' A missing CDO component surfaces as Err 429 in lResultCode, which is the
' signal AUTO transport uses to fall back to Outlook.
Private Function EE_SendViaCDO(ByRef s As EE_Settings, _
                                ByVal sTo As String, ByVal sCc As String, _
                                ByVal sSubject As String, ByVal sBody As String, _
                                ByVal bIsHtml As Boolean, ByVal sAttachments As String, _
                                ByRef lResultCode As Long, ByRef sResultDesc As String) As Boolean
    On Error GoTo ErrHandler
    Dim oMsg     As Object
    Dim oConf    As Object
    Dim oFields  As Object
    Dim aPaths() As String
    Dim i        As Long
    Dim sP       As String

    EE_SendViaCDO = False
    lResultCode = 0
    sResultDesc = ""

    If Len(s.Server) = 0 Or Len(s.FromAddr) = 0 Then
        lResultCode = -1
        sResultDesc = "SMTP_SERVER or FROM_ADDRESS not configured"
        Exit Function
    End If

    Set oMsg = CreateObject("CDO.Message")
    Set oConf = CreateObject("CDO.Configuration")
    Set oFields = oConf.Fields

    With oFields
        .Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2  ' cdoSendUsingPort
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = s.Server
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = s.Port
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = s.UseSsl
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout") = s.TimeoutSec
        If Len(s.SmtpUser) > 0 Then
            .Item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1  ' basic auth
            .Item("http://schemas.microsoft.com/cdo/configuration/sendusername") = s.SmtpUser
            .Item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = s.SmtpPass
        End If
        .Update
    End With

    Set oMsg.Configuration = oConf
    If Len(s.FromName) > 0 Then
        oMsg.From = Chr(34) & s.FromName & Chr(34) & " <" & s.FromAddr & ">"
    Else
        oMsg.From = s.FromAddr
    End If
    oMsg.To = sTo
    If Len(sCc) > 0 Then oMsg.CC = sCc
    oMsg.Subject = sSubject
    If bIsHtml Then
        oMsg.HTMLBody = sBody
    Else
        oMsg.TextBody = sBody
    End If

    If Len(Trim(sAttachments)) > 0 Then
        aPaths = Split(sAttachments, EE_ATTACH_DELIM)
        For i = 0 To UBound(aPaths)
            sP = Trim(aPaths(i))
            If Len(sP) > 0 Then oMsg.AddAttachment sP
        Next i
    End If

    oMsg.Send

    lResultCode = 0
    sResultDesc = "OK"
    EE_SendViaCDO = True

    Set oFields = Nothing
    Set oConf = Nothing
    Set oMsg = Nothing
    Exit Function

ErrHandler:
    lResultCode = Err.Number
    sResultDesc = Left(Err.Description, 200)
    Set oFields = Nothing
    Set oConf = Nothing
    Set oMsg = Nothing
    EE_SendViaCDO = False
End Function


' M19-F011: EE_SendViaOutlook (private)
' Late-bound Outlook.Application through the local profile. Ignores
' SMTP_SERVER / credentials / FROM_ADDRESS entirely - Outlook sends as the
' configured profile identity and files the message in Sent Items.
' Err 429 here means Outlook is not installed.
Private Function EE_SendViaOutlook(ByVal sTo As String, ByVal sCc As String, _
                                    ByVal sSubject As String, ByVal sBody As String, _
                                    ByVal bIsHtml As Boolean, ByVal sAttachments As String, _
                                    ByRef lResultCode As Long, ByRef sResultDesc As String) As Boolean
    On Error GoTo ErrHandler
    Dim oOL      As Object
    Dim oMail    As Object
    Dim aPaths() As String
    Dim i        As Long
    Dim sP       As String

    EE_SendViaOutlook = False
    lResultCode = 0
    sResultDesc = ""

    Set oOL = CreateObject("Outlook.Application")
    Set oMail = oOL.CreateItem(0)          ' 0 = olMailItem

    oMail.To = sTo
    If Len(sCc) > 0 Then oMail.CC = sCc
    oMail.Subject = sSubject
    If bIsHtml Then
        oMail.HTMLBody = sBody
    Else
        oMail.Body = sBody
    End If

    If Len(Trim(sAttachments)) > 0 Then
        aPaths = Split(sAttachments, EE_ATTACH_DELIM)
        For i = 0 To UBound(aPaths)
            sP = Trim(aPaths(i))
            If Len(sP) > 0 Then oMail.Attachments.Add sP
        Next i
    End If

    oMail.Send

    lResultCode = 0
    sResultDesc = "OK"
    EE_SendViaOutlook = True

    Set oMail = Nothing
    Set oOL = Nothing
    Exit Function

ErrHandler:
    lResultCode = Err.Number
    sResultDesc = Left(Err.Description, 200)
    Set oMail = Nothing
    Set oOL = Nothing
    EE_SendViaOutlook = False
End Function


' M19-F012: EE_SendOne (private)
' Transport dispatcher. Prefixes sResultDesc with the transport actually used
' so a client's error log shows what was attempted, which matters most under
' AUTO where the choice is made at runtime.
Private Function EE_SendOne(ByRef s As EE_Settings, _
                             ByVal sTo As String, ByVal sCc As String, _
                             ByVal sSubject As String, ByVal sBody As String, _
                             ByVal bIsHtml As Boolean, ByVal sAttachments As String, _
                             ByRef lResultCode As Long, ByRef sResultDesc As String) As Boolean
    On Error GoTo ErrHandler
    Dim bOk As Boolean

    EE_SendOne = False

    Select Case s.Transport

        Case EE_TRANSPORT_OUTLOOK
            bOk = EE_SendViaOutlook(sTo, sCc, sSubject, sBody, bIsHtml, sAttachments, _
                                     lResultCode, sResultDesc)
            sResultDesc = "[OUTLOOK] " & sResultDesc
            EE_SendOne = bOk

        Case EE_TRANSPORT_CDO
            bOk = EE_SendViaCDO(s, sTo, sCc, sSubject, sBody, bIsHtml, sAttachments, _
                                 lResultCode, sResultDesc)
            sResultDesc = "[CDO] " & sResultDesc
            EE_SendOne = bOk

        Case Else   ' EE_TRANSPORT_AUTO
            ' No SMTP configuration at all means CDO cannot possibly succeed -
            ' go straight to Outlook rather than burning an attempt.
            If Len(s.Server) = 0 Or Len(s.FromAddr) = 0 Then
                bOk = EE_SendViaOutlook(sTo, sCc, sSubject, sBody, bIsHtml, sAttachments, _
                                         lResultCode, sResultDesc)
                sResultDesc = "[AUTO>OUTLOOK] " & sResultDesc
                EE_SendOne = bOk
                Exit Function
            End If

            bOk = EE_SendViaCDO(s, sTo, sCc, sSubject, sBody, bIsHtml, sAttachments, _
                                 lResultCode, sResultDesc)
            If bOk Then
                sResultDesc = "[AUTO>CDO] " & sResultDesc
                EE_SendOne = True
                Exit Function
            End If

            ' 429 = ActiveX component can't create object, i.e. CDO absent.
            ' Any other failure is a real SMTP problem and must NOT silently
            ' re-route through a different identity - report it as-is.
            If lResultCode = 429 Then
                bOk = EE_SendViaOutlook(sTo, sCc, sSubject, sBody, bIsHtml, sAttachments, _
                                         lResultCode, sResultDesc)
                sResultDesc = "[AUTO>OUTLOOK after CDO 429] " & sResultDesc
                EE_SendOne = bOk
            Else
                sResultDesc = "[AUTO>CDO] " & sResultDesc
                EE_SendOne = False
            End If

    End Select
    Exit Function

ErrHandler:
    lResultCode = Err.Number
    sResultDesc = "[DISPATCH] " & Left(Err.Description, 200)
    EE_SendOne = False
End Function


' =============================================================================
'  SECTION 8 - SEND QUEUE
' =============================================================================

' M19-S004: AAM_Email_SendQueued
' Attempts one send per eligible (PENDING or retry-eligible FAILED) item.
' A successful send drops the item from the queue; a failure updates its
' Status/Attempts/ResultCode/ResultDesc in place for the next call, up to
' MAX_RETRY, after which it is marked DEAD and no longer retried. Never
' loops or blocks waiting to retry - exactly one pass per call.
Public Function AAM_Email_SendQueued() As Long
    On Error GoTo ErrExit
    Dim aQueue()    As String
    Dim n           As Long
    Dim lMaxRetry   As Long
    Dim aKept()     As String
    Dim nKept       As Long
    Dim lSent       As Long
    Dim lFailed     As Long
    Dim i           As Long
    Dim aFld()      As String
    Dim aRec()      As String
    Dim sStatus     As String
    Dim lAttempts   As Long
    Dim lResultCode As Long
    Dim sResultDesc As String
    Dim bOk         As Boolean
    Dim s           As EE_Settings

    AAM_Email_SendQueued = 0
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function

    aQueue = EE_LoadQueue(n)
    If n = 0 Then Exit Function

    lMaxRetry = CLng(Val(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_MAX_RETRY, EE_DEFAULT_MAX_RETRY)))
    If lMaxRetry <= 0 Then lMaxRetry = CLng(Val(EE_DEFAULT_MAX_RETRY))

    ' Resolved once for the whole pass - see EE_LoadSettings.
    s = EE_LoadSettings()

    ' A locked password cannot authenticate. Attempting the pass anyway would
    ' fail every item on SMTP auth and march the whole queue toward DEAD, so
    ' the pass is abandoned before the first attempt and the queue is left
    ' untouched for the next activated session. Outlook needs no credentials,
    ' and an AUTO pass with no SMTP server configured routes to Outlook.
    If s.PassLocked Then
        If s.Transport = EE_TRANSPORT_CDO Or _
           (s.Transport = EE_TRANSPORT_AUTO And Len(s.Server) > 0 And Len(s.FromAddr) > 0) Then
            AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_LAST_STATUS, "LOCKED", False
            AAM_ErrLog_Write EE_MOD, "AAM_Email_SendQueued", 0, _
                "SMTP password is sealed to the license server and no fragment is " & _
                "present in this session - " & n & " item(s) left queued, nothing attempted.", _
                "WARN"
            Exit Function
        End If
    End If

    ReDim aKept(n - 1)
    nKept = 0
    lSent = 0
    lFailed = 0

    For i = 0 To n - 1
        aFld = Split(aQueue(i), EE_FieldDelim())
        aRec = EE_NormalizeRecord(aFld)
        sStatus = aRec(6)
        lAttempts = CLng(Val(aRec(7)))

        If sStatus = "DEAD" Then
            ' Retained as-is for diagnostics - never retried again.
            aKept(nKept) = Join(aRec, EE_FieldDelim())
            nKept = nKept + 1
            GoTo NextItem
        End If

        If sStatus = "FAILED" And lAttempts >= lMaxRetry Then
            ' Exceeded the retry budget on a prior pass - mark DEAD and log once.
            aRec(6) = "DEAD"
            aKept(nKept) = Join(aRec, EE_FieldDelim())
            nKept = nKept + 1
            AAM_ErrLog_Write EE_MOD, "AAM_Email_SendQueued", CLng(Val(aRec(8))), _
                              "Dropped after " & lAttempts & " attempt(s): " & aRec(9), "ERROR"
            GoTo NextItem
        End If

        bOk = EE_SendOne(s, aRec(1), aRec(2), aRec(3), aRec(4), _
                          (aRec(5) = "1"), aRec(10), lResultCode, sResultDesc)

        If bOk Then
            lSent = lSent + 1
            ' Sent - dropped from the queue, not carried forward.
        Else
            lFailed = lFailed + 1
            aRec(6) = "FAILED"
            aRec(7) = CStr(lAttempts + 1)
            aRec(8) = CStr(lResultCode)
            aRec(9) = EE_Sanitize(sResultDesc)
            aKept(nKept) = Join(aRec, EE_FieldDelim())
            nKept = nKept + 1
        End If
NextItem:
    Next i

    EE_SaveQueue aKept, nKept

    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_LAST_SEND_ON, Trim(Str(CDbl(Now()))), False
    If lSent > 0 And lFailed = 0 Then
        AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_LAST_STATUS, "SUCCESS", False
    ElseIf lSent > 0 And lFailed > 0 Then
        AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_LAST_STATUS, "PARTIAL", False
    ElseIf lSent = 0 And lFailed > 0 Then
        AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_LAST_STATUS, "FAILED", False
    End If

    If lSent > 0 Or lFailed > 0 Then
        AAM_Bootstrap_LogStep EE_MOD, "AAM_Email_SendQueued", _
            "Sent " & lSent & " message(s), " & lFailed & " failed"
    End If

    AAM_Email_SendQueued = lSent
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_SendQueued", Err.Number, Err.Description, "ERROR"
    AAM_Email_SendQueued = 0
End Function


' =============================================================================
'  SECTION 9 - STATE / QUERY
' =============================================================================

' M19-F013: AAM_Email_GetQueueCount
Public Function AAM_Email_GetQueueCount() As Long
    On Error GoTo ErrExit
    Dim n As Long
    EE_LoadQueue n
    AAM_Email_GetQueueCount = n
    Exit Function
ErrExit:
    AAM_Email_GetQueueCount = 0
End Function


' M19-F014: AAM_Email_GetPendingCount
' Counts items still eligible for a send attempt (PENDING or retryable FAILED).
Public Function AAM_Email_GetPendingCount() As Long
    On Error GoTo ErrExit
    Dim aQueue() As String
    Dim n        As Long
    Dim i        As Long
    Dim c        As Long
    Dim aFld()   As String
    Dim sStat    As String

    aQueue = EE_LoadQueue(n)
    c = 0
    For i = 0 To n - 1
        aFld = Split(aQueue(i), EE_FieldDelim())
        sStat = EE_Fld(aFld, 6)
        If sStat = "PENDING" Or sStat = "FAILED" Then c = c + 1
    Next i
    AAM_Email_GetPendingCount = c
    Exit Function
ErrExit:
    AAM_Email_GetPendingCount = 0
End Function


' M19-F015: AAM_Email_GetQueueSnapshot
' Fills aOut() with one human-readable diagnostic line per queued item:
' "<To>|<Status>|Attempts=<n>|Att=<count>|Result=<code>|<desc>".
' Returns the row count.
Public Function AAM_Email_GetQueueSnapshot(ByRef aOut() As String) As Long
    On Error GoTo ErrExit
    Dim aQueue() As String
    Dim n        As Long
    Dim i        As Long
    Dim aFld()   As String
    Dim sAtt     As String
    Dim lAttCnt  As Long

    aQueue = EE_LoadQueue(n)
    If n = 0 Then
        ReDim aOut(0)
        AAM_Email_GetQueueSnapshot = 0
        Exit Function
    End If

    ReDim aOut(n - 1)
    For i = 0 To n - 1
        aFld = Split(aQueue(i), EE_FieldDelim())
        sAtt = Trim(EE_Fld(aFld, 10))
        If Len(sAtt) = 0 Then
            lAttCnt = 0
        Else
            lAttCnt = UBound(Split(sAtt, EE_ATTACH_DELIM)) + 1
        End If

        aOut(i) = EE_Fld(aFld, 1) & "|" & EE_Fld(aFld, 6) & _
                  "|Attempts=" & EE_Fld(aFld, 7) & _
                  "|Att=" & lAttCnt & _
                  "|Result=" & EE_Fld(aFld, 8) & "|" & EE_Fld(aFld, 9)
    Next i
    AAM_Email_GetQueueSnapshot = n
    Exit Function

ErrExit:
    ReDim aOut(0)
    AAM_Email_GetQueueSnapshot = 0
End Function


' M19-F016: AAM_Email_GetStatus
Public Function AAM_Email_GetStatus() As String
    On Error GoTo ErrExit
    Dim sStatus As String
    Dim dSerial As Double
    Dim sOn     As String

    sStatus = AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_LAST_STATUS, "NEVER")
    dSerial = Val(AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_LAST_SEND_ON, "0"))

    If dSerial > 0 Then
        sOn = Format$(CDate(dSerial), "mm/dd/yyyy hh:nn:ss")
    Else
        sOn = "(never)"
    End If

    AAM_Email_GetStatus = "Email: " & sStatus & " - last send attempt " & sOn & _
        " - " & AAM_Email_GetQueueCount() & " item(s) in queue (" & _
        AAM_Email_GetPendingCount() & " pending/retry)"

    ' Costs nothing when locked - no Seal B key is derived in that state.
    If Not AAM_Vault_HasFragment() Then
        Dim sIgnored As String
        sIgnored = AAM_RetrieveSecret(EE_MOD, EE_KEY_SMTP_PASS)
        If AAM_Vault_LastSecretState() = "LOCKED" Then
            AAM_Email_GetStatus = AAM_Email_GetStatus & _
                " - SMTP credentials unavailable (no connection to the license server)"
        End If
    End If
    Exit Function

ErrExit:
    AAM_Email_GetStatus = "Email: (status unavailable)"
End Function


' M19-S005: AAM_Email_ClearQueue
Public Function AAM_Email_ClearQueue() As Boolean
    On Error GoTo ErrExit
    AAM_Email_ClearQueue = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function

    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_QUEUE, "", False
    AAM_Bootstrap_LogStep EE_MOD, "AAM_Email_ClearQueue", "Queue cleared manually"
    AAM_Email_ClearQueue = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_ClearQueue", Err.Number, Err.Description, "ERROR"
    AAM_Email_ClearQueue = False
End Function


' =============================================================================
'  SECTION 10 - ADMIN SETTERS
' =============================================================================

' M19-S006: AAM_Email_SetTransport
' Accepts "CDO", "OUTLOOK" or "AUTO" (case-insensitive).
Public Function AAM_Email_SetTransport(ByVal sTransport As String) As Boolean
    On Error GoTo ErrExit
    Dim sT As String

    AAM_Email_SetTransport = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function

    sT = UCase(Trim(sTransport))
    Select Case sT
        Case EE_TRANSPORT_CDO, EE_TRANSPORT_OUTLOOK, EE_TRANSPORT_AUTO
            AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_TRANSPORT, sT, False
            AAM_Email_SetTransport = True
        Case Else
            AAM_ErrLog_Warning EE_MOD, "AAM_Email_SetTransport", _
                                "Rejected - unknown transport: " & sTransport
    End Select
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_SetTransport", Err.Number, Err.Description, "ERROR"
    AAM_Email_SetTransport = False
End Function


' M19-S007: AAM_Email_SetSmtpServer
Public Function AAM_Email_SetSmtpServer(ByVal sServer As String, _
                                         Optional ByVal lPort As Long = 465, _
                                         Optional ByVal bUseSsl As Boolean = True) As Boolean
    On Error GoTo ErrExit
    AAM_Email_SetSmtpServer = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function
    If Len(Trim(sServer)) = 0 Then Exit Function

    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_SMTP_SERVER, Trim(sServer), False
    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_SMTP_PORT, CStr(lPort), False
    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_SMTP_SSL, IIf(bUseSsl, "1", "0"), False
    AAM_Email_SetSmtpServer = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_SetSmtpServer", Err.Number, Err.Description, "ERROR"
    AAM_Email_SetSmtpServer = False
End Function


' M19-S008: AAM_Email_SetCredentials
' Stores through AAM_StoreSecret (direct Vault table write) - read back with
' AAM_RetrieveSecret, never AAM_Bootstrap_GetConfig; see the module header.
' The username is Seal A; the password is Seal B and therefore requires the
' license-server fragment. Without one the call writes NOTHING and returns
' False, so the caller never believes a half-stored credential pair was saved.
Public Function AAM_Email_SetCredentials(ByVal sUsername As String, _
                                          ByVal sPassword As String) As Boolean
    On Error GoTo ErrExit
    AAM_Email_SetCredentials = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function

    If Not AAM_Vault_HasFragment() Then
        AAM_ErrLog_Write EE_MOD, "AAM_Email_SetCredentials", 0, _
            "SMTP password requires the license-server fragment (Seal B) - " & _
            "nothing written. Activate this installation first.", "WARN"
        Exit Function
    End If

    AAM_StoreSecret EE_MOD, EE_KEY_SMTP_USER, sUsername
    AAM_StoreSecret EE_MOD, EE_KEY_SMTP_PASS, sPassword, AAM_SEAL_B

    ' A refused Seal B write leaves the old password in place; report the
    ' failure rather than the intent.
    If AAM_Vault_LastSecretState() <> "OK" Then
        AAM_ErrLog_Write EE_MOD, "AAM_Email_SetCredentials", 0, _
            "Seal B write did not complete (state=" & AAM_Vault_LastSecretState() & _
            ") - password NOT updated.", "WARN"
        Exit Function
    End If

    AAM_Email_SetCredentials = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_SetCredentials", Err.Number, Err.Description, "ERROR"
    AAM_Email_SetCredentials = False
End Function


' M19-S009: AAM_Email_SetFromAddress
Public Function AAM_Email_SetFromAddress(ByVal sAddress As String, _
                                          Optional ByVal sName As String = "") As Boolean
    On Error GoTo ErrExit
    AAM_Email_SetFromAddress = False
    If Not m_IsEnabled Or Not m_Initialised Then Exit Function
    If Not EE_ValidateAddress(sAddress) Then Exit Function

    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_FROM_ADDR, Trim(sAddress), False
    AAM_Bootstrap_WriteConfig EE_MOD, EE_KEY_FROM_NAME, Trim(sName), False
    AAM_Email_SetFromAddress = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write EE_MOD, "AAM_Email_SetFromAddress", Err.Number, Err.Description, "ERROR"
    AAM_Email_SetFromAddress = False
End Function


' =============================================================================
'  SECTION 11 - STATE ACCESSORS
' =============================================================================

' M19-F017: AAM_Email_IsEnabled
Public Function AAM_Email_IsEnabled() As Boolean
    AAM_Email_IsEnabled = m_IsEnabled
End Function

' M19-F018: AAM_Email_IsInitialised
Public Function AAM_Email_IsInitialised() As Boolean
    AAM_Email_IsInitialised = m_Initialised
End Function

' M19-F019: AAM_Email_GetVersion
Public Function AAM_Email_GetVersion() As String
    AAM_Email_GetVersion = EE_VERSION
End Function


' =============================================================================
'  SECTION 12 - DEBUG
' =============================================================================

' M19-S010: AAM_Email_DebugDump
Public Sub AAM_Email_DebugDump()
    On Error Resume Next
    Dim aSnap() As String
    Dim n       As Long
    Dim i       As Long

    Debug.Print "=== EMAIL_ENGINE Debug Dump ==="
    Debug.Print "Version      : " & EE_VERSION
    Debug.Print "Initialised  : " & m_Initialised
    Debug.Print "Enabled      : " & m_IsEnabled
    Debug.Print "Transport    : " & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_TRANSPORT, EE_TRANSPORT_AUTO)
    Debug.Print "SMTP Server  : " & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_SERVER, "") & _
                ":" & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_SMTP_PORT, EE_DEFAULT_PORT)
    Debug.Print "From         : " & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_FROM_ADDR, "")
    Debug.Print "Status       : " & AAM_Email_GetStatus()
    Debug.Print "Max Queue    : " & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_MAX_QUEUE, EE_DEFAULT_MAX_QUEUE)
    Debug.Print "Max Retry    : " & AAM_Bootstrap_GetConfig(EE_MOD, EE_KEY_MAX_RETRY, EE_DEFAULT_MAX_RETRY)

    n = AAM_Email_GetQueueSnapshot(aSnap)
    Debug.Print "Queue Items  : " & n
    For i = 0 To n - 1
        Debug.Print "  " & aSnap(i)
    Next i
    Debug.Print "================================"
End Sub
