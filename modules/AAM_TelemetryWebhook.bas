Attribute VB_Name = "AAM_TelemetryWebhook"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_TelemetryWebhook.bas  |  AccessAdvancedMods  |  Mod #16
'  ModID      : TELEMETRY
'  Version    : 1.0
'  Tier       : 3 - Business
'  INIT_ORDER : 16
'  Depends On : ERROR_LOGGER
'  Purpose
'  -------
'  Queues usage/error telemetry events locally and pushes them to a
'  configurable webhook. If the endpoint is unreachable the queue is left
'  intact and retried on the next AAM_Telemetry_Flush call (typically next
'  session's startup) - never blocks or loops in real time.
'
'  NO NEW TABLE: state (queue + webhook URL + flush status) is scalar/text,
'  so it lives entirely in AAM_tbl_FrameworkConfig under ModName=TELEMETRY,
'  consistent with the single-table rule.
'
'  Key config entries (AAM_tbl_FrameworkConfig, ModName=TELEMETRY)
'  -----------------------------------------------------------------
'  IS_ENABLED        - Boolean gate (owned by Bootstrap REGISTRY, not this mod)
'  WEBHOOK_URL        - HTTPS endpoint events are POSTed to as a JSON array
'  QUEUE              - pending events, Chr(30)-delimited records of
'                        Chr(31)-delimited fields (Timestamp/EventType/Mod/Detail)
'  MAX_QUEUE_SIZE      - cap on pending events; oldest dropped (FIFO) beyond it
'  LAST_FLUSH_ON       - locale-invariant date serial (Str/Val pattern) of last attempt
'  LAST_FLUSH_STATUS   - "NEVER" / "SUCCESS" / "FAILED"
'  RETRY_COUNT         - consecutive failed flush attempts
'  HTTP_TIMEOUT_MS      - ServerXMLHTTP timeout, all four stages
'
'  Public API
'  ----------
'  AAM_Telemetry_LogEvent(sEventType, sModName, [sDetail])  As Boolean
'  AAM_Telemetry_Flush()                                    As Boolean
'  AAM_Telemetry_GetQueueCount()                            As Long
'  AAM_Telemetry_GetStatus()                                As String
'  AAM_Telemetry_SetWebhookURL(sURL)                        As Boolean
'  AAM_Telemetry_ClearQueue()                               As Boolean
'  AAM_Telemetry_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_Telemetry_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - Chr(30)/Chr(31) (ASCII record/unit separators) used as delimiters so
'    free-text Detail values can never collide with the framing; LogEvent
'    strips any stray Chr(30)/Chr(31) from inputs before enqueueing anyway.
'  - JSON body is built manually (no external library available) with a
'    minimal escaper - fine for the small key/value shape sent here.
'  - Late-bound MSXML2.ServerXMLHTTP; TLS 1.2 forced via SetOption 2, 2048;
'    a failed/unreachable POST is a WARNING, not an ERROR - offline is an
'    expected, recoverable state for this mod.
'  - No dependency on Gatekeeper: DEPENDS_ON is ERROR_LOGGER only per the
'    registry, so admin-style calls (SetWebhookURL/ClearQueue) are not
'    role-gated here.
' =============================================================================


' =============================================================================
'  SECTION 1 - CONSTANTS & MODULE STATE
' =============================================================================

' M16: Module constants
Private Const TW_MOD     As String = "TELEMETRY"
Private Const TW_VERSION As String = "1.0"

' Config keys
Private Const TW_KEY_WEBHOOK_URL    As String = "WEBHOOK_URL"
Private Const TW_KEY_QUEUE          As String = "QUEUE"
Private Const TW_KEY_MAX_QUEUE      As String = "MAX_QUEUE_SIZE"
Private Const TW_KEY_LAST_FLUSH_ON  As String = "LAST_FLUSH_ON"
Private Const TW_KEY_LAST_STATUS    As String = "LAST_FLUSH_STATUS"
Private Const TW_KEY_RETRY_COUNT    As String = "RETRY_COUNT"
Private Const TW_KEY_HTTP_TIMEOUT   As String = "HTTP_TIMEOUT_MS"

Private Const TW_DEFAULT_MAX_QUEUE As String = "500"
Private Const TW_DEFAULT_TIMEOUT   As String = "8000"

' Delimiters (ASCII unit/record separators - never appear in normal text)
' Chr(31)/Chr(30) can't be written as literals in a Const, so they're
' returned by TW_FieldDelim()/TW_RecDelim() in Section 3 instead.

' Module state
Private m_IsEnabled   As Boolean
Private m_Initialised As Boolean


' =============================================================================
'  SECTION 2 - INITIALISATION
' =============================================================================

' M16-S001: AAM_Initialize_TELEMETRY
' Called by Bootstrap at INIT_ORDER 16.
Public Sub AAM_Initialize_TELEMETRY()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    m_IsEnabled = True

    ' Seed default config keys (idempotent - UpsertConfig inserts only if absent)
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_WEBHOOK_URL, "", False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_QUEUE, "", False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_MAX_QUEUE, TW_DEFAULT_MAX_QUEUE, False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_LAST_FLUSH_ON, "", False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_LAST_STATUS, "NEVER", False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_RETRY_COUNT, "0", False, False
    AAM_Bootstrap_UpsertConfig TW_MOD, TW_KEY_HTTP_TIMEOUT, TW_DEFAULT_TIMEOUT, False, False

    m_Initialised = True
    AAM_Bootstrap_LogStep TW_MOD, "AAM_Initialize_TELEMETRY", "OK v" & TW_VERSION
    Exit Sub

ErrExit:
    m_Initialised = False
    AAM_ErrLog_Write TW_MOD, "AAM_Initialize_TELEMETRY", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 3 - DELIMITER HELPERS
' =============================================================================

' M16-F001: TW_FieldDelim (private) - Chr(31), unit separator
Private Function TW_FieldDelim() As String
    TW_FieldDelim = Chr(31)
End Function

' M16-F002: TW_RecDelim (private) - Chr(30), record separator
Private Function TW_RecDelim() As String
    TW_RecDelim = Chr(30)
End Function

' M16-F003: TW_Sanitize (private)
' Strips delimiter characters from free-text input before enqueueing.
Private Function TW_Sanitize(ByVal s As String) As String
    Dim sOut As String
    sOut = Replace(s, TW_FieldDelim(), " ")
    sOut = Replace(sOut, TW_RecDelim(), " ")
    TW_Sanitize = sOut
End Function


' =============================================================================
'  SECTION 4 - QUEUE LOAD / SAVE
' =============================================================================

' M16-F004: TW_LoadQueue (private)
' Returns the pending queue as an array of records; n = element count (0 if empty).
Private Function TW_LoadQueue(ByRef n As Long) As String()
    Dim sQueue As String
    Dim aOut() As String
    sQueue = AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_QUEUE, "")

    If Len(sQueue) = 0 Then
        n = 0
        ReDim aOut(0)
        TW_LoadQueue = aOut
        Exit Function
    End If

    aOut = Split(sQueue, TW_RecDelim())
    n = UBound(aOut) - LBound(aOut) + 1
    TW_LoadQueue = aOut
End Function


' M16-S002: TW_SaveQueue (private)
' Joins an array of records back into the QUEUE config value.
Private Sub TW_SaveQueue(ByRef aRecs() As String, ByVal n As Long)
    If n <= 0 Then
        AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_QUEUE, "", False
        Exit Sub
    End If

    Dim aTrim() As String
    ReDim aTrim(n - 1)
    Dim i As Long
    For i = 0 To n - 1
        aTrim(i) = aRecs(i)
    Next i

    AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_QUEUE, Join(aTrim, TW_RecDelim()), False
End Sub


' =============================================================================
'  SECTION 5 - ENQUEUE
' =============================================================================

' M16-S003: AAM_Telemetry_LogEvent
' Enqueues a telemetry event. Persists immediately; does not attempt to send.
' Caps at MAX_QUEUE_SIZE, dropping the oldest event(s) first (FIFO).
Public Function AAM_Telemetry_LogEvent(ByVal sEventType As String, _
                                        ByVal sModName As String, _
                                        Optional ByVal sDetail As String = "") As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Telemetry_LogEvent = False
        Exit Function
    End If

    Dim sRecord As String
    sRecord = Trim(Str(CDbl(Now()))) & TW_FieldDelim() & _
              TW_Sanitize(sEventType) & TW_FieldDelim() & _
              TW_Sanitize(sModName) & TW_FieldDelim() & _
              TW_Sanitize(sDetail)

    Dim aQueue() As String
    Dim n As Long
    aQueue = TW_LoadQueue(n)

    ReDim Preserve aQueue(n)
    aQueue(n) = sRecord
    n = n + 1

    Dim lMax As Long
    lMax = CLng(Val(AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_MAX_QUEUE, TW_DEFAULT_MAX_QUEUE)))
    If lMax <= 0 Then lMax = CLng(Val(TW_DEFAULT_MAX_QUEUE))

    If n > lMax Then
        Dim lDrop As Long
        lDrop = n - lMax
        Dim aKept() As String
        ReDim aKept(lMax - 1)
        Dim i As Long
        For i = 0 To lMax - 1
            aKept(i) = aQueue(i + lDrop)
        Next i
        aQueue = aKept
        n = lMax
        AAM_ErrLog_Warning TW_MOD, "AAM_Telemetry_LogEvent", _
                            "Queue cap reached - dropped " & lDrop & " oldest event(s)"
    End If

    TW_SaveQueue aQueue, n
    AAM_Telemetry_LogEvent = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write TW_MOD, "AAM_Telemetry_LogEvent", Err.Number, Err.Description, "ERROR"
    AAM_Telemetry_LogEvent = False
End Function


' =============================================================================
'  SECTION 6 - TRANSPORT (late-bound)
' =============================================================================

' M16-F005: TW_JsonEscape (private)
' Minimal JSON string escaper - no external dependency.
Private Function TW_JsonEscape(ByVal s As String) As String
    Dim sOut As String
    sOut = Replace(s, "\", "\\")
    sOut = Replace(sOut, """", "\""")
    sOut = Replace(sOut, vbCrLf, "\n")
    sOut = Replace(sOut, vbCr, "\n")
    sOut = Replace(sOut, vbLf, "\n")
    sOut = Replace(sOut, vbTab, "\t")
    TW_JsonEscape = sOut
End Function


' M16-F006: TW_BuildBody (private)
' Builds a JSON array body from queue records.
Private Function TW_BuildBody(ByRef aRecs() As String, ByVal n As Long) As String
    Dim sBody As String
    Dim aFld() As String
    Dim i As Long
    sBody = "["
    For i = 0 To n - 1
        aFld = Split(aRecs(i), TW_FieldDelim())
        sBody = sBody & "{""ts"":""" & TW_JsonEscape(CStr(aFld(0))) & """" & _
                ",""event"":""" & TW_JsonEscape(CStr(aFld(1))) & """" & _
                ",""mod"":""" & TW_JsonEscape(CStr(aFld(2))) & """" & _
                ",""detail"":""" & TW_JsonEscape(CStr(aFld(3))) & """}"
        If i < n - 1 Then sBody = sBody & ","
    Next i
    sBody = sBody & "]"
    TW_BuildBody = sBody
End Function


' M16-F007: TW_Post (private)
' HTTP POST via late-bound MSXML2.ServerXMLHTTP. True only on HTTP 2xx.
Private Function TW_Post(ByVal sUrl As String, ByVal sBody As String) As Boolean
    On Error GoTo ErrHandler
    TW_Post = False

    Dim lTo As Long
    lTo = CLng(Val(AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_HTTP_TIMEOUT, TW_DEFAULT_TIMEOUT)))
    If lTo <= 0 Then lTo = CLng(Val(TW_DEFAULT_TIMEOUT))

    Dim oHttp As Object
    Set oHttp = CreateObject("MSXML2.ServerXMLHTTP")

    On Error Resume Next
    oHttp.SetOption 2, 2048          ' SXH_OPTION_SECURE_PROTOCOLS = TLS 1.2
    oHttp.setTimeouts lTo, lTo, lTo, lTo
    On Error GoTo ErrHandler

    oHttp.Open "POST", sUrl, False
    oHttp.setRequestHeader "Content-Type", "application/json"
    oHttp.send sBody

    TW_Post = (oHttp.Status >= 200 And oHttp.Status <= 299)
    If Not TW_Post Then
        AAM_ErrLog_Warning TW_MOD, "TW_Post", "HTTP " & oHttp.Status & " from " & sUrl
    End If

    Set oHttp = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write TW_MOD, "TW_Post", Err.Number, Err.Description, "WARNING"
    Set oHttp = Nothing
    TW_Post = False
End Function


' =============================================================================
'  SECTION 7 - FLUSH
' =============================================================================

' M16-S004: AAM_Telemetry_Flush
' Attempts to send the queue to WEBHOOK_URL. On success, clears the queue.
' On failure, the queue is left intact for retry on the next call (typically
' next session's startup) - never loops or blocks waiting to retry.
Public Function AAM_Telemetry_Flush() As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Telemetry_Flush = False
        Exit Function
    End If

    Dim aQueue() As String
    Dim n As Long
    aQueue = TW_LoadQueue(n)

    If n = 0 Then
        AAM_Telemetry_Flush = True
        Exit Function
    End If

    Dim sUrl As String
    sUrl = Trim(AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_WEBHOOK_URL, ""))
    If Len(sUrl) = 0 Then
        AAM_ErrLog_Warning TW_MOD, "AAM_Telemetry_Flush", "WEBHOOK_URL not configured - queue retained"
        AAM_Telemetry_Flush = False
        Exit Function
    End If

    Dim sBody As String
    sBody = TW_BuildBody(aQueue, n)

    AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_LAST_FLUSH_ON, Trim(Str(CDbl(Now()))), False

    If TW_Post(sUrl, sBody) Then
        TW_SaveQueue aQueue, 0   ' clear queue
        AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_LAST_STATUS, "SUCCESS", False
        AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_RETRY_COUNT, "0", False
        AAM_Bootstrap_LogStep TW_MOD, "AAM_Telemetry_Flush", "Sent " & n & " event(s)"
        AAM_Telemetry_Flush = True
    Else
        Dim lRetry As Long
        lRetry = CLng(Val(AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_RETRY_COUNT, "0"))) + 1
        AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_LAST_STATUS, "FAILED", False
        AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_RETRY_COUNT, CStr(lRetry), False
        AAM_Telemetry_Flush = False
    End If
    Exit Function

ErrExit:
    AAM_ErrLog_Write TW_MOD, "AAM_Telemetry_Flush", Err.Number, Err.Description, "ERROR"
    AAM_Telemetry_Flush = False
End Function


' =============================================================================
'  SECTION 8 - STATE / QUERY
' =============================================================================

' M16-F008: AAM_Telemetry_GetQueueCount
Public Function AAM_Telemetry_GetQueueCount() As Long
    Dim n As Long
    TW_LoadQueue n
    AAM_Telemetry_GetQueueCount = n
End Function


' M16-F009: AAM_Telemetry_GetStatus
Public Function AAM_Telemetry_GetStatus() As String
    Dim sStatus As String, dSerial As Double, sOn As String
    sStatus = AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_LAST_STATUS, "NEVER")
    dSerial = Val(AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_LAST_FLUSH_ON, "0"))

    If dSerial > 0 Then
        sOn = Format$(CDate(dSerial), "mm/dd/yyyy hh:nn:ss")
    Else
        sOn = "(never)"
    End If

    AAM_Telemetry_GetStatus = "Telemetry: " & sStatus & " - last attempt " & sOn & _
        " - " & AAM_Telemetry_GetQueueCount() & " event(s) queued - retries " & _
        AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_RETRY_COUNT, "0")
End Function


' M16-S005: AAM_Telemetry_SetWebhookURL
Public Function AAM_Telemetry_SetWebhookURL(ByVal sURL As String) As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Telemetry_SetWebhookURL = False
        Exit Function
    End If
    If Len(Trim(sURL)) = 0 Then
        AAM_Telemetry_SetWebhookURL = False
        Exit Function
    End If

    AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_WEBHOOK_URL, Trim(sURL), False
    AAM_Telemetry_SetWebhookURL = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write TW_MOD, "AAM_Telemetry_SetWebhookURL", Err.Number, Err.Description, "ERROR"
    AAM_Telemetry_SetWebhookURL = False
End Function


' M16-S006: AAM_Telemetry_ClearQueue
Public Function AAM_Telemetry_ClearQueue() As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Telemetry_ClearQueue = False
        Exit Function
    End If

    AAM_Bootstrap_WriteConfig TW_MOD, TW_KEY_QUEUE, "", False
    AAM_Bootstrap_LogStep TW_MOD, "AAM_Telemetry_ClearQueue", "Queue cleared manually"
    AAM_Telemetry_ClearQueue = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write TW_MOD, "AAM_Telemetry_ClearQueue", Err.Number, Err.Description, "ERROR"
    AAM_Telemetry_ClearQueue = False
End Function


' =============================================================================
'  SECTION 9 - STATE ACCESSORS
' =============================================================================

' M16-F010: AAM_Telemetry_IsEnabled
Public Function AAM_Telemetry_IsEnabled() As Boolean
    AAM_Telemetry_IsEnabled = m_IsEnabled
End Function

' M16-F011: AAM_Telemetry_IsInitialised
Public Function AAM_Telemetry_IsInitialised() As Boolean
    AAM_Telemetry_IsInitialised = m_Initialised
End Function

' M16-F012: AAM_Telemetry_GetVersion
Public Function AAM_Telemetry_GetVersion() As String
    AAM_Telemetry_GetVersion = TW_VERSION
End Function


' =============================================================================
'  SECTION 10 - DEBUG
' =============================================================================

' M16-S007: AAM_Telemetry_DebugDump
Public Sub AAM_Telemetry_DebugDump()
    Debug.Print "=== TELEMETRY Debug Dump ==="
    Debug.Print "Version      : " & TW_VERSION
    Debug.Print "Initialised  : " & m_Initialised
    Debug.Print "Enabled      : " & m_IsEnabled
    Debug.Print "Webhook URL  : " & AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_WEBHOOK_URL, "")
    Debug.Print "Status       : " & AAM_Telemetry_GetStatus()
    Debug.Print "Max Queue    : " & AAM_Bootstrap_GetConfig(TW_MOD, TW_KEY_MAX_QUEUE, TW_DEFAULT_MAX_QUEUE)
    Debug.Print "============================="
End Sub
