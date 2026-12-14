Attribute VB_Name = "AAM_AIEngine"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_AIEngine.bas  |  AccessAdvancedMods  |  Mod #23
'  ModID      : AI_ENGINE
'  Version    : 1.0
'  Tier       : 4 - Enterprise
'  INIT_ORDER : 23
'  Depends On : AI_CONTEXT (registry seed - already enabled, no repoint needed)
'
'  Purpose
'  -------
'  The single outbound AI call point for the framework. It takes a prompt,
'  optionally wraps it in the context block produced by Mod #22, sends it to
'  the first healthy provider in a failover chain, and returns the reply text.
'  Nothing else in the framework should ever talk to a provider directly.
'
'  What it does
'  ------------
'  - Multi-provider registry with three request shapes: OPENAI (also covers
'    every OpenAI-compatible endpoint, including local Ollama / LM Studio),
'    ANTHROPIC, and AZURE (OpenAI shape, api-key header, api-version query).
'  - Ordered failover: PROVIDER_CHAIN is tried left to right; the first HTTP
'    2xx with a non-empty reply wins. A provider with no stored key, or with
'    ENABLED=0, is skipped without being counted as a failure.
'  - Token-budget guard: the assembled prompt is trimmed to MAX_PROMPT_CHARS
'    before it is ever sent, so a runaway context cannot produce a runaway
'    bill. MAX_TOKENS caps the reply side.
'  - Daily call cap: DAILY_CALL_LIMIT (0 = unlimited), counted per calendar
'    day in the config table, reset automatically on date rollover.
'  - API keys are never stored in plain text. They go through the Vault
'    (AAM_StoreSecret / AAM_RetrieveSecret => AES-256-CBC + PBKDF2) under
'    ConfigKey = KEY_<PROVIDER>.
'
'  NO NEW TABLE. Everything lives in AAM_tbl_FrameworkConfig.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ----------------------------------------
'  ModName = "AI_ENGINE"      own settings and run state, plus the sealed
'                             per-provider keys under KEY_<PROVIDER>
'                             (IsEncrypted = True).
'
'  ModName = "AI_PROVIDERS"   one row per provider
'    ConfigKey   = <PROVIDERNAME>
'    ConfigValue = pipe-delimited KEY=VALUE tokens (same convention as
'                  CTX_SCOPES / EXP_PROFILES / RPT_JOBS):
'      SHAPE=OPENAI|ANTHROPIC|AZURE   request/response format (required)
'      URL=<full endpoint>            required
'      MODEL=<model id>               required
'      MAXTOK=<n>                     optional, default MAX_TOKENS
'      TEMP=<0.0-2.0>                 optional, default TEMPERATURE
'      TIMEOUT=<ms>                   optional, default HTTP_TIMEOUT_MS
'      TOKKEY=<max_tokens>            optional, OPENAI/AZURE only. Newer
'                                     OpenAI reasoning models require
'                                     max_completion_tokens instead.
'      APIVER=<version>               ANTHROPIC: anthropic-version header.
'                                     AZURE: appended as ?api-version=
'      KEYREQ=1|0                     optional, default 1. Set 0 for local
'                                     endpoints that take no key.
'      ENABLED=1|0                    optional, default 1
'
'  Public API
'  ----------
'  AAM_Initialize_AI_ENGINE()
'  AAM_AI_SetProvider(sName, sSpec)             As Boolean
'  AAM_AI_GetProvider(sName)                    As String
'  AAM_AI_DeleteProvider(sName)                 As Boolean
'  AAM_AI_ListProviders()                       As String
'  AAM_AI_SetKey(sProvider, sApiKey)            As Boolean
'  AAM_AI_HasKey(sProvider)                     As Boolean
'  AAM_AI_ClearKey(sProvider)                   As Boolean
'  AAM_AI_SetChain(sChain)                      As Boolean
'  AAM_AI_GetChain()                            As String
'  AAM_AI_Ask(sPrompt, [sSystem], [sProvider])  As String
'  AAM_AI_AskWithContext(sQuestion, [sScope], [sProvider])   As String
'  AAM_AI_AskFromForm(frm, sQuestion, [sScope])              As String
'  AAM_AI_TestProvider(sProvider)               As Boolean
'  AAM_AI_GetLast() / AAM_AI_GetLastError()     As String
'  AAM_AI_GetStatus()                           As String
'  AAM_AI_GetCallsToday()                       As Long
'  AAM_AI_ResetUsage()
'  AAM_AIEng_IsEnabled() / _IsInitialised() / _GetVersion()
'  AAM_AI_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - Late-bound MSXML2.ServerXMLHTTP only. TLS 1.2 forced via SetOption 2,
'    2048 exactly as Heartbeat and Telemetry do.
'  - Config reads use dbOpenSnapshot (literal 2), read-only. No dbSeeChanges,
'    so no Error 3001 exposure on a table created in the same session.
'  - Numeric literals written into JSON go through AE_NumStr, which forces a
'    period decimal separator regardless of locale.
'  - Nullable reads use explicit If/Else, never IIf.
'  - Run-state writes use AAM_Bootstrap_WriteConfig. UpsertConfig is
'    insert-only and is used for seeding alone.
'  - The init sub does not read its own IS_ENABLED key; Bootstrap owns the
'    gate. Mods must not self-gate.
'  - Model ids in the seeded provider rows are starting defaults. Confirm
'    them against the provider's current model list and update with
'    AAM_AI_SetProvider before production use.
'
'  Deployment note
'  ---------------
'  The registry seeds AI_ENGINE with IS_ENABLED=False and DEPENDS_ON=
'  AI_CONTEXT. AI_CONTEXT is already enabled, so no dependency repoint is
'  needed - only:
'    AAM_Bootstrap_Run
'    AAM_Bootstrap_SetModEnabled "AI_ENGINE", True
'  then a full Access restart before verification.
' =============================================================================

Private Const AE_MOD_ID    As String = "AI_ENGINE"
Private Const AE_MOD_FILE  As String = "AAM_AIEngine"
Private Const AE_VERSION   As String = "1.0"
Private Const AE_PROV_NS   As String = "AI_PROVIDERS"
Private Const AE_CFG_TABLE As String = "AAM_tbl_FrameworkConfig"

Private Const AE_KEY_ENABLED    As String = "IS_ENABLED"
Private Const AE_KEY_CHAIN      As String = "PROVIDER_CHAIN"
Private Const AE_KEY_SYSTEM     As String = "DEFAULT_SYSTEM"
Private Const AE_KEY_MAXPROMPT  As String = "MAX_PROMPT_CHARS"
Private Const AE_KEY_MAXTOK     As String = "MAX_TOKENS"
Private Const AE_KEY_TEMP       As String = "TEMPERATURE"
Private Const AE_KEY_TIMEOUT    As String = "HTTP_TIMEOUT_MS"
Private Const AE_KEY_DAYLIMIT   As String = "DAILY_CALL_LIMIT"
Private Const AE_KEY_CTXSCOPE   As String = "CONTEXT_SCOPE"
Private Const AE_KEY_CALLSDATE  As String = "CALLS_DATE"
Private Const AE_KEY_CALLSTODAY As String = "CALLS_TODAY"
Private Const AE_KEY_LASTPROV   As String = "LAST_PROVIDER"
Private Const AE_KEY_LASTSTAT   As String = "LAST_STATUS"
Private Const AE_KEY_LASTON     As String = "LAST_CALL_ON"
Private Const AE_KEY_LASTTOK    As String = "LAST_TOKENS_EST"
Private Const AE_KEY_LASTERR    As String = "LAST_ERROR"

Private Const AE_SECRET_PFX As String = "KEY_"
Private Const AE_DEF_CHAIN  As String = "OPENAI;ANTHROPIC"
Private Const AE_DEF_SYSTEM As String = "You are a careful assistant embedded in a Microsoft Access application. Answer only from the supplied context. If the answer is not in the context, say so plainly."
Private Const AE_TRUNC_MARK As String = "... [prompt truncated to fit budget]"

Private m_bInitialised As Boolean
Private m_sLastReply   As String
Private m_sLastError   As String
Private m_sLastProv    As String


' =============================================================================
'  SECTION 1 - INITIALIZATION
' =============================================================================

' M23-S001: AAM_Initialize_AI_ENGINE
Public Sub AAM_Initialize_AI_ENGINE()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_ENABLED, "True", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_CHAIN, AE_DEF_CHAIN, False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_SYSTEM, AE_DEF_SYSTEM, False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_MAXPROMPT, "12000", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_MAXTOK, "1024", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_TEMP, "0.2", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_TIMEOUT, "60000", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_DAYLIMIT, "200", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_CTXSCOPE, "DEFAULT", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_CALLSDATE, "", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_CALLSTODAY, "0", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_LASTPROV, "", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_LASTSTAT, "IDLE", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_LASTON, "", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_LASTTOK, "0", False
    AAM_Bootstrap_UpsertConfig AE_MOD_ID, AE_KEY_LASTERR, "", False

    ' Seeded providers. Keys are NOT seeded - store them with AAM_AI_SetKey.
    AAM_Bootstrap_UpsertConfig AE_PROV_NS, "OPENAI", _
        "SHAPE=OPENAI|URL=https://api.openai.com/v1/chat/completions|" & _
        "MODEL=gpt-4o-mini|MAXTOK=1024|TEMP=0.2|TOKKEY=max_tokens|" & _
        "KEYREQ=1|ENABLED=1", False

    AAM_Bootstrap_UpsertConfig AE_PROV_NS, "ANTHROPIC", _
        "SHAPE=ANTHROPIC|URL=https://api.anthropic.com/v1/messages|" & _
        "MODEL=claude-sonnet-4-5|MAXTOK=1024|TEMP=0.2|APIVER=2023-06-01|" & _
        "KEYREQ=1|ENABLED=1", False

    AAM_Bootstrap_UpsertConfig AE_PROV_NS, "LOCAL", _
        "SHAPE=OPENAI|URL=http://localhost:11434/v1/chat/completions|" & _
        "MODEL=llama3.1|MAXTOK=1024|TEMP=0.2|TOKKEY=max_tokens|" & _
        "KEYREQ=0|ENABLED=0", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep AE_MOD_ID, "Initialize", _
        "AI_ENGINE v" & AE_VERSION & " ready."
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_Initialize_AI_ENGINE", _
        Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 - PRIVATE HELPERS
' =============================================================================

' M23-F001: AE_IsEnabled
Private Function AE_IsEnabled() As Boolean
    AE_IsEnabled = (UCase(Trim(AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_ENABLED))) = "TRUE")
End Function

' M23-F002: AE_Ready
Private Function AE_Ready() As Boolean
    AE_Ready = False
    If Not m_bInitialised Then Exit Function
    If Not AE_IsEnabled() Then Exit Function
    AE_Ready = True
End Function

' M23-F003: AE_StrConfig
Private Function AE_StrConfig(ByVal sKey As String, ByVal sDefault As String) As String
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(AE_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        AE_StrConfig = sDefault
    Else
        AE_StrConfig = sVal
    End If
End Function

' M23-F004: AE_LngConfig
Private Function AE_LngConfig(ByVal sKey As String, ByVal lDefault As Long) As Long
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(AE_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        AE_LngConfig = lDefault
    ElseIf Not IsNumeric(sVal) Then
        AE_LngConfig = lDefault
    Else
        AE_LngConfig = CLng(Val(sVal))
    End If
End Function

' M23-F005: AE_DblConfig
Private Function AE_DblConfig(ByVal sKey As String, ByVal dDefault As Double) As Double
    Dim sVal As String
    ' Val always parses with a period separator, whatever the locale is.
    sVal = Replace(Trim(AAM_Bootstrap_GetConfig(AE_MOD_ID, sKey)), ",", ".")
    If Len(sVal) = 0 Then
        AE_DblConfig = dDefault
    Else
        AE_DblConfig = Val(sVal)
    End If
End Function

' M23-F006: AE_NumStr
'  Renders a number for JSON with a period decimal separator, whatever the
'  machine locale is.
Private Function AE_NumStr(ByVal d As Double) As String
    Dim s As String
    s = Trim(Str(d))
    AE_NumStr = Replace(s, ",", ".")
End Function

' M23-F007: AE_NormName
Private Function AE_NormName(ByVal s As String) As String
    Dim sOut As String
    sOut = UCase(Trim(s))
    sOut = Replace(sOut, "|", "")
    sOut = Replace(sOut, ";", "")
    sOut = Replace(sOut, "'", "")
    AE_NormName = sOut
End Function

' M23-F008: AE_Token
'  Pulls a KEY=VALUE token out of a pipe-delimited spec string.
Private Function AE_Token(ByVal sSpec As String, ByVal sKey As String, _
                          ByVal sDefault As String) As String
    Dim aTok() As String
    Dim i      As Long
    Dim nPos   As Long
    Dim sTok   As String

    AE_Token = sDefault
    If Len(sSpec) = 0 Then Exit Function

    aTok = Split(sSpec, "|")
    For i = 0 To UBound(aTok)
        sTok = Trim(aTok(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sKey) Then
                AE_Token = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' M23-F009: AE_TokenLng
Private Function AE_TokenLng(ByVal sSpec As String, ByVal sKey As String, _
                             ByVal lDefault As Long) As Long
    Dim sVal As String
    sVal = Trim(AE_Token(sSpec, sKey, ""))
    If Len(sVal) = 0 Then
        AE_TokenLng = lDefault
    ElseIf Not IsNumeric(sVal) Then
        AE_TokenLng = lDefault
    Else
        AE_TokenLng = CLng(Val(sVal))
    End If
End Function

' M23-F010: AE_TokenDbl
Private Function AE_TokenDbl(ByVal sSpec As String, ByVal sKey As String, _
                             ByVal dDefault As Double) As Double
    Dim sVal As String
    sVal = Replace(Trim(AE_Token(sSpec, sKey, "")), ",", ".")
    If Len(sVal) = 0 Then
        AE_TokenDbl = dDefault
    Else
        AE_TokenDbl = Val(sVal)
    End If
End Function

' M23-F011: AE_TokenBool
Private Function AE_TokenBool(ByVal sSpec As String, ByVal sKey As String, _
                              ByVal bDefault As Boolean) As Boolean
    Dim sVal As String
    sVal = UCase(Trim(AE_Token(sSpec, sKey, "")))
    If sVal = "1" Or sVal = "TRUE" Or sVal = "YES" Then
        AE_TokenBool = True
    ElseIf sVal = "0" Or sVal = "FALSE" Or sVal = "NO" Then
        AE_TokenBool = False
    Else
        AE_TokenBool = bDefault
    End If
End Function

' M23-F012: AE_SafeStr
Private Function AE_SafeStr(ByVal s As String) As String
    AE_SafeStr = Replace(s, "'", "''")
End Function

' M23-S002: AE_SetLast
Private Sub AE_SetLast(ByVal sProvider As String, ByVal lTokens As Long, _
                       ByVal sStatus As String, ByVal sErrText As String)
    On Error Resume Next
    m_sLastProv = sProvider
    m_sLastError = sErrText
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_LASTPROV, sProvider, False
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_LASTTOK, CStr(lTokens), False
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_LASTSTAT, sStatus, False
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_LASTON, Trim(Str(CDbl(Now()))), False
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_LASTERR, Left(sErrText, 255), False
End Sub


' =============================================================================
'  SECTION 3 - PROVIDER REGISTRY
' =============================================================================

' M23-F013: AAM_AI_SetProvider
'  Creates or replaces a provider row. Validates the three mandatory tokens.
Public Function AAM_AI_SetProvider(ByVal sName As String, ByVal sSpec As String) As Boolean
    On Error GoTo Fail
    Dim sKey   As String
    Dim sShape As String

    AAM_AI_SetProvider = False
    If Not AE_Ready() Then Exit Function

    sKey = AE_NormName(sName)
    If Len(sKey) = 0 Then Exit Function

    sShape = UCase(Trim(AE_Token(sSpec, "SHAPE", "")))
    If sShape <> "OPENAI" And sShape <> "ANTHROPIC" And sShape <> "AZURE" Then
        AAM_ErrLog_Warning AE_MOD_FILE, "AAM_AI_SetProvider", _
            "Unknown SHAPE for provider " & sKey & ": '" & sShape & "'"
        Exit Function
    End If
    If Len(Trim(AE_Token(sSpec, "URL", ""))) = 0 Then Exit Function
    If Len(Trim(AE_Token(sSpec, "MODEL", ""))) = 0 Then Exit Function

    AAM_Bootstrap_WriteConfig AE_PROV_NS, sKey, sSpec, False
    AAM_AI_SetProvider = True
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_SetProvider", _
        Err.Number, Err.Description, "ERROR", "Provider=" & sName
End Function

' M23-F014: AAM_AI_GetProvider
Public Function AAM_AI_GetProvider(ByVal sName As String) As String
    AAM_AI_GetProvider = AAM_Bootstrap_GetConfig(AE_PROV_NS, AE_NormName(sName), "")
End Function

' M23-F015: AAM_AI_DeleteProvider
Public Function AAM_AI_DeleteProvider(ByVal sName As String) As Boolean
    On Error GoTo Fail
    Dim db   As Object
    Dim sKey As String

    AAM_AI_DeleteProvider = False
    If Not AE_Ready() Then Exit Function

    sKey = AE_NormName(sName)
    If Len(sKey) = 0 Then Exit Function

    Set db = CurrentDb()
    db.Execute "DELETE FROM " & AE_CFG_TABLE & _
               " WHERE ModName='" & AE_PROV_NS & "'" & _
               " AND ConfigKey='" & AE_SafeStr(sKey) & "'", 128
    AAM_Bootstrap_RefreshCacheEntry AE_PROV_NS, sKey, "", False
    Set db = Nothing

    AAM_AI_DeleteProvider = True
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_DeleteProvider", _
        Err.Number, Err.Description, "ERROR", "Provider=" & sName
    Set db = Nothing
End Function

' M23-F016: AE_ProviderNames (private)
'  Fills aNames with every provider row name. Returns the count.
Private Function AE_ProviderNames(ByRef aNames() As String) As Long
    On Error GoTo Fail
    Dim db  As Object
    Dim rs  As Object
    Dim lN  As Long

    lN = 0
    ReDim aNames(0 To 0)

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT ConfigKey FROM " & AE_CFG_TABLE & _
        " WHERE ModName='" & AE_PROV_NS & "' ORDER BY ConfigKey", 2)

    Do While Not rs.EOF
        ReDim Preserve aNames(0 To lN)
        aNames(lN) = Nz(rs.Fields("ConfigKey").Value, "")
        lN = lN + 1
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing: Set db = Nothing
    AE_ProviderNames = lN
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AE_ProviderNames", _
        Err.Number, Err.Description, "ERROR", ""
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    AE_ProviderNames = 0
End Function

' M23-F017: AAM_AI_ListProviders
Public Function AAM_AI_ListProviders() As String
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sOut     As String

    AAM_AI_ListProviders = ""
    lCnt = AE_ProviderNames(aNames)
    For i = 0 To lCnt - 1
        If Len(sOut) > 0 Then sOut = sOut & ";"
        sOut = sOut & aNames(i)
    Next i
    AAM_AI_ListProviders = sOut
End Function

' M23-F018: AAM_AI_SetChain
Public Function AAM_AI_SetChain(ByVal sChain As String) As Boolean
    On Error GoTo Fail
    AAM_AI_SetChain = False
    If Not AE_Ready() Then Exit Function
    If Len(Trim(sChain)) = 0 Then Exit Function

    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CHAIN, UCase(Trim(sChain)), False
    AAM_AI_SetChain = True
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_SetChain", _
        Err.Number, Err.Description, "ERROR", ""
End Function

' M23-F019: AAM_AI_GetChain
Public Function AAM_AI_GetChain() As String
    AAM_AI_GetChain = AE_StrConfig(AE_KEY_CHAIN, AE_DEF_CHAIN)
End Function


' =============================================================================
'  SECTION 4 - KEY MANAGEMENT (Vault-sealed)
' =============================================================================

' M23-F020: AAM_AI_SetKey
Public Function AAM_AI_SetKey(ByVal sProvider As String, ByVal sApiKey As String) As Boolean
    On Error GoTo Fail
    Dim sKey As String

    AAM_AI_SetKey = False
    If Not AE_Ready() Then Exit Function

    sKey = AE_NormName(sProvider)
    If Len(sKey) = 0 Then Exit Function

    AAM_StoreSecret AE_MOD_ID, AE_SECRET_PFX & sKey, sApiKey
    AAM_AI_SetKey = True
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_SetKey", _
        Err.Number, Err.Description, "ERROR", "Provider=" & sProvider
End Function

' M23-F021: AE_GetKey (private)
Private Function AE_GetKey(ByVal sProvider As String) As String
    On Error Resume Next
    AE_GetKey = AAM_RetrieveSecret(AE_MOD_ID, AE_SECRET_PFX & AE_NormName(sProvider))
End Function

' M23-F022: AAM_AI_HasKey
Public Function AAM_AI_HasKey(ByVal sProvider As String) As Boolean
    AAM_AI_HasKey = (Len(Trim(AE_GetKey(sProvider))) > 0)
End Function

' M23-F023: AAM_AI_ClearKey
Public Function AAM_AI_ClearKey(ByVal sProvider As String) As Boolean
    On Error GoTo Fail
    AAM_AI_ClearKey = False
    If Not AE_Ready() Then Exit Function

    AAM_StoreSecret AE_MOD_ID, AE_SECRET_PFX & AE_NormName(sProvider), ""
    AAM_AI_ClearKey = True
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_ClearKey", _
        Err.Number, Err.Description, "ERROR", "Provider=" & sProvider
End Function


' =============================================================================
'  SECTION 5 - USAGE GUARD
' =============================================================================

' M23-F024: AE_TodayStamp (private)
Private Function AE_TodayStamp() As String
    AE_TodayStamp = Format(Date, "yyyy-mm-dd")
End Function

' M23-F025: AE_CallsToday (private)
'  Reads the counter, resetting it first if the stored date is not today.
Private Function AE_CallsToday() As Long
    On Error Resume Next
    Dim sStamp As String
    sStamp = Trim(AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_CALLSDATE))
    If sStamp <> AE_TodayStamp() Then
        AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CALLSDATE, AE_TodayStamp(), False
        AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CALLSTODAY, "0", False
        AE_CallsToday = 0
    Else
        AE_CallsToday = AE_LngConfig(AE_KEY_CALLSTODAY, 0)
    End If
End Function

' M23-F026: AE_UsageOK (private)
Private Function AE_UsageOK() As Boolean
    Dim lLimit As Long
    lLimit = AE_LngConfig(AE_KEY_DAYLIMIT, 0)
    If lLimit <= 0 Then
        AE_UsageOK = True
    Else
        AE_UsageOK = (AE_CallsToday() < lLimit)
    End If
End Function

' M23-S003: AE_CountCall (private)
Private Sub AE_CountCall()
    On Error Resume Next
    Dim lN As Long
    lN = AE_CallsToday() + 1
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CALLSTODAY, CStr(lN), False
End Sub

' M23-F027: AAM_AI_GetCallsToday
Public Function AAM_AI_GetCallsToday() As Long
    AAM_AI_GetCallsToday = AE_CallsToday()
End Function

' M23-S004: AAM_AI_ResetUsage
Public Sub AAM_AI_ResetUsage()
    On Error Resume Next
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CALLSDATE, AE_TodayStamp(), False
    AAM_Bootstrap_WriteConfig AE_MOD_ID, AE_KEY_CALLSTODAY, "0", False
End Sub


' =============================================================================
'  SECTION 6 - JSON (minimal, no external dependency)
' =============================================================================

' M23-F028: AE_JsonEsc (private)
Private Function AE_JsonEsc(ByVal s As String) As String
    Dim sOut As String
    sOut = Replace(s, "\", "\\")
    sOut = Replace(sOut, """", "\""")
    sOut = Replace(sOut, vbCrLf, "\n")
    sOut = Replace(sOut, vbCr, "\n")
    sOut = Replace(sOut, vbLf, "\n")
    sOut = Replace(sOut, vbTab, "\t")
    AE_JsonEsc = sOut
End Function

' M23-F029: AE_JsonStringAfter (private)
'  Reads the JSON string value of "<sMarker>": that appears at or after
'  lFrom. Handles \\ \" \n \r \t and \uXXXX. Returns "" when not found.
Private Function AE_JsonStringAfter(ByVal sJson As String, ByVal sMarker As String, _
                                    ByVal lFrom As Long) As String
    Dim lPos  As Long
    Dim lQ    As Long
    Dim i     As Long
    Dim ch    As String
    Dim nx    As String
    Dim sOut  As String

    AE_JsonStringAfter = ""
    If lFrom < 1 Then lFrom = 1

    lPos = InStr(lFrom, sJson, """" & sMarker & """", vbBinaryCompare)
    If lPos = 0 Then Exit Function

    ' Only accept a string value: between the marker and the opening quote
    ' there may be nothing but a colon and whitespace. A null or numeric
    ' value must not fall through to the next string in the document.
    i = lPos + Len(sMarker) + 2
    lQ = 0
    Do While i <= Len(sJson)
        ch = Mid(sJson, i, 1)
        If ch = """" Then
            lQ = i
            Exit Do
        ElseIf ch <> ":" And ch <> " " And ch <> vbTab And _
               ch <> vbCr And ch <> vbLf Then
            Exit Do
        End If
        i = i + 1
    Loop
    If lQ = 0 Then Exit Function

    i = lQ + 1
    Do While i <= Len(sJson)
        ch = Mid(sJson, i, 1)
        If ch = "\" Then
            nx = Mid(sJson, i + 1, 1)
            Select Case nx
                Case "n": sOut = sOut & vbCrLf: i = i + 2
                Case "r": i = i + 2
                Case "t": sOut = sOut & vbTab: i = i + 2
                Case "b", "f": i = i + 2
                Case "u"
                    On Error Resume Next
                    sOut = sOut & ChrW(CLng("&H" & Mid(sJson, i + 2, 4)))
                    On Error GoTo 0
                    i = i + 6
                Case Else
                    sOut = sOut & nx: i = i + 2
            End Select
        ElseIf ch = """" Then
            Exit Do
        Else
            sOut = sOut & ch
            i = i + 1
        End If
    Loop

    AE_JsonStringAfter = sOut
End Function

' M23-F030: AE_BuildBody (private)
Private Function AE_BuildBody(ByVal sShape As String, ByVal sSpec As String, _
                              ByVal sSystem As String, ByVal sUser As String) As String
    Dim sModel As String
    Dim lTok   As Long
    Dim dTemp  As Double
    Dim sTokKey As String
    Dim sBody  As String

    sModel = Trim(AE_Token(sSpec, "MODEL", ""))
    lTok = AE_TokenLng(sSpec, "MAXTOK", AE_LngConfig(AE_KEY_MAXTOK, 1024))
    dTemp = AE_TokenDbl(sSpec, "TEMP", AE_DblConfig(AE_KEY_TEMP, 0.2))
    sTokKey = Trim(AE_Token(sSpec, "TOKKEY", "max_tokens"))

    If sShape = "ANTHROPIC" Then
        sBody = "{""model"":""" & AE_JsonEsc(sModel) & """" & _
                ",""max_tokens"":" & CStr(lTok) & _
                ",""temperature"":" & AE_NumStr(dTemp)
        If Len(Trim(sSystem)) > 0 Then
            sBody = sBody & ",""system"":""" & AE_JsonEsc(sSystem) & """"
        End If
        sBody = sBody & ",""messages"":[{""role"":""user"",""content"":""" & _
                AE_JsonEsc(sUser) & """}]}"
    Else
        ' OPENAI and AZURE share the chat-completions body.
        sBody = "{"
        If sShape <> "AZURE" Then
            sBody = sBody & """model"":""" & AE_JsonEsc(sModel) & ""","
        End If
        sBody = sBody & """" & sTokKey & """:" & CStr(lTok) & _
                ",""temperature"":" & AE_NumStr(dTemp) & _
                ",""messages"":["
        If Len(Trim(sSystem)) > 0 Then
            sBody = sBody & "{""role"":""system"",""content"":""" & _
                    AE_JsonEsc(sSystem) & """},"
        End If
        sBody = sBody & "{""role"":""user"",""content"":""" & _
                AE_JsonEsc(sUser) & """}]}"
    End If

    AE_BuildBody = sBody
End Function

' M23-F031: AE_ExtractReply (private)
Private Function AE_ExtractReply(ByVal sShape As String, ByVal sJson As String) As String
    Dim lPos As Long

    AE_ExtractReply = ""
    If Len(sJson) = 0 Then Exit Function

    If sShape = "ANTHROPIC" Then
        lPos = InStr(1, sJson, """content""", vbBinaryCompare)
        If lPos = 0 Then lPos = 1
        AE_ExtractReply = AE_JsonStringAfter(sJson, "text", lPos)
    Else
        lPos = InStr(1, sJson, """message""", vbBinaryCompare)
        If lPos = 0 Then lPos = 1
        AE_ExtractReply = AE_JsonStringAfter(sJson, "content", lPos)
    End If
End Function

' M23-F032: AE_ExtractError (private)
Private Function AE_ExtractError(ByVal sJson As String) As String
    Dim lPos As Long
    Dim sMsg As String

    AE_ExtractError = ""
    If Len(sJson) = 0 Then Exit Function

    lPos = InStr(1, sJson, """error""", vbBinaryCompare)
    If lPos = 0 Then lPos = 1
    sMsg = AE_JsonStringAfter(sJson, "message", lPos)
    If Len(sMsg) = 0 Then sMsg = Left(sJson, 200)
    AE_ExtractError = sMsg
End Function


' =============================================================================
'  SECTION 7 - TRANSPORT (late-bound)
' =============================================================================

' M23-F033: AE_Send (private)
'  One attempt against one provider. True only on HTTP 2xx with a non-empty
'  reply. sReply and sErrText are returned to the caller either way.
Private Function AE_Send(ByVal sName As String, ByVal sSpec As String, _
                         ByVal sSystem As String, ByVal sUser As String, _
                         ByRef sReply As String, ByRef sErrText As String) As Boolean
    On Error GoTo ErrHandler

    Dim oHttp  As Object
    Dim sShape As String
    Dim sUrl   As String
    Dim sKey   As String
    Dim sBody  As String
    Dim sResp  As String
    Dim lTo    As Long
    Dim lStat  As Long

    AE_Send = False
    sReply = ""
    sErrText = ""

    sShape = UCase(Trim(AE_Token(sSpec, "SHAPE", "OPENAI")))
    sUrl = Trim(AE_Token(sSpec, "URL", ""))
    If Len(sUrl) = 0 Then
        sErrText = "Provider " & sName & " has no URL."
        Exit Function
    End If

    If sShape = "AZURE" Then
        Dim sVer As String
        sVer = Trim(AE_Token(sSpec, "APIVER", ""))
        If Len(sVer) > 0 And InStr(1, sUrl, "api-version=", vbBinaryCompare) = 0 Then
            If InStr(1, sUrl, "?", vbBinaryCompare) > 0 Then
                sUrl = sUrl & "&api-version=" & sVer
            Else
                sUrl = sUrl & "?api-version=" & sVer
            End If
        End If
    End If

    If AE_TokenBool(sSpec, "KEYREQ", True) Then
        sKey = Trim(AE_GetKey(sName))
        If Len(sKey) = 0 Then
            sErrText = "No API key stored for " & sName & "."
            Exit Function
        End If
    End If

    lTo = AE_TokenLng(sSpec, "TIMEOUT", AE_LngConfig(AE_KEY_TIMEOUT, 60000))
    If lTo <= 0 Then lTo = 60000

    sBody = AE_BuildBody(sShape, sSpec, sSystem, sUser)

    Set oHttp = CreateObject("MSXML2.ServerXMLHTTP")

    On Error Resume Next
    oHttp.SetOption 2, 2048          ' SXH_OPTION_SECURE_PROTOCOLS = TLS 1.2
    oHttp.setTimeouts lTo, lTo, lTo, lTo
    On Error GoTo ErrHandler

    oHttp.Open "POST", sUrl, False
    oHttp.setRequestHeader "Content-Type", "application/json"

    Select Case sShape
        Case "ANTHROPIC"
            oHttp.setRequestHeader "x-api-key", sKey
            oHttp.setRequestHeader "anthropic-version", _
                Trim(AE_Token(sSpec, "APIVER", "2023-06-01"))
        Case "AZURE"
            If Len(sKey) > 0 Then oHttp.setRequestHeader "api-key", sKey
        Case Else
            If Len(sKey) > 0 Then oHttp.setRequestHeader "Authorization", "Bearer " & sKey
    End Select

    oHttp.send sBody

    lStat = oHttp.Status
    sResp = oHttp.responseText
    Set oHttp = Nothing

    If lStat < 200 Or lStat > 299 Then
        sErrText = "HTTP " & lStat & " from " & sName & ": " & AE_ExtractError(sResp)
        Exit Function
    End If

    sReply = AE_ExtractReply(sShape, sResp)
    If Len(Trim(sReply)) = 0 Then
        sErrText = "Empty reply from " & sName & "."
        Exit Function
    End If

    AE_Send = True
    Exit Function

ErrHandler:
    sErrText = "Transport error on " & sName & ": " & Err.Number & " " & Err.Description
    AAM_ErrLog_Write AE_MOD_FILE, "AE_Send", Err.Number, Err.Description, _
        "WARNING", "Provider=" & sName
    Set oHttp = Nothing
    AE_Send = False
End Function


' =============================================================================
'  SECTION 8 - ASK
' =============================================================================

' M23-F034: AAM_AI_Ask
'  Sends sPrompt to the first healthy provider in the chain. Returns the
'  reply text, or "" on failure - inspect AAM_AI_GetLastError().
Public Function AAM_AI_Ask(ByVal sPrompt As String, _
                           Optional ByVal sSystem As String = "", _
                           Optional ByVal sProvider As String = "") As String
    On Error GoTo Fail

    Dim aChain() As String
    Dim i        As Long
    Dim sName    As String
    Dim sSpec    As String
    Dim sReply   As String
    Dim sErrText As String
    Dim sLastErr As String
    Dim sSys     As String
    Dim lBudget  As Long
    Dim lTokens  As Long
    Dim sUser    As String

    AAM_AI_Ask = ""
    m_sLastReply = ""

    If Not AE_Ready() Then
        m_sLastError = "AI_ENGINE is not initialised or not enabled."
        Exit Function
    End If

    sUser = sPrompt
    If Len(Trim(sUser)) = 0 Then
        m_sLastError = "Empty prompt."
        Exit Function
    End If

    If Not AE_UsageOK() Then
        AE_SetLast "", 0, "LIMIT", "Daily call limit reached (" & _
            AE_LngConfig(AE_KEY_DAYLIMIT, 0) & ")."
        Exit Function
    End If

    ' Token-budget guard.
    lBudget = AE_LngConfig(AE_KEY_MAXPROMPT, 12000)
    If lBudget > 0 And Len(sUser) > lBudget Then
        sUser = Left(sUser, lBudget - Len(AE_TRUNC_MARK)) & AE_TRUNC_MARK
        AAM_ErrLog_Warning AE_MOD_FILE, "AAM_AI_Ask", _
            "Prompt truncated to MAX_PROMPT_CHARS (" & lBudget & ")."
    End If

    sSys = sSystem
    If Len(Trim(sSys)) = 0 Then sSys = AE_StrConfig(AE_KEY_SYSTEM, AE_DEF_SYSTEM)

    If Len(Trim(sProvider)) > 0 Then
        ReDim aChain(0 To 0)
        aChain(0) = AE_NormName(sProvider)
    Else
        aChain = Split(UCase(Trim(AE_StrConfig(AE_KEY_CHAIN, AE_DEF_CHAIN))), ";")
    End If

    AE_CountCall

    For i = 0 To UBound(aChain)
        sName = Trim(aChain(i))
        If Len(sName) > 0 Then
            sSpec = AAM_Bootstrap_GetConfig(AE_PROV_NS, sName, "")
            If Len(sSpec) = 0 Then
                sLastErr = "Provider " & sName & " is not registered."
            ElseIf Not AE_TokenBool(sSpec, "ENABLED", True) Then
                sLastErr = "Provider " & sName & " is disabled."
            Else
                If AE_Send(sName, sSpec, sSys, sUser, sReply, sErrText) Then
                    lTokens = CLng(Len(sUser) \ 4) + CLng(Len(sReply) \ 4)
                    m_sLastReply = sReply
                    AE_SetLast sName, lTokens, "OK", ""
                    AAM_AI_Ask = sReply
                    Exit Function
                End If
                sLastErr = sErrText
            End If
        End If
    Next i

    AE_SetLast "", 0, "FAIL", sLastErr
    Exit Function

Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_Ask", _
        Err.Number, Err.Description, "ERROR", ""
    AE_SetLast "", 0, "FAIL", Err.Number & " " & Err.Description
    AAM_AI_Ask = ""
End Function

' M23-F035: AAM_AI_AskWithContext
'  Wraps the question in the Mod #22 context block before sending. Falls back
'  to the bare question if AI_CONTEXT is disabled or returns nothing.
Public Function AAM_AI_AskWithContext(ByVal sQuestion As String, _
                                      Optional ByVal sScope As String = "", _
                                      Optional ByVal sProvider As String = "") As String
    On Error GoTo Fail
    Dim sCtx   As String
    Dim sName  As String

    AAM_AI_AskWithContext = ""
    If Not AE_Ready() Then
        m_sLastError = "AI_ENGINE is not initialised or not enabled."
        Exit Function
    End If

    sName = Trim(sScope)
    If Len(sName) = 0 Then sName = AE_StrConfig(AE_KEY_CTXSCOPE, "DEFAULT")

    On Error Resume Next
    sCtx = AAM_Ctx_Build(sName, sQuestion)
    On Error GoTo Fail

    If Len(Trim(sCtx)) = 0 Then
        AAM_ErrLog_Warning AE_MOD_FILE, "AAM_AI_AskWithContext", _
            "AI_CONTEXT returned no context for scope '" & sName & _
            "'; sending the bare question."
        sCtx = sQuestion
    End If

    AAM_AI_AskWithContext = AAM_AI_Ask(sCtx, "", sProvider)
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_AskWithContext", _
        Err.Number, Err.Description, "ERROR", "Scope=" & sScope
    AAM_AI_AskWithContext = ""
End Function

' M23-F036: AAM_AI_AskFromForm
'  Form hook. Captures the current record via Mod #22, then asks. Call from a
'  command button:
'      Private Sub cmdAsk_Click()
'          Me.txtAnswer = AAM_AI_AskFromForm(Me, Me.txtQuestion.Value)
'      End Sub
Public Function AAM_AI_AskFromForm(ByVal frm As Object, ByVal sQuestion As String, _
                                   Optional ByVal sScope As String = "") As String
    On Error GoTo Fail
    AAM_AI_AskFromForm = ""
    If Not AE_Ready() Then Exit Function

    On Error Resume Next
    AAM_Ctx_HookForm frm
    On Error GoTo Fail

    AAM_AI_AskFromForm = AAM_AI_AskWithContext(sQuestion, sScope, "")
    Exit Function
Fail:
    AAM_ErrLog_Write AE_MOD_FILE, "AAM_AI_AskFromForm", _
        Err.Number, Err.Description, "ERROR", ""
    AAM_AI_AskFromForm = ""
End Function

' M23-F037: AAM_AI_TestProvider
'  Minimal round trip against one named provider. Does not use the chain.
Public Function AAM_AI_TestProvider(ByVal sProvider As String) As Boolean
    Dim sOut As String
    AAM_AI_TestProvider = False
    sOut = AAM_AI_Ask("Reply with the single word OK.", _
                      "You are a connectivity test. Reply with one word.", _
                      sProvider)
    AAM_AI_TestProvider = (Len(Trim(sOut)) > 0)
End Function


' =============================================================================
'  SECTION 9 - STATUS / DIAGNOSTICS
' =============================================================================

' M23-F038: AAM_AI_GetLast
Public Function AAM_AI_GetLast() As String
    AAM_AI_GetLast = m_sLastReply
End Function

' M23-F039: AAM_AI_GetLastError
Public Function AAM_AI_GetLastError() As String
    If Len(m_sLastError) > 0 Then
        AAM_AI_GetLastError = m_sLastError
    Else
        AAM_AI_GetLastError = AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_LASTERR)
    End If
End Function

' M23-F040: AAM_AI_GetStatus
Public Function AAM_AI_GetStatus() As String
    On Error GoTo Fail
    Dim sOn As String
    Dim dOn As Double

    dOn = Val(AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_LASTON))
    If dOn > 0 Then
        sOn = Format(CDate(dOn), "yyyy-mm-dd hh:nn:ss")
    Else
        sOn = "(never)"
    End If

    AAM_AI_GetStatus = AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_LASTSTAT) & _
        " provider=" & AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_LASTPROV) & _
        " tokens~" & AAM_Bootstrap_GetConfig(AE_MOD_ID, AE_KEY_LASTTOK) & _
        " calls=" & AE_CallsToday() & _
        " on=" & sOn
    Exit Function
Fail:
    AAM_AI_GetStatus = "UNKNOWN"
End Function

' M23-F041: AAM_AIEng_IsEnabled
Public Function AAM_AIEng_IsEnabled() As Boolean
    AAM_AIEng_IsEnabled = AE_IsEnabled()
End Function

' M23-F042: AAM_AIEng_IsInitialised
Public Function AAM_AIEng_IsInitialised() As Boolean
    AAM_AIEng_IsInitialised = m_bInitialised
End Function

' M23-F043: AAM_AIEng_GetVersion
Public Function AAM_AIEng_GetVersion() As String
    AAM_AIEng_GetVersion = AE_VERSION
End Function

' M23-S005: AAM_AI_DebugDump
Public Sub AAM_AI_DebugDump()
    On Error Resume Next
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sSpec    As String

    Debug.Print "=== AI_ENGINE DEBUG DUMP ==="
    Debug.Print "Version        : " & AE_VERSION
    Debug.Print "Initialised    : " & m_bInitialised
    Debug.Print "IS_ENABLED     : " & AE_IsEnabled()
    Debug.Print "Chain          : " & AAM_AI_GetChain()
    Debug.Print "MaxPromptChars : " & AE_LngConfig(AE_KEY_MAXPROMPT, 12000)
    Debug.Print "MaxTokens      : " & AE_LngConfig(AE_KEY_MAXTOK, 1024)
    Debug.Print "Temperature    : " & AE_NumStr(AE_DblConfig(AE_KEY_TEMP, 0.2))
    Debug.Print "TimeoutMs      : " & AE_LngConfig(AE_KEY_TIMEOUT, 60000)
    Debug.Print "DailyLimit     : " & AE_LngConfig(AE_KEY_DAYLIMIT, 0)
    Debug.Print "CallsToday     : " & AE_CallsToday()
    Debug.Print "ContextScope   : " & AE_StrConfig(AE_KEY_CTXSCOPE, "DEFAULT")
    Debug.Print "--- Providers ---"

    lCnt = AE_ProviderNames(aNames)
    If lCnt = 0 Then
        Debug.Print "  (none)"
    Else
        For i = 0 To lCnt - 1
            sSpec = AAM_Bootstrap_GetConfig(AE_PROV_NS, aNames(i), "")
            Debug.Print "  " & aNames(i) & _
                "  key=" & AAM_AI_HasKey(aNames(i)) & _
                "  spec=" & sSpec
        Next i
    End If

    Debug.Print "Last status    : " & AAM_AI_GetStatus()
    Debug.Print "Last error     : " & AAM_AI_GetLastError()
    Debug.Print "Last reply len : " & Len(m_sLastReply)
    Debug.Print "============================"
End Sub
