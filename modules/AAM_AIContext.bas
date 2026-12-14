Attribute VB_Name = "AAM_AIContext"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_AIContext.bas  |  AccessAdvancedMods  |  Mod #22
'  ModID      : AI_CONTEXT
'  Version    : 1.0
'  Tier       : 4 - Enterprise
'  INIT_ORDER : 22
'  Depends On : GATEKEEPER (soft-optional role gate only - see deployment note)
'
'  Purpose
'  -------
'  Turns the live Access schema into a compact, budgeted, human-readable
'  context block for AI prompts. This mod calls no provider and sends
'  nothing anywhere - it only builds text. Mod #23 (AI_ENGINE) consumes it.
'
'  What it produces
'  ----------------
'  - Schema context : tables, fields, types, keys, required flags, native
'                     validation rules, Validation Engine rule specs, and
'                     optional relationship and row-count lines.
'  - Record context : the bound values of the form the user is looking at.
'  - Both are label-mapped, redaction-filtered and trimmed to a character
'    budget so a prompt never blows the provider's token window.
'
'  NO NEW TABLE. Everything lives in AAM_tbl_FrameworkConfig.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ----------------------------------------
'  ModName = "AI_CONTEXT"   own settings (IS_ENABLED, MAX_CHARS, ...)
'
'  ModName = "CTX_SCOPES"   one row per named scope
'    ConfigKey   = <SCOPENAME>
'    ConfigValue = pipe-delimited KEY=VALUE tokens (same convention as
'                  EXP_PROFILES / RPT_JOBS / OSR_TARGETS). Field depth,
'                  rule inclusion, row counts and redaction are global
'                  settings under ModName=AI_CONTEXT, not per-scope:
'      TABLES=<t1;t2;...>     (optional, empty = every eligible table)
'      EXCLUDE=<t1;t2;...>    (optional, semicolon-delimited)
'      MAXTABLES=<n>          (optional, default MAX_TABLES)
'      SAMPLES=<n>            (optional, sample rows per table, default 0)
'      REL=1|0                (optional, include relationships)
'      NOTE=<free text>       (optional, business context line)
'      ROLE=<required role>   (optional, default ANY)
'      ENABLED=1|0            (optional, default 1)
'
'  ModName = "CTX_LABELS"   one row per table, field label map
'    ConfigKey   = <TABLENAME>
'    ConfigValue = FIELD=Label|FIELD=Label|...
'
'  ModName = "CTX_REDACT"   one row per table, redacted field list
'    ConfigKey   = <TABLENAME>
'    ConfigValue = Field;Field;...
'
'  Public API
'  ----------
'  AAM_Initialize_AI_CONTEXT()
'  AAM_Ctx_SetScope(sScope, sSpec)            As Boolean
'  AAM_Ctx_GetScope(sScope)                   As String
'  AAM_Ctx_DeleteScope(sScope)                As Boolean
'  AAM_Ctx_ListScopes()                       As String
'  AAM_Ctx_SetLabels(sTable, sLabelSpec)      As Boolean
'  AAM_Ctx_GetLabels(sTable)                  As String
'  AAM_Ctx_SetRedact(sTable, sFieldList)      As Boolean
'  AAM_Ctx_GetRedact(sTable)                  As String
'  AAM_Ctx_BuildTable(sTable, [lSamples])     As String
'  AAM_Ctx_BuildSchema([sScope])              As String
'  AAM_Ctx_BuildRecord(frm, [bIncludeEmpty])  As String
'  AAM_Ctx_Build([sScope], [sQuestion])       As String   (assembled block)
'  AAM_Ctx_HookForm(frm)                      (Form_Current hook)
'  AAM_Ctx_GetRecordContext()                 As String
'  AAM_Ctx_EstimateTokens(sText)              As Long
'  AAM_Ctx_ClearCache()
'  AAM_Ctx_GetLast() / AAM_Ctx_GetStatus()    As String
'  AAM_AICtx_IsEnabled() / _IsInitialised() / _GetVersion()
'  AAM_Ctx_DebugDump([sScope])
'
'  VBA / ACE notes
'  ---------------
'  - Reads use dbOpenSnapshot (literal 4), read-only; no dbSeeChanges, so
'    no Error 3001 exposure on tables created in the same session.
'  - Nullable reads use explicit If/Else, never IIf (IIf evaluates both
'    branches eagerly).
'  - System / framework tables are excluded by prefix (MSys, USys, ~,
'    AAM_) rather than by an Attributes bitmask, which is not reliable on
'    linked tables.
'  - TableDef property reads (Required, ValidationRule, Indexes) are
'    wrapped, because linked and ODBC tables raise on some of them.
'  - Samples are never taken from a redacted field, and a redacted field
'    is emitted as its name plus [redacted] so the AI knows the column
'    exists without ever seeing its data.
'  - Booleans are rendered True/False for prompt readability; this is a
'    display concern only and does not affect the framework's -1/0
'    storage convention.
'  - Date literals are only ever formatted for display, never injected
'    into SQL, so the mm/dd/yyyy #..# rule does not arise here.
'  - Init sub does not read its own IS_ENABLED key; Bootstrap owns that gate.
'
'  Deployment note
'  ---------------
'  The registry seeds AI_CONTEXT with DEPENDS_ON=GATEKEEPER, and Gatekeeper
'  is disabled by default. The role gate here is soft-optional and fails
'  open, so repoint the dependency exactly as Export Master was repointed
'  (Guide Section 10.9):
'    AAM_Bootstrap_WriteConfig "REGISTRY", "AI_CONTEXT_DEPENDS_ON", "ERROR_LOGGER", False
' =============================================================================

Private Const AC_MOD_ID      As String = "AI_CONTEXT"
Private Const AC_MOD_FILE    As String = "AAM_AIContext"
Private Const AC_VERSION     As String = "1.0"
Private Const AC_SCOPE_NS    As String = "CTX_SCOPES"
Private Const AC_LABEL_NS    As String = "CTX_LABELS"
Private Const AC_REDACT_NS   As String = "CTX_REDACT"

Private Const AC_KEY_ENABLED   As String = "IS_ENABLED"
Private Const AC_KEY_MAXCHARS  As String = "MAX_CHARS"
Private Const AC_KEY_MAXTABLES As String = "MAX_TABLES"
Private Const AC_KEY_MAXFIELDS As String = "MAX_FIELDS"
Private Const AC_KEY_SAMPLES   As String = "SAMPLE_ROWS"
Private Const AC_KEY_SAMPLELEN As String = "SAMPLE_MAX_LEN"
Private Const AC_KEY_RULES     As String = "INCLUDE_RULES"
Private Const AC_KEY_REL       As String = "INCLUDE_RELATIONS"
Private Const AC_KEY_ROWCOUNT  As String = "INCLUDE_ROWCOUNT"
Private Const AC_KEY_RECORD    As String = "INCLUDE_RECORD"
Private Const AC_KEY_EXCLPFX   As String = "EXCLUDE_PREFIX"
Private Const AC_KEY_REDWORDS  As String = "REDACT_KEYWORDS"
Private Const AC_KEY_CACHEMINS As String = "CACHE_MINUTES"
Private Const AC_KEY_SCOPE     As String = "DEFAULT_SCOPE"
Private Const AC_KEY_ROLE      As String = "REQUIRE_ROLE"
Private Const AC_KEY_HEADER    As String = "HEADER_TEXT"
Private Const AC_KEY_LASTSCOPE As String = "LAST_SCOPE"
Private Const AC_KEY_LASTCHARS As String = "LAST_CHARS"
Private Const AC_KEY_LASTON    As String = "LAST_BUILD_ON"
Private Const AC_KEY_LASTSTAT  As String = "LAST_STATUS"

Private Const AC_DEF_EXCLPFX  As String = "MSys;USys;~;AAM_"
Private Const AC_DEF_REDWORDS As String = "PASSWORD;PASSWD;SSN;SECRET;TOKEN;APIKEY;API_KEY;CARDNUM;PIN;SALT;HASH"
Private Const AC_DEF_HEADER   As String = "You are answering questions about a Microsoft Access database. Use only the schema and data below."
Private Const AC_DEF_SCOPE    As String = "DEFAULT"
Private Const AC_TRUNC_MARK   As String = "... [context truncated to fit budget]"

Private m_bInitialised   As Boolean
Private m_sCacheScope    As String
Private m_sCacheText     As String
Private m_dCacheOn       As Date
Private m_sRecordCtx     As String
Private m_sLastContext   As String


' =============================================================================
'  SECTION 1 - INITIALIZATION
' =============================================================================

' M22-S001: AAM_Initialize_AI_CONTEXT
Public Sub AAM_Initialize_AI_CONTEXT()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_ENABLED, "True", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_MAXCHARS, "8000", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_MAXTABLES, "15", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_MAXFIELDS, "40", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_SAMPLES, "0", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_SAMPLELEN, "60", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_RULES, "True", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_REL, "True", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_ROWCOUNT, "False", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_RECORD, "True", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_EXCLPFX, AC_DEF_EXCLPFX, False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_REDWORDS, AC_DEF_REDWORDS, False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_CACHEMINS, "10", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_SCOPE, AC_DEF_SCOPE, False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_ROLE, "ANY", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_HEADER, AC_DEF_HEADER, False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_LASTSCOPE, "", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_LASTCHARS, "0", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_LASTON, "", False
    AAM_Bootstrap_UpsertConfig AC_MOD_ID, AC_KEY_LASTSTAT, "IDLE", False

    ' Default scope: everything eligible, no samples, rules and relations on.
    AAM_Bootstrap_UpsertConfig AC_SCOPE_NS, AC_DEF_SCOPE, _
        "TABLES=|EXCLUDE=|MAXTABLES=15|SAMPLES=0|REL=1|ROLE=ANY|ENABLED=1", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep AC_MOD_ID, "Initialize", _
        "AI_CONTEXT v" & AC_VERSION & " ready."
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Initialize_AI_CONTEXT", _
        Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 - PRIVATE HELPERS
' =============================================================================

' M22-F001: AC_IsEnabled
Private Function AC_IsEnabled() As Boolean
    AC_IsEnabled = (UCase(Trim(AAM_Bootstrap_GetConfig(AC_MOD_ID, AC_KEY_ENABLED))) = "TRUE")
End Function

' M22-F002: AC_Ready
Private Function AC_Ready() As Boolean
    AC_Ready = False
    If Not m_bInitialised Then Exit Function
    If Not AC_IsEnabled() Then Exit Function
    AC_Ready = True
End Function

' M22-F003: AC_StrConfig
Private Function AC_StrConfig(ByVal sKey As String, ByVal sDefault As String) As String
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(AC_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        AC_StrConfig = sDefault
    Else
        AC_StrConfig = sVal
    End If
End Function

' M22-F004: AC_LngConfig
Private Function AC_LngConfig(ByVal sKey As String, ByVal lDefault As Long) As Long
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(AC_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Then
        AC_LngConfig = lDefault
    ElseIf Not IsNumeric(sVal) Then
        AC_LngConfig = lDefault
    Else
        AC_LngConfig = CLng(Val(sVal))
    End If
End Function

' M22-F005: AC_BoolConfig
Private Function AC_BoolConfig(ByVal sKey As String, ByVal bDefault As Boolean) As Boolean
    Dim sVal As String
    sVal = UCase(Trim(AAM_Bootstrap_GetConfig(AC_MOD_ID, sKey)))
    If sVal = "TRUE" Or sVal = "1" Then
        AC_BoolConfig = True
    ElseIf sVal = "FALSE" Or sVal = "0" Then
        AC_BoolConfig = False
    Else
        AC_BoolConfig = bDefault
    End If
End Function

' M22-F006: AC_Token
'  Pulls a KEY=VALUE token out of a pipe-delimited spec string.
Private Function AC_Token(ByVal sSpec As String, ByVal sKey As String, _
                          ByVal sDefault As String) As String
    Dim aTok() As String
    Dim i      As Long
    Dim nPos   As Long
    Dim sTok   As String

    AC_Token = sDefault
    If Len(sSpec) = 0 Then Exit Function

    aTok = Split(sSpec, "|")
    For i = 0 To UBound(aTok)
        sTok = Trim(aTok(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sKey) Then
                AC_Token = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' M22-F007: AC_TokenBool
Private Function AC_TokenBool(ByVal sSpec As String, ByVal sKey As String, _
                              ByVal bDefault As Boolean) As Boolean
    Dim sVal As String
    sVal = UCase(Trim(AC_Token(sSpec, sKey, "")))
    If sVal = "1" Or sVal = "TRUE" Or sVal = "YES" Then
        AC_TokenBool = True
    ElseIf sVal = "0" Or sVal = "FALSE" Or sVal = "NO" Then
        AC_TokenBool = False
    Else
        AC_TokenBool = bDefault
    End If
End Function

' M22-F008: AC_TokenLng
Private Function AC_TokenLng(ByVal sSpec As String, ByVal sKey As String, _
                             ByVal lDefault As Long) As Long
    Dim sVal As String
    sVal = Trim(AC_Token(sSpec, sKey, ""))
    If Len(sVal) = 0 Then
        AC_TokenLng = lDefault
    ElseIf Not IsNumeric(sVal) Then
        AC_TokenLng = lDefault
    Else
        AC_TokenLng = CLng(Val(sVal))
    End If
End Function

' M22-F009: AC_NormName
Private Function AC_NormName(ByVal sName As String) As String
    AC_NormName = UCase(Trim(sName))
End Function

' M22-F010: AC_InList
'  Case-insensitive membership test against a semicolon-delimited list.
Private Function AC_InList(ByVal sList As String, ByVal sItem As String) As Boolean
    Dim aItem() As String
    Dim i       As Long

    AC_InList = False
    If Len(Trim(sList)) = 0 Then Exit Function

    aItem = Split(sList, ";")
    For i = 0 To UBound(aItem)
        If UCase(Trim(aItem(i))) = UCase(Trim(sItem)) Then
            AC_InList = True
            Exit Function
        End If
    Next i
End Function

' M22-F011: AC_HasPrefix
'  True when sName starts with any prefix in a semicolon-delimited list.
Private Function AC_HasPrefix(ByVal sList As String, ByVal sName As String) As Boolean
    Dim aItem() As String
    Dim i       As Long
    Dim sPfx    As String

    AC_HasPrefix = False
    If Len(Trim(sList)) = 0 Then Exit Function

    aItem = Split(sList, ";")
    For i = 0 To UBound(aItem)
        sPfx = Trim(aItem(i))
        If Len(sPfx) > 0 Then
            If UCase(Left(sName, Len(sPfx))) = UCase(sPfx) Then
                AC_HasPrefix = True
                Exit Function
            End If
        End If
    Next i
End Function

' M22-F012: AC_RoleOK
'  Soft-optional Gatekeeper gate: with no authenticated session the gate
'  fails open, consistent with MAINT_LOCK / NOTIFY_ME / EXPORT_MASTER.
Private Function AC_RoleOK(ByVal sRequiredRole As String) As Boolean
    On Error GoTo Fail
    Dim sNeed As String
    Dim sHave As String

    AC_RoleOK = True
    sNeed = UCase(Trim(sRequiredRole))
    If Len(sNeed) = 0 Or sNeed = "ANY" Then Exit Function

    If Not AAM_Gatekeeper_IsInitialised() Then Exit Function
    If Not AAM_GK_IsAuthenticated() Then Exit Function

    sHave = UCase(Trim(AAM_GK_CurrentRole()))
    If sHave = "ADMIN" Then Exit Function
    AC_RoleOK = (sHave = sNeed)
    Exit Function
Fail:
    AC_RoleOK = True
End Function

' M22-F013: AC_TypeName
'  DAO field type constant to a short, prompt-friendly type name.
Private Function AC_TypeName(ByVal nType As Integer, ByVal lSize As Long) As String
    Select Case nType
        Case 1:   AC_TypeName = "Boolean"
        Case 2:   AC_TypeName = "Byte"
        Case 3:   AC_TypeName = "Integer"
        Case 4:   AC_TypeName = "Long"
        Case 5:   AC_TypeName = "Currency"
        Case 6:   AC_TypeName = "Single"
        Case 7:   AC_TypeName = "Double"
        Case 8:   AC_TypeName = "DateTime"
        Case 9:   AC_TypeName = "Binary"
        Case 10:  AC_TypeName = "Text(" & CStr(lSize) & ")"
        Case 11:  AC_TypeName = "OLE"
        Case 12:  AC_TypeName = "Memo"
        Case 15:  AC_TypeName = "GUID"
        Case 16:  AC_TypeName = "BigInt"
        Case 17:  AC_TypeName = "Float"
        Case 20:  AC_TypeName = "Numeric"
        Case 21:  AC_TypeName = "Decimal"
        Case 22:  AC_TypeName = "Time"
        Case 23:  AC_TypeName = "TimeStamp"
        Case 101: AC_TypeName = "Attachment"
        Case 102: AC_TypeName = "ComplexByte"
        Case 103: AC_TypeName = "ComplexInteger"
        Case 104: AC_TypeName = "ComplexLong"
        Case 109: AC_TypeName = "MultiValue"
        Case Else: AC_TypeName = "Type" & CStr(nType)
    End Select
End Function

' M22-F014: AC_PrimaryKeyFields
'  Semicolon-delimited PK field names, or "" when none / not readable.
Private Function AC_PrimaryKeyFields(ByVal td As Object) As String
    On Error GoTo Fail
    Dim idx  As Object
    Dim fld  As Object
    Dim sOut As String

    sOut = ""
    For Each idx In td.Indexes
        If idx.Primary Then
            For Each fld In idx.Fields
                If Len(sOut) > 0 Then sOut = sOut & ";"
                sOut = sOut & fld.Name
            Next fld
            Exit For
        End If
    Next idx

    AC_PrimaryKeyFields = sOut
    Exit Function
Fail:
    AC_PrimaryKeyFields = ""
End Function

' M22-F015: AC_FieldFlag
'  Reads a field property defensively; linked / ODBC tables can raise.
Private Function AC_FieldFlag(ByVal fld As Object, ByVal sProp As String) As String
    On Error Resume Next
    Dim v As Variant
    v = fld.Properties(sProp).Value
    If Err.Number <> 0 Then
        Err.Clear
        AC_FieldFlag = ""
    ElseIf IsNull(v) Then
        AC_FieldFlag = ""
    Else
        AC_FieldFlag = CStr(v)
    End If
End Function

' M22-F016: AC_IsRedacted
'  True when the field is listed for the table in CTX_REDACT or matches a
'  keyword in REDACT_KEYWORDS.
Private Function AC_IsRedacted(ByVal sTable As String, ByVal sField As String) As Boolean
    Dim sList  As String
    Dim aWord() As String
    Dim i      As Long
    Dim sWord  As String

    AC_IsRedacted = False

    sList = AAM_Bootstrap_GetConfig(AC_REDACT_NS, AC_NormName(sTable))
    If AC_InList(sList, sField) Then
        AC_IsRedacted = True
        Exit Function
    End If

    aWord = Split(AC_StrConfig(AC_KEY_REDWORDS, AC_DEF_REDWORDS), ";")
    For i = 0 To UBound(aWord)
        sWord = UCase(Trim(aWord(i)))
        If Len(sWord) > 0 Then
            If InStr(UCase(sField), sWord) > 0 Then
                AC_IsRedacted = True
                Exit Function
            End If
        End If
    Next i
End Function

' M22-F017: AC_LabelFor
'  Friendly label from CTX_LABELS, or "" when the field is unmapped.
Private Function AC_LabelFor(ByVal sTable As String, ByVal sField As String) As String
    Dim sSpec As String
    sSpec = AAM_Bootstrap_GetConfig(AC_LABEL_NS, AC_NormName(sTable))
    If Len(sSpec) = 0 Then
        AC_LabelFor = ""
    Else
        AC_LabelFor = Trim(AC_Token(sSpec, sField, ""))
    End If
End Function

' M22-F018: AC_RuleFor
'  Validation Engine rule spec for the table/field, if one is registered
'  under VLD_<TABLE>. Best-effort: forms are commonly named after tables.
Private Function AC_RuleFor(ByVal sTable As String, ByVal sField As String) As String
    On Error Resume Next
    AC_RuleFor = AAM_Bootstrap_GetConfig("VLD_" & AC_NormName(sTable), AC_NormName(sField))
    If Err.Number <> 0 Then
        Err.Clear
        AC_RuleFor = ""
    End If
End Function

' M22-F019: AC_FormatValue
'  Prompt-readable rendering of a stored value, truncated to lMaxLen.
Private Function AC_FormatValue(ByVal vVal As Variant, ByVal lMaxLen As Long) As String
    On Error GoTo Fail
    Dim s As String

    If IsNull(vVal) Then
        AC_FormatValue = "(null)"
        Exit Function
    End If

    If VarType(vVal) = vbBoolean Then
        If CBool(vVal) Then
            s = "True"
        Else
            s = "False"
        End If
    ElseIf IsDate(vVal) Then
        s = Format(vVal, "yyyy-mm-dd hh:nn:ss")
    Else
        s = CStr(vVal)
    End If

    s = Replace(Replace(s, vbCrLf, " "), vbLf, " ")
    If lMaxLen > 0 Then
        If Len(s) > lMaxLen Then s = Left(s, lMaxLen) & "~"
    End If

    AC_FormatValue = s
    Exit Function
Fail:
    AC_FormatValue = "(unreadable)"
End Function

' M22-F020: AC_TableNames
'  Eligible user tables, honouring EXCLUDE_PREFIX. Returns the count.
Private Function AC_TableNames(ByRef aOut() As String) As Long
    On Error GoTo Fail
    Dim db     As Object
    Dim td     As Object
    Dim lCnt   As Long
    Dim sExcl  As String

    lCnt = 0
    ReDim aOut(0 To 0)
    sExcl = AC_StrConfig(AC_KEY_EXCLPFX, AC_DEF_EXCLPFX)

    Set db = CurrentDb()
    For Each td In db.TableDefs
        If Not AC_HasPrefix(sExcl, td.Name) Then
            ReDim Preserve aOut(0 To lCnt)
            aOut(lCnt) = td.Name
            lCnt = lCnt + 1
        End If
    Next td
    Set db = Nothing

    AC_TableNames = lCnt
    Exit Function
Fail:
    Set db = Nothing
    AAM_ErrLog_Write AC_MOD_FILE, "AC_TableNames", Err.Number, Err.Description, "ERROR", ""
    AC_TableNames = 0
End Function

' M22-F021: AC_ScopeNames
Private Function AC_ScopeNames(ByRef aOut() As String) As Long
    On Error GoTo Fail
    Dim db   As Object
    Dim rs   As Object
    Dim sql  As String
    Dim lCnt As Long

    lCnt = 0
    ReDim aOut(0 To 0)

    sql = "SELECT ConfigKey FROM " & AAM_CONFIG_TABLE & _
          " WHERE ModName='" & AC_SCOPE_NS & "' ORDER BY ConfigKey"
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

    AC_ScopeNames = lCnt
    Exit Function
Fail:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    AAM_ErrLog_Write AC_MOD_FILE, "AC_ScopeNames", Err.Number, Err.Description, "ERROR", ""
    AC_ScopeNames = 0
End Function

' M22-S002: AC_SetLast
Private Sub AC_SetLast(ByVal sScope As String, ByVal lChars As Long, ByVal sStatus As String)
    On Error Resume Next
    AAM_Bootstrap_WriteConfig AC_MOD_ID, AC_KEY_LASTSCOPE, sScope, False
    AAM_Bootstrap_WriteConfig AC_MOD_ID, AC_KEY_LASTCHARS, CStr(lChars), False
    AAM_Bootstrap_WriteConfig AC_MOD_ID, AC_KEY_LASTON, Trim(Str(CDbl(Now()))), False
    AAM_Bootstrap_WriteConfig AC_MOD_ID, AC_KEY_LASTSTAT, sStatus, False
End Sub


' =============================================================================
'  SECTION 3 - SCOPE / LABEL / REDACTION CRUD
' =============================================================================

' M22-F022: AAM_Ctx_SetScope
Public Function AAM_Ctx_SetScope(ByVal sScope As String, ByVal sSpec As String) As Boolean
    On Error GoTo Fail
    Dim sName As String

    AAM_Ctx_SetScope = False
    If Not AC_Ready() Then Exit Function

    sName = AC_NormName(sScope)
    If Len(sName) = 0 Then Exit Function
    If InStr(sName, "|") > 0 Then Exit Function

    AAM_Bootstrap_WriteConfig AC_SCOPE_NS, sName, Trim(sSpec), False
    AAM_Ctx_ClearCache
    AAM_Ctx_SetScope = True
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_SetScope", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_SetScope = False
End Function

' M22-F023: AAM_Ctx_GetScope
Public Function AAM_Ctx_GetScope(ByVal sScope As String) As String
    On Error GoTo Fail
    AAM_Ctx_GetScope = AAM_Bootstrap_GetConfig(AC_SCOPE_NS, AC_NormName(sScope))
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_GetScope", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_GetScope = ""
End Function

' M22-F024: AAM_Ctx_DeleteScope
Public Function AAM_Ctx_DeleteScope(ByVal sScope As String) As Boolean
    On Error GoTo Fail
    Dim db    As Object
    Dim sName As String

    AAM_Ctx_DeleteScope = False
    If Not AC_Ready() Then Exit Function

    sName = AC_NormName(sScope)
    If Len(sName) = 0 Then Exit Function

    Set db = CurrentDb()
    db.Execute "DELETE FROM " & AAM_CONFIG_TABLE & _
               " WHERE ModName='" & AC_SCOPE_NS & "'" & _
               " AND ConfigKey='" & Replace(sName, "'", "''") & "'"
    Set db = Nothing

    AAM_Ctx_ClearCache
    AAM_Ctx_DeleteScope = True
    Exit Function
Fail:
    Set db = Nothing
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_DeleteScope", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_DeleteScope = False
End Function

' M22-F025: AAM_Ctx_ListScopes
Public Function AAM_Ctx_ListScopes() As String
    On Error GoTo Fail
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sOut     As String

    lCnt = AC_ScopeNames(aNames)
    For i = 0 To lCnt - 1
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & aNames(i)
    Next i
    AAM_Ctx_ListScopes = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_ListScopes", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_ListScopes = ""
End Function

' M22-F026: AAM_Ctx_SetLabels
'  sLabelSpec is pipe-delimited FIELD=Label tokens for one table.
Public Function AAM_Ctx_SetLabels(ByVal sTable As String, ByVal sLabelSpec As String) As Boolean
    On Error GoTo Fail

    AAM_Ctx_SetLabels = False
    If Not AC_Ready() Then Exit Function
    If Len(AC_NormName(sTable)) = 0 Then Exit Function

    AAM_Bootstrap_WriteConfig AC_LABEL_NS, AC_NormName(sTable), Trim(sLabelSpec), False
    AAM_Ctx_ClearCache
    AAM_Ctx_SetLabels = True
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_SetLabels", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_SetLabels = False
End Function

' M22-F027: AAM_Ctx_GetLabels
Public Function AAM_Ctx_GetLabels(ByVal sTable As String) As String
    On Error GoTo Fail
    AAM_Ctx_GetLabels = AAM_Bootstrap_GetConfig(AC_LABEL_NS, AC_NormName(sTable))
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_GetLabels", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_GetLabels = ""
End Function

' M22-F028: AAM_Ctx_SetRedact
'  sFieldList is semicolon-delimited field names for one table.
Public Function AAM_Ctx_SetRedact(ByVal sTable As String, ByVal sFieldList As String) As Boolean
    On Error GoTo Fail

    AAM_Ctx_SetRedact = False
    If Not AC_Ready() Then Exit Function
    If Len(AC_NormName(sTable)) = 0 Then Exit Function

    AAM_Bootstrap_WriteConfig AC_REDACT_NS, AC_NormName(sTable), Trim(sFieldList), False
    AAM_Ctx_ClearCache
    AAM_Ctx_SetRedact = True
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_SetRedact", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_SetRedact = False
End Function

' M22-F029: AAM_Ctx_GetRedact
Public Function AAM_Ctx_GetRedact(ByVal sTable As String) As String
    On Error GoTo Fail
    AAM_Ctx_GetRedact = AAM_Bootstrap_GetConfig(AC_REDACT_NS, AC_NormName(sTable))
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_GetRedact", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_GetRedact = ""
End Function


' =============================================================================
'  SECTION 4 - SCHEMA ENGINE
' =============================================================================

' M22-F030: AC_SampleBlock
'  TOP n rows of a table, redacted fields omitted from the projection.
Private Function AC_SampleBlock(ByVal sTable As String, ByVal lRows As Long, _
                                ByVal lMaxLen As Long, ByVal bRedact As Boolean) As String
    On Error GoTo Fail
    Dim db      As Object
    Dim rs      As Object
    Dim fld     As Object
    Dim sCols   As String
    Dim sOut    As String
    Dim sLine   As String
    Dim lTaken  As Long
    Dim td      As Object

    AC_SampleBlock = ""
    If lRows <= 0 Then Exit Function

    Set db = CurrentDb()
    Set td = db.TableDefs(sTable)

    For Each fld In td.Fields
        If fld.Type <> 11 And fld.Type <> 101 Then
            If bRedact And AC_IsRedacted(sTable, fld.Name) Then
                ' skipped - never sampled
            Else
                If Len(sCols) > 0 Then sCols = sCols & ", "
                sCols = sCols & "[" & fld.Name & "]"
            End If
        End If
    Next fld
    Set td = Nothing

    If Len(sCols) = 0 Then
        Set db = Nothing
        Exit Function
    End If

    Set rs = db.OpenRecordset("SELECT TOP " & CStr(lRows) & " " & sCols & _
                              " FROM [" & sTable & "]", 4)
    lTaken = 0
    Do While Not rs.EOF
        sLine = ""
        For Each fld In rs.Fields
            If Len(sLine) > 0 Then sLine = sLine & " | "
            sLine = sLine & fld.Name & "=" & AC_FormatValue(fld.Value, lMaxLen)
        Next fld
        sOut = sOut & "    sample: " & sLine & vbCrLf
        lTaken = lTaken + 1
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Set db = Nothing

    AC_SampleBlock = sOut
    Exit Function
Fail:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set td = Nothing
    Set db = Nothing
    AC_SampleBlock = ""
End Function

' M22-F031: AAM_Ctx_BuildTable
'  One table's context block: fields, types, keys, labels, rules, samples.
Public Function AAM_Ctx_BuildTable(ByVal sTable As String, _
                                   Optional ByVal lSamples As Long = -1) As String
    On Error GoTo Fail
    Dim db       As Object
    Dim td       As Object
    Dim fld      As Object
    Dim sOut     As String
    Dim sPK      As String
    Dim sLabel   As String
    Dim sRule    As String
    Dim sNative  As String
    Dim sFlags   As String
    Dim lMaxFld  As Long
    Dim lCnt     As Long
    Dim bRules   As Boolean
    Dim lSampN   As Long

    AAM_Ctx_BuildTable = ""
    If Not AC_Ready() Then Exit Function

    lMaxFld = AC_LngConfig(AC_KEY_MAXFIELDS, 40)
    bRules = AC_BoolConfig(AC_KEY_RULES, True)
    If lSamples < 0 Then
        lSampN = AC_LngConfig(AC_KEY_SAMPLES, 0)
    Else
        lSampN = lSamples
    End If

    Set db = CurrentDb()
    Set td = db.TableDefs(sTable)

    sPK = AC_PrimaryKeyFields(td)
    sOut = "TABLE " & td.Name
    If AC_BoolConfig(AC_KEY_ROWCOUNT, False) Then
        sOut = sOut & "  (rows=" & CStr(AC_RowCount(td.Name)) & ")"
    End If
    sOut = sOut & vbCrLf

    lCnt = 0
    For Each fld In td.Fields
        If lCnt >= lMaxFld Then
            sOut = sOut & "  ... (" & CStr(td.Fields.Count - lCnt) & " more fields omitted)" & vbCrLf
            Exit For
        End If

        sFlags = ""
        If Len(sPK) > 0 Then
            If AC_InList(sPK, fld.Name) Then sFlags = sFlags & " PK"
        End If
        If (fld.Attributes And 16) = 16 Then sFlags = sFlags & " AutoNumber"
        If AC_FieldFlag(fld, "Required") = "True" Then sFlags = sFlags & " required"

        sLabel = AC_LabelFor(td.Name, fld.Name)
        If Len(sLabel) > 0 Then sFlags = sFlags & " [" & sLabel & "]"

        If AC_IsRedacted(td.Name, fld.Name) Then sFlags = sFlags & " [redacted]"

        sOut = sOut & "  " & fld.Name & "  " & AC_TypeName(fld.Type, fld.Size) & sFlags

        If bRules Then
            sNative = AC_FieldFlag(fld, "ValidationRule")
            If Len(sNative) > 0 Then sOut = sOut & "  check: " & sNative
            sRule = AC_RuleFor(td.Name, fld.Name)
            If Len(sRule) > 0 Then sOut = sOut & "  rules: " & sRule
        End If

        sOut = sOut & vbCrLf
        lCnt = lCnt + 1
    Next fld

    Set td = Nothing
    Set db = Nothing

    If lSampN > 0 Then
        sOut = sOut & AC_SampleBlock(sTable, lSampN, _
                                     AC_LngConfig(AC_KEY_SAMPLELEN, 60), True)
    End If

    AAM_Ctx_BuildTable = sOut
    Exit Function
Fail:
    Set td = Nothing
    Set db = Nothing
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_BuildTable", Err.Number, Err.Description, _
        "Table=" & sTable, ""
    AAM_Ctx_BuildTable = ""
End Function

' M22-F032: AC_RowCount
Private Function AC_RowCount(ByVal sTable As String) As Long
    On Error GoTo Fail
    AC_RowCount = DCount("*", "[" & sTable & "]")
    Exit Function
Fail:
    AC_RowCount = -1
End Function

' M22-F033: AC_RelationBlock
'  Relationship lines for the tables actually included in the context.
Private Function AC_RelationBlock(ByVal sIncluded As String) As String
    On Error GoTo Fail
    Dim db    As Object
    Dim rel   As Object
    Dim fld   As Object
    Dim sOut  As String
    Dim sLine As String

    Set db = CurrentDb()
    For Each rel In db.Relations
        If AC_InList(sIncluded, rel.Table) And AC_InList(sIncluded, rel.ForeignTable) Then
            For Each fld In rel.Fields
                sLine = "REL " & rel.ForeignTable & "." & fld.ForeignName & _
                        " -> " & rel.Table & "." & fld.Name
                sOut = sOut & sLine & vbCrLf
            Next fld
        End If
    Next rel
    Set db = Nothing

    AC_RelationBlock = sOut
    Exit Function
Fail:
    Set db = Nothing
    AC_RelationBlock = ""
End Function

' M22-F034: AAM_Ctx_BuildSchema
'  Schema context for a scope. Falls back to DEFAULT_SCOPE when omitted.
Public Function AAM_Ctx_BuildSchema(Optional ByVal sScope As String = "") As String
    On Error GoTo Fail
    Dim sName     As String
    Dim sSpec     As String
    Dim sTables   As String
    Dim sExclude  As String
    Dim aAll()    As String
    Dim lAll      As Long
    Dim i         As Long
    Dim lMaxTab   As Long
    Dim lUsed     As Long
    Dim sIncluded As String
    Dim sOut      As String
    Dim sNote     As String
    Dim lSamples  As Long
    Dim aWanted() As String

    AAM_Ctx_BuildSchema = ""
    If Not AC_Ready() Then Exit Function

    sName = AC_NormName(sScope)
    If Len(sName) = 0 Then sName = AC_NormName(AC_StrConfig(AC_KEY_SCOPE, AC_DEF_SCOPE))

    sSpec = AAM_Bootstrap_GetConfig(AC_SCOPE_NS, sName)
    If Len(sSpec) = 0 Then
        AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_BuildSchema", 0, _
            "Scope not found: " & sName, "WARNING", ""
        Exit Function
    End If
    If Not AC_TokenBool(sSpec, "ENABLED", True) Then Exit Function
    If Not AC_RoleOK(AC_Token(sSpec, "ROLE", AC_StrConfig(AC_KEY_ROLE, "ANY"))) Then Exit Function

    sTables = Trim(AC_Token(sSpec, "TABLES", ""))
    sExclude = Trim(AC_Token(sSpec, "EXCLUDE", ""))
    lMaxTab = AC_TokenLng(sSpec, "MAXTABLES", AC_LngConfig(AC_KEY_MAXTABLES, 15))
    lSamples = AC_TokenLng(sSpec, "SAMPLES", AC_LngConfig(AC_KEY_SAMPLES, 0))
    sNote = Trim(AC_Token(sSpec, "NOTE", ""))

    If Len(sTables) > 0 Then
        aWanted = Split(sTables, ";")
        lAll = UBound(aWanted) + 1
        ReDim aAll(0 To lAll - 1)
        For i = 0 To lAll - 1
            aAll(i) = Trim(aWanted(i))
        Next i
    Else
        lAll = AC_TableNames(aAll)
    End If

    If lAll = 0 Then Exit Function

    sOut = ""
    If Len(sNote) > 0 Then sOut = "CONTEXT NOTE: " & sNote & vbCrLf & vbCrLf

    lUsed = 0
    For i = 0 To lAll - 1
        If lUsed >= lMaxTab Then
            sOut = sOut & "(" & CStr(lAll - lUsed) & " further tables omitted by MAXTABLES)" & vbCrLf
            Exit For
        End If
        If Len(Trim(aAll(i))) > 0 Then
            If Not AC_InList(sExclude, aAll(i)) Then
                sOut = sOut & AAM_Ctx_BuildTable(aAll(i), lSamples) & vbCrLf
                If Len(sIncluded) > 0 Then sIncluded = sIncluded & ";"
                sIncluded = sIncluded & aAll(i)
                lUsed = lUsed + 1
            End If
        End If
    Next i

    If AC_TokenBool(sSpec, "REL", AC_BoolConfig(AC_KEY_REL, True)) Then
        sOut = sOut & AC_RelationBlock(sIncluded)
    End If

    AAM_Ctx_BuildSchema = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_BuildSchema", Err.Number, Err.Description, _
        "Scope=" & sScope, ""
    AAM_Ctx_BuildSchema = ""
End Function


' =============================================================================
'  SECTION 5 - RECORD CONTEXT (FORM HOOK)
' =============================================================================

' M22-F035: AAM_Ctx_BuildRecord
'  The bound values of the record currently displayed on a form.
Public Function AAM_Ctx_BuildRecord(ByVal frm As Object, _
                                    Optional ByVal bIncludeEmpty As Boolean = False) As String
    On Error GoTo Fail
    Dim ctl     As Object
    Dim sSource As String
    Dim sTable  As String
    Dim sOut    As String
    Dim sVal    As String
    Dim sLabel  As String
    Dim lMaxFld As Long
    Dim lMaxLen As Long
    Dim lCnt    As Long

    AAM_Ctx_BuildRecord = ""
    If Not AC_Ready() Then Exit Function
    If frm Is Nothing Then Exit Function

    lMaxFld = AC_LngConfig(AC_KEY_MAXFIELDS, 40)
    lMaxLen = AC_LngConfig(AC_KEY_SAMPLELEN, 60)

    sTable = ""
    On Error Resume Next
    sTable = frm.RecordSource
    On Error GoTo Fail
    If InStr(sTable, " ") > 0 Then sTable = ""    ' a SELECT statement, not a table

    sOut = "CURRENT RECORD (form " & frm.Name & ")" & vbCrLf

    For Each ctl In frm.Controls
        If lCnt >= lMaxFld Then Exit For
        sSource = ""
        On Error Resume Next
        sSource = ctl.ControlSource
        On Error GoTo Fail

        If Len(sSource) > 0 Then
            If Left(sSource, 1) <> "=" Then
                If AC_IsRedacted(sTable, sSource) Then
                    sVal = "[redacted]"
                Else
                    sVal = "(unreadable)"
                    On Error Resume Next
                    sVal = AC_FormatValue(ctl.Value, lMaxLen)
                    On Error GoTo Fail
                End If

                If bIncludeEmpty Or (sVal <> "(null)" And Len(sVal) > 0) Then
                    sLabel = AC_LabelFor(sTable, sSource)
                    If Len(sLabel) = 0 Then sLabel = sSource
                    sOut = sOut & "  " & sLabel & " = " & sVal & vbCrLf
                    lCnt = lCnt + 1
                End If
            End If
        End If
    Next ctl

    AAM_Ctx_BuildRecord = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_BuildRecord", Err.Number, Err.Description, "ERROR", ""
    AAM_Ctx_BuildRecord = ""
End Function

' M22-S003: AAM_Ctx_HookForm
'  Form_Current hook. Caches the record context for AI_ENGINE to pick up.
'  Never raises to the caller and never cancels anything.
Public Sub AAM_Ctx_HookForm(ByVal frm As Object)
    On Error Resume Next
    If Not AC_Ready() Then Exit Sub
    m_sRecordCtx = AAM_Ctx_BuildRecord(frm, False)
End Sub

' M22-F036: AAM_Ctx_GetRecordContext
Public Function AAM_Ctx_GetRecordContext() As String
    AAM_Ctx_GetRecordContext = m_sRecordCtx
End Function


' =============================================================================
'  SECTION 6 - ASSEMBLY, BUDGET, CACHE
' =============================================================================

' M22-F037: AAM_Ctx_EstimateTokens
'  Rough token estimate: ~4 characters per token.
Public Function AAM_Ctx_EstimateTokens(ByVal sText As String) As Long
    AAM_Ctx_EstimateTokens = (Len(sText) \ 4) + 1
End Function

' M22-S004: AAM_Ctx_ClearCache
Public Sub AAM_Ctx_ClearCache()
    m_sCacheScope = ""
    m_sCacheText = ""
    m_dCacheOn = 0
End Sub

' M22-F038: AAM_Ctx_Build
'  The assembled, budgeted prompt context. Cached per scope for
'  CACHE_MINUTES; sQuestion is appended but never cached.
Public Function AAM_Ctx_Build(Optional ByVal sScope As String = "", _
                              Optional ByVal sQuestion As String = "") As String
    On Error GoTo Fail
    Dim sName    As String
    Dim sBody    As String
    Dim sOut     As String
    Dim lBudget  As Long
    Dim lMins    As Long
    Dim bCached  As Boolean

    AAM_Ctx_Build = ""
    If Not AC_Ready() Then Exit Function

    sName = AC_NormName(sScope)
    If Len(sName) = 0 Then sName = AC_NormName(AC_StrConfig(AC_KEY_SCOPE, AC_DEF_SCOPE))

    lMins = AC_LngConfig(AC_KEY_CACHEMINS, 10)
    bCached = False
    If lMins > 0 And Len(m_sCacheText) > 0 And m_sCacheScope = sName Then
        If DateDiff("n", m_dCacheOn, Now()) < lMins Then bCached = True
    End If

    If bCached Then
        sBody = m_sCacheText
    Else
        sBody = AC_StrConfig(AC_KEY_HEADER, AC_DEF_HEADER) & vbCrLf & vbCrLf & _
                "SCHEMA (" & sName & ")" & vbCrLf & _
                AAM_Ctx_BuildSchema(sName)
        m_sCacheScope = sName
        m_sCacheText = sBody
        m_dCacheOn = Now()
    End If

    sOut = sBody
    If AC_BoolConfig(AC_KEY_RECORD, True) And Len(m_sRecordCtx) > 0 Then
        sOut = sOut & vbCrLf & m_sRecordCtx
    End If
    If Len(Trim(sQuestion)) > 0 Then
        sOut = sOut & vbCrLf & "QUESTION: " & Trim(sQuestion) & vbCrLf
    End If

    lBudget = AC_LngConfig(AC_KEY_MAXCHARS, 8000)
    If lBudget > 0 And Len(sOut) > lBudget Then
        sOut = Left(sOut, lBudget - Len(AC_TRUNC_MARK)) & AC_TRUNC_MARK
        AC_SetLast sName, Len(sOut), "OK_TRUNCATED"
    Else
        AC_SetLast sName, Len(sOut), "OK"
    End If

    m_sLastContext = sOut
    AAM_Ctx_Build = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write AC_MOD_FILE, "AAM_Ctx_Build", Err.Number, Err.Description, _
        "Scope=" & sScope, ""
    AC_SetLast sScope, 0, "FAIL"
    AAM_Ctx_Build = ""
End Function

' M22-F039: AAM_Ctx_GetLast
Public Function AAM_Ctx_GetLast() As String
    AAM_Ctx_GetLast = m_sLastContext
End Function


' =============================================================================
'  SECTION 7 - STATUS / DIAGNOSTICS
' =============================================================================

' M22-F040: AAM_Ctx_GetStatus
Public Function AAM_Ctx_GetStatus() As String
    On Error GoTo Fail
    Dim sOn   As String
    Dim dOn   As Double

    dOn = Val(AAM_Bootstrap_GetConfig(AC_MOD_ID, AC_KEY_LASTON))
    If dOn > 0 Then
        sOn = Format(CDate(dOn), "yyyy-mm-dd hh:nn:ss")
    Else
        sOn = "(never)"
    End If

    AAM_Ctx_GetStatus = AAM_Bootstrap_GetConfig(AC_MOD_ID, AC_KEY_LASTSTAT) & _
        " scope=" & AAM_Bootstrap_GetConfig(AC_MOD_ID, AC_KEY_LASTSCOPE) & _
        " chars=" & AAM_Bootstrap_GetConfig(AC_MOD_ID, AC_KEY_LASTCHARS) & _
        " on=" & sOn
    Exit Function
Fail:
    AAM_Ctx_GetStatus = "UNKNOWN"
End Function

' M22-F041: AAM_AICtx_IsEnabled
Public Function AAM_AICtx_IsEnabled() As Boolean
    AAM_AICtx_IsEnabled = AC_IsEnabled()
End Function

' M22-F042: AAM_AICtx_IsInitialised
Public Function AAM_AICtx_IsInitialised() As Boolean
    AAM_AICtx_IsInitialised = m_bInitialised
End Function

' M22-F043: AAM_AICtx_GetVersion
Public Function AAM_AICtx_GetVersion() As String
    AAM_AICtx_GetVersion = AC_VERSION
End Function

' M22-S005: AAM_Ctx_DebugDump
Public Sub AAM_Ctx_DebugDump(Optional ByVal sScope As String = "")
    On Error Resume Next
    Dim aNames() As String
    Dim lCnt     As Long
    Dim i        As Long
    Dim sName    As String
    Dim sCtx     As String

    Debug.Print "=== AI_CONTEXT DEBUG DUMP ==="
    Debug.Print "Version       : " & AC_VERSION
    Debug.Print "Initialised   : " & m_bInitialised
    Debug.Print "IS_ENABLED    : " & AC_IsEnabled()
    Debug.Print "MaxChars      : " & AC_LngConfig(AC_KEY_MAXCHARS, 8000)
    Debug.Print "MaxTables     : " & AC_LngConfig(AC_KEY_MAXTABLES, 15)
    Debug.Print "MaxFields     : " & AC_LngConfig(AC_KEY_MAXFIELDS, 40)
    Debug.Print "SampleRows    : " & AC_LngConfig(AC_KEY_SAMPLES, 0)
    Debug.Print "IncludeRules  : " & AC_BoolConfig(AC_KEY_RULES, True)
    Debug.Print "IncludeRel    : " & AC_BoolConfig(AC_KEY_REL, True)
    Debug.Print "IncludeRecord : " & AC_BoolConfig(AC_KEY_RECORD, True)
    Debug.Print "RowCount      : " & AC_BoolConfig(AC_KEY_ROWCOUNT, False)
    Debug.Print "ExcludePrefix : " & AC_StrConfig(AC_KEY_EXCLPFX, AC_DEF_EXCLPFX)
    Debug.Print "RedactWords   : " & AC_StrConfig(AC_KEY_REDWORDS, AC_DEF_REDWORDS)
    Debug.Print "CacheMinutes  : " & AC_LngConfig(AC_KEY_CACHEMINS, 10)
    Debug.Print "DefaultScope  : " & AC_StrConfig(AC_KEY_SCOPE, AC_DEF_SCOPE)
    Debug.Print "--- Scopes ---"

    lCnt = AC_ScopeNames(aNames)
    If lCnt = 0 Then
        Debug.Print "  (none)"
    Else
        For i = 0 To lCnt - 1
            Debug.Print "  " & aNames(i) & "  spec=" & AAM_Ctx_GetScope(aNames(i))
        Next i
    End If

    Debug.Print "--- Eligible tables ---"
    lCnt = AC_TableNames(aNames)
    If lCnt = 0 Then
        Debug.Print "  (none)"
    Else
        For i = 0 To lCnt - 1
            Debug.Print "  " & aNames(i)
        Next i
    End If

    sName = sScope
    If Len(Trim(sName)) = 0 Then sName = AC_StrConfig(AC_KEY_SCOPE, AC_DEF_SCOPE)
    sCtx = AAM_Ctx_Build(sName, "")
    Debug.Print "--- Build preview (" & sName & ") ---"
    Debug.Print "Chars         : " & Len(sCtx)
    Debug.Print "Est. tokens   : " & AAM_Ctx_EstimateTokens(sCtx)
    Debug.Print "Record ctx    : " & Len(m_sRecordCtx) & " chars"
    Debug.Print "Status        : " & AAM_Ctx_GetStatus()
    Debug.Print "=============================="
End Sub
