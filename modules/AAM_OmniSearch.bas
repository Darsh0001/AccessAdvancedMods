Attribute VB_Name = "AAM_OmniSearch"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_OmniSearch.bas  |  AccessAdvancedMods  |  Mod #18
'  ModID      : OMNI_SEARCH
'  Version    : 1.0
'  Tier       : 3 � Business
'  INIT_ORDER : 18
'  Depends On : DEP_DOCTOR (init-order only, per Bootstrap registry seed � no
'               runtime call into Dep Doctor is required by this mod)
'
'  Purpose
'  -------
'  Global keyword search across one or more registered "targets" (table +
'  field list). A single query string is matched (case-insensitive substring)
'  against every configured target's search fields, and results are returned
'  as a delimited string for the caller to parse into a ListBox/search form.
'
'  NO NEW TABLE: target specs live in AAM_tbl_FrameworkConfig, consistent
'  with the single-table rule.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ModName  = "OMNI_SEARCH"   own settings (IS_ENABLED, MIN_QUERY_LEN, etc.)
'  ModName  = "OSR_TARGETS"   one row per registered search target
'  ConfigKey  = <TARGETNAME>
'  ConfigValue = <target spec>  pipe-delimited KEY=VALUE tokens:
'    TABLE=<table>  | FIELDS=<f1,f2,...>  | KEYFIELD=<pk field, optional>
'    DISPLAYFIELD=<field, optional � defaults to first FIELDS entry>
'    LABEL=<friendly name shown in results, optional � defaults to target name>
'
'  Result line format (one per match, joined by vbCrLf):
'    <Label><Chr(30)><KeyValue><Chr(30)><DisplayText>
'  Chr(30) (ASCII Record Separator) is used instead of a printable delimiter
'  because DisplayText is free-form user data that may contain commas or
'  pipes � same rationale as the Chr(30)/Chr(31) convention in
'  AAM_TelemetryWebhook. KeyValue is blank when a target has no KEYFIELD.
'
'  Public API
'  ----------
'  AAM_Initialize_OMNI_SEARCH()
'  AAM_OS_SetTarget(sTargetName, sTargetSpec)
'  AAM_OS_GetTarget(sTargetName)                     As String
'  AAM_OS_DeleteTarget(sTargetName)
'  AAM_OS_ListTargets()                              As String (CSV of target names)
'  AAM_OS_Search(sQuery, [sTargetFilter])             As String (delimited results)
'  AAM_OmniSearch_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_OS_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - Uses dbOpenSnapshot (read-only) � lookup only, never a write, so no ACE
'    Error 3001 risk.
'  - ACE/Jet LIKE requires the "*" wildcard (not "%"); any literal "*" typed
'    into the query is stripped before building the WHERE clause so it can't
'    be used to widen the match unexpectedly.
'  - Per-field OR'd LIKE clause: (UCase([Field]) LIKE UCase('*text*')).
'  - Query results are capped per-target (MAX_RESULTS_PER_TARGET) and overall
'    (MAX_RESULTS_TOTAL) via SELECT TOP, so a broad query against a large
'    table cannot flood the caller or run away in cost.
'  - MIN_QUERY_LEN guards against expensive full-table scans on 1-character
'    queries; AAM_OS_Search returns "" silently if the query is too short.
'  - Init sub does not read its own IS_ENABLED key; Bootstrap owns that gate.
' =============================================================================

Private Const OS_MOD_ID     As String = "OMNI_SEARCH"
Private Const OS_VERSION    As String = "1.0"
Private Const OS_TARGETS_NS As String = "OSR_TARGETS"

Private m_bInitialised As Boolean


' =============================================================================
'  SECTION 1 � INITIALIZATION
' =============================================================================

' M18-S001: AAM_Initialize_OMNI_SEARCH
Public Sub AAM_Initialize_OMNI_SEARCH()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig OS_MOD_ID, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig OS_MOD_ID, "MIN_QUERY_LEN", "2", False
    AAM_Bootstrap_UpsertConfig OS_MOD_ID, "MAX_RESULTS_PER_TARGET", "10", False
    AAM_Bootstrap_UpsertConfig OS_MOD_ID, "MAX_RESULTS_TOTAL", "50", False
    AAM_Bootstrap_UpsertConfig OS_MOD_ID, "LOG_SEARCHES_TO_AUDIT", "False", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep OS_MOD_ID, "Initialize", "OMNI_SEARCH v" & OS_VERSION & " ready."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_Initialize_OMNI_SEARCH", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 � PRIVATE HELPERS
' =============================================================================

' M18-F001: OS_IsEnabled
Private Function OS_IsEnabled() As Boolean
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(OS_MOD_ID, "IS_ENABLED")
    OS_IsEnabled = (UCase(Trim(sVal)) = "TRUE")
End Function

' M18-F002: OS_TokenValue
Private Function OS_TokenValue(ByVal sTargetSpec As String, ByVal sTokenKey As String) As String
    Dim aTokens() As String
    Dim i         As Integer
    Dim nPos      As Integer
    Dim sTok      As String

    OS_TokenValue = ""
    If Len(sTargetSpec) = 0 Then Exit Function

    aTokens = Split(sTargetSpec, "|")
    For i = 0 To UBound(aTokens)
        sTok = Trim(aTokens(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sTokenKey) Then
                OS_TokenValue = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' M18-F003: OS_IntConfig
Private Function OS_IntConfig(ByVal sKey As String, ByVal nDefault As Integer) As Integer
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(OS_MOD_ID, sKey)
    If Len(Trim(sVal)) = 0 Or Not IsNumeric(sVal) Then
        OS_IntConfig = nDefault
    Else
        OS_IntConfig = CInt(Val(sVal))
        If OS_IntConfig < 1 Then OS_IntConfig = nDefault
    End If
End Function


' =============================================================================
'  SECTION 3 � TARGET STORAGE
' =============================================================================

' M18-S002: AAM_OS_SetTarget
Public Sub AAM_OS_SetTarget(ByVal sTargetName As String, ByVal sTargetSpec As String)
    On Error GoTo ErrHandler

    If Not OS_IsEnabled() Then Exit Sub
    If Trim(sTargetName) = "" Then Exit Sub

    AAM_Bootstrap_UpsertConfig OS_TARGETS_NS, UCase(Trim(sTargetName)), sTargetSpec, False
    AAM_Bootstrap_WriteConfig OS_TARGETS_NS, UCase(Trim(sTargetName)), sTargetSpec, False
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_OS_SetTarget", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M18-F004: AAM_OS_GetTarget
Public Function AAM_OS_GetTarget(ByVal sTargetName As String) As String
    On Error GoTo ErrHandler
    AAM_OS_GetTarget = AAM_Bootstrap_GetConfig(OS_TARGETS_NS, UCase(Trim(sTargetName)))
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_OS_GetTarget", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_OS_GetTarget = ""
End Function

' M18-S003: AAM_OS_DeleteTarget
Public Sub AAM_OS_DeleteTarget(ByVal sTargetName As String)
    On Error GoTo ErrHandler
    Dim db As Object
    Set db = CurrentDb()
    db.Execute "DELETE FROM AAM_tbl_FrameworkConfig WHERE ModName='" & OS_TARGETS_NS & _
               "' AND ConfigKey='" & Replace(UCase(Trim(sTargetName)), "'", "''") & "'", 128
    Set db = Nothing
    AAM_Bootstrap_LogStep OS_MOD_ID, "DeleteTarget", UCase(Trim(sTargetName))
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_OS_DeleteTarget", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M18-F005: AAM_OS_ListTargets
Public Function AAM_OS_ListTargets() As String
    On Error GoTo Fail
    Dim db   As Object
    Dim rs   As Object
    Dim sql  As String
    Dim sOut As String

    sql = "SELECT ConfigKey FROM AAM_tbl_FrameworkConfig WHERE ModName='" & _
          OS_TARGETS_NS & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 4)
    Do While Not rs.EOF
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & Nz(rs!configKey, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_OS_ListTargets = sOut
    Exit Function
Fail:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_OS_ListTargets", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_OS_ListTargets = ""
End Function


' =============================================================================
'  SECTION 4 � SEARCH ENGINE
' =============================================================================

' M18-F006: OS_SearchTarget
Private Function OS_SearchTarget(ByVal sTargetName As String, ByVal sCleanQuery As String, _
                                   ByVal nMaxRows As Integer, ByVal nRemaining As Integer, _
                                   ByRef nTotal As Integer) As String
    On Error GoTo ErrHandler

    Dim sTargetSpec  As String
    Dim sTable       As String
    Dim sFieldsCSV   As String
    Dim aFields()    As String
    Dim sKeyField    As String
    Dim sDisplayField As String
    Dim sLabel       As String
    Dim sWhere       As String
    Dim sSql         As String
    Dim db           As Object
    Dim rs           As Object
    Dim sRows        As String
    Dim nCap         As Integer
    Dim sKeyVal      As String
    Dim sDisplayVal  As String
    Dim i            As Integer

    OS_SearchTarget = ""

    sTargetSpec = AAM_OS_GetTarget(sTargetName)
    If Len(sTargetSpec) = 0 Then Exit Function

    sTable = OS_TokenValue(sTargetSpec, "TABLE")
    sFieldsCSV = OS_TokenValue(sTargetSpec, "FIELDS")
    sKeyField = OS_TokenValue(sTargetSpec, "KEYFIELD")
    sDisplayField = OS_TokenValue(sTargetSpec, "DISPLAYFIELD")
    sLabel = OS_TokenValue(sTargetSpec, "LABEL")
    If Len(sLabel) = 0 Then sLabel = sTargetName
    If Len(sTable) = 0 Or Len(sFieldsCSV) = 0 Then Exit Function

    aFields = Split(sFieldsCSV, ",")
    If Len(sDisplayField) = 0 Then sDisplayField = Trim(aFields(0))

    For i = 0 To UBound(aFields)
        If Len(sWhere) > 0 Then sWhere = sWhere & " OR "
        sWhere = sWhere & "(UCase([" & Trim(aFields(i)) & "]) LIKE UCase('*" & sCleanQuery & "*'))"
    Next i

    nCap = nMaxRows
    If nRemaining < nCap Then nCap = nRemaining
    If nCap < 1 Then Exit Function

    sSql = "SELECT TOP " & nCap & " "
    If Len(sKeyField) > 0 Then sSql = sSql & "[" & Trim(sKeyField) & "], "
    sSql = sSql & "[" & Trim(sDisplayField) & "] FROM [" & Trim(sTable) & "] WHERE " & sWhere

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sSql, 4)  ' dbOpenSnapshot � read-only lookup
    Do While Not rs.EOF
        If Len(sKeyField) > 0 Then
            sKeyVal = Nz(rs.Fields(0).Value, "")
            sDisplayVal = Nz(rs.Fields(1).Value, "")
        Else
            sKeyVal = ""
            sDisplayVal = Nz(rs.Fields(0).Value, "")
        End If

        If Len(sRows) > 0 Then sRows = sRows & vbCrLf
        sRows = sRows & sLabel & Chr(30) & sKeyVal & Chr(30) & sDisplayVal
        nTotal = nTotal + 1
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing

    OS_SearchTarget = sRows
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "OS_SearchTarget", _
               Err.Number, Err.Description, "ERROR", ""
    OS_SearchTarget = ""
End Function

' M18-S004: OS_LogSearch
Private Sub OS_LogSearch(ByVal sQuery As String, ByVal nResults As Integer)
    Dim sFlag As String
    sFlag = AAM_Bootstrap_GetConfig(OS_MOD_ID, "LOG_SEARCHES_TO_AUDIT")
    If UCase(Trim(sFlag)) <> "TRUE" Then Exit Sub

    On Error Resume Next
    AAM_Audit_LogSimple "OMNI_SEARCH", "Query='" & sQuery & "' Results=" & nResults
    On Error GoTo 0
End Sub

' M18-F007: AAM_OS_Search
Public Function AAM_OS_Search(ByVal sQuery As String, Optional ByVal sTargetFilter As String = "") As String
    On Error GoTo ErrHandler

    Dim nMinLen      As Integer
    Dim nMaxPerTarget As Integer
    Dim nMaxTotal    As Integer
    Dim sCleanQuery  As String
    Dim sTargetList  As String
    Dim aTargets()   As String
    Dim i            As Integer
    Dim nTotal       As Integer
    Dim sChunk       As String
    Dim sResult      As String

    AAM_OS_Search = ""
    If Not OS_IsEnabled() Then Exit Function

    nMinLen = OS_IntConfig("MIN_QUERY_LEN", 2)
    If Len(Trim(sQuery)) < nMinLen Then Exit Function

    nMaxPerTarget = OS_IntConfig("MAX_RESULTS_PER_TARGET", 10)
    nMaxTotal = OS_IntConfig("MAX_RESULTS_TOTAL", 50)

    ' ACE LIKE uses "*" as wildcard � strip any literal "*" from the query so
    ' it can't be used to widen the match, then escape single quotes.
    sCleanQuery = Replace(Trim(sQuery), "*", "")
    sCleanQuery = Replace(sCleanQuery, "'", "''")
    If Len(sCleanQuery) < nMinLen Then Exit Function

    sTargetList = AAM_OS_ListTargets()
    If Len(sTargetList) = 0 Then Exit Function
    aTargets = Split(sTargetList, ",")

    nTotal = 0
    For i = 0 To UBound(aTargets)
        If nTotal >= nMaxTotal Then Exit For
        If Len(sTargetFilter) > 0 Then
            If UCase(Trim(aTargets(i))) <> UCase(Trim(sTargetFilter)) Then GoTo NextTarget
        End If

        sChunk = OS_SearchTarget(Trim(aTargets(i)), sCleanQuery, nMaxPerTarget, _
                                  nMaxTotal - nTotal, nTotal)
        If Len(sChunk) > 0 Then
            If Len(sResult) > 0 Then sResult = sResult & vbCrLf
            sResult = sResult & sChunk
        End If
NextTarget:
    Next i

    AAM_OS_Search = sResult
    OS_LogSearch sQuery, nTotal
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_OmniSearch", "AAM_OS_Search", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_OS_Search = ""
End Function


' =============================================================================
'  SECTION 5 � STATUS API
' =============================================================================

' M18-F008: AAM_OmniSearch_IsEnabled
Public Function AAM_OmniSearch_IsEnabled() As Boolean
    AAM_OmniSearch_IsEnabled = OS_IsEnabled()
End Function

' M18-F009: AAM_OmniSearch_IsInitialised
Public Function AAM_OmniSearch_IsInitialised() As Boolean
    AAM_OmniSearch_IsInitialised = m_bInitialised
End Function

' M18-F010: AAM_OmniSearch_GetVersion
Public Function AAM_OmniSearch_GetVersion() As String
    AAM_OmniSearch_GetVersion = OS_VERSION
End Function


' =============================================================================
'  SECTION 6 � DEBUG
' =============================================================================

' M18-S005: AAM_OS_DebugDump
Public Sub AAM_OS_DebugDump()
    On Error Resume Next
    Debug.Print "=== OMNI_SEARCH Debug Dump ==="
    Debug.Print "Version     : " & OS_VERSION
    Debug.Print "Initialised : " & m_bInitialised
    Debug.Print "Enabled     : " & OS_IsEnabled()
    Debug.Print "MinQueryLen : " & OS_IntConfig("MIN_QUERY_LEN", 2)
    Debug.Print "MaxPerTarget: " & OS_IntConfig("MAX_RESULTS_PER_TARGET", 10)
    Debug.Print "MaxTotal    : " & OS_IntConfig("MAX_RESULTS_TOTAL", 50)
    Debug.Print "Targets     : " & AAM_OS_ListTargets()
    Debug.Print "==============================="
End Sub

