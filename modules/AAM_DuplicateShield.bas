Attribute VB_Name = "AAM_DuplicateShield"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_DuplicateShield.bas  |  AccessAdvancedMods  |  Mod #17
'  ModID      : DUPE_SHIELD
'  Version    : 1.0
'  Tier       : 3 — Business
'  INIT_ORDER : 17
'  Depends On : VALIDATION_ENG (init-order only, per Bootstrap registry — no
'               runtime call into Validation Engine is required by this mod;
'               ValidationEngine has no uniqueness/duplicate primitive, so
'               this mod implements its own table-query engine)
'
'  Purpose
'  -------
'  Pre-save duplicate detection. Before a record is committed, checks a
'  target table for existing rows that match a configured set of field
'  values (optionally excluding the record currently being edited), and
'  either warns the user (allow override) or blocks the save outright.
'
'  NO NEW TABLE: rule specs live in AAM_tbl_FrameworkConfig, consistent with
'  the single-table rule.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ModName  = "DUPE_SHIELD"      own settings (IS_ENABLED, STOP_ON_FIRST, etc.)
'  ModName  = "DSH_<FORMNAME>"   one row per named duplicate-check on that form
'  ConfigKey  = <CHECKNAME>
'  ConfigValue = <rule spec>    pipe-delimited KEY=VALUE tokens:
'    TABLE=<table>   | FIELDS=<f1,f2,...>  | KEYFIELD=<pk field>
'    MATCH=EXACT|NOCASE (default NOCASE)  | ACTION=WARN|BLOCK (default WARN)
'    MSG=<text>
'
'  Hook: Private Sub Form_BeforeUpdate(Cancel As Integer)
'            AAM_DSH_ValidateForm Me, Cancel
'        End Sub
'
'  Public API
'  ----------
'  AAM_Initialize_DUPE_SHIELD()
'  AAM_DSH_SetRule(sForm, sCheckName, sRuleSpec)
'  AAM_DSH_GetRule(sForm, sCheckName)                As String
'  AAM_DSH_DeleteRule(sForm, sCheckName)
'  AAM_DSH_ListRules(sForm)                          As String (CSV of check names)
'  AAM_DSH_CheckDuplicate(sTable, sFieldsCSV, sValuesPSV, _
'                          [sKeyField], [vExcludeKeyValue], [bNoCase]) As Variant
'  AAM_DSH_ValidateForm(frm, ByRef Cancel)
'  AAM_DuplicateShield_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_DSH_DebugDump([sForm])
'
'  VBA / ACE notes
'  ---------------
'  - Values are pipe-delimited (sValuesPSV), matching the pipe-delimited rule
'    spec convention used elsewhere (e.g. AAM_ValidationEngine). A value
'    containing a literal "|" is not supported; document this limit to users.
'  - MATCH=NOCASE wraps both sides in UCase(Trim(...)) in the SQL WHERE
'    clause; MATCH=EXACT compares the raw values (ACE's default collation is
'    still case-insensitive for Text fields regardless, per ACE/Jet gotcha —
'    EXACT only skips the UCase/Trim normalization, it is not a guarantee of
'    binary case sensitivity).
'  - Uses dbOpenSnapshot (read-only) rather than dbOpenDynaset/dbSeeChanges —
'    this is a lookup query only, never a write, so no ACE Error 3001 risk.
'  - KEYFIELD exclusion is skipped when frm.NewRecord is True (no existing
'    key yet) or when vExcludeKeyValue is not supplied.
'  - Init sub does not read its own IS_ENABLED key; Bootstrap owns that gate.
' =============================================================================

Private Const DS_MOD_ID    As String = "DUPE_SHIELD"
Private Const DS_VERSION   As String = "1.0"
Private Const DS_NS_PREFIX As String = "DSH_"

Private m_bInitialised As Boolean


' =============================================================================
'  SECTION 1 — INITIALIZATION
' =============================================================================

' M17-S001: AAM_Initialize_DUPE_SHIELD
Public Sub AAM_Initialize_DUPE_SHIELD()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig DS_MOD_ID, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig DS_MOD_ID, "STOP_ON_FIRST", "True", False
    AAM_Bootstrap_UpsertConfig DS_MOD_ID, "LOG_MATCHES_TO_AUDIT", "True", False
    AAM_Bootstrap_UpsertConfig DS_MOD_ID, "DEFAULT_MSG", _
        "A matching record already exists.", False
    AAM_Bootstrap_UpsertConfig DS_MOD_ID, "DEFAULT_ACTION", "WARN", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep DS_MOD_ID, "Initialize", "DUPE_SHIELD v" & DS_VERSION & " ready."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_Initialize_DUPE_SHIELD", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 — PRIVATE HELPERS
' =============================================================================

' M17-F001: DS_Namespace
Private Function DS_Namespace(ByVal sForm As String) As String
    DS_Namespace = DS_NS_PREFIX & UCase(Trim(sForm))
End Function

' M17-F002: DS_IsEnabled
Private Function DS_IsEnabled() As Boolean
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(DS_MOD_ID, "IS_ENABLED")
    DS_IsEnabled = (UCase(Trim(sVal)) = "TRUE")
End Function

' M17-F003: DS_TokenValue
Private Function DS_TokenValue(ByVal sRuleSpec As String, ByVal sTokenKey As String) As String
    Dim aTokens() As String
    Dim i         As Integer
    Dim nPos      As Integer
    Dim sTok      As String

    DS_TokenValue = ""
    If Len(sRuleSpec) = 0 Then Exit Function

    aTokens = Split(sRuleSpec, "|")
    For i = 0 To UBound(aTokens)
        sTok = Trim(aTokens(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sTokenKey) Then
                DS_TokenValue = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function

' M17-F004: DS_Msg
Private Function DS_Msg(ByVal sCustom As String, ByVal sBuiltDefault As String) As String
    If Len(Trim(sCustom)) > 0 Then
        DS_Msg = sCustom
    Else
        DS_Msg = sBuiltDefault
    End If
End Function


' =============================================================================
'  SECTION 3 — RULE STORAGE
' =============================================================================

' M17-S002: AAM_DSH_SetRule
Public Sub AAM_DSH_SetRule(ByVal sForm As String, ByVal sCheckName As String, _
                            ByVal sRuleSpec As String)
    On Error GoTo ErrHandler

    If Not DS_IsEnabled() Then Exit Sub
    If Trim(sForm) = "" Or Trim(sCheckName) = "" Then Exit Sub

    AAM_Bootstrap_UpsertConfig DS_Namespace(sForm), UCase(Trim(sCheckName)), sRuleSpec, False
    AAM_Bootstrap_WriteConfig DS_Namespace(sForm), UCase(Trim(sCheckName)), sRuleSpec, False
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_SetRule", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M17-F005: AAM_DSH_GetRule
Public Function AAM_DSH_GetRule(ByVal sForm As String, ByVal sCheckName As String) As String
    On Error GoTo ErrHandler
    AAM_DSH_GetRule = AAM_Bootstrap_GetConfig(DS_Namespace(sForm), UCase(Trim(sCheckName)))
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_GetRule", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_DSH_GetRule = ""
End Function

' M17-S003: AAM_DSH_DeleteRule
Public Sub AAM_DSH_DeleteRule(ByVal sForm As String, ByVal sCheckName As String)
    On Error GoTo ErrHandler
    Dim db As Object
    Set db = CurrentDb()
    db.Execute "DELETE FROM AAM_tbl_FrameworkConfig WHERE ModName='" & _
               Replace(DS_Namespace(sForm), "'", "''") & "' AND ConfigKey='" & _
               Replace(UCase(Trim(sCheckName)), "'", "''") & "'", 128
    Set db = Nothing
    AAM_Bootstrap_LogStep DS_MOD_ID, "DeleteRule", DS_Namespace(sForm) & "." & UCase(sCheckName)
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_DeleteRule", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M17-F006: AAM_DSH_ListRules
Public Function AAM_DSH_ListRules(ByVal sForm As String) As String
    On Error GoTo Fail
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String
    Dim sOut As String

    sql = "SELECT ConfigKey FROM AAM_tbl_FrameworkConfig WHERE ModName='" & _
          Replace(DS_Namespace(sForm), "'", "''") & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 4)
    Do While Not rs.EOF
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & Nz(rs!configKey, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_DSH_ListRules = sOut
    Exit Function
Fail:
    AAM_DSH_ListRules = ""
End Function


' =============================================================================
'  SECTION 4 — DUPLICATE QUERY ENGINE
' =============================================================================

' M17-F007: AAM_DSH_CheckDuplicate
'   sFieldsCSV  : comma-delimited list of field names, e.g. "FirstName,LastName,Phone"
'   sValuesPSV  : pipe-delimited list of values, same order, e.g. "John|Smith|555-1234"
'   sKeyField   : optional PK field name; if supplied, its value is returned on match
'   vExcludeKeyValue : optional — current record's own key, to exclude self on edit
'   bNoCase     : True = wrap comparisons in UCase(Trim(...)) (default True)
'   Returns     : the matching record's key value if sKeyField given and a match is
'                 found; True if a match is found and no sKeyField given;
'                 Null if no duplicate found.
Public Function AAM_DSH_CheckDuplicate(ByVal sTable As String, ByVal sFieldsCSV As String, _
        ByVal sValuesPSV As String, Optional ByVal sKeyField As String = "", _
        Optional ByVal vExcludeKeyValue As Variant, Optional ByVal bNoCase As Boolean = True) As Variant
    On Error GoTo ErrHandler

    Dim aFields() As String
    Dim aValues() As String
    Dim i         As Integer
    Dim sWhere    As String
    Dim sSql      As String
    Dim sSelect   As String
    Dim db        As Object
    Dim rs        As Object

    AAM_DSH_CheckDuplicate = Null

    If Trim(sTable) = "" Or Trim(sFieldsCSV) = "" Then Exit Function

    aFields = Split(sFieldsCSV, ",")
    aValues = Split(sValuesPSV, "|")
    If UBound(aFields) <> UBound(aValues) Then
        AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_CheckDuplicate", _
                   0, "Field/value count mismatch for table " & sTable, "WARNING", ""
        Exit Function
    End If

    For i = 0 To UBound(aFields)
        If Len(sWhere) > 0 Then sWhere = sWhere & " AND "
        If bNoCase Then
            sWhere = sWhere & "(UCase(Trim([" & Trim(aFields(i)) & "]))=UCase(Trim('" & _
                     Replace(Trim(aValues(i)), "'", "''") & "')))"
        Else
            sWhere = sWhere & "([" & Trim(aFields(i)) & "]='" & _
                     Replace(Trim(aValues(i)), "'", "''") & "')"
        End If
    Next i

    If Len(Trim(sKeyField)) > 0 And Not IsMissing(vExcludeKeyValue) Then
        If Not IsEmpty(vExcludeKeyValue) Then
            If IsNumeric(vExcludeKeyValue) Then
                sWhere = sWhere & " AND ([" & Trim(sKeyField) & "]<>" & CStr(vExcludeKeyValue) & ")"
            Else
                sWhere = sWhere & " AND ([" & Trim(sKeyField) & "]<>'" & _
                         Replace(CStr(vExcludeKeyValue), "'", "''") & "')"
            End If
        End If
    End If

    If Len(Trim(sKeyField)) > 0 Then
        sSelect = "[" & Trim(sKeyField) & "]"
    Else
        sSelect = "*"
    End If

    sSql = "SELECT TOP 1 " & sSelect & " FROM [" & Trim(sTable) & "] WHERE " & sWhere

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sSql, 4)  ' dbOpenSnapshot — read-only lookup
    If Not rs.EOF Then
        If Len(Trim(sKeyField)) > 0 Then
            AAM_DSH_CheckDuplicate = rs.Fields(0).Value
        Else
            AAM_DSH_CheckDuplicate = True
        End If
    Else
        AAM_DSH_CheckDuplicate = Null
    End If
    rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_CheckDuplicate", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_DSH_CheckDuplicate = Null
End Function


' =============================================================================
'  SECTION 5 — FORM HOOK
' =============================================================================

' M17-S004: AAM_DSH_ValidateForm
Public Sub AAM_DSH_ValidateForm(ByVal frm As Object, ByRef Cancel As Integer)
    On Error GoTo ErrHandler

    If Not DS_IsEnabled() Then Exit Sub

    Dim sChecks()  As String
    Dim sList      As String
    Dim i          As Integer
    Dim sCheckName As String
    Dim sRuleSpec  As String
    Dim sTable     As String
    Dim sFieldsCSV As String
    Dim aFields()  As String
    Dim sValuesPSV As String
    Dim sKeyField  As String
    Dim sAction    As String
    Dim sMatch     As String
    Dim sCustomMsg As String
    Dim vExclude   As Variant
    Dim vMatchKey  As Variant
    Dim j          As Integer
    Dim vFieldVal  As Variant
    Dim bStopFirst As Boolean
    Dim sFail      As String
    Dim iResp      As Integer

    bStopFirst = (UCase(Trim(AAM_Bootstrap_GetConfig(DS_MOD_ID, "STOP_ON_FIRST"))) <> "FALSE")

    sList = AAM_DSH_ListRules(frm.Name)
    If Len(sList) = 0 Then Exit Sub

    sChecks = Split(sList, ",")
    For i = 0 To UBound(sChecks)
        sCheckName = sChecks(i)
        sRuleSpec = AAM_DSH_GetRule(frm.Name, sCheckName)
        If Len(sRuleSpec) = 0 Then GoTo NextCheck

        sTable = DS_TokenValue(sRuleSpec, "TABLE")
        sFieldsCSV = DS_TokenValue(sRuleSpec, "FIELDS")
        sKeyField = DS_TokenValue(sRuleSpec, "KEYFIELD")
        sAction = UCase(DS_TokenValue(sRuleSpec, "ACTION"))
        sMatch = UCase(DS_TokenValue(sRuleSpec, "MATCH"))
        sCustomMsg = DS_TokenValue(sRuleSpec, "MSG")
        If Len(sAction) = 0 Then sAction = "WARN"

        If Len(sTable) = 0 Or Len(sFieldsCSV) = 0 Then GoTo NextCheck

        ' --- gather current field values from the bound controls ----------
        aFields = Split(sFieldsCSV, ",")
        sValuesPSV = ""
        For j = 0 To UBound(aFields)
            On Error Resume Next
            vFieldVal = frm.Controls(Trim(aFields(j))).Value
            If Err.Number <> 0 Then
                Err.Clear
                On Error GoTo ErrHandler
                GoTo NextCheck
            End If
            On Error GoTo ErrHandler
            If j > 0 Then sValuesPSV = sValuesPSV & "|"
            sValuesPSV = sValuesPSV & Nz(vFieldVal, "")
        Next j

        ' --- self-exclude on edit (never on a new record) ------------------
        vExclude = Empty
        If Not frm.NewRecord And Len(sKeyField) > 0 Then
            On Error Resume Next
            vExclude = frm.Controls(Trim(sKeyField)).Value
            On Error GoTo ErrHandler
        End If

        vMatchKey = AAM_DSH_CheckDuplicate(sTable, sFieldsCSV, sValuesPSV, sKeyField, _
                                            vExclude, (sMatch <> "EXACT"))

        If Not IsNull(vMatchKey) Then
            sFail = DS_Msg(sCustomMsg, "A matching record already exists.")

            If sAction = "BLOCK" Then
                MsgBox sFail, vbCritical, "Duplicate Found"
                DS_LogMatch frm.Name, sCheckName, sFail, "BLOCK"
                Cancel = True
                If bStopFirst Then Exit For
            Else
                iResp = MsgBox(sFail & vbCrLf & vbCrLf & "Save anyway?", _
                                vbExclamation + vbYesNo, "Possible Duplicate")
                DS_LogMatch frm.Name, sCheckName, sFail, "WARN"
                If iResp = vbNo Then
                    Cancel = True
                    If bStopFirst Then Exit For
                End If
            End If
        End If
NextCheck:
    Next i

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_DuplicateShield", "AAM_DSH_ValidateForm", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M17-F008: DS_LogMatch
Private Sub DS_LogMatch(ByVal sForm As String, ByVal sCheckName As String, _
                         ByVal sFail As String, ByVal sAction As String)
    Dim sLogFlag As String
    sLogFlag = AAM_Bootstrap_GetConfig(DS_MOD_ID, "LOG_MATCHES_TO_AUDIT")
    If UCase(Trim(sLogFlag)) <> "TRUE" Then Exit Sub

    On Error Resume Next
    AAM_Audit_LogSimple "DUPLICATE_" & sAction, sForm & "." & sCheckName & ": " & sFail
    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 6 — STATUS API
' =============================================================================

' M17-F009: AAM_DuplicateShield_IsEnabled
Public Function AAM_DuplicateShield_IsEnabled() As Boolean
    AAM_DuplicateShield_IsEnabled = DS_IsEnabled()
End Function

' M17-F010: AAM_DuplicateShield_IsInitialised
Public Function AAM_DuplicateShield_IsInitialised() As Boolean
    AAM_DuplicateShield_IsInitialised = m_bInitialised
End Function

' M17-F011: AAM_DuplicateShield_GetVersion
Public Function AAM_DuplicateShield_GetVersion() As String
    AAM_DuplicateShield_GetVersion = DS_VERSION
End Function


' =============================================================================
'  SECTION 7 — DEBUG
' =============================================================================

' M17-S005: AAM_DSH_DebugDump
Public Sub AAM_DSH_DebugDump(Optional ByVal sForm As String = "")
    On Error Resume Next
    Debug.Print "=== DUPE_SHIELD Debug Dump ==="
    Debug.Print "Version     : " & DS_VERSION
    Debug.Print "Initialised : " & m_bInitialised
    Debug.Print "Enabled     : " & DS_IsEnabled()
    If Len(sForm) > 0 Then
        Debug.Print "Form NS     : " & DS_Namespace(sForm)
        Debug.Print "Checks      : " & AAM_DSH_ListRules(sForm)
    End If
    Debug.Print "==============================="
End Sub
