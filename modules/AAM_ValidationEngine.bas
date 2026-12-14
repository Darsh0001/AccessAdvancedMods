Attribute VB_Name = "AAM_ValidationEngine"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_ValidationEngine.bas  |  AccessAdvancedMods  |  Mod #10
'  ModID      : VALIDATION_ENG
'  Version    : 1.0
'  Tier       : 2 � Professional
'  INIT_ORDER : 10
'  Depends On : AUDIT_TRAIL
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ModName  = "VALIDATION_ENG"   own settings (IS_ENABLED, STOP_ON_FIRST, etc.)
'  ModName  = "VLD_<FORMNAME>"   one row per validated field on that form
'  ConfigKey  = <FIELDNAME>
'  ConfigValue = <rule spec>    pipe-delimited KEY=VALUE tokens:
'    REQUIRED=1 | MINLEN=n | MAXLEN=n | MIN=n | MAX=n | PATTERN=<Like pattern> | MSG=<text>
'
'  Hook: Private Sub Form_BeforeUpdate(Cancel As Integer)
'            AAM_VLD_ValidateForm Me, Cancel
'        End Sub
' =============================================================================

Private Const VE_MOD_ID    As String = "VALIDATION_ENG"
Private Const VE_VERSION   As String = "1.0"
Private Const VE_NS_PREFIX As String = "VLD_"

Private m_bInitialised As Boolean


' =============================================================================
'  SECTION 1 � INITIALIZATION
' =============================================================================

' M10-S001: AAM_Initialize_VALIDATION_ENG
Public Sub AAM_Initialize_VALIDATION_ENG()
    On Error GoTo ErrHandler

    If m_bInitialised Then Exit Sub

    AAM_Bootstrap_UpsertConfig VE_MOD_ID, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig VE_MOD_ID, "STOP_ON_FIRST", "True", False
    AAM_Bootstrap_UpsertConfig VE_MOD_ID, "LOG_FAILURES_TO_AUDIT", "True", False
    AAM_Bootstrap_UpsertConfig VE_MOD_ID, "DEFAULT_MSG", "Please correct the highlighted field.", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep VE_MOD_ID, "Initialize", "VALIDATION_ENG v" & VE_VERSION & " ready."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_Initialize_VALIDATION_ENG", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 � PRIVATE HELPERS
' =============================================================================

' M10-F001: VE_Namespace
Private Function VE_Namespace(ByVal sForm As String) As String
    VE_Namespace = VE_NS_PREFIX & UCase(Trim(sForm))
End Function

' M10-F002: VE_IsEnabled
Private Function VE_IsEnabled() As Boolean
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(VE_MOD_ID, "IS_ENABLED")
    VE_IsEnabled = (UCase(Trim(sVal)) = "TRUE")
End Function

' M10-F003: VE_TokenValue
Private Function VE_TokenValue(ByVal sRuleSpec As String, ByVal sTokenKey As String) As String
    Dim aTokens() As String
    Dim i         As Integer
    Dim nPos      As Integer
    Dim sTok      As String

    VE_TokenValue = ""
    If Len(sRuleSpec) = 0 Then Exit Function

    aTokens = Split(sRuleSpec, "|")
    For i = 0 To UBound(aTokens)
        sTok = Trim(aTokens(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If UCase(Left(sTok, nPos - 1)) = UCase(sTokenKey) Then
                VE_TokenValue = Mid(sTok, nPos + 1)
                Exit Function
            End If
        End If
    Next i
End Function


' =============================================================================
'  SECTION 3 � RULE STORAGE
' =============================================================================

' M10-S002: AAM_VLD_SetRule
Public Sub AAM_VLD_SetRule(ByVal sForm As String, ByVal sField As String, _
                            ByVal sRuleSpec As String)
    On Error GoTo ErrHandler

    If Not VE_IsEnabled() Then Exit Sub
    If Trim(sForm) = "" Or Trim(sField) = "" Then Exit Sub

    AAM_Bootstrap_UpsertConfig VE_Namespace(sForm), UCase(Trim(sField)), sRuleSpec, False
    AAM_Bootstrap_WriteConfig VE_Namespace(sForm), UCase(Trim(sField)), sRuleSpec, False
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_SetRule", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M10-F004: AAM_VLD_GetRule
Public Function AAM_VLD_GetRule(ByVal sForm As String, ByVal sField As String) As String
    On Error GoTo ErrHandler
    AAM_VLD_GetRule = AAM_Bootstrap_GetConfig(VE_Namespace(sForm), UCase(Trim(sField)))
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_GetRule", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_VLD_GetRule = ""
End Function

' M10-S003: AAM_VLD_DeleteRule
Public Sub AAM_VLD_DeleteRule(ByVal sForm As String, ByVal sField As String)
    On Error GoTo ErrHandler
    Dim db As Object
    Set db = CurrentDb()
    db.Execute "DELETE FROM AAM_tbl_FrameworkConfig WHERE ModName='" & _
               Replace(VE_Namespace(sForm), "'", "''") & "' AND ConfigKey='" & _
               Replace(UCase(Trim(sField)), "'", "''") & "'", 128
    Set db = Nothing
    AAM_Bootstrap_LogStep VE_MOD_ID, "DeleteRule", VE_Namespace(sForm) & "." & UCase(sField)
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_DeleteRule", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M10-F005: AAM_VLD_ListRules
Public Function AAM_VLD_ListRules(ByVal sForm As String) As String
    On Error GoTo Fail
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String
    Dim sOut As String

    sql = "SELECT ConfigKey FROM AAM_tbl_FrameworkConfig WHERE ModName='" & _
          Replace(VE_Namespace(sForm), "'", "''") & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 2)
    Do While Not rs.EOF
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & Nz(rs!configKey, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_VLD_ListRules = sOut
    Exit Function
Fail:
    AAM_VLD_ListRules = ""
End Function


' =============================================================================
'  SECTION 4 � EVALUATION
' =============================================================================

' M10-F006: AAM_VLD_ValidateValue
Public Function AAM_VLD_ValidateValue(ByVal vValue As Variant, ByVal sRuleSpec As String) As String
    On Error GoTo ErrHandler

    Dim sStr    As String
    Dim sCustom As String
    Dim sTok    As String
    Dim bBlank  As Boolean

    If Len(Trim(sRuleSpec)) = 0 Then
        AAM_VLD_ValidateValue = ""
        Exit Function
    End If

    sCustom = VE_TokenValue(sRuleSpec, "MSG")
    bBlank = IsNull(vValue)
    If Not bBlank Then
        If VarType(vValue) = vbString Then
            sStr = vValue
            bBlank = (Len(Trim(sStr)) = 0)
        Else
            sStr = CStr(vValue)
        End If
    Else
        sStr = ""
    End If

    ' --- REQUIRED -----------------------------------------------------------
    sTok = VE_TokenValue(sRuleSpec, "REQUIRED")
    If sTok = "1" Then
        If bBlank Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "This field is required.")
            Exit Function
        End If
    End If

    If bBlank Then
        AAM_VLD_ValidateValue = ""
        Exit Function
    End If

    ' --- MINLEN / MAXLEN ------------------------------------------------------
    sTok = VE_TokenValue(sRuleSpec, "MINLEN")
    If Len(sTok) > 0 Then
        If Len(sStr) < CLng(sTok) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Minimum length is " & sTok & ".")
            Exit Function
        End If
    End If

    sTok = VE_TokenValue(sRuleSpec, "MAXLEN")
    If Len(sTok) > 0 Then
        If Len(sStr) > CLng(sTok) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Maximum length is " & sTok & ".")
            Exit Function
        End If
    End If

    ' --- MIN / MAX (numeric) -------------------------------------------------
    sTok = VE_TokenValue(sRuleSpec, "MIN")
    If Len(sTok) > 0 Then
        If Not IsNumeric(sStr) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Value must be numeric.")
            Exit Function
        ElseIf CDbl(sStr) < CDbl(sTok) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Minimum value is " & sTok & ".")
            Exit Function
        End If
    End If

    sTok = VE_TokenValue(sRuleSpec, "MAX")
    If Len(sTok) > 0 Then
        If Not IsNumeric(sStr) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Value must be numeric.")
            Exit Function
        ElseIf CDbl(sStr) > CDbl(sTok) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Maximum value is " & sTok & ".")
            Exit Function
        End If
    End If

    ' --- PATTERN (ACE Like) ---------------------------------------------------
    sTok = VE_TokenValue(sRuleSpec, "PATTERN")
    If Len(sTok) > 0 Then
        If Not (sStr Like sTok) Then
            AAM_VLD_ValidateValue = VE_Msg(sCustom, "Value does not match the required format.")
            Exit Function
        End If
    End If

    AAM_VLD_ValidateValue = ""
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_ValidateValue", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_VLD_ValidateValue = ""
End Function

' M10-F007: VE_Msg
Private Function VE_Msg(ByVal sCustom As String, ByVal sBuiltDefault As String) As String
    If Len(Trim(sCustom)) > 0 Then
        VE_Msg = sCustom
    Else
        VE_Msg = sBuiltDefault
    End If
End Function

' M10-F008: AAM_VLD_ValidateField
Public Function AAM_VLD_ValidateField(ByVal sForm As String, ByVal sField As String, _
                                       ByVal vValue As Variant) As String
    On Error GoTo ErrHandler

    If Not VE_IsEnabled() Then
        AAM_VLD_ValidateField = ""
        Exit Function
    End If

    Dim sRuleSpec As String
    sRuleSpec = AAM_VLD_GetRule(sForm, sField)
    If Len(sRuleSpec) = 0 Then
        AAM_VLD_ValidateField = ""
        Exit Function
    End If

    AAM_VLD_ValidateField = AAM_VLD_ValidateValue(vValue, sRuleSpec)
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_ValidateField", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_VLD_ValidateField = ""
End Function


' =============================================================================
'  SECTION 5 � FORM HOOK
' =============================================================================

' M10-S004: AAM_VLD_ValidateForm
Public Sub AAM_VLD_ValidateForm(ByVal frm As Object, ByRef Cancel As Integer)
    On Error GoTo ErrHandler

    If Not VE_IsEnabled() Then Exit Sub

    Dim sFields() As String
    Dim sList     As String
    Dim i         As Integer
    Dim sField    As String
    Dim sRuleSpec As String
    Dim vValue    As Variant
    Dim sFail     As String
    Dim bStopFirst As Boolean

    bStopFirst = (UCase(Trim(AAM_Bootstrap_GetConfig(VE_MOD_ID, "STOP_ON_FIRST"))) <> "FALSE")

    sList = AAM_VLD_ListRules(frm.Name)
    If Len(sList) = 0 Then Exit Sub

    sFields = Split(sList, ",")
    For i = 0 To UBound(sFields)
        sField = sFields(i)

        On Error Resume Next
        vValue = frm.Controls(sField).Value
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo ErrHandler
            GoTo NextField
        End If
        On Error GoTo ErrHandler

        sRuleSpec = AAM_VLD_GetRule(frm.Name, sField)
        sFail = AAM_VLD_ValidateValue(vValue, sRuleSpec)

        If Len(sFail) > 0 Then
            MsgBox sFail, vbExclamation, "Validation"
            VE_LogFailure frm.Name, sField, sFail
            On Error Resume Next
            frm.Controls(sField).SetFocus
            On Error GoTo ErrHandler
            Cancel = True
            If bStopFirst Then Exit For
        End If
NextField:
    Next i

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_ValidationEngine", "AAM_VLD_ValidateForm", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M10-F009: VE_LogFailure
Private Sub VE_LogFailure(ByVal sForm As String, ByVal sField As String, ByVal sFail As String)
    Dim sLogFlag As String
    sLogFlag = AAM_Bootstrap_GetConfig(VE_MOD_ID, "LOG_FAILURES_TO_AUDIT")
    If UCase(Trim(sLogFlag)) <> "TRUE" Then Exit Sub

    On Error Resume Next
    AAM_Audit_LogSimple "VALIDATION_FAIL", sForm & "." & sField & ": " & sFail
    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 6 � STATUS API
' =============================================================================

' M10-F010: AAM_ValidationEngine_IsEnabled
Public Function AAM_ValidationEngine_IsEnabled() As Boolean
    AAM_ValidationEngine_IsEnabled = VE_IsEnabled()
End Function

' M10-F011: AAM_ValidationEngine_IsInitialised
Public Function AAM_ValidationEngine_IsInitialised() As Boolean
    AAM_ValidationEngine_IsInitialised = m_bInitialised
End Function

' M10-F012: AAM_ValidationEngine_GetVersion
Public Function AAM_ValidationEngine_GetVersion() As String
    AAM_ValidationEngine_GetVersion = VE_VERSION
End Function


' =============================================================================
'  SECTION 7 � DEBUG
' =============================================================================

' M10-S005: AAM_VLD_DebugDump
Public Sub AAM_VLD_DebugDump(Optional ByVal sForm As String = "")
    On Error Resume Next
    Debug.Print "=== VALIDATION_ENG Debug Dump ==="
    Debug.Print "Version     : " & VE_VERSION
    Debug.Print "Initialised : " & m_bInitialised
    Debug.Print "Enabled     : " & VE_IsEnabled()
    If Len(sForm) > 0 Then
        Debug.Print "Form NS     : " & VE_Namespace(sForm)
        Debug.Print "Rules       : " & AAM_VLD_ListRules(sForm)
    End If
    Debug.Print "================================="
End Sub

