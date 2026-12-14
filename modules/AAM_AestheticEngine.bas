Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_AestheticEngine.bas  |  AccessAdvancedMods  |  Mod #11
'  ModID      : AESTHETIC_ENG
'  Version    : 1.0
'  Tier       : 2 — Professional
'  INIT_ORDER : 11
'  Depends On : GATEKEEPER
'
'  Purpose
'  -------
'  Provides a full theming engine for Access applications. Applies colour
'  palettes and font settings to open forms and reports at runtime, stores
'  up to 5 named themes in AAM_tbl_FrameworkConfig, tracks which theme is
'  active, and maintains a rollback stack of the last 5 applied themes so
'  any prior theme can be restored in one call.
'
'  No new tables are created. All state lives in AAM_tbl_FrameworkConfig
'  under ModName = "AESTHETIC_ENG".
'
'  Key config entries
'  ------------------
'  AESTHETIC_ENG / IS_ENABLED         — Boolean gate
'  AESTHETIC_ENG / ACTIVE_THEME       — name of currently applied theme
'  AESTHETIC_ENG / ROLLBACK_STACK     — pipe-delimited list of last 5 theme names
'  AESTHETIC_ENG / THEME_<NAME>       — JSON-like pipe-delimited theme payload
'  AESTHETIC_ENG / ALLOW_USER_SWITCH  — whether non-ADMIN users may switch theme
'
'  Theme payload format (stored as a single ConfigValue string)
'  ------------------------------------------------------------
'  BACK_COLOR=<long>|FORE_COLOR=<long>|BORDER_COLOR=<long>|
'  FONT_NAME=<string>|FONT_SIZE=<integer>|FONT_BOLD=<0|1>|
'  HEADER_BACK=<long>|HEADER_FORE=<long>|BTN_BACK=<long>|BTN_FORE=<long>
'
'  Public API
'  ----------
'  AAM_AE_ApplyTheme(sThemeName)      — apply named theme to all open forms/reports
'  AAM_AE_SaveTheme(sName, payload)   — persist a theme payload by name
'  AAM_AE_DeleteTheme(sName)          — remove a named theme
'  AAM_AE_Rollback()                  — revert to the previous theme
'  AAM_AE_ListThemes()                — comma-separated list of stored theme names
'  AAM_AE_GetActiveTheme()            — name of currently active theme
'  AAM_AE_GetThemePayload(sName)      — raw payload string for a named theme
'  AAM_AE_ApplyToObject(obj, sName)   — apply theme to a single form/report object
'  AAM_AestheticEngine_IsEnabled()    — Boolean gate
'  AAM_AestheticEngine_IsInitialised()
'  AAM_AestheticEngine_GetVersion()
'
'  VBA / ACE notes
'  ---------------
'  - All form/report property writes are wrapped in On Error Resume Next
'    because not every control exposes every colour/font property.
'  - Theme names are case-sensitive (Option Compare Binary).
'  - Rollback stack is a pipe-delimited string; max depth = AE_STACK_DEPTH.
'  - AAM_Bootstrap_WriteConfig keeps the in-memory cache in sync.
' =============================================================================


' =============================================================================
'  SECTION 1 — CONSTANTS & MODULE STATE
' =============================================================================

' M11: Module constants
Private Const AE_MOD         As String = "AESTHETIC_ENG"
Private Const AE_VERSION     As String = "1.0"
Private Const AE_STACK_DEPTH As Integer = 5

' Config keys
Private Const AE_KEY_ACTIVE        As String = "ACTIVE_THEME"
Private Const AE_KEY_STACK         As String = "ROLLBACK_STACK"
Private Const AE_KEY_USER_SWITCH   As String = "ALLOW_USER_SWITCH"
Private Const AE_KEY_THEME_PREFIX  As String = "THEME_"

' Built-in seed theme names
Private Const AE_THEME_DEFAULT     As String = "DEFAULT"
Private Const AE_THEME_DARK        As String = "DARK"
Private Const AE_THEME_LIGHT       As String = "LIGHT"

' Module state
Private m_IsEnabled    As Boolean
Private m_Initialised  As Boolean


' =============================================================================
'  SECTION 2 — INITIALISATION
' =============================================================================

' M11-S001: AAM_Initialize_AESTHETIC_ENG
' Called by Bootstrap at INIT_ORDER 11.
Public Sub AAM_Initialize_AESTHETIC_ENG()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    ' No secondary IS_ENABLED check here — set unconditionally.
    m_IsEnabled = True

    ' Seed default config keys (idempotent — UpsertConfig inserts only if absent)
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_ACTIVE, AE_THEME_DEFAULT, False, False
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_STACK, "", False, False
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_USER_SWITCH, "False", False, False

    ' Seed built-in themes if absent
    AE_SeedBuiltInThemes

    m_Initialised = True
    AAM_Bootstrap_LogStep AE_MOD, "AAM_Initialize_AESTHETIC_ENG", "OK v" & AE_VERSION
    Exit Sub

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_Initialize_AESTHETIC_ENG", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 3 — THEME APPLICATION
' =============================================================================

' M11-F001: AAM_AE_ApplyTheme
' Applies a named theme to every open form and report.
' Returns True on success.
Public Function AAM_AE_ApplyTheme(ByVal sThemeName As String) As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_ApplyTheme = False
        Exit Function
    End If

    ' Permission check: non-ADMIN users blocked unless ALLOW_USER_SWITCH = True
    If Not AE_CanSwitch() Then
        AAM_AE_ApplyTheme = False
        Exit Function
    End If

    ' Load payload
    Dim sPayload As String
    sPayload = AE_LoadPayload(sThemeName)
    If Len(sPayload) = 0 Then
        AAM_AE_ApplyTheme = False
        Exit Function
    End If

    ' Push current active theme onto rollback stack before switching
    AE_PushStack AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_ACTIVE, AE_THEME_DEFAULT)

    ' Apply to all open forms
    Dim frm As Object
    Dim i   As Integer
    For i = 0 To Forms.count - 1
        Set frm = Forms(i)
        AE_PaintObject frm, sPayload
        Set frm = Nothing
    Next i

    ' Apply to all open reports
    Dim rpt As Object
    For i = 0 To Reports.count - 1
        Set rpt = Reports(i)
        AE_PaintObject rpt, sPayload
        Set rpt = Nothing
    Next i

    ' Persist active theme
    AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_ACTIVE, sThemeName, False
    AAM_AE_ApplyTheme = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_ApplyTheme", _
                     Err.Number, Err.Description, "ERROR", sThemeName
    AAM_AE_ApplyTheme = False
End Function


' M11-F002: AAM_AE_ApplyToObject
' Applies a named theme to a single form or report object.
' Useful for Form_Open hooks where only one form needs theming.
Public Function AAM_AE_ApplyToObject(ByVal obj As Object, _
                                      ByVal sThemeName As String) As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_ApplyToObject = False
        Exit Function
    End If

    Dim sPayload As String
    sPayload = AE_LoadPayload(sThemeName)
    If Len(sPayload) = 0 Then
        sPayload = AE_LoadPayload(AE_THEME_DEFAULT)
    End If

    If Len(sPayload) = 0 Then
        AAM_AE_ApplyToObject = False
        Exit Function
    End If

    AE_PaintObject obj, sPayload
    AAM_AE_ApplyToObject = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_ApplyToObject", _
                     Err.Number, Err.Description, "ERROR", sThemeName
    AAM_AE_ApplyToObject = False
End Function


' M11-F003: AAM_AE_Rollback
' Reverts to the previous theme by popping the rollback stack.
Public Function AAM_AE_Rollback() As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_Rollback = False
        Exit Function
    End If

    Dim sPrev As String
    sPrev = AE_PopStack()

    If Len(sPrev) = 0 Then
        ' Nothing on stack — nothing to roll back to
        AAM_AE_Rollback = False
        Exit Function
    End If

    ' Re-apply without re-pushing onto stack
    Dim sPayload As String
    sPayload = AE_LoadPayload(sPrev)
    If Len(sPayload) = 0 Then
        AAM_AE_Rollback = False
        Exit Function
    End If

    Dim frm As Object
    Dim i   As Integer
    For i = 0 To Forms.count - 1
        Set frm = Forms(i)
        AE_PaintObject frm, sPayload
        Set frm = Nothing
    Next i

    Dim rpt As Object
    For i = 0 To Reports.count - 1
        Set rpt = Reports(i)
        AE_PaintObject rpt, sPayload
        Set rpt = Nothing
    Next i

    AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_ACTIVE, sPrev, False
    AAM_AE_Rollback = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_Rollback", _
                     Err.Number, Err.Description, "ERROR"
    AAM_AE_Rollback = False
End Function


' =============================================================================
'  SECTION 4 — THEME MANAGEMENT
' =============================================================================

' M11-F004: AAM_AE_SaveTheme
' Persists a theme payload under the given name.
' sPayload must follow the pipe-delimited KEY=VALUE format.
Public Function AAM_AE_SaveTheme(ByVal sName As String, _
                                  ByVal sPayload As String) As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_SaveTheme = False
        Exit Function
    End If

    If Len(Trim(sName)) = 0 Or Len(Trim(sPayload)) = 0 Then
        AAM_AE_SaveTheme = False
        Exit Function
    End If

    AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_THEME_PREFIX & UCase(sName), sPayload, False
    AAM_AE_SaveTheme = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_SaveTheme", _
                     Err.Number, Err.Description, "ERROR", sName
    AAM_AE_SaveTheme = False
End Function


' M11-F005: AAM_AE_DeleteTheme
' Removes a named theme. Built-in themes (DEFAULT, DARK, LIGHT) cannot be deleted.
Public Function AAM_AE_DeleteTheme(ByVal sName As String) As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_DeleteTheme = False
        Exit Function
    End If

    Dim sUpper As String
    sUpper = UCase(Trim(sName))

    ' Protect built-in themes
    If sUpper = AE_THEME_DEFAULT Or sUpper = AE_THEME_DARK Or _
       sUpper = AE_THEME_LIGHT Then
        AAM_AE_DeleteTheme = False
        Exit Function
    End If

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT * FROM AAM_tbl_FrameworkConfig " & _
        "WHERE ModName='" & AE_MOD & "' AND ConfigKey='" & _
        AE_KEY_THEME_PREFIX & sUpper & "'", 2)

    If Not rs.EOF Then
        rs.Delete
    End If

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    AAM_Bootstrap_RefreshCacheEntry AE_MOD, AE_KEY_THEME_PREFIX & sUpper, "", False
    'AAM_Bootstrap_RefreshCacheEntry AE_MOD, AE_KEY_THEME_PREFIX & sUpper, ""
    AAM_AE_DeleteTheme = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_DeleteTheme", _
                     Err.Number, Err.Description, "ERROR", sName
    AAM_AE_DeleteTheme = False
End Function


' M11-F006: AAM_AE_ListThemes
' Returns a comma-separated list of all stored theme names.
Public Function AAM_AE_ListThemes() As String
    On Error GoTo ErrExit

    If Not m_IsEnabled Then
        AAM_AE_ListThemes = ""
        Exit Function
    End If

    Dim db     As Object
    Dim rs     As Object
    Dim sNames As String
    Dim sKey   As String
    Dim sName  As String
    Dim nPrefix As Integer
    nPrefix = Len(AE_KEY_THEME_PREFIX)

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT ConfigKey FROM AAM_tbl_FrameworkConfig " & _
        "WHERE ModName='" & AE_MOD & "' AND ConfigKey LIKE '" & _
        AE_KEY_THEME_PREFIX & "*' ORDER BY ConfigKey", 2)

    Do While Not rs.EOF
        sKey = Nz(rs!configKey, "")
        If Len(sKey) > nPrefix Then
            sName = Mid(sKey, nPrefix + 1)
            If Len(sNames) > 0 Then sNames = sNames & ","
            sNames = sNames & sName
        End If
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    AAM_AE_ListThemes = sNames
    Exit Function

ErrExit:
    AAM_ErrLog_Write AE_MOD, "AAM_AE_ListThemes", _
                     Err.Number, Err.Description, "ERROR"
    AAM_AE_ListThemes = ""
End Function


' M11-F007: AAM_AE_GetActiveTheme
' Returns the name of the currently active theme.
Public Function AAM_AE_GetActiveTheme() As String
    If Not m_IsEnabled Then
        AAM_AE_GetActiveTheme = ""
        Exit Function
    End If
    AAM_AE_GetActiveTheme = AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_ACTIVE, AE_THEME_DEFAULT)
End Function


' M11-F008: AAM_AE_GetThemePayload
' Returns the raw pipe-delimited payload string for a named theme.
Public Function AAM_AE_GetThemePayload(ByVal sName As String) As String
    If Not m_IsEnabled Then
        AAM_AE_GetThemePayload = ""
        Exit Function
    End If
    AAM_AE_GetThemePayload = AE_LoadPayload(sName)
End Function


' =============================================================================
'  SECTION 5 — PRIVATE PAINTING ENGINE
' =============================================================================

' M11-S002: AE_PaintObject
' Applies a payload to a form or report and all its controls.
Private Sub AE_PaintObject(ByVal obj As Object, ByVal sPayload As String)
    On Error Resume Next

    ' Parse payload into named values
    Dim lBackColor    As Long
    Dim lForeColor    As Long
    Dim lBorderColor  As Long
    Dim sFontName     As String
    Dim iFontSize     As Integer
    Dim bFontBold     As Boolean
    Dim lHeaderBack   As Long
    Dim lHeaderFore   As Long
    Dim lBtnBack      As Long
    Dim lBtnFore      As Long

    lBackColor = AE_ParseLong(sPayload, "BACK_COLOR", -2147483643)    ' Access default
    lForeColor = AE_ParseLong(sPayload, "FORE_COLOR", 0)
    lBorderColor = AE_ParseLong(sPayload, "BORDER_COLOR", -2147483633)
    sFontName = AE_ParseStr(sPayload, "FONT_NAME", "")
    iFontSize = CInt(AE_ParseLong(sPayload, "FONT_SIZE", 0))
    bFontBold = (AE_ParseLong(sPayload, "FONT_BOLD", 0) = 1)
    lHeaderBack = AE_ParseLong(sPayload, "HEADER_BACK", lBackColor)
    lHeaderFore = AE_ParseLong(sPayload, "HEADER_FORE", lForeColor)
    lBtnBack = AE_ParseLong(sPayload, "BTN_BACK", lBackColor)
    lBtnFore = AE_ParseLong(sPayload, "BTN_FORE", lForeColor)

    ' Apply to form/report surface
    obj.Detail.BackColor = lBackColor

    ' Iterate controls
    Dim ctl As Object
    For Each ctl In obj.Controls
        Dim sType As String
        sType = TypeName(ctl)

        Select Case sType

            Case "Label"
                ctl.BackColor = lBackColor
                ctl.ForeColor = lForeColor
                If Len(sFontName) > 0 Then ctl.FontName = sFontName
                If iFontSize > 0 Then ctl.FontSize = iFontSize
                ctl.FontBold = bFontBold

            Case "TextBox", "ComboBox", "ListBox"
                ctl.BackColor = lBackColor
                ctl.ForeColor = lForeColor
                ctl.BorderColor = lBorderColor
                If Len(sFontName) > 0 Then ctl.FontName = sFontName
                If iFontSize > 0 Then ctl.FontSize = iFontSize
                ctl.FontBold = bFontBold

            Case "CommandButton"
                ctl.BackColor = lBtnBack
                ctl.ForeColor = lBtnFore
                If Len(sFontName) > 0 Then ctl.FontName = sFontName
                If iFontSize > 0 Then ctl.FontSize = iFontSize
                ctl.FontBold = bFontBold

            Case "Rectangle", "Line"
                ctl.BackColor = lBorderColor

        End Select

        ' Header sections: FormHeader / FormFooter / PageHeader / PageFooter
        ' are Section objects on the form, not controls — handled via Section below.
    Next ctl

    ' Apply header/footer section background colour if sections exist
    Dim j As Integer
    For j = 1 To 5         ' Section indices: 0=Detail,1=FormHeader,2=FormFooter,3=PageHeader,4=PageFooter
        If j <> 0 Then
            obj.Section(j).BackColor = lHeaderBack
        End If
    Next j

    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 6 — ROLLBACK STACK HELPERS
' =============================================================================

' M11-S003: AE_PushStack
' Pushes a theme name onto the top of the rollback stack (max AE_STACK_DEPTH).
Private Sub AE_PushStack(ByVal sTheme As String)
    If Len(Trim(sTheme)) = 0 Then Exit Sub

    Dim sStack  As String
    Dim aItems() As String
    Dim nItems  As Integer
    Dim i       As Integer
    Dim sNew    As String

    sStack = AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_STACK, "")

    If Len(sStack) = 0 Then
        sNew = sTheme
    Else
        aItems = Split(sStack, "|")
        nItems = UBound(aItems) + 1

        ' Prepend new item
        sNew = sTheme
        For i = 0 To nItems - 1
            If i < AE_STACK_DEPTH - 1 Then
                sNew = sNew & "|" & aItems(i)
            End If
        Next i
    End If

    AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_STACK, sNew, False
End Sub


' M11-F009: AE_PopStack
' Pops and returns the top theme name from the rollback stack.
Private Function AE_PopStack() As String
    Dim sStack  As String
    Dim aItems() As String

    sStack = AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_STACK, "")
    If Len(sStack) = 0 Then
        AE_PopStack = ""
        Exit Function
    End If

    aItems = Split(sStack, "|")

    ' Return top
    AE_PopStack = aItems(0)

    ' Remove top — rebuild remaining
    If UBound(aItems) >= 1 Then
        Dim sNew As String
        Dim i    As Integer
        sNew = aItems(1)
        For i = 2 To UBound(aItems)
            sNew = sNew & "|" & aItems(i)
        Next i
        AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_STACK, sNew, False
    Else
        AAM_Bootstrap_WriteConfig AE_MOD, AE_KEY_STACK, "", False
    End If
End Function


' =============================================================================
'  SECTION 7 — PAYLOAD PARSER HELPERS
' =============================================================================

' M11-F010: AE_LoadPayload
' Retrieves the raw payload string for a named theme from the config cache.
Private Function AE_LoadPayload(ByVal sTheme As String) As String
    AE_LoadPayload = AAM_Bootstrap_GetConfig( _
        AE_MOD, AE_KEY_THEME_PREFIX & UCase(sTheme), "")
End Function


' M11-F011: AE_ParseLong
' Extracts a Long value from a pipe-delimited KEY=VALUE payload string.
Private Function AE_ParseLong(ByVal sPayload As String, _
                               ByVal sKey As String, _
                               ByVal lDefault As Long) As Long
    On Error Resume Next
    Dim aTokens() As String
    Dim i         As Integer
    aTokens = Split(sPayload, "|")
    For i = 0 To UBound(aTokens)
        Dim aPair() As String
        aPair = Split(aTokens(i), "=")
        If UBound(aPair) = 1 Then
            If Trim(aPair(0)) = sKey Then
                AE_ParseLong = CLng(Val(Trim(aPair(1))))
                Exit Function
            End If
        End If
    Next i
    AE_ParseLong = lDefault
End Function


' M11-F012: AE_ParseStr
' Extracts a String value from a pipe-delimited KEY=VALUE payload string.
Private Function AE_ParseStr(ByVal sPayload As String, _
                              ByVal sKey As String, _
                              ByVal sDefault As String) As String
    On Error Resume Next
    Dim aTokens() As String
    Dim i         As Integer
    aTokens = Split(sPayload, "|")
    For i = 0 To UBound(aTokens)
        Dim aPair() As String
        aPair = Split(aTokens(i), "=")
        If UBound(aPair) = 1 Then
            If Trim(aPair(0)) = sKey Then
                AE_ParseStr = Trim(aPair(1))
                Exit Function
            End If
        End If
    Next i
    AE_ParseStr = sDefault
End Function


' =============================================================================
'  SECTION 8 — BUILT-IN THEME SEEDS
' =============================================================================

' M11-S004: AE_SeedBuiltInThemes
' Seeds the three built-in themes if they are absent from the config table.
Private Sub AE_SeedBuiltInThemes()
    ' DEFAULT — neutral Access-like palette, 9pt Segoe UI
    Dim sDefault As String
    sDefault = "BACK_COLOR=16316664" & _
               "|FORE_COLOR=0" & _
               "|BORDER_COLOR=12632256" & _
               "|FONT_NAME=Segoe UI" & _
               "|FONT_SIZE=9" & _
               "|FONT_BOLD=0" & _
               "|HEADER_BACK=8421504" & _
               "|HEADER_FORE=16777215" & _
               "|BTN_BACK=4278190080" & _
               "|BTN_FORE=16777215"
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_THEME_PREFIX & AE_THEME_DEFAULT, _
                                sDefault, False, False

    ' DARK — dark charcoal background, white text
    Dim sDark As String
    sDark = "BACK_COLOR=2171169" & _
            "|FORE_COLOR=16777215" & _
            "|BORDER_COLOR=4473924" & _
            "|FONT_NAME=Segoe UI" & _
            "|FONT_SIZE=9" & _
            "|FONT_BOLD=0" & _
            "|HEADER_BACK=1315861" & _
            "|HEADER_FORE=16777215" & _
            "|BTN_BACK=2829099" & _
            "|BTN_FORE=16777215"
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_THEME_PREFIX & AE_THEME_DARK, _
                                sDark, False, False

    ' LIGHT — clean white, dark grey text
    Dim sLight As String
    sLight = "BACK_COLOR=16777215" & _
             "|FORE_COLOR=2763306" & _
             "|BORDER_COLOR=13882323" & _
             "|FONT_NAME=Segoe UI" & _
             "|FONT_SIZE=9" & _
             "|FONT_BOLD=0" & _
             "|HEADER_BACK=4750183" & _
             "|HEADER_FORE=16777215" & _
             "|BTN_BACK=4750183" & _
             "|BTN_FORE=16777215"
    AAM_Bootstrap_UpsertConfig AE_MOD, AE_KEY_THEME_PREFIX & AE_THEME_LIGHT, _
                                sLight, False, False
End Sub


' =============================================================================
'  SECTION 9 — PERMISSION HELPER
' =============================================================================

' M11-F013: AE_CanSwitch
' Returns True if the current session may switch themes.
' Rules:
'   1. Gatekeeper not initialised (no auth session) -> allow (dev/admin context)
'   2. Authenticated as ADMIN -> allow
'   3. Any other role -> requires ALLOW_USER_SWITCH = True
Private Function AE_CanSwitch() As Boolean
    ' If Gatekeeper is not running, no auth context exists — allow unconditionally
    If Not AAM_Gatekeeper_IsInitialised() Then
        AE_CanSwitch = True
        Exit Function
    End If

    Dim sRole As String
    sRole = ""
    On Error Resume Next
    sRole = AAM_GK_CurrentRole()
    On Error GoTo 0

    If UCase(sRole) = "ADMIN" Then
        AE_CanSwitch = True
        Exit Function
    End If

    Dim sAllow As String
    sAllow = AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_USER_SWITCH, "False")
    AE_CanSwitch = (UCase(Trim(sAllow)) = "TRUE")
End Function


' =============================================================================
'  SECTION 10 — STATE ACCESSORS
' =============================================================================

' M11-F014: AAM_AestheticEngine_IsEnabled
Public Function AAM_AestheticEngine_IsEnabled() As Boolean
    AAM_AestheticEngine_IsEnabled = m_IsEnabled
End Function

' M11-F015: AAM_AestheticEngine_IsInitialised
Public Function AAM_AestheticEngine_IsInitialised() As Boolean
    AAM_AestheticEngine_IsInitialised = m_Initialised
End Function

' M11-F016: AAM_AestheticEngine_GetVersion
Public Function AAM_AestheticEngine_GetVersion() As String
    AAM_AestheticEngine_GetVersion = AE_VERSION
End Function


' =============================================================================
'  SECTION 11 — FORM HOOK
' =============================================================================

' M11-S005: AAM_AE_HookForm
' Call from Form_Open to apply the currently active theme to the opening form.
'
'   Private Sub Form_Open(Cancel As Integer)
'       AAM_AE_HookForm Me
'   End Sub
Public Sub AAM_AE_HookForm(ByVal frm As Object)
    If Not m_IsEnabled Then Exit Sub
    Dim sActive As String
    sActive = AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_ACTIVE, AE_THEME_DEFAULT)
    AAM_AE_ApplyToObject frm, sActive
End Sub


' =============================================================================
'  SECTION 12 — DEBUG
' =============================================================================

' M11-S006: AAM_AE_DebugDump
' Prints module state and theme list to the Immediate Window.
Public Sub AAM_AE_DebugDump()
    Debug.Print "=== AESTHETIC_ENG Debug Dump ==="
    Debug.Print "Version     : " & AE_VERSION
    Debug.Print "Initialised : " & m_Initialised
    Debug.Print "Enabled     : " & m_IsEnabled
    Debug.Print "Active Theme: " & AAM_AE_GetActiveTheme()
    Debug.Print "Themes      : " & AAM_AE_ListThemes()
    Debug.Print "Stack       : " & AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_STACK, "")
    Debug.Print "User Switch : " & AAM_Bootstrap_GetConfig(AE_MOD, AE_KEY_USER_SWITCH, "False")
    Debug.Print "================================"
End Sub