Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_Preferences.bas  |  AccessAdvancedMods  |  Mod #12
'  ModID      : MOD_PREFS
'  Version    : 1.0
'  Tier       : 2 — Professional
'  INIT_ORDER : 12
'  Depends On : GATEKEEPER
'
'  Purpose
'  -------
'  Per-user preference storage and retrieval. Preferences are namespaced
'  key/value pairs stored in AAM_tbl_FrameworkConfig — no new tables.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  -----------------------------------------
'  ModName  = "PREF_<USERNAME>"      — per-user preferences (uppercased)
'  ModName  = "PREF_DEFAULTS"        — admin-managed defaults applied when a
'                                       user key is absent
'  ModName  = "PREF_ANONYMOUS"       — fallback for unauthenticated sessions
'  ConfigKey = <prefKey>             — arbitrary preference name, e.g. "THEME"
'  ConfigValue = <value>             — string value; encrypted if sensitive
'
'  Resolution order  (AAM_PREFS_Get)
'  ----------------------------------
'  1. PREF_<current user>  — explicit user setting
'  2. PREF_DEFAULTS        — admin default
'  3. PREF_ANONYMOUS       — hardcoded fallback string passed by caller
'
'  Public API
'  ----------
'  AAM_PREFS_Set(sKey, sValue, bEncrypted, sUser)   — write a preference
'  AAM_PREFS_Get(sKey, sDefault, sUser)              — read with fallback
'  AAM_PREFS_Delete(sKey, sUser)                     — remove a preference
'  AAM_PREFS_SetDefault(sKey, sValue, bEncrypted)    — write PREF_DEFAULTS
'  AAM_PREFS_GetDefault(sKey, sDefault)              — read PREF_DEFAULTS
'  AAM_PREFS_ExportUser(sUser)                       — pipe-delimited dump
'  AAM_PREFS_ImportUser(sUser, sPayload, bOverwrite) — restore from dump
'  AAM_PREFS_ClearUser(sUser)                        — wipe all user prefs
'  AAM_PREFS_ListKeys(sUser)                         — comma list of keys
'  AAM_Preferences_IsEnabled()                       — Boolean gate
'  AAM_Preferences_IsInitialised()
'  AAM_Preferences_GetVersion()
'
'  Form hook
'  ---------
'  Call AAM_PREFS_HookForm(Me) in Form_Load.
'  If the current user has a "THEME" preference, AestheticEngine is called
'  automatically.
'
'  VBA / ACE notes
'  ---------------
'  - All table writes use dbSeeChanges (512) on AAM_tbl_FrameworkConfig.
'  - Usernames are uppercased so "Admin" == "ADMIN".
'  - Export format:  KEY=VALUE\nKEY=VALUE  (pipe "|" separates K=V pairs
'    on a single ConfigValue string; newline separates records in export).
'  - Gatekeeper is soft-optional: if GK is not initialised the module falls
'    back to PREF_ANONYMOUS as the current user namespace.
' =============================================================================

' ---------------------------------------------------------------------------
'  Module constants
' ---------------------------------------------------------------------------
Private Const MP_MOD_ID      As String = "MOD_PREFS"
Private Const MP_VERSION     As String = "1.0"
Private Const MP_NS_DEFAULTS As String = "PREF_DEFAULTS"
Private Const MP_NS_ANON     As String = "PREF_ANONYMOUS"
Private Const MP_NS_PREFIX   As String = "PREF_"

' ---------------------------------------------------------------------------
'  Module-level state
' ---------------------------------------------------------------------------
Private m_bInitialised As Boolean


' =============================================================================
'  SECTION 1 — INITIALIZATION
' =============================================================================

' M01-S001: AAM_Initialize_MOD_PREFS
Public Sub AAM_Initialize_MOD_PREFS()
    On Error GoTo ErrHandler

    ' Gate: already initialised
    If m_bInitialised Then Exit Sub

    ' Seed own config keys (idempotent)
    AAM_Bootstrap_UpsertConfig MP_MOD_ID, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig MP_MOD_ID, "ALLOW_EXPORT", "True", False
    AAM_Bootstrap_UpsertConfig MP_MOD_ID, "ALLOW_IMPORT", "True", False
    AAM_Bootstrap_UpsertConfig MP_MOD_ID, "MAX_KEYS_PER_USER", "100", False
    AAM_Bootstrap_UpsertConfig MP_MOD_ID, "APPLY_THEME_ON_LOAD", "True", False

    ' Seed anonymous fallbacks
    AAM_Bootstrap_UpsertConfig MP_NS_ANON, "THEME", "DEFAULT", False
    AAM_Bootstrap_UpsertConfig MP_NS_ANON, "LANG", "EN", False

    m_bInitialised = True
    AAM_Bootstrap_LogStep MP_MOD_ID, "Initialize", "MOD_PREFS v" & MP_VERSION & " ready."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_Initialize_MOD_PREFS", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 2 — PRIVATE HELPERS
' =============================================================================

' M01-F001: MP_Namespace
' Returns the FrameworkConfig ModName for a given username.
Private Function MP_Namespace(ByVal sUser As String) As String
    Dim sU As String
    sU = Trim(UCase(sUser))
    If Len(sU) = 0 Then
        MP_Namespace = MP_NS_ANON
    Else
        MP_Namespace = MP_NS_PREFIX & sU
    End If
End Function

' M01-F002: MP_CurrentUser
' Returns the active Gatekeeper username, or "" if GK not initialised.
Private Function MP_CurrentUser() As String
    On Error Resume Next
    Dim sU As String
    sU = AAM_GK_CurrentUser()
    If Err.Number <> 0 Then sU = ""
    On Error GoTo 0
    MP_CurrentUser = sU
End Function

' M01-F003: MP_IsEnabled
Private Function MP_IsEnabled() As Boolean
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(MP_MOD_ID, "IS_ENABLED")
    MP_IsEnabled = (UCase(Trim(sVal)) = "TRUE")
End Function

' M01-F004: MP_CountUserKeys
Private Function MP_CountUserKeys(ByVal sNS As String) As Long
    On Error GoTo Fail
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String
    sql = "SELECT COUNT(*) AS N FROM AAM_tbl_FrameworkConfig " & _
          "WHERE ModName='" & Replace(sNS, "'", "''") & "'"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 2)
    If Not rs.EOF Then MP_CountUserKeys = Nz(rs!n, 0)
    rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function
Fail:
    MP_CountUserKeys = 0
End Function


' =============================================================================
'  SECTION 3 — CORE READ / WRITE
' =============================================================================

' M01-S002: AAM_PREFS_Set
' Write a preference for a specific user (or current user if sUser="").
Public Sub AAM_PREFS_Set(ByVal sKey As String, ByVal sValue As String, _
                          Optional ByVal bEncrypted As Boolean = False, _
                          Optional ByVal sUser As String = "")
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then Exit Sub
    If Trim(sKey) = "" Then Exit Sub

    Dim sNS  As String
    Dim sU   As String

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    ' Enforce key cap
    Dim nMax As Long
    nMax = CLng(Nz(AAM_Bootstrap_GetConfig(MP_MOD_ID, "MAX_KEYS_PER_USER"), 100))
    If MP_CountUserKeys(sNS) >= nMax Then
        Dim bExists As Boolean
        bExists = (Len(AAM_Bootstrap_GetConfig(sNS, sKey)) > 0)
        If Not bExists Then
            AAM_Bootstrap_LogStep MP_MOD_ID, "Set", "Key cap reached for " & sNS
            Exit Sub
        End If
    End If

    AAM_Bootstrap_WriteConfig sNS, sKey, sValue, bEncrypted
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_Set", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M01-F005: AAM_PREFS_Get
' Read a preference with three-level fallback.
Public Function AAM_PREFS_Get(ByVal sKey As String, _
                               Optional ByVal sDefault As String = "", _
                               Optional ByVal sUser As String = "") As String
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then
        AAM_PREFS_Get = sDefault
        Exit Function
    End If

    Dim sU   As String
    Dim sVal As String

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()

    ' Level 1: resolved namespace (PREF_<USER> or PREF_ANONYMOUS)
    sVal = AAM_Bootstrap_GetConfig(MP_Namespace(sU), sKey)
    If Len(sVal) > 0 Then
        AAM_PREFS_Get = sVal
        Exit Function
    End If

    ' Level 2: PREF_DEFAULTS
    sVal = AAM_Bootstrap_GetConfig(MP_NS_DEFAULTS, sKey)
    If Len(sVal) > 0 Then
        AAM_PREFS_Get = sVal
        Exit Function
    End If

    ' Level 3: caller-supplied default
    AAM_PREFS_Get = sDefault
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_Get", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_PREFS_Get = sDefault
End Function

' M01-S003: AAM_PREFS_Delete
Public Sub AAM_PREFS_Delete(ByVal sKey As String, _
                              Optional ByVal sUser As String = "")
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then Exit Sub
    If Trim(sKey) = "" Then Exit Sub

    Dim sU  As String
    Dim sNS As String
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    sql = "SELECT * FROM AAM_tbl_FrameworkConfig " & _
          "WHERE ModName='" & Replace(sNS, "'", "''") & "'" & _
          " AND ConfigKey='" & Replace(sKey, "'", "''") & "'"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 2, 512)
    If Not rs.EOF Then rs.Delete
    rs.Close
    Set rs = Nothing: Set db = Nothing

    ' Invalidate cache
    AAM_Bootstrap_WriteConfig sNS, sKey, "", False
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_Delete", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M01-S004: AAM_PREFS_SetDefault
Public Sub AAM_PREFS_SetDefault(ByVal sKey As String, ByVal sValue As String, _
                                  Optional ByVal bEncrypted As Boolean = False)
    On Error GoTo ErrHandler
    If Not MP_IsEnabled() Then Exit Sub
    AAM_Bootstrap_UpsertConfig MP_NS_DEFAULTS, sKey, sValue, bEncrypted
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_SetDefault", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M01-F006: AAM_PREFS_GetDefault
Public Function AAM_PREFS_GetDefault(ByVal sKey As String, _
                                      Optional ByVal sDefault As String = "") As String
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(MP_NS_DEFAULTS, sKey)
    If Len(sVal) > 0 Then
        AAM_PREFS_GetDefault = sVal
    Else
        AAM_PREFS_GetDefault = sDefault
    End If
End Function


' =============================================================================
'  SECTION 4 — LIST KEYS
' =============================================================================

' M01-F007: AAM_PREFS_ListKeys
' Returns a comma-separated list of all preference keys for a user.
Public Function AAM_PREFS_ListKeys(Optional ByVal sUser As String = "") As String
    On Error GoTo ErrHandler

    Dim sU   As String
    Dim sNS  As String
    Dim db   As Object
    Dim rs   As Object
    Dim sql  As String
    Dim sOut As String

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    sql = "SELECT ConfigKey FROM AAM_tbl_FrameworkConfig " & _
          "WHERE ModName='" & Replace(sNS, "'", "''") & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 2)
    Do While Not rs.EOF
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & Nz(rs!configKey, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_PREFS_ListKeys = sOut
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_ListKeys", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_PREFS_ListKeys = ""
End Function


' =============================================================================
'  SECTION 5 — EXPORT / IMPORT
' =============================================================================

' M01-F008: AAM_PREFS_ExportUser
' Returns a pipe-delimited string of all preferences for a user.
' Format:  KEY=VALUE|KEY=VALUE|...
' Encrypted values are exported in their encrypted (stored) form.
Public Function AAM_PREFS_ExportUser(Optional ByVal sUser As String = "") As String
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then AAM_PREFS_ExportUser = "": Exit Function

    Dim sAllow As String
    sAllow = AAM_Bootstrap_GetConfig(MP_MOD_ID, "ALLOW_EXPORT")
    If UCase(Trim(sAllow)) <> "TRUE" Then
        AAM_PREFS_ExportUser = ""
        Exit Function
    End If

    Dim sU   As String
    Dim sNS  As String
    Dim db   As Object
    Dim rs   As Object
    Dim sql  As String
    Dim sOut As String
    Dim sPair As String

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    sql = "SELECT ConfigKey, ConfigValue, IsEncrypted " & _
          "FROM AAM_tbl_FrameworkConfig " & _
          "WHERE ModName='" & Replace(sNS, "'", "''") & "' ORDER BY ConfigKey"
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sql, 2)
    Do While Not rs.EOF
        ' Mark encrypted keys with prefix "E:" so import can flag them
        Dim sPrefix As String
        If CBool(Nz(rs!isEncrypted, False)) Then
            sPrefix = "E:"
        Else
            sPrefix = ""
        End If
        sPair = sPrefix & Nz(rs!configKey, "") & "=" & Nz(rs!configValue, "")
        If Len(sOut) > 0 Then sOut = sOut & "|"
        sOut = sOut & sPair
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_PREFS_ExportUser = sOut
    Exit Function
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_ExportUser", _
               Err.Number, Err.Description, "ERROR", ""
    AAM_PREFS_ExportUser = ""
End Function

' M01-S005: AAM_PREFS_ImportUser
' Restores preferences from a pipe-delimited export payload.
' bOverwrite=True replaces existing keys; False skips them.
Public Sub AAM_PREFS_ImportUser(ByVal sPayload As String, _
                                  Optional ByVal bOverwrite As Boolean = False, _
                                  Optional ByVal sUser As String = "")
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then Exit Sub
    If Trim(sPayload) = "" Then Exit Sub

    Dim sAllow As String
    sAllow = AAM_Bootstrap_GetConfig(MP_MOD_ID, "ALLOW_IMPORT")
    If UCase(Trim(sAllow)) <> "TRUE" Then Exit Sub

    Dim sU    As String
    Dim sNS   As String
    Dim aPairs() As String
    Dim i     As Integer
    Dim sKV   As String
    Dim sKey  As String
    Dim sVal  As String
    Dim bEnc  As Boolean
    Dim nPos  As Integer

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    aPairs = Split(sPayload, "|")
    For i = 0 To UBound(aPairs)
        sKV = Trim(aPairs(i))
        If Len(sKV) = 0 Then GoTo NextPair

        ' Detect encrypted flag prefix "E:"
        bEnc = False
        If Left(sKV, 2) = "E:" Then
            bEnc = True
            sKV = Mid(sKV, 3)
        End If

        nPos = InStr(sKV, "=")
        If nPos < 2 Then GoTo NextPair

        sKey = Left(sKV, nPos - 1)
        sVal = Mid(sKV, nPos + 1)

        If bOverwrite Then
            AAM_Bootstrap_UpsertConfig sNS, sKey, sVal, bEnc
            ' Force overwrite
            AAM_Bootstrap_WriteConfig sNS, sKey, sVal, bEnc
        Else
            ' Only insert if absent
            Dim sExisting As String
            sExisting = AAM_Bootstrap_GetConfig(sNS, sKey)
            If Len(sExisting) = 0 Then
                AAM_Bootstrap_UpsertConfig sNS, sKey, sVal, bEnc
            End If
        End If

NextPair:
    Next i

    AAM_Bootstrap_LogStep MP_MOD_ID, "ImportUser", _
        "Imported " & CStr(UBound(aPairs) + 1) & " pairs for " & sNS
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_ImportUser", _
               Err.Number, Err.Description, "ERROR", ""
End Sub

' M01-S006: AAM_PREFS_ClearUser
' Deletes ALL preference rows for a given user namespace.
Public Sub AAM_PREFS_ClearUser(Optional ByVal sUser As String = "")
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then Exit Sub

    Dim sU  As String
    Dim sNS As String
    Dim db  As Object

    sU = sUser
    If Len(Trim(sU)) = 0 Then sU = MP_CurrentUser()
    sNS = MP_Namespace(sU)

    Set db = CurrentDb()
    db.Execute "DELETE FROM AAM_tbl_FrameworkConfig " & _
               "WHERE ModName='" & Replace(sNS, "'", "''") & "'", 128
    Set db = Nothing

    AAM_Bootstrap_LogStep MP_MOD_ID, "ClearUser", "Cleared prefs for " & sNS
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_ClearUser", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 6 — FORM HOOK
' =============================================================================

' M01-S007: AAM_PREFS_HookForm
' Call in Form_Load. Applies THEME preference via AestheticEngine if present.
Public Sub AAM_PREFS_HookForm(ByVal frm As Object)
    On Error GoTo ErrHandler

    If Not MP_IsEnabled() Then Exit Sub

    Dim sApply As String
    sApply = AAM_Bootstrap_GetConfig(MP_MOD_ID, "APPLY_THEME_ON_LOAD")
    If UCase(Trim(sApply)) <> "TRUE" Then Exit Sub

    Dim sTheme As String
    sTheme = AAM_PREFS_Get("THEME")
    If Len(sTheme) = 0 Then Exit Sub

    ' Soft call — AestheticEngine may not be active
    On Error Resume Next
    AAM_AE_ApplyToObject frm, sTheme
    On Error GoTo ErrHandler

    Exit Sub
ErrHandler:
    AAM_ErrLog_Write "AAM_Preferences", "AAM_PREFS_HookForm", _
               Err.Number, Err.Description, "ERROR", ""
End Sub


' =============================================================================
'  SECTION 7 — STATUS API
' =============================================================================

' M01-F009: AAM_Preferences_IsEnabled
Public Function AAM_Preferences_IsEnabled() As Boolean
    AAM_Preferences_IsEnabled = MP_IsEnabled()
End Function

' M01-F010: AAM_Preferences_IsInitialised
Public Function AAM_Preferences_IsInitialised() As Boolean
    AAM_Preferences_IsInitialised = m_bInitialised
End Function

' M01-F011: AAM_Preferences_GetVersion
Public Function AAM_Preferences_GetVersion() As String
    AAM_Preferences_GetVersion = MP_VERSION
End Function


' =============================================================================
'  SECTION 8 — DEBUG
' =============================================================================

' M01-S008: AAM_PREFS_DebugDump
Public Sub AAM_PREFS_DebugDump()
    On Error Resume Next
    Dim sU As String
    sU = MP_CurrentUser()
    Debug.Print "=== MOD_PREFS Debug Dump ==="
    Debug.Print "Version     : " & MP_VERSION
    Debug.Print "Initialised : " & m_bInitialised
    Debug.Print "Enabled     : " & MP_IsEnabled()
    Debug.Print "Current User: " & sU
    Debug.Print "User NS     : " & MP_Namespace(sU)
    Debug.Print "User Keys   : " & AAM_PREFS_ListKeys(sU)
    Debug.Print "THEME pref  : " & AAM_PREFS_Get("THEME")
    Debug.Print "LANG pref   : " & AAM_PREFS_Get("LANG")
    Debug.Print "Export dump : " & AAM_PREFS_ExportUser(sU)
    Debug.Print "==========================="
End Sub