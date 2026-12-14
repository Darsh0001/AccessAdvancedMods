Attribute VB_Name = "AAM_MaintLock"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_MaintLock.bas  |  AccessAdvancedMods  |  Mod #15
'  ModID      : MAINT_LOCK
'  Version    : 1.0
'  Tier       : 3 — Business
'  INIT_ORDER : 15
'  Depends On : HEARTBEAT (init-order only, per Bootstrap registry — no
'               runtime call into Heartbeat is required by this mod)
'  Purpose
'  -------
'  Application-wide maintenance lock. When active, non-bypass-role users are
'  blocked from opening gated forms and shown a configurable message.
'
'  NO NEW TABLE: state is scalar (IsActive/Message/StartedBy/StartedOn), so
'  it lives entirely in AAM_tbl_FrameworkConfig under ModName=MAINT_LOCK,
'  consistent with the single-table rule.
'
'  Key config entries (AAM_tbl_FrameworkConfig, ModName=MAINT_LOCK)
'  -----------------------------------------------------------------
'  IS_ENABLED    — Boolean gate (owned by Bootstrap REGISTRY, not this mod)
'  IS_ACTIVE     — "True"/"False" — is maintenance mode currently on
'  MESSAGE       — text shown to blocked users
'  BYPASS_ROLE   — Gatekeeper role allowed through (default "ADMIN")
'  STARTED_BY    — username that last activated the lock
'  STARTED_ON    — locale-invariant date serial (Str/Val pattern), Val("")=0
'
'  Public API
'  ----------
'  AAM_MaintLock_Enable([sMessage])           As Boolean
'  AAM_MaintLock_Disable()                    As Boolean
'  AAM_MaintLock_IsActive()                   As Boolean
'  AAM_MaintLock_GetMessage()                 As String
'  AAM_MaintLock_GetStatus()                  As String
'  AAM_MaintLock_SetBypassRole(sRole)         As Boolean
'  AAM_MaintLock_HookForm(frm, ByRef Cancel)
'  AAM_MaintLock_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_MaintLock_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - STARTED_ON is Nullable-equivalent (empty string when never set) — never
'    use IIf; explicit If/Else only when formatting it for display.
'  - IS_ACTIVE stored as "True"/"False" text, never ACE Boolean -1/0, since
'    it lives in the generic Text ConfigValue column.
'  - Role-gate is soft-optional on Gatekeeper: if Gatekeeper is not
'    initialised there is no auth context, so HookForm fails OPEN (does not
'    block) rather than locking every user out with no way to disable it.
'  - Enable/Disable themselves are soft-gated the same way: if Gatekeeper is
'    initialised, only the configured bypass role may call them; if
'    Gatekeeper is not initialised (no-auth context, e.g. setup/dev), the
'    call is allowed through.
' =============================================================================


' =============================================================================
'  SECTION 1 — CONSTANTS & MODULE STATE
' =============================================================================

' M15: Module constants
Private Const ML_MOD     As String = "MAINT_LOCK"
Private Const ML_VERSION As String = "1.0"

' Config keys
Private Const ML_KEY_IS_ACTIVE   As String = "IS_ACTIVE"
Private Const ML_KEY_MESSAGE     As String = "MESSAGE"
Private Const ML_KEY_BYPASS_ROLE As String = "BYPASS_ROLE"
Private Const ML_KEY_STARTED_BY  As String = "STARTED_BY"
Private Const ML_KEY_STARTED_ON  As String = "STARTED_ON"

Private Const ML_DEFAULT_MSG As String = "The system is currently under maintenance. Please try again shortly."

' Module state
Private m_IsEnabled   As Boolean
Private m_Initialised As Boolean


' =============================================================================
'  SECTION 2 — INITIALISATION
' =============================================================================

' M15-S001: AAM_Initialize_MAINT_LOCK
' Called by Bootstrap at INIT_ORDER 15.
Public Sub AAM_Initialize_MAINT_LOCK()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    m_IsEnabled = True

    ' Seed default config keys (idempotent — UpsertConfig inserts only if absent)
    AAM_Bootstrap_UpsertConfig ML_MOD, ML_KEY_IS_ACTIVE, "False", False, False
    AAM_Bootstrap_UpsertConfig ML_MOD, ML_KEY_MESSAGE, ML_DEFAULT_MSG, False, False
    AAM_Bootstrap_UpsertConfig ML_MOD, ML_KEY_BYPASS_ROLE, "ADMIN", False, False
    AAM_Bootstrap_UpsertConfig ML_MOD, ML_KEY_STARTED_BY, "", False, False
    AAM_Bootstrap_UpsertConfig ML_MOD, ML_KEY_STARTED_ON, "", False, False

    m_Initialised = True
    AAM_Bootstrap_LogStep ML_MOD, "AAM_Initialize_MAINT_LOCK", "OK v" & ML_VERSION
    Exit Sub

ErrExit:
    m_Initialised = False
    AAM_ErrLog_Write ML_MOD, "AAM_Initialize_MAINT_LOCK", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 3 — ROLE / AUTH RESOLUTION (soft-optional Gatekeeper)
' =============================================================================

' M15-F001: ML_CallerMayAdminister
' True if there is no auth context (Gatekeeper not initialised — allowed
' through) or if the current Gatekeeper role matches BYPASS_ROLE.
Private Function ML_CallerMayAdminister() As Boolean
    If Not AAM_Gatekeeper_IsInitialised() Then
        ML_CallerMayAdminister = True
        Exit Function
    End If

    On Error Resume Next
    Dim sRole As String
    sRole = AAM_GK_CurrentRole()
    On Error GoTo 0

    Dim sBypass As String
    sBypass = AAM_Bootstrap_GetConfig(ML_MOD, ML_KEY_BYPASS_ROLE, "ADMIN")

    ML_CallerMayAdminister = (StrComp(Trim(sRole), Trim(sBypass), vbTextCompare) = 0)
End Function


' M15-F002: ML_ResolveUser
' Soft-optional Gatekeeper dependency; falls back to OS username.
Private Function ML_ResolveUser() As String
    If AAM_Gatekeeper_IsInitialised() Then
        On Error Resume Next
        Dim sUser As String
        sUser = AAM_GK_CurrentUser()
        On Error GoTo 0
        If Len(Trim(sUser)) > 0 Then
            ML_ResolveUser = sUser
            Exit Function
        End If
    End If
    ML_ResolveUser = Environ$("USERNAME")
End Function


' =============================================================================
'  SECTION 4 — ENABLE / DISABLE
' =============================================================================

' M15-S002: AAM_MaintLock_Enable
' Activates maintenance mode. Requires bypass-role caller when Gatekeeper is
' initialised. Returns False (no-op) if the caller is not authorised.
Public Function AAM_MaintLock_Enable(Optional ByVal sMessage As String = "") As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_MaintLock_Enable = False
        Exit Function
    End If

    If Not ML_CallerMayAdminister() Then
        AAM_MaintLock_Enable = False
        Exit Function
    End If

    Dim sMsg As String
    If Len(Trim(sMessage)) = 0 Then
        sMsg = ML_DEFAULT_MSG
    Else
        sMsg = sMessage
    End If

    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_IS_ACTIVE, "True", False
    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_MESSAGE, sMsg, False
    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_STARTED_BY, ML_ResolveUser(), False
    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_STARTED_ON, Trim(Str(CDbl(Now()))), False

    AAM_Bootstrap_LogStep ML_MOD, "AAM_MaintLock_Enable", "Activated by " & ML_ResolveUser()
    AAM_MaintLock_Enable = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write ML_MOD, "AAM_MaintLock_Enable", Err.Number, Err.Description, "ERROR"
    AAM_MaintLock_Enable = False
End Function


' M15-S003: AAM_MaintLock_Disable
' Deactivates maintenance mode. Same authorisation rule as Enable.
Public Function AAM_MaintLock_Disable() As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_MaintLock_Disable = False
        Exit Function
    End If

    If Not ML_CallerMayAdminister() Then
        AAM_MaintLock_Disable = False
        Exit Function
    End If

    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_IS_ACTIVE, "False", False
    AAM_Bootstrap_LogStep ML_MOD, "AAM_MaintLock_Disable", "Deactivated by " & ML_ResolveUser()
    AAM_MaintLock_Disable = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write ML_MOD, "AAM_MaintLock_Disable", Err.Number, Err.Description, "ERROR"
    AAM_MaintLock_Disable = False
End Function


' =============================================================================
'  SECTION 5 — STATE / QUERY
' =============================================================================

' M15-F003: AAM_MaintLock_IsActive
Public Function AAM_MaintLock_IsActive() As Boolean
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_MaintLock_IsActive = False
        Exit Function
    End If
    AAM_MaintLock_IsActive = (StrComp(Trim(AAM_Bootstrap_GetConfig( _
        ML_MOD, ML_KEY_IS_ACTIVE, "False")), "True", vbTextCompare) = 0)
End Function


' M15-F004: AAM_MaintLock_GetMessage
Public Function AAM_MaintLock_GetMessage() As String
    AAM_MaintLock_GetMessage = AAM_Bootstrap_GetConfig(ML_MOD, ML_KEY_MESSAGE, ML_DEFAULT_MSG)
End Function


' M15-F005: AAM_MaintLock_GetStatus
Public Function AAM_MaintLock_GetStatus() As String
    If Not AAM_MaintLock_IsActive() Then
        AAM_MaintLock_GetStatus = "Maintenance lock: INACTIVE"
        Exit Function
    End If

    Dim sBy As String, sOn As String, dSerial As Double
    sBy = AAM_Bootstrap_GetConfig(ML_MOD, ML_KEY_STARTED_BY, "")
    dSerial = Val(AAM_Bootstrap_GetConfig(ML_MOD, ML_KEY_STARTED_ON, "0"))

    If dSerial > 0 Then
        sOn = Format$(CDate(dSerial), "mm/dd/yyyy hh:nn:ss")
    Else
        sOn = "(unknown)"
    End If

    AAM_MaintLock_GetStatus = "Maintenance lock: ACTIVE - started by " & sBy & " on " & sOn
End Function


' M15-S004: AAM_MaintLock_SetBypassRole
Public Function AAM_MaintLock_SetBypassRole(ByVal sRole As String) As Boolean
    On Error GoTo ErrExit
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_MaintLock_SetBypassRole = False
        Exit Function
    End If
    If Not ML_CallerMayAdminister() Then
        AAM_MaintLock_SetBypassRole = False
        Exit Function
    End If
    If Len(Trim(sRole)) = 0 Then
        AAM_MaintLock_SetBypassRole = False
        Exit Function
    End If

    AAM_Bootstrap_WriteConfig ML_MOD, ML_KEY_BYPASS_ROLE, Trim(sRole), False
    AAM_MaintLock_SetBypassRole = True
    Exit Function

ErrExit:
    AAM_ErrLog_Write ML_MOD, "AAM_MaintLock_SetBypassRole", Err.Number, Err.Description, "ERROR"
    AAM_MaintLock_SetBypassRole = False
End Function


' =============================================================================
'  SECTION 6 — FORM BINDING
' =============================================================================

' M15-S005: AAM_MaintLock_HookForm
' Call from Form_Open. Blocks non-bypass-role users when the lock is active.
' Fails OPEN (does not block) if Gatekeeper has no auth context, so the lock
' can never strand every user out of the app with no way to disable it.
'
'   Private Sub Form_Open(Cancel As Integer)
'       AAM_MaintLock_HookForm Me, Cancel
'   End Sub
Public Sub AAM_MaintLock_HookForm(ByVal frm As Object, ByRef Cancel As Integer)
    If Not m_IsEnabled Or Not m_Initialised Then Exit Sub
    If Not AAM_MaintLock_IsActive() Then Exit Sub
    If Not AAM_Gatekeeper_IsInitialised() Then Exit Sub  ' no-auth context: fail open
    If ML_CallerMayAdminister() Then Exit Sub            ' bypass role: allowed through

    MsgBox AAM_MaintLock_GetMessage(), vbExclamation, "Maintenance Mode"
    Cancel = True
End Sub


' =============================================================================
'  SECTION 7 — STATE ACCESSORS
' =============================================================================

' M15-F006: AAM_MaintLock_IsEnabled
Public Function AAM_MaintLock_IsEnabled() As Boolean
    AAM_MaintLock_IsEnabled = m_IsEnabled
End Function

' M15-F007: AAM_MaintLock_IsInitialised
Public Function AAM_MaintLock_IsInitialised() As Boolean
    AAM_MaintLock_IsInitialised = m_Initialised
End Function

' M15-F008: AAM_MaintLock_GetVersion
Public Function AAM_MaintLock_GetVersion() As String
    AAM_MaintLock_GetVersion = ML_VERSION
End Function


' =============================================================================
'  SECTION 8 — DEBUG
' =============================================================================

' M15-S006: AAM_MaintLock_DebugDump
Public Sub AAM_MaintLock_DebugDump()
    Debug.Print "=== MAINT_LOCK Debug Dump ==="
    Debug.Print "Version      : " & ML_VERSION
    Debug.Print "Initialised  : " & m_Initialised
    Debug.Print "Enabled      : " & m_IsEnabled
    Debug.Print "Status       : " & AAM_MaintLock_GetStatus()
    Debug.Print "Message      : " & AAM_MaintLock_GetMessage()
    Debug.Print "Bypass Role  : " & AAM_Bootstrap_GetConfig(ML_MOD, ML_KEY_BYPASS_ROLE, "ADMIN")
    Debug.Print "=============================="
End Sub
