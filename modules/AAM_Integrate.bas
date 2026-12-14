Attribute VB_Name = "AAM_Integrate"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_Integrate.bas  |  AccessAdvancedMods  |  Integration Helper
'  ModID      : (none - this is a helper, not a gated mod)
'  Version    : 1.1
'  Tier       : all (ships in every tier)
'  INIT_ORDER : (none - never registered, never gated)
'  Depends On : nothing at compile time; everything at run time, softly
'
'  Purpose
'  -------
'  One call per host form event instead of one call per mod per event.
'  The host developer wires six lines into their form and never has to know
'  which mods are licensed, enabled, or even present.
'
'  Why this is NOT a registered mod
'  --------------------------------
'  A registry row would give it an IS_ENABLED gate, and a disabled gate would
'  silently kill every hook in the host application - the exact failure mode
'  that is hardest to diagnose. The fan-out targets already self-gate: each
'  mod returns harmlessly when it is disabled or uninitialised. Adding a
'  second gate in front of them buys nothing and risks everything.
'
'  Fail-open contract
'  ------------------
'  No routine in this module may ever raise into a host form event. Every
'  fan-out target is called under its own error trap, so one broken or absent
'  mod cannot stop the ones after it in the chain. A host form must open even
'  if the entire framework is misconfigured.
'
'  Host wiring (the whole integration surface)
'  -------------------------------------------
'    Private Sub Form_Open(Cancel As Integer)
'        AAM_Integrate_HookOpen Me, Cancel
'    End Sub
'    Private Sub Form_Current()
'        AAM_Integrate_HookCurrent Me
'    End Sub
'    Private Sub Form_BeforeUpdate(Cancel As Integer)
'        AAM_Integrate_HookBeforeUpdate Me
'    End Sub
'    Private Sub Form_AfterUpdate()
'        AAM_Integrate_HookAfterUpdate Me, "MyPrimaryKeyField"
'    End Sub
'    Private Sub Form_BeforeDelConfirm(Cancel As Integer, Response As Integer)
'        AAM_Integrate_HookDelete Me, "MyPrimaryKeyField"
'    End Sub
'    Private Sub Form_Close()
'        AAM_Integrate_HookClose Me
'    End Sub
'
'  NO NEW TABLE. The before-image cache is RAM-only and dies with the session.
' =============================================================================

Private Const IG_MOD          As String = "AAM_Integrate"
Private Const IG_VERSION      As String = "1.1"
Private Const IG_CACHE_MAX    As Long = 32      ' concurrent forms tracked

' RAM-only before-image cache (Form_BeforeUpdate -> Form_AfterUpdate).
' Parallel arrays rather than a Dictionary: no reference, no late-bound COM
' round trip on an event that fires on every record save.
Private m_CacheName(0 To IG_CACHE_MAX - 1) As String
Private m_CacheSnap(0 To IG_CACHE_MAX - 1) As String
Private m_CacheUsed                        As Long


' =============================================================================
'  SECTION 1 - FORM HOOKS
' =============================================================================

' M24-S001: AAM_Integrate_HookOpen
'  Order is deliberate and must not be rearranged:
'    1. Maintenance Lock  - may cancel the open outright
'    2. Gatekeeper        - may cancel the open if unauthenticated
'    3. Aesthetic Engine  - theme only after the form is known to survive
'    4. Preferences       - restores per-user layout over the theme
'    5. Heartbeat         - status label last, needs the controls in place
'  Cancel is honoured immediately: once a gate has cancelled, nothing further
'  runs, because theming a form that is about to close is wasted work and
'  Heartbeat would write a status label into a dying object.
Public Sub AAM_Integrate_HookOpen(ByVal frm As Object, ByRef Cancel As Integer)
    If frm Is Nothing Then Exit Sub

    On Error Resume Next
    AAM_MaintLock_HookForm frm, Cancel
    On Error GoTo 0
    If Cancel <> 0 Then Exit Sub

    On Error Resume Next
    AAM_GK_RequireAuth frm, Cancel
    On Error GoTo 0
    If Cancel <> 0 Then Exit Sub

    On Error Resume Next
    AAM_AE_HookForm frm
    On Error GoTo 0

    On Error Resume Next
    AAM_PREFS_HookForm frm
    On Error GoTo 0

    On Error Resume Next
    AAM_Heartbeat_HookForm frm
    On Error GoTo 0
End Sub


' M24-S002: AAM_Integrate_HookCurrent
'  Fires on every record move, so this path stays deliberately thin.
'  AI Context caches the current record for Mod #23; Notify refreshes the
'  unread badge. Neither touches the network.
Public Sub AAM_Integrate_HookCurrent(ByVal frm As Object)
    If frm Is Nothing Then Exit Sub

    On Error Resume Next
    AAM_Ctx_HookForm frm
    On Error GoTo 0

    On Error Resume Next
    AAM_Notify_HookForm frm
    On Error GoTo 0
End Sub


' M24-S003: AAM_Integrate_HookBeforeUpdate
'  Captures the before-image so AfterUpdate can log a real old/new pair.
'  Audit Trail's own hook requires the caller to supply both snapshots; this
'  is the piece that makes that automatic for the host developer.
Public Sub AAM_Integrate_HookBeforeUpdate(ByVal frm As Object)
    On Error GoTo ErrExit
    If frm Is Nothing Then Exit Sub

    Dim sSnap As String
    sSnap = ""

    On Error Resume Next
    sSnap = AAM_Audit_Snapshot(frm)
    On Error GoTo ErrExit

    IG_CachePut frm.Name, sSnap
    Exit Sub

ErrExit:
    ' Never block a record save.
    AAM_ErrLog_Write IG_MOD, "AAM_Integrate_HookBeforeUpdate", _
        Err.Number, Err.Description, "WARNING"
End Sub


' M24-S004: AAM_Integrate_HookAfterUpdate
'  Pairs the cached before-image with the current after-image and writes one
'  audit row. sRecordIDField is the host's primary key control name; when it
'  is blank or unreadable the row is still logged with an empty record id
'  rather than dropped, because a missing id is better than a missing entry.
Public Sub AAM_Integrate_HookAfterUpdate(ByVal frm As Object, _
                                         Optional ByVal sRecordIDField As String = "")
    On Error GoTo ErrExit
    If frm Is Nothing Then Exit Sub

    Dim sOld As String
    Dim sNew As String
    Dim sID  As String

    sOld = IG_CacheTake(frm.Name)

    On Error Resume Next
    sNew = AAM_Audit_Snapshot(frm)
    On Error GoTo ErrExit

    sID = IG_RecordID(frm, sRecordIDField)

    On Error Resume Next
    AAM_Audit_FormHook frm.Name, sID, sOld, sNew, "RECORD_UPDATE"
    On Error GoTo ErrExit

    Exit Sub

ErrExit:
    AAM_ErrLog_Write IG_MOD, "AAM_Integrate_HookAfterUpdate", _
        Err.Number, Err.Description, "WARNING"
End Sub


' M24-S005: AAM_Integrate_HookDelete
'  Logs the record as it stood immediately before deletion. Called from
'  Form_BeforeDelConfirm, where the record is still readable.
Public Sub AAM_Integrate_HookDelete(ByVal frm As Object, _
                                    Optional ByVal sRecordIDField As String = "")
    On Error GoTo ErrExit
    If frm Is Nothing Then Exit Sub

    Dim sOld As String
    Dim sID  As String

    On Error Resume Next
    sOld = AAM_Audit_Snapshot(frm)
    On Error GoTo ErrExit

    sID = IG_RecordID(frm, sRecordIDField)

    On Error Resume Next
    AAM_Audit_FormHook frm.Name, sID, sOld, "", "RECORD_DELETE"
    On Error GoTo ErrExit

    Exit Sub

ErrExit:
    AAM_ErrLog_Write IG_MOD, "AAM_Integrate_HookDelete", _
        Err.Number, Err.Description, "WARNING"
End Sub


' M24-S006: AAM_Integrate_HookClose
'  Releases the form's cached before-image. Without this, a long session that
'  opens and closes many forms slowly fills the cache and starts evicting
'  live entries.
Public Sub AAM_Integrate_HookClose(ByVal frm As Object)
    On Error Resume Next
    If frm Is Nothing Then Exit Sub
    IG_CacheDrop frm.Name
End Sub


' =============================================================================
'  SECTION 2 - BEFORE-IMAGE CACHE (RAM ONLY)
' =============================================================================

' M24-S007: IG_CachePut
Private Sub IG_CachePut(ByVal sName As String, ByVal sSnap As String)
    On Error Resume Next
    Dim i As Long

    For i = 0 To m_CacheUsed - 1
        If m_CacheName(i) = sName Then
            m_CacheSnap(i) = sSnap
            Exit Sub
        End If
    Next i

    If m_CacheUsed < IG_CACHE_MAX Then
        m_CacheName(m_CacheUsed) = sName
        m_CacheSnap(m_CacheUsed) = sSnap
        m_CacheUsed = m_CacheUsed + 1
    Else
        ' Full: overwrite slot 0. Losing the oldest before-image costs one
        ' audit old-value; refusing the write would cost the whole entry.
        m_CacheName(0) = sName
        m_CacheSnap(0) = sSnap
    End If
End Sub


' M24-F001: IG_CacheTake
'  Reads and clears in one step - a before-image is valid for exactly one
'  AfterUpdate, and a stale one would silently mislabel the next edit.
Private Function IG_CacheTake(ByVal sName As String) As String
    On Error Resume Next
    Dim i As Long

    IG_CacheTake = ""
    For i = 0 To m_CacheUsed - 1
        If m_CacheName(i) = sName Then
            IG_CacheTake = m_CacheSnap(i)
            m_CacheSnap(i) = ""
            Exit Function
        End If
    Next i
End Function


' M24-S008: IG_CacheDrop
Private Sub IG_CacheDrop(ByVal sName As String)
    On Error Resume Next
    Dim i As Long
    Dim j As Long

    For i = 0 To m_CacheUsed - 1
        If m_CacheName(i) = sName Then
            For j = i To m_CacheUsed - 2
                m_CacheName(j) = m_CacheName(j + 1)
                m_CacheSnap(j) = m_CacheSnap(j + 1)
            Next j
            m_CacheUsed = m_CacheUsed - 1
            m_CacheName(m_CacheUsed) = ""
            m_CacheSnap(m_CacheUsed) = ""
            Exit Sub
        End If
    Next i
End Sub


' M24-F002: IG_RecordID
'  Resolves the host's primary key value. Falls back to the form's own
'  bookmark-free identity when no field is named, and returns "" rather than
'  raising when the named control does not exist.
Private Function IG_RecordID(ByVal frm As Object, _
                             ByVal sField As String) As String
    On Error Resume Next
    IG_RecordID = ""
    If Len(Trim(sField)) = 0 Then Exit Function
    IG_RecordID = Trim(CStr(Nz(frm.Controls(sField).Value, "")))
End Function


' =============================================================================
'  SECTION 3 - HOST INSTALL / VERIFICATION
' =============================================================================

' M24-F003: AAM_Integrate_Install
'  Run ONCE against a host database, from the Immediate Window, after the
'  reference to the AAM library has been added.
'
'  It does not create tables itself: Vault (INIT_ORDER 1) is the canonical
'  author of every AAM table and duplicating that field list here is exactly
'  the divergence recorded in Architecture Guide 10.2. This routine runs the
'  real startup and then verifies the result.
'
'  Returns True only when Bootstrap completed and every required object is
'  present and reachable in the HOST database.
Public Function AAM_Integrate_Install() As Boolean
    On Error GoTo ErrExit

    AAM_Integrate_Install = False

    Debug.Print "=== AAM Install into host: " & CurrentDb().Name & " ==="

    Dim bBoot As Boolean
    bBoot = AAM_Bootstrap_Run()
    If Not bBoot Then
        Debug.Print "  FAIL: AAM_Bootstrap_Run returned False. Stopping."
        Debug.Print "        Inspect AAM_tbl_ErrorLog before retrying."
        Exit Function
    End If
    Debug.Print "  OK  : Bootstrap completed."

    If Not IG_TableExists("AAM_tbl_FrameworkConfig") Then
        Debug.Print "  FAIL: AAM_tbl_FrameworkConfig missing after Bootstrap."
        Exit Function
    End If
    Debug.Print "  OK  : AAM_tbl_FrameworkConfig present."

    If Not IG_TableExists("AAM_tbl_ErrorLog") Then
        Debug.Print "  FAIL: AAM_tbl_ErrorLog missing after Bootstrap."
        Exit Function
    End If
    Debug.Print "  OK  : AAM_tbl_ErrorLog present."

    Debug.Print "  INFO: Licensed tier = " & AAM_Bootstrap_GetLicensedTier()
    Debug.Print "  INFO: Bootstrap version = " & AAM_Bootstrap_GetVersion()
    Debug.Print ""

    AAM_Integrate_Report

    Debug.Print "=== Install verified. Wire the six form hooks next. ==="

    AAM_Integrate_Install = True
    Exit Function

ErrExit:
    Debug.Print "  FAIL: " & Err.Number & " " & Err.Description
    AAM_ErrLog_Write IG_MOD, "AAM_Integrate_Install", _
        Err.Number, Err.Description, "CRITICAL"
    AAM_Integrate_Install = False
End Function


' M24-F004: IG_TableExists
Private Function IG_TableExists(ByVal sName As String) As Boolean
    On Error Resume Next
    Dim o As Object
    IG_TableExists = False
    Set o = CurrentDb().TableDefs(sName)
    IG_TableExists = Not (o Is Nothing)
    Set o = Nothing
End Function


' M24-F005: AAM_Integrate_GetVersion
Public Function AAM_Integrate_GetVersion() As String
    AAM_Integrate_GetVersion = IG_VERSION
End Function


' M24-F006: AAM_Integrate_ApplyTier
'  Sets IS_ENABLED across the whole registry to match a licensed tier, so a
'  client does not have to run one SetModEnabled call per mod.
'
'  Tier is a CEILING, not a switch - Bootstrap requires BOTH TIER_REQUIRED <=
'  licensed tier AND IS_ENABLED = True. This routine is what makes the second
'  condition follow from the first.
'
'  Pass iTier = -1 to use the tier already recorded by License Lock.
'  bCommit = False performs a dry run and changes nothing.
'
'  Dependency order is deliberately NOT considered here. Bootstrap resolves
'  the chain itself at startup; second-guessing it in a different place is how
'  the two copies drift apart.
Public Function AAM_Integrate_ApplyTier(Optional ByVal iTier As Integer = -1, _
                                        Optional ByVal bCommit As Boolean = True) As Long
    On Error GoTo ErrExit

    Dim db      As Object
    Dim rs      As Object
    Dim sId     As String
    Dim iReq    As Integer
    Dim bNow    As Boolean
    Dim bWant   As Boolean
    Dim lChg    As Long

    AAM_Integrate_ApplyTier = 0
    lChg = 0

    If iTier < 0 Then iTier = AAM_Bootstrap_GetLicensedTier()

    Debug.Print "=== ApplyTier " & iTier & _
                IIf(bCommit, " (COMMIT)", " (DRY RUN - nothing written)") & " ==="

    Set db = CurrentDb()
    ' ACE/Jet wildcard is * not % - a % here silently returns zero rows.
    Set rs = db.OpenRecordset( _
        "SELECT ConfigValue FROM " & AAM_CONFIG_TABLE & _
        " WHERE ModName='REGISTRY' AND ConfigKey LIKE '*_MOD_NAME'", 2)

    Do While Not rs.EOF
        sId = Trim(Nz(rs!ConfigValue, ""))
        If Len(sId) > 0 Then
            iReq = CInt(AAM_Bootstrap_GetConfig("REGISTRY", sId & "_TIER_REQUIRED", "99"))
            bNow = CBool(AAM_Bootstrap_GetConfig("REGISTRY", sId & "_IS_ENABLED", "False"))
            bWant = (iReq <= iTier)

            If bNow <> bWant Then
                Debug.Print "  " & IIf(bWant, "ENABLE  ", "DISABLE ") & sId & _
                            "  (tier " & iReq & ")"
                If bCommit Then AAM_Bootstrap_SetModEnabled sId, bWant
                lChg = lChg + 1
            End If
        End If
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing: Set db = Nothing

    Debug.Print "  " & lChg & " flag(s) " & IIf(bCommit, "changed.", "would change.")
    If lChg > 0 And bCommit Then
        Debug.Print "  Close Access completely and reopen - m_Initialised latches"
        Debug.Print "  for the whole VBA session, so re-running Bootstrap now"
        Debug.Print "  will NOT initialise the newly enabled mods."
    End If

    AAM_Integrate_ApplyTier = lChg
    Exit Function

ErrExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_ErrLog_Write IG_MOD, "AAM_Integrate_ApplyTier", _
        Err.Number, Err.Description, "ERROR"
    AAM_Integrate_ApplyTier = -1
End Function


' M24-S010: AAM_Integrate_Report
'  One table answering "which mods are actually live right now".
'
'  Outcome is read from the step log Bootstrap already writes, NOT from a
'  per-mod status key. Five mods seed VERSION and eighteen do not, so there is
'  no key that can be asked of all 23. The step log records what genuinely ran,
'  which is the honest source and needs no edit to any mod.
'
'  A LAST STEP of "(no log)" means Bootstrap never reached that mod at all -
'  usually a compile break, since Application.Run cannot dispatch into a
'  project that does not compile.
Public Sub AAM_Integrate_Report()
    On Error GoTo ErrExit

    Dim db    As Object
    Dim rs    As Object
    Dim sId   As String
    Dim iReq  As Integer
    Dim bEn   As Boolean
    Dim iTier As Integer

    iTier = AAM_Bootstrap_GetLicensedTier()

    Debug.Print "=== AAM Mod Status  (licensed tier " & iTier & ") ==="
    Debug.Print "MOD ID              TIER  ENABLED  LAST STEP"
    Debug.Print String(78, "-")

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT ConfigValue FROM " & AAM_CONFIG_TABLE & _
        " WHERE ModName='REGISTRY' AND ConfigKey LIKE '*_MOD_NAME'", 2)

    Do While Not rs.EOF
        sId = Trim(Nz(rs!ConfigValue, ""))
        If Len(sId) > 0 Then
            iReq = CInt(AAM_Bootstrap_GetConfig("REGISTRY", sId & "_TIER_REQUIRED", "99"))
            bEn = CBool(AAM_Bootstrap_GetConfig("REGISTRY", sId & "_IS_ENABLED", "False"))

            Debug.Print IG_Pad(sId, 20) & IG_Pad(CStr(iReq), 6) & _
                        IG_Pad(IIf(bEn, "yes", "no"), 9) & IG_LatestStep(sId)
        End If
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing: Set db = Nothing
    Debug.Print String(78, "-")
    Exit Sub

ErrExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Debug.Print "  Report failed: " & Err.Number & " " & Err.Description
End Sub


' M24-F007: IG_LatestStep
'  Most recent Bootstrap_Init step-log line for one mod.
'  ORDER BY is on LogTimestamp then ErrorID - Now() resolves only to seconds,
'  so "Calling" and "completed OK" routinely tie and TOP 1 would otherwise
'  return either one at random. ErrorID (AutoNumber PK) breaks the tie.
'  ErrorDescription is never sorted on - it is a Memo field and ACE freezes.
Private Function IG_LatestStep(ByVal sModID As String) As String
    On Error GoTo Fallback

    Dim db As Object
    Dim rs As Object

    IG_LatestStep = "(no log)"

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT TOP 1 ErrorDescription, LogTimestamp FROM " & AAM_ERROR_TABLE & _
        " WHERE ModName='" & Replace(sModID, "'", "''") & "'" & _
        " AND FunctionName='Bootstrap_Init'" & _
        " ORDER BY LogTimestamp DESC, ErrorID DESC", 2)

    If Not rs.EOF Then IG_LatestStep = Left(Trim(Nz(rs!ErrorDescription, "")), 44)

    rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

Fallback:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    IG_LatestStep = "(log unreadable)"
End Function


' M24-F008: IG_Pad
Private Function IG_Pad(ByVal s As String, ByVal n As Integer) As String
    If Len(s) >= n Then
        IG_Pad = Left(s, n - 1) & " "
    Else
        IG_Pad = s & Space(n - Len(s))
    End If
End Function



' =============================================================================
'  SECTION 4 - DIAGNOSTICS   *** STRIP BEFORE SHIPPING TO A CLIENT ***
' =============================================================================

' M24-S009: AAM_Integrate_DebugDump
Public Sub AAM_Integrate_DebugDump()
    On Error Resume Next
    Dim i As Long

    Debug.Print "=== AAM_Integrate v" & IG_VERSION & " ==="
    Debug.Print "Host DB       : " & CurrentDb().Name
    Debug.Print "Bootstrap init: " & AAM_Bootstrap_IsInitialised()
    Debug.Print "Licensed tier : " & AAM_Bootstrap_GetLicensedTier()
    Debug.Print "Cached forms  : " & m_CacheUsed & " of " & IG_CACHE_MAX
    For i = 0 To m_CacheUsed - 1
        Debug.Print "  [" & i & "] " & m_CacheName(i) & _
                    "  snap=" & Len(m_CacheSnap(i)) & " chars"
    Next i
    Debug.Print String(50, "-")
End Sub
