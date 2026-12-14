Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_Notify.bas  |  AccessAdvancedMods  |  Mod #13
'  ModID      : NOTIFY_ME
'  Version    : 1.0
'  Tier       : 2 — Professional
'  INIT_ORDER : 13
'  Depends On : GATEKEEPER (soft-optional)
'
'  Purpose
'  -------
'  In-app notification centre. Creates, lists, and dismisses notifications
'  with a priority level (LOW/NORMAL/HIGH/CRITICAL), optional expiry, and
'  dismissed-by + timestamp tracking.
'
'  DOCUMENTED SINGLE-TABLE EXCEPTION (consistent with Gatekeeper's
'  AAM_tbl_Users and AuditTrail's AAM_tbl_AuditLog): notifications are
'  variable-length records, not scalar settings, so they live in their own
'  table rather than AAM_tbl_FrameworkConfig. Only module settings
'  (IS_ENABLED, defaults) live in FrameworkConfig under ModName=NOTIFY_ME.
'
'  AAM_tbl_Notifications
'  ----------------------
'  NotifyID     AutoNumber PK
'  Title        Text(150)   required
'  Message      Memo
'  Priority     Text(20)    required — LOW | NORMAL | HIGH | CRITICAL
'  CreatedOn    Date/Time   required
'  CreatedBy    Text(100)
'  ExpiresOn    Date/Time   nullable
'  IsDismissed  Boolean     -1/0
'  DismissedBy  Text(100)   nullable
'  DismissedOn  Date/Time   nullable
'
'  Key config entries (AAM_tbl_FrameworkConfig, ModName=NOTIFY_ME)
'  -----------------------------------------------------------------
'  IS_ENABLED            — Boolean gate
'  DEFAULT_PRIORITY      — used when caller omits priority (default NORMAL)
'  MIN_DISPLAY_PRIORITY  — floor for AAM_Notify_GetActiveSQL / HookForm
'  PURGE_DAYS            — dismissed rows older than this are purge-eligible
'
'  Public API
'  ----------
'  AAM_Notify_Create(sTitle, sMessage, [sPriority], [dtExpires]) As Long
'  AAM_Notify_Dismiss(lNotifyID)                     As Boolean
'  AAM_Notify_DismissAll([sPriority])                As Long
'  AAM_Notify_ExpireStale()                          As Long
'  AAM_Notify_PurgeOld([lDaysToKeep])                As Long
'  AAM_Notify_GetActiveCount([sMinPriority])         As Long
'  AAM_Notify_GetActiveSQL([sMinPriority])           As String
'  AAM_Notify_HookForm(frm, [sMinPriority])
'  AAM_NotifyMe_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_Notify_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - ExpiresOn is Nullable — never use IIf on it (eager-eval trap); explicit
'    If/Else only.
'  - IsDismissed stored as -1/0; check via IsNull first, never CBool(Nz()).
'  - Priority stored upper-case; invalid input silently falls back to
'    DEFAULT_PRIORITY rather than raising.
'  - CreatedBy/DismissedBy resolution is soft-optional on Gatekeeper: if GK
'    is not initialised, falls back to Environ$("USERNAME").
' =============================================================================


' =============================================================================
'  SECTION 1 — CONSTANTS & MODULE STATE
' =============================================================================

' M13: Module constants
Private Const NM_MOD     As String = "NOTIFY_ME"
Private Const NM_VERSION As String = "1.0"
Private Const NM_TABLE   As String = "AAM_tbl_Notifications"

' Config keys
Private Const NM_KEY_DEFAULT_PRI As String = "DEFAULT_PRIORITY"
Private Const NM_KEY_MIN_PRI     As String = "MIN_DISPLAY_PRIORITY"
Private Const NM_KEY_PURGE_DAYS  As String = "PURGE_DAYS"

' Module state
Private m_IsEnabled   As Boolean
Private m_Initialised As Boolean


' =============================================================================
'  SECTION 2 — INITIALISATION
' =============================================================================

' M13-S001: AAM_Initialize_NOTIFY_ME
' Called by Bootstrap at INIT_ORDER 13.
Public Sub AAM_Initialize_NOTIFY_ME()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    m_IsEnabled = True

    If Not NM_EnsureTable() Then
        m_Initialised = False
        Exit Sub
    End If

    ' Seed default config keys (idempotent — UpsertConfig inserts only if absent)
    AAM_Bootstrap_UpsertConfig NM_MOD, NM_KEY_DEFAULT_PRI, "NORMAL", False, False
    AAM_Bootstrap_UpsertConfig NM_MOD, NM_KEY_MIN_PRI, "LOW", False, False
    AAM_Bootstrap_UpsertConfig NM_MOD, NM_KEY_PURGE_DAYS, "90", False, False

    ' House-keeping: auto-dismiss anything past its expiry before the app is used.
    NM_ExpireStaleInternal

    m_Initialised = True
    AAM_Bootstrap_LogStep NM_MOD, "AAM_Initialize_NOTIFY_ME", "OK v" & NM_VERSION
    Exit Sub

ErrExit:
    m_Initialised = False
    AAM_ErrLog_Write NM_MOD, "AAM_Initialize_NOTIFY_ME", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' M13-F001: NM_EnsureTable
' Creates AAM_tbl_Notifications if absent. Returns True if the table exists
' on exit (whether just-created or pre-existing).
Private Function NM_EnsureTable() As Boolean
    On Error GoTo ErrHandler

    Dim db  As Object
    Dim tdf As Object
    Dim fld As Object
    Dim idx As Object

    Set db = CurrentDb()

    On Error Resume Next
    Set tdf = db.TableDefs(NM_TABLE)
    On Error GoTo ErrHandler
    If Not tdf Is Nothing Then
        NM_EnsureTable = True
        GoTo Cleanup
    End If

    Set tdf = db.CreateTableDef(NM_TABLE)

    ' NotifyID — AutoNumber PK
    Set fld = tdf.CreateField("NotifyID", 4)   ' dbLong
    fld.Attributes = 16                         ' dbAutoIncrField
    tdf.Fields.Append fld

    ' Title — Text 150, required
    Set fld = tdf.CreateField("Title", 10, 150)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' Message — Memo
    Set fld = tdf.CreateField("Message", 12)   ' dbMemo
    fld.Required = False
    tdf.Fields.Append fld

    ' Priority — Text 20, required
    Set fld = tdf.CreateField("Priority", 10, 20)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' CreatedOn — DateTime, required
    Set fld = tdf.CreateField("CreatedOn", 8)  ' dbDate
    fld.Required = True
    tdf.Fields.Append fld

    ' CreatedBy — Text 100
    Set fld = tdf.CreateField("CreatedBy", 10, 100)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' ExpiresOn — DateTime, nullable
    Set fld = tdf.CreateField("ExpiresOn", 8)
    fld.Required = False
    tdf.Fields.Append fld

    ' IsDismissed — Boolean
    Set fld = tdf.CreateField("IsDismissed", 1)  ' dbBoolean
    tdf.Fields.Append fld

    ' DismissedBy — Text 100, nullable
    Set fld = tdf.CreateField("DismissedBy", 10, 100)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' DismissedOn — DateTime, nullable
    Set fld = tdf.CreateField("DismissedOn", 8)
    fld.Required = False
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    ' PK index
    Set idx = tdf.CreateIndex("PK_Notifications")
    idx.Primary = True
    idx.Unique = True
    Set fld = idx.CreateField("NotifyID")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    ' Non-unique index to speed active-notification filtering
    Set idx = tdf.CreateIndex("IX_Notifications_Dismissed")
    idx.Primary = False
    idx.Unique = False
    Set fld = idx.CreateField("IsDismissed")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    NM_EnsureTable = True

Cleanup:
    Set fld = Nothing: Set idx = Nothing
    Set tdf = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write NM_MOD, "NM_EnsureTable", Err.Number, Err.Description, "ERROR"
    NM_EnsureTable = False
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 3 — CREATE / DISMISS
' =============================================================================

' M13-F002: AAM_Notify_Create
' Creates a new active notification. Returns the new NotifyID, or 0 on failure.
' dtExpires: pass a Date to set an expiry, or omit/Empty for no expiry.
Public Function AAM_Notify_Create(ByVal sTitle As String, _
                                   ByVal sMessage As String, _
                                   Optional ByVal sPriority As String = "", _
                                   Optional ByVal dtExpires As Variant) As Long
    On Error GoTo ErrExit

    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_Create = 0
        Exit Function
    End If

    Dim sPri As String
    sPri = NM_ValidatePriority(sPriority)

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(NM_TABLE, 2, 512)

    rs.AddNew
    rs!Title = Left$(sTitle, 150)
    rs!Message = sMessage
    rs!Priority = sPri
    rs!CreatedOn = Now()
    rs!CreatedBy = NM_ResolveUser()

    ' ExpiresOn is nullable — explicit If/Else, never IIf, on a Date field.
    If Not IsMissing(dtExpires) Then
        If Not IsEmpty(dtExpires) Then
            If IsDate(dtExpires) Then
                rs!ExpiresOn = CDate(dtExpires)
            End If
        End If
    End If

    rs!IsDismissed = False
    rs.Update

    rs.Bookmark = rs.LastModified
    AAM_Notify_Create = rs!NotifyID

    rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrExit:
    AAM_ErrLog_Write NM_MOD, "AAM_Notify_Create", Err.Number, Err.Description, "ERROR", sTitle
    AAM_Notify_Create = 0
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
End Function


' M13-F003: AAM_Notify_Dismiss
' Marks a single notification dismissed, recording dismissed-by + timestamp.
Public Function AAM_Notify_Dismiss(ByVal lNotifyID As Long) As Boolean
    On Error GoTo ErrExit

    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_Dismiss = False
        Exit Function
    End If

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & NM_TABLE & " WHERE NotifyID=" & CLng(lNotifyID), 2, 512)

    If rs.EOF Then
        AAM_Notify_Dismiss = False
        GoTo Cleanup
    End If

    rs.Edit
    rs!IsDismissed = True
    rs!DismissedBy = NM_ResolveUser()
    rs!DismissedOn = Now()
    rs.Update

    AAM_Notify_Dismiss = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrExit:
    AAM_ErrLog_Write NM_MOD, "AAM_Notify_Dismiss", Err.Number, Err.Description, _
                     "ERROR", "NotifyID=" & lNotifyID
    AAM_Notify_Dismiss = False
    Resume Cleanup
End Function


' M13-F004: AAM_Notify_DismissAll
' Dismisses every active notification, optionally filtered to one priority.
' Returns the number of rows dismissed.
Public Function AAM_Notify_DismissAll(Optional ByVal sPriority As String = "") As Long
    On Error GoTo ErrExit

    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_DismissAll = 0
        Exit Function
    End If

    Dim sWhere As String
    sWhere = "IsDismissed=False"
    If Len(Trim(sPriority)) > 0 Then
        sWhere = sWhere & " AND Priority='" & NM_SafeStr(NM_ValidatePriority(sPriority)) & "'"
    End If

    Dim db As Object
    Dim rs As Object
    Dim lCount As Long
    Dim sUser As String
    Dim dtNow As Date

    sUser = NM_ResolveUser()
    dtNow = Now()

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & NM_TABLE & " WHERE " & sWhere, 2, 512)

    Do While Not rs.EOF
        rs.Edit
        rs!IsDismissed = True
        rs!DismissedBy = sUser
        rs!DismissedOn = dtNow
        rs.Update
        lCount = lCount + 1
        rs.MoveNext
    Loop

    AAM_Notify_DismissAll = lCount

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrExit:
    AAM_ErrLog_Write NM_MOD, "AAM_Notify_DismissAll", Err.Number, Err.Description, "ERROR"
    AAM_Notify_DismissAll = lCount
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 4 — EXPIRY & PURGE
' =============================================================================

' M13-F005: AAM_Notify_ExpireStale
' Public wrapper — auto-dismisses active notifications past their ExpiresOn.
' Returns the number of rows expired.
Public Function AAM_Notify_ExpireStale() As Long
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_ExpireStale = 0
        Exit Function
    End If
    AAM_Notify_ExpireStale = NM_ExpireStaleInternal()
End Function


' M13-S002: NM_ExpireStaleInternal
' ExpiresOn is nullable — the WHERE clause itself handles the Null case
' (Access SQL: a Null comparison is simply False, so untouched rows with a
' Null ExpiresOn are never matched). No IIf/CBool trap here.
Private Function NM_ExpireStaleInternal() As Long
    On Error GoTo ErrExit

    Dim db As Object
    Dim rs As Object
    Dim lCount As Long
    Dim sUser As String
    Dim dtNow As Date

    sUser = "SYSTEM(EXPIRED)"
    dtNow = Now()

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & NM_TABLE & _
        " WHERE IsDismissed=False AND ExpiresOn IS NOT NULL AND ExpiresOn<#" & _
        Format$(dtNow, "mm\/dd\/yyyy hh:nn:ss") & "#", 2, 512)

    Do While Not rs.EOF
        rs.Edit
        rs!IsDismissed = True
        rs!DismissedBy = sUser
        rs!DismissedOn = dtNow
        rs.Update
        lCount = lCount + 1
        rs.MoveNext
    Loop

    NM_ExpireStaleInternal = lCount

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrExit:
    AAM_ErrLog_Write NM_MOD, "NM_ExpireStaleInternal", Err.Number, Err.Description, "ERROR"
    NM_ExpireStaleInternal = lCount
    Resume Cleanup
End Function


' M13-F006: AAM_Notify_PurgeOld
' Hard-deletes dismissed notifications older than lDaysToKeep (DismissedOn).
' 0 = use the PURGE_DAYS config value. Returns rows deleted.
Public Function AAM_Notify_PurgeOld(Optional ByVal lDaysToKeep As Long = 0) As Long
    On Error GoTo ErrExit

    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_PurgeOld = 0
        Exit Function
    End If

    Dim lDays As Long
    If lDaysToKeep > 0 Then
        lDays = lDaysToKeep
    Else
        lDays = CLng(Val(AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_PURGE_DAYS, "90")))
        If lDays <= 0 Then lDays = 90
    End If

    Dim dtCut As Date
    dtCut = DateAdd("d", -lDays, Now())

    Dim db As Object
    Dim lBefore As Long
    Dim lAfter  As Long

    Set db = CurrentDb()
    lBefore = NM_CountRows("IsDismissed=True")

    db.Execute "DELETE FROM " & NM_TABLE & _
        " WHERE IsDismissed=True AND DismissedOn IS NOT NULL AND DismissedOn<#" & _
        Format$(dtCut, "mm\/dd\/yyyy hh:nn:ss") & "#", 128  ' dbFailOnError

    lAfter = NM_CountRows("IsDismissed=True")
    AAM_Notify_PurgeOld = lBefore - lAfter

    Set db = Nothing
    Exit Function

ErrExit:
    AAM_ErrLog_Write NM_MOD, "AAM_Notify_PurgeOld", Err.Number, Err.Description, "ERROR"
    AAM_Notify_PurgeOld = 0
    Set db = Nothing
End Function


' M13-F007: NM_CountRows
' Small helper — returns COUNT(*) for a given WHERE clause.
Private Function NM_CountRows(ByVal sWhere As String) As Long
    On Error Resume Next
    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT COUNT(*) AS N FROM " & NM_TABLE & " WHERE " & sWhere, 2)
    If Not rs Is Nothing Then
        If Not rs.EOF Then NM_CountRows = Nz(rs!n, 0)
        rs.Close
    End If
    Set rs = Nothing: Set db = Nothing
End Function


' =============================================================================
'  SECTION 5 — QUERY / FORM BINDING
' =============================================================================

' M13-F008: AAM_Notify_GetActiveCount
' Returns the count of active (non-dismissed) notifications at or above
' sMinPriority (defaults to the MIN_DISPLAY_PRIORITY config value).
Public Function AAM_Notify_GetActiveCount(Optional ByVal sMinPriority As String = "") As Long
    If Not m_IsEnabled Or Not m_Initialised Then
        AAM_Notify_GetActiveCount = 0
        Exit Function
    End If
    AAM_Notify_GetActiveCount = NM_CountRows(NM_BuildActiveWhere(sMinPriority))
End Function


' M13-F009: AAM_Notify_GetActiveSQL
' Returns a ready-to-use SELECT statement for binding a listbox/subform
' RecordSource to the active-notification set, newest first.
Public Function AAM_Notify_GetActiveSQL(Optional ByVal sMinPriority As String = "") As String
    AAM_Notify_GetActiveSQL = "SELECT NotifyID, Title, Message, Priority, CreatedOn, CreatedBy " & _
        "FROM " & NM_TABLE & " WHERE " & NM_BuildActiveWhere(sMinPriority) & _
        " ORDER BY CreatedOn DESC"
End Function


' M13-F010: NM_BuildActiveWhere
' sMinPriority filters by rank (>=). Empty string falls back to the
' MIN_DISPLAY_PRIORITY config value.
Private Function NM_BuildActiveWhere(ByVal sMinPriority As String) As String
    Dim sPri As String
    If Len(Trim(sMinPriority)) = 0 Then
        sPri = AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_MIN_PRI, "LOW")
    Else
        sPri = sMinPriority
    End If
    sPri = NM_ValidatePriority(sPri)

    Dim sList As String
    sList = NM_PrioritiesAtOrAbove(sPri)

    NM_BuildActiveWhere = "IsDismissed=False AND Priority IN (" & sList & ")"
End Function


' M13-F011: NM_PrioritiesAtOrAbove
' Returns a SQL-safe quoted, comma-separated list of priority labels whose
' rank is >= the rank of sPri.
Private Function NM_PrioritiesAtOrAbove(ByVal sPri As String) As String
    Dim lMinRank As Long
    lMinRank = NM_RankPriority(sPri)

    Dim aAll(1 To 4) As String
    aAll(1) = "LOW": aAll(2) = "NORMAL": aAll(3) = "HIGH": aAll(4) = "CRITICAL"

    Dim sOut As String
    Dim i    As Long
    For i = 1 To 4
        If NM_RankPriority(aAll(i)) >= lMinRank Then
            If Len(sOut) > 0 Then sOut = sOut & ","
            sOut = sOut & "'" & aAll(i) & "'"
        End If
    Next i

    NM_PrioritiesAtOrAbove = sOut
End Function


' M13-S003: AAM_Notify_HookForm
' Call from Form_Open to bind the form's RecordSource to the active
' notification set.
'
'   Private Sub Form_Open(Cancel As Integer)
'       AAM_Notify_HookForm Me
'   End Sub
Public Sub AAM_Notify_HookForm(ByVal frm As Object, Optional ByVal sMinPriority As String = "")
    If Not m_IsEnabled Or Not m_Initialised Then Exit Sub
    On Error Resume Next
    frm.RecordSource = AAM_Notify_GetActiveSQL(sMinPriority)
    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 6 — PRIORITY HELPERS
' =============================================================================

' M13-F012: NM_ValidatePriority
' Upper-cases and validates against the known set; falls back to
' DEFAULT_PRIORITY (or NORMAL) on anything unrecognised. Never raises.
Private Function NM_ValidatePriority(ByVal sPriority As String) As String
    Dim sUp As String
    sUp = UCase(Trim(sPriority))

    Select Case sUp
        Case "LOW", "NORMAL", "HIGH", "CRITICAL"
            NM_ValidatePriority = sUp
        Case Else
            Dim sDefault As String
            sDefault = UCase(Trim(AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_DEFAULT_PRI, "NORMAL")))
            Select Case sDefault
                Case "LOW", "NORMAL", "HIGH", "CRITICAL"
                    NM_ValidatePriority = sDefault
                Case Else
                    NM_ValidatePriority = "NORMAL"
            End Select
    End Select
End Function


' M13-F013: NM_RankPriority
' Maps a priority label to an ordinal rank for >= comparisons.
Private Function NM_RankPriority(ByVal sPriority As String) As Long
    Select Case UCase(Trim(sPriority))
        Case "LOW":      NM_RankPriority = 1
        Case "NORMAL":   NM_RankPriority = 2
        Case "HIGH":     NM_RankPriority = 3
        Case "CRITICAL": NM_RankPriority = 4
        Case Else:       NM_RankPriority = 2  ' unknown -> treat as NORMAL
    End Select
End Function


' =============================================================================
'  SECTION 7 — USER RESOLUTION
' =============================================================================

' M13-F014: NM_ResolveUser
' Soft-optional Gatekeeper dependency: use the authenticated Gatekeeper user
' when available, else fall back to the OS username so the mod still works
' with Gatekeeper disabled or not yet initialised.
Private Function NM_ResolveUser() As String
    If AAM_Gatekeeper_IsInitialised() Then
        On Error Resume Next
        Dim sUser As String
        sUser = AAM_GK_CurrentUser()
        On Error GoTo 0
        If Len(Trim(sUser)) > 0 Then
            NM_ResolveUser = sUser
            Exit Function
        End If
    End If
    NM_ResolveUser = Environ$("USERNAME")
End Function


' M13-F015: NM_SafeStr
' Escapes single quotes for inline SQL literals.
Private Function NM_SafeStr(ByVal s As String) As String
    NM_SafeStr = Replace(s, "'", "''")
End Function


' =============================================================================
'  SECTION 8 — STATE ACCESSORS
' =============================================================================

' M13-F016: AAM_NotifyMe_IsEnabled
Public Function AAM_NotifyMe_IsEnabled() As Boolean
    AAM_NotifyMe_IsEnabled = m_IsEnabled
End Function

' M13-F017: AAM_NotifyMe_IsInitialised
Public Function AAM_NotifyMe_IsInitialised() As Boolean
    AAM_NotifyMe_IsInitialised = m_Initialised
End Function

' M13-F018: AAM_NotifyMe_GetVersion
Public Function AAM_NotifyMe_GetVersion() As String
    AAM_NotifyMe_GetVersion = NM_VERSION
End Function


' =============================================================================
'  SECTION 9 — DEBUG
' =============================================================================

' M13-S004: AAM_Notify_DebugDump
' Prints module state and active-notification counts to the Immediate Window.
Public Sub AAM_Notify_DebugDump()
    Debug.Print "=== NOTIFY_ME Debug Dump ==="
    Debug.Print "Version         : " & NM_VERSION
    Debug.Print "Initialised     : " & m_Initialised
    Debug.Print "Enabled         : " & m_IsEnabled
    Debug.Print "Active (LOW+)   : " & AAM_Notify_GetActiveCount("LOW")
    Debug.Print "Active (HIGH+)  : " & AAM_Notify_GetActiveCount("HIGH")
    Debug.Print "Default Priority: " & AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_DEFAULT_PRI, "NORMAL")
    Debug.Print "Min Display Pri : " & AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_MIN_PRI, "LOW")
    Debug.Print "Purge Days      : " & AAM_Bootstrap_GetConfig(NM_MOD, NM_KEY_PURGE_DAYS, "90")
    Debug.Print "============================="
End Sub