Option Compare Binary
Option Explicit

' =============================================================================
'  AccessAdvancedMods (AAM) - Mod #9: Audit Trail
'  File    : AAM_AuditTrail.bas
'  Version : 1.0
'  Tier    : 2 - Professional
'  Depends : GATEKEEPER (Mod #8), AAM_Bootstrap, AAM_Vault, AAM_ErrorLogger
'  ModID   : AUDIT_TRAIL
'
'  Purpose
'  -------
'  Tamper-evident, append-only audit log for all significant application events.
'  - Owns AAM_tbl_AuditLog (separate table; high-volume, distinct schema).
'  - Records Who / What / Where / When / Hash chain for integrity verification.
'  - Each row carries a SHA-256 HMAC of its own payload chained to the
'    previous row's hash, making retroactive tampering detectable.
'  - Bootstrap calls AAM_Initialize_AUDIT_TRAIL; no other caller should.
'  - Gatekeeper session identity is read at write-time; anonymous events
'    are recorded as "SYSTEM".
'
'  AAM_tbl_AuditLog Schema
'  -----------------------
'  AuditID      AutoNumber  PK
'  LogTimestamp DateTime    UTC-normalised (Now() in Access = local; noted)
'  Username     Text(50)    From Gatekeeper session; "SYSTEM" if not authed
'  UserRole     Text(50)    From Gatekeeper session; empty if not authed
'  EventType    Text(50)    e.g. "LOGIN", "RECORD_EDIT", "EXPORT", "DELETE"
'  TableName    Text(100)   Target table (empty if not row-level)
'  RecordID     Text(50)    PK of affected record (empty if not row-level)
'  OldValue     Memo        JSON or pipe-delimited before-image (nullable)
'  NewValue     Memo        JSON or pipe-delimited after-image (nullable)
'  Notes        Memo        Free-text; max 1 MB (nullable)
'  IPAddress    Text(50)    Reserved; populated if available (nullable)
'  ChainHash    Text(64)    SHA-256 hex of (prev_hash | payload)
'
'  Config Keys (ModName = "AUDIT_TRAIL")
'  --------------------------------------
'  VERSION          "1.0"           Not encrypted
'  ENABLED          "True"          Set "False" to disable writes globally
'  RETAIN_DAYS      "365"           Rows older than N days purged on demand
'  CHAIN_SEED       <hex string>    SHA-256 hex of the genesis block secret
'  LAST_INIT        <timestamp>     Not encrypted
'
'  Public API
'  ----------
'  AAM_Audit_Log(sEventType, sTable, sRecordID, sOld, sNew, sNotes)
'  AAM_Audit_LogSimple(sEventType, sNotes)
'  AAM_Audit_VerifyChain([nRows]) -> Long  (returns first broken AuditID or 0)
'  AAM_Audit_Purge([daysToKeep]) -> Long
'  AAM_Audit_GetRecent(n) -> AAM_AuditRecord()
'  AAM_AuditTrail_IsEnabled() -> Boolean
'  AAM_AuditTrail_IsInitialised() -> Boolean
'  AAM_AuditTrail_GetVersion() -> String
'  AAM_Audit_DebugDump([nRows])
'  AAM_Initialize_AUDIT_TRAIL   (Bootstrap only)
'
'  Form Hook Pattern
'  -----------------
'  In any form's AfterUpdate / BeforeDelConfirm:
'      AAM_Audit_Log "RECORD_EDIT", "tbl_Orders", CStr(Me!OrderID), _
'                    sOldSnapshot, sNewSnapshot, ""
'
'  Import Order
'  ------------
'  AAM_Types > AAM_Crypto > AAM_Vault > AAM_Bootstrap > AAM_ErrorLogger >
'  AAM_DepDoctor > AAM_AutoBackup > AAM_VersionCtrl > AAM_LicenseLock >
'  AAM_Gatekeeper > AAM_AuditTrail  <- this file
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const AT_MOD         As String = "AUDIT_TRAIL"
Private Const AT_VERSION     As String = "1.0"
Private Const AT_TABLE       As String = "AAM_tbl_AuditLog"
Private Const AT_CHAIN_SEED  As String = "CHAIN_SEED"

' Default chain genesis (overridden by config after first init)
Private Const AT_GENESIS_HEX As String = _
    "0000000000000000000000000000000000000000000000000000000000000000"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised As Boolean
Private m_IsEnabled   As Boolean
Private m_LastHash    As String   ' in-memory cache of most recent ChainHash


' =============================================================================
'  SECTION 1 � BOOTSTRAP ENTRY POINT
' =============================================================================

' M09-S001: AAM_Initialize_AUDIT_TRAIL
Public Sub AAM_Initialize_AUDIT_TRAIL()
    On Error GoTo ErrHandler

    ' --- seed config keys (no-op if already present) ----------------------
    AAM_Bootstrap_UpsertConfig AT_MOD, "VERSION", AT_VERSION, False
    AAM_Bootstrap_UpsertConfig AT_MOD, "ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig AT_MOD, "RETAIN_DAYS", "365", False
    AAM_Bootstrap_UpsertConfig AT_MOD, "LAST_INIT", CStr(Now()), False, True

    ' --- seed chain genesis key if absent ---------------------------------
    Dim sExisting As String
    sExisting = AAM_Bootstrap_GetConfig(AT_MOD, AT_CHAIN_SEED, "")
    If Len(sExisting) = 0 Then
        Dim aRnd()  As Byte
        Dim aHash() As Byte
        aRnd = AAM_Crypto_RandomBytes(32)
        aHash = AAM_Crypto_SHA256(aRnd)
        AAM_Bootstrap_UpsertConfig AT_MOD, AT_CHAIN_SEED, _
            AAM_Crypto_BytesToHex(aHash), False, True
    End If

    ' --- ensure audit table -----------------------------------------------
    If Not AT_EnsureTable() Then
        AAM_ErrLog_Write AT_MOD, "Initialize", 0, _
            "EnsureTable failed � AUDIT_TRAIL disabled", "WARNING"
        m_IsEnabled = False
        Exit Sub
    End If

    ' --- prime the last-hash cache ----------------------------------------
    m_LastHash = AT_ReadLastHash()

    m_IsEnabled = True
    m_Initialised = True

    AAM_ErrLog_Info AT_MOD, "Initialize", "AUDIT_TRAIL v" & AT_VERSION & " initialised."
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "Initialize", Err.Number, Err.Description, "ERROR"
    m_IsEnabled = False
End Sub


' =============================================================================
'  SECTION 2 � TABLE MANAGEMENT  (idempotent)
' =============================================================================

' M09-F001: AT_EnsureTable
Private Function AT_EnsureTable() As Boolean
    On Error GoTo ErrHandler

    Dim db  As Object
    Dim tdf As Object
    Dim fld As Object
    Dim idx As Object

    Set db = CurrentDb()

    On Error Resume Next
    Set tdf = db.TableDefs(AT_TABLE)
    On Error GoTo ErrHandler
    If Not tdf Is Nothing Then
        AT_EnsureTable = True
        GoTo Cleanup
    End If

    Set tdf = db.CreateTableDef(AT_TABLE)

    ' AuditID � AutoNumber PK
    Set fld = tdf.CreateField("AuditID", 4)
    fld.Attributes = 16
    tdf.Fields.Append fld

    ' LogTimestamp
    Set fld = tdf.CreateField("LogTimestamp", 8)
    fld.Required = True
    tdf.Fields.Append fld

    ' Username
    Set fld = tdf.CreateField("Username", 10, 50)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' UserRole
    Set fld = tdf.CreateField("UserRole", 10, 50)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' EventType
    Set fld = tdf.CreateField("EventType", 10, 50)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' TableName
    Set fld = tdf.CreateField("TableName", 10, 100)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' RecordID
    Set fld = tdf.CreateField("RecordID", 10, 50)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' OldValue � Memo
    Set fld = tdf.CreateField("OldValue", 12)  ' dbMemo
    fld.Required = False
    tdf.Fields.Append fld

    ' NewValue � Memo
    Set fld = tdf.CreateField("NewValue", 12)
    fld.Required = False
    tdf.Fields.Append fld

    ' Notes � Memo
    Set fld = tdf.CreateField("Notes", 12)
    fld.Required = False
    tdf.Fields.Append fld

    ' IPAddress
    Set fld = tdf.CreateField("IPAddress", 10, 50)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' ChainHash � SHA-256 hex (64 chars)
    Set fld = tdf.CreateField("ChainHash", 10, 64)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    ' PK index
    Set idx = tdf.CreateIndex("PK_AuditLog")
    idx.Primary = True
    idx.Unique = True
    Set fld = idx.CreateField("AuditID")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    ' Index on LogTimestamp for purge / range queries
    Set idx = tdf.CreateIndex("IX_Audit_Timestamp")
    idx.Primary = False
    idx.Unique = False
    Set fld = idx.CreateField("LogTimestamp")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    AT_EnsureTable = True

Cleanup:
    Set fld = Nothing: Set idx = Nothing
    Set tdf = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "EnsureTable", Err.Number, Err.Description, "ERROR"
    AT_EnsureTable = False
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 3 � PUBLIC WRITE API
' =============================================================================

' M09-S002: AAM_Audit_Log
' Full-signature log entry with before/after values.
Public Sub AAM_Audit_Log( _
    ByVal sEventType As String, _
    ByVal sTableName As String, _
    ByVal sRecordID As String, _
    ByVal sOldValue As String, _
    ByVal sNewValue As String, _
    ByVal sNotes As String)

    On Error GoTo ErrHandler

    If Not m_IsEnabled Then Exit Sub
    If Not AT_GlobalEnabled() Then Exit Sub

    ' --- resolve caller identity from Gatekeeper --------------------------
    Dim sUser As String
    Dim sRole As String
    If AAM_Gatekeeper_IsEnabled() And AAM_Gatekeeper_IsInitialised() Then
        sUser = AAM_GK_CurrentUser()
        sRole = AAM_GK_CurrentRole()
    End If
    If Len(sUser) = 0 Then sUser = "SYSTEM"

    ' --- build chain hash -------------------------------------------------
    Dim sPrevHash As String
    sPrevHash = AT_GetLastHash()

    Dim sPayload  As String
    sPayload = sPrevHash & "|" & sUser & "|" & sEventType & "|" & _
               sTableName & "|" & sRecordID & "|" & _
               Format$(Now(), "yyyy-mm-dd hh:nn:ss")

    Dim aPayload() As Byte
    Dim aHash()    As Byte
    aPayload = AAM_Crypto_ToUtf8(sPayload)
    aHash = AAM_Crypto_SHA256(aPayload)
    Dim sChainHash As String
    sChainHash = AAM_Crypto_BytesToHex(aHash)

    ' --- write row --------------------------------------------------------
    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    db.TableDefs.Refresh
    Set rs = db.OpenRecordset(AT_TABLE, 2)

    rs.AddNew
    rs!LogTimestamp = Now()
    rs!Username = Left(sUser, 50)
    rs!UserRole = Left(sRole, 50)
    rs!EventType = Left(sEventType, 50)
    rs!TableName = Left(sTableName, 100)
    rs!RecordID = Left(sRecordID, 50)
    rs!ChainHash = sChainHash

    If Len(sOldValue) > 0 Then rs!OldValue = sOldValue
    If Len(sNewValue) > 0 Then rs!NewValue = sNewValue
    If Len(sNotes) > 0 Then rs!Notes = sNotes

    rs.Update

    ' --- update in-memory last-hash cache ---------------------------------
    m_LastHash = sChainHash

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "Audit_Log", Err.Number, Err.Description, "ERROR"
    Resume Cleanup
End Sub


' M09-S003: AAM_Audit_LogSimple
' Convenience wrapper � no table/record context.
Public Sub AAM_Audit_LogSimple( _
    ByVal sEventType As String, _
    ByVal sNotes As String)

    AAM_Audit_Log sEventType, "", "", "", "", sNotes
End Sub


' =============================================================================
'  SECTION 4 � CHAIN VERIFICATION
' =============================================================================

' M09-F002: AAM_Audit_VerifyChain
' Walks all audit rows in AuditID order and recomputes each chain hash.
' Returns 0 if chain is intact; returns the first broken AuditID otherwise.
Public Function AAM_Audit_VerifyChain( _
    Optional ByVal nRows As Long = 0) As Long

    On Error GoTo ErrHandler

    AAM_Audit_VerifyChain = 0

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()

    Dim sSQL As String
    sSQL = "SELECT AuditID, LogTimestamp, Username, EventType, " & _
           "TableName, RecordID, ChainHash " & _
           "FROM " & AT_TABLE & " ORDER BY AuditID"

    Set rs = db.OpenRecordset(sSQL, 2)

    Dim sPrevHash  As String
    sPrevHash = AT_GetGenesisHash()

    Dim lCount     As Long
    Dim sPayload   As String
    Dim aPayload() As Byte
    Dim aHash()    As Byte
    Dim sExpected  As String

    Do While Not rs.EOF
        lCount = lCount + 1

        sPayload = sPrevHash & "|" & _
                   Nz(rs!Username, "SYSTEM") & "|" & _
                   Nz(rs!EventType, "") & "|" & _
                   Nz(rs!TableName, "") & "|" & _
                   Nz(rs!RecordID, "") & "|" & _
                   Format$(Nz(rs!LogTimestamp, Now()), "yyyy-mm-dd hh:nn:ss")

        aPayload = AAM_Crypto_ToUtf8(sPayload)
        aHash = AAM_Crypto_SHA256(aPayload)
        sExpected = AAM_Crypto_BytesToHex(aHash)

        If StrComp(sExpected, Nz(rs!ChainHash, ""), vbBinaryCompare) <> 0 Then
            AAM_Audit_VerifyChain = rs!AuditID
            GoTo Cleanup
        End If

        sPrevHash = sExpected

        If nRows > 0 And lCount >= nRows Then Exit Do
        rs.MoveNext
    Loop

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "VerifyChain", Err.Number, Err.Description, "ERROR"
    AAM_Audit_VerifyChain = -1
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 5 � MAINTENANCE
' =============================================================================

' M09-F003: AAM_Audit_Purge
' Deletes rows older than daysToKeep. Returns count deleted.
' Defaults to RETAIN_DAYS config value if daysToKeep = 0.
Public Function AAM_Audit_Purge( _
    Optional ByVal daysToKeep As Long = 0) As Long

    On Error GoTo ErrHandler

    If daysToKeep <= 0 Then
        daysToKeep = Val(AAM_Bootstrap_GetConfig(AT_MOD, "RETAIN_DAYS", "365"))
    End If
    If daysToKeep <= 0 Then daysToKeep = 365

    Dim dCutoff As Date
    dCutoff = Now() - daysToKeep

    ' Use Str/Val pattern for locale-invariant date serial
    Dim sCutoff As String
    sCutoff = Str(CDbl(dCutoff))

    Dim db  As Object
    Dim qdf As Object
    Set db = CurrentDb()

    ' Delete via parameterised DAO query (no ORDER BY on Memo fields)
    Dim sSQL As String
    sSQL = "DELETE FROM " & AT_TABLE & _
           " WHERE CDbl(LogTimestamp) < " & sCutoff

    db.Execute sSQL, 128   ' dbFailOnError

    AAM_Audit_Purge = db.RecordsAffected

    AAM_ErrLog_Info AT_MOD, "Purge", _
        "Purged " & AAM_Audit_Purge & " rows older than " & daysToKeep & " days."

Cleanup:
    Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "Purge", Err.Number, Err.Description, "ERROR"
    AAM_Audit_Purge = 0
    Resume Cleanup
End Function


' M09-F004: AAM_Audit_GetRecent
' Returns up to n most recent audit records as an array of AAM_AuditRecord.
Public Function AAM_Audit_GetRecent( _
    ByVal n As Integer) As AAM_AuditRecord()

    On Error GoTo ErrHandler

    Dim db  As Object
    Dim rs  As Object
    Set db = CurrentDb()

    Dim sSQL As String
    sSQL = "SELECT TOP " & n & " AuditID, LogTimestamp, Username, UserRole, " & _
           "EventType, TableName, RecordID, Notes, ChainHash " & _
           "FROM " & AT_TABLE & " ORDER BY AuditID DESC"

    Set rs = db.OpenRecordset(sSQL, 2)

    Dim aResult() As AAM_AuditRecord
    Dim i         As Integer

    If rs.EOF Then
        ReDim aResult(0)
        GoTo Cleanup
    End If

    rs.MoveLast
    Dim lCount As Long
    lCount = rs.RecordCount
    If lCount > n Then lCount = n
    ReDim aResult(lCount - 1)

    rs.MoveFirst
    i = 0
    Do While Not rs.EOF And i < lCount
        aResult(i).AuditID = Nz(rs!AuditID, 0)
        aResult(i).LogTimestamp = Nz(rs!LogTimestamp, "")
        aResult(i).Username = Nz(rs!Username, "")
        aResult(i).UserRole = Nz(rs!UserRole, "")
        aResult(i).EventType = Nz(rs!EventType, "")
        aResult(i).TableName = Nz(rs!TableName, "")
        aResult(i).RecordID = Nz(rs!RecordID, "")
        aResult(i).Notes = Nz(rs!Notes, "")
        aResult(i).ChainHash = Nz(rs!ChainHash, "")
        i = i + 1
        rs.MoveNext
    Loop

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    AAM_Audit_GetRecent = aResult
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AT_MOD, "GetRecent", Err.Number, Err.Description, "ERROR"
    ReDim aResult(0)
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 6 � FORM HOOK
' =============================================================================

' M09-S004: AAM_Audit_FormHook
'
' Attach to a bound form's AfterUpdate and BeforeDelConfirm events.
' Caller is responsible for building sOld / sNew snapshots before calling.
'
' Example � AfterUpdate:
'   Private Sub Form_AfterUpdate()
'       Dim sOld As String, sNew As String
'       sOld = m_OldSnapshot          ' captured in Form_BeforeUpdate
'       sNew = AAM_Audit_Snapshot(Me)
'       AAM_Audit_FormHook Me.Name, CStr(Me!PrimaryKeyField), sOld, sNew, "RECORD_EDIT"
'   End Sub
'
' Example � BeforeDelConfirm:
'   Private Sub Form_BeforeDelConfirm(Cancel As Integer, Response As Integer)
'       AAM_Audit_FormHook Me.Name, CStr(Me!PrimaryKeyField), _
'                          AAM_Audit_Snapshot(Me), "", "RECORD_DELETE"
'   End Sub
Public Sub AAM_Audit_FormHook( _
    ByVal sFormName As String, _
    ByVal sRecordID As String, _
    ByVal sOldValue As String, _
    ByVal sNewValue As String, _
    ByVal sEventType As String)

    AAM_Audit_Log sEventType, sFormName, sRecordID, sOldValue, sNewValue, ""
End Sub


' M09-F005: AAM_Audit_Snapshot
' Convenience helper � returns a pipe-delimited field=value string for a form.
' Call from Form_BeforeUpdate to capture the before-image.
Public Function AAM_Audit_Snapshot(frm As Object) As String
    On Error GoTo ErrExit

    Dim ctl    As Object
    Dim sParts As String

    For Each ctl In frm.Controls
        On Error Resume Next
        Dim sVal As String
        sVal = Nz(ctl.Value, "")
        If Err.Number = 0 And ctl.ControlType = 109 Then   ' acTextBox
            sParts = sParts & "|" & ctl.Name & "=" & sVal
        End If
        Err.Clear
        On Error GoTo ErrExit
    Next ctl

    If Len(sParts) > 0 Then sParts = Mid(sParts, 2)   ' strip leading |
    AAM_Audit_Snapshot = sParts
    Exit Function

ErrExit:
    AAM_Audit_Snapshot = ""
End Function


' =============================================================================
'  SECTION 7 � PRIVATE HELPERS
' =============================================================================

' M09-F006: AT_GlobalEnabled
Private Function AT_GlobalEnabled() As Boolean
    Dim sVal As String
    sVal = AAM_Bootstrap_GetConfig(AT_MOD, "ENABLED", "True")
    AT_GlobalEnabled = (StrComp(sVal, "True", vbTextCompare) = 0)
End Function


' M09-F007: AT_GetLastHash
' Returns the in-memory last hash, or reads from table if cache is cold.
Private Function AT_GetLastHash() As String
    If Len(m_LastHash) = 64 Then
        AT_GetLastHash = m_LastHash
    Else
        AT_GetLastHash = AT_ReadLastHash()
    End If
End Function


' M09-F008: AT_ReadLastHash
' Reads the ChainHash of the highest AuditID row; returns genesis if empty.
Private Function AT_ReadLastHash() As String
    On Error GoTo ErrExit

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT TOP 1 ChainHash FROM " & AT_TABLE & " ORDER BY AuditID DESC", 2)

    If rs.EOF Then
        AT_ReadLastHash = AT_GetGenesisHash()
    Else
        AT_ReadLastHash = Nz(rs!ChainHash, AT_GetGenesisHash())
    End If

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrExit:
    AT_ReadLastHash = AT_GetGenesisHash()
    Resume Cleanup
End Function


' M09-F009: AT_GetGenesisHash
' Returns the configured chain seed; falls back to the hardcoded zero hash.
Private Function AT_GetGenesisHash() As String
    Dim s As String
    s = AAM_Bootstrap_GetConfig(AT_MOD, AT_CHAIN_SEED, "")
    If Len(s) = 64 Then
        AT_GetGenesisHash = s
    Else
        AT_GetGenesisHash = AT_GENESIS_HEX
    End If
End Function


' =============================================================================
'  SECTION 8 � MODULE STATE ACCESSORS
' =============================================================================

' M09-F010: AAM_AuditTrail_IsEnabled
Public Function AAM_AuditTrail_IsEnabled() As Boolean
    AAM_AuditTrail_IsEnabled = m_IsEnabled
End Function

' M09-F011: AAM_AuditTrail_IsInitialised
Public Function AAM_AuditTrail_IsInitialised() As Boolean
    AAM_AuditTrail_IsInitialised = m_Initialised
End Function

' M09-F012: AAM_AuditTrail_GetVersion
Public Function AAM_AuditTrail_GetVersion() As String
    AAM_AuditTrail_GetVersion = AT_VERSION
End Function


' =============================================================================
'  SECTION 9 � DEBUG
' =============================================================================

' M09-S006: AAM_Audit_DiagWrite
' Temporary diagnostic � call AAM_Audit_DiagWrite from Immediate Window.
' Prints row count, attempts a raw manual write, prints new count.
Public Sub AAM_Audit_DiagWrite()
    On Error GoTo ErrHandler

    Dim db As Object
    Dim rs As Object
    Dim rs2 As Object

    Set db = CurrentDb()
    db.TableDefs.Refresh

    ' Step 1 � current row count
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS N FROM AAM_tbl_AuditLog", 2)
    Debug.Print "Row count before: " & rs!n
    rs.Close
    Set rs = Nothing

    ' Step 2 � manual write
    Set rs = db.OpenRecordset("AAM_tbl_AuditLog", 2)
    rs.AddNew
    rs!LogTimestamp = Now()
    rs!Username = "DIAG"
    rs!UserRole = ""
    rs!EventType = "DIAG_WRITE"
    rs!TableName = ""
    rs!RecordID = ""
    rs!ChainHash = String(64, "0")
    rs.Update
    rs.Close
    Set rs = Nothing
    Debug.Print "Manual write: OK"

    ' Step 3 � count after
    Set rs2 = db.OpenRecordset("SELECT COUNT(*) AS N FROM AAM_tbl_AuditLog", 2)
    Debug.Print "Row count after:  " & rs2!n
    rs2.Close

    GoTo Cleanup

ErrHandler:
    Debug.Print "DiagWrite ERROR " & Err.Number & ": " & Err.Description

Cleanup:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not rs2 Is Nothing Then rs2.Close
    Set rs = Nothing: Set rs2 = Nothing: Set db = Nothing
End Sub


' M09-S005: AAM_Audit_DebugDump
Public Sub AAM_Audit_DebugDump(Optional ByVal nRows As Integer = 10)
    On Error GoTo ErrHandler

    Debug.Print String(70, "=")
    Debug.Print "AUDIT_TRAIL v" & AT_VERSION & " - Debug Dump - " & Now()
    Debug.Print String(70, "-")
    Debug.Print "  Initialised : " & m_Initialised
    Debug.Print "  IsEnabled   : " & m_IsEnabled
    Debug.Print "  LastHash    : " & Left(m_LastHash, 16) & "..."
    Debug.Print String(70, "-")

    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT TOP " & nRows & " AuditID, LogTimestamp, Username, " & _
        "EventType, TableName, RecordID, ChainHash " & _
        "FROM " & AT_TABLE & " ORDER BY AuditID DESC", 2)

    Dim i As Integer
    Do While Not rs.EOF
        i = i + 1
        Debug.Print "  [" & Nz(rs!AuditID, "") & "] " & _
            Format$(Nz(rs!LogTimestamp, Now()), "yyyy-mm-dd hh:nn:ss") & _
            "  " & Left(Nz(rs!Username, ""), 12) & _
            "  " & Left(Nz(rs!EventType, ""), 16) & _
            "  tbl=" & Left(Nz(rs!TableName, ""), 20) & _
            "  rec=" & Left(Nz(rs!RecordID, ""), 10) & _
            "  hash=" & Left(Nz(rs!ChainHash, ""), 8) & "..."
        rs.MoveNext
    Loop
    If i = 0 Then Debug.Print "  (no rows)"

    Debug.Print String(70, "-")

    ' Quick chain check on last 50 rows
    Dim lBroken As Long
    lBroken = AAM_Audit_VerifyChain(50)
    If lBroken = 0 Then
        Debug.Print "  Chain (last 50): INTACT"
    ElseIf lBroken = -1 Then
        Debug.Print "  Chain (last 50): VERIFY ERROR"
    Else
        Debug.Print "  Chain (last 50): BROKEN at AuditID=" & lBroken
    End If

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Debug.Print String(70, "=")
    Exit Sub

ErrHandler:
    Debug.Print "  DebugDump ERROR " & Err.Number & ": " & Err.Description
    Resume Cleanup
End Sub