Option Compare Binary
Option Explicit

' =============================================================================
'  AccessAdvancedMods (AAM) - Mod #8: Access Gatekeeper
'  File    : AAM_Gatekeeper.bas
'  Version : 1.0
'  Tier    : 2 - Professional
'  Depends : LICENSE_LOCK (Mod #7), AAM_Bootstrap, AAM_Vault, AAM_ErrorLogger
'  ModID   : GATEKEEPER
'
'  Purpose
'  -------
'  Login and session control for multi-user Access deployments.
'  - Owns AAM_tbl_Users (created and migrated here; Vault owns config tables).
'  - Stores credentials as PBKDF2-HMAC-SHA256 hashes via AAM_Vault (never plain).
'  - Session token held in memory only; never persisted.
'  - Lockout after N consecutive failures; auto-unlocks after M minutes.
'  - Role field available to downstream mods (AUDIT_TRAIL, EXPORT_MASTER, etc.).
'  - Bootstrap calls AAM_Initialize_GATEKEEPER; no other caller should.
'
'  AAM_tbl_Users Schema
'  --------------------
'  UserID       AutoNumber  PK
'  Username     Text(50)    Unique, AllowZeroLength = False
'  PasswordHash Text(255)   PBKDF2 output (hex), AllowZeroLength = False
'  Role         Text(50)    e.g. "ADMIN", "USER"
'  IsActive     Boolean     False = account disabled
'  FailCount    Integer     Consecutive failed logins since last success
'  LockedUntil  DateTime    Null = not locked; future = locked until then
'  LastLogin    DateTime    Null = never
'  CreatedOn    DateTime    Set on AddNew only
'
'  Config Keys (ModName = "GATEKEEPER")
'  -------------------------------------
'  VERSION          "1.0"       Not encrypted
'  MAX_FAIL         "5"         Lockout threshold
'  LOCKOUT_MINUTES  "15"        Auto-unlock window
'  REQUIRE_LOGIN    "True"      False = bypass (dev/test only)
'  LAST_INIT        <timestamp> Not encrypted
'
'  Public API
'  ----------
'  AAM_GK_Login(sUsername, sPassword) -> Boolean
'  AAM_GK_Logout()
'  AAM_GK_IsAuthenticated()           -> Boolean
'  AAM_GK_CurrentUser()               -> String
'  AAM_GK_CurrentRole()               -> String
'  AAM_GK_AddUser(sUsername, sPassword, sRole) -> Boolean
'  AAM_GK_SetPassword(sUsername, sNewPassword) -> Boolean
'  AAM_GK_SetActive(sUsername, bActive)        -> Boolean
'  AAM_GK_UnlockUser(sUsername)               -> Boolean
'  AAM_GK_RequireAuth()  [call from form Open; closes form + shows login if not authed]
'  AAM_Gatekeeper_IsEnabled()  -> Boolean
'  AAM_Initialize_GATEKEEPER   (Bootstrap only)
'
'  Startup / Form Wiring
'  ----------------------
'  1. Wire AAM_Bootstrap_Run in AutoExec or first form.
'  2. Set startup form to AAM_frm_Login (or call AAM_GK_RequireAuth from
'     your main form's Form_Open before any other logic).
'  3. AAM_frm_Login is a VBA-only modal; no Access form object required —
'     use DoCmd.OpenForm "AAM_frm_Login" if you create one, or call
'     AAM_GK_Login directly from your own login form using the hook below.
'
'  Import Order
'  ------------
'  AAM_Types > AAM_Crypto > AAM_Vault > AAM_Bootstrap > AAM_ErrorLogger >
'  AAM_DepDoctor > AAM_AutoBackup > AAM_VersionCtrl > [AAM_LicenseLock] >
'  AAM_Gatekeeper  <- this file
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const GK_MOD         As String = "GATEKEEPER"
Private Const GK_VERSION     As String = "1.0"
Private Const GK_USERS_TABLE As String = "AAM_tbl_Users"

' Default config values — seed-only; user can override via WriteConfig
Private Const GK_PBKDF2_ITER As Long = 100000
Private Const GK_PBKDF2_LEN  As Long = 32
Private Const GK_SALT_LEN    As Long = 16


' ---------------------------------------------------------------------------
'  MODULE-LEVEL SESSION STATE  (memory only — never written to any table)
' ---------------------------------------------------------------------------
Private m_Initialised    As Boolean
Private m_IsEnabled      As Boolean
Private m_Authenticated  As Boolean
Private m_CurrentUser    As String
Private m_CurrentRole    As String
Private m_SessionToken   As String   ' CSPRNG-generated; held in RAM only
Private m_LoginTime      As Date


' =============================================================================
'  SECTION 1 — BOOTSTRAP ENTRY POINT
' =============================================================================

' M08-S001: AAM_Initialize_GATEKEEPER
Public Sub AAM_Initialize_GATEKEEPER()
    On Error GoTo ErrHandler

    ' --- seed config keys (no-op if already present) ----------------------
    AAM_Bootstrap_UpsertConfig GK_MOD, "VERSION", GK_VERSION, False
    AAM_Bootstrap_UpsertConfig GK_MOD, "MAX_FAIL", "5", False
    AAM_Bootstrap_UpsertConfig GK_MOD, "LOCKOUT_MINUTES", "15", False
    AAM_Bootstrap_UpsertConfig GK_MOD, "REQUIRE_LOGIN", "True", False
    AAM_Bootstrap_UpsertConfig GK_MOD, "LAST_INIT", CStr(Now()), False, True

    ' --- ensure users table -----------------------------------------------
    If Not GK_EnsureUsersTable() Then
        AAM_ErrLog_Write GK_MOD, "Initialize", 0, "EnsureUsersTable failed — GATEKEEPER disabled", "WARNING"
        m_IsEnabled = False
        Exit Sub
    End If

    ' --- seed default ADMIN if table is empty -----------------------------
    GK_SeedDefaultAdmin

    m_IsEnabled = True
    m_Initialised = True

    AAM_ErrLog_Info GK_MOD, "Initialize", "GATEKEEPER v" & GK_VERSION & " initialised."
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "Initialize", Err.Number, Err.Description, "ERROR"
    m_IsEnabled = False
End Sub


' =============================================================================
'  SECTION 2 — TABLE MANAGEMENT  (idempotent)
' =============================================================================

' M08-F001: GK_EnsureUsersTable
Private Function GK_EnsureUsersTable() As Boolean
    On Error GoTo ErrHandler

    Dim db  As Object
    Dim tdf As Object
    Dim fld As Object
    Dim idx As Object

    Set db = CurrentDb()

    ' --- already exists? --------------------------------------------------
    On Error Resume Next
    Set tdf = db.TableDefs(GK_USERS_TABLE)
    On Error GoTo ErrHandler
    If Not tdf Is Nothing Then
        GK_EnsureUsersTable = True
        GoTo Cleanup
    End If

    ' --- create table -----------------------------------------------------
    Set tdf = db.CreateTableDef(GK_USERS_TABLE)

    ' UserID — AutoNumber PK
    Set fld = tdf.CreateField("UserID", 4)   ' dbLong
    fld.Attributes = 16                       ' dbAutoIncrField
    tdf.Fields.Append fld

    ' Username — Text 50, required
    Set fld = tdf.CreateField("Username", 10, 50)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' PasswordHash — Text 255
    Set fld = tdf.CreateField("PasswordHash", 10, 255)
    fld.Required = True
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' Role — Text 50
    Set fld = tdf.CreateField("Role", 10, 50)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' IsActive — Boolean
    Set fld = tdf.CreateField("IsActive", 1)  ' dbBoolean
    tdf.Fields.Append fld

    ' FailCount — Integer
    Set fld = tdf.CreateField("FailCount", 3)  ' dbInteger
    tdf.Fields.Append fld

    ' LockedUntil — DateTime (nullable)
    Set fld = tdf.CreateField("LockedUntil", 8)  ' dbDate
    fld.Required = False
    tdf.Fields.Append fld

    ' LastLogin — DateTime (nullable)
    Set fld = tdf.CreateField("LastLogin", 8)
    fld.Required = False
    tdf.Fields.Append fld

    ' CreatedOn — DateTime
    Set fld = tdf.CreateField("CreatedOn", 8)
    fld.Required = False
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    ' PK index
    Set idx = tdf.CreateIndex("PK_Users")
    idx.Primary = True
    idx.Unique = True
    Set fld = idx.CreateField("UserID")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    ' Unique index on Username
    Set idx = tdf.CreateIndex("IX_Users_Username")
    idx.Primary = False
    idx.Unique = True
    Set fld = idx.CreateField("Username")
    idx.Fields.Append fld
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    GK_EnsureUsersTable = True

Cleanup:
    Set fld = Nothing: Set idx = Nothing
    Set tdf = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "EnsureUsersTable", Err.Number, Err.Description, "ERROR"
    GK_EnsureUsersTable = False
    Resume Cleanup
End Function


' M08-S002: GK_SeedDefaultAdmin
' Seeds a default ADMIN account only when the table is empty.
' Password = "Admin@AAM1" — deployer MUST change this on first login.
Private Sub GK_SeedDefaultAdmin()
    On Error GoTo ErrHandler

    Dim db As Object
    Dim rs As Object

    Set db = CurrentDb()
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS N FROM " & GK_USERS_TABLE, 2)

    If rs!n > 0 Then GoTo Cleanup  ' users already exist — do nothing

    rs.Close
    Set rs = Nothing

    ' Add default admin
    Dim bOK As Boolean
    bOK = AAM_GK_AddUser("admin", "Admin@AAM1", "ADMIN")

    If bOK Then
        AAM_ErrLog_Info GK_MOD, "SeedDefaultAdmin", _
            "Default ADMIN seeded. CHANGE THIS PASSWORD IMMEDIATELY."
    End If

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Sub

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "SeedDefaultAdmin", Err.Number, Err.Description, "WARNING"
    Resume Cleanup
End Sub


' =============================================================================
'  SECTION 3 — AUTHENTICATION ENGINE
' =============================================================================

' M08-F002: AAM_GK_Login
' Authenticates a user. Returns True on success.
' On failure increments FailCount and locks if threshold reached.
Public Function AAM_GK_Login(sUsername As String, sPassword As String) As Boolean
    On Error GoTo ErrHandler

    If Not m_IsEnabled Then
        AAM_GK_Login = GK_BypassAllowed()
        Exit Function
    End If

    Dim db As Object
    Dim rs As Object

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & GK_USERS_TABLE & _
        " WHERE Username='" & GK_SafeStr(sUsername) & "'", 2, 512)

    ' --- user not found ---------------------------------------------------
    If rs.EOF Then
        AAM_ErrLog_Info GK_MOD, "Login", "Unknown user: " & sUsername
        AAM_GK_Login = False
        GoTo Cleanup
    End If

    ' --- account disabled -------------------------------------------------
    If Not CBool(Nz(rs!IsActive, False)) Then
        AAM_ErrLog_Info GK_MOD, "Login", "Disabled account: " & sUsername
        AAM_GK_Login = False
        GoTo Cleanup
    End If

    ' --- locked out -------------------------------------------------------
    Dim dLockedUntil As Variant
    dLockedUntil = rs!LockedUntil
    If Not IsNull(dLockedUntil) Then
        If CDate(dLockedUntil) > Now() Then
            AAM_ErrLog_Info GK_MOD, "Login", _
                "Account locked until " & CStr(dLockedUntil) & ": " & sUsername
            AAM_GK_Login = False
            GoTo Cleanup
        End If
    End If

    ' --- verify password --------------------------------------------------
    Dim sStored As String
    sStored = Nz(rs!PasswordHash, "")

    If Not GK_VerifyPassword(sPassword, sStored) Then
        ' increment fail count, lock if threshold hit
        Dim iMax  As Integer: iMax = CInt(AAM_Bootstrap_GetConfig(GK_MOD, "MAX_FAIL", "5"))
        Dim iMins As Integer: iMins = CInt(AAM_Bootstrap_GetConfig(GK_MOD, "LOCKOUT_MINUTES", "15"))
        Dim iNew  As Integer: iNew = CInt(Nz(rs!FailCount, 0)) + 1

        rs.Edit
        rs!FailCount = iNew
        If iNew >= iMax Then
            rs!LockedUntil = Now() + (iMins / 1440)
            AAM_ErrLog_Info GK_MOD, "Login", _
                "Account locked (" & iNew & " failures): " & sUsername
        End If
        rs.Update

        AAM_ErrLog_Info GK_MOD, "Login", _
            "Bad password for " & sUsername & " (attempt " & iNew & ")"
        AAM_GK_Login = False
        GoTo Cleanup
    End If

    ' --- success ----------------------------------------------------------
    rs.Edit
    rs!FailCount = 0
    rs!LockedUntil = Null
    rs!LastLogin = Now()
    rs.Update

    m_Authenticated = True
    m_CurrentUser = Nz(rs!Username, "")
    m_CurrentRole = Nz(rs!Role, "USER")
    m_SessionToken = GK_GenerateToken()
    m_LoginTime = Now()

    AAM_ErrLog_Info GK_MOD, "Login", "Authenticated: " & m_CurrentUser & " [" & m_CurrentRole & "]"
    AAM_GK_Login = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "Login", Err.Number, Err.Description, "ERROR"
    AAM_GK_Login = False
    Resume Cleanup
End Function


' M08-S003: AAM_GK_Logout
Public Sub AAM_GK_Logout()
    On Error Resume Next
    AAM_ErrLog_Info GK_MOD, "Logout", "User logged out: " & m_CurrentUser
    m_Authenticated = False
    m_CurrentUser = ""
    m_CurrentRole = ""
    m_SessionToken = ""
    m_LoginTime = 0
End Sub


' =============================================================================
'  SECTION 4 — SESSION STATE ACCESSORS
' =============================================================================

' M08-F003: AAM_GK_IsAuthenticated
Public Function AAM_GK_IsAuthenticated() As Boolean
    If Not m_IsEnabled Then
        AAM_GK_IsAuthenticated = GK_BypassAllowed()
    Else
        AAM_GK_IsAuthenticated = m_Authenticated And Len(m_SessionToken) > 0
    End If
End Function

' M08-F004: AAM_GK_CurrentUser
Public Function AAM_GK_CurrentUser() As String
    AAM_GK_CurrentUser = m_CurrentUser
End Function

' M08-F005: AAM_GK_CurrentRole
Public Function AAM_GK_CurrentRole() As String
    AAM_GK_CurrentRole = m_CurrentRole
End Function


' =============================================================================
'  SECTION 5 — USER MANAGEMENT
' =============================================================================

' M08-F006: AAM_GK_AddUser
' Creates a new user. Password is hashed before storage.
' Returns False if username already exists or any error occurs.
Public Function AAM_GK_AddUser(sUsername As String, _
                                sPassword As String, _
                                sRole As String) As Boolean
    On Error GoTo ErrHandler

    If Len(Trim(sUsername)) = 0 Or Len(sPassword) = 0 Then
        AAM_GK_AddUser = False
        Exit Function
    End If

    Dim db As Object
    Dim rs As Object

    Set db = CurrentDb()

    ' check duplicate
    Set rs = db.OpenRecordset( _
        "SELECT UserID FROM " & GK_USERS_TABLE & _
        " WHERE Username='" & GK_SafeStr(sUsername) & "'", 2)
    If Not rs.EOF Then
        AAM_ErrLog_Info GK_MOD, "AddUser", "Duplicate username: " & sUsername
        AAM_GK_AddUser = False
        GoTo Cleanup
    End If
    rs.Close
    Set rs = Nothing

    ' insert
    Set rs = db.OpenRecordset(GK_USERS_TABLE, 2, 512)
    rs.AddNew
    rs!Username = Left(Trim(sUsername), 50)
    rs!PasswordHash = GK_HashPassword(sPassword)
    rs!Role = Left(Trim(sRole), 50)
    rs!IsActive = -1       ' ACE Boolean True
    rs!FailCount = 0
    rs!CreatedOn = Now()
    rs.Update

    AAM_ErrLog_Info GK_MOD, "AddUser", "User created: " & sUsername & " [" & sRole & "]"
    AAM_GK_AddUser = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "AddUser", Err.Number, Err.Description, "ERROR"
    AAM_GK_AddUser = False
    Resume Cleanup
End Function


' M08-F007: AAM_GK_SetPassword
Public Function AAM_GK_SetPassword(sUsername As String, _
                                    sNewPassword As String) As Boolean
    On Error GoTo ErrHandler

    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & GK_USERS_TABLE & _
        " WHERE Username='" & GK_SafeStr(sUsername) & "'", 2, 512)

    If rs.EOF Then
        AAM_GK_SetPassword = False
        GoTo Cleanup
    End If

    rs.Edit
    rs!PasswordHash = GK_HashPassword(sNewPassword)
    rs!FailCount = 0
    rs!LockedUntil = Null
    rs.Update

    AAM_ErrLog_Info GK_MOD, "SetPassword", "Password changed: " & sUsername
    AAM_GK_SetPassword = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "SetPassword", Err.Number, Err.Description, "ERROR"
    AAM_GK_SetPassword = False
    Resume Cleanup
End Function


' M08-F008: AAM_GK_SetActive
Public Function AAM_GK_SetActive(sUsername As String, bActive As Boolean) As Boolean
    On Error GoTo ErrHandler

    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & GK_USERS_TABLE & _
        " WHERE Username='" & GK_SafeStr(sUsername) & "'", 2, 512)

    If rs.EOF Then
        AAM_GK_SetActive = False
        GoTo Cleanup
    End If

    rs.Edit
    rs!IsActive = IIf(bActive, -1, 0)   ' ACE Boolean: -1=True, 0=False
    rs.Update

    AAM_ErrLog_Info GK_MOD, "SetActive", sUsername & " -> IsActive=" & bActive
    AAM_GK_SetActive = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "SetActive", Err.Number, Err.Description, "ERROR"
    AAM_GK_SetActive = False
    Resume Cleanup
End Function


' M08-F009: AAM_GK_UnlockUser
Public Function AAM_GK_UnlockUser(sUsername As String) As Boolean
    On Error GoTo ErrHandler

    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object
    Set rs = db.OpenRecordset( _
        "SELECT * FROM " & GK_USERS_TABLE & _
        " WHERE Username='" & GK_SafeStr(sUsername) & "'", 2, 512)

    If rs.EOF Then
        AAM_GK_UnlockUser = False
        GoTo Cleanup
    End If

    rs.Edit
    rs!FailCount = 0
    rs!LockedUntil = Null
    rs.Update

    AAM_ErrLog_Info GK_MOD, "UnlockUser", "Unlocked: " & sUsername
    AAM_GK_UnlockUser = True

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write GK_MOD, "UnlockUser", Err.Number, Err.Description, "ERROR"
    AAM_GK_UnlockUser = False
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 6 — FORM HOOK
' =============================================================================

' M08-S004: AAM_GK_RequireAuth
' Call from your main form's Form_Open event (before any other logic).
' If the user is not authenticated, close the form and open the login form.
'
'   Private Sub Form_Open(Cancel As Integer)
'       AAM_GK_RequireAuth Me, Cancel
'       If Cancel Then Exit Sub
'       ' ... rest of Form_Open
'   End Sub
Public Sub AAM_GK_RequireAuth(frm As Object, ByRef Cancel As Integer)
    On Error Resume Next

    If AAM_GK_IsAuthenticated() Then Exit Sub

    Cancel = True
    DoCmd.Close acForm, frm.Name, acSaveNo

    ' Open the deployer's login form. Default name: "AAM_frm_Login".
    ' Change the constant below to match your form's actual name.
    Dim sLoginForm As String
    sLoginForm = AAM_Bootstrap_GetConfig(GK_MOD, "LOGIN_FORM", "AAM_frm_Login")

    DoCmd.OpenForm sLoginForm, , , , , acDialog
End Sub


' =============================================================================
'  SECTION 7 — PRIVATE HELPERS
' =============================================================================

' M08-F010: GK_HashPassword
' Returns a PBKDF2-HMAC-SHA256 derived key (hex string) via AAM_Crypto.
' A per-user salt is prepended to the stored hash: SALT_HEX:HASH_HEX
Private Function GK_HashPassword(sPassword As String) As String
    On Error GoTo ErrHandler

    ' All arrays must be named Byte() variables — PBKDF2 params are ByRef
    Dim aSalt()  As Byte
    Dim aPass()  As Byte
    Dim aKey()   As Byte

    aSalt = AAM_Crypto_RandomBytes(GK_SALT_LEN)
    aPass = AAM_Crypto_ToUtf8(sPassword)
    aKey = AAM_Crypto_PBKDF2_SHA256(aPass, aSalt, GK_PBKDF2_ITER, GK_PBKDF2_LEN)

    GK_HashPassword = AAM_Crypto_BytesToHex(aSalt) & ":" & AAM_Crypto_BytesToHex(aKey)
    Exit Function

ErrHandler:
    ' Fallback: SHA-256 only — flags itself so VerifyPassword routes correctly
    On Error Resume Next
    Dim aFB()   As Byte
    Dim aHash() As Byte
    aFB = AAM_Crypto_ToUtf8(sPassword)
    aHash = AAM_Crypto_SHA256(aFB)
    GK_HashPassword = "FALLBACK:" & AAM_Crypto_BytesToHex(aHash)
End Function


' M08-F011: GK_VerifyPassword
' Returns True if sPassword matches the stored hash (salt:hash format).
Private Function GK_VerifyPassword(sPassword As String, sStored As String) As Boolean
    On Error GoTo ErrExit

    If Len(sStored) = 0 Then
        GK_VerifyPassword = False
        Exit Function
    End If

    ' Fallback path (SHA-256 only — created when CSPRNG was unavailable)
    If Left(sStored, 9) = "FALLBACK:" Then
        Dim aFB()   As Byte
        Dim aFBH()  As Byte
        Dim sCheck  As String
        aFB = AAM_Crypto_ToUtf8(sPassword)
        aFBH = AAM_Crypto_SHA256(aFB)
        sCheck = "FALLBACK:" & AAM_Crypto_BytesToHex(aFBH)
        GK_VerifyPassword = (StrComp(sCheck, sStored, vbBinaryCompare) = 0)
        Exit Function
    End If

    ' Normal PBKDF2 path
    Dim aParts() As String
    aParts = Split(sStored, ":")
    If UBound(aParts) < 1 Then
        GK_VerifyPassword = False
        Exit Function
    End If

    ' All arrays named — PBKDF2 params are ByRef
    Dim aSalt()  As Byte
    Dim aPass()  As Byte
    Dim aKey()   As Byte

    aSalt = AAM_Crypto_HexToBytes(aParts(0))
    aPass = AAM_Crypto_ToUtf8(sPassword)
    aKey = AAM_Crypto_PBKDF2_SHA256(aPass, aSalt, GK_PBKDF2_ITER, GK_PBKDF2_LEN)

    GK_VerifyPassword = (StrComp(AAM_Crypto_BytesToHex(aKey), aParts(1), vbBinaryCompare) = 0)
    Exit Function

ErrExit:
    GK_VerifyPassword = False
End Function


' M08-F012: GK_GenerateToken
' Returns a 32-byte CSPRNG token as a hex string — stored in RAM only.
Private Function GK_GenerateToken() As String
    On Error Resume Next
    Dim aBytes() As Byte
    aBytes = AAM_Crypto_RandomBytes(32)
    GK_GenerateToken = AAM_Crypto_BytesToHex(aBytes)
    If Len(GK_GenerateToken) = 0 Then GK_GenerateToken = CStr(Now()) & CStr(Rnd())
End Function


' M08-F013: GK_BypassAllowed
' Returns True if REQUIRE_LOGIN = "False" (dev/test bypass).
Private Function GK_BypassAllowed() As Boolean
    Dim sReq As String
    sReq = AAM_Bootstrap_GetConfig(GK_MOD, "REQUIRE_LOGIN", "True")
    GK_BypassAllowed = (StrComp(sReq, "False", vbTextCompare) = 0)
End Function


' M08-F014: GK_SafeStr
' Escapes single quotes to prevent SQL injection in dynamic queries.
Private Function GK_SafeStr(s As String) As String
    GK_SafeStr = Replace(s, "'", "''")
End Function


' =============================================================================
'  SECTION 8 — MODULE STATE ACCESSORS
' =============================================================================

' M08-F017: AAM_Gatekeeper_IsEnabled
Public Function AAM_Gatekeeper_IsEnabled() As Boolean
    AAM_Gatekeeper_IsEnabled = m_IsEnabled
End Function

' M08-F018: AAM_Gatekeeper_IsInitialised
Public Function AAM_Gatekeeper_IsInitialised() As Boolean
    AAM_Gatekeeper_IsInitialised = m_Initialised
End Function

' M08-F019: AAM_Gatekeeper_GetVersion
Public Function AAM_Gatekeeper_GetVersion() As String
    AAM_Gatekeeper_GetVersion = GK_VERSION
End Function


' =============================================================================
'  SECTION 9 — DEBUG
' =============================================================================

' M08-S005: AAM_GK_DebugDump
' Prints current session state and user table summary to Immediate Window.
Public Sub AAM_GK_DebugDump()
    On Error GoTo ErrHandler

    Debug.Print String(60, "=")
    Debug.Print "GATEKEEPER v" & GK_VERSION & " - Debug Dump - " & Now()
    Debug.Print String(60, "-")
    Debug.Print "  Initialised  : " & m_Initialised
    Debug.Print "  IsEnabled    : " & m_IsEnabled
    Debug.Print "  Authenticated: " & m_Authenticated
    Debug.Print "  CurrentUser  : " & m_CurrentUser
    Debug.Print "  CurrentRole  : " & m_CurrentRole
    Debug.Print "  LoginTime    : " & IIf(m_LoginTime = 0, "(none)", CStr(m_LoginTime))
    Debug.Print "  Token Len    : " & Len(m_SessionToken)
    Debug.Print String(60, "-")

    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object
    Set rs = db.OpenRecordset( _
        "SELECT Username, Role, IsActive, FailCount, LockedUntil, LastLogin " & _
        "FROM " & GK_USERS_TABLE, 2)

    Debug.Print "  USERS:"
    Dim iCount   As Integer
    Dim sLine    As String
    Dim sLocked  As String
    Dim sLast    As String
    Do While Not rs.EOF
        iCount = iCount + 1
        If IsNull(rs!LockedUntil) Then sLocked = "No" Else sLocked = CStr(rs!LockedUntil)
        If IsNull(rs!LastLogin) Then sLast = "Never" Else sLast = CStr(rs!LastLogin)
        sLine = "  [" & iCount & "] " & Nz(rs!Username, "")
        sLine = sLine & "  Role=" & Nz(rs!Role, "")
        sLine = sLine & "  Active=" & IIf(IsNull(rs!IsActive), "Null", CStr(CBool(rs!IsActive)))
        sLine = sLine & "  Fails=" & Nz(rs!FailCount, 0)
        sLine = sLine & "  Locked=" & sLocked
        sLine = sLine & "  Last=" & sLast
        Debug.Print sLine
        rs.MoveNext
    Loop
    If iCount = 0 Then Debug.Print "  (no users)"

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Debug.Print String(60, "=")
    Exit Sub

ErrHandler:
    Debug.Print "  DebugDump ERROR " & Err.Number & ": " & Err.Description
    Resume Cleanup
End Sub