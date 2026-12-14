Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_Vault.bas  |  AccessAdvancedMods  |  Security Hub  |  Tier 1 - Core
'  Version : 1.7  (Seal A / Seal B tiering - PENDING VERIFICATION)
'
'  Changes from v1.6
'  -----------------
'  - FIX: AAM_Vault_MigrateSecrets opened its recordset with option 8, which
'    is dbAppendOnly, NOT dbSeeChanges (512). An append-only dynaset exposes
'    no existing rows, so the migration loop never executed and reported
'    scanned=0 on a database with encrypted rows present. Every migration run
'    since v1.4 was a silent no-op. Now opened with 512.
'  - SEAL TIERING. Sealed values now carry their tier in the value prefix:
'        "AAM2:"  Seal A - key = PBKDF2(code pepper, per-DB KDF_SALT)
'        "AAM3:"  Seal B - key = PBKDF2(code pepper + server fragment, KDF_SALT)
'    The tier travels with the value, so no schema change was needed and no
'    existing "AAM2:" value has to be re-sealed. IsEncrypted keeps its old
'    meaning (this value needs the Vault to read it).
'  - Seal A covers everything needed to REACH the license server: activation
'    token, install ID, license payload, KDF salt. Seal B covers only the AI
'    provider keys and the SMTP password - both of which need the network to
'    be useful anyway, so the offline penalty is close to zero.
'  - The server fragment is RAM-only and never written to disk. It is derived
'    server-side as HMAC-SHA256(master_secret, client_id) and handed in with
'    AAM_Vault_SetFragment at activation. A stolen .accdb is inert for Seal B.
'  - DEGRADE, NEVER HARD-FAIL. With no fragment in the session, Seal A reads
'    and writes work normally; Seal B reads return "" and Seal B writes are
'    refused (they never overwrite a good stored value with an empty one).
'    Callers distinguish "locked" from "not set" with AAM_Vault_LastSecretState
'    or check AAM_Vault_HasFragment before offering the feature.
'  - AAM_Vault_MigrateSecrets gained an A -> B re-seal pass for the Seal B
'    targets. Idempotent; defers silently and reports a count when no fragment
'    is present. Run once at first activation.
'  - New: AAM_Vault_SetFragment, AAM_Vault_ClearFragment, AAM_Vault_HasFragment,
'    AAM_Vault_SealTierOf, AAM_Vault_LastSecretState, AAM_Vault_SealBSelfTest.
'  - AAM_Encrypt and AAM_StoreSecret take an OPTIONAL sealTier argument that
'    defaults to Seal A, so every existing call site is unchanged.
'  - Vault performs no network I/O. Fetching the fragment belongs to the
'    License Lock / activation path, which calls AAM_Vault_SetFragment.
'
'  Changes from v1.5
'  -----------------
'  - ConfigValue is now created as Memo (Long Text). AES-sealed values are
'    larger than the plaintext and a signed license payload exceeds 255 chars,
'    which caused Error 3163 on Text(255). AAM_Vault_EnsureConfigValueMemo
'    widens the column in place on existing (pre-1.6) databases; data preserved.
'
'  Changes from v1.4
'  -----------------
'  - License tamper-evidence added. AAM_Vault_VerifyLicense checks an
'    HMAC-SHA256 tag ("|SIG=" field) over the license payload using a
'    dedicated license pepper, so editing TIER/EXPIRES/CLIENT in the stored
'    payload is detected. Honest limit: the verify key ships in the VBA, so
'    this resists casual tampering and config drift, not an expert who
'    extracts the key. True unforgeability is the server-side check in
'    License Lock (the phased plan).
'  - VERSION config key is now force-written so upgraded databases report the
'    running version (previously left at the old value).
'  - AAM_Vault_LicenseSelfTest added. Minting is done OUTSIDE the shipped
'    client by the vendor-only AAM_LicenseGen tool (delivered separately);
'    no public signing function ships in the client.
'
'  Changes from v1.3
'  -----------------
'  - Encryption upgraded from Base64+XOR to authenticated AES-256 via the
'    AAM_Crypto module (Encrypt-then-MAC: AES-256-CBC + HMAC-SHA256). The
'    key is derived with PBKDF2-HMAC-SHA256 over a hardcoded pepper plus a
'    per-DATABASE random salt (VAULT/KDF_SALT), so each deployment uses a
'    distinct key and cracking one file does not compromise another.
'  - New ciphertext is tagged with the prefix "AAM2:". AAM_Decrypt detects
'    this prefix and routes to AES; anything without it is decrypted by the
'    legacy XOR path, so existing stored secrets keep working.
'  - AAM_Vault_MigrateSecrets added: re-encrypts all legacy secrets forward
'    to the AES format. Run once per existing database.
'  - AAM_Vault_SelfTest added for Immediate-Window verification.
'  - Honest threat model: AES protects stored secrets against inspection and
'    cross-deployment reuse. It is NOT unbreakable against someone who has
'    both the database file and the VBA source (the pepper ships in code).
'    True secrecy for high-value provider keys comes from the server-side
'    proxy planned for the AI/Email engines; license forgery resistance comes
'    from the signed/served license in Stage 3 and License Lock.
'  - Requires AAM_Crypto.bas to be imported before this module.
'
'  Changes from v1.2
'  -----------------
'  - AAM_EnsureConfigTable: ConfigValue field AllowZeroLength explicitly set
'    to True. Vault creates this table first; if AllowZeroLength = False,
'    Bootstrap's UpsertConfig raises Error 3315 on any empty-string value
'    (e.g. DEPENDS_ON for root mods, BACKEND_PATH when unconfigured).
'  - AAM_EnsureErrorTable: AllowZeroLength = True added to ErrorDescription,
'    StackHint, ModName, FunctionName. StackTrace (Memo) and UserName
'    (Text 100) fields added so the table is migration-ready from first run.
'    ErrorLogger v1.1+ writes to all these fields and was failing with
'    Error 3315 / 3265 on databases where Vault created the table before
'    Bootstrap could apply its own schema.
'
'  Purpose
'  -------
'  Foundation encryption/decryption engine for ALL sensitive data stored in
'  AAM_tbl_FrameworkConfig. No other module may read or write encrypted
'  values without going through AAM_Encrypt / AAM_Decrypt.
'
'  Algorithm
'  ---------
'  Authenticated AES-256 (AES-256-CBC + HMAC-SHA256, Encrypt-then-MAC) via the
'  AAM_Crypto module, with a random IV per value. The key is derived with
'  PBKDF2-HMAC-SHA256 over a hardcoded pepper plus a per-database random salt
'  and cached in memory for the session - zero key-derivation overhead per call.
'  Legacy Base64+XOR values (pre-1.4) are still decrypted for migration.
'
'  Deployment checklist
'  --------------------
'  1. Change VAULT_PEPPER to a unique confidential value before shipping.
'  2. Import AAM_Crypto.bas before this module; call AAM_Initialize_Vault FIRST.
'  3. After any edit: Debug > Compile, then save and reopen the database.
'  4. Never log, print, or surface AAM_Decrypt output in the UI.
'  5. On an existing (pre-1.4) database, run AAM_Vault_MigrateSecrets once.
'  6. At activation: fetch the server fragment, call AAM_Vault_SetFragment,
'     then run AAM_Vault_MigrateSecrets once to re-seal the Seal B targets.
'  7. Strip AAM_Vault_SelfTest / AAM_Vault_LicenseSelfTest /
'     AAM_Vault_SealBSelfTest / AAM_DebugConfig from the ship build.
'
'  Tables created automatically on first run
'  -----------------------------------------
'  AAM_tbl_FrameworkConfig  -  unified config store for all mods
'  AAM_tbl_ErrorLog         -  shared error log for all mods
'
'  Config keys provisioned in AAM_tbl_FrameworkConfig
'  ---------------------------------------------------
'  ModName = "VAULT"
'  ConfigKey = "VERSION"     ConfigValue = "1.7"        IsEncrypted = False
'  ConfigKey = "ENABLED"     ConfigValue = "True"       IsEncrypted = False
'  ConfigKey = "SALT_ROUNDS" ConfigValue = "1000"       IsEncrypted = False (legacy)
'  ConfigKey = "KDF_SALT"    ConfigValue = <b64 salt>   IsEncrypted = False
'  ConfigKey = "LAST_INIT"   ConfigValue = <timestamp>  IsEncrypted = False
'
'  The server fragment is NOT a config key. It is never persisted anywhere.
'
'  Seal tier is carried in the stored value, not in a column:
'      AAM2:<b64>   Seal A   readable offline
'      AAM3:<b64>   Seal B   needs the session fragment
'  Seal B set: AI_ENGINE / KEY_*  and  EMAIL_ENGINE / SMTP_PASSWORD.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
'  CHANGE VAULT_PEPPER to a unique confidential value before distributing.
'  VAULT_PRIVATE_SALT / VAULT_SALT_ROUNDS are retained ONLY so legacy
'  (pre-1.4) XOR-encrypted values can still be read and migrated forward.
' ---------------------------------------------------------------------------
Private Const VAULT_PEPPER       As String = "AAM$S3cur!tyHub#2025::v4-pepper"
Private Const VAULT_LICENSE_PEPPER As String = "AAM$L1c3nse#Authority::v4"  ' CHANGE before shipping; must match AAM_LicenseGen
Private Const VAULT_KDF_ITER     As Long = 10000     ' PBKDF2 work factor (derived once/session, cached)
Private Const VAULT_FMT_PREFIX   As String = "AAM2:" ' Seal A (code pepper only)
Private Const VAULT_FMT_PREFIX_B As String = "AAM3:" ' Seal B (pepper + fragment)
Private Const VAULT_SEALB_LABEL  As String = "::SEALB::"   ' KDF domain separator
Private Const VAULT_KDF_SALT_KEY As String = "KDF_SALT"

' Seal B targets. Deliberately narrow - both consumers need the network to
' function at all, so sealing them to the server costs no offline capability.
Private Const VAULT_SEALB_AI_MOD As String = "AI_ENGINE"
Private Const VAULT_SEALB_AI_PFX As String = "KEY_"
Private Const VAULT_SEALB_EE_MOD As String = "EMAIL_ENGINE"
Private Const VAULT_SEALB_EE_KEY As String = "SMTP_PASSWORD"

Private Const VAULT_PRIVATE_SALT As String = "AAM$S3cur!tyHub#2025"   ' legacy only
Private Const VAULT_SALT_ROUNDS  As Long = 1000                       ' legacy only
Private Const VAULT_MOD_NAME     As String = "VAULT"
Private Const VAULT_CONFIG_TABLE As String = "AAM_tbl_FrameworkConfig"
Private Const VAULT_ERROR_TABLE  As String = "AAM_tbl_ErrorLog"
Private Const VAULT_VERSION      As String = "1.7"

' ---------------------------------------------------------------------------
'  PUBLIC CONSTANTS  -  seal tiers (pass to AAM_StoreSecret / AAM_Encrypt)
' ---------------------------------------------------------------------------
Public Const AAM_SEAL_A As Long = 1     ' code pepper only  - works offline
Public Const AAM_SEAL_B As Long = 2     ' code pepper + server fragment

' ---------------------------------------------------------------------------
'  MODULE-LEVEL CACHE
' ---------------------------------------------------------------------------
Private m_KeyBytes() As Byte     ' legacy XOR key (for reading pre-1.4 values)
Private m_IsReady    As Boolean  ' legacy key ready
Private m_SealKey()  As Byte     ' 64-byte AES+HMAC key, Seal A
Private m_SealReady  As Boolean  ' Seal A key ready
Private m_SealKeyB() As Byte     ' 64-byte AES+HMAC key, Seal B
Private m_SealBReady As Boolean  ' Seal B key ready
Private m_FragB64    As String   ' server fragment - RAM ONLY, never persisted
Private m_FragReady  As Boolean  ' fragment present in this session
Private m_LastState  As String   ' OK | MISSING | LOCKED | ERROR


' =============================================================================
'  INITIALIZATION
'  Called by Bootstrap Orchestrator (Mod #2) as Step 1 of every startup.
'  Safe to call manually during development.
' =============================================================================

Public Sub AAM_Initialize_Vault()
    On Error GoTo ErrHandler

    AAM_EnsureConfigTable
    AAM_Vault_EnsureConfigValueMemo   ' widen ConfigValue to Memo on pre-1.6 DBs
    AAM_EnsureErrorTable
    AAM_SeedVaultConfig
    AAM_BuildKeyCache              ' legacy key (for reading pre-1.4 values)
    AAM_Vault_EnsureSealKey        ' current AES key + per-DB salt provisioning
    AAM_WriteConfig VAULT_MOD_NAME, "LAST_INIT", _
                    Format(Now(), "yyyy-mm-dd hh:nn:ss"), False, True

    Debug.Print "[AAM_Vault] Initialized successfully at " & Now()
    Exit Sub

ErrHandler:
    Debug.Print "[AAM_Vault] CRITICAL ERROR during Initialize: " & _
                Err.Number & " - " & Err.Description
End Sub


' =============================================================================
'  PUBLIC API  -  Encryption / Decryption
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_Encrypt
'  Encrypts plainText with authenticated AES-256 (AAM_Crypto_Seal) and returns
'  "AAM2:" & Base64(sealed blob). Returns "" on failure.
' -----------------------------------------------------------------------------
Public Function AAM_Encrypt(ByVal plainText As String, _
                            Optional ByVal sealTier As Long = AAM_SEAL_A) As String
    On Error GoTo ErrHandler

    Dim plainBytes() As Byte
    Dim blob()       As Byte

    AAM_Encrypt = ""

    If sealTier = AAM_SEAL_B Then
        If Not AAM_Vault_EnsureSealKeyB() Then
            m_LastState = "LOCKED"
            AAM_LogError "AAM_Vault", "AAM_Encrypt", 0, _
                         "Seal B unavailable - no server fragment in this session.", _
                         "SEAL_B_LOCKED"
            Exit Function
        End If
        plainBytes = AAM_Vault_StrToBytes(plainText)
        blob = AAM_Crypto_Seal(m_SealKeyB, plainBytes)
        m_LastState = "OK"
        AAM_Encrypt = VAULT_FMT_PREFIX_B & AAM_Base64Encode(blob)
        Exit Function
    End If

    AAM_Vault_EnsureSealKey
    plainBytes = AAM_Vault_StrToBytes(plainText)
    blob = AAM_Crypto_Seal(m_SealKey, plainBytes)
    m_LastState = "OK"
    AAM_Encrypt = VAULT_FMT_PREFIX & AAM_Base64Encode(blob)
    Exit Function

ErrHandler:
    m_LastState = "ERROR"
    AAM_LogError "AAM_Vault", "AAM_Encrypt", Err.Number, Err.Description
    AAM_Encrypt = ""
End Function


' -----------------------------------------------------------------------------
'  AAM_Decrypt
'  Values tagged "AAM2:" are AES-sealed (current format) and are opened with
'  authentication. Any other value is treated as legacy XOR and decrypted by
'  AAM_Vault_LegacyDecrypt for backward compatibility. Returns "" on failure.
' -----------------------------------------------------------------------------
Public Function AAM_Decrypt(ByVal cipherText As String) As String
    On Error GoTo ErrHandler

    Dim blob()       As Byte
    Dim plainBytes() As Byte
    Dim head         As String

    AAM_Decrypt = ""

    If Len(cipherText) = 0 Then
        m_LastState = "OK"
        Exit Function
    End If

    head = Left$(cipherText, Len(VAULT_FMT_PREFIX))

    If head = VAULT_FMT_PREFIX_B Then
        ' Seal B: requires the session fragment. No fragment = locked, not an
        ' error - the caller degrades the feature and carries on.
        If Not AAM_Vault_EnsureSealKeyB() Then
            m_LastState = "LOCKED"
            Exit Function
        End If
        blob = AAM_Base64Decode(Mid$(cipherText, Len(VAULT_FMT_PREFIX_B) + 1))
        plainBytes = AAM_Crypto_Open(m_SealKeyB, blob)  ' raises if tampered / wrong key
        AAM_Decrypt = AAM_Vault_BytesToStr(plainBytes)
        m_LastState = "OK"

    ElseIf head = VAULT_FMT_PREFIX Then
        AAM_Vault_EnsureSealKey
        blob = AAM_Base64Decode(Mid$(cipherText, Len(VAULT_FMT_PREFIX) + 1))
        plainBytes = AAM_Crypto_Open(m_SealKey, blob)   ' raises if tampered / wrong key
        AAM_Decrypt = AAM_Vault_BytesToStr(plainBytes)
        m_LastState = "OK"

    Else
        AAM_Decrypt = AAM_Vault_LegacyDecrypt(cipherText)
        m_LastState = "OK"
    End If
    Exit Function

ErrHandler:
    m_LastState = "ERROR"
    AAM_LogError "AAM_Vault", "AAM_Decrypt", Err.Number, Err.Description
    AAM_Decrypt = ""
End Function


' -----------------------------------------------------------------------------
'  AAM_Vault_SealTierOf
'  Returns AAM_SEAL_A, AAM_SEAL_B, or 0 for legacy/plain values.
' -----------------------------------------------------------------------------
Public Function AAM_Vault_SealTierOf(ByVal cipherText As String) As Long
    AAM_Vault_SealTierOf = 0
    If Len(cipherText) < Len(VAULT_FMT_PREFIX) Then Exit Function

    Select Case Left$(cipherText, Len(VAULT_FMT_PREFIX))
        Case VAULT_FMT_PREFIX_B: AAM_Vault_SealTierOf = AAM_SEAL_B
        Case VAULT_FMT_PREFIX:   AAM_Vault_SealTierOf = AAM_SEAL_A
    End Select
End Function


' -----------------------------------------------------------------------------
'  AAM_Vault_LastSecretState
'  State of the most recent Encrypt / Decrypt / RetrieveSecret call:
'      OK       value read or written
'      MISSING  no such config row
'      LOCKED   Seal B value, no server fragment in this session
'      ERROR    seal failure, tampering, or a trapped error (see ErrorLog)
' -----------------------------------------------------------------------------
Public Function AAM_Vault_LastSecretState() As String
    If Len(m_LastState) = 0 Then m_LastState = "OK"
    AAM_Vault_LastSecretState = m_LastState
End Function

' -----------------------------------------------------------------------------
'  AAM_Vault_LegacyDecrypt  (pre-1.4 XOR format)
'  Kept so existing stored secrets remain readable and can be migrated.
' -----------------------------------------------------------------------------
Private Function AAM_Vault_LegacyDecrypt(ByVal cipherText As String) As String
    On Error GoTo ErrHandler

    If Not m_IsReady Then AAM_BuildKeyCache

    Dim rawBytes() As Byte
    Dim outBytes() As Byte
    Dim i          As Long
    Dim keyLen     As Long

    rawBytes = AAM_Base64Decode(cipherText)
    keyLen = UBound(m_KeyBytes) + 1

    ReDim outBytes(UBound(rawBytes))
    For i = 0 To UBound(rawBytes)
        outBytes(i) = rawBytes(i) Xor m_KeyBytes(i Mod keyLen)
    Next i

    AAM_Vault_LegacyDecrypt = StrConv(outBytes, vbUnicode)
    Exit Function

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_Vault_LegacyDecrypt", Err.Number, Err.Description
    AAM_Vault_LegacyDecrypt = ""
End Function


' =============================================================================
'  PUBLIC API  -  Secret storage and retrieval
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_StoreSecret
'  Encrypts plainValue and writes it with IsEncrypted = True.
'  Always overwrites if the key already exists.
'  Use for all API keys, passwords, and license payloads.
'
'  sealTier defaults to Seal A. Pass AAM_SEAL_B for AI provider keys and the
'  SMTP password; that write is REFUSED (and logged) when no server fragment
'  is present, so a locked session can never blank a stored secret.
'
'  Example:
'      AAM_StoreSecret "AI_ENGINE", "KEY_OPENAI", "sk-abc123", AAM_SEAL_B
' -----------------------------------------------------------------------------
Public Sub AAM_StoreSecret(ByVal modName As String, _
                            ByVal configKey As String, _
                            ByVal plainValue As String, _
                            Optional ByVal sealTier As Long = AAM_SEAL_A)
    On Error GoTo ErrHandler
    Dim encrypted As String

    encrypted = AAM_Encrypt(plainValue, sealTier)

    ' A zero-length seal of a non-empty value means the seal failed - almost
    ' always Seal B with no fragment. Do not write; the old value stands.
    If Len(encrypted) = 0 And Len(plainValue) > 0 Then
        AAM_LogError "AAM_Vault", "AAM_StoreSecret", 0, _
                     "Seal failed for " & modName & "/" & configKey & _
                     " - value NOT written.", "SEAL_TIER=" & sealTier
        Exit Sub
    End If

    AAM_WriteConfig modName, configKey, encrypted, True, True
    Exit Sub

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_StoreSecret", Err.Number, Err.Description
End Sub


' -----------------------------------------------------------------------------
'  AAM_RetrieveSecret
'  Reads a config value and decrypts it if IsEncrypted = True. The seal tier
'  is taken from the stored value, so no tier argument is needed here.
'  Works for both encrypted and plain-text keys.
'  Returns "" if the key does not exist, and also "" for a Seal B value with
'  no server fragment in session - call AAM_Vault_LastSecretState to tell
'  MISSING from LOCKED, or AAM_Vault_HasFragment before offering the feature.
'
'  Example:
'      Dim apiKey As String
'      apiKey = AAM_RetrieveSecret("AI_ENGINE", "API_KEY")
' -----------------------------------------------------------------------------
Public Function AAM_RetrieveSecret(ByVal modName As String, _
                                    ByVal configKey As String) As String
    On Error GoTo ErrHandler
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String

    AAM_RetrieveSecret = ""
    m_LastState = "MISSING"

    Set db = CurrentDb()
    sql = "SELECT ConfigValue, IsEncrypted FROM " & VAULT_CONFIG_TABLE & _
          " WHERE ModName='" & modName & "' AND ConfigKey='" & configKey & "'"
    Set rs = db.OpenRecordset(sql, 2)

    If Not rs.EOF Then
        Dim raw As String
        raw = Nz(rs.Fields("ConfigValue").Value, "")
        If rs.Fields("IsEncrypted").Value = True Then
            AAM_RetrieveSecret = AAM_Decrypt(raw)   ' sets OK / LOCKED / ERROR
        Else
            AAM_RetrieveSecret = raw
            m_LastState = "OK"
        End If
    End If

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    m_LastState = "ERROR"
    AAM_LogError "AAM_Vault", "AAM_RetrieveSecret", Err.Number, Err.Description
    AAM_RetrieveSecret = ""
End Function


' =============================================================================
'  PUBLIC API  -  General config read / write (non-sensitive values)
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_WriteConfig  (idempotent upsert)
'  Inserts a new row if the ModName + ConfigKey does not exist.
'  Set forceOverwrite = True to update an existing value.
'
'  FIX v1.2: Existence check now uses DCount() instead of rs.EOF.
'             DCount reliably reads committed data across sessions.
'             Update path uses db.Execute SQL to avoid index conflicts.
' -----------------------------------------------------------------------------
Public Sub AAM_WriteConfig(ByVal modName As String, _
                            ByVal configKey As String, _
                            ByVal configValue As String, _
                            ByVal isEncrypted As Boolean, _
                            Optional ByVal forceOverwrite As Boolean = False)
    On Error GoTo ErrHandler
    Dim db     As Object
    Dim rs     As Object
    Dim sql    As String
    Dim exists As Boolean

    Set db = CurrentDb()

    exists = (DCount("ConfigKey", VAULT_CONFIG_TABLE, _
              "ModName='" & modName & "' AND ConfigKey='" & configKey & "'") > 0)

    If Not exists Then
        Set rs = db.OpenRecordset("SELECT * FROM " & VAULT_CONFIG_TABLE, 2, 8)
        rs.AddNew
        rs.Fields("ModName").Value = modName
        rs.Fields("ConfigKey").Value = configKey
        rs.Fields("ConfigValue").Value = configValue
        rs.Fields("IsEncrypted").Value = isEncrypted
        rs.Fields("LastModified").Value = Now()
        rs.Update
        rs.Close
        Set rs = Nothing
        Debug.Print "[AAM_WriteConfig] Added: " & modName & " | " & configKey

    ElseIf forceOverwrite Then
        sql = "UPDATE " & VAULT_CONFIG_TABLE & _
              " SET ConfigValue='" & configValue & "'" & _
              ", IsEncrypted=" & isEncrypted & _
              ", LastModified=Now()" & _
              " WHERE ModName='" & modName & "' AND ConfigKey='" & configKey & "'"
        db.Execute sql, 128     ' 128 = dbFailOnError
        Debug.Print "[AAM_WriteConfig] Updated: " & modName & " | " & configKey

    Else
        Debug.Print "[AAM_WriteConfig] Skipped (exists): " & modName & " | " & configKey
    End If

    Set db = Nothing
    Exit Sub

ErrHandler:
    Debug.Print "[AAM_WriteConfig] FAILED | Error " & Err.Number & ": " & Err.Description
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
End Sub


' -----------------------------------------------------------------------------
'  AAM_ReadConfig
'  Returns the ConfigValue for a given ModName + ConfigKey.
'  Automatically decrypts if IsEncrypted = True.
'  Returns "" if the key is not found.
'
'  Example:
'      Dim ver As String
'      ver = AAM_ReadConfig("VAULT", "VERSION")
' -----------------------------------------------------------------------------
Public Function AAM_ReadConfig(ByVal modName As String, _
                                ByVal configKey As String) As String
    On Error GoTo ErrHandler
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String

    AAM_ReadConfig = ""
    Set db = CurrentDb()
    sql = "SELECT ConfigValue, IsEncrypted FROM " & VAULT_CONFIG_TABLE & _
          " WHERE ModName='" & modName & "' AND ConfigKey='" & configKey & "'"
    Set rs = db.OpenRecordset(sql, 2)

    If Not rs.EOF Then
        Dim raw As String
        raw = Nz(rs.Fields("ConfigValue").Value, "")
        If rs.Fields("IsEncrypted").Value = True Then
            AAM_ReadConfig = AAM_Decrypt(raw)
        Else
            AAM_ReadConfig = raw
        End If
    End If

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_ReadConfig", Err.Number, Err.Description
    AAM_ReadConfig = ""
End Function


' -----------------------------------------------------------------------------
'  AAM_Vault_IsEnabled
'  Returns True if the Vault mod is active in the config table.
'  Called by Bootstrap Orchestrator to verify Vault status before proceeding.
' -----------------------------------------------------------------------------
Public Function AAM_Vault_IsEnabled() As Boolean
    On Error GoTo ErrHandler
    Dim db  As Object
    Dim rs  As Object
    Dim sql As String

    AAM_Vault_IsEnabled = False
    Set db = CurrentDb()
    sql = "SELECT ConfigValue FROM " & VAULT_CONFIG_TABLE & _
          " WHERE ModName='" & VAULT_MOD_NAME & "' AND ConfigKey='ENABLED'"
    Set rs = db.OpenRecordset(sql, 2)

    If Not rs.EOF Then
        AAM_Vault_IsEnabled = (UCase(Trim(rs.Fields(0).Value)) = "TRUE")
    End If

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    AAM_Vault_IsEnabled = False
End Function


' =============================================================================
'  PUBLIC  -  Error logging
'  Shared by all AAM mods. Lives in Vault because Vault initialises first
'  and creates AAM_tbl_ErrorLog before anything else runs.
' =============================================================================

Public Sub AAM_LogError(ByVal modName As String, _
                         ByVal funcName As String, _
                         ByVal errNum As Long, _
                         ByVal errDesc As String, _
                         Optional ByVal stackHint As String = "")
    On Error Resume Next    ' Must never recurse
    Dim db As Object
    Dim rs As Object

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(VAULT_ERROR_TABLE, 2)
    rs.AddNew
    rs.Fields("LogTimestamp").Value = Now()
    rs.Fields("ModName").Value = modName
    rs.Fields("FunctionName").Value = funcName
    rs.Fields("ErrorNumber").Value = errNum
    rs.Fields("ErrorDescription").Value = Left(errDesc, 255)
    rs.Fields("StackHint").Value = Left(stackHint, 255)
    rs.Update
    rs.Close
    Set rs = Nothing
    Set db = Nothing

    Debug.Print "[AAM_ErrorLog] " & Now() & " | " & modName & "." & _
                funcName & " | Err " & errNum & ": " & errDesc
End Sub


' =============================================================================
'  PUBLIC  -  Debug helper
'  Prints a formatted view of AAM_tbl_FrameworkConfig to the Immediate Window.
'  Usage:  AAM_DebugConfig
' =============================================================================

Public Sub AAM_DebugConfig()
    Dim db As Object
    Dim rs As Object
    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
             "SELECT ModName, ConfigKey, ConfigValue, IsEncrypted " & _
             "FROM " & VAULT_CONFIG_TABLE & " ORDER BY ModName, ConfigKey", 2)
    Debug.Print String(70, "-")
    Debug.Print "ModName          | ConfigKey       | ConfigValue             | Enc"
    Debug.Print String(70, "-")
    Do While Not rs.EOF
        Debug.Print Left(rs(0) & Space(16), 16) & " | " & _
                    Left(rs(1) & Space(15), 15) & " | " & _
                    Left(Nz(rs(2), "") & Space(23), 23) & " | " & _
                    rs(3)
        rs.MoveNext
    Loop
    Debug.Print String(70, "-")
    rs.Close
End Sub


' =============================================================================
'  PRIVATE  -  Table creation
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Vault_EnsureConfigValueMemo
'  Pre-1.6 databases created ConfigValue as Text(255). AES-sealed values can
'  exceed that, so widen the column to Memo (Long Text) in place if needed.
'  Data is preserved by the ALTER. No-op once the column is already Memo.
' ---------------------------------------------------------------------------
Private Sub AAM_Vault_EnsureConfigValueMemo()
    On Error GoTo ErrHandler
    Dim db As Object, tdf As Object
    Set db = CurrentDb()

    ' Skip if the table does not exist yet (fresh DB already gets Memo).
    On Error Resume Next
    Set tdf = db.TableDefs(VAULT_CONFIG_TABLE)
    On Error GoTo ErrHandler
    If tdf Is Nothing Then GoTo Cleanup

    ' dbText = 10, dbMemo = 12
    If tdf.Fields("ConfigValue").Type = 10 Then
        db.Execute "ALTER TABLE " & VAULT_CONFIG_TABLE & _
                   " ALTER COLUMN ConfigValue LONGTEXT;", 128   ' 128 = dbFailOnError
        Debug.Print "[AAM_Vault] Widened ConfigValue Text(255) -> Memo."
    End If

Cleanup:
    Set tdf = Nothing: Set db = Nothing
    Exit Sub
ErrHandler:
    Debug.Print "[AAM_Vault] EnsureConfigValueMemo error " & Err.Number & ": " & Err.Description
    Resume Cleanup
End Sub


Private Sub AAM_EnsureConfigTable()
    On Error GoTo ErrHandler
    Dim db  As Object
    Dim tdf As Object
    Dim fld As Object
    Dim idx As Object
    Dim t   As Object

    Set db = CurrentDb()

    Dim tExists As Boolean
    tExists = False
    For Each t In db.TableDefs
        If t.Name = VAULT_CONFIG_TABLE Then
            tExists = True
            Exit For
        End If
    Next t

    If tExists Then
        Set db = Nothing
        Exit Sub
    End If

    Set tdf = db.CreateTableDef(VAULT_CONFIG_TABLE)

    Set fld = tdf.CreateField("ConfigID", 4)    ' dbLong AutoNumber
    fld.Attributes = 16
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ModName", 10, 50)
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ConfigKey", 10, 100)
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' ConfigValue is Memo (Long Text): AES-sealed values are larger than the
    ' plaintext and can exceed 255 chars (e.g. a signed license payload).
    ' AllowZeroLength MUST be True - empty strings are valid config values
    ' (e.g. DEPENDS_ON for root mods, BACKEND_PATH when unconfigured).
    Set fld = tdf.CreateField("ConfigValue", 12)   ' dbMemo = 12 (Long Text)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("IsEncrypted", 1)     ' dbBoolean
    fld.DefaultValue = "False"
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("LastModified", 8)    ' dbDate
    fld.Required = False
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    Set idx = tdf.CreateIndex("AAM_IX_ModKey")
    idx.Fields.Append idx.CreateField("ModName")
    idx.Fields.Append idx.CreateField("ConfigKey")
    idx.Unique = True
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    Set db = Nothing
    Debug.Print "[AAM_Vault] Created " & VAULT_CONFIG_TABLE
    Exit Sub

ErrHandler:
    Debug.Print "[AAM_Vault] EnsureConfigTable error: " & _
                Err.Number & " " & Err.Description
End Sub


Private Sub AAM_EnsureErrorTable()
    On Error GoTo ErrHandler
    Dim db  As Object
    Dim tdf As Object
    Dim fld As Object
    Dim t   As Object

    Set db = CurrentDb()

    Dim tExists As Boolean
    tExists = False
    For Each t In db.TableDefs
        If t.Name = VAULT_ERROR_TABLE Then
            tExists = True
            Exit For
        End If
    Next t

    If tExists Then
        Set db = Nothing
        Exit Sub
    End If

    Set tdf = db.CreateTableDef(VAULT_ERROR_TABLE)

    ' AutoNumber PK
    Set fld = tdf.CreateField("ErrorID", 4)
    fld.Attributes = 16
    tdf.Fields.Append fld

    ' LogTimestamp - original Vault datetime field, always written by all mods
    Set fld = tdf.CreateField("LogTimestamp", 8)
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ModName", 10, 50)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("FunctionName", 10, 100)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ErrorNumber", 4)
    tdf.Fields.Append fld

    ' AllowZeroLength = True - informational entries have empty description
    Set fld = tdf.CreateField("ErrorDescription", 10, 255)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' AllowZeroLength = True - StackHint is optional
    Set fld = tdf.CreateField("StackHint", 10, 255)
    fld.Required = False
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' StackTrace (Memo) - structured JSON payload written by ErrorLogger v1.1+
    Set fld = tdf.CreateField("StackTrace", 12)     ' dbMemo = 12
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' UserName - written by ErrorLogger v1.1+ and Bootstrap LogStep
    Set fld = tdf.CreateField("UserName", 10, 100)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    db.TableDefs.Append tdf
    db.TableDefs.Refresh
    Set db = Nothing
    Debug.Print "[AAM_Vault] Created " & VAULT_ERROR_TABLE
    Exit Sub

ErrHandler:
    Debug.Print "[AAM_Vault] EnsureErrorTable error: " & _
                Err.Number & " " & Err.Description
End Sub


' =============================================================================
'  PRIVATE  -  Config seeding
' =============================================================================

Private Sub AAM_SeedVaultConfig()
    AAM_WriteConfig VAULT_MOD_NAME, "VERSION", VAULT_VERSION, False, True
    AAM_WriteConfig VAULT_MOD_NAME, "ENABLED", "True", False, False
    AAM_WriteConfig VAULT_MOD_NAME, "SALT_ROUNDS", CStr(VAULT_SALT_ROUNDS), False, False
End Sub


' =============================================================================
'  PRIVATE  -  Crypto primitives
' =============================================================================

Private Sub AAM_BuildKeyCache()
    On Error GoTo ErrHandler
    Dim rounds      As Long
    Dim saltBytes() As Byte
    Dim stretched() As Byte
    Dim tmp()       As Byte
    Dim i           As Long
    Dim j           As Long
    Dim prev        As Byte
    Dim highBit     As Byte

    rounds = VAULT_SALT_ROUNDS
    saltBytes = StrConv(VAULT_PRIVATE_SALT, vbFromUnicode)

    ReDim stretched(UBound(saltBytes))
    For i = 0 To UBound(saltBytes)
        stretched(i) = saltBytes(i)
    Next i

    For i = 1 To rounds
        ReDim tmp(UBound(stretched))
        For j = 0 To UBound(stretched)
            If j = 0 Then
                prev = stretched(UBound(stretched))
            Else
                prev = stretched(j - 1)
            End If
            tmp(j) = (stretched(j) Xor prev Xor CByte(i Mod 256))
            highBit = (tmp(j) And &H80) \ &H40
            tmp(j) = ((tmp(j) * 2) And &HFF) Or highBit
        Next j
        stretched = tmp
    Next i

    m_KeyBytes = stretched
    m_IsReady = True
    Exit Sub

ErrHandler:
    m_IsReady = False
    Debug.Print "[AAM_Vault] BuildKeyCache error: " & _
                Err.Number & " " & Err.Description
End Sub


' ---------------------------------------------------------------------------
'  AAM_Vault_EnsureSealKey
'  Derives the 64-byte AES+HMAC seal key (cached for the session) from the
'  hardcoded pepper plus a per-DATABASE random salt stored at VAULT/KDF_SALT.
'  The salt is generated and persisted on first use (IsEncrypted = False - it
'  is a salt, not a secret, and must be readable before any key exists).
' ---------------------------------------------------------------------------
Private Sub AAM_Vault_EnsureSealKey()
    On Error GoTo ErrHandler
    If m_SealReady Then Exit Sub

    Dim saltB64     As String
    Dim saltBytes() As Byte
    Dim pepperBytes() As Byte

    saltB64 = AAM_ReadConfig(VAULT_MOD_NAME, VAULT_KDF_SALT_KEY)
    If Len(saltB64) = 0 Then
        saltBytes = AAM_Crypto_RandomBytes(16)
        saltB64 = AAM_Base64Encode(saltBytes)
        AAM_WriteConfig VAULT_MOD_NAME, VAULT_KDF_SALT_KEY, saltB64, False, True
    Else
        saltBytes = AAM_Base64Decode(saltB64)
    End If

    pepperBytes = AAM_Crypto_ToUtf8(VAULT_PEPPER)
    m_SealKey = AAM_Crypto_PBKDF2_SHA256(pepperBytes, saltBytes, VAULT_KDF_ITER, 64)
    m_SealReady = True
    Exit Sub

ErrHandler:
    m_SealReady = False
    Debug.Print "[AAM_Vault] EnsureSealKey error: " & Err.Number & " " & Err.Description
End Sub


' =============================================================================
'  PUBLIC API  -  Server fragment (Seal B)
'  The fragment is issued by the license server at activation as
'  HMAC-SHA256(master_secret, client_id), base64. It is held in RAM for the
'  session and NEVER written to the database, a file, or the registry.
'  Vault does no network I/O: the activation path fetches the fragment and
'  hands it in here.
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_Vault_SetFragment
'  Installs the session fragment. Passing "" clears it. Changing the value
'  drops the cached Seal B key so the next access re-derives.
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_SetFragment(ByVal fragmentB64 As String)
    On Error GoTo ErrHandler
    Dim f As String
    f = Trim$(fragmentB64)

    If Len(f) = 0 Then
        AAM_Vault_ClearFragment
        Exit Sub
    End If

    If StrComp(f, m_FragB64, vbBinaryCompare) <> 0 Then
        Erase m_SealKeyB
        m_SealBReady = False
    End If

    m_FragB64 = f
    m_FragReady = True
    Exit Sub

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_Vault_SetFragment", Err.Number, Err.Description
End Sub


' -----------------------------------------------------------------------------
'  AAM_Vault_ClearFragment
'  Drops the fragment and the derived Seal B key. Call on logout or lock.
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_ClearFragment()
    On Error Resume Next
    Erase m_SealKeyB
    m_SealBReady = False
    m_FragB64 = ""
    m_FragReady = False
End Sub


' -----------------------------------------------------------------------------
'  AAM_Vault_HasFragment
'  True when Seal B secrets are readable in this session. Consumers check this
'  before offering a Seal B feature, and report "unavailable - no connection"
'  rather than failing hard.
' -----------------------------------------------------------------------------
Public Function AAM_Vault_HasFragment() As Boolean
    AAM_Vault_HasFragment = m_FragReady
End Function


' ---------------------------------------------------------------------------
'  AAM_Vault_EnsureSealKeyB
'  Derives the Seal B key from the code pepper PLUS the session fragment,
'  over the same per-database KDF_SALT. Cached for the session.
'  Returns False (no error) when no fragment is present - that is the normal
'  offline state, not a fault.
' ---------------------------------------------------------------------------
Private Function AAM_Vault_EnsureSealKeyB() As Boolean
    On Error GoTo ErrHandler
    AAM_Vault_EnsureSealKeyB = False

    If Not m_FragReady Then Exit Function
    If m_SealBReady Then
        AAM_Vault_EnsureSealKeyB = True
        Exit Function
    End If

    Dim saltB64     As String
    Dim saltBytes() As Byte
    Dim passBytes() As Byte

    AAM_Vault_EnsureSealKey      ' guarantees KDF_SALT exists
    saltB64 = AAM_ReadConfig(VAULT_MOD_NAME, VAULT_KDF_SALT_KEY)
    If Len(saltB64) = 0 Then Exit Function
    saltBytes = AAM_Base64Decode(saltB64)

    passBytes = AAM_Crypto_ToUtf8(VAULT_PEPPER & VAULT_SEALB_LABEL & m_FragB64)
    m_SealKeyB = AAM_Crypto_PBKDF2_SHA256(passBytes, saltBytes, VAULT_KDF_ITER, 64)

    m_SealBReady = True
    AAM_Vault_EnsureSealKeyB = True
    Exit Function

ErrHandler:
    m_SealBReady = False
    AAM_Vault_EnsureSealKeyB = False
    Debug.Print "[AAM_Vault] EnsureSealKeyB error: " & Err.Number & " " & Err.Description
End Function


' ---------------------------------------------------------------------------
'  AAM_Vault_IsSealBTarget
'  The Seal B set, deliberately narrow: AI provider keys and the SMTP
'  password. Everything else stays Seal A so the framework runs offline.
' ---------------------------------------------------------------------------
Private Function AAM_Vault_IsSealBTarget(ByVal modName As String, _
                                         ByVal configKey As String) As Boolean
    Dim m As String, k As String
    m = UCase$(Trim$(modName))
    k = UCase$(Trim$(configKey))

    AAM_Vault_IsSealBTarget = _
        ((m = VAULT_SEALB_AI_MOD) And (Left$(k, Len(VAULT_SEALB_AI_PFX)) = VAULT_SEALB_AI_PFX)) _
        Or ((m = VAULT_SEALB_EE_MOD) And (k = VAULT_SEALB_EE_KEY))
End Function

' ---------------------------------------------------------------------------
'  String <-> Byte() helpers (lossless UTF-16LE, dependency-free)
'  Used for the secret payload so any Unicode value round-trips exactly.
' ---------------------------------------------------------------------------
Private Function AAM_Vault_StrToBytes(ByVal s As String) As Byte()
    Dim b() As Byte
    If LenB(s) > 0 Then b = s      ' copies the string's UTF-16LE bytes
    AAM_Vault_StrToBytes = b
End Function

Private Function AAM_Vault_BytesToStr(ByRef b() As Byte) As String
    On Error GoTo Empty1
    If (UBound(b) - LBound(b) + 1) <= 0 Then AAM_Vault_BytesToStr = "": Exit Function
    Dim s As String
    s = b                          ' interprets bytes as UTF-16LE
    AAM_Vault_BytesToStr = s
    Exit Function
Empty1:
    AAM_Vault_BytesToStr = ""
End Function


' =============================================================================
'  PUBLIC - Migration & self-test
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_Vault_MigrateSecrets
'  Two passes, both idempotent, safe to re-run:
'    1. Legacy (pre-1.4 XOR) secrets  -> Seal A.
'    2. Seal B target rows still at Seal A -> Seal B. Requires the session
'       fragment; without one the rows are counted as deferred and left
'       untouched, and the migration is re-run after the next activation.
'  Run ONCE at first activation:  AAM_Vault_MigrateSecrets
'  Booleans are tested in VBA (not in SQL) to avoid ACE false-empty filtering,
'  and the recordset is opened with dbSeeChanges (512) for the AutoNumber PK.
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_MigrateSecrets()
    On Error GoTo ErrHandler
    AAM_BuildKeyCache
    AAM_Vault_EnsureSealKey

    Dim db As Object, rs As Object
    Dim migrated As Long, scanned As Long, resealed As Long, deferred As Long
    Dim raw As String, plain As String, sealed As String
    Dim mName As String, cKey As String
    Dim bReady As Boolean

    bReady = AAM_Vault_EnsureSealKeyB()

    Set db = CurrentDb()
    ' 2 = dbOpenDynaset, 512 = dbSeeChanges (required on the AutoNumber PK).
    ' NOT 8 - that is dbAppendOnly, which opens the dynaset at EOF with no
    ' existing rows visible and made this whole loop a silent no-op.
    Set rs = db.OpenRecordset("SELECT ModName, ConfigKey, ConfigValue, IsEncrypted FROM " & _
                              VAULT_CONFIG_TABLE, 2, 512)
    Do While Not rs.EOF
        If CBool(Nz(rs.Fields("IsEncrypted").Value, False)) Then
            scanned = scanned + 1
            mName = Nz(rs.Fields("ModName").Value, "")
            cKey = Nz(rs.Fields("ConfigKey").Value, "")
            raw = Nz(rs.Fields("ConfigValue").Value, "")

            ' Pass 1 - legacy XOR forward to Seal A
            If Len(raw) > 0 And AAM_Vault_SealTierOf(raw) = 0 Then
                plain = AAM_Vault_LegacyDecrypt(raw)
                sealed = AAM_Encrypt(plain, AAM_SEAL_A)
                If Len(sealed) > 0 Then
                    rs.Edit
                    rs.Fields("ConfigValue").Value = sealed
                    rs.Update
                    raw = sealed
                    migrated = migrated + 1
                End If
            End If

            ' Pass 2 - Seal B targets forward from Seal A
            If AAM_Vault_IsSealBTarget(mName, cKey) Then
                If AAM_Vault_SealTierOf(raw) = AAM_SEAL_A Then
                    If bReady Then
                        plain = AAM_Decrypt(raw)
                        sealed = AAM_Encrypt(plain, AAM_SEAL_B)
                        If Len(sealed) > 0 Then
                            rs.Edit
                            rs.Fields("ConfigValue").Value = sealed
                            rs.Update
                            resealed = resealed + 1
                        End If
                    Else
                        deferred = deferred + 1
                    End If
                End If
            End If
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing

    Debug.Print "[AAM_Vault] Migration complete. Encrypted rows scanned=" & scanned & _
                ", legacy->SealA=" & migrated & ", SealA->SealB=" & resealed & _
                ", deferred(no fragment)=" & deferred & "."
    Exit Sub

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_Vault_MigrateSecrets", Err.Number, Err.Description
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
End Sub

' -----------------------------------------------------------------------------
'  AAM_Vault_SelfTest
'  Immediate-Window verification of the hardened crypto path.
'  Run:  AAM_Vault_SelfTest
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_SelfTest()
    Dim pass As Long, Fail As Long
    Dim c1 As String, c2 As String, d As String
    Dim uni As String
    uni = "cafe" & ChrW(&HE9) & "-" & ChrW(&H65E5) & ChrW(&H672C)

    AAM_Vault_EnsureSealKey

    ' Round-trip (ASCII)
    c1 = AAM_Encrypt("sk-test-1234567890")
    d = AAM_Decrypt(c1)
    AAM_Vault_CheckS "Round-trip ASCII", d, "sk-test-1234567890", pass, Fail

    ' Format prefix present
    If Left$(c1, 5) = VAULT_FMT_PREFIX Then
        Debug.Print "PASS  Output tagged AAM2:": pass = pass + 1
    Else
        Debug.Print "FAIL  Output NOT tagged AAM2:": Fail = Fail + 1
    End If

    ' Round-trip (Unicode)
    d = AAM_Decrypt(AAM_Encrypt(uni))
    AAM_Vault_CheckS "Round-trip Unicode", d, uni, pass, Fail

    ' Empty string
    d = AAM_Decrypt(AAM_Encrypt(""))
    AAM_Vault_CheckS "Round-trip empty", d, "", pass, Fail

    ' Randomised IV: same plaintext -> different ciphertext
    c1 = AAM_Encrypt("same-input")
    c2 = AAM_Encrypt("same-input")
    If StrComp(c1, c2, vbBinaryCompare) <> 0 Then
        Debug.Print "PASS  IV randomised (ciphertexts differ)": pass = pass + 1
    Else
        Debug.Print "FAIL  Ciphertext not randomised": Fail = Fail + 1
    End If

    ' StoreSecret / RetrieveSecret round-trip via the table
    AAM_StoreSecret "SELFTEST", "VALUE", "round-trip-via-table"
    d = AAM_RetrieveSecret("SELFTEST", "VALUE")
    AAM_Vault_CheckS "StoreSecret/RetrieveSecret", d, "round-trip-via-table", pass, Fail

    Debug.Print "-----------------------------------------"
    Debug.Print "AAM_Vault self-test: " & pass & " passed, " & Fail & " failed."
    If Fail = 0 Then
        Debug.Print "RESULT: ALL PASS. (You may delete the SELFTEST config row.)"
    Else
        Debug.Print "RESULT: FAILURES PRESENT."
    End If
End Sub

Private Sub AAM_Vault_CheckS(ByVal label As String, ByVal got As String, _
                             ByVal want As String, ByRef pass As Long, ByRef Fail As Long)
    If StrComp(got, want, vbBinaryCompare) = 0 Then
        Debug.Print "PASS  " & label
        pass = pass + 1
    Else
        Debug.Print "FAIL  " & label & "  (got=""" & got & """ want=""" & want & """)"
        Fail = Fail + 1
    End If
End Sub


' -----------------------------------------------------------------------------
'  AAM_Vault_SealBSelfTest
'  Immediate-Window verification of the seal tiering. Uses a throwaway test
'  fragment and restores whatever fragment state the session had.
'  Run:  AAM_Vault_SealBSelfTest
'
'  Notes: derives a Seal B key three times (three distinct fragments), so it
'  runs three PBKDF2 passes and takes a few seconds. The wrong-fragment test
'  deliberately trips authentication, which writes one expected row to
'  AAM_tbl_ErrorLog.
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_SealBSelfTest()
    Dim pass As Long, Fail As Long
    Dim hadFrag As Boolean, savedFrag As String
    Dim cA As String, cB As String, d As String

    hadFrag = m_FragReady
    savedFrag = m_FragB64

    ' --- locked session -------------------------------------------------
    AAM_Vault_ClearFragment

    cA = AAM_Encrypt("seal-a-value", AAM_SEAL_A)
    AAM_Vault_CheckB "Seal A seals with no fragment", (Len(cA) > 0), True, pass, Fail
    AAM_Vault_CheckB "Seal A tagged AAM2:", _
        (Left$(cA, 5) = VAULT_FMT_PREFIX), True, pass, Fail
    AAM_Vault_CheckB "Seal B refused with no fragment", _
        (Len(AAM_Encrypt("x", AAM_SEAL_B)) = 0), True, pass, Fail

    ' --- fragment installed ---------------------------------------------
    AAM_Vault_SetFragment "VGVzdEZyYWdtZW50MDAxU2VsZlRlc3Q="
    AAM_Vault_CheckB "HasFragment True after SetFragment", _
        AAM_Vault_HasFragment(), True, pass, Fail

    cB = AAM_Encrypt("seal-b-value", AAM_SEAL_B)
    AAM_Vault_CheckB "Seal B tagged AAM3:", _
        (Left$(cB, 5) = VAULT_FMT_PREFIX_B), True, pass, Fail
    AAM_Vault_CheckS "Seal B round-trip", AAM_Decrypt(cB), "seal-b-value", pass, Fail
    AAM_Vault_CheckS "Seal A unaffected by tiering", AAM_Decrypt(cA), "seal-a-value", pass, Fail
    AAM_Vault_CheckB "SealTierOf reports A", _
        (AAM_Vault_SealTierOf(cA) = AAM_SEAL_A), True, pass, Fail
    AAM_Vault_CheckB "SealTierOf reports B", _
        (AAM_Vault_SealTierOf(cB) = AAM_SEAL_B), True, pass, Fail

    ' Store a Seal B secret through the table
    AAM_StoreSecret "SELFTEST", "SEALB_VALUE", "stored-under-seal-b", AAM_SEAL_B
    AAM_Vault_CheckS "StoreSecret Seal B round-trip", _
        AAM_RetrieveSecret("SELFTEST", "SEALB_VALUE"), "stored-under-seal-b", pass, Fail

    ' --- wrong fragment --------------------------------------------------
    AAM_Vault_SetFragment "V3JvbmdGcmFnbWVudFZhbHVlMDAy"
    AAM_Vault_CheckS "Wrong fragment cannot open Seal B", AAM_Decrypt(cB), "", pass, Fail

    ' --- locked again ----------------------------------------------------
    AAM_Vault_ClearFragment
    AAM_Vault_CheckB "HasFragment False after Clear", _
        AAM_Vault_HasFragment(), False, pass, Fail

    d = AAM_RetrieveSecret("SELFTEST", "SEALB_VALUE")
    AAM_Vault_CheckS "Locked Seal B read returns empty", d, "", pass, Fail
    AAM_Vault_CheckS "Locked read state is LOCKED", _
        AAM_Vault_LastSecretState(), "LOCKED", pass, Fail

    AAM_Vault_CheckS "Absent key state is MISSING", _
        AAM_Vault_LastSecretStateFor("SELFTEST", "NO_SUCH_KEY"), "MISSING", pass, Fail

    ' Locked write must NOT blank the stored value
    AAM_StoreSecret "SELFTEST", "SEALB_VALUE", "should-not-be-written", AAM_SEAL_B
    AAM_Vault_SetFragment "VGVzdEZyYWdtZW50MDAxU2VsZlRlc3Q="
    AAM_Vault_CheckS "Locked write did not clobber stored value", _
        AAM_RetrieveSecret("SELFTEST", "SEALB_VALUE"), "stored-under-seal-b", pass, Fail

    ' --- restore session state -------------------------------------------
    If hadFrag Then
        AAM_Vault_SetFragment savedFrag
    Else
        AAM_Vault_ClearFragment
    End If

    Debug.Print "-----------------------------------------"
    Debug.Print "AAM_Vault seal-tier self-test: " & pass & " passed, " & Fail & " failed."
    If Fail = 0 Then
        Debug.Print "RESULT: ALL PASS. (You may delete the SELFTEST config rows.)"
    Else
        Debug.Print "RESULT: FAILURES PRESENT."
    End If
End Sub

' Helper for the self-test: performs a read purely to observe the state.
Private Function AAM_Vault_LastSecretStateFor(ByVal modName As String, _
                                              ByVal configKey As String) As String
    Dim ignored As String
    ignored = AAM_RetrieveSecret(modName, configKey)
    AAM_Vault_LastSecretStateFor = AAM_Vault_LastSecretState()
End Function


' =============================================================================
'  PUBLIC - License tamper-evidence  (HMAC-SHA256)
'  A license payload looks like:
'      TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=<base64 tag>
'  The tag is HMAC-SHA256(license pepper, everything before "|SIG=").
'  VerifyLicense checks ONLY the signature/integrity; tier and expiry logic
'  stay in the Bootstrap's ResolveLicenseTier.
'
'  Honest scope: the verify key ships in this module, so this detects casual
'  tampering and accidental drift. It is not unforgeable against an expert who
'  extracts the key - that is what the License Lock server check is for.
' =============================================================================
Public Function AAM_Vault_VerifyLicense(ByVal payload As String) As Boolean
    On Error GoTo ErrHandler
    AAM_Vault_VerifyLicense = False

    Dim p As Long
    p = InStr(1, payload, "|SIG=", vbBinaryCompare)
    If p = 0 Then Exit Function

    Dim signedPart As String, tagB64 As String, calcB64 As String
    signedPart = Left$(payload, p - 1)
    tagB64 = Mid$(payload, p + Len("|SIG="))
    If Len(tagB64) = 0 Or Len(signedPart) = 0 Then Exit Function

    calcB64 = AAM_Base64Encode(AAM_Crypto_HMAC_SHA256( _
                  AAM_Crypto_ToUtf8(VAULT_LICENSE_PEPPER), _
                  AAM_Crypto_ToUtf8(signedPart)))

    AAM_Vault_VerifyLicense = (StrComp(calcB64, tagB64, vbBinaryCompare) = 0)
    Exit Function

ErrHandler:
    AAM_Vault_VerifyLicense = False
End Function

' Private signing helper - used only by the self-test. The shipped client
' must NOT expose a public signer; vendors mint licenses with AAM_LicenseGen.
Private Function AAM_Vault_SignLicense(ByVal unsignedPayload As String) As String
    AAM_Vault_SignLicense = unsignedPayload & "|SIG=" & _
        AAM_Base64Encode(AAM_Crypto_HMAC_SHA256( _
            AAM_Crypto_ToUtf8(VAULT_LICENSE_PEPPER), _
            AAM_Crypto_ToUtf8(unsignedPayload)))
End Function

' -----------------------------------------------------------------------------
'  AAM_Vault_LicenseSelfTest   Run:  AAM_Vault_LicenseSelfTest
' -----------------------------------------------------------------------------
Public Sub AAM_Vault_LicenseSelfTest()
    Dim pass As Long, Fail As Long
    Dim signedRef As String, mine As String, tampered As String

    ' 1) Known-good vendor-style payload (computed externally with the same
    '    pepper) must verify - proves the AAM_LicenseGen format is accepted.
    signedRef = "TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=" & _
                "Wol/+MsfetFonPMVJpE/g1C5anVQXp0fYxjixPQXvWs="
    AAM_Vault_CheckB "Known-good external payload verifies", _
        AAM_Vault_VerifyLicense(signedRef), True, pass, Fail

    ' 2) Internal sign + verify round trip
    mine = AAM_Vault_SignLicense("TIER=3|EXPIRES=2030-01-01|CLIENT=TESTCO")
    AAM_Vault_CheckB "Internal sign/verify round trip", _
        AAM_Vault_VerifyLicense(mine), True, pass, Fail

    ' 3) Tampered tier must FAIL
    tampered = Replace(signedRef, "TIER=2", "TIER=4")
    AAM_Vault_CheckB "Tampered TIER rejected", _
        AAM_Vault_VerifyLicense(tampered), False, pass, Fail

    ' 4) Missing signature must FAIL
    AAM_Vault_CheckB "Unsigned payload rejected", _
        AAM_Vault_VerifyLicense("TIER=4|EXPIRES=2099-12-31|CLIENT=X"), False, pass, Fail

    ' 5) Garbage tag must FAIL
    AAM_Vault_CheckB "Garbage tag rejected", _
        AAM_Vault_VerifyLicense("TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=AAAA"), _
        False, pass, Fail

    Debug.Print "-----------------------------------------"
    Debug.Print "AAM_Vault license self-test: " & pass & " passed, " & Fail & " failed."
    If Fail = 0 Then
        Debug.Print "RESULT: ALL PASS."
    Else
        Debug.Print "RESULT: FAILURES PRESENT."
    End If
End Sub

Private Sub AAM_Vault_CheckB(ByVal label As String, ByVal got As Boolean, _
                             ByVal want As Boolean, ByRef pass As Long, ByRef Fail As Long)
    If got = want Then
        Debug.Print "PASS  " & label
        pass = pass + 1
    Else
        Debug.Print "FAIL  " & label & "  (got=" & got & " want=" & want & ")"
        Fail = Fail + 1
    End If
End Sub


Private Function AAM_Base64Encode(ByRef dataBytes() As Byte) As String
    On Error GoTo ErrHandler
    Dim xmlDoc  As Object
    Dim xmlElem As Object

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    Set xmlElem = xmlDoc.createElement("b64")
    xmlElem.DataType = "bin.base64"
    xmlElem.nodeTypedValue = dataBytes
    AAM_Base64Encode = Replace(xmlElem.Text, vbLf, "")

    Set xmlElem = Nothing
    Set xmlDoc = Nothing
    Exit Function

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_Base64Encode", Err.Number, Err.Description
    AAM_Base64Encode = ""
End Function


Private Function AAM_Base64Decode(ByVal b64Text As String) As Byte()
    On Error GoTo ErrHandler
    Dim xmlDoc  As Object
    Dim xmlElem As Object
    Dim dummy() As Byte

    Set xmlDoc = CreateObject("MSXML2.DOMDocument")
    Set xmlElem = xmlDoc.createElement("b64")
    xmlElem.DataType = "bin.base64"
    xmlElem.Text = b64Text
    AAM_Base64Decode = xmlElem.nodeTypedValue

    Set xmlElem = Nothing
    Set xmlDoc = Nothing
    Exit Function

ErrHandler:
    AAM_LogError "AAM_Vault", "AAM_Base64Decode", Err.Number, Err.Description
    ReDim dummy(0)
    dummy(0) = 0
    AAM_Base64Decode = dummy
End Function


' =============================================================================
'  FORM HOOK
'  During development, call AAM_Initialize_Vault manually from the Immediate
'  Window. Once Mod #2 (Bootstrap Orchestrator) is built, add this single
'  line to your startup form's Form_Open event and never touch it again:
'
'      Private Sub Form_Open(Cancel As Integer)
'          AAM_Bootstrap_Run
'      End Sub
'
'  The Bootstrap Orchestrator will call AAM_Initialize_Vault automatically
'  as Step 1 of its startup sequence.
'
'  Common operations:
'      AAM_StoreSecret "AI_ENGINE", "KEY_OPENAI", Me.txtApiKey.Value, AAM_SEAL_B
'      key = AAM_RetrieveSecret("AI_ENGINE", "KEY_OPENAI")
'      AAM_DebugConfig
'
'  Activation path (License Lock owns the fetch; Vault does no network I/O):
'      AAM_Vault_SetFragment <base64 fragment from the license server>
'      AAM_Vault_MigrateSecrets
'
'  Degrading a Seal B feature instead of failing:
'      If Not AAM_Vault_HasFragment() Then
'          MsgBox "AI features unavailable - no connection.", vbInformation
'          Exit Sub
'      End If
' =============================================================================