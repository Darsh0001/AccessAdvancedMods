Option Compare Binary
Option Explicit

' =============================================================================
'  AccessAdvancedMods (AAM) - Mod #2: Bootstrap Orchestrator
'  File       : AAM_Bootstrap.bas
'  Version    : 1.5  (cache no longer clobbered by no-op seeds; dbSeeChanges on writes)
'
'  Changes from v1.3
'  -----------------
'  - AAM_Bootstrap_ResolveLicenseTier now calls AAM_Vault_VerifyLicense and
'    rejects any license whose HMAC "|SIG=" tag is missing or invalid,
'    defaulting to Tier 1. Tier/expiry parsing is unchanged and still runs
'    only after the signature passes.
'
'  Changes from v1.2
'  -----------------
'  - AAM_Bootstrap_LogStep / AAM_Bootstrap_RawErrorLog: corrected the two
'    field names rs!ErrNumber -> rs!ErrorNumber and rs!ErrDescription ->
'    rs!ErrorDescription to match the canonical AAM_tbl_ErrorLog schema
'    created by AAM_Vault. Previously these writes failed silently under
'    On Error Resume Next, so Bootstrap step logs landed with a blank error
'    number and message.
'  - AAM_Bootstrap_EnsureErrorTable: realigned the fallback table schema to
'    be identical to AAM_Vault's canonical schema (LogTimestamp, ErrorNumber,
'    ErrorDescription, StackHint added). The old divergent schema
'    (ErrorTime / ErrNumber / ErrDescription, no StackHint) was dormant
'    because Vault creates the table first, but would have broken every
'    canonical writer if Bootstrap ever created the table.
'
'  Changes from v1.1
'  -----------------
'  - AAM_Bootstrap_SortMods: changed from Private to Public so VBA runtime
'    can resolve the AAM_ModRecord Type across the call stack. Private subs
'    lose visibility of Public Type memory layout at runtime in Access VBA.
'  - AAM_Bootstrap_SortMods: replaced compound And condition in Do While
'    with a guarded inner If to prevent Subscript Out of Range on j=-1.
'    VBA does not short-circuit boolean expressions -" both sides of And
'    always evaluate regardless of the left-side result.
'  - EnsureConfigTable: ConfigValue field AllowZeroLength explicitly set
'    to True so empty strings (e.g. DEPENDS_ON for root mods) are accepted.
'
'  Description
'  -----------
'  Central startup conductor. Creates and validates AAM_tbl_FrameworkConfig,
'  reads the mod registry, resolves dependency order, and calls Initialize_
'  on every enabled, licensed mod. Eliminates all self-heal boilerplate
'  from individual mods.
'
'  Import Order (MANDATORY)
'  ------------------------
'  1. AAM_Types.bas       <- must exist before this module compiles
'  2. AAM_Vault.bas
'  3. AAM_Bootstrap.bas   <- this file
'
'  Startup Position : Step 2 (after Vault, before Error Logger)
'  Depends On       : AAM_Types, AAM_Vault
'  Called By        : AutoExec macro or startup form Form_Open event
'
'  Production Checklist
'  --------------------
'  1. AAM_Types.bas and AAM_Vault.bas must be imported first.
'  2. Call AAM_Bootstrap_Run() once from your startup form Form_Open.
'  3. After any edit: Debug > Compile, then save and reopen the database.
'  4. Never call individual mod Initialize_ subs directly -" Bootstrap owns
'     the startup sequence.
' =============================================================================

' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised      As Boolean
Private m_ConfigCache()    As AAM_ConfigRow    ' type defined in AAM_Types.bas
Private m_CacheCount       As Long
Private m_BootstrapVersion As String
Private m_LicensedTier     As Integer          ' 1=Core 2=Pro 3=Biz 4=Ent

' ---------------------------------------------------------------------------
'  PUBLIC CONSTANTS
' ---------------------------------------------------------------------------
Public Const AAM_MOD_BOOTSTRAP As String = "BOOTSTRAP"
Public Const AAM_MOD_REGISTRY  As String = "REGISTRY"
Public Const AAM_MOD_LICENSE   As String = "LICENSE"
Public Const AAM_CONFIG_TABLE  As String = "AAM_tbl_FrameworkConfig"
Public Const AAM_ERROR_TABLE   As String = "AAM_tbl_ErrorLog"
Public Const AAM_AUDIT_TABLE   As String = "AAM_tbl_AuditLog"

' =============================================================================
'  SECTION 1 - PUBLIC ENTRY POINT
' =============================================================================

' -----------------------------------------------------------------------------
'  AAM_Bootstrap_Run
'  Call once from your AutoExec macro or startup form.
'  Returns True on clean startup; False if a fatal error prevented startup.
'
'  Example (startup form):
'      Private Sub Form_Open(Cancel As Integer)
'          If Not AAM_Bootstrap_Run() Then
'              MsgBox "Framework startup failed. Contact your administrator.", _
'                     vbCritical, "AAM"
'              Cancel = True
'          End If
'      End Sub
' -----------------------------------------------------------------------------
Public Function AAM_Bootstrap_Run() As Boolean
    On Error GoTo ErrHandler

    If m_Initialised Then
        AAM_Bootstrap_Run = True
        Exit Function
    End If

    m_BootstrapVersion = "1.5"

    ' Step 1 - Ensure both permanent tables exist
    If Not AAM_Bootstrap_EnsureConfigTable() Then GoTo FatalExit
    If Not AAM_Bootstrap_EnsureErrorTable() Then GoTo FatalExit

    ' Step 2 - Seed Bootstrap's own config keys and full mod registry
    AAM_Bootstrap_SeedOwnKeys

    ' Step 3 - Load entire config table into in-memory cache
    If Not AAM_Bootstrap_LoadCache() Then GoTo FatalExit

    ' Step 4 - Decrypt and validate license payload
    m_LicensedTier = AAM_Bootstrap_ResolveLicenseTier()

    ' Step 5 - Call Initialize_ on every enabled, licensed, unblocked mod
    If Not AAM_Bootstrap_InitialiseMods() Then GoTo FatalExit

    m_Initialised = True
    AAM_Bootstrap_Run = True
    AAM_Bootstrap_LogStep "BOOTSTRAP", "AAM_Bootstrap_Run", _
        "Framework initialised successfully. Tier=" & m_LicensedTier
    Exit Function

FatalExit:
    AAM_Bootstrap_Run = False
    Exit Function

ErrHandler:
    AAM_Bootstrap_RawErrorLog "AAM_Bootstrap_Run", Err.Number, Err.Description
    AAM_Bootstrap_Run = False
End Function

' =============================================================================
'  SECTION 2 - TABLE CREATION  (Idempotent)
' =============================================================================

Private Function AAM_Bootstrap_EnsureConfigTable() As Boolean
    On Error GoTo ErrHandler

    Dim db     As Object
    Dim tdf    As Object
    Dim fld    As Object
    Dim idx    As Object
    Dim idxFld As Object

    Set db = CurrentDb()

    If AAM_Bootstrap_TableExists(AAM_CONFIG_TABLE) Then
        AAM_Bootstrap_EnsureConfigTable = True
        GoTo Cleanup
    End If

    Set tdf = db.CreateTableDef(AAM_CONFIG_TABLE)

    ' ModName - Text(50)
    Set fld = tdf.CreateField("ModName", 10, 50)    ' dbText=10
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' ConfigKey - Text(100)
    Set fld = tdf.CreateField("ConfigKey", 10, 100)
    fld.AllowZeroLength = False
    tdf.Fields.Append fld

    ' ConfigValue - Text(255)
    ' AllowZeroLength MUST be True -" empty strings are valid (e.g. DEPENDS_ON
    ' for root mods, blank optional settings). Never set this to False.
    Set fld = tdf.CreateField("ConfigValue", 10, 255)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    ' IsEncrypted - Boolean  (dbBoolean=1)
    Set fld = tdf.CreateField("IsEncrypted", 1)
    fld.DefaultValue = "False"
    tdf.Fields.Append fld

    ' LastModified - DateTime  (dbDate=8)
    Set fld = tdf.CreateField("LastModified", 8)
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    ' Composite unique index on ModName + ConfigKey
    Set tdf = db.TableDefs(AAM_CONFIG_TABLE)
    Set idx = tdf.CreateIndex("PK_Config")
    idx.Unique = True
    idx.Primary = True
    Set idxFld = idx.CreateField("ModName")
    idx.Fields.Append idxFld
    Set idxFld = idx.CreateField("ConfigKey")
    idx.Fields.Append idxFld
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    Debug.Print "[AAM_Bootstrap] Created " & AAM_CONFIG_TABLE
    AAM_Bootstrap_EnsureConfigTable = True

Cleanup:
    Set fld = Nothing: Set idx = Nothing
    Set tdf = Nothing: Set idxFld = Nothing
    Set db = Nothing
    Exit Function
ErrHandler:
    AAM_Bootstrap_RawErrorLog "EnsureConfigTable", Err.Number, Err.Description
    AAM_Bootstrap_EnsureConfigTable = False
    Resume Cleanup
End Function

' ---------------------------------------------------------------------------

Private Function AAM_Bootstrap_EnsureErrorTable() As Boolean
    On Error GoTo ErrHandler

    Dim db     As Object
    Dim tdf    As Object
    Dim fld    As Object
    Dim idx    As Object
    Dim idxFld As Object

    Set db = CurrentDb()

    If AAM_Bootstrap_TableExists(AAM_ERROR_TABLE) Then
        AAM_Bootstrap_EnsureErrorTable = True
        GoTo Cleanup
    End If

    Set tdf = db.CreateTableDef(AAM_ERROR_TABLE)

    ' AutoNumber PK
    Set fld = tdf.CreateField("ErrorID", 4)         ' dbLong=4
    fld.Attributes = fld.Attributes Or 16            ' dbAutoIncrField
    tdf.Fields.Append fld

    ' CANONICAL SCHEMA - must be byte-for-byte identical to AAM_Vault's
    ' AAM_EnsureErrorTable. Vault owns this table and normally creates it at
    ' InitOrder 1; this routine is a fallback only. Field names MUST match
    ' Vault exactly (LogTimestamp / ErrorNumber / ErrorDescription / StackHint)
    ' or every canonical writer (Vault, Error Logger) fails silently.
    Set fld = tdf.CreateField("LogTimestamp", 8)     ' dbDate=8
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ModName", 10, 50)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("FunctionName", 10, 100)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ErrorNumber", 4)      ' dbLong=4
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("ErrorDescription", 10, 255)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("StackHint", 10, 255)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("StackTrace", 12, 0)   ' dbMemo=12
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    Set fld = tdf.CreateField("UserName", 10, 100)
    fld.AllowZeroLength = True
    tdf.Fields.Append fld

    db.TableDefs.Append tdf

    ' PK index
    Set tdf = db.TableDefs(AAM_ERROR_TABLE)
    Set idx = tdf.CreateIndex("PK_ErrorLog")
    idx.Primary = True
    Set idxFld = idx.CreateField("ErrorID")
    idx.Fields.Append idxFld
    tdf.Indexes.Append idx

    db.TableDefs.Refresh
    Debug.Print "[AAM_Bootstrap] Created " & AAM_ERROR_TABLE
    AAM_Bootstrap_EnsureErrorTable = True

Cleanup:
    Set fld = Nothing: Set idx = Nothing
    Set tdf = Nothing: Set idxFld = Nothing
    Set db = Nothing
    Exit Function
ErrHandler:
    Debug.Print "FATAL EnsureErrorTable " & Err.Number & " " & Err.Description
    AAM_Bootstrap_EnsureErrorTable = False
    Resume Cleanup
End Function

' =============================================================================
'  SECTION 3 - SEED OWN KEYS  (Self-Heal)
' =============================================================================

Private Sub AAM_Bootstrap_SeedOwnKeys()
    On Error GoTo ErrHandler

    ' Bootstrap's own config row
    AAM_Bootstrap_UpsertConfig AAM_MOD_BOOTSTRAP, "VERSION", "1.5", False, True
    AAM_Bootstrap_UpsertConfig AAM_MOD_BOOTSTRAP, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig AAM_MOD_BOOTSTRAP, "LAST_STARTUP", CStr(Now()), False, True
    AAM_Bootstrap_UpsertConfig AAM_MOD_BOOTSTRAP, "STARTUP_COUNT", _
        CStr(CLng(AAM_Bootstrap_ReadRaw(AAM_MOD_BOOTSTRAP, "STARTUP_COUNT", "0")) + 1), _
        False, True

    ' -----------------------------------------------------------------------
    '  MOD REGISTRY -" one block per mod
    '  Columns: ModID, Version, Enabled, TierRequired, DependsOn, InitOrder
    '  DependsOn: comma-separated ModIDs. Empty string "" for root mods.
    '  InitOrder: drives the call sequence. Must match Architecture Guide.
    ' -----------------------------------------------------------------------
    '                     ModID              Ver     En     Tier  DependsOn         Order
    AAM_Bootstrap_SeedReg "VAULT", "1.0", True, 1, "", 1
    AAM_Bootstrap_SeedReg "ERROR_LOGGER", "1.0", True, 1, "VAULT", 3
    AAM_Bootstrap_SeedReg "DEP_DOCTOR", "1.0", True, 1, "ERROR_LOGGER", 4
    AAM_Bootstrap_SeedReg "AUTO_BACKUP", "1.0", True, 1, "DEP_DOCTOR", 5
    AAM_Bootstrap_SeedReg "VERSION_CTRL", "1.0", True, 1, "DEP_DOCTOR", 6
    AAM_Bootstrap_SeedReg "LICENSE_LOCK", "1.0", False, 2, "VAULT", 7
    AAM_Bootstrap_SeedReg "GATEKEEPER", "1.0", False, 2, "LICENSE_LOCK", 8
    AAM_Bootstrap_SeedReg "AUDIT_TRAIL", "1.0", False, 2, "ERROR_LOGGER", 9
    AAM_Bootstrap_SeedReg "VALIDATION_ENG", "1.0", False, 2, "AUDIT_TRAIL", 10
    AAM_Bootstrap_SeedReg "AESTHETIC_ENG", "1.0", False, 2, "GATEKEEPER", 11
    AAM_Bootstrap_SeedReg "MOD_PREFS", "1.0", False, 2, "GATEKEEPER", 12
    AAM_Bootstrap_SeedReg "NOTIFY_ME", "1.0", False, 2, "GATEKEEPER", 13
    AAM_Bootstrap_SeedReg "HEARTBEAT", "1.0", False, 3, "LICENSE_LOCK", 14
    AAM_Bootstrap_SeedReg "MAINT_LOCK", "1.0", False, 3, "HEARTBEAT", 15
    AAM_Bootstrap_SeedReg "TELEMETRY", "1.0", False, 3, "ERROR_LOGGER", 16
    AAM_Bootstrap_SeedReg "DUPE_SHIELD", "1.0", False, 3, "VALIDATION_ENG", 17
    AAM_Bootstrap_SeedReg "OMNI_SEARCH", "1.0", False, 3, "DEP_DOCTOR", 18
    AAM_Bootstrap_SeedReg "EMAIL_ENGINE", "1.0", False, 3, "ERROR_LOGGER", 19
    AAM_Bootstrap_SeedReg "EXPORT_MASTER", "1.0", False, 3, "GATEKEEPER", 20
    AAM_Bootstrap_SeedReg "REPORT_AUTO", "1.0", False, 3, "EMAIL_ENGINE", 21
    AAM_Bootstrap_SeedReg "AI_CONTEXT", "1.0", False, 4, "GATEKEEPER", 22
    AAM_Bootstrap_SeedReg "AI_ENGINE", "1.0", False, 4, "AI_CONTEXT", 23

    Exit Sub
ErrHandler:
    AAM_Bootstrap_RawErrorLog "SeedOwnKeys", Err.Number, Err.Description
End Sub

Private Sub AAM_Bootstrap_SeedReg(sModID As String, sVer As String, _
        bEnabled As Boolean, iTier As Integer, sDepends As String, iOrder As Integer)
    Dim p As String: p = sModID & "_"
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "MOD_NAME", sModID, False
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "VERSION", sVer, False
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "IS_ENABLED", CStr(bEnabled), False
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "TIER_REQUIRED", CStr(iTier), False
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "DEPENDS_ON", sDepends, False
    AAM_Bootstrap_UpsertConfig AAM_MOD_REGISTRY, p & "INIT_ORDER", CStr(iOrder), False
End Sub

' =============================================================================
'  SECTION 4 - CONFIG CACHE
' =============================================================================

Private Function AAM_Bootstrap_LoadCache() As Boolean
    On Error GoTo ErrHandler

    Dim db As Object
    Dim rs As Object

    Set db = CurrentDb()
    Set rs = db.OpenRecordset("SELECT * FROM " & AAM_CONFIG_TABLE, 2)

    m_CacheCount = 0
    ReDim m_ConfigCache(0)

    Do While Not rs.EOF
        ReDim Preserve m_ConfigCache(m_CacheCount)
        With m_ConfigCache(m_CacheCount)
            .modName = Nz(rs!modName, "")
            .configKey = Nz(rs!configKey, "")
            .isEncrypted = CBool(Nz(rs!isEncrypted, False))
            .LastModified = Nz(rs!LastModified, Now())
            If .isEncrypted Then
                On Error Resume Next
                .configValue = AAM_Decrypt(Nz(rs!configValue, ""))
                If Err.Number <> 0 Then .configValue = Nz(rs!configValue, "")
                On Error GoTo ErrHandler
            Else
                .configValue = Nz(rs!configValue, "")
            End If
        End With
        m_CacheCount = m_CacheCount + 1
        rs.MoveNext
    Loop
    rs.Close

    AAM_Bootstrap_LoadCache = True
Cleanup:
    Set rs = Nothing: Set db = Nothing
    Exit Function
ErrHandler:
    AAM_Bootstrap_RawErrorLog "LoadCache", Err.Number, Err.Description
    AAM_Bootstrap_LoadCache = False
    Resume Cleanup
End Function

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_GetConfig
'  Public read accessor -" all mods call this instead of hitting the table.
'  Returns the cached, already-decrypted value for a ModName/ConfigKey pair.
' ---------------------------------------------------------------------------
Public Function AAM_Bootstrap_GetConfig(sModName As String, sKey As String, _
                                         Optional sDefault As String = "") As String
    Dim i As Long
    For i = 0 To m_CacheCount - 1
        If StrComp(m_ConfigCache(i).modName, sModName, vbBinaryCompare) = 0 And _
           StrComp(m_ConfigCache(i).configKey, sKey, vbBinaryCompare) = 0 Then
            AAM_Bootstrap_GetConfig = m_ConfigCache(i).configValue
            Exit Function
        End If
    Next i
    AAM_Bootstrap_GetConfig = sDefault
End Function

' ---------------------------------------------------------------------------
'  Keeps the in-memory cache in sync after any write
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_RefreshCacheEntry(sModName As String, sKey As String, _
                                            sPlainValue As String, bEncrypted As Boolean)
    Dim i As Long
    For i = 0 To m_CacheCount - 1
        If StrComp(m_ConfigCache(i).modName, sModName, vbBinaryCompare) = 0 And _
           StrComp(m_ConfigCache(i).configKey, sKey, vbBinaryCompare) = 0 Then
            m_ConfigCache(i).configValue = sPlainValue
            m_ConfigCache(i).isEncrypted = bEncrypted
            m_ConfigCache(i).LastModified = Now()
            Exit Sub
        End If
    Next i
    ' Not in cache yet -" append
    ReDim Preserve m_ConfigCache(m_CacheCount)
    With m_ConfigCache(m_CacheCount)
        .modName = sModName
        .configKey = sKey
        .configValue = sPlainValue
        .isEncrypted = bEncrypted
        .LastModified = Now()
    End With
    m_CacheCount = m_CacheCount + 1
End Sub

' =============================================================================
'  SECTION 5 - LICENSE RESOLUTION
' =============================================================================

Private Function AAM_Bootstrap_ResolveLicenseTier() As Integer
    On Error GoTo ErrHandler

    Dim sPayload As String
    sPayload = AAM_Bootstrap_GetConfig(AAM_MOD_LICENSE, "PAYLOAD", "")

    If Len(sPayload) = 0 Then
        AAM_Bootstrap_LogStep "BOOTSTRAP", "ResolveLicenseTier", _
            "No license payload. Defaulting to Tier 1."
        AAM_Bootstrap_ResolveLicenseTier = 1
        Exit Function
    End If

    ' Verify the HMAC signature before trusting any field. A missing or
    ' tampered "|SIG=" tag means the payload is not authentic -> Tier 1.
    If Not AAM_Vault_VerifyLicense(sPayload) Then
        AAM_Bootstrap_LogStep "BOOTSTRAP", "ResolveLicenseTier", _
            "License signature invalid or missing. Defaulting to Tier 1."
        AAM_Bootstrap_ResolveLicenseTier = 1
        Exit Function
    End If

    ' Decrypted payload format:
    '   TIER=2|EXPIRES=2099-12-31|CLIENT=ACME_CORP|SIG=XXXXX
    Dim aParts() As String
    Dim aPair()  As String
    Dim iTier    As Integer
    Dim i        As Integer

    aParts = Split(sPayload, "|")
    iTier = 0

    For i = 0 To UBound(aParts)
        aPair = Split(aParts(i), "=")
        If UBound(aPair) >= 1 Then
            Select Case UCase(Trim(aPair(0)))
                Case "TIER"
                    iTier = CInt(Trim(aPair(1)))
                Case "EXPIRES"
                    Dim dExpiry As Date
                    On Error Resume Next
                    dExpiry = CDate(Trim(aPair(1)))
                    If Err.Number = 0 And dExpiry < Now() Then
                        AAM_Bootstrap_LogStep "BOOTSTRAP", "ResolveLicenseTier", _
                            "License EXPIRED " & aPair(1) & ". Capped to Tier 1."
                        AAM_Bootstrap_ResolveLicenseTier = 1
                        Exit Function
                    End If
                    On Error GoTo ErrHandler
            End Select
        End If
    Next i

    If iTier < 1 Or iTier > 4 Then iTier = 1
    AAM_Bootstrap_LogStep "BOOTSTRAP", "ResolveLicenseTier", "Tier=" & iTier
    AAM_Bootstrap_ResolveLicenseTier = iTier
    Exit Function
ErrHandler:
    AAM_Bootstrap_RawErrorLog "ResolveLicenseTier", Err.Number, Err.Description
    AAM_Bootstrap_ResolveLicenseTier = 1
End Function

Public Function AAM_Bootstrap_GetLicensedTier() As Integer
    AAM_Bootstrap_GetLicensedTier = m_LicensedTier
End Function

' =============================================================================
'  SECTION 6 - MOD INITIALISATION ORCHESTRATION
' =============================================================================

Private Function AAM_Bootstrap_InitialiseMods() As Boolean
    On Error GoTo ErrHandler

    Dim i     As Long
    Dim j     As Integer
    Dim k     As Integer
    Dim nMods As Integer
    Dim aMods() As AAM_ModRecord               ' type from AAM_Types.bas
    nMods = 0
    ReDim aMods(0)

    ' Collect mod records -" any REGISTRY key ending in _MOD_NAME
    For i = 0 To m_CacheCount - 1
        With m_ConfigCache(i)
            If StrComp(.modName, AAM_MOD_REGISTRY, vbBinaryCompare) = 0 Then
                If Right(.configKey, 9) = "_MOD_NAME" Then
                    Dim sId As String
                    sId = .configValue
                    If Len(sId) > 0 And _
                       StrComp(sId, "BOOTSTRAP", vbBinaryCompare) <> 0 Then
                        ReDim Preserve aMods(nMods)
                        With aMods(nMods)
                            .ModID = sId
                            .Version = AAM_Bootstrap_GetConfig(AAM_MOD_REGISTRY, sId & "_VERSION", "0.0")
                            .IsEnabled = CBool(AAM_Bootstrap_GetConfig(AAM_MOD_REGISTRY, sId & "_IS_ENABLED", "False"))
                            .TierReq = CInt(AAM_Bootstrap_GetConfig(AAM_MOD_REGISTRY, sId & "_TIER_REQUIRED", "99"))
                            .DependsOn = AAM_Bootstrap_GetConfig(AAM_MOD_REGISTRY, sId & "_DEPENDS_ON", "")
                            .InitOrder = CInt(AAM_Bootstrap_GetConfig(AAM_MOD_REGISTRY, sId & "_INIT_ORDER", "99"))
                            .CanRun = False
                        End With
                        nMods = nMods + 1
                    End If
                End If
            End If
        End With
    Next i

    If nMods = 0 Then
        AAM_Bootstrap_InitialiseMods = True
        Exit Function
    End If

    AAM_Bootstrap_SortMods aMods, nMods

    ' Resolve CanRun for each mod in sorted order
    Dim aDeps() As String
    Dim sDep    As String
    Dim bDepOK  As Boolean

    For i = 0 To nMods - 1

        ' Tier check
        If aMods(i).TierReq > m_LicensedTier Then
            AAM_Bootstrap_LogStep aMods(i).ModID, "Bootstrap_Init", _
                "SKIP tier=" & aMods(i).TierReq & " > licensed=" & m_LicensedTier
            GoTo NextMod
        End If

        ' Enabled flag
        If Not aMods(i).IsEnabled Then
            AAM_Bootstrap_LogStep aMods(i).ModID, "Bootstrap_Init", "SKIP IsEnabled=False"
            GoTo NextMod
        End If

        ' Dependency chain
        If Len(aMods(i).DependsOn) > 0 Then
            aDeps = Split(aMods(i).DependsOn, ",")
            For k = 0 To UBound(aDeps)
                sDep = Trim(aDeps(k))
                bDepOK = False
                ' VAULT always passes -" it ran before Bootstrap
                If StrComp(sDep, "VAULT", vbBinaryCompare) = 0 Then
                    bDepOK = True
                Else
                    For j = 0 To i - 1
                        If StrComp(aMods(j).ModID, sDep, vbBinaryCompare) = 0 Then
                            bDepOK = aMods(j).CanRun
                            Exit For
                        End If
                    Next j
                End If
                If Not bDepOK Then
                    AAM_Bootstrap_LogStep aMods(i).ModID, "Bootstrap_Init", _
                        "SKIP dep not met: " & sDep
                    GoTo NextMod
                End If
            Next k
        End If

        aMods(i).CanRun = True

NextMod:
    Next i

    ' Call Initialize_ for every cleared mod
    For i = 0 To nMods - 1
        If aMods(i).CanRun Then AAM_Bootstrap_CallInitialize aMods(i).ModID
    Next i

    AAM_Bootstrap_InitialiseMods = True
    Exit Function
ErrHandler:
    AAM_Bootstrap_RawErrorLog "InitialiseMods", Err.Number, Err.Description
    AAM_Bootstrap_InitialiseMods = False
End Function

' ---------------------------------------------------------------------------
'  Calls AAM_Initialize_<ModID> via Application.Run.
'  Err 2517 (proc not found) = mod stub not yet imported -" warning, not fatal.
' ---------------------------------------------------------------------------
Private Sub AAM_Bootstrap_CallInitialize(sModID As String)
    On Error GoTo ErrHandler
    Dim sProc As String
    sProc = "AAM_Initialize_" & sModID
    AAM_Bootstrap_LogStep sModID, "Bootstrap_Init", "Calling " & sProc
    Application.Run sProc
    AAM_Bootstrap_LogStep sModID, "Bootstrap_Init", sProc & " completed OK"
    Exit Sub
ErrHandler:
    If Err.Number = 2517 Then
        AAM_Bootstrap_LogStep sModID, "Bootstrap_Init", _
            "WARNING: " & sProc & " not found (not yet installed)"
    Else
        AAM_Bootstrap_RawErrorLog "CallInitialize[" & sModID & "]", _
                                   Err.Number, Err.Description
    End If
End Sub

' ---------------------------------------------------------------------------
'  Insertion sort on InitOrder ascending.
'
'  IMPORTANT -" must be Public, not Private.
'  VBA requires any Sub/Function that uses a Public Type (as parameter OR
'  local variable) to be Public itself, otherwise the runtime cannot resolve
'  the Type's memory layout across the call stack.
'
'  IMPORTANT -" Do While uses a guarded inner If, not a compound And.
'  VBA does not short-circuit boolean expressions. Both sides of And always
'  evaluate, so "j >= 0 And aMods(j).InitOrder > x" crashes when j = -1
'  because aMods(-1) is evaluated regardless of the left-side result.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_SortMods(aMods() As AAM_ModRecord, n As Integer)
    Dim i   As Integer
    Dim j   As Integer
    Dim tmp As AAM_ModRecord
    For i = 1 To n - 1
        tmp = aMods(i)
        j = i - 1
        Do While j >= 0
            If aMods(j).InitOrder <= tmp.InitOrder Then Exit Do
            aMods(j + 1) = aMods(j)
            j = j - 1
        Loop
        aMods(j + 1) = tmp
    Next i
End Sub

' =============================================================================
'  SECTION 7 - CONFIG TABLE READ / WRITE  (public API for all mods)
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_UpsertConfig
'  Idempotent seed: inserts if absent, leaves existing rows alone unless
'  bForceUpdate=True. Cache is kept in sync on every write.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_UpsertConfig(sModName As String, sKey As String, _
        sValue As String, bEncrypted As Boolean, Optional bForceUpdate As Boolean = False)
    On Error GoTo ErrHandler

    Dim db      As Object
    Dim rs      As Object
    Dim sSQL    As String
    Dim sStored As String

    Set db = CurrentDb()
    sSQL = "SELECT * FROM " & AAM_CONFIG_TABLE & _
           " WHERE ModName='" & AAM_Bootstrap_SafeStr(sModName) & "'" & _
           " AND ConfigKey='" & AAM_Bootstrap_SafeStr(sKey) & "'"
    Set rs = db.OpenRecordset(sSQL, 2, 512)

    If bEncrypted Then
        On Error Resume Next
        sStored = AAM_Encrypt(sValue)
        If Err.Number <> 0 Then sStored = sValue
        On Error GoTo ErrHandler
    Else
        sStored = sValue
    End If

    If rs.EOF Then
        rs.AddNew
        rs!modName = sModName
        rs!configKey = sKey
        rs!configValue = sStored
        rs!isEncrypted = bEncrypted
        rs!LastModified = Now()
        rs.Update
        ' Sync cache only on an actual write.
        AAM_Bootstrap_RefreshCacheEntry sModName, sKey, sValue, bEncrypted
    ElseIf bForceUpdate Then
        rs.Edit
        rs!configValue = sStored
        rs!isEncrypted = bEncrypted
        rs!LastModified = Now()
        rs.Update
        ' Sync cache only on an actual write.
        AAM_Bootstrap_RefreshCacheEntry sModName, sKey, sValue, bEncrypted
    End If
    ' NOTE: a no-op upsert (row exists, bForceUpdate=False) must NOT touch the
    ' cache - otherwise startup seeding overwrites the persisted value with the
    ' default it tried (and skipped) to write.

Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Sub
ErrHandler:
    AAM_Bootstrap_RawErrorLog "UpsertConfig[" & sModName & "." & sKey & "]", _
                               Err.Number, Err.Description
    Resume Cleanup
End Sub

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_WriteConfig
'  Unconditional write -" always overwrites. Use for runtime updates.
'  Use UpsertConfig (bForceUpdate=False) for first-run seeding.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_WriteConfig(sModName As String, sKey As String, _
                                      sValue As String, bEncrypted As Boolean)
    AAM_Bootstrap_UpsertConfig sModName, sKey, sValue, bEncrypted, True
End Sub

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_ReadRaw
'  Direct table read, bypassing cache. Use before LoadCache has run.
'  Returns sDefault if row is absent.
' ---------------------------------------------------------------------------
Public Function AAM_Bootstrap_ReadRaw(sModName As String, sKey As String, _
                                       Optional sDefault As String = "") As String
    On Error GoTo ErrHandler
    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object
    Set rs = db.OpenRecordset( _
        "SELECT ConfigValue, IsEncrypted FROM " & AAM_CONFIG_TABLE & _
        " WHERE ModName='" & AAM_Bootstrap_SafeStr(sModName) & "'" & _
        " AND ConfigKey='" & AAM_Bootstrap_SafeStr(sKey) & "'", 2)

    If rs.EOF Then
        AAM_Bootstrap_ReadRaw = sDefault
    ElseIf CBool(Nz(rs!isEncrypted, False)) Then
        On Error Resume Next
        AAM_Bootstrap_ReadRaw = AAM_Decrypt(Nz(rs!configValue, ""))
        If Err.Number <> 0 Then AAM_Bootstrap_ReadRaw = Nz(rs!configValue, sDefault)
        On Error GoTo ErrHandler
    Else
        AAM_Bootstrap_ReadRaw = Nz(rs!configValue, sDefault)
    End If
Cleanup:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    Exit Function
ErrHandler:
    AAM_Bootstrap_ReadRaw = sDefault
    Resume Cleanup
End Function

' =============================================================================
'  SECTION 8 - LOGGING
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_LogStep
'  Writes an informational or error record to AAM_tbl_ErrorLog.
'  ErrorNumber = 0 means informational (not an error).
'  Used by Bootstrap internally and by other mods during their Initialize_.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_LogStep(sModName As String, sFuncName As String, _
                                  sMessage As String)
    On Error Resume Next   ' Logging must never crash Bootstrap
    Dim db As Object: Set db = CurrentDb()
    Dim rs As Object: Set rs = db.OpenRecordset(AAM_ERROR_TABLE, 2, 512)
    rs.AddNew
    rs!LogTimestamp = Now()
    rs!modName = sModName
    rs!FunctionName = sFuncName
    rs!ErrorNumber = 0
    rs!ErrorDescription = Left(sMessage, 255)
    rs!Username = Environ("USERNAME")
    rs.Update
    rs.Close
    Set rs = Nothing: Set db = Nothing
End Sub

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_RawErrorLog
'  Absolute fallback -" no dependency on any other mod.
'  Always echoes to Immediate Window. Writes to ErrorLog table if it exists.
' ---------------------------------------------------------------------------
Private Sub AAM_Bootstrap_RawErrorLog(sFuncName As String, _
                                       lErrNum As Long, sErrDesc As String)
    On Error Resume Next
    Debug.Print "AAM ERR [" & sFuncName & "] #" & lErrNum & ": " & sErrDesc
    If AAM_Bootstrap_TableExists(AAM_ERROR_TABLE) Then
        Dim db As Object: Set db = CurrentDb()
        Dim rs As Object: Set rs = db.OpenRecordset(AAM_ERROR_TABLE, 2, 512)
        rs.AddNew
        rs!LogTimestamp = Now()
        rs!modName = AAM_MOD_BOOTSTRAP
        rs!FunctionName = sFuncName
        rs!ErrorNumber = lErrNum
        rs!ErrorDescription = Left(sErrDesc, 255)
        rs!Username = Environ("USERNAME")
        rs.Update
        rs.Close
        Set rs = Nothing: Set db = Nothing
    End If
End Sub

' =============================================================================
'  SECTION 9 - UTILITIES
' =============================================================================

Private Function AAM_Bootstrap_TableExists(sName As String) As Boolean
    On Error Resume Next
    Dim db  As Object: Set db = CurrentDb()
    Dim tdf As Object: Set tdf = db.TableDefs(sName)
    AAM_Bootstrap_TableExists = (Err.Number = 0)
    Set tdf = Nothing: Set db = Nothing
    On Error GoTo 0
End Function

Private Function AAM_Bootstrap_SafeStr(s As String) As String
    AAM_Bootstrap_SafeStr = Replace(s, "'", "''")
End Function

' =============================================================================
'  SECTION 10 - PUBLIC CONTRACT  (standard interface every mod must expose)
' =============================================================================

' Bootstrap is always enabled -" it is infrastructure, not a feature
Public Function AAM_Bootstrap_IsEnabled() As Boolean
    AAM_Bootstrap_IsEnabled = True
End Function

Public Function AAM_Bootstrap_GetVersion() As String
    AAM_Bootstrap_GetVersion = m_BootstrapVersion
End Function

Public Function AAM_Bootstrap_IsInitialised() As Boolean
    AAM_Bootstrap_IsInitialised = m_Initialised
End Function

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_SetModEnabled
'  Admin helper -" toggles a mod's IS_ENABLED in the registry and on disk.
'  Change takes effect on next application startup.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_SetModEnabled(sModID As String, bEnabled As Boolean)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig AAM_MOD_REGISTRY, sModID & "_IS_ENABLED", CStr(bEnabled), False
    AAM_Bootstrap_LogStep "BOOTSTRAP", "SetModEnabled", sModID & "=" & CStr(bEnabled)
    Exit Sub
ErrHandler:
    AAM_Bootstrap_RawErrorLog "SetModEnabled", Err.Number, Err.Description
End Sub

' ---------------------------------------------------------------------------
'  AAM_Bootstrap_RegisterMod
'  Allows a new mod to declare itself in the registry on its first Initialize_.
'  Call this from the mod's own Initialize_ sub on first run.
' ---------------------------------------------------------------------------
Public Sub AAM_Bootstrap_RegisterMod(sModID As String, sVersion As String, _
        bEnabled As Boolean, iTierRequired As Integer, _
        sDependsOn As String, iInitOrder As Integer)
    AAM_Bootstrap_SeedReg sModID, sVersion, bEnabled, iTierRequired, sDependsOn, iInitOrder
End Sub

' ---------------------------------------------------------------------------
'  AAM_Initialize_BOOTSTRAP
'  Fulfils the standard Initialize_ contract so Application.Run resolves
'  without error. Bootstrap seeds itself inside Run() -" this is a no-op stub.
' ---------------------------------------------------------------------------
Public Sub AAM_Initialize_BOOTSTRAP()
    AAM_Bootstrap_LogStep "BOOTSTRAP", "AAM_Initialize_BOOTSTRAP", _
        "Self-init stub called (no-op)."
End Sub