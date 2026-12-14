Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_AutoBackup.bas  |  AccessAdvancedMods  |  Mod #5 - Auto-Backup
'  Tier    : 1 - Core
'  Version : 1.0
'
'  Startup Position : Step 5 (first non-foundation mod, after Dependency Doctor)
'  Depends On       : AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger,
'                     AAM_DepDoctor
'  Registry ModID   : AUTO_BACKUP   (seeded by Bootstrap: v1.0, enabled, Tier 1,
'                                    DEPENDS_ON=DEP_DOCTOR, INIT_ORDER=5)
'  Called By        : AAM_Bootstrap_Run (via Application.Run)
'
'  Purpose
'  -------
'  Time-scheduled file backup of the host database with integrity verification
'  and keep-last-N retention. On startup the mod decides whether a backup is
'  DUE (based on FREQ_HOURS since the last successful backup); if so it copies
'  the source file into the backup folder, computes a CRC32 checksum, appends a
'  manifest line, and prunes the oldest backups beyond KEEP_LAST_N.
'
'  Design notes
'  ------------
'  - Backup failures NEVER block startup. The worst outcome of a failed backup
'    is a WARNING in AAM_tbl_ErrorLog and LAST_RESULT=FAIL; Bootstrap continues.
'  - SOURCE_PATH blank => backs up Application.CurrentProject.FullName (the
'    front-end). For production, point SOURCE_PATH at the *backend* .accdb so
'    you are copying a static, unlocked file. A front-end opened shared can
'    usually be copied; one opened exclusive cannot and yields a WARNING.
'  - BACKUP_FOLDER blank => <CurrentProject.Path>\AAM_Backups (auto-created).
'  - The CRC32 manifest lives in AAM_tbl_FrameworkConfig under AUTO_BACKUP /
'    MANIFEST (a Memo). No private table is created - the single-table rule
'    holds. Retention bounds the manifest to KEEP_LAST_N lines.
'  - CRC32 is computed in 64 KB binary chunks. Files larger than CRC_MAX_MB are
'    recorded with CRC "SKIPPED" so the mod never freezes hashing a huge backend
'    (mirrors the disk-space overflow guard in the Dependency Doctor).
'  - No shared Type was needed: results are surfaced as manifest strings, so
'    AAM_Types.bas is untouched and this mod stays independently importable.
'
'  Manifest line format (pipe-delimited, vbCrLf-separated)
'  -------------------------------------------------------
'      <bareFileName>|<CRC32HEX or SKIPPED>|<sizeBytes>|<yyyy-mm-dd hh:nn:ss>
'
'  Config Keys provisioned in AAM_tbl_FrameworkConfig
'  ---------------------------------------------------
'  ModName = "AUTO_BACKUP"
'  ConfigKey = "VERSION"           ConfigValue = "1.0"          IsEncrypted=False
'  ConfigKey = "IS_ENABLED"        ConfigValue = "True"         IsEncrypted=False
'  ConfigKey = "SOURCE_PATH"       ConfigValue = ""             IsEncrypted=False
'  ConfigKey = "BACKUP_FOLDER"     ConfigValue = ""             IsEncrypted=False
'  ConfigKey = "FREQ_HOURS"        ConfigValue = "24"           IsEncrypted=False
'  ConfigKey = "KEEP_LAST_N"       ConfigValue = "7"            IsEncrypted=False
'  ConfigKey = "VERIFY_CRC"        ConfigValue = "True"         IsEncrypted=False
'  ConfigKey = "CRC_MAX_MB"        ConfigValue = "100"          IsEncrypted=False
'  ConfigKey = "LAST_BACKUP"       ConfigValue = <serial str>   IsEncrypted=False
'  ConfigKey = "LAST_BACKUP_DISP"  ConfigValue = <readable>     IsEncrypted=False
'  ConfigKey = "LAST_RESULT"       ConfigValue = "PENDING"      IsEncrypted=False
'  ConfigKey = "MANIFEST"          ConfigValue = <multi-line>   IsEncrypted=False
'
'  Public API quick-reference
'  --------------------------
'  AAM_AutoBackup_RunScheduled()            -> Boolean (runs only if DUE)
'  AAM_AutoBackup_RunBackup([bForce])       -> Boolean (force ignores schedule)
'  AAM_AutoBackup_IsDue()                   -> Boolean
'  AAM_AutoBackup_PurgeOld()                -> Long    (count deleted)
'  AAM_AutoBackup_GetBackupCount()          -> Long
'  AAM_AutoBackup_GetBackupList(aOut())     -> Long    (fills manifest lines)
'  AAM_AutoBackup_GetLatestBackup()         -> String  (full path or "")
'  AAM_AutoBackup_VerifyBackup(sPath)       -> Boolean (CRC matches manifest)
'  AAM_AutoBackup_GetReport()               -> String  (formatted summary)
'  AAM_AutoBackup_DebugDump                 -> prints report to Immediate Window
'  AAM_AutoBackup_SetSourcePath(sPath)
'  AAM_AutoBackup_SetBackupFolder(sPath)
'  AAM_AutoBackup_SetFrequency(lHours)
'  AAM_AutoBackup_SetKeepLast(lN)
'  AAM_AutoBackup_IsEnabled()               -> Boolean
'  AAM_AutoBackup_GetVersion()              -> String
'  AAM_AutoBackup_IsInitialised()           -> Boolean
'  AAM_Initialize_AUTO_BACKUP               (called by Bootstrap only)
'
'  Deployment Checklist
'  --------------------
'  1. Import AFTER AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger,
'     AAM_DepDoctor.
'  2. Do NOT call AAM_Initialize_AUTO_BACKUP directly - Bootstrap owns it.
'  3. Recommended: point the backup at the backend file -
'        AAM_AutoBackup_SetSourcePath "\\server\share\app_be.accdb"
'  4. Optionally set a folder / cadence / retention:
'        AAM_AutoBackup_SetBackupFolder "\\server\share\Backups"
'        AAM_AutoBackup_SetFrequency 24
'        AAM_AutoBackup_SetKeepLast 7
'  5. After any edit: Debug > Compile, then save and reopen the database.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const AB_MOD_NAME   As String = "AUTO_BACKUP"
Private Const AB_VERSION    As String = "1.0"
Private Const AB_CHUNK      As Long = 65536          ' 64 KB CRC read block
Private Const AB_PIPE       As String = "|"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised As Boolean
Private m_IsEnabled   As Boolean

Private m_Crc32Table(0 To 255) As Long
Private m_TableBuilt           As Boolean


' =============================================================================
'  SECTION 1 - INITIALISATION
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_Initialize_AUTO_BACKUP
'  Called by the Bootstrap Orchestrator as Step 5.
'  Safe to call manually from the Immediate Window during development.
' ---------------------------------------------------------------------------
Public Sub AAM_Initialize_AUTO_BACKUP()
    On Error GoTo ErrHandler

    ' Seed config keys (idempotent - inserts only if absent)
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "VERSION", AB_VERSION, False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "SOURCE_PATH", "", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "BACKUP_FOLDER", "", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "FREQ_HOURS", "24", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "KEEP_LAST_N", "7", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "VERIFY_CRC", "True", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "CRC_MAX_MB", "100", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "LAST_BACKUP", "", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "LAST_BACKUP_DISP", "", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "LAST_RESULT", "PENDING", False
    AAM_Bootstrap_UpsertConfig AB_MOD_NAME, "MANIFEST", "", False

    m_IsEnabled = (UCase(Trim( _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")

    If Not m_IsEnabled Then
        AAM_ErrLog_Info AB_MOD_NAME, "AAM_Initialize_AUTO_BACKUP", _
            "Auto-Backup is disabled - no scheduled backup performed."
        m_Initialised = True
        Exit Sub
    End If

    ' Run a backup only if one is due. Never let this block startup.
    Dim bRan As Boolean
    bRan = AAM_AutoBackup_RunScheduled()

    m_Initialised = True
    Debug.Print "[AAM_AutoBackup] Initialised at " & Now() & _
                " - scheduled backup ran: " & bRan

    AAM_ErrLog_Info AB_MOD_NAME, "AAM_Initialize_AUTO_BACKUP", _
        "Auto-Backup v" & AB_VERSION & " online. Scheduled backup ran=" & bRan & _
        ", last result=" & AAM_Bootstrap_GetConfig(AB_MOD_NAME, "LAST_RESULT", "PENDING")

    Exit Sub

ErrHandler:
    m_Initialised = False
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_Initialize_AUTO_BACKUP", _
        Err.Number, Err.Description, "CRITICAL"
    Debug.Print "[AAM_AutoBackup] CRITICAL: Init failed. " & _
                Err.Number & ": " & Err.Description
End Sub


' =============================================================================
'  SECTION 2 - SCHEDULING + ENGINE
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_AutoBackup_IsDue
'  True if (Now - LAST_BACKUP) in hours >= FREQ_HOURS, or no prior backup,
'  or FREQ_HOURS = 0 (back up every startup). LAST_BACKUP is stored as a
'  locale-invariant date serial via Str()/Val() to avoid ACE/locale date traps.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_IsDue() As Boolean
    On Error GoTo ErrHandler

    If Not AAM_AutoBackup_IsEnabled() Then
        AAM_AutoBackup_IsDue = False
        Exit Function
    End If

    Dim dFreq As Double
    Dim dLast As Double
    Dim sLast As String

    dFreq = Val(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "FREQ_HOURS", "24"))
    sLast = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "LAST_BACKUP", ""))

    If Len(sLast) = 0 Then
        AAM_AutoBackup_IsDue = True          ' never backed up
        Exit Function
    End If

    If dFreq <= 0 Then
        AAM_AutoBackup_IsDue = True           ' back up every startup
        Exit Function
    End If

    dLast = Val(sLast)                        ' date serial
    AAM_AutoBackup_IsDue = (((CDbl(Now()) - dLast) * 24#) >= dFreq)
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_IsDue", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_IsDue = False              ' on doubt, do not force a backup
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_RunScheduled
'  Runs a backup only if one is due. Returns True if a backup was performed
'  successfully; False if skipped (not due / disabled) or if it failed.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_RunScheduled() As Boolean
    On Error GoTo ErrHandler

    If Not AAM_AutoBackup_IsDue() Then
        AAM_AutoBackup_RunScheduled = False
        Exit Function
    End If

    AAM_AutoBackup_RunScheduled = AAM_AutoBackup_RunBackup(False)
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_RunScheduled", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_RunScheduled = False
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_RunBackup
'  Core engine. Copies the source file into the backup folder, computes CRC32,
'  records the manifest line, then applies keep-last-N retention.
'  bForce = True ignores the schedule (manual / admin backup).
'  Returns True on a verified copy; False on any failure (logged WARNING).
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_RunBackup(Optional ByVal bForce As Boolean = False) As Boolean
    On Error GoTo ErrHandler

    AAM_AutoBackup_RunBackup = False

    If Not AAM_AutoBackup_IsEnabled() Then
        AAM_ErrLog_Info AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
            "Backup requested but mod is disabled - feature not available."
        Exit Function
    End If

    If Not bForce Then
        If Not AAM_AutoBackup_IsDue() Then Exit Function
    End If

    Dim oFSO    As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    ' --- Resolve source file ------------------------------------------------
    Dim sSource As String
    sSource = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "SOURCE_PATH", ""))
    If Len(sSource) = 0 Then sSource = Application.CurrentProject.FullName

    If Not oFSO.FileExists(sSource) Then
        AAM_AB_RecordFail "Source file not found: " & sSource
        AAM_ErrLog_Warning AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
            "Source file not found: " & sSource
        GoTo Cleanup
    End If

    ' --- Resolve / create backup folder ------------------------------------
    Dim sFolder As String
    sFolder = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "BACKUP_FOLDER", ""))
    If Len(sFolder) = 0 Then
        sFolder = Application.CurrentProject.Path & "\AAM_Backups"
    End If
    If Right(sFolder, 1) = "\" Then sFolder = Left(sFolder, Len(sFolder) - 1)

    If Not oFSO.FolderExists(sFolder) Then
        On Error Resume Next
        oFSO.CreateFolder sFolder
        If Err.Number <> 0 Then
            Dim lFErr As Long: lFErr = Err.Number
            Dim sFDsc As String: sFDsc = Err.Description
            On Error GoTo ErrHandler
            AAM_AB_RecordFail "Cannot create backup folder: " & sFolder
            AAM_ErrLog_Warning AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
                "CreateFolder failed (" & lFErr & "): " & sFDsc & " - " & sFolder
            GoTo Cleanup
        End If
        On Error GoTo ErrHandler
    End If

    ' --- Build a timestamped destination name ------------------------------
    Dim sBase As String, sExt As String, sStamp As String, sDestName As String
    Dim sDest As String
    sBase = oFSO.GetBaseName(sSource)
    sExt = oFSO.GetExtensionName(sSource)
    sStamp = Format(Now(), "yyyymmdd_hhnnss")
    sDestName = sBase & "_" & sStamp
    If Len(sExt) > 0 Then sDestName = sDestName & "." & sExt
    sDest = sFolder & "\" & sDestName

    ' --- Copy (overwrite a same-second name if it somehow exists) ----------
    On Error Resume Next
    oFSO.CopyFile sSource, sDest, True
    If Err.Number <> 0 Then
        Dim lCErr As Long: lCErr = Err.Number
        Dim sCDsc As String: sCDsc = Err.Description
        On Error GoTo ErrHandler
        AAM_AB_RecordFail "Copy failed: " & sCDsc
        AAM_ErrLog_Warning AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
            "CopyFile failed (" & lCErr & "): " & sCDsc & _
            ". Source may be open exclusive; consider backing up the backend."
        GoTo Cleanup
    End If
    On Error GoTo ErrHandler

    If Not oFSO.FileExists(sDest) Then
        AAM_AB_RecordFail "Copy reported success but destination is missing."
        AAM_ErrLog_Warning AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
            "Destination missing after copy: " & sDest
        GoTo Cleanup
    End If

    ' --- Integrity: CRC32 of the static copy -------------------------------
    Dim sCrc   As String
    Dim dSize  As Double
    Dim bVerify As Boolean
    bVerify = (UCase(Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "VERIFY_CRC", "True"))) = "TRUE")

    dSize = oFSO.GetFile(sDest).Size

    If bVerify Then
        sCrc = AAM_AB_Crc32File(sDest)        ' "SKIPPED" if over CRC_MAX_MB
    Else
        sCrc = "OFF"
    End If

    ' --- Manifest + schedule stamp -----------------------------------------
    AAM_AB_ManifestAppend sDestName, sCrc, dSize

    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "LAST_BACKUP", Trim(Str(CDbl(Now()))), False
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "LAST_BACKUP_DISP", _
        Format(Now(), "yyyy-mm-dd hh:nn:ss"), False
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "LAST_RESULT", _
        "OK|" & sDestName & "|CRC=" & sCrc, False

    ' --- Retention ----------------------------------------------------------
    AAM_AutoBackup_PurgeOld

    Debug.Print "[AAM_AutoBackup] Backup OK: " & sDestName & _
                "  size=" & CLng(dSize / 1024) & " KB  CRC=" & sCrc
    AAM_ErrLog_Info AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
        "Backup created: " & sDestName & " (CRC=" & sCrc & ", " & _
        CLng(dSize / 1024) & " KB)."

    AAM_AutoBackup_RunBackup = True

Cleanup:
    Set oFSO = Nothing
    Exit Function

ErrHandler:
    AAM_AB_RecordFail "Unhandled error: " & Err.Number & " " & Err.Description
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_RunBackup", _
        Err.Number, Err.Description, "ERROR"
    AAM_AutoBackup_RunBackup = False
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 3 - RETENTION  (keep last N)
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_AutoBackup_PurgeOld
'  Enumerates backup files matching the source base name in the backup folder,
'  sorts newest-first (the yyyymmdd_hhnnss stamp makes lexical = chronological),
'  deletes everything beyond KEEP_LAST_N, then reconciles the manifest to the
'  files that survive on disk. Returns the number of files deleted.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_PurgeOld() As Long
    On Error GoTo ErrHandler

    AAM_AutoBackup_PurgeOld = 0

    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    ' Resolve folder + base name + ext from the configured source
    Dim sSource As String, sFolder As String, sBase As String, sExt As String
    sSource = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "SOURCE_PATH", ""))
    If Len(sSource) = 0 Then sSource = Application.CurrentProject.FullName

    sFolder = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "BACKUP_FOLDER", ""))
    If Len(sFolder) = 0 Then sFolder = Application.CurrentProject.Path & "\AAM_Backups"
    If Right(sFolder, 1) = "\" Then sFolder = Left(sFolder, Len(sFolder) - 1)

    If Not oFSO.FolderExists(sFolder) Then GoTo Cleanup

    sBase = oFSO.GetBaseName(sSource)
    sExt = oFSO.GetExtensionName(sSource)

    ' Collect matching backup file names into a String array
    Dim sPattern As String
    sPattern = sBase & "_*"
    If Len(sExt) > 0 Then sPattern = sPattern & "." & sExt

    Dim aFiles() As String
    Dim nCount   As Long
    nCount = 0
    ReDim aFiles(0)

    Dim sHit As String
    sHit = Dir(sFolder & "\" & sPattern)
    Do While Len(sHit) > 0
        ReDim Preserve aFiles(nCount)
        aFiles(nCount) = sHit
        nCount = nCount + 1
        sHit = Dir()
    Loop

    If nCount = 0 Then GoTo Cleanup

    ' Insertion sort, DESCENDING (newest first).
    ' NOTE: no compound And in the loop guard - inner If breaks the loop
    ' (Section 08 gotcha: VBA does not short-circuit And/Or).
    Dim i As Long, j As Long
    Dim sTmp As String
    For i = 1 To nCount - 1
        sTmp = aFiles(i)
        j = i - 1
        Do While j >= 0
            If aFiles(j) >= sTmp Then Exit Do
            aFiles(j + 1) = aFiles(j)
            j = j - 1
        Loop
        aFiles(j + 1) = sTmp
    Next i

    Dim lKeep As Long
    lKeep = Val(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "KEEP_LAST_N", "7"))
    If lKeep < 1 Then lKeep = 1          ' never delete everything

    Dim lDeleted As Long
    lDeleted = 0

    ' Build a survivor list (first lKeep names) for manifest reconciliation
    Dim sSurvivors As String
    sSurvivors = AB_PIPE
    For i = 0 To nCount - 1
        If i < lKeep Then
            sSurvivors = sSurvivors & aFiles(i) & AB_PIPE
        Else
            On Error Resume Next
            Kill sFolder & "\" & aFiles(i)
            If Err.Number = 0 Then lDeleted = lDeleted + 1
            Err.Clear
            On Error GoTo ErrHandler
        End If
    Next i

    AAM_AB_ManifestReconcile sSurvivors
    AAM_AutoBackup_PurgeOld = lDeleted

    If lDeleted > 0 Then
        Debug.Print "[AAM_AutoBackup] Retention removed " & lDeleted & _
                    " old backup(s); kept " & lKeep & "."
    End If

Cleanup:
    Set oFSO = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_PurgeOld", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_PurgeOld = 0
    Resume Cleanup
End Function


' =============================================================================
'  SECTION 4 - MANIFEST (stored in AAM_tbl_FrameworkConfig / MANIFEST Memo)
' =============================================================================

Private Sub AAM_AB_ManifestAppend(ByVal sFileName As String, _
                                   ByVal sCrc As String, _
                                   ByVal dSize As Double)
    On Error Resume Next
    Dim sCur As String, sLine As String
    sCur = AAM_Bootstrap_GetConfig(AB_MOD_NAME, "MANIFEST", "")
    sLine = sFileName & AB_PIPE & sCrc & AB_PIPE & _
            CStr(CDbl(dSize)) & AB_PIPE & Format(Now(), "yyyy-mm-dd hh:nn:ss")
    If Len(sCur) > 0 Then
        sCur = sCur & vbCrLf & sLine
    Else
        sCur = sLine
    End If
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "MANIFEST", sCur, False
End Sub


' Keep only manifest lines whose file name appears in the survivor list
' (sSurvivors is pipe-bounded, e.g. "|a.accdb|b.accdb|").
Private Sub AAM_AB_ManifestReconcile(ByVal sSurvivors As String)
    On Error Resume Next
    Dim sCur As String
    sCur = AAM_Bootstrap_GetConfig(AB_MOD_NAME, "MANIFEST", "")
    If Len(sCur) = 0 Then Exit Sub

    Dim aLines() As String
    aLines = Split(sCur, vbCrLf)

    Dim sOut As String, sName As String, p As Long
    Dim i As Long
    sOut = ""
    For i = 0 To UBound(aLines)
        If Len(Trim(aLines(i))) > 0 Then
            p = InStr(aLines(i), AB_PIPE)
            If p > 0 Then
                sName = Left(aLines(i), p - 1)
            Else
                sName = aLines(i)
            End If
            If InStr(1, sSurvivors, AB_PIPE & sName & AB_PIPE, vbBinaryCompare) > 0 Then
                If Len(sOut) > 0 Then sOut = sOut & vbCrLf
                sOut = sOut & aLines(i)
            End If
        End If
    Next i

    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "MANIFEST", sOut, False
End Sub


Private Sub AAM_AB_RecordFail(ByVal sMsg As String)
    On Error Resume Next
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "LAST_RESULT", _
        "FAIL|" & Left(sMsg, 200), False
End Sub


' =============================================================================
'  SECTION 5 - CRC32  (table-driven, chunked, late-bound file I/O)
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_AB_Crc32File
'  Returns the CRC32 of a file as an 8-char uppercase hex string.
'  Returns "SKIPPED" if the file exceeds CRC_MAX_MB (guards against freezing
'  on very large backends), or "ERROR" if the file cannot be read.
'  Reads in 64 KB binary chunks; uses a lazily-built lookup table.
' ---------------------------------------------------------------------------
Private Function AAM_AB_Crc32File(ByVal sPath As String) As String
    On Error GoTo ErrHandler

    Dim dMaxMB As Double
    dMaxMB = Val(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "CRC_MAX_MB", "100"))

    Dim oFSO  As Object
    Dim dSize As Double
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    dSize = oFSO.GetFile(sPath).Size
    Set oFSO = Nothing

    If dMaxMB > 0 Then
        If dSize > (dMaxMB * 1024# * 1024#) Then
            AAM_AB_Crc32File = "SKIPPED"
            Exit Function
        End If
    End If

    AAM_AB_BuildCrcTable

    Dim crc    As Long
    Dim f      As Integer
    Dim lLen   As Long
    Dim pos    As Long
    Dim lBlock As Long
    Dim b()    As Byte
    Dim k      As Long

    crc = -1                                   ' &HFFFFFFFF
    f = FreeFile
    Open sPath For Binary Access Read As #f
    lLen = LOF(f)
    pos = 1
    Do While pos <= lLen
        lBlock = AB_CHUNK
        If (lLen - pos + 1) < lBlock Then lBlock = lLen - pos + 1
        ReDim b(1 To lBlock)
        Get #f, pos, b
        For k = 1 To lBlock
            crc = m_Crc32Table((crc Xor CLng(b(k))) And &HFF&) Xor AAM_AB_Rsh8(crc)
        Next k
        pos = pos + lBlock
    Loop
    Close #f

    crc = crc Xor -1                           ' final XOR &HFFFFFFFF
    AAM_AB_Crc32File = Right("00000000" & Hex$(crc), 8)
    Exit Function

ErrHandler:
    On Error Resume Next
    Close #f
    AAM_AB_Crc32File = "ERROR"
End Function


' Build the standard CRC32 lookup table (polynomial &HEDB88320) once per session.
Private Sub AAM_AB_BuildCrcTable()
    If m_TableBuilt Then Exit Sub

    Dim n As Long, k As Long, c As Long
    For n = 0 To 255
        c = n
        For k = 0 To 7
            If (c And 1&) <> 0 Then
                c = &HEDB88320 Xor AAM_AB_Rsh1(c)
            Else
                c = AAM_AB_Rsh1(c)
            End If
        Next k
        m_Crc32Table(n) = c
    Next n

    m_TableBuilt = True
End Sub


' Logical (unsigned) right shift by 1 on a 32-bit Long.
' VBA's "\ 2" sign-extends negatives, which would corrupt the CRC; this clears
' the sign bit, shifts, then restores the shifted top bit at position 30.
Private Function AAM_AB_Rsh1(ByVal v As Long) As Long
    If v >= 0 Then
        AAM_AB_Rsh1 = v \ 2
    Else
        AAM_AB_Rsh1 = (v And &H7FFFFFFF) \ 2 Or &H40000000
    End If
End Function


' Logical (unsigned) right shift by 8 on a 32-bit Long. Same reasoning as Rsh1;
' the shifted top bit lands at position 23.
Private Function AAM_AB_Rsh8(ByVal v As Long) As Long
    If v >= 0 Then
        AAM_AB_Rsh8 = v \ &H100
    Else
        AAM_AB_Rsh8 = (v And &H7FFFFFFF) \ &H100 Or &H800000
    End If
End Function


' =============================================================================
'  SECTION 6 - PUBLIC QUERY API
' =============================================================================

' ---------------------------------------------------------------------------
'  AAM_AutoBackup_GetBackupCount
'  Number of manifest lines currently recorded.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_GetBackupCount() As Long
    On Error Resume Next
    Dim aTmp() As String
    AAM_AutoBackup_GetBackupCount = AAM_AutoBackup_GetBackupList(aTmp)
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_GetBackupList
'  Fills aOut() with the manifest lines (newest last, as appended).
'  Returns the number of entries. Each line:
'      <fileName>|<crc>|<sizeBytes>|<yyyy-mm-dd hh:nn:ss>
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_GetBackupList(aOut() As String) As Long
    On Error GoTo ErrHandler

    Dim sMan As String
    sMan = AAM_Bootstrap_GetConfig(AB_MOD_NAME, "MANIFEST", "")
    If Len(Trim(sMan)) = 0 Then
        AAM_AutoBackup_GetBackupList = 0
        Exit Function
    End If

    Dim aLines() As String
    aLines = Split(sMan, vbCrLf)

    Dim n As Long, i As Long
    n = 0
    ReDim aOut(0)
    For i = 0 To UBound(aLines)
        If Len(Trim(aLines(i))) > 0 Then
            ReDim Preserve aOut(n)
            aOut(n) = aLines(i)
            n = n + 1
        End If
    Next i

    AAM_AutoBackup_GetBackupList = n
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_GetBackupList", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_GetBackupList = 0
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_GetLatestBackup
'  Full path to the most recent backup on disk, or "" if none exists.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_GetLatestBackup() As String
    On Error GoTo ErrHandler

    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    Dim sSource As String, sFolder As String, sBase As String, sExt As String
    sSource = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "SOURCE_PATH", ""))
    If Len(sSource) = 0 Then sSource = Application.CurrentProject.FullName

    sFolder = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "BACKUP_FOLDER", ""))
    If Len(sFolder) = 0 Then sFolder = Application.CurrentProject.Path & "\AAM_Backups"
    If Right(sFolder, 1) = "\" Then sFolder = Left(sFolder, Len(sFolder) - 1)

    If Not oFSO.FolderExists(sFolder) Then GoTo NoneFound

    sBase = oFSO.GetBaseName(sSource)
    sExt = oFSO.GetExtensionName(sSource)

    Dim sPattern As String, sHit As String, sNewest As String
    sPattern = sBase & "_*"
    If Len(sExt) > 0 Then sPattern = sPattern & "." & sExt

    sNewest = ""
    sHit = Dir(sFolder & "\" & sPattern)
    Do While Len(sHit) > 0
        If sHit > sNewest Then sNewest = sHit     ' stamp makes lexical=chrono
        sHit = Dir()
    Loop

    If Len(sNewest) = 0 Then GoTo NoneFound
    AAM_AutoBackup_GetLatestBackup = sFolder & "\" & sNewest
    Set oFSO = Nothing
    Exit Function

NoneFound:
    Set oFSO = Nothing
    AAM_AutoBackup_GetLatestBackup = ""
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_GetLatestBackup", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_GetLatestBackup = ""
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_VerifyBackup
'  Recomputes CRC32 of sPath and compares to its manifest entry.
'  Returns True only if a CRC was recorded, is not SKIPPED/OFF, and matches.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_VerifyBackup(ByVal sPath As String) As Boolean
    On Error GoTo ErrHandler

    AAM_AutoBackup_VerifyBackup = False

    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")
    If Not oFSO.FileExists(sPath) Then
        Set oFSO = Nothing
        Exit Function
    End If

    Dim sName As String
    sName = oFSO.GetFileName(sPath)
    Set oFSO = Nothing

    ' Find the manifest CRC for this file name
    Dim aList() As String, n As Long, i As Long, p As Long
    Dim sExpected As String, sFld() As String
    sExpected = ""
    n = AAM_AutoBackup_GetBackupList(aList)
    For i = 0 To n - 1
        sFld = Split(aList(i), AB_PIPE)
        If UBound(sFld) >= 1 Then
            If sFld(0) = sName Then sExpected = sFld(1)
        End If
    Next i

    If Len(sExpected) = 0 Then Exit Function
    If sExpected = "SKIPPED" Or sExpected = "OFF" Or sExpected = "ERROR" Then Exit Function

    Dim sActual As String
    sActual = AAM_AB_Crc32File(sPath)
    AAM_AutoBackup_VerifyBackup = (StrComp(sActual, sExpected, vbBinaryCompare) = 0)
    Exit Function

ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_VerifyBackup", _
        Err.Number, Err.Description, "WARNING"
    AAM_AutoBackup_VerifyBackup = False
End Function


' ---------------------------------------------------------------------------
'  AAM_AutoBackup_GetReport
'  Formatted multi-line summary suitable for MsgBox or Debug.Print.
' ---------------------------------------------------------------------------
Public Function AAM_AutoBackup_GetReport() As String
    On Error Resume Next

    Dim sb As String
    sb = "=== AAM Auto-Backup Report ===" & vbCrLf
    sb = sb & "Version    : " & AB_VERSION & vbCrLf
    sb = sb & "Enabled    : " & AAM_AutoBackup_IsEnabled() & vbCrLf
    sb = sb & "Source     : " & AAM_AB_EffectiveSource() & vbCrLf
    sb = sb & "Folder     : " & AAM_AB_EffectiveFolder() & vbCrLf
    sb = sb & "Frequency  : every " & _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "FREQ_HOURS", "24") & " hour(s)" & vbCrLf
    sb = sb & "Keep last  : " & _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "KEEP_LAST_N", "7") & vbCrLf
    sb = sb & "Last backup: " & _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "LAST_BACKUP_DISP", "(never)") & vbCrLf
    sb = sb & "Last result: " & _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "LAST_RESULT", "PENDING") & vbCrLf
    sb = sb & "Due now    : " & AAM_AutoBackup_IsDue() & vbCrLf
    sb = sb & String(50, "-") & vbCrLf

    Dim aList() As String, n As Long, i As Long
    n = AAM_AutoBackup_GetBackupList(aList)
    sb = sb & "Backups in manifest: " & n & vbCrLf
    For i = 0 To n - 1
        sb = sb & "  " & aList(i) & vbCrLf
    Next i
    sb = sb & String(50, "-")

    AAM_AutoBackup_GetReport = sb
End Function


Public Sub AAM_AutoBackup_DebugDump()
    Debug.Print AAM_AutoBackup_GetReport()
End Sub


' =============================================================================
'  SECTION 7 - ADMIN SETTERS
' =============================================================================

Public Sub AAM_AutoBackup_SetSourcePath(ByVal sPath As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "SOURCE_PATH", Trim(sPath), False
    Debug.Print "[AAM_AutoBackup] Source path set to: " & sPath
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_SetSourcePath", _
        Err.Number, Err.Description, "ERROR"
End Sub

Public Sub AAM_AutoBackup_SetBackupFolder(ByVal sPath As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "BACKUP_FOLDER", Trim(sPath), False
    Debug.Print "[AAM_AutoBackup] Backup folder set to: " & sPath
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_SetBackupFolder", _
        Err.Number, Err.Description, "ERROR"
End Sub

Public Sub AAM_AutoBackup_SetFrequency(ByVal lHours As Long)
    On Error GoTo ErrHandler
    If lHours < 0 Then lHours = 0
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "FREQ_HOURS", CStr(lHours), False
    Debug.Print "[AAM_AutoBackup] Frequency set to every " & lHours & " hour(s)."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_SetFrequency", _
        Err.Number, Err.Description, "ERROR"
End Sub

Public Sub AAM_AutoBackup_SetKeepLast(ByVal lN As Long)
    On Error GoTo ErrHandler
    If lN < 1 Then lN = 1
    AAM_Bootstrap_WriteConfig AB_MOD_NAME, "KEEP_LAST_N", CStr(lN), False
    Debug.Print "[AAM_AutoBackup] Keep-last-N set to " & lN & "."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write AB_MOD_NAME, "AAM_AutoBackup_SetKeepLast", _
        Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 8 - PUBLIC CONTRACT  (standard mod surface)
' =============================================================================

Public Function AAM_AutoBackup_IsEnabled() As Boolean
    ' Read live from cache so admin toggles take effect without a restart.
    AAM_AutoBackup_IsEnabled = (UCase(Trim( _
        AAM_Bootstrap_GetConfig(AB_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")
End Function

Public Function AAM_AutoBackup_GetVersion() As String
    AAM_AutoBackup_GetVersion = AB_VERSION
End Function

Public Function AAM_AutoBackup_IsInitialised() As Boolean
    AAM_AutoBackup_IsInitialised = m_Initialised
End Function


' =============================================================================
'  PRIVATE HELPERS
' =============================================================================

Private Function AAM_AB_EffectiveSource() As String
    Dim s As String
    s = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "SOURCE_PATH", ""))
    If Len(s) = 0 Then s = Application.CurrentProject.FullName & "  (front-end, default)"
    AAM_AB_EffectiveSource = s
End Function

Private Function AAM_AB_EffectiveFolder() As String
    Dim s As String
    s = Trim(AAM_Bootstrap_GetConfig(AB_MOD_NAME, "BACKUP_FOLDER", ""))
    If Len(s) = 0 Then s = Application.CurrentProject.Path & "\AAM_Backups  (default)"
    AAM_AB_EffectiveFolder = s
End Function


' =============================================================================
'  FORM HOOK  -  Usage patterns
' =============================================================================
'
'  Auto-Backup runs automatically inside AAM_Bootstrap_Run via
'  AAM_Initialize_AUTO_BACKUP - no form code is required for the scheduled
'  backup. The patterns below are optional admin / UX touches.
'
'  Show a one-off "backup now" button on an admin form:
'
'      Private Sub cmdBackupNow_Click()
'          If AAM_AutoBackup_RunBackup(True) Then
'              MsgBox "Backup complete:" & vbCrLf & _
'                     AAM_AutoBackup_GetLatestBackup(), vbInformation, "AAM"
'          Else
'              MsgBox "Backup did not complete - check the error log.", _
'                     vbExclamation, "AAM"
'          End If
'      End Sub
'
'  Verify the newest backup's integrity from a button:
'
'      Private Sub cmdVerify_Click()
'          Dim sLatest As String
'          sLatest = AAM_AutoBackup_GetLatestBackup()
'          If Len(sLatest) = 0 Then
'              MsgBox "No backups found yet.", vbInformation
'          ElseIf AAM_AutoBackup_VerifyBackup(sLatest) Then
'              MsgBox "Integrity OK (CRC32 matches manifest).", vbInformation
'          Else
'              MsgBox "Integrity check FAILED or CRC not recorded.", vbCritical
'          End If
'      End Sub
'
'  Point the backup at the backend once, from an admin form / Immediate Window:
'      AAM_AutoBackup_SetSourcePath "\\server\share\app_be.accdb"
'      AAM_AutoBackup_SetBackupFolder "\\server\share\Backups"
'
'  Dump current state to the Immediate Window:
'      AAM_AutoBackup_DebugDump
' =============================================================================