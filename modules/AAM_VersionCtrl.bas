Option Compare Binary
Option Explicit

' =============================================================================
'  M06: AAM_VersionCtrl.bas  |  AccessAdvancedMods  |  Mod #6 - Mod-Version Control
'  Tier    : 1 - Core
'  Version : 1.0
'
'  Startup Position : Step 6 (after Auto-Backup)
'  Depends On       : AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger,
'                     AAM_DepDoctor
'  Registry ModID   : VERSION_CTRL  (seeded by Bootstrap: enabled, Tier 1,
'                                    DEPENDS_ON=DEP_DOCTOR, INIT_ORDER=6)
'  Called By        : AAM_Bootstrap_Run (via Application.Run)
'
'  Purpose
'  -------
'  Fetches a changelog (from a configurable source), determines the latest
'  published version, compares it to the installed framework version, and
'  surfaces an "update available" prompt with the relevant release notes.
'
'  Design notes
'  ------------
'  - NEVER blocks startup. A fetch/parse failure logs a WARNING and sets
'    LAST_RESULT=FAIL; Bootstrap continues. Disabled => graceful no-op.
'  - Source is configurable (both transports supported):
'        SOURCE_TYPE = "URL"  -> HTTP GET via late-bound MSXML2.ServerXMLHTTP
'        SOURCE_TYPE = "FILE" -> read a backend/UNC text file via late-bound FSO
'    FILE reachability is pre-probed with AAM_DepDoctor_CheckNetPath.
'  - Changelog is plain delimited TEXT (VBA-safe; no JSON parser dependency).
'  - LAST_CHECK is stored as a locale-invariant date serial via Str()/Val()
'    (same trap-avoidance pattern as Auto-Backup's LAST_BACKUP).
'  - All reads go through the Bootstrap cache; no direct table queries.
'  - No secrets are stored, so every value is IsEncrypted=False. (The Vault's
'    authenticated AES-256 path remains the only sanctioned encryption; the
'    legacy XOR path is deprecated and is NOT used here.)
'  - No shared Type and no private table: the single-table rule is preserved
'    (the cached changelog lives in AAM_tbl_FrameworkConfig / CHANGELOG Memo).
'
'  Changelog text format (one entry per line; CR, LF or CRLF tolerated)
'  --------------------------------------------------------------------
'      LATEST=<version>                         (optional explicit latest)
'      <version>|<yyyy-mm-dd>|<release notes>   (newest entry first)
'      # any line starting with '#' is a comment; blank lines ignored
'  Example:
'      LATEST=1.8
'      1.8|2026-05-01|Added Mod-Version Control; startup update prompt.
'      1.7|2026-03-15|Auto-Backup verified; CRC32 manifest.
'  If LATEST= is absent, the version field of the first valid entry is used.
'
'  Config Keys provisioned in AAM_tbl_FrameworkConfig (ModName="VERSION_CTRL")
'  --------------------------------------------------------------------------
'  VERSION           "1.0"      | IS_ENABLED        "True"
'  SOURCE_TYPE       "URL"      | SOURCE_URL        ""
'  SOURCE_FILE       ""         | FREQ_HOURS        "24"
'  HTTP_TIMEOUT_MS   "8000"     | CURRENT_VERSION   ""   (blank => Bootstrap ver)
'  PROMPT_ON_STARTUP "False"    | LATEST_VERSION    ""
'  CHANGELOG         ""  (Memo) | LAST_CHECK        ""   (serial)
'  LAST_CHECK_DISP   ""         | LAST_RESULT       "PENDING"
'
'  Public API quick-reference
'  --------------------------
'  AAM_Initialize_VERSION_CTRL                 (called by Bootstrap only)
'  AAM_VersionCtrl_RunCheck([bForce])          -> Boolean (changelog fetched+parsed)
'  AAM_VersionCtrl_IsDue()                     -> Boolean
'  AAM_VersionCtrl_IsUpdateAvailable()         -> Boolean
'  AAM_VersionCtrl_GetInstalledVersion()       -> String
'  AAM_VersionCtrl_GetLatestVersion()          -> String
'  AAM_VersionCtrl_GetChangelog()              -> String (cached; fetches if empty)
'  AAM_VersionCtrl_GetUpdateNotes()            -> String (notes newer than installed)
'  AAM_VersionCtrl_ShowUpdatePrompt([bForce])  -> Boolean (True if prompt shown)
'  AAM_VersionCtrl_GetReport()                 -> String
'  AAM_VersionCtrl_DebugDump                   (prints report to Immediate Window)
'  AAM_VersionCtrl_SetSourceType(sType)        ("URL" | "FILE")
'  AAM_VersionCtrl_SetSourceUrl(sUrl)
'  AAM_VersionCtrl_SetSourceFile(sPath)
'  AAM_VersionCtrl_SetFrequency(lHours)
'  AAM_VersionCtrl_SetCurrentVersion(sVer)
'  AAM_VersionCtrl_SetPromptOnStartup(bOn)
'  AAM_VersionCtrl_IsEnabled()                 -> Boolean
'  AAM_VersionCtrl_GetVersion()                -> String
'  AAM_VersionCtrl_IsInitialised()             -> Boolean
'
'  Deployment Checklist
'  --------------------
'  1. Import AFTER AAM_Types, AAM_Vault, AAM_Bootstrap, AAM_ErrorLogger,
'     AAM_DepDoctor.
'  2. Do NOT call AAM_Initialize_VERSION_CTRL directly - Bootstrap owns it.
'  3. Point it at a changelog, e.g. one of:
'        AAM_VersionCtrl_SetSourceType "URL"
'        AAM_VersionCtrl_SetSourceUrl  "https://your.server/aam/changelog.txt"
'     or
'        AAM_VersionCtrl_SetSourceType "FILE"
'        AAM_VersionCtrl_SetSourceFile "\\server\share\AAM_changelog.txt"
'  4. Optional: AAM_VersionCtrl_SetFrequency 24 / _SetPromptOnStartup True
'  5. After any edit: Debug > Compile, then save and reopen the database.
' =============================================================================


' ---------------------------------------------------------------------------
'  PRIVATE CONSTANTS
' ---------------------------------------------------------------------------
Private Const VC_MOD_NAME As String = "VERSION_CTRL"
Private Const VC_VERSION  As String = "1.0"
Private Const VC_PIPE     As String = "|"


' ---------------------------------------------------------------------------
'  MODULE-LEVEL STATE
' ---------------------------------------------------------------------------
Private m_Initialised As Boolean
Private m_IsEnabled   As Boolean


' =============================================================================
'  SECTION 1 - INITIALISATION
' =============================================================================

'  M06-S001: AAM_Initialize_VERSION_CTRL
'  Called by the Bootstrap Orchestrator as Step 6. Seeds config keys, then runs
'  a scheduled check. Safe to call from the Immediate Window during development.
Public Sub AAM_Initialize_VERSION_CTRL()
    On Error GoTo ErrHandler

    ' Seed config keys (idempotent - inserts only if absent)
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "VERSION", VC_VERSION, False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "IS_ENABLED", "True", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "SOURCE_TYPE", "URL", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "SOURCE_URL", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "SOURCE_FILE", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "FREQ_HOURS", "24", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "HTTP_TIMEOUT_MS", "8000", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "CURRENT_VERSION", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "PROMPT_ON_STARTUP", "False", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "LATEST_VERSION", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "CHANGELOG", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "LAST_CHECK", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "LAST_CHECK_DISP", "", False
    AAM_Bootstrap_UpsertConfig VC_MOD_NAME, "LAST_RESULT", "PENDING", False

    m_IsEnabled = (UCase(Trim( _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")

    If Not m_IsEnabled Then
        AAM_ErrLog_Info VC_MOD_NAME, "AAM_Initialize_VERSION_CTRL", _
            "Mod-Version Control is disabled - no version check performed."
        m_Initialised = True
        Exit Sub
    End If

    ' Run a check only if due. Never let this block startup.
    Dim bRan As Boolean
    bRan = AAM_VersionCtrl_RunCheck(False)

    ' Optionally surface the prompt at startup (off by default - non-intrusive).
    If bRan Then
        If UCase(Trim(AAM_Bootstrap_GetConfig( _
            VC_MOD_NAME, "PROMPT_ON_STARTUP", "False"))) = "TRUE" Then
            If AAM_VersionCtrl_IsUpdateAvailable() Then
                AAM_VersionCtrl_ShowUpdatePrompt False
            End If
        End If
    End If

    m_Initialised = True
    Debug.Print "[AAM_VersionCtrl] Initialised at " & Now() & _
                " - check ran: " & bRan & ", result=" & _
                AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LAST_RESULT", "PENDING")

    AAM_ErrLog_Info VC_MOD_NAME, "AAM_Initialize_VERSION_CTRL", _
        "Mod-Version Control v" & VC_VERSION & " online. Check ran=" & bRan & _
        ", result=" & AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LAST_RESULT", "PENDING")
    Exit Sub

ErrHandler:
    m_Initialised = False
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_Initialize_VERSION_CTRL", _
        Err.Number, Err.Description, "CRITICAL"
    Debug.Print "[AAM_VersionCtrl] CRITICAL: Init failed. " & _
                Err.Number & ": " & Err.Description
End Sub


' =============================================================================
'  SECTION 2 - SCHEDULING + ENGINE
' =============================================================================

'  M06-F001: AAM_VersionCtrl_IsDue
'  True if (Now - LAST_CHECK) hours >= FREQ_HOURS, never checked, or FREQ=0.
Public Function AAM_VersionCtrl_IsDue() As Boolean
    On Error GoTo ErrHandler

    If Not AAM_VersionCtrl_IsEnabled() Then
        AAM_VersionCtrl_IsDue = False
        Exit Function
    End If

    Dim dFreq As Double, dLast As Double, sLast As String
    dFreq = Val(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "FREQ_HOURS", "24"))
    sLast = Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LAST_CHECK", ""))

    If Len(sLast) = 0 Then
        AAM_VersionCtrl_IsDue = True              ' never checked
        Exit Function
    End If
    If dFreq <= 0 Then
        AAM_VersionCtrl_IsDue = True              ' check every startup
        Exit Function
    End If

    dLast = Val(sLast)                            ' locale-invariant serial
    AAM_VersionCtrl_IsDue = (((CDbl(Now()) - dLast) * 24#) >= dFreq)
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_IsDue", _
        Err.Number, Err.Description, "WARNING"
    AAM_VersionCtrl_IsDue = False
End Function


'  M06-F002: AAM_VersionCtrl_RunCheck
'  Fetches + parses the changelog, caches it, and records the outcome.
'  bForce = True ignores the schedule. Returns True only when a changelog was
'  successfully fetched and parsed; False on skip/disable/failure.
Public Function AAM_VersionCtrl_RunCheck(Optional ByVal bForce As Boolean = False) As Boolean
    On Error GoTo ErrHandler

    AAM_VersionCtrl_RunCheck = False

    If Not AAM_VersionCtrl_IsEnabled() Then
        AAM_ErrLog_Info VC_MOD_NAME, "AAM_VersionCtrl_RunCheck", _
            "Check requested but mod is disabled - feature not available."
        Exit Function
    End If

    If Not bForce Then
        If Not AAM_VersionCtrl_IsDue() Then Exit Function
    End If

    Dim sRaw As String
    sRaw = AAM_VC_FetchChangelog()

    If Len(Trim(sRaw)) = 0 Then
        AAM_VC_StampCheck "FAIL"
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VersionCtrl_RunCheck", _
            "Changelog source returned no content - check SOURCE settings/reachability."
        Exit Function
    End If

    Dim sLatest As String
    sLatest = AAM_VC_ParseLatest(sRaw)

    If Len(sLatest) = 0 Then
        AAM_VC_StampCheck "FAIL"
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VersionCtrl_RunCheck", _
            "Changelog fetched but no version could be parsed - check format."
        Exit Function
    End If

    ' Cache results
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "CHANGELOG", sRaw, False
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "LATEST_VERSION", sLatest, False

    Dim bUpd As Boolean
    bUpd = (AAM_VC_CompareVersions(sLatest, AAM_VC_InstalledVersion()) > 0)

    If bUpd Then
        AAM_VC_StampCheck "UPDATE_AVAILABLE"
    Else
        AAM_VC_StampCheck "UP_TO_DATE"
    End If

    AAM_ErrLog_Info VC_MOD_NAME, "AAM_VersionCtrl_RunCheck", _
        "Check OK. installed=" & AAM_VC_InstalledVersion() & _
        ", latest=" & sLatest & ", updateAvailable=" & bUpd

    AAM_VersionCtrl_RunCheck = True
    Exit Function

ErrHandler:
    AAM_VC_StampCheck "FAIL"
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_RunCheck", _
        Err.Number, Err.Description, "WARNING"
    AAM_VersionCtrl_RunCheck = False
End Function


'  M06-S009: AAM_VC_StampCheck (private)
'  Records LAST_CHECK (serial), LAST_CHECK_DISP (readable) and LAST_RESULT.
Private Sub AAM_VC_StampCheck(ByVal sResult As String)
    On Error Resume Next
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "LAST_CHECK", _
        Trim(Str(CDbl(Now()))), False
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "LAST_CHECK_DISP", _
        Format(Now(), "yyyy-mm-dd hh:nn:ss"), False
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "LAST_RESULT", sResult, False
End Sub


' =============================================================================
'  SECTION 3 - SOURCE FETCHERS  (late-bound)
' =============================================================================

'  M06-F013: AAM_VC_FetchChangelog (private)
'  Dispatches to the configured transport. Returns "" on any failure.
Private Function AAM_VC_FetchChangelog() As String
    On Error GoTo ErrHandler

    Dim sType As String
    sType = UCase(Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_TYPE", "URL")))

    If sType = "FILE" Then
        AAM_VC_FetchChangelog = AAM_VC_FetchFromFile( _
            Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_FILE", "")))
    Else
        AAM_VC_FetchChangelog = AAM_VC_FetchFromUrl( _
            Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_URL", "")))
    End If
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VC_FetchChangelog", _
        Err.Number, Err.Description, "WARNING"
    AAM_VC_FetchChangelog = ""
End Function


'  M06-F014: AAM_VC_FetchFromUrl (private)
'  HTTP GET via late-bound MSXML2.ServerXMLHTTP. Returns body on HTTP 200.
Private Function AAM_VC_FetchFromUrl(ByVal sUrl As String) As String
    On Error GoTo ErrHandler

    AAM_VC_FetchFromUrl = ""
    If Len(sUrl) = 0 Then
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VC_FetchFromUrl", _
            "SOURCE_URL is blank while SOURCE_TYPE=URL."
        Exit Function
    End If

    Dim lTo As Long
    lTo = CLng(Val(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "HTTP_TIMEOUT_MS", "8000")))
    If lTo <= 0 Then lTo = 8000

    Dim oHttp As Object
    Set oHttp = CreateObject("MSXML2.ServerXMLHTTP")

    On Error Resume Next
    oHttp.setTimeouts lTo, lTo, lTo, lTo          ' resolve/connect/send/receive
    On Error GoTo ErrHandler

    oHttp.Open "GET", sUrl, False                 ' synchronous
    oHttp.send

    If oHttp.Status = 200 Then
        AAM_VC_FetchFromUrl = oHttp.responseText
    Else
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VC_FetchFromUrl", _
            "HTTP " & oHttp.Status & " from " & sUrl
    End If

    Set oHttp = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VC_FetchFromUrl", _
        Err.Number, Err.Description, "WARNING"
    Set oHttp = Nothing
    AAM_VC_FetchFromUrl = ""
End Function


'  M06-F015: AAM_VC_FetchFromFile (private)
'  Reads a UNC/backend text file via late-bound FSO. Pre-probes the parent
'  folder with the Dependency Doctor so an unreachable share fails cleanly.
Private Function AAM_VC_FetchFromFile(ByVal sPath As String) As String
    On Error GoTo ErrHandler

    AAM_VC_FetchFromFile = ""
    If Len(sPath) = 0 Then
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VC_FetchFromFile", _
            "SOURCE_FILE is blank while SOURCE_TYPE=FILE."
        Exit Function
    End If

    Dim oFSO As Object
    Set oFSO = CreateObject("Scripting.FileSystemObject")

    ' Reachability pre-probe (graceful on an offline share).
    Dim sParent As String
    sParent = oFSO.GetParentFolderName(sPath)
    If Len(sParent) > 0 Then
        If Not AAM_DepDoctor_CheckNetPath(sParent) Then
            AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VC_FetchFromFile", _
                "Changelog folder not reachable: " & sParent
            Set oFSO = Nothing
            Exit Function
        End If
    End If

    If Not oFSO.FileExists(sPath) Then
        AAM_ErrLog_Warning VC_MOD_NAME, "AAM_VC_FetchFromFile", _
            "Changelog file not found: " & sPath
        Set oFSO = Nothing
        Exit Function
    End If

    Dim oTs As Object
    Set oTs = oFSO.OpenTextFile(sPath, 1)         ' ForReading=1
    AAM_VC_FetchFromFile = oTs.ReadAll
    oTs.Close

    Set oTs = Nothing
    Set oFSO = Nothing
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VC_FetchFromFile", _
        Err.Number, Err.Description, "WARNING"
    AAM_VC_FetchFromFile = ""
End Function


' =============================================================================
'  SECTION 4 - PARSING + VERSION COMPARE
' =============================================================================

'  M06-F019: AAM_VC_NormalizeLines (private)
'  Returns the raw text split into trimmed lines (CR / LF / CRLF tolerated).
Private Function AAM_VC_NormalizeLines(ByVal sRaw As String) As Variant
    Dim s As String
    s = Replace(sRaw, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    AAM_VC_NormalizeLines = Split(s, vbLf)
End Function


'  M06-F016: AAM_VC_ParseLatest (private)
'  Returns the latest version: explicit "LATEST=" if present, else the version
'  field of the first valid entry line. Returns "" if none found.
Private Function AAM_VC_ParseLatest(ByVal sRaw As String) As String
    On Error GoTo ErrHandler

    Dim aLines As Variant, i As Long, sLine As String
    Dim aParts As Variant, sFirst As String
    aLines = AAM_VC_NormalizeLines(sRaw)

    For i = LBound(aLines) To UBound(aLines)
        sLine = Trim(CStr(aLines(i)))
        If Len(sLine) > 0 Then
            If Left(sLine, 1) <> "#" Then
                If UCase(Left(sLine, 7)) = "LATEST=" Then
                    AAM_VC_ParseLatest = Trim(Mid(sLine, 8))
                    Exit Function
                ElseIf InStr(sLine, VC_PIPE) > 0 Then
                    If Len(sFirst) = 0 Then
                        aParts = Split(sLine, VC_PIPE)
                        sFirst = Trim(CStr(aParts(0)))
                    End If
                End If
            End If
        End If
    Next i

    AAM_VC_ParseLatest = sFirst
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VC_ParseLatest", _
        Err.Number, Err.Description, "WARNING"
    AAM_VC_ParseLatest = ""
End Function


'  M06-F017: AAM_VC_NotesNewerThan (private)
'  Concatenates release notes for every entry strictly newer than sInstalled.
Private Function AAM_VC_NotesNewerThan(ByVal sRaw As String, _
                                       ByVal sInstalled As String) As String
    On Error GoTo ErrHandler

    Dim aLines As Variant, i As Long, sLine As String
    Dim aParts As Variant, sVer As String, sDate As String, sNote As String
    Dim sb As String
    aLines = AAM_VC_NormalizeLines(sRaw)

    For i = LBound(aLines) To UBound(aLines)
        sLine = Trim(CStr(aLines(i)))
        If Len(sLine) > 0 Then
            If Left(sLine, 1) <> "#" Then
                If UCase(Left(sLine, 7)) <> "LATEST=" Then
                    If InStr(sLine, VC_PIPE) > 0 Then
                        aParts = Split(sLine, VC_PIPE)
                        sVer = Trim(CStr(aParts(0)))
                        sDate = "": sNote = ""
                        If UBound(aParts) >= 1 Then sDate = Trim(CStr(aParts(1)))
                        If UBound(aParts) >= 2 Then sNote = Trim(CStr(aParts(2)))
                        If AAM_VC_CompareVersions(sVer, sInstalled) > 0 Then
                            sb = sb & "v" & sVer
                            If Len(sDate) > 0 Then sb = sb & " (" & sDate & ")"
                            sb = sb & ": " & sNote & vbCrLf
                        End If
                    End If
                End If
            End If
        End If
    Next i

    AAM_VC_NotesNewerThan = sb
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VC_NotesNewerThan", _
        Err.Number, Err.Description, "WARNING"
    AAM_VC_NotesNewerThan = ""
End Function


'  M06-F018: AAM_VC_CompareVersions (private)
'  Dotted-numeric compare. Returns 1 if sA>sB, -1 if sA<sB, 0 if equal.
'  Tolerates a leading "v" and differing segment counts.
Private Function AAM_VC_CompareVersions(ByVal sA As String, _
                                        ByVal sb As String) As Integer
    Dim A As Variant, b As Variant
    Dim i As Long, nMax As Long, nA As Long, nB As Long
    Dim va As Long, vb As Long

    sA = Trim(sA): sb = Trim(sb)
    If Len(sA) > 0 Then If LCase(Left(sA, 1)) = "v" Then sA = Mid(sA, 2)
    If Len(sb) > 0 Then If LCase(Left(sb, 1)) = "v" Then sb = Mid(sb, 2)

    A = Split(sA, "."): b = Split(sb, ".")
    nA = UBound(A): nB = UBound(b)
    nMax = nA: If nB > nMax Then nMax = nB

    For i = 0 To nMax
        va = 0: vb = 0
        If i <= nA Then va = CLng(Val(CStr(A(i))))
        If i <= nB Then vb = CLng(Val(CStr(b(i))))
        If va > vb Then
            AAM_VC_CompareVersions = 1
            Exit Function
        ElseIf va < vb Then
            AAM_VC_CompareVersions = -1
            Exit Function
        End If
    Next i

    AAM_VC_CompareVersions = 0
End Function


' =============================================================================
'  SECTION 5 - PUBLIC QUERIES + PROMPT
' =============================================================================

'  M06-F003: AAM_VersionCtrl_IsUpdateAvailable
Public Function AAM_VersionCtrl_IsUpdateAvailable() As Boolean
    On Error GoTo ErrHandler
    Dim sLatest As String
    sLatest = Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LATEST_VERSION", ""))
    If Len(sLatest) = 0 Then
        AAM_VersionCtrl_IsUpdateAvailable = False
        Exit Function
    End If
    AAM_VersionCtrl_IsUpdateAvailable = _
        (AAM_VC_CompareVersions(sLatest, AAM_VC_InstalledVersion()) > 0)
    Exit Function
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_IsUpdateAvailable", _
        Err.Number, Err.Description, "WARNING"
    AAM_VersionCtrl_IsUpdateAvailable = False
End Function


'  M06-F020: AAM_VC_InstalledVersion (private)
'  CURRENT_VERSION override if set, otherwise the Bootstrap framework version.
Private Function AAM_VC_InstalledVersion() As String
    Dim s As String
    s = Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "CURRENT_VERSION", ""))
    If Len(s) = 0 Then s = Trim(AAM_Bootstrap_GetVersion())
    AAM_VC_InstalledVersion = s
End Function


'  M06-F005: AAM_VersionCtrl_GetInstalledVersion
Public Function AAM_VersionCtrl_GetInstalledVersion() As String
    AAM_VersionCtrl_GetInstalledVersion = AAM_VC_InstalledVersion()
End Function


'  M06-F004: AAM_VersionCtrl_GetLatestVersion
Public Function AAM_VersionCtrl_GetLatestVersion() As String
    AAM_VersionCtrl_GetLatestVersion = _
        Trim(AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LATEST_VERSION", ""))
End Function


'  M06-F006: AAM_VersionCtrl_GetChangelog
'  Returns the cached changelog; fetches once on demand if the cache is empty.
Public Function AAM_VersionCtrl_GetChangelog() As String
    On Error GoTo ErrHandler
    Dim s As String
    s = AAM_Bootstrap_GetConfig(VC_MOD_NAME, "CHANGELOG", "")
    If Len(Trim(s)) = 0 Then
        If AAM_VersionCtrl_RunCheck(True) Then
            s = AAM_Bootstrap_GetConfig(VC_MOD_NAME, "CHANGELOG", "")
        End If
    End If
    AAM_VersionCtrl_GetChangelog = s
    Exit Function
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_GetChangelog", _
        Err.Number, Err.Description, "WARNING"
    AAM_VersionCtrl_GetChangelog = ""
End Function


'  M06-F007: AAM_VersionCtrl_GetUpdateNotes
'  Release notes for every cached version newer than the installed one.
Public Function AAM_VersionCtrl_GetUpdateNotes() As String
    AAM_VersionCtrl_GetUpdateNotes = AAM_VC_NotesNewerThan( _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "CHANGELOG", ""), _
        AAM_VC_InstalledVersion())
End Function


'  M06-F008: AAM_VersionCtrl_ShowUpdatePrompt
'  Shows an "update available" MsgBox. bForce=True re-checks first.
'  Returns True only when an update prompt was actually shown.
Public Function AAM_VersionCtrl_ShowUpdatePrompt(Optional ByVal bForce As Boolean = False) As Boolean
    On Error GoTo ErrHandler

    AAM_VersionCtrl_ShowUpdatePrompt = False

    If Not AAM_VersionCtrl_IsEnabled() Then Exit Function
    If bForce Then AAM_VersionCtrl_RunCheck True

    Dim sInstalled As String, sLatest As String
    sInstalled = AAM_VC_InstalledVersion()
    sLatest = AAM_VersionCtrl_GetLatestVersion()

    If AAM_VersionCtrl_IsUpdateAvailable() Then
        Dim sNotes As String, sMsg As String
        sNotes = AAM_VersionCtrl_GetUpdateNotes()
        If Len(sNotes) > 900 Then sNotes = Left(sNotes, 900) & "..."

        sMsg = "An update is available." & vbCrLf & vbCrLf & _
               "Installed : v" & sInstalled & vbCrLf & _
               "Latest    : v" & sLatest & vbCrLf & vbCrLf & _
               "What's new:" & vbCrLf & sNotes
        MsgBox sMsg, vbInformation + vbOKOnly, "AAM - Update Available"
        AAM_VersionCtrl_ShowUpdatePrompt = True
    ElseIf bForce Then
        MsgBox "You are up to date (v" & sInstalled & ").", _
               vbInformation + vbOKOnly, "AAM - Up To Date"
    End If
    Exit Function

ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_ShowUpdatePrompt", _
        Err.Number, Err.Description, "WARNING"
    AAM_VersionCtrl_ShowUpdatePrompt = False
End Function


' =============================================================================
'  SECTION 6 - REPORT
' =============================================================================

'  M06-F009: AAM_VersionCtrl_GetReport
Public Function AAM_VersionCtrl_GetReport() As String
    On Error Resume Next
    Dim sb As String
    sb = "=== AAM Mod-Version Control Report ===" & vbCrLf
    sb = sb & "Version     : " & VC_VERSION & vbCrLf
    sb = sb & "Enabled     : " & AAM_VersionCtrl_IsEnabled() & vbCrLf
    sb = sb & "Source type : " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_TYPE", "URL") & vbCrLf
    sb = sb & "Source URL  : " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_URL", "") & vbCrLf
    sb = sb & "Source file : " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "SOURCE_FILE", "") & vbCrLf
    sb = sb & "Frequency   : every " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "FREQ_HOURS", "24") & " hour(s)" & vbCrLf
    sb = sb & "Installed   : v" & AAM_VC_InstalledVersion() & vbCrLf
    sb = sb & "Latest      : v" & AAM_VersionCtrl_GetLatestVersion() & vbCrLf
    sb = sb & "Update avail: " & AAM_VersionCtrl_IsUpdateAvailable() & vbCrLf
    sb = sb & "Last check  : " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LAST_CHECK_DISP", "(never)") & vbCrLf
    sb = sb & "Last result : " & _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "LAST_RESULT", "PENDING") & vbCrLf
    sb = sb & "Due now     : " & AAM_VersionCtrl_IsDue() & vbCrLf
    sb = sb & String(50, "-") & vbCrLf
    sb = sb & "Update notes:" & vbCrLf & AAM_VersionCtrl_GetUpdateNotes()
    AAM_VersionCtrl_GetReport = sb
End Function


'  M06-S002: AAM_VersionCtrl_DebugDump
Public Sub AAM_VersionCtrl_DebugDump()
    Debug.Print AAM_VersionCtrl_GetReport()
End Sub


' =============================================================================
'  SECTION 7 - ADMIN SETTERS
' =============================================================================

'  M06-S003: AAM_VersionCtrl_SetSourceType  ("URL" | "FILE")
Public Sub AAM_VersionCtrl_SetSourceType(ByVal sType As String)
    On Error GoTo ErrHandler
    Dim s As String
    s = UCase(Trim(sType))
    If s <> "FILE" Then s = "URL"
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "SOURCE_TYPE", s, False
    Debug.Print "[AAM_VersionCtrl] Source type set to: " & s
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetSourceType", _
        Err.Number, Err.Description, "ERROR"
End Sub


'  M06-S004: AAM_VersionCtrl_SetSourceUrl
Public Sub AAM_VersionCtrl_SetSourceUrl(ByVal sUrl As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "SOURCE_URL", Trim(sUrl), False
    Debug.Print "[AAM_VersionCtrl] Source URL set to: " & sUrl
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetSourceUrl", _
        Err.Number, Err.Description, "ERROR"
End Sub


'  M06-S005: AAM_VersionCtrl_SetSourceFile
Public Sub AAM_VersionCtrl_SetSourceFile(ByVal sPath As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "SOURCE_FILE", Trim(sPath), False
    Debug.Print "[AAM_VersionCtrl] Source file set to: " & sPath
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetSourceFile", _
        Err.Number, Err.Description, "ERROR"
End Sub


'  M06-S006: AAM_VersionCtrl_SetFrequency
Public Sub AAM_VersionCtrl_SetFrequency(ByVal lHours As Long)
    On Error GoTo ErrHandler
    If lHours < 0 Then lHours = 0
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "FREQ_HOURS", CStr(lHours), False
    Debug.Print "[AAM_VersionCtrl] Frequency set to every " & lHours & " hour(s)."
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetFrequency", _
        Err.Number, Err.Description, "ERROR"
End Sub


'  M06-S007: AAM_VersionCtrl_SetCurrentVersion
'  Override the installed-version baseline (blank => use Bootstrap version).
Public Sub AAM_VersionCtrl_SetCurrentVersion(ByVal sVer As String)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "CURRENT_VERSION", Trim(sVer), False
    Debug.Print "[AAM_VersionCtrl] Current version override set to: " & sVer
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetCurrentVersion", _
        Err.Number, Err.Description, "ERROR"
End Sub


'  M06-S008: AAM_VersionCtrl_SetPromptOnStartup
Public Sub AAM_VersionCtrl_SetPromptOnStartup(ByVal bOn As Boolean)
    On Error GoTo ErrHandler
    AAM_Bootstrap_WriteConfig VC_MOD_NAME, "PROMPT_ON_STARTUP", CStr(bOn), False
    Debug.Print "[AAM_VersionCtrl] Prompt-on-startup set to: " & bOn
    Exit Sub
ErrHandler:
    AAM_ErrLog_Write VC_MOD_NAME, "AAM_VersionCtrl_SetPromptOnStartup", _
        Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 8 - PUBLIC CONTRACT  (standard mod surface)
' =============================================================================

'  M06-F010: AAM_VersionCtrl_IsEnabled
Public Function AAM_VersionCtrl_IsEnabled() As Boolean
    AAM_VersionCtrl_IsEnabled = (UCase(Trim( _
        AAM_Bootstrap_GetConfig(VC_MOD_NAME, "IS_ENABLED", "True"))) = "TRUE")
End Function

'  M06-F011: AAM_VersionCtrl_GetVersion
Public Function AAM_VersionCtrl_GetVersion() As String
    AAM_VersionCtrl_GetVersion = VC_VERSION
End Function

'  M06-F012: AAM_VersionCtrl_IsInitialised
Public Function AAM_VersionCtrl_IsInitialised() As Boolean
    AAM_VersionCtrl_IsInitialised = m_Initialised
End Function


' =============================================================================
'  FORM HOOK  -  Usage patterns
' =============================================================================
'
'  The scheduled check runs automatically inside AAM_Bootstrap_Run via
'  AAM_Initialize_VERSION_CTRL - no form code is required. The patterns below
'  are optional admin / UX touches.
'
'  Show the update prompt on demand (e.g. a switchboard "Check for updates"):
'
'      Private Sub cmdCheckUpdates_Click()
'          AAM_VersionCtrl_ShowUpdatePrompt True   ' force a fresh check first
'      End Sub
'
'  Surface a quiet banner on form load only when an update exists:
'
'      Private Sub Form_Load()
'          If AAM_VersionCtrl_IsUpdateAvailable() Then
'              Me.lblUpdate.Caption = "Update available: v" & _
'                  AAM_VersionCtrl_GetLatestVersion()
'              Me.lblUpdate.Visible = True
'          End If
'      End Sub
'
'  Point it at a changelog once, from an admin form / Immediate Window:
'      AAM_VersionCtrl_SetSourceType "URL"
'      AAM_VersionCtrl_SetSourceUrl  "https://your.server/aam/changelog.txt"
'
'  Dump current state to the Immediate Window:
'      AAM_VersionCtrl_DebugDump
' =============================================================================