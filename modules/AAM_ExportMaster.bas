Attribute VB_Name = "AAM_ExportMaster"
Option Compare Binary
Option Explicit

' =============================================================================
'  AAM_ExportMaster.bas  |  AccessAdvancedMods  |  Mod #20
'  ModID      : EXPORT_MASTER
'  Version    : 1.0
'  Tier       : 3 - Business
'  INIT_ORDER : 20
'  Depends On : GATEKEEPER (soft-optional - role gate fails OPEN when there is
'               no auth context, same contract as MAINT_LOCK)
'
'  Purpose
'  -------
'  One export path for the whole application. A caller names a saved profile
'  (or passes an ad-hoc source), and the mod resolves format, folder, filename,
'  row cap and role gate, writes the file, and records the result.
'
'  Two engines:
'    DELIMITED (CSV / TXT) - written by this mod from a snapshot recordset.
'      Full control over quoting, header row, delimiter, date formatting and
'      encoding. No Import/Export Specification object required, so nothing to
'      ship or recreate on a client machine.
'    DOCMD     (XLSX / HTML / PDF) - DoCmd.TransferSpreadsheet / DoCmd.OutputTo
'      against a temporary QueryDef that is created and dropped per run.
'      Access requires a saved object for these, so raw SQL is wrapped.
'
'  NO NEW TABLE: settings and profiles live in AAM_tbl_FrameworkConfig,
'  consistent with the single-table rule.
'
'  Storage layout in AAM_tbl_FrameworkConfig
'  ----------------------------------------
'  ModName = "EXPORT_MASTER"   own settings (see key list below)
'  ModName = "EXP_PROFILES"    one row per saved export profile
'      ConfigKey   = <PROFILENAME>
'      ConfigValue = pipe-delimited KEY=VALUE tokens:
'        SOURCE=<table or query name>     (mutually exclusive with SQL)
'        SQL=<SELECT ...>                 (wins if both are present)
'        FORMAT=CSV|TXT|XLSX|HTML|PDF     (default DEFAULT_FORMAT)
'        FILENAME=<base name, no extension>
'        FOLDER=<output folder>           (default OUTPUT_FOLDER)
'        HEADERS=1|0                      (default INCLUDE_HEADERS)
'        MAXROWS=<n>                      (default MAX_ROWS; 0 = no cap)
'        ROLE=<required Gatekeeper role>  (default REQUIRE_ROLE)
'      A profile SQL must not contain a literal "|" - that character is the
'      token delimiter. Use a saved query via SOURCE= for such statements.
'
'  Key config entries (ModName=EXPORT_MASTER)
'  ------------------------------------------
'  IS_ENABLED       - Boolean gate (owned by Bootstrap REGISTRY, not this mod)
'  OUTPUT_FOLDER    - default export folder; seeded to <db path>\AAM_Exports
'  DEFAULT_FORMAT   - CSV | TXT | XLSX | HTML | PDF; default "CSV"
'  CSV_DELIMITER    - single character; default ","  (TXT always uses TAB)
'  INCLUDE_HEADERS  - "1"/"0"; default "1"
'  MAX_ROWS         - cap per export; default 50000; "0" = no cap
'  DATE_FORMAT      - applied to date/time fields in DELIMITED exports;
'                     default "yyyy-mm-dd hh:nn:ss" (sort-safe, locale-proof)
'  TIMESTAMP_FILES  - "1"/"0"; appends _yyyymmdd_hhnnss to the base name
'  REQUIRE_ROLE     - global role gate; "ANY" disables it
'  LOG_TO_AUDIT     - "True"/"False"; writes an AUDIT_TRAIL entry per export
'  LAST_FILE        - full path of the last file produced ("NONE" if never)
'  LAST_EXPORT_ON   - locale-invariant date serial (Str/Val pattern)
'  LAST_ROW_COUNT   - rows in the last export
'  LAST_STATUS      - NEVER | OK | FAILED | DENIED
'
'  Public API
'  ----------
'  AAM_Initialize_EXPORT_MASTER()
'  AAM_Export_SetProfile(sName, sSpec)
'  AAM_Export_GetProfile(sName)                          As String
'  AAM_Export_DeleteProfile(sName)
'  AAM_Export_ListProfiles()                             As String (CSV)
'  AAM_Export_RunProfile(sName, [sFolderOverride])       As String (path, "" = fail)
'  AAM_Export_Run(sSourceOrSql, [sFormat], [sBaseName], [sFolder]) As String
'  AAM_Export_HookForm(frm, [sFormat], [sBaseName])      As String
'  AAM_Export_GetLastFile() / GetStatus()                As String
'  AAM_ExportMaster_IsEnabled() / IsInitialised() / GetVersion()
'  AAM_Export_DebugDump()
'
'  VBA / ACE notes
'  ---------------
'  - dbOpenSnapshot (4) everywhere: exports are read-only, so ACE Error 3001
'    on dbSeeChanges cannot apply.
'  - Row cap is injected as SELECT TOP n, not enforced in the read loop, so
'    the cap is applied by the engine rather than after the fact.
'  - Date/time fields are detected with VarType(v) = vbDate rather than by DAO
'    field type, so a query expression returning a date is caught too.
'  - Delimited output is written UTF-8 with BOM via ADODB.Stream so accented
'    and non-Latin data survives the round trip into Excel; on Err 429 the
'    writer falls back to FSO Unicode (UTF-16LE), which Excel also reads.
'  - The temp QueryDef (AAM_qryExportTemp) is deleted in the cleanup path of
'    every DoCmd export, including the error path, so a failed run does not
'    leave a stray query behind.
'  - Init sub does not read its own IS_ENABLED key; Bootstrap owns that gate.
' =============================================================================

Private Const EX_MOD         As String = "EXPORT_MASTER"
Private Const EX_VERSION     As String = "1.0"
Private Const EX_PROFILES_NS As String = "EXP_PROFILES"
Private Const EX_TEMP_QUERY  As String = "AAM_qryExportTemp"

' --- config keys -------------------------------------------------------------
Private Const EX_KEY_FOLDER      As String = "OUTPUT_FOLDER"
Private Const EX_KEY_FORMAT      As String = "DEFAULT_FORMAT"
Private Const EX_KEY_DELIM       As String = "CSV_DELIMITER"
Private Const EX_KEY_HEADERS     As String = "INCLUDE_HEADERS"
Private Const EX_KEY_MAXROWS     As String = "MAX_ROWS"
Private Const EX_KEY_DATEFMT     As String = "DATE_FORMAT"
Private Const EX_KEY_TIMESTAMP   As String = "TIMESTAMP_FILES"
Private Const EX_KEY_ROLE        As String = "REQUIRE_ROLE"
Private Const EX_KEY_AUDIT       As String = "LOG_TO_AUDIT"
Private Const EX_KEY_LAST_FILE   As String = "LAST_FILE"
Private Const EX_KEY_LAST_ON     As String = "LAST_EXPORT_ON"
Private Const EX_KEY_LAST_ROWS   As String = "LAST_ROW_COUNT"
Private Const EX_KEY_LAST_STATUS As String = "LAST_STATUS"

' --- defaults ----------------------------------------------------------------
Private Const EX_DEF_FORMAT    As String = "CSV"
Private Const EX_DEF_DELIM     As String = ","
Private Const EX_DEF_MAXROWS   As String = "50000"
Private Const EX_DEF_DATEFMT   As String = "yyyy-mm-dd hh:nn:ss"
Private Const EX_DEF_ROLE      As String = "ANY"
Private Const EX_SUBFOLDER     As String = "AAM_Exports"

' --- row buffer growth chunk -------------------------------------------------
Private Const EX_CHUNK As Long = 1000

Private m_IsEnabled   As Boolean
Private m_Initialised As Boolean


' =============================================================================
'  SECTION 1 - INITIALIZATION
' =============================================================================

' M20-S001: AAM_Initialize_EXPORT_MASTER
Public Sub AAM_Initialize_EXPORT_MASTER()
    On Error GoTo ErrExit

    ' Bootstrap only calls this sub when the mod is enabled in the REGISTRY.
    m_IsEnabled = True

    Dim sDefFolder As String
    sDefFolder = CurrentProject.Path & "\" & EX_SUBFOLDER

    ' Seed defaults (idempotent - UpsertConfig inserts only when absent).
    ' Nothing is seeded as an empty string: the config table runs with
    ' AllowZeroLength = False, so every default below carries a real value.
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_FOLDER, sDefFolder, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_FORMAT, EX_DEF_FORMAT, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_DELIM, EX_DEF_DELIM, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_HEADERS, "1", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_MAXROWS, EX_DEF_MAXROWS, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_DATEFMT, EX_DEF_DATEFMT, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_TIMESTAMP, "1", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_ROLE, EX_DEF_ROLE, False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_AUDIT, "False", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_LAST_FILE, "NONE", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_LAST_ON, "0", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_LAST_ROWS, "0", False, False
    AAM_Bootstrap_UpsertConfig EX_MOD, EX_KEY_LAST_STATUS, "NEVER", False, False

    m_Initialised = True
    AAM_Bootstrap_LogStep EX_MOD, "AAM_Initialize_EXPORT_MASTER", "OK v" & EX_VERSION
    Exit Sub

ErrExit:
    m_Initialised = False
    AAM_ErrLog_Write EX_MOD, "AAM_Initialize_EXPORT_MASTER", _
                     Err.Number, Err.Description, "ERROR"
End Sub


' =============================================================================
'  SECTION 2 - CONFIG / TOKEN HELPERS
' =============================================================================

' M20-F001: EX_TokenValue (private)
' Reads a KEY=VALUE token out of a pipe-delimited profile spec.
Private Function EX_TokenValue(ByVal sSpec As String, ByVal sKey As String) As String
    Dim aTok() As String
    Dim i      As Long
    Dim nPos   As Long
    Dim sTok   As String

    EX_TokenValue = ""
    If Len(Trim(sSpec)) = 0 Then Exit Function

    aTok = Split(sSpec, "|")
    For i = 0 To UBound(aTok)
        sTok = Trim(aTok(i))
        nPos = InStr(sTok, "=")
        If nPos > 1 Then
            If StrComp(Left(sTok, nPos - 1), sKey, vbTextCompare) = 0 Then
                EX_TokenValue = Trim(Mid(sTok, nPos + 1))
                Exit Function
            End If
        End If
    Next i
End Function

' M20-F002: EX_StrConfig (private)
Private Function EX_StrConfig(ByVal sKey As String, ByVal sDefault As String) As String
    Dim s As String
    s = AAM_Bootstrap_GetConfig(EX_MOD, sKey, sDefault)
    If Len(Trim(s)) = 0 Then s = sDefault
    EX_StrConfig = s
End Function

' M20-F003: EX_LngConfig (private)
Private Function EX_LngConfig(ByVal sKey As String, ByVal lDefault As Long) As Long
    Dim s As String
    s = AAM_Bootstrap_GetConfig(EX_MOD, sKey, "")
    If Len(Trim(s)) = 0 Then
        EX_LngConfig = lDefault
    ElseIf Not IsNumeric(s) Then
        EX_LngConfig = lDefault
    Else
        EX_LngConfig = CLng(Val(s))
    End If
End Function

' M20-F004: EX_IsTrue (private)
' Accepts "1", "TRUE", "YES" in any case; everything else is False.
Private Function EX_IsTrue(ByVal s As String) As Boolean
    Select Case UCase(Trim(s))
        Case "1", "TRUE", "YES": EX_IsTrue = True
        Case Else:               EX_IsTrue = False
    End Select
End Function

' M20-F005: EX_NormalizeFormat (private)
Private Function EX_NormalizeFormat(ByVal sFormat As String) As String
    Select Case UCase(Trim(sFormat))
        Case "CSV", "TXT", "XLSX", "HTML", "PDF"
            EX_NormalizeFormat = UCase(Trim(sFormat))
        Case "XLS", "EXCEL"
            EX_NormalizeFormat = "XLSX"
        Case "HTM"
            EX_NormalizeFormat = "HTML"
        Case Else
            EX_NormalizeFormat = ""
    End Select
End Function

' M20-F006: EX_ExtensionFor (private)
Private Function EX_ExtensionFor(ByVal sFormat As String) As String
    Select Case sFormat
        Case "CSV":  EX_ExtensionFor = ".csv"
        Case "TXT":  EX_ExtensionFor = ".txt"
        Case "XLSX": EX_ExtensionFor = ".xlsx"
        Case "HTML": EX_ExtensionFor = ".html"
        Case "PDF":  EX_ExtensionFor = ".pdf"
        Case Else:   EX_ExtensionFor = ".dat"
    End Select
End Function


' =============================================================================
'  SECTION 3 - ROLE / AUTH RESOLUTION (soft-optional Gatekeeper)
' =============================================================================

' M20-F007: EX_ResolveUser (private)
Private Function EX_ResolveUser() As String
    If AAM_Gatekeeper_IsInitialised() Then
        On Error Resume Next
        Dim sUser As String
        sUser = AAM_GK_CurrentUser()
        On Error GoTo 0
        If Len(Trim(sUser)) > 0 Then
            EX_ResolveUser = sUser
            Exit Function
        End If
    End If
    EX_ResolveUser = Environ$("USERNAME")
End Function

' M20-F008: EX_CallerMayExport (private)
' True when no role is required, when there is no auth context at all
' (Gatekeeper not initialised - fail open), or when the current role matches.
Private Function EX_CallerMayExport(ByVal sRequiredRole As String) As Boolean
    Dim sNeed As String
    sNeed = Trim(sRequiredRole)
    If Len(sNeed) = 0 Then sNeed = EX_StrConfig(EX_KEY_ROLE, EX_DEF_ROLE)

    If Len(sNeed) = 0 Then
        EX_CallerMayExport = True
        Exit Function
    End If
    If StrComp(sNeed, "ANY", vbTextCompare) = 0 Then
        EX_CallerMayExport = True
        Exit Function
    End If
    If Not AAM_Gatekeeper_IsInitialised() Then
        EX_CallerMayExport = True
        Exit Function
    End If

    On Error Resume Next
    Dim sRole As String
    sRole = AAM_GK_CurrentRole()
    On Error GoTo 0

    EX_CallerMayExport = (StrComp(Trim(sRole), sNeed, vbTextCompare) = 0)
End Function


' =============================================================================
'  SECTION 4 - PATH / FILE HELPERS
' =============================================================================

' M20-F009: EX_SafeFileName (private)
Private Function EX_SafeFileName(ByVal sName As String) As String
    Dim aBad() As String
    Dim i      As Long
    Dim s      As String

    s = Trim(sName)
    aBad = Split("\,/,:,*,?,"",<,>,|", ",")
    For i = 0 To UBound(aBad)
        s = Replace(s, aBad(i), "_")
    Next i
    s = Replace(s, vbTab, "_")
    If Len(s) = 0 Then s = "Export"
    If Len(s) > 120 Then s = Left(s, 120)
    EX_SafeFileName = s
End Function

' M20-S002: EX_EnsureFolder (private)
' Creates the folder and any missing parent, late-bound via FSO.
Private Sub EX_EnsureFolder(ByVal sFolder As String)
    Dim fso    As Object
    Dim sParent As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(sFolder) Then
        Set fso = Nothing
        Exit Sub
    End If

    sParent = fso.GetParentFolderName(sFolder)
    If Len(sParent) > 0 Then
        If Not fso.FolderExists(sParent) Then EX_EnsureFolder sParent
    End If
    fso.CreateFolder sFolder
    Set fso = Nothing
End Sub

' M20-F010: EX_BuildPath (private)
' Resolves folder + base name + timestamp + extension, and uniquifies the
' result rather than silently overwriting an existing file.
Private Function EX_BuildPath(ByVal sFolder As String, _
                               ByVal sBaseName As String, _
                               ByVal sFormat As String) As String
    Dim sDir  As String
    Dim sBase As String
    Dim sExt  As String
    Dim sPath As String
    Dim n     As Long

    sDir = Trim(sFolder)
    If Len(sDir) = 0 Then sDir = EX_StrConfig(EX_KEY_FOLDER, CurrentProject.Path & "\" & EX_SUBFOLDER)
    If Right(sDir, 1) = "\" Then sDir = Left(sDir, Len(sDir) - 1)

    sBase = EX_SafeFileName(sBaseName)
    If EX_IsTrue(EX_StrConfig(EX_KEY_TIMESTAMP, "1")) Then
        sBase = sBase & "_" & Format(Now(), "yyyymmdd_hhnnss")
    End If

    sExt = EX_ExtensionFor(sFormat)
    sPath = sDir & "\" & sBase & sExt

    n = 0
    Do While Len(Dir(sPath)) > 0
        n = n + 1
        sPath = sDir & "\" & sBase & "_" & CStr(n) & sExt
        If n > 999 Then Exit Do
    Loop

    EX_BuildPath = sPath
End Function

' M20-S003: EX_WriteTextFile (private)
' UTF-8 with BOM via ADODB.Stream; falls back to FSO Unicode when ADO is
' unavailable (Err 429), so the export still lands on a stripped-down client.
Private Sub EX_WriteTextFile(ByVal sPath As String, ByVal sContent As String)
    Dim oStm As Object
    Dim fso  As Object
    Dim ts   As Object

    On Error GoTo UseFSO
    Set oStm = CreateObject("ADODB.Stream")
    oStm.Type = 2                 ' adTypeText
    oStm.Charset = "UTF-8"
    oStm.Open
    oStm.WriteText sContent
    oStm.SaveToFile sPath, 2      ' adSaveCreateOverWrite
    oStm.Close
    Set oStm = Nothing
    Exit Sub

UseFSO:
    On Error GoTo 0
    If Not oStm Is Nothing Then
        On Error Resume Next
        oStm.Close
        On Error GoTo 0
        Set oStm = Nothing
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(sPath, True, True)   ' overwrite, Unicode
    ts.Write sContent
    ts.Close
    Set ts = Nothing: Set fso = Nothing
End Sub


' =============================================================================
'  SECTION 5 - SQL HELPERS
' =============================================================================

' M20-F011: EX_SourceToSql (private)
' A source that starts with SELECT is treated as raw SQL; anything else is
' treated as a table or query name and bracketed.
Private Function EX_SourceToSql(ByVal sSource As String) As String
    Dim s As String
    s = Trim(sSource)
    If Len(s) = 0 Then
        EX_SourceToSql = ""
        Exit Function
    End If

    If StrComp(Left(s, 6), "SELECT", vbTextCompare) = 0 Then
        Do While Right(s, 1) = ";"
            s = Trim(Left(s, Len(s) - 1))
        Loop
        EX_SourceToSql = s
    Else
        EX_SourceToSql = "SELECT * FROM [" & Replace(s, "]", "") & "]"
    End If
End Function

' M20-F012: EX_ApplyTop (private)
' Injects SELECT TOP n when a cap applies and the statement has no TOP already.
Private Function EX_ApplyTop(ByVal sSql As String, ByVal lMaxRows As Long) As String
    Dim s As String
    s = Trim(sSql)

    If lMaxRows <= 0 Then
        EX_ApplyTop = s
        Exit Function
    End If
    If StrComp(Left(s, 6), "SELECT", vbTextCompare) <> 0 Then
        EX_ApplyTop = s
        Exit Function
    End If
    If StrComp(Left(Trim(Mid(s, 7)), 4), "TOP ", vbTextCompare) = 0 Then
        EX_ApplyTop = s
        Exit Function
    End If
    If StrComp(Left(Trim(Mid(s, 7)), 9), "DISTINCT ", vbTextCompare) = 0 Then
        ' TOP must follow DISTINCT, not precede it.
        EX_ApplyTop = "SELECT DISTINCT TOP " & CStr(lMaxRows) & " " & _
                      Mid(Trim(Mid(s, 7)), 10)
        Exit Function
    End If

    EX_ApplyTop = "SELECT TOP " & CStr(lMaxRows) & " " & Mid(s, 7)
End Function

' M20-F013: EX_CsvField (private)
' RFC-4180 style quoting: quote when the value contains the delimiter, a
' double quote, CR or LF; embedded quotes are doubled.
Private Function EX_CsvField(ByVal sValue As String, ByVal sDelim As String) As String
    Dim bQuote As Boolean

    bQuote = False
    If InStr(sValue, sDelim) > 0 Then bQuote = True
    If InStr(sValue, """") > 0 Then bQuote = True
    If InStr(sValue, vbCr) > 0 Then bQuote = True
    If InStr(sValue, vbLf) > 0 Then bQuote = True

    If bQuote Then
        EX_CsvField = """" & Replace(sValue, """", """""") & """"
    Else
        EX_CsvField = sValue
    End If
End Function


' =============================================================================
'  SECTION 6 - PROFILE STORAGE
' =============================================================================

' M20-S004: AAM_Export_SetProfile
Public Sub AAM_Export_SetProfile(ByVal sName As String, ByVal sSpec As String)
    On Error GoTo ErrExit

    If Not m_IsEnabled Then Exit Sub
    If Not m_Initialised Then Exit Sub
    If Len(Trim(sName)) = 0 Then Exit Sub
    If Len(Trim(sSpec)) = 0 Then Exit Sub

    AAM_Bootstrap_WriteConfig EX_PROFILES_NS, UCase(Trim(sName)), Trim(sSpec), False
    AAM_Bootstrap_LogStep EX_MOD, "AAM_Export_SetProfile", UCase(Trim(sName))
    Exit Sub

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_SetProfile", _
                     Err.Number, Err.Description, "ERROR"
End Sub

' M20-F014: AAM_Export_GetProfile
Public Function AAM_Export_GetProfile(ByVal sName As String) As String
    On Error GoTo ErrExit
    AAM_Export_GetProfile = AAM_Bootstrap_GetConfig(EX_PROFILES_NS, UCase(Trim(sName)), "")
    Exit Function
ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_GetProfile", _
                     Err.Number, Err.Description, "ERROR"
    AAM_Export_GetProfile = ""
End Function

' M20-S005: AAM_Export_DeleteProfile
Public Sub AAM_Export_DeleteProfile(ByVal sName As String)
    On Error GoTo ErrExit
    Dim db As Object

    If Len(Trim(sName)) = 0 Then Exit Sub

    Set db = CurrentDb()
    db.Execute "DELETE FROM " & AAM_CONFIG_TABLE & " WHERE ModName='" & EX_PROFILES_NS & _
               "' AND ConfigKey='" & Replace(UCase(Trim(sName)), "'", "''") & "'", 128
    Set db = Nothing

    ' The Bootstrap cache still holds the deleted key; blanking it through the
    ' cache refresher keeps GetProfile honest until the next full LoadCache.
    AAM_Bootstrap_RefreshCacheEntry EX_PROFILES_NS, UCase(Trim(sName)), "", False
    AAM_Bootstrap_LogStep EX_MOD, "AAM_Export_DeleteProfile", UCase(Trim(sName))
    Exit Sub

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_DeleteProfile", _
                     Err.Number, Err.Description, "ERROR"
End Sub

' M20-F015: AAM_Export_ListProfiles
Public Function AAM_Export_ListProfiles() As String
    On Error GoTo ErrExit
    Dim db   As Object
    Dim rs   As Object
    Dim sOut As String

    Set db = CurrentDb()
    Set rs = db.OpenRecordset( _
        "SELECT ConfigKey FROM " & AAM_CONFIG_TABLE & " WHERE ModName='" & _
        EX_PROFILES_NS & "' ORDER BY ConfigKey", 4)

    Do While Not rs.EOF
        If Len(sOut) > 0 Then sOut = sOut & ","
        sOut = sOut & Nz(rs!configKey, "")
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing: Set db = Nothing

    AAM_Export_ListProfiles = sOut
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_ListProfiles", _
                     Err.Number, Err.Description, "ERROR"
    AAM_Export_ListProfiles = ""
End Function


' =============================================================================
'  SECTION 7 - ENGINE: DELIMITED (CSV / TXT)
' =============================================================================

' M20-F016: EX_ExportDelimited (private)
' Returns True on success and reports the row count written (excluding header).
Private Function EX_ExportDelimited(ByVal sSql As String, _
                                     ByVal sPath As String, _
                                     ByVal sDelim As String, _
                                     ByVal bHeaders As Boolean, _
                                     ByRef lRows As Long) As Boolean
    On Error GoTo ErrExit

    Dim db      As Object
    Dim rs      As Object
    Dim aLines() As String
    Dim lCount  As Long
    Dim lCap    As Long
    Dim nFields As Long
    Dim i       As Long
    Dim sLine   As String
    Dim v       As Variant
    Dim sDateFmt As String

    EX_ExportDelimited = False
    lRows = 0
    sDateFmt = EX_StrConfig(EX_KEY_DATEFMT, EX_DEF_DATEFMT)

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(sSql, 4)      ' dbOpenSnapshot - read only
    nFields = rs.Fields.count

    lCap = EX_CHUNK
    ReDim aLines(lCap - 1)
    lCount = 0

    If bHeaders Then
        sLine = ""
        For i = 0 To nFields - 1
            If i > 0 Then sLine = sLine & sDelim
            sLine = sLine & EX_CsvField(rs.Fields(i).Name, sDelim)
        Next i
        aLines(lCount) = sLine
        lCount = lCount + 1
    End If

    Do While Not rs.EOF
        sLine = ""
        For i = 0 To nFields - 1
            If i > 0 Then sLine = sLine & sDelim
            v = rs.Fields(i).Value
            If IsNull(v) Then
                ' leave the cell empty
            ElseIf VarType(v) = vbDate Then
                sLine = sLine & EX_CsvField(Format(v, sDateFmt), sDelim)
            ElseIf VarType(v) = vbBoolean Then
                ' Written as -1/0 to match the framework's stored convention.
                If v Then
                    sLine = sLine & "-1"
                Else
                    sLine = sLine & "0"
                End If
            Else
                sLine = sLine & EX_CsvField(CStr(v), sDelim)
            End If
        Next i

        If lCount > lCap - 1 Then
            lCap = lCap + EX_CHUNK
            ReDim Preserve aLines(lCap - 1)
        End If
        aLines(lCount) = sLine
        lCount = lCount + 1
        lRows = lRows + 1
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing: Set db = Nothing

    If lCount = 0 Then
        EX_WriteTextFile sPath, ""
    Else
        ReDim Preserve aLines(lCount - 1)
        EX_WriteTextFile sPath, Join(aLines, vbCrLf) & vbCrLf
    End If

    EX_ExportDelimited = True
    Exit Function

ErrExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing
    On Error GoTo 0
    AAM_ErrLog_Write EX_MOD, "EX_ExportDelimited", _
                     Err.Number, Err.Description, "ERROR", sPath
    EX_ExportDelimited = False
End Function


' =============================================================================
'  SECTION 8 - ENGINE: DOCMD (XLSX / HTML / PDF)
' =============================================================================

' M20-S006: EX_DropTempQuery (private)
Private Sub EX_DropTempQuery()
    On Error Resume Next
    Dim db As Object
    Set db = CurrentDb()
    db.QueryDefs.Delete EX_TEMP_QUERY
    db.QueryDefs.Refresh
    Set db = Nothing
    On Error GoTo 0
End Sub

' M20-F017: EX_ExportViaDoCmd (private)
' Wraps the statement in a temporary QueryDef because TransferSpreadsheet and
' OutputTo require a saved object; the query is dropped on every exit path.
Private Function EX_ExportViaDoCmd(ByVal sSql As String, _
                                    ByVal sPath As String, _
                                    ByVal sFormat As String, _
                                    ByVal bHeaders As Boolean, _
                                    ByRef lRows As Long) As Boolean
    On Error GoTo ErrExit

    Dim db As Object
    Dim qd As Object
    Dim rs As Object

    EX_ExportViaDoCmd = False
    lRows = 0

    EX_DropTempQuery

    Set db = CurrentDb()
    Set qd = db.CreateQueryDef(EX_TEMP_QUERY, sSql)
    Set qd = Nothing
    db.QueryDefs.Refresh

    ' Row count is read from the same statement so the caller's log matches
    ' the file, even though DoCmd does not report one.
    Set rs = db.OpenRecordset(sSql, 4)
    If Not rs.EOF Then
        rs.MoveLast
        lRows = rs.RecordCount
    End If
    rs.Close
    Set rs = Nothing

    Select Case sFormat
        Case "XLSX"
            ' acExport = 1, acSpreadsheetTypeExcel12Xml = 10
            DoCmd.TransferSpreadsheet 1, 10, EX_TEMP_QUERY, sPath, bHeaders
        Case "HTML"
            ' acOutputQuery = 1
            DoCmd.OutputTo 1, EX_TEMP_QUERY, "HTML (*.html)", sPath, False
        Case "PDF"
            DoCmd.OutputTo 1, EX_TEMP_QUERY, "PDF Format (*.pdf)", sPath, False
        Case Else
            GoTo ErrExit
    End Select

    Set db = Nothing
    EX_DropTempQuery
    EX_ExportViaDoCmd = True
    Exit Function

ErrExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set qd = Nothing: Set db = Nothing
    On Error GoTo 0
    EX_DropTempQuery
    AAM_ErrLog_Write EX_MOD, "EX_ExportViaDoCmd", _
                     Err.Number, Err.Description, "ERROR", sFormat & " -> " & sPath
    EX_ExportViaDoCmd = False
End Function


' =============================================================================
'  SECTION 9 - RESULT RECORDING
' =============================================================================

' M20-S007: EX_RecordResult (private)
Private Sub EX_RecordResult(ByVal sStatus As String, ByVal sPath As String, _
                             ByVal lRows As Long, ByVal sDetail As String)
    On Error Resume Next

    Dim sFile As String
    sFile = Trim(sPath)
    If Len(sFile) = 0 Then sFile = "NONE"

    AAM_Bootstrap_WriteConfig EX_MOD, EX_KEY_LAST_STATUS, sStatus, False
    AAM_Bootstrap_WriteConfig EX_MOD, EX_KEY_LAST_FILE, sFile, False
    AAM_Bootstrap_WriteConfig EX_MOD, EX_KEY_LAST_ROWS, CStr(lRows), False
    ' Locale-invariant date serial (Str/Val pattern used framework-wide).
    AAM_Bootstrap_WriteConfig EX_MOD, EX_KEY_LAST_ON, Trim(Str(CDbl(Now()))), False

    If EX_IsTrue(EX_StrConfig(EX_KEY_AUDIT, "False")) Then
        AAM_Audit_LogSimple "EXPORT", sStatus & " | User=" & EX_ResolveUser() & _
                            " | Rows=" & CStr(lRows) & " | File=" & sFile & _
                            " | " & sDetail
    End If

    On Error GoTo 0
End Sub


' =============================================================================
'  SECTION 10 - PUBLIC RUNNERS
' =============================================================================

' M20-F018: EX_RunCore (private)
' The single code path every public runner funnels into.
Private Function EX_RunCore(ByVal sSql As String, _
                             ByVal sFormat As String, _
                             ByVal sBaseName As String, _
                             ByVal sFolder As String, _
                             ByVal bHeaders As Boolean, _
                             ByVal lMaxRows As Long, _
                             ByVal sRequiredRole As String, _
                             ByVal sDetail As String) As String
    On Error GoTo ErrExit

    Dim sFmt   As String
    Dim sPath  As String
    Dim sDelim As String
    Dim lRows  As Long
    Dim bOk    As Boolean

    EX_RunCore = ""

    If Not m_IsEnabled Then Exit Function
    If Not m_Initialised Then Exit Function

    If Len(Trim(sSql)) = 0 Then
        AAM_ErrLog_Warning EX_MOD, "EX_RunCore", "Rejected - empty source."
        Exit Function
    End If

    sFmt = EX_NormalizeFormat(sFormat)
    If Len(sFmt) = 0 Then sFmt = EX_NormalizeFormat(EX_StrConfig(EX_KEY_FORMAT, EX_DEF_FORMAT))
    If Len(sFmt) = 0 Then sFmt = "CSV"

    If Not EX_CallerMayExport(sRequiredRole) Then
        AAM_ErrLog_Warning EX_MOD, "EX_RunCore", _
            "Denied - role gate. User=" & EX_ResolveUser() & " Detail=" & sDetail
        EX_RecordResult "DENIED", "", 0, sDetail
        Exit Function
    End If

    sSql = EX_ApplyTop(sSql, lMaxRows)

    If Len(Trim(sFolder)) = 0 Then
        sFolder = EX_StrConfig(EX_KEY_FOLDER, CurrentProject.Path & "\" & EX_SUBFOLDER)
    End If
    EX_EnsureFolder sFolder

    sPath = EX_BuildPath(sFolder, sBaseName, sFmt)

    If sFmt = "CSV" Then
        sDelim = EX_StrConfig(EX_KEY_DELIM, EX_DEF_DELIM)
        If Len(sDelim) = 0 Then sDelim = EX_DEF_DELIM
        bOk = EX_ExportDelimited(sSql, sPath, Left(sDelim, 1), bHeaders, lRows)
    ElseIf sFmt = "TXT" Then
        bOk = EX_ExportDelimited(sSql, sPath, vbTab, bHeaders, lRows)
    Else
        bOk = EX_ExportViaDoCmd(sSql, sPath, sFmt, bHeaders, lRows)
    End If

    If bOk Then
        EX_RecordResult "OK", sPath, lRows, sDetail
        AAM_Bootstrap_LogStep EX_MOD, "EX_RunCore", sFmt & " " & CStr(lRows) & " row(s) -> " & sPath
        EX_RunCore = sPath
    Else
        EX_RecordResult "FAILED", sPath, 0, sDetail
        EX_RunCore = ""
    End If
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "EX_RunCore", _
                     Err.Number, Err.Description, "ERROR", sDetail
    EX_RecordResult "FAILED", "", 0, sDetail
    EX_RunCore = ""
End Function

' M20-F019: AAM_Export_RunProfile
' Runs a saved profile. Returns the full path written, or "" on failure.
Public Function AAM_Export_RunProfile(ByVal sName As String, _
                                       Optional ByVal sFolderOverride As String = "") As String
    On Error GoTo ErrExit

    Dim sSpec   As String
    Dim sSql    As String
    Dim sSource As String
    Dim sFmt    As String
    Dim sBase   As String
    Dim sFolder As String
    Dim sTok    As String
    Dim bHeaders As Boolean
    Dim lMaxRows As Long

    AAM_Export_RunProfile = ""
    If Not m_IsEnabled Then Exit Function
    If Not m_Initialised Then Exit Function

    sSpec = AAM_Export_GetProfile(sName)
    If Len(sSpec) = 0 Then
        AAM_ErrLog_Warning EX_MOD, "AAM_Export_RunProfile", _
                           "Unknown profile: " & sName
        Exit Function
    End If

    sSql = EX_TokenValue(sSpec, "SQL")
    If Len(sSql) = 0 Then
        sSource = EX_TokenValue(sSpec, "SOURCE")
        sSql = EX_SourceToSql(sSource)
    Else
        sSql = EX_SourceToSql(sSql)
    End If

    sFmt = EX_TokenValue(sSpec, "FORMAT")
    sBase = EX_TokenValue(sSpec, "FILENAME")
    If Len(sBase) = 0 Then sBase = UCase(Trim(sName))

    sFolder = Trim(sFolderOverride)
    If Len(sFolder) = 0 Then sFolder = EX_TokenValue(sSpec, "FOLDER")

    sTok = EX_TokenValue(sSpec, "HEADERS")
    If Len(sTok) = 0 Then sTok = EX_StrConfig(EX_KEY_HEADERS, "1")
    bHeaders = EX_IsTrue(sTok)

    sTok = EX_TokenValue(sSpec, "MAXROWS")
    If Len(sTok) = 0 Then
        lMaxRows = EX_LngConfig(EX_KEY_MAXROWS, 50000)
    ElseIf IsNumeric(sTok) Then
        lMaxRows = CLng(Val(sTok))
    Else
        lMaxRows = EX_LngConfig(EX_KEY_MAXROWS, 50000)
    End If

    AAM_Export_RunProfile = EX_RunCore(sSql, sFmt, sBase, sFolder, bHeaders, _
                                        lMaxRows, EX_TokenValue(sSpec, "ROLE"), _
                                        "Profile=" & UCase(Trim(sName)))
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_RunProfile", _
                     Err.Number, Err.Description, "ERROR", sName
    AAM_Export_RunProfile = ""
End Function

' M20-F020: AAM_Export_Run
' Ad-hoc export. sSourceOrSql may be a table name, a query name, or a SELECT.
Public Function AAM_Export_Run(ByVal sSourceOrSql As String, _
                                Optional ByVal sFormat As String = "", _
                                Optional ByVal sBaseName As String = "", _
                                Optional ByVal sFolder As String = "") As String
    On Error GoTo ErrExit

    Dim sSql  As String
    Dim sBase As String

    AAM_Export_Run = ""
    sSql = EX_SourceToSql(sSourceOrSql)
    If Len(sSql) = 0 Then Exit Function

    sBase = Trim(sBaseName)
    If Len(sBase) = 0 Then
        If StrComp(Left(Trim(sSourceOrSql), 6), "SELECT", vbTextCompare) = 0 Then
            sBase = "AdHocExport"
        Else
            sBase = Trim(sSourceOrSql)
        End If
    End If

    AAM_Export_Run = EX_RunCore(sSql, sFormat, sBase, sFolder, _
                                 EX_IsTrue(EX_StrConfig(EX_KEY_HEADERS, "1")), _
                                 EX_LngConfig(EX_KEY_MAXROWS, 50000), _
                                 "", "AdHoc")
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_Run", _
                     Err.Number, Err.Description, "ERROR", sSourceOrSql
    AAM_Export_Run = ""
End Function


' =============================================================================
'  SECTION 11 - FORM HOOK
' =============================================================================

' M20-F021: AAM_Export_HookForm
' Exports exactly what the user is looking at: the form's record source, plus
' its active Filter and OrderBy. Wire to a command button:
'
'   Private Sub cmdExport_Click()
'       Dim sPath As String
'       sPath = AAM_Export_HookForm(Me, "CSV")
'       If Len(sPath) > 0 Then
'           MsgBox "Exported to:" & vbCrLf & sPath, vbInformation
'       Else
'           MsgBox "Export failed or was denied. See AAM_tbl_ErrorLog.", vbExclamation
'       End If
'   End Sub
Public Function AAM_Export_HookForm(ByVal frm As Object, _
                                     Optional ByVal sFormat As String = "", _
                                     Optional ByVal sBaseName As String = "") As String
    On Error GoTo ErrExit

    Dim sSrc    As String
    Dim sSql    As String
    Dim sFilter As String
    Dim sOrder  As String
    Dim sBase   As String

    AAM_Export_HookForm = ""
    If Not m_IsEnabled Then Exit Function
    If Not m_Initialised Then Exit Function
    If frm Is Nothing Then Exit Function

    sSrc = Trim(Nz(frm.RecordSource, ""))
    If Len(sSrc) = 0 Then
        AAM_ErrLog_Warning EX_MOD, "AAM_Export_HookForm", _
                           "Form has no RecordSource: " & frm.Name
        Exit Function
    End If

    sSql = EX_SourceToSql(sSrc)

    ' Filter and OrderBy are applied only when the form has them switched on,
    ' so an export matches the visible recordset rather than the raw source.
    sFilter = ""
    If frm.FilterOn Then sFilter = Trim(Nz(frm.Filter, ""))
    If Len(sFilter) > 0 Then
        sSql = "SELECT * FROM (" & sSql & ") AS AAM_T WHERE " & sFilter
    End If

    sOrder = ""
    If frm.OrderByOn Then sOrder = Trim(Nz(frm.OrderBy, ""))
    If Len(sOrder) > 0 Then sSql = sSql & " ORDER BY " & sOrder

    sBase = Trim(sBaseName)
    If Len(sBase) = 0 Then sBase = frm.Name

    AAM_Export_HookForm = EX_RunCore(sSql, sFormat, sBase, "", _
                                      EX_IsTrue(EX_StrConfig(EX_KEY_HEADERS, "1")), _
                                      EX_LngConfig(EX_KEY_MAXROWS, 50000), _
                                      "", "Form=" & frm.Name)
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_HookForm", _
                     Err.Number, Err.Description, "ERROR"
    AAM_Export_HookForm = ""
End Function


' =============================================================================
'  SECTION 12 - STATUS API
' =============================================================================

' M20-F022: AAM_Export_GetLastFile
Public Function AAM_Export_GetLastFile() As String
    AAM_Export_GetLastFile = EX_StrConfig(EX_KEY_LAST_FILE, "NONE")
End Function

' M20-F023: AAM_Export_GetStatus
Public Function AAM_Export_GetStatus() As String
    On Error GoTo ErrExit

    Dim sOn   As String
    Dim sWhen As String

    sOn = AAM_Bootstrap_GetConfig(EX_MOD, EX_KEY_LAST_ON, "0")
    If Val(sOn) > 0 Then
        sWhen = Format(CDate(Val(sOn)), "yyyy-mm-dd hh:nn:ss")
    Else
        sWhen = "never"
    End If

    AAM_Export_GetStatus = "EXPORT_MASTER v" & EX_VERSION & _
        " | Enabled=" & m_IsEnabled & _
        " | Init=" & m_Initialised & _
        " | Last=" & EX_StrConfig(EX_KEY_LAST_STATUS, "NEVER") & _
        " | Rows=" & EX_StrConfig(EX_KEY_LAST_ROWS, "0") & _
        " | On=" & sWhen & _
        " | File=" & EX_StrConfig(EX_KEY_LAST_FILE, "NONE")
    Exit Function

ErrExit:
    AAM_ErrLog_Write EX_MOD, "AAM_Export_GetStatus", _
                     Err.Number, Err.Description, "ERROR"
    AAM_Export_GetStatus = "EXPORT_MASTER v" & EX_VERSION & " | status unavailable"
End Function

' M20-F024: AAM_ExportMaster_IsEnabled
Public Function AAM_ExportMaster_IsEnabled() As Boolean
    AAM_ExportMaster_IsEnabled = m_IsEnabled
End Function

' M20-F025: AAM_ExportMaster_IsInitialised
Public Function AAM_ExportMaster_IsInitialised() As Boolean
    AAM_ExportMaster_IsInitialised = m_Initialised
End Function

' M20-F026: AAM_ExportMaster_GetVersion
Public Function AAM_ExportMaster_GetVersion() As String
    AAM_ExportMaster_GetVersion = EX_VERSION
End Function


' =============================================================================
'  SECTION 13 - DEBUG
' =============================================================================

' M20-S008: AAM_Export_DebugDump
Public Sub AAM_Export_DebugDump()
    On Error Resume Next
    Debug.Print "=== EXPORT_MASTER Debug Dump ==="
    Debug.Print "Version      : " & EX_VERSION
    Debug.Print "Enabled      : " & m_IsEnabled
    Debug.Print "Initialised  : " & m_Initialised
    Debug.Print "OutputFolder : " & EX_StrConfig(EX_KEY_FOLDER, "(unset)")
    Debug.Print "DefaultFormat: " & EX_StrConfig(EX_KEY_FORMAT, EX_DEF_FORMAT)
    Debug.Print "CsvDelimiter : [" & EX_StrConfig(EX_KEY_DELIM, EX_DEF_DELIM) & "]"
    Debug.Print "Headers      : " & EX_StrConfig(EX_KEY_HEADERS, "1")
    Debug.Print "MaxRows      : " & EX_LngConfig(EX_KEY_MAXROWS, 50000)
    Debug.Print "DateFormat   : " & EX_StrConfig(EX_KEY_DATEFMT, EX_DEF_DATEFMT)
    Debug.Print "TimestampFile: " & EX_StrConfig(EX_KEY_TIMESTAMP, "1")
    Debug.Print "RequireRole  : " & EX_StrConfig(EX_KEY_ROLE, EX_DEF_ROLE)
    Debug.Print "LogToAudit   : " & EX_StrConfig(EX_KEY_AUDIT, "False")
    Debug.Print "Profiles     : " & AAM_Export_ListProfiles()
    Debug.Print "Status       : " & AAM_Export_GetStatus()
    Debug.Print "================================"
End Sub
