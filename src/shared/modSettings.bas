Attribute VB_Name = "modSettings"
'==============================================================================
' modSettings - settings, mapping table and exception list storage.
'
' Files (plain UTF-8, created with defaults on first run):
'   %APPDATA%\YangiAlifbo\settings.ini    options
'   %APPDATA%\YangiAlifbo\mapping.ini     the letter mapping table
'   %APPDATA%\YangiAlifbo\exceptions.txt  user-editable exception lists
'
' All file I/O goes through ADODB.Stream / Scripting.FileSystemObject (late
' bound) so Unicode paths (e.g. Cyrillic user names) and UTF-8 text are safe.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Public Const YA_VERSION As String = "1.0.1"
Public Const YA_PRODUCT As String = "Yangi Alifbo"

Private mSet As Object          ' Scripting.Dictionary  "section|key" (lower) -> value
Private mLoaded As Boolean
Private mDefaultsOnly As Boolean ' tests: ignore the user's files

'------------------------------------------------------------------------------
' Paths
'------------------------------------------------------------------------------
Public Function AppDataDir() As String
    AppDataDir = ExpandEnv("%APPDATA%") & "\YangiAlifbo"
End Function

Public Function SettingsPath() As String
    SettingsPath = AppDataDir() & "\settings.ini"
End Function

Public Function MappingPath() As String
    MappingPath = AppDataDir() & "\mapping.ini"
End Function

Public Function ExceptionsPath() As String
    ExceptionsPath = AppDataDir() & "\exceptions.txt"
End Function

Public Function ExpandEnv(ByVal s As String) As String
    On Error Resume Next
    ExpandEnv = CreateObject("WScript.Shell").ExpandEnvironmentStrings(s)
    If Err.Number <> 0 Or Len(ExpandEnv) = 0 Then ExpandEnv = Environ$(Replace(s, "%", ""))
End Function

Public Function MyDocumentsDir() As String
    On Error Resume Next
    MyDocumentsDir = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
End Function

'------------------------------------------------------------------------------
' File helpers (Unicode safe)
'------------------------------------------------------------------------------
Public Function Fso() As Object
    Static o As Object
    If o Is Nothing Then Set o = CreateObject("Scripting.FileSystemObject")
    Set Fso = o
End Function

Public Function FileExists(ByVal p As String) As Boolean
    On Error Resume Next
    FileExists = Fso().FileExists(p)
End Function

Public Function FolderExists(ByVal p As String) As Boolean
    On Error Resume Next
    FolderExists = Fso().FolderExists(p)
End Function

' Creates the folder and all missing parents.
Public Sub EnsureFolder(ByVal p As String)
    Dim parent As String
    If Len(p) = 0 Then Exit Sub
    If FolderExists(p) Then Exit Sub
    parent = Fso().GetParentFolderName(p)
    If Len(parent) > 0 And Not FolderExists(parent) Then EnsureFolder parent
    Fso().CreateFolder p
End Sub

Public Function ReadUtf8(ByVal path As String) As String
    Dim st As Object, t As String
    Chars_Init
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2                 ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile path
    t = st.ReadText(-1)         ' adReadAll
    st.Close
    If Len(t) > 0 Then
        If Left$(t, 1) = CH_BOM Then t = Mid$(t, 2)
    End If
    ReadUtf8 = t
End Function

Public Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2       ' adSaveCreateOverWrite
    st.Close
End Sub

' Normalises line breaks to vbCrLf.
Public Function NormEol(ByVal t As String) As String
    t = Replace(t, vbCrLf, vbLf)
    t = Replace(t, vbCr, vbLf)
    NormEol = Replace(t, vbLf, vbCrLf)
End Function

'------------------------------------------------------------------------------
' First run: create the folder and the default files.
'------------------------------------------------------------------------------
Public Sub EnsureAppData()
    On Error GoTo EH
    EnsureFolder AppDataDir()
    If Not FileExists(SettingsPath()) Then WriteUtf8 SettingsPath(), NormEol(EmbeddedSettings())
    If Not FileExists(MappingPath()) Then WriteUtf8 MappingPath(), NormEol(EmbeddedMapping())
    If Not FileExists(ExceptionsPath()) Then WriteUtf8 ExceptionsPath(), NormEol(EmbeddedExceptions())
    Exit Sub
EH:
    ' Not fatal: the embedded defaults are used.
    Debug.Print "EnsureAppData: " & Err.Description
End Sub

'------------------------------------------------------------------------------
' Tests use the embedded defaults only, so results never depend on the user.
'------------------------------------------------------------------------------
Public Sub Settings_UseDefaultsOnly(ByVal flag As Boolean)
    mDefaultsOnly = flag
    mLoaded = False
    Engine_Reset
End Sub

Public Function Settings_DefaultsOnly() As Boolean
    Settings_DefaultsOnly = mDefaultsOnly
End Function

Public Sub Settings_Reload()
    mLoaded = False
    Engine_Reset
    Lang_Reset
End Sub

Private Sub EnsureLoaded()
    Dim t As String
    If mLoaded Then Exit Sub
    Set mSet = CreateObject("Scripting.Dictionary")
    mSet.CompareMode = 1        ' text compare
    ParseKeyValues EmbeddedSettings(), mSet
    If Not mDefaultsOnly Then
        EnsureAppData
        On Error Resume Next
        If FileExists(SettingsPath()) Then
            t = ReadUtf8(SettingsPath())
            If Err.Number = 0 Then ParseKeyValues t, mSet
        End If
        On Error GoTo 0
    End If
    mLoaded = True
End Sub

' Parses "key=value" lines of an INI text into dict("section|key").
Public Sub ParseKeyValues(ByVal text As String, ByVal d As Object)
    Dim lines() As String, i As Long, ln As String, sect As String, p As Long
    lines = Split(NormEol(text), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) = 0 Then
        ElseIf Left$(ln, 1) = ";" Or Left$(ln, 1) = "#" Then
        ElseIf Left$(ln, 1) = "[" And Right$(ln, 1) = "]" Then
            sect = LCase$(Mid$(ln, 2, Len(ln) - 2))
        Else
            p = InStr(1, ln, "=")
            If p > 1 Then d(sect & "|" & LCase$(Trim$(Left$(ln, p - 1)))) = Trim$(Mid$(ln, p + 1))
        End If
    Next i
End Sub

' Returns the trimmed, non-comment lines of one [section] of an INI text.
Public Function IniSectionLines(ByVal text As String, ByVal section As String) As Collection
    Dim c As New Collection, lines() As String, i As Long, ln As String, inSect As Boolean
    lines = Split(NormEol(text), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Len(ln) > 0 Then
            If Left$(ln, 1) = "[" And Right$(ln, 1) = "]" Then
                inSect = (StrComp(Mid$(ln, 2, Len(ln) - 2), section, vbTextCompare) = 0)
            ElseIf inSect And Left$(ln, 1) <> ";" And Left$(ln, 1) <> "#" Then
                c.Add ln
            End If
        End If
    Next i
    Set IniSectionLines = c
End Function

' Value of "key = value" inside a section ("" if missing). Value is Unesc'ed.
Public Function IniValue(ByVal text As String, ByVal section As String, ByVal key As String) As String
    Dim c As Collection, v As Variant, p As Long
    Set c = IniSectionLines(text, section)
    For Each v In c
        p = InStr(1, v, "=")
        If p > 1 Then
            If StrComp(Trim$(Left$(v, p - 1)), key, vbTextCompare) = 0 Then
                IniValue = Unesc(Trim$(Mid$(v, p + 1)))
                Exit Function
            End If
        End If
    Next v
End Function

'------------------------------------------------------------------------------
' Settings access
'------------------------------------------------------------------------------
Public Function CfgGet(ByVal section As String, ByVal key As String, Optional ByVal def As String = "") As String
    Dim k As String
    EnsureLoaded
    k = LCase$(section) & "|" & LCase$(key)
    If mSet.Exists(k) Then CfgGet = mSet(k) Else CfgGet = def
End Function

Public Function CfgLong(ByVal section As String, ByVal key As String, Optional ByVal def As Long = 0) As Long
    Dim v As String
    v = CfgGet(section, key, CStr(def))
    If IsNumeric(v) Then CfgLong = CLng(v) Else CfgLong = def
End Function

Public Function CfgBool(ByVal section As String, ByVal key As String, Optional ByVal def As Boolean = False) As Boolean
    Dim v As String
    v = LCase$(CfgGet(section, key, IIf(def, "1", "0")))
    CfgBool = (v = "1" Or v = "true" Or v = "yes")
End Function

' Character settings are stored escaped (backslash-u + 4 hex digits) and returned decoded.
Public Function CfgChar(ByVal section As String, ByVal key As String, ByVal defCode As Long) As String
    Dim v As String
    v = Unesc(CfgGet(section, key, ""))
    If Len(v) = 0 Then v = ChrW(defCode)
    CfgChar = Left$(v, 1)
End Function

Public Sub CfgSet(ByVal section As String, ByVal key As String, ByVal value As String)
    EnsureLoaded
    mSet(LCase$(section) & "|" & LCase$(key)) = value
End Sub

' Writes settings.ini, keeping the comments/layout of the default template.
Public Sub Settings_Save()
    Dim lines() As String, i As Long, ln As String, sect As String, p As Long
    Dim k As String, outT As String, written As Object, key As String, v As Variant
    EnsureLoaded
    If mDefaultsOnly Then Exit Sub
    Set written = CreateObject("Scripting.Dictionary")
    written.CompareMode = 1
    lines = Split(NormEol(EmbeddedSettings()), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        ln = lines(i)
        If Left$(Trim$(ln), 1) = "[" And Right$(Trim$(ln), 1) = "]" Then
            sect = LCase$(Mid$(Trim$(ln), 2, Len(Trim$(ln)) - 2))
        ElseIf Len(Trim$(ln)) > 0 And Left$(Trim$(ln), 1) <> ";" Then
            p = InStr(1, ln, "=")
            If p > 1 Then
                key = Trim$(Left$(ln, p - 1))
                k = sect & "|" & LCase$(key)
                If mSet.Exists(k) Then ln = key & "=" & mSet(k)
                written(k) = True
            End If
        End If
        outT = outT & ln & vbCrLf
    Next i
    ' keys that are not in the template (future versions)
    For Each v In mSet.Keys
        If Not written.Exists(v) Then
            outT = outT & "; extra" & vbCrLf & "[" & Split(v, "|")(0) & "]" & vbCrLf & Split(v, "|")(1) & "=" & mSet(v) & vbCrLf
        End If
    Next v
    EnsureFolder AppDataDir()
    WriteUtf8 SettingsPath(), outT
    Engine_Reset
End Sub

'------------------------------------------------------------------------------
' Mapping table and exceptions
'------------------------------------------------------------------------------
Public Function MappingText() As String
    MappingText = UserFileOrDefault(MappingPath(), EmbeddedMapping())
End Function

Public Function ExceptionsText() As String
    ExceptionsText = UserFileOrDefault(ExceptionsPath(), EmbeddedExceptions())
End Function

Private Function UserFileOrDefault(ByVal p As String, ByVal def As String) As String
    If mDefaultsOnly Then UserFileOrDefault = def: Exit Function
    EnsureAppData
    On Error GoTo UseDef
    If FileExists(p) Then
        UserFileOrDefault = WithMissingSections(ReadUtf8(p), def)
        Exit Function
    End If
UseDef:
    UserFileOrDefault = def
End Function

' Files created by an older version lack sections added later: those come
' from the built-in defaults (the user's own sections always win).
Private Function WithMissingSections(ByVal userT As String, ByVal defT As String) As String
    Dim lines() As String, i As Long, ln As String, addT As String, inMissing As Boolean
    lines = Split(NormEol(defT), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        ln = Trim$(lines(i))
        If Left$(ln, 1) = "[" And Right$(ln, 1) = "]" Then
            inMissing = (InStr(1, userT, ln, vbTextCompare) = 0)
        End If
        If inMissing Then addT = addT & lines(i) & vbCrLf
    Next i
    If Len(addT) > 0 Then WithMissingSections = NormEol(userT) & vbCrLf & addT Else WithMissingSections = userT
End Function

' Adds a word to a section of exceptions.txt ([Ignore], [NoMerge], [ForceConvert]).
Public Function AppendException(ByVal section As String, ByVal word As String) As Boolean
    Dim t As String, lines() As String, i As Long, outT As String, done As Boolean
    On Error GoTo EH
    EnsureAppData
    t = ExceptionsText()
    lines = Split(NormEol(t), vbCrLf)
    For i = LBound(lines) To UBound(lines)
        outT = outT & lines(i) & vbCrLf
        If Not done Then
            If StrComp(Trim$(lines(i)), "[" & section & "]", vbTextCompare) = 0 Then
                outT = outT & word & vbCrLf
                done = True
            End If
        End If
    Next i
    If Not done Then outT = outT & vbCrLf & "[" & section & "]" & vbCrLf & word & vbCrLf
    ' drop the extra trailing line break added by the loop
    If Right$(outT, 4) = vbCrLf & vbCrLf Then outT = Left$(outT, Len(outT) - 2)
    WriteUtf8 ExceptionsPath(), outT
    Engine_Reset
    AppendException = True
    Exit Function
EH:
    AppendException = False
End Function

' Opens a text file in Notepad (Unicode-safe).
Public Sub OpenInNotepad(ByVal p As String)
    On Error Resume Next
    EnsureAppData
    CreateObject("WScript.Shell").Run "notepad.exe """ & p & """", 1, False
End Sub

Public Sub OpenFolder(ByVal p As String)
    On Error Resume Next
    EnsureFolder p
    CreateObject("WScript.Shell").Run "explorer.exe """ & p & """", 1, False
End Sub

'------------------------------------------------------------------------------
' Optional diagnostics: [General] DebugLog=1 -> %APPDATA%\YangiAlifbo\debug.log
'------------------------------------------------------------------------------
Public Sub Dbg(ByVal msg As String)
    Dim st As Object, p As String
    If Not CfgBool("General", "DebugLog", False) Then Exit Sub
    On Error Resume Next
    p = AppDataDir() & "\debug.log"
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    If FileExists(p) Then st.LoadFromFile p: st.Position = st.Size
    st.WriteText Format$(Now, "hh:nn:ss") & " " & msg & vbCrLf
    st.SaveToFile p, 2
    st.Close
End Sub

'------------------------------------------------------------------------------
' Small shared utilities
'------------------------------------------------------------------------------
Public Function TimeStamp() As String
    TimeStamp = Format$(Now, "yyyymmdd_hhnnss")
End Function

' Backup path "<folder>\<base>_backup_<timestamp>.<ext>"
Public Function BackupPathFor(ByVal fullName As String, ByVal ext As String) As String
    Dim folder As String, base As String
    folder = CfgGet("Backup", "Folder", "")
    If Len(folder) = 0 Then folder = Fso().GetParentFolderName(fullName)
    If Len(folder) = 0 Then folder = MyDocumentsDir() & "\YangiAlifbo backups"
    EnsureFolder folder
    base = Fso().GetBaseName(fullName)
    If Len(ext) = 0 Then ext = Fso().GetExtensionName(fullName)
    If Len(ext) = 0 Then ext = "bak"
    BackupPathFor = folder & "\" & base & "_backup_" & TimeStamp() & "." & ext
End Function

' Direction stored in settings (1..3)
Public Function CurrentDirection() As Long
    Dim d As Long
    d = CfgLong("General", "Direction", 1)
    If d < 1 Or d > YA_DIR_MAX Then d = 1
    CurrentDirection = d
End Function

Public Sub SetCurrentDirection(ByVal d As Long)
    If d < 1 Or d > YA_DIR_MAX Then d = 1
    CfgSet "General", "Direction", CStr(d)
    On Error Resume Next
    Settings_Save
End Sub
