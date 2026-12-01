Attribute VB_Name = "modTests"
'==============================================================================
' modTests - runs the converter against tests/corpus.txt.
'
' corpus.txt (UTF-8):
'   [old2new]            section = direction / mode, see below
'   input<TAB>expected   one case per line; \uXXXX escapes allowed
'   # comment
'
' Sections: old2new, cyr2new, new2old, new2cyr, normalize-old, normalize-new,
'           check   (expected = comma list of finding kinds: OLD,AMBIG,
'                    HOMOGLYPH,LOOKALIKE,APOS or "-" for none),
'           fixlook (expected = text after "Fix look-alikes"),
'           russian (expected = 1 or 0)
' Options may follow the section name: [old2new Convert.NormalizeTutuq=1]
'
' The tests always use the embedded default settings, never the user's.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

' Interactive entry point (Alt+F8): asks for the corpus when needed.
Public Sub RunAllTests()
    Dim p As String, r As String
    p = CfgGet("Paths", "TestCorpus", "")
    If Len(p) = 0 Or Not FileExists(p) Then p = PickFile(L("tests_pick"))
    If Len(p) = 0 Then Exit Sub
    r = YA_API_RunTests(p)
    Debug.Print r
    MsgBox Left$(r, 1000), IIf(Left$(r, 4) = "PASS", vbInformation, vbExclamation), YA_PRODUCT & " - tests"
End Sub

' Automation entry point used by build.ps1. Returns "PASS x/y" or "FAIL ...".
' Writes the detailed log next to the corpus (corpus.result.txt).
Public Function YA_API_RunTests(ByVal corpusPath As String) As String
    Dim t As String, lines() As String, i As Long, ln As String, sect As String
    Dim parts() As String, inp As String, expect As String, got As String
    Dim total As Long, failed As Long, logT As String, failT As String

    On Error GoTo EH
    Settings_UseDefaultsOnly True
    t = ReadUtf8(corpusPath)
    lines = Split(NormEol(t), vbCrLf)
    sect = "old2new"
    For i = LBound(lines) To UBound(lines)
        ln = lines(i)
        If Len(Trim$(ln)) = 0 Then
        ElseIf Left$(Trim$(ln), 1) = "#" Then
        ElseIf Left$(ln, 1) = "[" And Right$(Trim$(ln), 1) = "]" Then
            sect = BeginSection(Mid$(Trim$(ln), 2, Len(Trim$(ln)) - 2))
        Else
            parts = Split(ln, vbTab)
            If UBound(parts) >= 1 Then
                inp = Unesc(parts(0))
                expect = Unesc(parts(1))
                got = RunCase(sect, inp)
                total = total + 1
                If got = expect Then
                    logT = logT & "ok   [" & sect & "] " & EscU(inp) & vbCrLf
                Else
                    failed = failed + 1
                    failT = failT & "FAIL line " & (i + 1) & " [" & sect & "] " & EscU(inp) & _
                            "  expected=" & EscU(expect) & "  got=" & EscU(got) & vbCrLf
                End If
            End If
        End If
    Next i
    Settings_UseDefaultsOnly False
    On Error Resume Next
    WriteUtf8 Left$(corpusPath, InStrRev(corpusPath, ".") - 1) & ".result.txt", failT & vbCrLf & logT
    On Error GoTo 0
    If failed = 0 Then
        YA_API_RunTests = "PASS " & total & "/" & total
    Else
        YA_API_RunTests = "FAIL " & failed & " of " & total & vbCrLf & failT
    End If
    Exit Function
EH:
    Settings_UseDefaultsOnly False
    YA_API_RunTests = "ERROR " & Err.Number & ": " & Err.Description & " (line " & (i + 1) & ")"
End Function

' Resets to defaults and applies "[name Section.Key=Value ...]" options.
Private Function BeginSection(ByVal header As String) As String
    Dim toks() As String, j As Long, p As Long, sk As String, dotPos As Long
    Settings_UseDefaultsOnly True
    toks = Split(Trim$(header), " ")
    For j = 1 To UBound(toks)
        p = InStr(1, toks(j), "=")
        If p > 0 Then
            sk = Left$(toks(j), p - 1)
            dotPos = InStr(1, sk, ".")
            If dotPos > 0 Then CfgSet Left$(sk, dotPos - 1), Mid$(sk, dotPos + 1), Mid$(toks(j), p + 1)
        End If
    Next j
    Engine_Reset
    BeginSection = LCase$(toks(0))
End Function

Private Function RunCase(ByVal sect As String, ByVal inp As String) As String
    Dim ch() As YAChange, n As Long
    Select Case sect
        Case "old2new": RunCase = ConvertText(inp, YA_DIR_OLD2NEW)
        Case "cyr2new": RunCase = ConvertText(inp, YA_DIR_CYR2NEW)
        Case "new2old": RunCase = ConvertText(inp, YA_DIR_NEW2OLD)
        Case "new2cyr": RunCase = ConvertText(inp, YA_DIR_NEW2CYR)
        Case "normalize-old"
            n = Engine_GetChanges(inp, YA_MODE_NORMALIZE, YA_DIR_OLD2NEW, ch)
            RunCase = ApplyChanges(inp, ch, n)
        Case "normalize-new"
            n = Engine_GetChanges(inp, YA_MODE_NORMALIZE, YA_DIR_NEW2OLD, ch)
            RunCase = ApplyChanges(inp, ch, n)
        Case "fixlook"
            n = Engine_GetChanges(inp, YA_MODE_FIXLOOK, YA_DIR_OLD2NEW, ch)
            RunCase = ApplyChanges(inp, ch, n)
        Case "check"
            Engine_AposReset
            n = Engine_GetChanges(inp, YA_MODE_CHECK, YA_DIR_OLD2NEW, ch)
            RunCase = Kinds(ch, n)
        Case "russian"
            RunCase = IIf(Engine_IsProbablyRussian(inp), "1", "0")
        Case Else
            RunCase = "?section " & sect
    End Select
End Function

' Sorted, distinct finding kinds: "AMBIG,OLD" (or "-")
Private Function Kinds(ByRef ch() As YAChange, ByVal n As Long) As String
    Dim names(1 To 5) As String, seen(1 To 5) As Boolean, i As Long, j As Long, r As String
    names(1) = "AMBIG": names(2) = "APOS": names(3) = "HOMOGLYPH": names(4) = "LOOKALIKE": names(5) = "OLD"
    For i = 1 To n
        For j = 1 To 5
            If ch(i).RuleId = "CHK:" & names(j) Then seen(j) = True
        Next j
    Next i
    For j = 1 To 5
        If seen(j) Then
            If Len(r) > 0 Then r = r & ","
            r = r & names(j)
        End If
    Next j
    If Len(r) = 0 Then r = "-"
    Kinds = r
End Function

' File picker usable in Word and Excel (Office FileDialog).
Public Function PickFile(ByVal title As String) As String
    Dim fd As Object
    On Error GoTo EH
    Set fd = Application.FileDialog(3)      ' msoFileDialogFilePicker
    fd.Title = title
    fd.AllowMultiSelect = False
    If fd.Show = -1 Then PickFile = fd.SelectedItems(1)
    Exit Function
EH:
    PickFile = ""
End Function

Public Function PickFolder(ByVal title As String, Optional ByVal initial As String = "") As String
    Dim fd As Object
    On Error GoTo EH
    Set fd = Application.FileDialog(4)      ' msoFileDialogFolderPicker
    fd.Title = title
    If Len(initial) > 0 Then fd.InitialFileName = initial & "\"
    If fd.Show = -1 Then PickFolder = fd.SelectedItems(1)
    Exit Function
EH:
    PickFolder = ""
End Function
