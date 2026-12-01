Attribute VB_Name = "modReport"
'==============================================================================
' modReport - collects statistics of a run and builds the report tables.
' The host renders the tables (Word: new document, Excel: new workbook);
' a report is NEVER inserted into the user's file.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private mActive As Boolean
Private mTitle As String
Private mTarget As String
Private mDir As Long
Private mStart As Date
Private mRules As Object        ' rule -> count (applied)
Private mWords As Object        ' old<TAB>new -> count (applied)
Private mSkips As Object        ' reason<TAB>text -> count
Private mAmbig As Object        ' reason<TAB>word -> count (ambiguous, not applied)
Private mFiles As Collection    ' "path<TAB>status<TAB>changes<TAB>message"
Private mNotes As Collection
Private mApplied As Long
Private mAmbigCount As Long
Private mSkipCount As Long
Private mVerify As String       ' "" = not run, "OK", or the differences

Public Sub Rep_Begin(ByVal title As String, ByVal target As String, ByVal dirn As Long)
    Set mRules = NewD(): Set mWords = NewD(): Set mSkips = NewD(): Set mAmbig = NewD()
    Set mFiles = New Collection: Set mNotes = New Collection
    mTitle = title: mTarget = target: mDir = dirn: mStart = Now
    mApplied = 0: mAmbigCount = 0: mSkipCount = 0: mVerify = ""
    mActive = True
End Sub

Private Function NewD() As Object
    Set NewD = CreateObject("Scripting.Dictionary")
    NewD.CompareMode = 0
End Function

Private Sub Bump(ByVal d As Object, ByVal k As String, Optional ByVal by As Long = 1)
    d(k) = d(k) + by
End Sub

Public Function Rep_Active() As Boolean
    Rep_Active = mActive
End Function

' Adds the records of one engine call. Words are counted once per occurrence.
Public Sub Rep_AddChanges(ByRef ch() As YAChange, ByVal n As Long)
    Dim i As Long, lastW As Long, lastSkipW As Long, lastAmbW As Long, t As String
    If Not mActive Then Exit Sub
    lastW = -1: lastSkipW = -1: lastAmbW = -1
    For i = 1 To n
        With ch(i)
            If .Applied Then
                mApplied = mApplied + 1
                Bump mRules, .RuleId
                If .WordStart <> lastW Then
                    Bump mWords, .WordText & vbTab & .WordNew
                    lastW = .WordStart
                End If
            ElseIf .Confidence = YA_AMBIGUOUS Then
                If .WordStart <> lastAmbW Or .Reason = "SKIP:RUSSIAN" Then
                    If .Reason = "SKIP:RUSSIAN" Then
                        If .GroupId <> lastAmbW Then
                            mAmbigCount = mAmbigCount + 1
                            Bump mAmbig, .Reason & vbTab & .WordText & CH_ELLIPSIS
                            lastAmbW = .GroupId
                        End If
                    Else
                        mAmbigCount = mAmbigCount + 1
                        Bump mAmbig, .Reason & vbTab & .WordText
                        lastAmbW = .WordStart
                    End If
                End If
            ElseIf Len(.Reason) > 0 Then
                If .WordStart <> lastSkipW Then
                    mSkipCount = mSkipCount + 1
                    t = .WordText
                    If Len(t) > 80 Then t = Left$(t, 80) & CH_ELLIPSIS
                    Bump mSkips, .Reason & vbTab & t
                    lastSkipW = .WordStart
                End If
            End If
        End With
    Next i
End Sub

' Host-level skips (language tag, protected sheet, locked range ...)
Public Sub Rep_AddSkip(ByVal reason As String, ByVal text As String, Optional ByVal count As Long = 1)
    If Not mActive Then Exit Sub
    mSkipCount = mSkipCount + count
    If Len(text) > 80 Then text = Left$(text, 80) & CH_ELLIPSIS
    Bump mSkips, reason & vbTab & text, count
End Sub

' Host-level correction: a change computed by the engine was not applied.
Public Sub Rep_Unapply(ByVal rule As String, ByVal reason As String, ByVal text As String)
    If Not mActive Then Exit Sub
    mApplied = mApplied - 1
    If mRules.Exists(rule) Then mRules(rule) = mRules(rule) - 1
    Rep_AddSkip reason, text
End Sub

Public Sub Rep_AddNote(ByVal text As String)
    If Not mActive Then Exit Sub
    mNotes.Add text
End Sub

Public Sub Rep_AddFile(ByVal path As String, ByVal status As String, ByVal changes As Long, ByVal msg As String)
    If Not mActive Then Exit Sub
    mFiles.Add path & vbTab & status & vbTab & CStr(changes) & vbTab & msg
End Sub

Public Sub Rep_SetVerify(ByVal result As String)
    mVerify = result
End Sub

Public Function Rep_Applied() As Long
    Rep_Applied = mApplied
End Function

Public Function Rep_AmbiguousCount() As Long
    Rep_AmbiguousCount = mAmbigCount
End Function

Public Function Rep_SkipCount() As Long
    Rep_SkipCount = mSkipCount
End Function

' Short text for a message box.
Public Function Rep_Summary() As String
    Dim t As String, k As Variant, v As Variant
    t = LF("rep_sum_changes", mApplied) & vbCrLf
    If mRules.Count > 0 Then
        For Each k In mRules.Keys
            If mRules(k) > 0 Then t = t & "   " & RuleName(CStr(k)) & ": " & mRules(k) & vbCrLf
        Next k
    End If
    If mAmbigCount > 0 Then t = t & LF("rep_sum_ambig", mAmbigCount) & vbCrLf
    If mSkipCount > 0 Then t = t & LF("rep_sum_skipped", mSkipCount) & vbCrLf
    If mFiles.Count > 0 Then t = t & LF("rep_sum_files", mFiles.Count) & vbCrLf
    For Each v In mNotes
        t = t & vbCrLf & v
    Next v
    If Len(mVerify) > 0 Then
        If mVerify = "OK" Then t = t & vbCrLf & L("rep_verify_ok") Else t = t & vbCrLf & L("rep_verify_fail") & vbCrLf & mVerify
    End If
    Rep_Summary = t
End Function

'------------------------------------------------------------------------------
' Report tables. Each section: a title and a 2-D array (row 1 = header).
'------------------------------------------------------------------------------
Public Function Rep_SectionCount() As Long
    Rep_SectionCount = 6
End Function

Public Function Rep_SectionTitle(ByVal i As Long) As String
    Select Case i
        Case 1: Rep_SectionTitle = L("rep_sec_summary")
        Case 2: Rep_SectionTitle = L("rep_sec_rules")
        Case 3: Rep_SectionTitle = L("rep_sec_words")
        Case 4: Rep_SectionTitle = L("rep_sec_ambig")
        Case 5: Rep_SectionTitle = L("rep_sec_skipped")
        Case 6: Rep_SectionTitle = L("rep_sec_files")
    End Select
End Function

Public Function Rep_SectionData(ByVal i As Long) As Variant
    Select Case i
        Case 1: Rep_SectionData = SummaryTable()
        Case 2: Rep_SectionData = DictTable(mRules, L("rep_col_rule"), L("rep_col_count"), True)
        Case 3: Rep_SectionData = PairTable(mWords, L("rep_col_before"), L("rep_col_after"), L("rep_col_count"), False)
        Case 4: Rep_SectionData = PairTable(mAmbig, L("rep_col_reason"), L("rep_col_word"), L("rep_col_count"), True)
        Case 5: Rep_SectionData = PairTable(mSkips, L("rep_col_reason"), L("rep_col_text"), L("rep_col_count"), True)
        Case 6: Rep_SectionData = FilesTable()
    End Select
End Function

Private Function SummaryTable() As Variant
    Dim a() As Variant, r As Long, v As Variant
    ReDim a(1 To 11 + mNotes.Count, 1 To 2)
    a(1, 1) = L("rep_col_item"): a(1, 2) = L("rep_col_value")
    a(2, 1) = L("rep_title"): a(2, 2) = mTitle
    a(3, 1) = L("rep_target"): a(3, 2) = mTarget
    a(4, 1) = L("rep_direction"): a(4, 2) = DirName(mDir)
    a(5, 1) = L("rep_started"): a(5, 2) = Format$(mStart, "yyyy-mm-dd hh:nn:ss")
    a(6, 1) = L("rep_version"): a(6, 2) = YA_PRODUCT & " " & YA_VERSION
    a(7, 1) = L("rep_applied"): a(7, 2) = mApplied
    a(8, 1) = L("rep_ambiguous"): a(8, 2) = mAmbigCount
    a(9, 1) = L("rep_skipped"): a(9, 2) = mSkipCount
    a(10, 1) = L("rep_verify")
    If mVerify = "OK" Then
        a(10, 2) = L("rep_verify_ok")
    ElseIf Len(mVerify) = 0 Then
        a(10, 2) = "-"
    Else
        a(10, 2) = L("rep_verify_fail") & " " & mVerify
    End If
    a(11, 1) = L("rep_files"): a(11, 2) = mFiles.Count
    r = 11
    For Each v In mNotes
        r = r + 1
        a(r, 1) = L("rep_note"): a(r, 2) = v
    Next v
    SummaryTable = a
End Function

Private Function DictTable(ByVal d As Object, ByVal h1 As String, ByVal h2 As String, ByVal named As Boolean) As Variant
    Dim a() As Variant, k As Variant, r As Long
    ReDim a(1 To d.Count + 1, 1 To 2)
    a(1, 1) = h1: a(1, 2) = h2
    r = 1
    For Each k In d.Keys
        If d(k) > 0 Then
            r = r + 1
            If named Then a(r, 1) = RuleName(CStr(k)) Else a(r, 1) = k
            a(r, 2) = d(k)
        End If
    Next k
    DictTable = Shrink(a, r, 2)
End Function

Private Function PairTable(ByVal d As Object, ByVal h1 As String, ByVal h2 As String, ByVal h3 As String, ByVal firstIsRule As Boolean) As Variant
    Dim a() As Variant, k As Variant, r As Long, p() As String
    ReDim a(1 To d.Count + 1, 1 To 3)
    a(1, 1) = h1: a(1, 2) = h2: a(1, 3) = h3
    r = 1
    For Each k In d.Keys
        p = Split(k, vbTab)
        r = r + 1
        If firstIsRule Then a(r, 1) = RuleName(p(0)) Else a(r, 1) = p(0)
        If UBound(p) >= 1 Then a(r, 2) = p(1)
        a(r, 3) = d(k)
    Next k
    PairTable = Shrink(a, r, 3)
End Function

Private Function FilesTable() As Variant
    Dim a() As Variant, v As Variant, r As Long, p() As String, j As Long
    ReDim a(1 To mFiles.Count + 1, 1 To 4)
    a(1, 1) = L("rep_col_file"): a(1, 2) = L("rep_col_status"): a(1, 3) = L("rep_col_count"): a(1, 4) = L("rep_col_message")
    r = 1
    For Each v In mFiles
        p = Split(v, vbTab)
        r = r + 1
        For j = 0 To 3
            If UBound(p) >= j Then a(r, j + 1) = p(j)
        Next j
    Next v
    FilesTable = a
End Function

Private Function Shrink(ByRef a() As Variant, ByVal rows As Long, ByVal cols As Long) As Variant
    Dim b() As Variant, i As Long, j As Long
    ReDim b(1 To rows, 1 To cols)
    For i = 1 To rows
        For j = 1 To cols
            b(i, j) = a(i, j)
        Next j
    Next i
    Shrink = b
End Function
