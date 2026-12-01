Attribute VB_Name = "modWordMain"
'==============================================================================
' modWordMain - Word host: ribbon actions (Host_* procedures, same names in
' the Excel add-in), undo grouping, verification, backup, reports, batch API.
'==============================================================================
Option Explicit

Private Const WD_NO_PROTECTION As Long = -1
Private Const WD_WORD As Long = 2
Private Const WD_NO_HIGHLIGHT As Long = 0

' Word options switched off while converting (restored afterwards): checking
' spelling/grammar as you type and background repagination slow down every
' single edit in big documents.
Private Type TWordState
    saved As Boolean
    spell As Boolean
    grammar As Boolean
    pagination As Boolean
End Type

Private mHl As Collection            ' Array(Range, original highlight index)
Private mResForm As Object           ' modeless results form
Private mReviewFresh As Boolean      ' review items come from the last conversion

Public Function Host_Name() As String
    Host_Name = "Word"
End Function

Public Sub Host_Init()
    Chars_Init
End Sub

Private Function ActiveDoc() As Document
    On Error Resume Next
    Set ActiveDoc = ActiveDocument
    On Error GoTo 0
    If ActiveDoc Is Nothing Then MsgBox L("msg_no_document"), vbInformation, YA_PRODUCT
End Function

Private Function CanModify(ByVal doc As Document) As Boolean
    If doc.ProtectionType <> WD_NO_PROTECTION Then
        MsgBox L("msg_doc_protected"), vbExclamation, YA_PRODUCT
        Exit Function
    End If
    CanModify = True
End Function

Private Sub WordFreeze(ByRef st As TWordState)
    On Error Resume Next
    If st.saved Then Exit Sub
    st.spell = Options.CheckSpellingAsYouType
    st.grammar = Options.CheckGrammarAsYouType
    st.pagination = Options.Pagination
    st.saved = True
    Options.CheckSpellingAsYouType = False
    Options.CheckGrammarAsYouType = False
    Options.Pagination = False
End Sub

Private Sub WordRestore(ByRef st As TWordState)
    On Error Resume Next
    If Not st.saved Then Exit Sub
    Options.CheckSpellingAsYouType = st.spell
    Options.CheckGrammarAsYouType = st.grammar
    Options.Pagination = st.pagination
    st.saved = False
End Sub

'==============================================================================
' Conversion core
'   sel = Nothing  -> whole document (all stories)
'   useUndo        -> one Application.UndoRecord, so ONE Ctrl+Z reverts it all
' Returns the number of applied changes, or -1 when verification failed (the
' conversion was rolled back) or an error occurred.
'==============================================================================
Private Function ConvertCore(ByVal doc As Document, ByVal sel As Range, ByVal dirn As Long, ByVal useUndo As Boolean, _
                             ByRef msg As String) As Long
    Dim before As String, after As String, trackOld As Boolean, verify As Boolean, ur As Object, recording As Boolean
    Dim ws As TWordState, t0 As Single

    On Error GoTo EH
    t0 = Timer
    WordFreeze ws
    trackOld = doc.TrackRevisions
    verify = CfgBool("Word", "VerifyAfterConvert", True)
    If verify Then before = WV_Snapshot(doc)
    If useUndo Then
        Set ur = Application.UndoRecord
        ur.StartCustomRecord L("undo_name")
        recording = True
    End If
    If CfgBool("Word", "TrackChanges", False) Then doc.TrackRevisions = True
    WS_Begin YA_MODE_CONVERT, dirn, doc.TrackRevisions
    If sel Is Nothing Then
        WS_ProcessDocument doc
        If CfgBool("Word", "ConvertDocProperties", False) Then ConvertDocProps doc, dirn
    Else
        WS_ProcessRange sel, L("where_selection")
    End If
    doc.TrackRevisions = trackOld
    If recording Then ur.EndCustomRecord: recording = False
    mReviewFresh = True
    Dbg "convert: " & gWApplied & " changes in " & Format$(Timer - t0, "0.0") & " s"

    If verify Then
        after = WV_Snapshot(doc)
        msg = WV_Compare(before, after)
        If gWLenErrors > 0 Then msg = msg & L("verify_len") & " " & gWLenErrors & vbCrLf
        If Len(msg) > 0 Then
            Rep_SetVerify msg
            If useUndo And gWApplied > 0 Then doc.Undo 1
            mReviewFresh = False
            WordRestore ws
            ConvertCore = -1
            Exit Function
        End If
        Rep_SetVerify "OK"
    End If
    WordRestore ws
    Dbg "convert+verify: " & Format$(Timer - t0, "0.0") & " s"
    ConvertCore = gWApplied
    Exit Function
EH:
    msg = L("msg_error") & " " & Err.Description
    On Error Resume Next
    WordRestore ws
    doc.TrackRevisions = trackOld
    If recording Then ur.EndCustomRecord
    If useUndo And gWApplied > 0 Then doc.Undo 1     ' roll back the partial conversion
    Rep_SetVerify msg
    mReviewFresh = False
    ConvertCore = -1
End Function

Private Sub ConvertDocProps(ByVal doc As Document, ByVal dirn As Long)
    Dim nm As Variant, v As String, nv As String
    On Error Resume Next
    For Each nm In Array("Title", "Subject", "Keywords", "Comments", "Category", "Manager", "Company")
        v = ""
        v = CStr(doc.BuiltInDocumentProperties(nm).Value)
        If Len(v) > 0 Then
            nv = ConvertText(v, dirn)
            If nv <> v Then
                doc.BuiltInDocumentProperties(nm).Value = nv
                Rep_AddNote L("rep_docprop") & " " & nm & ": " & v & " " & CH_ARROW & " " & nv
            End If
        End If
    Next nm
End Sub

Private Sub AfterConvert(ByVal n As Long, ByVal msg As String)
    Dim t As String
    If n < 0 Then
        MsgBox L("msg_verify_failed") & vbCrLf & vbCrLf & msg, vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    t = Rep_Summary()
    If gRevN > 0 And CfgBool("Convert", "OfferReview", True) Then
        If MsgBox(t & vbCrLf & vbCrLf & L("msg_review_now"), vbQuestion + vbYesNo, YA_PRODUCT) = vbYes Then
            ShowReviewForm
        End If
    Else
        MsgBox t, vbInformation, YA_PRODUCT
    End If
    If CfgBool("Convert", "ShowReport", False) Then Host_ShowReport
End Sub

'==============================================================================
' Ribbon actions
'==============================================================================
Public Sub Host_ConvertSelection()
    Dim doc As Document, n As Long, msg As String, sel As Range
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If Selection.Start = Selection.End Then
        MsgBox L("msg_no_selection"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If Not CanModify(doc) Then Exit Sub
    Set sel = Selection.Range
    Rep_Begin L("rep_title_convert"), doc.Name & " (" & L("where_selection") & ")", CurrentDirection()
    Application.ScreenUpdating = False
    n = ConvertCore(doc, sel, CurrentDirection(), True, msg)
    Application.ScreenUpdating = True
    AfterConvert n, msg
End Sub

Public Sub Host_ConvertAll()
    Dim doc As Document, n As Long, msg As String
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If Not CanModify(doc) Then Exit Sub
    Rep_Begin L("rep_title_convert"), doc.FullName, CurrentDirection()
    If CfgBool("Word", "BackupInteractive", False) Then
        If Not BackupDoc(doc) Then Exit Sub
    End If
    Application.ScreenUpdating = False
    n = ConvertCore(doc, Nothing, CurrentDirection(), True, msg)
    Application.ScreenUpdating = True
    AfterConvert n, msg
End Sub

Private Function BackupDoc(ByVal doc As Document) As Boolean
    Dim p As String
    On Error GoTo EH
    If Len(doc.Path) = 0 Then
        BackupDoc = True                ' never saved: nothing to copy, Undo still works
        Exit Function
    End If
    p = BackupPathFor(doc.FullName, "")
    Fso().CopyFile doc.FullName, p, True
    Rep_AddNote L("msg_backup_created") & " " & p
    If Not doc.Saved Then Rep_AddNote L("msg_backup_unsaved")
    BackupDoc = True
    Exit Function
EH:
    BackupDoc = (MsgBox(L("msg_backup_failed") & " " & Err.Description & vbCrLf & L("msg_continue"), _
                        vbExclamation + vbYesNo, YA_PRODUCT) = vbYes)
End Function

Public Sub Host_Preview()
    Dim doc As Document
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    Rep_Begin L("rep_title_preview"), doc.FullName, CurrentDirection()
    Application.ScreenUpdating = False
    WS_Begin YA_MODE_PREVIEW, CurrentDirection(), False
    WS_ProcessDocument doc
    Application.ScreenUpdating = True
    If MsgBox(L("msg_preview_head") & vbCrLf & vbCrLf & Rep_Summary() & vbCrLf & vbCrLf & L("msg_open_report"), _
              vbInformation + vbYesNo, YA_PRODUCT) = vbYes Then Host_ShowReport
End Sub

Public Sub Host_NormalizeApostrophes()
    Dim doc As Document, ur As Object
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If Not CanModify(doc) Then Exit Sub
    Rep_Begin L("rb_btnNormalize"), doc.FullName, CurrentDirection()
    Application.ScreenUpdating = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord L("rb_btnNormalize")
    WS_Begin YA_MODE_NORMALIZE, CurrentDirection(), doc.TrackRevisions
    If Selection.Start <> Selection.End Then
        WS_ProcessRange Selection.Range, L("where_selection")
    Else
        WS_ProcessDocument doc
    End If
    ur.EndCustomRecord
    Application.ScreenUpdating = True
    MsgBox LF("msg_normalized", gWApplied), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_FixLookalikes()
    Dim doc As Document, ur As Object
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If Not CanModify(doc) Then Exit Sub
    Rep_Begin L("rb_btnFixLook"), doc.FullName, CurrentDirection()
    Application.ScreenUpdating = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord L("rb_btnFixLook")
    WS_Begin YA_MODE_FIXLOOK, CurrentDirection(), doc.TrackRevisions
    WS_ProcessDocument doc
    ur.EndCustomRecord
    Application.ScreenUpdating = True
    MsgBox LF("msg_fixed", gWApplied), vbInformation, YA_PRODUCT
End Sub

'------------------------------------------------------------------------------
' Check
'------------------------------------------------------------------------------
Private Function RunCheck(ByVal doc As Document) As Long
    Dim keep As Variant, c As Collection, i As Long
    Application.ScreenUpdating = False
    WS_Begin YA_MODE_CHECK, CurrentDirection(), False
    WS_ProcessDocument doc
    keep = Res_CompactApos()
    If Not IsEmpty(keep) Then
        Set c = New Collection
        If gResN > 0 Then
            For i = 1 To gResN
                c.Add gWResRanges(keep(i))
            Next i
        End If
        Set gWResRanges = c
    End If
    Application.ScreenUpdating = True
    RunCheck = gResTotal
End Function

Public Sub Host_Check()
    Dim doc As Document
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If RunCheck(doc) = 0 Then
        MsgBox L("msg_check_clean"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If mResForm Is Nothing Then Set mResForm = New frmResults
    mResForm.RefreshList
    mResForm.Show vbModeless
End Sub

Public Sub Host_RefreshCheck()
    Dim doc As Document
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    RunCheck doc
End Sub

Public Sub Host_JumpTo(ByVal i As Long)
    Dim r As Range
    On Error Resume Next
    If gWResRanges Is Nothing Then Exit Sub
    If i < 1 Or i > gWResRanges.Count Then Exit Sub
    Set r = gWResRanges(i)
    r.Select
    ActiveWindow.ScrollIntoView r, True
End Sub

Public Sub Host_HighlightFindings()
    Dim i As Long, r As Range, ur As Object, color As Long
    If gWResRanges Is Nothing Then Exit Sub
    If gWResRanges.Count = 0 Then Exit Sub
    color = CfgLong("Word", "HighlightColor", 4)
    If mHl Is Nothing Then Set mHl = New Collection
    Set ur = Application.UndoRecord
    ur.StartCustomRecord L("btn_highlight")
    On Error Resume Next
    For i = 1 To gWResRanges.Count
        Set r = gWResRanges(i)
        mHl.Add Array(r, r.HighlightColorIndex)
        r.HighlightColorIndex = color
    Next i
    ur.EndCustomRecord
End Sub

Public Sub Host_RemoveHighlights()
    Dim i As Long, a As Variant, doc As Document, st As Range, r As Range, color As Long, cnt As Long
    On Error Resume Next
    If Not mHl Is Nothing Then
        If mHl.Count > 0 Then
            For i = mHl.Count To 1 Step -1
                a = mHl(i)
                a(0).HighlightColorIndex = a(1)
            Next i
            Set mHl = New Collection
            Exit Sub
        End If
    End If
    ' nothing remembered (document reopened): remove our highlight colour
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    color = CfgLong("Word", "HighlightColor", 4)
    If MsgBox(L("msg_remove_hl_color"), vbQuestion + vbYesNo, YA_PRODUCT) <> vbYes Then Exit Sub
    For Each st In doc.StoryRanges
        Set r = st.Duplicate
        With r.Find
            .ClearFormatting
            .Text = ""
            .Highlight = True
            .Format = True
            .Forward = True
            .Wrap = 0
        End With
        Do While r.Find.Execute
            If r.HighlightColorIndex = color Then r.HighlightColorIndex = WD_NO_HIGHLIGHT: cnt = cnt + 1
            r.Collapse 0
            If r.End >= st.End Then Exit Do
        Loop
    Next st
    MsgBox LF("msg_hl_removed", cnt), vbInformation, YA_PRODUCT
End Sub

'------------------------------------------------------------------------------
' Review ambiguous words
'------------------------------------------------------------------------------
Public Sub Host_Review()
    Dim doc As Document
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    WS_Begin YA_MODE_REVIEWSCAN, CurrentDirection(), False
    WS_ProcessDocument doc
    Application.ScreenUpdating = True
    If gRevN = 0 Then
        MsgBox L("msg_no_ambiguous"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    ShowReviewForm
End Sub

Private Sub ShowReviewForm()
    Dim f As frmReview, ur As Object, n As Long, doc As Document
    Set doc = ActiveDoc(): If doc Is Nothing Then Exit Sub
    If Not CanModify(doc) Then Exit Sub
    Set ur = Application.UndoRecord
    ur.StartCustomRecord L("rb_btnReview")
    Set f = New frmReview
    f.Show
    n = f.ConvertedCount
    Unload f
    ur.EndCustomRecord
    MsgBox LF("rev_done", n), vbInformation, YA_PRODUCT
End Sub

' Review item = Array(span Range, ops) where ops are Array(offset, old, new)
' relative to the start of the span.
Public Sub Host_RevJump(ByVal i As Long)
    Dim it As Variant, r As Range
    On Error Resume Next
    it = gWRevItems(i)
    Set r = it(0).Duplicate
    r.Expand WD_WORD
    r.Select
    ActiveWindow.ScrollIntoView r, True
End Sub

Public Function Host_RevApply(ByVal i As Long) As Boolean
    Dim it As Variant, ops As Collection, o As Variant, ok As Boolean, k As Long, span As Range, r As Range
    On Error GoTo EH
    it = gWRevItems(i)
    Set span = it(0)
    Set ops = it(1)
    ok = True
    For k = ops.Count To 1 Step -1              ' last first: earlier offsets stay valid
        o = ops(k)
        Set r = span.Duplicate
        r.SetRange span.Start + o(0), span.Start + o(0) + Len(o(1))
        If Not WS_ReplaceExact(r, o(1), o(2)) Then ok = False
    Next k
    Host_RevApply = ok
    Exit Function
EH:
    Host_RevApply = False
End Function

'------------------------------------------------------------------------------
' Report: a NEW document, never the user's file
'------------------------------------------------------------------------------
Public Sub Host_ShowReport()
    Dim doc As Document, r As Range, i As Long, data As Variant, t As Table, ln As String
    Dim rr As Long, cc As Long, rows As Long, cols As Long, nP As Long, allT As String
    Dim heads() As Long, tStart() As Long, tEnd() As Long, tCols() As Long, nSec As Long
    If Not Rep_Active() Then
        MsgBox L("msg_no_report"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    On Error GoTo EH
    Application.ScreenUpdating = False
    nSec = Rep_SectionCount()
    ReDim heads(0 To nSec): ReDim tStart(1 To nSec): ReDim tEnd(1 To nSec): ReDim tCols(1 To nSec)

    ' 1) all text at once: one paragraph per heading / table row
    allT = YA_PRODUCT & " - " & L("rep_title")
    nP = 1: heads(0) = 1
    For i = 1 To nSec
        data = Rep_SectionData(i)
        rows = UBound(data, 1): cols = UBound(data, 2)
        allT = allT & vbCr & Rep_SectionTitle(i)
        nP = nP + 1: heads(i) = nP
        If rows > 1 Then
            tStart(i) = nP + 1: tCols(i) = cols
            For rr = 1 To rows
                ln = ""
                For cc = 1 To cols
                    ln = ln & CleanCell(data(rr, cc))
                    If cc < cols Then ln = ln & vbTab
                Next cc
                allT = allT & vbCr & ln
                nP = nP + 1
            Next rr
            tEnd(i) = nP
        Else
            allT = allT & vbCr & "-"
            nP = nP + 1
        End If
    Next i
    Set doc = Documents.Add
    doc.Content.Text = allT

    ' 2) heading styles (paragraph indexes are still 1:1)
    doc.Paragraphs(heads(0)).Range.Style = doc.Styles(-2)          ' wdStyleHeading1
    For i = 1 To nSec
        doc.Paragraphs(heads(i)).Range.Style = doc.Styles(-3)      ' wdStyleHeading2
    Next i

    ' 3) tables, from the last to the first so indexes stay valid
    For i = nSec To 1 Step -1
        If tStart(i) > 0 Then
            Set r = doc.Range(doc.Paragraphs(tStart(i)).Range.Start, doc.Paragraphs(tEnd(i)).Range.End)
            Set t = r.ConvertToTable(Separator:=1, NumColumns:=tCols(i))     ' wdSeparateByTabs
            t.Borders.Enable = True
            t.Rows(1).Range.Font.Bold = True
            t.Rows(1).HeadingFormat = True
        End If
    Next i
    doc.Saved = True
    Application.ScreenUpdating = True
    doc.Activate
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox L("msg_error") & " " & Err.Description, vbExclamation, YA_PRODUCT
End Sub

Private Function CleanCell(ByVal v As Variant) As String
    Dim s As String
    s = CStr(v)
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr$(7), " ")
    CleanCell = s
End Function

Public Sub Host_UndoLast()
    MsgBox L("msg_word_undo"), vbInformation, YA_PRODUCT
End Sub

'==============================================================================
' Batch / automation API
' Returns "OK|<changes>|<ambiguous>|<message>" or "ERR|0|0|<message>"
'==============================================================================
Public Function Host_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim doc As Document, oldSec As Long, n As Long, msg As String, fmt As Long, su As Boolean
    On Error GoTo EH
    oldSec = Application.AutomationSecurity
    Application.AutomationSecurity = 3              ' msoAutomationSecurityForceDisable
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    gWNoPrompts = True
    Set doc = Documents.Open(FileName:=inPath, ConfirmConversions:=False, ReadOnly:=True, _
                             AddToRecentFiles:=False, PasswordDocument:="YA#no-password#", Visible:=False)
    If doc.ProtectionType <> WD_NO_PROTECTION Then
        doc.Close 0
        Host_BatchConvertFile = "ERR|0|0|" & L("msg_doc_protected")
        GoTo Done
    End If
    fmt = doc.SaveFormat
    n = ConvertCore(doc, Nothing, dirn, False, msg)
    If n < 0 Then
        doc.Close 0
        Host_BatchConvertFile = "ERR|0|0|" & L("msg_verify_failed") & " " & Replace(msg, vbCrLf, "; ")
        GoTo Done
    End If
    doc.SaveAs2 FileName:=outPath, FileFormat:=fmt, AddToRecentFiles:=False
    doc.Close 0
    Host_BatchConvertFile = "OK|" & n & "|" & gRevN & "|"
Done:
    gWNoPrompts = False
    Application.AutomationSecurity = oldSec
    Application.ScreenUpdating = su
    Exit Function
EH:
    Host_BatchConvertFile = "ERR|0|0|" & Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close 0
    Resume Done
End Function

' Called by the Excel add-in (mixed batch) and by tests/run-integration.ps1
Public Function YA_API_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    If Not Rep_Active() Then Rep_Begin L("rep_batch_title"), inPath, dirn
    YA_API_BatchConvertFile = Host_BatchConvertFile(inPath, outPath, dirn)
End Function

' Test entry: convert a file, then accept EVERY Review item (as if the user
' pressed "Convert" for each), save. Returns "OK|<changes>|<review items applied>|"
Public Function YA_API_ConvertAndReviewAll(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim doc As Document, n As Long, msg As String, i As Long, ok As Long, fmt As Long
    On Error GoTo EH
    If Not Rep_Active() Then Rep_Begin L("rep_batch_title"), inPath, dirn
    gWNoPrompts = True
    Set doc = Documents.Open(FileName:=inPath, ConfirmConversions:=False, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    fmt = doc.SaveFormat
    n = ConvertCore(doc, Nothing, dirn, False, msg)
    If n < 0 Then doc.Close 0: YA_API_ConvertAndReviewAll = "ERR|0|0|" & msg: GoTo Done
    For i = 1 To gRevN
        If Host_RevApply(i) Then ok = ok + 1
    Next i
    doc.SaveAs2 FileName:=outPath, FileFormat:=fmt, AddToRecentFiles:=False
    doc.Close 0
    YA_API_ConvertAndReviewAll = "OK|" & n & "|" & ok & "|"
Done:
    gWNoPrompts = False
    Exit Function
EH:
    YA_API_ConvertAndReviewAll = "ERR|0|0|" & Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close 0
    Resume Done
End Function

' Check a file without changing it; returns "OK|<findings>|<summary by kind>"
Public Function YA_API_CheckFile(ByVal inPath As String) As String
    Dim doc As Document, i As Long, k As Object, key As Variant, s As String
    On Error GoTo EH
    Set doc = Documents.Open(FileName:=inPath, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    RunCheck doc
    Set k = CreateObject("Scripting.Dictionary")
    For i = 1 To gResN
        k(gResRule(i)) = k(gResRule(i)) + 1
    Next i
    For Each key In k.Keys
        s = s & key & "=" & k(key) & ";"
    Next key
    doc.Close 0
    YA_API_CheckFile = "OK|" & gResTotal & "|" & s
    Exit Function
EH:
    YA_API_CheckFile = "ERR|0|" & Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close 0
End Function
