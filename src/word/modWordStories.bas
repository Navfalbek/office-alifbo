Attribute VB_Name = "modWordStories"
'==============================================================================
' modWordStories - walks every story of a Word document and converts / checks
' text WITHOUT ever assigning .Text to anything larger than the exact
' characters being replaced.
'
' How a range is processed safely:
'  1. Exclusion intervals are collected: field codes and field markers,
'     content-control markers (and placeholder text), comment reference marks,
'     tracked deletions and equations (OMath).
'  2. The rest of the range is split into segments. For each segment the text
'     is read with hidden text included and checked: its length must equal the
'     number of document positions (end-of-cell marks count once). Segments
'     that do not map 1:1 are skipped and reported, never guessed.
'  3. The engine computes change records on the concatenated text.
'  4. Changes are applied from the END to the start. Before every replacement
'     the exact characters in the document are compared with the expected old
'     text; on any mismatch the change is skipped and reported.
'==============================================================================
Option Explicit

Private mMode As Long
Private mDir As Long
Private mLangSkip As Object
Private mSkipLang As Boolean
Private mLangOverride As Boolean
Private mRusAsk As Boolean
Private mRusAskStop As Boolean
Private mTracking As Boolean

Public gWNoPrompts As Boolean       ' batch mode: never show dialogs
Public gWApplied As Long            ' changes applied in this run
Public gWLenErrors As Long          ' range-length verification failures
Public gWResRanges As Collection    ' Check: Range per finding (index = gRes index)
Public gWRevItems As Collection     ' Review: per item a Collection of Array(Range, new, old)

' wd constants used here (literal values keep the module self-contained)
Private Const WD_UNDEFINED As Long = 9999999
Private Const WD_REV_INSERT As Long = 1
Private Const WD_REV_DELETE As Long = 2
Private Const WD_REV_MOVEDFROM As Long = 14
Private Const WD_REV_MOVEDTO As Long = 15

' end-of-cell mark offsets per segment (Variant: Empty or Long array) and the
' total text length while the segments are built
Private mSegC7() As Variant
Private mTextLen As Long

' review items of the current range, waiting for FinalizeReview
Private mPendRev As Collection

' paragraph-break index of the current text (see BuildParaIndex)
Private mBrk() As Long
Private mBrkN As Long
Private mBrkLen As Long

' tracked insertions of the range being processed
Private mInsA() As Long
Private mInsB() As Long
Private mInsN As Long

' language tags: the dominant language of the document is just the default
' (Uzbek text is very often tagged English or Russian), so only OTHER tags count
Private mDomDoc As String
Private mDomLid As Long

'------------------------------------------------------------------------------
' Run setup
'------------------------------------------------------------------------------
Public Sub WS_Begin(ByVal mode As Long, ByVal dirn As Long, ByVal tracking As Boolean)
    Dim v As Variant
    mMode = mode: mDir = dirn: mTracking = tracking
    mSkipLang = CfgBool("Convert", "SkipLanguageTagged", True)
    mLangOverride = CfgBool("Convert", "LanguageTagOverride", True)
    mRusAsk = (LCase$(CfgGet("Convert", "RussianAction", "skip")) = "ask") And Not gWNoPrompts
    mRusAskStop = False
    mDomDoc = ""
    mInsN = 0
    Set mLangSkip = CreateObject("Scripting.Dictionary")
    For Each v In Split(CfgGet("Convert", "SkipLanguageIDs", ""), ",")
        If IsNumeric(Trim$(v)) Then mLangSkip(CLng(Trim$(v))) = True
    Next v
    gWApplied = 0
    gWLenErrors = 0
    If mode = YA_MODE_CHECK Then
        Set gWResRanges = New Collection
        Res_Clear
        Engine_AposReset
    End If
    If mode = YA_MODE_CONVERT Or mode = YA_MODE_REVIEWSCAN Then
        Set gWRevItems = New Collection
        Rev_Clear
    End If
End Sub

'------------------------------------------------------------------------------
' Whole document: all stories, headers/footers, notes, comments, text boxes
'------------------------------------------------------------------------------
Public Sub WS_ProcessDocument(ByVal doc As Document)
    Dim st As Range, junk As Long, t As Long, wasVisible As Boolean, win As Object

    ' Word hides shape properties (and shape anchors) of documents opened
    ' invisibly (batch), so the window is shown for the pass; screen updating
    ' is off, nothing is drawn.
    On Error Resume Next
    Set win = doc.Windows(1)
    wasVisible = True
    If Not win Is Nothing Then
        wasVisible = win.Visible
        If Not wasVisible Then win.Visible = True
    End If
    On Error GoTo 0

    ' touching the first header makes Word create the header/footer stories
    junk = doc.Sections(1).Headers(1).Range.StoryType

    For Each st In doc.StoryRanges
        t = st.StoryType
        If StoryWanted(t) Then
            Do While Not st Is Nothing
                WS_ProcessRange st, StoryLabel(t)
                Set st = st.NextStoryRange
            Loop
        End If
    Next st

    ' text boxes and shapes (also grouped / canvas); wdTextFrameStory is
    ' deliberately skipped above so every frame is handled exactly once.
    If CfgBool("Word", "ConvertTextBoxes", True) Then
        ProcessShapes doc.Shapes, L("where_textbox")
    End If
    If CfgBool("Word", "ConvertHeadersFooters", True) Then
        ' returns ALL shapes of ALL headers/footers of the document
        ProcessShapes doc.Sections(1).Headers(1).Shapes, L("where_headershape")
    End If
    If Not wasVisible Then
        On Error Resume Next
        win.Visible = False
        On Error GoTo 0
    End If
End Sub

Private Function StoryWanted(ByVal t As Long) As Boolean
    Select Case t
        Case 1: StoryWanted = True                                           ' main text
        Case 2, 3: StoryWanted = CfgBool("Word", "ConvertFootnotes", True)    ' foot/endnotes
        Case 4: StoryWanted = CfgBool("Word", "ConvertComments", True)        ' comments
        Case 6 To 11: StoryWanted = CfgBool("Word", "ConvertHeadersFooters", True)
        Case Else: StoryWanted = False      ' 5 text frames (via shapes), 12-17 separators
    End Select
End Function

Private Function StoryLabel(ByVal t As Long) As String
    Select Case t
        Case 1: StoryLabel = L("where_main")
        Case 2: StoryLabel = L("where_footnote")
        Case 3: StoryLabel = L("where_endnote")
        Case 4: StoryLabel = L("where_comment")
        Case 6 To 11: StoryLabel = L("where_header")
        Case Else: StoryLabel = L("where_other")
    End Select
End Function

Private Sub ProcessShapes(ByVal shps As Object, ByVal where As String)
    Dim shp As Object
    On Error GoTo EH
    For Each shp In shps
        ProcessShape shp, where
NextShape:
    Next shp
    Exit Sub
EH:
    Dbg "shape error: " & Err.Number & " " & Err.Description
    Resume NextShape
End Sub

Private Sub ProcessShape(ByVal shp As Object, ByVal where As String)
    Dim gi As Object, hasT As Boolean, tf As Object, prevF As Object, rng As Range, st As Long
    On Error Resume Next
    st = -1
    st = shp.Type        ' read first: an error inside a Select Case header would fall into Case 1
    If st = -1 Then
        Dbg "shape without type: " & Err.Description
        Exit Sub
    End If
    Select Case st
        Case 6                                          ' msoGroup
            For Each gi In shp.GroupItems
                ProcessShape gi, where
            Next gi
            Exit Sub
        Case 20                                         ' msoCanvas
            For Each gi In shp.CanvasItems
                ProcessShape gi, where
            Next gi
            Exit Sub
        Case 24, 15                                     ' SmartArt, legacy WordArt
            Exit Sub
    End Select
    Set tf = shp.TextFrame
    If tf Is Nothing Then Exit Sub
    hasT = False
    hasT = tf.HasText
    If Not hasT Then Exit Sub
    ' linked text boxes: only the first box of a chain, with the whole story
    Set prevF = Nothing
    Set prevF = tf.Previous
    If Not prevF Is Nothing Then Exit Sub
    Set rng = Nothing
    Set rng = tf.ContainingRange
    If rng Is Nothing Then Set rng = tf.TextRange
    On Error GoTo 0
    If Not rng Is Nothing Then WS_ProcessRange rng, where & " " & shp.Name
End Sub

'------------------------------------------------------------------------------
' One range
'------------------------------------------------------------------------------
Public Sub WS_ProcessRange(ByVal rng As Range, ByVal where As String)
    Dim segA() As Long, segB() As Long, segT() As String, segTS() As Long, nSeg As Long
    Dim fullText As String, ch() As YAChange, n As Long, lenBefore As Long, delta As Long
    Dim t0 As Single, t1 As Single, t2 As Single, t3 As Single

    If rng.End <= rng.Start Then Exit Sub
    t0 = Timer
    BuildSegments rng, segA, segB, segT, segTS, nSeg, fullText, where
    If Len(fullText) = 0 Then Exit Sub
    BuildParaIndex fullText
    t1 = Timer
    n = Engine_GetChanges(fullText, mMode, mDir, ch)
    t2 = Timer
    If n = 0 Then Exit Sub

    If mMode = YA_MODE_CHECK Then
        CollectFindings rng, ch, n, segA, segB, segT, segTS, nSeg, where, fullText
        Exit Sub
    End If

    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_PREVIEW Or mMode = YA_MODE_REVIEWSCAN Then
        HostFilter rng, ch, n, segA, segB, segT, segTS, nSeg, fullText
    End If
    If mMode <> YA_MODE_REVIEWSCAN Then Rep_AddChanges ch, n
    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_REVIEWSCAN Then
        CollectReview rng, ch, n, segA, segB, segT, segTS, nSeg, where, fullText
    End If
    t3 = Timer
    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_NORMALIZE Or mMode = YA_MODE_FIXLOOK Then
        lenBefore = rng.End - rng.Start
        delta = ApplyAll(rng, ch, n, segA, segB, segT, segTS, nSeg, fullText)
        ' the range object follows the edits: its length must change by exactly delta
        If Not mTracking Then
            If rng.End - rng.Start <> lenBefore + delta Then gWLenErrors = gWLenErrors + 1
        End If
    End If
    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_REVIEWSCAN Then
        FinalizeReview rng, ch, n, segA, segT, segTS, nSeg
    End If
    If Len(fullText) > 20000 Then
        Dbg where & ": chars=" & Len(fullText) & " segments=" & nSeg & " changes=" & n & _
            " | segments " & Format$(t1 - t0, "0.00") & "s engine " & Format$(t2 - t1, "0.00") & _
            "s filter/report " & Format$(t3 - t2, "0.00") & "s apply " & Format$(Timer - t3, "0.00") & "s"
    End If
End Sub

'------------------------------------------------------------------------------
' Segments (document text that maps 1:1 to positions)
'------------------------------------------------------------------------------
Private Sub AddIv(ByRef ivA() As Long, ByRef ivB() As Long, ByRef nIv As Long, ByVal a As Long, ByVal b As Long)
    If b <= a Then Exit Sub
    If nIv = 0 Then
        ReDim ivA(1 To 16): ReDim ivB(1 To 16)
    ElseIf nIv >= UBound(ivA) Then
        ReDim Preserve ivA(1 To nIv * 2): ReDim Preserve ivB(1 To nIv * 2)
    End If
    nIv = nIv + 1
    ivA(nIv) = a: ivB(nIv) = b
End Sub

Private Sub CollectExclusions(ByVal rng As Range, ByRef ivA() As Long, ByRef ivB() As Long, ByRef nIv As Long)
    Dim f As Field, cc As ContentControl, cm As Comment, rv As Revision, om As OMath
    Dim cs As Long, ce As Long, rs As Long, re As Long
    On Error Resume Next

    ' fields: begin mark + code + separator, and the end mark
    For Each f In rng.Fields
        cs = -1: ce = -1: rs = -1: re = -1
        cs = f.Code.Start: ce = f.Code.End
        If cs >= 0 And ce >= cs Then
            AddIv ivA, ivB, nIv, cs - 1, ce + 1
            Err.Clear
            rs = f.Result.Start: re = f.Result.End
            If Err.Number = 0 And re >= ce Then AddIv ivA, ivB, nIv, re, re + 1
            Err.Clear
        End If
    Next f

    ' content controls: start/end marks; placeholder text is not user text
    For Each cc In rng.ContentControls
        AddCC cc, ivA, ivB, nIv
    Next cc

    ' comment reference marks
    For Each cm In rng.Comments
        AddIv ivA, ivB, nIv, cm.Reference.Start, cm.Reference.End
    Next cm

    ' tracked deletions are not text any more; tracked insertions are remembered:
    ' letters inside them are not changed (that would split the revision)
    mInsN = 0
    If rng.Document.Revisions.Count > 0 Then
        For Each rv In rng.Revisions
            If rv.Type = WD_REV_DELETE Or rv.Type = WD_REV_MOVEDFROM Then
                AddIv ivA, ivB, nIv, rv.Range.Start, rv.Range.End
            ElseIf rv.Type = WD_REV_INSERT Or rv.Type = WD_REV_MOVEDTO Then
                AddIv mInsA, mInsB, mInsN, rv.Range.Start, rv.Range.End
            End If
        Next rv
    End If

    ' equations
    For Each om In rng.OMaths
        AddIv ivA, ivB, nIv, om.Range.Start, om.Range.End
    Next om

    ' anchors of floating shapes occupy one (invisible) position each
    Dim shp As Object, ap As Long, ar As Range
    For Each shp In rng.ShapeRange
        ap = -1
        ap = shp.Anchor.Start
        If ap >= rng.Start And ap < rng.End Then
            Set ar = rng.Duplicate
            ar.SetRange ap, ap + 1
            ar.TextRetrievalMode.IncludeHiddenText = True
            If Len(ar.Text) = 0 Then AddIv ivA, ivB, nIv, ap, ap + 1
        End If
    Next shp
End Sub

' Does the document range [d1, d2) touch a tracked insertion?
Private Function InInsertion(ByVal d1 As Long, ByVal d2 As Long) As Boolean
    Dim i As Long
    For i = 1 To mInsN
        If d1 < mInsB(i) And d2 > mInsA(i) Then InInsertion = True: Exit Function
    Next i
End Function

Private Sub AddCC(ByVal cc As ContentControl, ByRef ivA() As Long, ByRef ivB() As Long, ByRef nIv As Long, Optional ByVal depth As Long = 0)
    Dim sub1 As ContentControl
    On Error Resume Next
    AddIv ivA, ivB, nIv, cc.Range.Start - 1, cc.Range.Start
    AddIv ivA, ivB, nIv, cc.Range.End, cc.Range.End + 1
    If cc.ShowingPlaceholderText Then AddIv ivA, ivB, nIv, cc.Range.Start, cc.Range.End
    If depth < 8 Then
        For Each sub1 In cc.Range.ContentControls
            If sub1.Range.Start <> cc.Range.Start Or sub1.Range.End <> cc.Range.End Then AddCC sub1, ivA, ivB, nIv, depth + 1
        Next sub1
    End If
End Sub

Private Sub BuildSegments(ByVal rng As Range, ByRef segA() As Long, ByRef segB() As Long, ByRef segT() As String, _
                          ByRef segTS() As Long, ByRef nSeg As Long, ByRef fullText As String, ByVal where As String)
    Dim ivA() As Long, ivB() As Long, nIv As Long, i As Long, j As Long, ta As Long, tb As Long
    Dim cur As Long, rs As Long, re As Long, a As Long, b As Long, t As String, r As Range

    rs = rng.Start: re = rng.End
    CollectExclusions rng, ivA, ivB, nIv
    If nIv > 1 Then SortIv ivA, ivB, 1, nIv

    nSeg = 0
    ReDim segA(1 To nIv + 8): ReDim segB(1 To nIv + 8): ReDim segT(1 To nIv + 8): ReDim segTS(1 To nIv + 8)
    ReDim mSegC7(1 To nIv + 8)
    mTextLen = 0
    fullText = ""
    cur = rs
    Set r = rng.Duplicate
    For i = 1 To nIv + 1
        If i <= nIv Then
            a = cur: b = ivA(i)
        Else
            a = cur: b = re
        End If
        If b > re Then b = re
        If a < rs Then a = rs
        If b > a Then
            t = SegText(r, a, b)
            If Len(t) - CountChar(t, Chr$(7)) = b - a Then
                AddSeg segA, segB, segT, segTS, nSeg, fullText, a, b, t
            Else
                RefineSegment r, a, b, segA, segB, segT, segTS, nSeg, fullText, where
            End If
        End If
        If i <= nIv Then
            If ivB(i) > cur Then cur = ivB(i)
        End If
    Next i
    ' one Join instead of growing the string segment by segment
    If nSeg > 0 Then
        Dim parts() As String
        ReDim parts(0 To nSeg - 1)
        For i = 1 To nSeg
            parts(i - 1) = segT(i)
        Next i
        fullText = Join(parts, "")
    End If
End Sub

Private Sub SortIv(ByRef a() As Long, ByRef b() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pv As Long, t As Long
    i = lo: j = hi: pv = a((lo + hi) \ 2)
    Do While i <= j
        Do While a(i) < pv: i = i + 1: Loop
        Do While a(j) > pv: j = j - 1: Loop
        If i <= j Then
            t = a(i): a(i) = a(j): a(j) = t
            t = b(i): b(i) = b(j): b(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortIv a, b, lo, j
    If i < hi Then SortIv a, b, i, hi
End Sub

Private Function SegText(ByVal r As Range, ByVal a As Long, ByVal b As Long) As String
    r.SetRange a, b
    r.TextRetrievalMode.IncludeHiddenText = True
    r.TextRetrievalMode.IncludeFieldCodes = False
    SegText = r.Text
End Function

Private Sub AddSeg(ByRef segA() As Long, ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, _
                   ByRef nSeg As Long, ByRef fullText As String, ByVal a As Long, ByVal b As Long, ByVal t As String)
    Dim p As Long, k As Long, c7() As Long
    If nSeg >= UBound(segA) Then
        ReDim Preserve segA(1 To nSeg * 2): ReDim Preserve segB(1 To nSeg * 2)
        ReDim Preserve segT(1 To nSeg * 2): ReDim Preserve segTS(1 To nSeg * 2)
        ReDim Preserve mSegC7(1 To nSeg * 2)
    End If
    nSeg = nSeg + 1
    segA(nSeg) = a: segB(nSeg) = b: segT(nSeg) = t
    segTS(nSeg) = mTextLen + 1
    mTextLen = mTextLen + Len(t)
    ' offsets of end-of-cell marks (Chr 7: two characters, one position)
    mSegC7(nSeg) = Empty
    p = InStr(1, t, Chr$(7), vbBinaryCompare)
    If p > 0 Then
        ReDim c7(1 To 16)
        Do While p > 0
            k = k + 1
            If k > UBound(c7) Then ReDim Preserve c7(1 To k * 2)
            c7(k) = p
            p = InStr(p + 1, t, Chr$(7), vbBinaryCompare)
        Loop
        ReDim Preserve c7(1 To k)
        mSegC7(nSeg) = c7
    End If
End Sub

' A segment whose text does not map 1:1 contains positions without text
' (unknown object marks). Walk it position by position, drop the empty
' positions and keep the rest. Anything still unclear is masked and reported.
Private Sub RefineSegment(ByVal r As Range, ByVal a As Long, ByVal b As Long, ByRef segA() As Long, ByRef segB() As Long, _
                          ByRef segT() As String, ByRef segTS() As Long, ByRef nSeg As Long, ByRef fullText As String, _
                          ByVal where As String)
    Dim p As Long, sa As Long, t As String, c As String
    If b - a > 20000 Then
        AddSeg segA, segB, segT, segTS, nSeg, fullText, -1, -1, CH_MASK
        Rep_AddSkip "SKIP:UNMAPPED", where
        Exit Sub
    End If
    sa = a
    For p = a To b
        c = "x"
        If p < b Then c = SegText(r, p, p + 1)
        If Len(c) = 0 Or p = b Then
            If p > sa Then
                t = SegText(r, sa, p)
                If Len(t) - CountChar(t, Chr$(7)) = p - sa Then
                    AddSeg segA, segB, segT, segTS, nSeg, fullText, sa, p, t
                Else
                    AddSeg segA, segB, segT, segTS, nSeg, fullText, -1, -1, CH_MASK
                    Rep_AddSkip "SKIP:UNMAPPED", where & ": " & Left$(t, 60)
                End If
            End If
            sa = p + 1
        End If
    Next p
End Sub

Private Function CountChar(ByVal s As String, ByVal c As String) As Long
    CountChar = Len(s) - Len(Replace(s, c, ""))
End Function

' text position -> document position (-1 if not mappable).
' Binary search for the segment, binary search for the end-of-cell marks.
Private Function MapPos(ByVal p As Long, ByRef segA() As Long, ByRef segT() As String, ByRef segTS() As Long, _
                        ByVal nSeg As Long, ByRef segIdx As Long) As Long
    Dim lo As Long, hi As Long, mid_ As Long, i As Long, off As Long, c7 As Variant, before As Long
    MapPos = -1
    If nSeg < 1 Then Exit Function
    If p < segTS(1) Then Exit Function
    lo = 1: hi = nSeg
    Do While lo < hi
        mid_ = (lo + hi + 1) \ 2
        If segTS(mid_) <= p Then lo = mid_ Else hi = mid_ - 1
    Loop
    i = lo
    If segA(i) < 0 Then Exit Function
    off = p - segTS(i)
    If off >= Len(segT(i)) Then Exit Function
    segIdx = i
    If Not IsEmpty(mSegC7(i)) Then
        c7 = mSegC7(i)
        ' number of marks at offsets 1..off  (positions <= off)
        lo = 1: hi = UBound(c7): before = 0
        Do While lo <= hi
            mid_ = (lo + hi) \ 2
            If c7(mid_) <= off Then before = mid_: lo = mid_ + 1 Else hi = mid_ - 1
        Loop
    End If
    MapPos = segA(i) + off - before
End Function

' Document positions [d1, d2) of change c; False if not inside one segment.
Private Function MapChange(ByVal pos As Long, ByVal ln As Long, ByRef segA() As Long, ByRef segT() As String, _
                           ByRef segTS() As Long, ByVal nSeg As Long, ByRef d1 As Long, ByRef d2 As Long) As Boolean
    Dim s1 As Long, s2 As Long, e As Long
    If ln = 0 Then Exit Function
    d1 = MapPos(pos, segA, segT, segTS, nSeg, s1)
    If d1 < 0 Then Exit Function
    e = MapPos(pos + ln - 1, segA, segT, segTS, nSeg, s2)
    If e < 0 Or s1 <> s2 Then Exit Function
    d2 = e + 1
    MapChange = True
End Function

' Document range for change c (Nothing if it cannot be mapped inside one segment)
Private Function ChangeRange(ByVal rng As Range, ByRef c As YAChange, ByRef segA() As Long, ByRef segT() As String, _
                             ByRef segTS() As Long, ByVal nSeg As Long) As Range
    Dim d1 As Long, d2 As Long, r As Range
    If Not MapChange(c.Pos, Len(c.OldText), segA, segT, segTS, nSeg, d1, d2) Then Exit Function
    Set r = rng.Duplicate
    r.SetRange d1, d2
    Set ChangeRange = r
End Function

'------------------------------------------------------------------------------
' Language tags and Russian "ask"
'------------------------------------------------------------------------------
' Positions of paragraph breaks (Chr 13, 7, 10, 12, U+2029) of the current
' text, sorted - built once per range, then each lookup is a binary search
' instead of scanning the paragraph character by character.
Private Sub BuildParaIndex(ByRef t As String)
    Dim codes As Variant, k As Long, p As Long, c As String
    mBrkN = 0
    ReDim mBrk(1 To 64)
    For Each codes In Array(13, 7, 10, 12, &H2029&)
        c = ChrW(codes)
        p = InStr(1, t, c, vbBinaryCompare)
        Do While p > 0
            mBrkN = mBrkN + 1
            If mBrkN > UBound(mBrk) Then ReDim Preserve mBrk(1 To mBrkN * 2)
            mBrk(mBrkN) = p
            p = InStr(p + 1, t, c, vbBinaryCompare)
        Loop
    Next codes
    If mBrkN > 1 Then SortLongs mBrk, 1, mBrkN
    mBrkLen = Len(t)
End Sub

Private Sub SortLongs(ByRef a() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pv As Long, t As Long
    i = lo: j = hi: pv = a((lo + hi) \ 2)
    Do While i <= j
        Do While a(i) < pv: i = i + 1: Loop
        Do While a(j) > pv: j = j - 1: Loop
        If i <= j Then
            t = a(i): a(i) = a(j): a(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then SortLongs a, lo, j
    If i < hi Then SortLongs a, i, hi
End Sub

Private Function ParaBounds(ByRef t As String, ByVal p As Long, ByRef pe As Long) As Long
    Dim lo As Long, hi As Long, m As Long, prevB As Long, nextB As Long
    If mBrkLen <> Len(t) Then BuildParaIndex t
    ' last break before p, first break after p
    prevB = 0: nextB = Len(t) + 1
    lo = 1: hi = mBrkN
    Do While lo <= hi
        m = (lo + hi) \ 2
        If mBrk(m) < p Then
            prevB = mBrk(m): lo = m + 1
        Else
            hi = m - 1
        End If
    Loop
    lo = 1: hi = mBrkN
    Do While lo <= hi
        m = (lo + hi) \ 2
        If mBrk(m) > p Then
            nextB = mBrk(m): hi = m - 1
        Else
            lo = m + 1
        End If
    Loop
    pe = nextB - 1
    ParaBounds = prevB + 1
End Function

Private Sub HostFilter(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                       ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, _
                       ByRef fullText As String)
    Dim i As Long, r As Range, lid As Long, rngLid As Long, ps As Long, pe As Long
    Dim sig As Object, k As String, grp As Long, ans As VbMsgBoxResult, j As Long, storyDom As Long
    Dim plang As Object, lr As Range, d1 As Long, d2 As Long

    ' --- letters inside tracked insertions are left alone
    If mInsN > 0 Then
        For i = 1 To n
            If ch(i).Applied Then
                If MapChange(ch(i).Pos, Len(ch(i).OldText), segA, segT, segTS, nSeg, d1, d2) Then
                    If InInsertion(d1, d2) Then ch(i).Applied = False: ch(i).Reason = "SKIP:REVISION"
                End If
            End If
        Next i
    End If

    ' --- language tag (English / Russian ...). A tag counts only when it is
    '     not the document's dominant language and its script is the script
    '     being converted (a Russian tag on Latin text means nothing).
    If mSkipLang And mLangSkip.Count > 0 Then
        Set sig = CreateObject("Scripting.Dictionary")
        Set plang = CreateObject("Scripting.Dictionary")
        Set lr = rng.Duplicate
        DominantLanguage rng.Document
        storyDom = RangeDominant(rng)
        On Error Resume Next
        rngLid = rng.LanguageID
        On Error GoTo 0
        For i = 1 To n
            If ch(i).Applied Then
                lid = rngLid
                If lid = WD_UNDEFINED Or lid = 0 Then
                    ' language of the paragraph (cached); per change only if mixed
                    lid = ParaLanguage(lr, fullText, ch(i).Pos, segA, segT, segTS, nSeg, plang)
                    If lid = WD_UNDEFINED Or lid = 0 Then
                        lid = 0
                        If MapChange(ch(i).Pos, Len(ch(i).OldText), segA, segT, segTS, nSeg, d1, d2) Then
                            On Error Resume Next
                            lr.SetRange d1, d2
                            lid = lr.LanguageID
                            On Error GoTo 0
                        End If
                    End If
                End If
                If mLangSkip.Exists(lid) And lid <> mDomLid And lid <> storyDom And ScriptMatches(lid) Then
                    ' override when the paragraph is clearly Uzbek
                    ps = ParaBounds(fullText, ch(i).Pos, pe)
                    k = CStr(ps)
                    If Not sig.Exists(k) Then sig(k) = Engine_UzbekSignal(Mid$(fullText, ps, pe - ps + 1), mDir)
                    If Not (mLangOverride And sig(k) >= 2) Then
                        ch(i).Applied = False
                        ch(i).Reason = "SKIP:LANGTAG"
                    End If
                End If
            End If
        Next i
    End If

    ' --- Russian paragraphs: ask the user (RussianAction = ask)
    If mRusAsk And mMode = YA_MODE_CONVERT And Not mRusAskStop Then
        grp = -1
        For i = 1 To n
            If ch(i).Reason = "SKIP:RUSSIAN" And ch(i).GroupId <> grp Then
                grp = ch(i).GroupId
                ps = ParaBounds(fullText, ch(i).Pos, pe)
                Set r = ChangeRange(rng, ch(i), segA, segT, segTS, nSeg)
                On Error Resume Next
                If Not r Is Nothing Then r.Paragraphs(1).Range.Select
                Application.ScreenRefresh
                On Error GoTo 0
                ans = MsgBox(L("msg_russian_ask") & vbCrLf & vbCrLf & Left$(Mid$(fullText, ps, pe - ps + 1), 200), _
                             vbQuestion + vbYesNoCancel, YA_PRODUCT)
                If ans = vbYes Then
                    For j = i To n
                        If ch(j).GroupId = grp And ch(j).Reason = "SKIP:RUSSIAN" Then
                            ch(j).Applied = True: ch(j).Reason = ""
                        End If
                    Next j
                ElseIf ans = vbCancel Then
                    mRusAskStop = True
                    Exit For
                End If
            End If
        Next i
    End If
End Sub

' Language with the most text in the main story (computed once per document).
Private Sub DominantLanguage(ByVal doc As Document)
    Dim d As Object, p As Paragraph, lid As Long, k As Variant, best As Long, cnt As Long
    If mDomDoc = doc.FullName And mDomDoc <> "" Then Exit Sub
    mDomDoc = doc.FullName
    mDomLid = -1
    Set d = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    For Each p In doc.StoryRanges(1).Paragraphs
        cnt = cnt + 1
        If cnt > 5000 Then Exit For
        lid = p.Range.LanguageID
        If lid <> WD_UNDEFINED And lid > 0 Then d(lid) = d(lid) + p.Range.End - p.Range.Start
    Next p
    For Each k In d.Keys
        If d(k) > best Then best = d(k): mDomLid = k
    Next k
End Sub

' Language tag of the paragraph that contains text position p (cached).
Private Function ParaLanguage(ByVal lr As Range, ByRef fullText As String, ByVal p As Long, ByRef segA() As Long, _
                              ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, ByVal cache As Object) As Long
    Dim ps As Long, pe As Long, d1 As Long, d2 As Long, k As String, lid As Long
    ps = ParaBounds(fullText, p, pe)
    k = CStr(ps)
    If cache.Exists(k) Then ParaLanguage = cache(k): Exit Function
    lid = 0
    If MapChange(ps, pe - ps + 1, segA, segT, segTS, nSeg, d1, d2) Then
        On Error Resume Next
        lr.SetRange d1, d2
        lid = lr.LanguageID
        On Error GoTo 0
    End If
    cache(k) = lid
    ParaLanguage = lid
End Function

' Language with the most text inside one range (story, text box, selection).
Private Function RangeDominant(ByVal rng As Range) As Long
    Dim d As Object, p As Paragraph, lid As Long, k As Variant, best As Long, cnt As Long
    RangeDominant = -1
    On Error Resume Next
    lid = rng.LanguageID
    If lid <> WD_UNDEFINED And lid > 0 Then RangeDominant = lid: Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For Each p In rng.Paragraphs
        cnt = cnt + 1
        If cnt > 3000 Then Exit For
        lid = p.Range.LanguageID
        If lid <> WD_UNDEFINED And lid > 0 Then d(lid) = d(lid) + p.Range.End - p.Range.Start
    Next p
    For Each k In d.Keys
        If d(k) > best Then best = d(k): RangeDominant = k
    Next k
End Function

' Cyrillic-script language tags matter only for Cyrillic -> Latin, Latin-script
' tags only for the Latin directions.
Private Function ScriptMatches(ByVal lid As Long) As Boolean
    Dim cyr As Boolean
    Select Case lid
        Case 1049, 2073, 1058, 1059, 1026, 1087, 1088, 1092, 2115, 1071, 3098, 10266, 1104, 1064, 1133, 1157
            cyr = True
    End Select
    If mDir = YA_DIR_CYR2NEW Then ScriptMatches = cyr Else ScriptMatches = Not cyr
End Function

'------------------------------------------------------------------------------
' Applying changes (end -> start), contiguous runs with uniform formatting are
' replaced at once, everything else character group by character group.
'------------------------------------------------------------------------------
' One reusable work range per story keeps it to three Word calls per change:
' SetRange, read .Text (must equal the expected old letters), write .Text.
Private Function ApplyAll(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                          ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, _
                          ByRef fullText As String) As Long
    Dim i As Long, j As Long, k As Long, oldT As String, newT As String, delta As Long
    Dim wr As Range, d1 As Long, d2 As Long, uni As Object, u As Boolean

    Set wr = rng.Duplicate
    wr.TextRetrievalMode.IncludeHiddenText = True
    wr.TextRetrievalMode.IncludeFieldCodes = False
    Set uni = CreateObject("Scripting.Dictionary")
    i = n
    Do While i >= 1
        If Not ch(i).Applied Then
            i = i - 1
        Else
            ' extend the run backwards over contiguous applied changes of the same word
            j = i
            Do While j > 1
                If Not ch(j - 1).Applied Then Exit Do
                If ch(j - 1).Pos + Len(ch(j - 1).OldText) <> ch(j).Pos Then Exit Do
                If ch(j - 1).WordStart <> ch(j).WordStart Then Exit Do
                j = j - 1
            Loop
            If j < i Then
                oldT = "": newT = ""
                For k = j To i
                    oldT = oldT & ch(k).OldText
                    newT = newT & ch(k).NewText
                Next k
                If MapChange(ch(j).Pos, Len(oldT), segA, segT, segTS, nSeg, d1, d2) Then
                    ' a run is replaced at once only when its formatting is uniform; the
                    ' check is done once per paragraph (cached), per run only if mixed
                    u = ParaUniform(wr, fullText, ch(j).Pos, segA, segT, segTS, nSeg, uni)
                    If Not u Then
                        wr.SetRange d1, d2
                        u = UniformFormat(wr)
                    End If
                    If u Then
                        If FastReplace(wr, d1, d2, oldT, newT) Then
                            delta = delta + Len(newT) - Len(oldT)
                            gWApplied = gWApplied + (i - j + 1)
                        Else
                            Dbg "run failed: old=[" & EscU(oldT) & "] at " & d1 & "-" & d2
                            For k = i To j Step -1
                                MarkFailed ch(k), "SKIP:MISMATCH"
                            Next k
                        End If
                        i = j - 1
                        GoTo NextRun
                    End If
                End If
            End If
            ' one by one
            For k = i To j Step -1
                If Not MapChange(ch(k).Pos, Len(ch(k).OldText), segA, segT, segTS, nSeg, d1, d2) Then
                    MarkFailed ch(k), "SKIP:UNMAPPED"
                ElseIf FastReplace(wr, d1, d2, ch(k).OldText, ch(k).NewText) Then
                    delta = delta + Len(ch(k).NewText) - Len(ch(k).OldText)
                    gWApplied = gWApplied + 1
                Else
                    Dbg "change failed: old=[" & EscU(ch(k).OldText) & "] at " & d1 & "-" & d2
                    MarkFailed ch(k), "SKIP:MISMATCH"
                End If
            Next k
            i = j - 1
        End If
NextRun:
    Loop
    ApplyAll = delta
End Function

' wr -> [d1, d2): replace when it holds exactly oldT and is not inside a
' tracked insertion.
Private Function FastReplace(ByVal wr As Range, ByVal d1 As Long, ByVal d2 As Long, ByVal oldT As String, ByVal newT As String) As Boolean
    On Error GoTo EH
    If mInsN > 0 Then
        If InInsertion(d1, d2) Then Exit Function
    End If
    wr.SetRange d1, d2
    If wr.Text <> oldT Then Exit Function
    wr.Text = newT
    FastReplace = True
    Exit Function
EH:
    FastReplace = False
End Function

' Is the paragraph that contains text position p uniformly formatted?
' Cached per paragraph; False when the paragraph spans several segments.
Private Function ParaUniform(ByVal wr As Range, ByRef fullText As String, ByVal p As Long, ByRef segA() As Long, _
                             ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, ByVal cache As Object) As Boolean
    Dim ps As Long, pe As Long, d1 As Long, d2 As Long, k As String
    ps = ParaBounds(fullText, p, pe)
    k = CStr(ps)
    If cache.Exists(k) Then ParaUniform = cache(k): Exit Function
    If MapChange(ps, pe - ps + 1, segA, segT, segTS, nSeg, d1, d2) Then
        wr.SetRange d1, d2
        cache(k) = UniformFormat(wr)
    Else
        cache(k) = False
    End If
    ParaUniform = cache(k)
End Function

Private Sub MarkFailed(ByRef c As YAChange, ByVal reason As String)
    Rep_Unapply c.RuleId, reason, c.WordText
    c.Applied = False
    c.Reason = reason
End Sub

' Used by the Review dialog (later, on any story): collect the tracked
' insertions of the paragraph first, then replace exactly.
Public Function WS_ReplaceExact(ByVal r As Range, ByVal oldT As String, ByVal newT As String) As Boolean
    Dim rv As Revision
    mInsN = 0
    On Error Resume Next
    If r.Document.Revisions.Count > 0 Then
        For Each rv In r.Paragraphs(1).Range.Revisions
            If rv.Type = WD_REV_INSERT Or rv.Type = WD_REV_MOVEDTO Then AddIv mInsA, mInsB, mInsN, rv.Range.Start, rv.Range.End
        Next rv
    End If
    On Error GoTo 0
    WS_ReplaceExact = ReplaceExact(r, oldT, newT)
End Function

' Replaces r (which must contain exactly oldT) with newT.
Private Function ReplaceExact(ByVal r As Range, ByVal oldT As String, ByVal newT As String) As Boolean
    On Error GoTo EH
    r.TextRetrievalMode.IncludeHiddenText = True
    r.TextRetrievalMode.IncludeFieldCodes = False
    If r.Text <> oldT Then Exit Function
    If r.Fields.Count > 0 Then Exit Function
    ' never edit inside a tracked insertion (Range.Revisions is unreliable,
    ' so the insertion intervals collected for the story are used)
    If InInsertion(r.Start, r.End) Then Exit Function
    r.Text = newT
    ReplaceExact = True
    Exit Function
EH:
    ReplaceExact = False
End Function

Private Function UniformFormat(ByVal r As Range) As Boolean
    On Error GoTo EH
    With r.Font
        If Len(.Name) = 0 Then Exit Function
        If .Size = WD_UNDEFINED Or .Bold = WD_UNDEFINED Or .Italic = WD_UNDEFINED Then Exit Function
        If .Underline = WD_UNDEFINED Or .Color = WD_UNDEFINED Or .Hidden = WD_UNDEFINED Then Exit Function
        If .Superscript = WD_UNDEFINED Or .Subscript = WD_UNDEFINED Or .StrikeThrough = WD_UNDEFINED Then Exit Function
        If .SmallCaps = WD_UNDEFINED Or .AllCaps = WD_UNDEFINED Or .Shading.BackgroundPatternColor = WD_UNDEFINED Then Exit Function
    End With
    If r.HighlightColorIndex = WD_UNDEFINED Then Exit Function
    If InInsertion(r.Start, r.End) Then Exit Function
    UniformFormat = True
    Exit Function
EH:
    UniformFormat = False
End Function

'------------------------------------------------------------------------------
' Check findings and review items
'------------------------------------------------------------------------------
Private Sub CollectFindings(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                            ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, _
                            ByVal where As String, ByRef fullText As String)
    Dim i As Long, r As Range, idx As Long
    For i = 1 To n
        Set r = ChangeRange(rng, ch(i), segA, segT, segTS, nSeg)
        If Not r Is Nothing Then
            idx = Res_Add(ch(i), where)
            If idx > 0 Then gWResRanges.Add r
        End If
    Next i
End Sub

Private Sub CollectReview(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                          ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, _
                          ByVal where As String, ByRef fullText As String)
    ' No Range objects here: Word updates every live Range on every edit, so
    ' thousands of them make a big conversion quadratic. Only text positions
    ' are kept; FinalizeReview creates one Range per item after the edits.
    Dim i As Long, idx As Long, key As Long, lastKey As Long, ops As Collection
    Dim ps As Long, pe As Long, w As String, wn As String, d1 As Long, d2 As Long
    Set mPendRev = New Collection
    lastKey = -1
    For i = 1 To n
        If Not ch(i).Applied And ch(i).Confidence = YA_AMBIGUOUS And ch(i).Reason <> "SKIP:LANGTAG" Then
            If ch(i).Reason = "SKIP:RUSSIAN" Then key = -ch(i).GroupId - 1 Else key = ch(i).WordStart
            If MapChange(ch(i).Pos, Len(ch(i).OldText), segA, segT, segTS, nSeg, d1, d2) Then
                If key <> lastKey Then
                    If ch(i).Reason = "SKIP:RUSSIAN" Then
                        ps = ParaBounds(fullText, ch(i).Pos, pe)
                        w = Left$(Mid$(fullText, ps, pe - ps + 1), 80)
                        wn = ""
                    Else
                        w = ch(i).WordText: wn = ch(i).WordNew
                    End If
                    idx = Rev_Add(w, wn, ch(i).Reason, where)
                    If idx = 0 Then Exit For
                    If ch(i).Reason = "SKIP:RUSSIAN" Then gRevKey(idx) = "RUS:" & idx
                    Set ops = New Collection
                    mPendRev.Add ops
                    lastKey = key
                End If
                ops.Add Array(ch(i).Pos, ch(i).OldText, ch(i).NewText)
                gRevChanges(gRevN) = gRevChanges(gRevN) + 1
            End If
        End If
    Next i
End Sub

' After the edits of the range: turn the pending review items into ONE Range
' each (covering the item's letters) + the changes as offsets inside it.
Private Sub FinalizeReview(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                           ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long)
    Dim aPos() As Long, aCum() As Long, na As Long, i As Long, k As Long, cum As Long
    Dim ops As Variant, o As Variant, s1 As Long, sp As Long, ep As Long, dp As Long, r As Range
    Dim newOps As Collection, starts() As Long
    If mPendRev Is Nothing Then Exit Sub
    If mPendRev.Count = 0 Then Exit Sub
    ' applied changes (text order) with the running length difference
    ReDim aPos(1 To n + 1): ReDim aCum(1 To n + 1)
    For i = 1 To n
        If ch(i).Applied Then
            na = na + 1
            cum = cum + Len(ch(i).NewText) - Len(ch(i).OldText)
            aPos(na) = ch(i).Pos: aCum(na) = cum
        End If
    Next i
    For Each ops In mPendRev
        ReDim starts(1 To ops.Count)
        sp = 2147483647: ep = -1: k = 0
        For Each o In ops
            k = k + 1
            dp = MapPos(o(0), segA, segT, segTS, nSeg, s1) + DeltaBefore(aPos, aCum, na, o(0))
            starts(k) = dp
            If dp < sp Then sp = dp
            If dp + Len(o(1)) > ep Then ep = dp + Len(o(1))
        Next o
        Set r = rng.Duplicate
        r.SetRange sp, ep
        Set newOps = New Collection
        k = 0
        For Each o In ops
            k = k + 1
            newOps.Add Array(starts(k) - sp, o(1), o(2))
        Next o
        gWRevItems.Add Array(r, newOps)
    Next ops
    Set mPendRev = Nothing
End Sub

' Sum of the length differences of applied changes before text position p.
Private Function DeltaBefore(ByRef aPos() As Long, ByRef aCum() As Long, ByVal na As Long, ByVal p As Long) As Long
    Dim lo As Long, hi As Long, m As Long
    lo = 1: hi = na
    Do While lo <= hi
        m = (lo + hi) \ 2
        If aPos(m) < p Then DeltaBefore = aCum(m): lo = m + 1 Else hi = m - 1
    Loop
End Function
