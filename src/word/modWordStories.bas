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

    If rng.End <= rng.Start Then Exit Sub
    BuildSegments rng, segA, segB, segT, segTS, nSeg, fullText, where
    If Len(fullText) = 0 Then Exit Sub
    n = Engine_GetChanges(fullText, mMode, mDir, ch)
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
    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_NORMALIZE Or mMode = YA_MODE_FIXLOOK Then
        lenBefore = rng.End - rng.Start
        delta = ApplyAll(rng, ch, n, segA, segB, segT, segTS, nSeg)
        ' the range object follows the edits: its length must change by exactly delta
        If Not mTracking Then
            If rng.End - rng.Start <> lenBefore + delta Then gWLenErrors = gWLenErrors + 1
        End If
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
    ' sort intervals by start (few of them)
    For i = 2 To nIv
        ta = ivA(i): tb = ivB(i)
        j = i - 1
        Do While j >= 1
            If ivA(j) <= ta Then Exit Do
            ivA(j + 1) = ivA(j): ivB(j + 1) = ivB(j)
            j = j - 1
        Loop
        ivA(j + 1) = ta: ivB(j + 1) = tb
    Next i

    nSeg = 0
    ReDim segA(1 To nIv + 8): ReDim segB(1 To nIv + 8): ReDim segT(1 To nIv + 8): ReDim segTS(1 To nIv + 8)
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
End Sub

Private Function SegText(ByVal r As Range, ByVal a As Long, ByVal b As Long) As String
    r.SetRange a, b
    r.TextRetrievalMode.IncludeHiddenText = True
    r.TextRetrievalMode.IncludeFieldCodes = False
    SegText = r.Text
End Function

Private Sub AddSeg(ByRef segA() As Long, ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, _
                   ByRef nSeg As Long, ByRef fullText As String, ByVal a As Long, ByVal b As Long, ByVal t As String)
    If nSeg >= UBound(segA) Then
        ReDim Preserve segA(1 To nSeg * 2): ReDim Preserve segB(1 To nSeg * 2)
        ReDim Preserve segT(1 To nSeg * 2): ReDim Preserve segTS(1 To nSeg * 2)
    End If
    nSeg = nSeg + 1
    segA(nSeg) = a: segB(nSeg) = b: segT(nSeg) = t
    segTS(nSeg) = Len(fullText) + 1
    fullText = fullText & t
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

' text position -> document position (-1 if not mappable)
Private Function MapPos(ByVal p As Long, ByRef segA() As Long, ByRef segT() As String, ByRef segTS() As Long, _
                        ByVal nSeg As Long, ByRef segIdx As Long) As Long
    Dim i As Long, off As Long
    MapPos = -1
    For i = nSeg To 1 Step -1
        If p >= segTS(i) Then
            If segA(i) < 0 Then Exit Function
            off = p - segTS(i)
            If off >= Len(segT(i)) Then Exit Function
            segIdx = i
            MapPos = segA(i) + off - CountChar(Left$(segT(i), off), Chr$(7))
            Exit Function
        End If
    Next i
End Function

' Document range for change c (Nothing if it cannot be mapped inside one segment)
Private Function ChangeRange(ByVal rng As Range, ByRef c As YAChange, ByRef segA() As Long, ByRef segT() As String, _
                             ByRef segTS() As Long, ByVal nSeg As Long) As Range
    Dim d1 As Long, d2 As Long, s1 As Long, s2 As Long, r As Range
    d1 = MapPos(c.Pos, segA, segT, segTS, nSeg, s1)
    If d1 < 0 Then Exit Function
    If Len(c.OldText) = 0 Then Exit Function
    d2 = MapPos(c.Pos + Len(c.OldText) - 1, segA, segT, segTS, nSeg, s2)
    If d2 < 0 Or s1 <> s2 Then Exit Function
    Set r = rng.Duplicate
    r.SetRange d1, d2 + 1
    Set ChangeRange = r
End Function

'------------------------------------------------------------------------------
' Language tags and Russian "ask"
'------------------------------------------------------------------------------
Private Function ParaBounds(ByRef t As String, ByVal p As Long, ByRef pe As Long) As Long
    Dim a As Long, b As Long
    a = p
    Do While a > 1
        If IsParaBreakCode(CodeAt(t, a - 1)) Then Exit Do
        a = a - 1
    Loop
    b = p
    Do While b < Len(t)
        If IsParaBreakCode(CodeAt(t, b + 1)) Then Exit Do
        b = b + 1
    Loop
    pe = b
    ParaBounds = a
End Function

Private Sub HostFilter(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                       ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long, _
                       ByRef fullText As String)
    Dim i As Long, r As Range, lid As Long, rngLid As Long, ps As Long, pe As Long
    Dim sig As Object, k As String, grp As Long, ans As VbMsgBoxResult, j As Long, storyDom As Long

    ' --- letters inside tracked insertions are left alone
    If mInsN > 0 Then
        For i = 1 To n
            If ch(i).Applied Then
                Set r = ChangeRange(rng, ch(i), segA, segT, segTS, nSeg)
                If Not r Is Nothing Then
                    If InInsertion(r.Start, r.End) Then ch(i).Applied = False: ch(i).Reason = "SKIP:REVISION"
                End If
            End If
        Next i
    End If

    ' --- language tag (English / Russian ...). A tag counts only when it is
    '     not the document's dominant language and its script is the script
    '     being converted (a Russian tag on Latin text means nothing).
    If mSkipLang And mLangSkip.Count > 0 Then
        Set sig = CreateObject("Scripting.Dictionary")
        DominantLanguage rng.Document
        storyDom = RangeDominant(rng)
        On Error Resume Next
        rngLid = rng.LanguageID
        On Error GoTo 0
        For i = 1 To n
            If ch(i).Applied Then
                lid = rngLid
                If lid = WD_UNDEFINED Or lid = 0 Then
                    Set r = ChangeRange(rng, ch(i), segA, segT, segTS, nSeg)
                    lid = 0
                    If Not r Is Nothing Then
                        On Error Resume Next
                        lid = r.LanguageID
                        On Error GoTo 0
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
Private Function ApplyAll(ByVal rng As Range, ByRef ch() As YAChange, ByVal n As Long, ByRef segA() As Long, _
                          ByRef segB() As Long, ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long) As Long
    Dim i As Long, j As Long, k As Long, oldT As String, newT As String, r As Range, delta As Long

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
                Set r = RunRange(rng, ch(j).Pos, Len(oldT), segA, segT, segTS, nSeg)
                If Not r Is Nothing Then
                    If UniformFormat(r) Then
                        If ReplaceExact(r, oldT, newT) Then
                            delta = delta + Len(newT) - Len(oldT)
                            gWApplied = gWApplied + (i - j + 1)
                        Else
                            Dbg "run failed: old=[" & EscU(oldT) & "] range=" & r.Start & "-" & r.End & " text=[" & EscU(r.Text) & "] revs=" & r.Revisions.Count & " fields=" & r.Fields.Count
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
                Set r = ChangeRange(rng, ch(k), segA, segT, segTS, nSeg)
                If r Is Nothing Then
                    MarkFailed ch(k), "SKIP:UNMAPPED"
                ElseIf ReplaceExact(r, ch(k).OldText, ch(k).NewText) Then
                    delta = delta + Len(ch(k).NewText) - Len(ch(k).OldText)
                    gWApplied = gWApplied + 1
                Else
                    Dbg "change failed: old=[" & EscU(ch(k).OldText) & "] range=" & r.Start & "-" & r.End & " text=[" & EscU(r.Text) & "] revs=" & r.Revisions.Count
                    MarkFailed ch(k), "SKIP:MISMATCH"
                End If
            Next k
            i = j - 1
        End If
NextRun:
    Loop
    ApplyAll = delta
End Function

Private Function RunRange(ByVal rng As Range, ByVal p As Long, ByVal ln As Long, ByRef segA() As Long, _
                          ByRef segT() As String, ByRef segTS() As Long, ByVal nSeg As Long) As Range
    Dim c As YAChange
    c.Pos = p
    c.OldText = String$(ln, "x")
    Set RunRange = ChangeRange(rng, c, segA, segT, segTS, nSeg)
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
    Dim i As Long, r As Range, idx As Long, key As Long, lastKey As Long, items As Collection
    Dim ps As Long, pe As Long, w As String, wn As String
    lastKey = -1
    For i = 1 To n
        If Not ch(i).Applied And ch(i).Confidence = YA_AMBIGUOUS And ch(i).Reason <> "SKIP:LANGTAG" Then
            If ch(i).Reason = "SKIP:RUSSIAN" Then key = -ch(i).GroupId - 1 Else key = ch(i).WordStart
            Set r = ChangeRange(rng, ch(i), segA, segT, segTS, nSeg)
            If Not r Is Nothing Then
                If key <> lastKey Then
                    If ch(i).Reason = "SKIP:RUSSIAN" Then
                        ps = ParaBounds(fullText, ch(i).Pos, pe)
                        w = Left$(Mid$(fullText, ps, pe - ps + 1), 80)
                        wn = ""
                    Else
                        w = ch(i).WordText: wn = ch(i).WordNew
                    End If
                    idx = Rev_Add(w, wn, ch(i).Reason, where)
                    If idx = 0 Then Exit Sub
                    If ch(i).Reason = "SKIP:RUSSIAN" Then gRevKey(idx) = "RUS:" & idx
                    Set items = New Collection
                    gWRevItems.Add items
                    lastKey = key
                End If
                items.Add Array(r, ch(i).NewText, ch(i).OldText)
                gRevChanges(gRevN) = gRevChanges(gRevN) + 1
            End If
        End If
    Next i
End Sub
