Attribute VB_Name = "modPptScan"
'==============================================================================
' modPptScan - walks a presentation and converts / checks text.
'
' Safety rules:
'  * Text is changed only through Characters(start, len) of the text frame,
'    so the formatting of every letter (bold, colour, hyperlink...) is kept.
'    Paragraphs, bullets and line breaks are never touched.
'  * Every edited text frame is read back; any difference undoes the edit.
'  * Date / slide-number placeholders (fields) and comments are never changed.
'  * Every change is written to an undo log (PowerPoint cannot undo macro
'    edits reliably); interactive conversions also save a backup copy first.
'
' Text locators ("loc") = container "|" shape path
'   container: s:<SlideID>   n:<SlideID> (notes page)
'              m:<design>    l:<design>:<layout>
'   path:      <shape Id>[/t<row>,<col>][/n<node>][/ct][/ax<type>,<group>]
'   Shape Ids are unique per slide, also inside groups.
'==============================================================================
Option Explicit

Private mMode As Long
Private mDir As Long
Private mModify As Boolean
Private mSelA As Long           ' text selection [mSelA, mSelB) in characters, 0 = none
Private mSelB As Long
Private mSkipLang As Boolean    ' SkipLanguageTagged
Private mLangOverride As Boolean
Private mLangSkip As Object     ' language IDs to leave alone
Private mDomLid As Long         ' dominant language of the presentation (-1 = none)
Private mDomDone As Boolean

Public gPApplied As Long
Public gPResLoc As Collection   ' Check: "loc|pos|len" per finding (index = gRes index)
Public gPRevItems As Collection ' Review: Array(loc, wordStartAfter, wordText, ops Collection)
Public gPUndo As Collection     ' undo log: Array(kind, object, ops Collection)
Public gPUndoPres As String     ' FullName of the presentation the undo log belongs to

'------------------------------------------------------------------------------
Public Sub PS_Begin(ByVal mode As Long, ByVal dirn As Long)
    mMode = mode: mDir = dirn
    mModify = (mode = YA_MODE_CONVERT Or mode = YA_MODE_NORMALIZE Or mode = YA_MODE_FIXLOOK)
    gPApplied = 0
    mSelA = 0: mSelB = 0
    Dim v As Variant
    mSkipLang = CfgBool("Convert", "SkipLanguageTagged", True)
    mLangOverride = CfgBool("Convert", "LanguageTagOverride", True)
    Set mLangSkip = CreateObject("Scripting.Dictionary")
    For Each v In Split(CfgGet("Convert", "SkipLanguageIDs", ""), ",")
        If IsNumeric(Trim$(v)) Then mLangSkip(CLng(Trim$(v))) = True
    Next v
    mDomLid = -1: mDomDone = False
    If mModify And gPUndo Is Nothing Then Set gPUndo = New Collection
    If mode = YA_MODE_CHECK Then
        Set gPResLoc = New Collection
        Res_Clear
        Engine_AposReset
    End If
    If mode = YA_MODE_CONVERT Or mode = YA_MODE_REVIEWSCAN Then
        Set gPRevItems = New Collection
        Rev_Clear
    End If
End Sub

' Starts a fresh undo log for one modifying operation on pres.
Public Sub PS_StartUndo(ByVal pres As Object)
    Set gPUndo = New Collection
    gPUndoPres = pres.FullName
End Sub

'------------------------------------------------------------------------------
Public Sub PS_ProcessPresentation(ByVal pres As Object)
    Dim sld As Object, d As Long, j As Long, n As Long, ms As Object
    For Each sld In pres.Slides
        PS_ProcessSlide sld
    Next sld
    If CfgBool("PowerPoint", "ConvertMasters", True) Then
        For d = 1 To pres.Designs.Count
            Set ms = pres.Designs(d).SlideMaster
            ProcessShapes ms.Shapes, "m:" & d, L("where_master") & " " & d
            For j = 1 To ms.CustomLayouts.Count
                ProcessShapes ms.CustomLayouts(j).Shapes, "l:" & d & ":" & j, L("where_layout") & " " & ms.CustomLayouts(j).Name
            Next j
        Next d
    End If
    If mModify Then
        On Error Resume Next
        For Each sld In pres.Slides
            n = n + sld.Comments.Count
        Next sld
        On Error GoTo 0
        If n > 0 Then Rep_AddSkip "SKIP:PPTCOMMENT", L("where_comment"), n
    End If
End Sub

Public Sub PS_ProcessSlide(ByVal sld As Object)
    Dim w As String, hasN As Boolean
    w = L("where_slide") & " " & sld.SlideIndex
    ProcessShapes sld.Shapes, "s:" & sld.SlideID, w
    If CfgBool("PowerPoint", "ConvertNotes", True) Then
        On Error Resume Next
        hasN = False
        hasN = sld.HasNotesPage          ' never create a notes page
        On Error GoTo 0
        If hasN Then ProcessShapes sld.NotesPage.Shapes, "n:" & sld.SlideID, w & " (" & L("where_notes") & ")"
    End If
End Sub

' One shape of a selection; a, b = selected characters (0 = whole shape)
Public Sub PS_ProcessShape(ByVal shp As Object, ByVal where As String, Optional ByVal a As Long = 0, Optional ByVal b As Long = 0)
    mSelA = a: mSelB = b
    ProcessShape shp, PS_Container(shp), where & " / " & shp.Name
    mSelA = 0: mSelB = 0
End Sub

' Container part of a locator for a shape (slide shapes only; "" otherwise)
Public Function PS_Container(ByVal shp As Object) As String
    Dim p As Object
    On Error Resume Next
    Set p = shp.Parent
    Do While TypeName(p) = "Shape"
        Set p = p.Parent
    Loop
    If TypeName(p) = "Slide" Then PS_Container = "s:" & p.SlideID
End Function

Private Sub ProcessShapes(ByVal shps As Object, ByVal cont As String, ByVal where As String)
    Dim shp As Object
    For Each shp In shps
        ProcessShape shp, cont, where & " / " & shp.Name
    Next shp
End Sub

Private Sub ProcessShape(ByVal shp As Object, ByVal cont As String, ByVal where As String)
    Dim t As Long, pt As Long, i As Long, r As Long, c As Long, tb As Object, loc As String
    Dim hasTb As Boolean, hasSa As Boolean, hasCh As Boolean, hasTf As Boolean, cnt As Long
    On Error Resume Next
    t = -1
    t = shp.Type
    If t = -1 Then Exit Sub
    loc = cont & "|" & shp.Id
    If t = 6 Then                                   ' msoGroup
        cnt = shp.GroupItems.Count
        For i = 1 To cnt
            ProcessShape shp.GroupItems(i), cont, where
        Next i
        Exit Sub
    End If
    If t = 14 Then                                  ' msoPlaceholder: date / slide number are fields
        pt = -1
        pt = shp.PlaceholderFormat.Type
        If pt = 13 Or pt = 16 Then Exit Sub         ' ppPlaceholderSlideNumber, ppPlaceholderDate
    End If
    hasTb = False: hasSa = False: hasCh = False: hasTf = False
    hasTb = shp.HasTable
    hasSa = shp.HasSmartArt
    hasCh = shp.HasChart
    hasTf = shp.HasTextFrame
    If hasTb Then
        Set tb = shp.Table
        For r = 1 To tb.Rows.Count
            For c = 1 To tb.Columns.Count
                ProcessFrame tb.Cell(r, c).Shape.TextFrame2, loc & "/t" & r & "," & c, where & " [" & r & "," & c & "]"
            Next c
        Next r
    ElseIf hasSa Then
        If CfgBool("PowerPoint", "ConvertSmartArt", True) Then
            ' the diagram's shapes, not AllNodes: node text cannot be edited
            ' in a presentation opened without a window (batch), shape text can
            cnt = shp.GroupItems.Count
            For i = 1 To cnt
                ProcessFrame shp.GroupItems(i).TextFrame2, loc & "/n" & i, where
            Next i
        End If
    ElseIf hasCh Then
        If CfgBool("PowerPoint", "ConvertCharts", True) Then ProcessChart shp.Chart, loc, where
    ElseIf hasTf Then
        ProcessFrame shp.TextFrame2, loc, where
    End If
End Sub

Private Sub ProcessFrame(ByVal tf As Object, ByVal loc As String, ByVal where As String)
    Dim s As String, ch() As YAChange, n As Long, has As Boolean
    On Error Resume Next
    has = False
    has = tf.HasText
    If Not has Then Exit Sub
    s = tf.TextRange.Text
    On Error GoTo 0
    If Len(s) = 0 Then Exit Sub
    n = Engine_GetChanges(s, mMode, mDir, ch)
    If n > 0 And mSelB > 0 Then n = KeepInSelection(ch, n)
    If n = 0 Then Exit Sub
    If mSkipLang Then LangFilter tf, s, ch, n
    HandleText "tf", tf, loc, s, ch, n, where
End Sub

'------------------------------------------------------------------------------
' Language tags (English / Russian ...), as in Word: a tag counts only when it
' is not the presentation's dominant language and its script is the script
' being converted; a paragraph that is clearly Uzbek overrides the tag.
'------------------------------------------------------------------------------
Private Sub LangFilter(ByVal tf As Object, ByRef s As String, ByRef ch() As YAChange, ByVal n As Long)
    Dim i As Long, lid As Long, frameLid As Long, tr As Object, ps As Long, pe As Long, sig As Long
    If mLangSkip Is Nothing Then Exit Sub
    If mLangSkip.Count = 0 Then Exit Sub
    On Error Resume Next
    Set tr = tf.TextRange
    frameLid = 0
    frameLid = tr.LanguageID
    If frameLid > 0 And Not mLangSkip.Exists(frameLid) Then Exit Sub
    If Not mDomDone Then DominantLanguage tf
    For i = 1 To n
        If ch(i).Applied Then
            lid = frameLid
            If lid <= 0 Then
                lid = 0
                lid = tr.Characters(ch(i).Pos, Len(ch(i).OldText)).LanguageID
                If lid <= 0 Then lid = 0: lid = tr.Characters(ch(i).Pos, 1).LanguageID
            End If
            If mLangSkip.Exists(lid) And lid <> mDomLid And ScriptMatches(lid) Then
                ps = InStrRev(s, vbCr, ch(i).Pos) + 1
                pe = InStr(ch(i).Pos, s, vbCr)
                If pe = 0 Then pe = Len(s) + 1
                sig = Engine_UzbekSignal(Mid$(s, ps, pe - ps), mDir)
                If Not (mLangOverride And sig >= 2) Then
                    ch(i).Applied = False
                    ch(i).Reason = "SKIP:LANGTAG"
                End If
            End If
        End If
    Next i
End Sub

' Most used language tag over the slides' text (by characters).
Private Sub DominantLanguage(ByVal tf As Object)
    Dim o As Object, k As Integer, d As Object, sld As Object, shp As Object, lid As Long, ln As Long
    Dim cnt As Long, best As Long, key As Variant
    mDomLid = -1
    On Error Resume Next
    Set o = tf
    For k = 1 To 10
        Set o = o.Parent
        If o Is Nothing Then Exit Sub
        If TypeName(o) = "Presentation" Then Exit For
    Next k
    If TypeName(o) <> "Presentation" Then Exit Sub
    mDomDone = True
    Set d = CreateObject("Scripting.Dictionary")
    For Each sld In o.Slides
        For Each shp In sld.Shapes
            cnt = cnt + 1
            If cnt > 3000 Then Exit For
            If shp.HasTextFrame = -1 Then
                If shp.TextFrame2.HasText = -1 Then
                    lid = 0: ln = 0
                    lid = shp.TextFrame2.TextRange.LanguageID
                    ln = Len(shp.TextFrame2.TextRange.Text)
                    If lid > 0 Then d(lid) = d(lid) + ln
                End If
            End If
        Next shp
        If cnt > 3000 Then Exit For
    Next sld
    For Each key In d.Keys
        If d(key) > best Then best = d(key): mDomLid = key
    Next key
End Sub

' Cyrillic-script tags matter only for Cyrillic -> Latin, Latin-script tags
' only for the Latin directions.
Private Function ScriptMatches(ByVal lid As Long) As Boolean
    Dim cyr As Boolean
    Select Case lid
        Case 1049, 2073, 1058, 1059, 1026, 1087, 1088, 1092, 2115, 1071, 3098, 10266, 1104, 1064, 1133, 1157
            cyr = True
    End Select
    If mDir = YA_DIR_CYR2NEW Then ScriptMatches = cyr Else ScriptMatches = Not cyr
End Function

Private Function KeepInSelection(ByRef ch() As YAChange, ByVal n As Long) As Long
    Dim i As Long, m As Long
    For i = 1 To n
        If ch(i).Pos >= mSelA And ch(i).Pos + Len(ch(i).OldText) <= mSelB Then
            m = m + 1
            If m < i Then ch(m) = ch(i)
        End If
    Next i
    KeepInSelection = m
End Function

'------------------------------------------------------------------------------
' Charts: chart title and axis titles (never linked ones)
'------------------------------------------------------------------------------
Private Sub ProcessChart(ByVal cht As Object, ByVal loc As String, ByVal where As String)
    Dim axType As Long, grp As Long, ax As Object, has As Boolean
    On Error Resume Next
    has = False
    has = cht.HasTitle
    If has Then ProcessTitle cht.ChartTitle, loc & "/ct", where & " " & L("where_charttitle")
    For axType = 1 To 3
        For grp = 1 To 2
            has = False
            has = cht.HasAxis(axType, grp)
            If has Then
                Set ax = Nothing
                Set ax = cht.Axes(axType, grp)
                If Not ax Is Nothing Then
                    has = False
                    has = ax.HasTitle
                    If has Then ProcessTitle ax.AxisTitle, loc & "/ax" & axType & "," & grp, where & " " & L("where_axistitle")
                End If
            End If
        Next grp
    Next axType
End Sub

Private Sub ProcessTitle(ByVal tt As Object, ByVal loc As String, ByVal where As String)
    Dim s As String, f As String, ch() As YAChange, n As Long
    On Error Resume Next
    f = ""
    f = tt.Formula
    If Left$(f, 1) = "=" Then
        If mModify Then Rep_AddSkip "SKIP:LINKED", where
        Exit Sub
    End If
    s = tt.Text
    On Error GoTo 0
    If Len(s) = 0 Then Exit Sub
    n = Engine_GetChanges(s, mMode, mDir, ch)
    If n = 0 Then Exit Sub
    HandleText "title", tt, loc, s, ch, n, where
End Sub

'------------------------------------------------------------------------------
Private Sub HandleText(ByVal kind As String, ByVal obj As Object, ByVal loc As String, ByVal s As String, _
                       ByRef ch() As YAChange, ByVal n As Long, ByVal where As String)
    Dim i As Long, idx As Long
    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), where)
            If idx > 0 Then gPResLoc.Add loc & "|" & ch(i).Pos & "|" & Len(ch(i).OldText)
        Next i
        Exit Sub
    End If
    If mMode = YA_MODE_REVIEWSCAN Then
        CollectReview loc, s, ch, n, where
        Exit Sub
    End If
    Rep_AddChanges ch, n
    If mModify Then ApplyText obj, kind, s, ch, n, where
    If mMode = YA_MODE_CONVERT Then CollectReview loc, s, ch, n, where
End Sub

Private Sub ApplyText(ByVal obj As Object, ByVal kind As String, ByVal s As String, ByRef ch() As YAChange, _
                      ByVal n As Long, ByVal where As String)
    Dim i As Long, newS As String, ops As Collection, delta As Long, cur As Long, cnt As Long
    newS = ApplyChanges(s, ch, n)
    If newS = s Then Exit Sub
    On Error GoTo EH
    For i = n To 1 Step -1                          ' last to first: positions stay valid
        If ch(i).Applied Then
            PS_SetChars obj, kind, ch(i).Pos, Len(ch(i).OldText), ch(i).NewText
            cnt = cnt + 1
        End If
    Next i
    ' reverse operations in "after" coordinates, last change first
    Set ops = New Collection
    For i = 1 To n
        If ch(i).Applied Then
            cur = ch(i).Pos + delta
            If ops.Count = 0 Then ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText) Else ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText), , 1
            delta = delta + Len(ch(i).NewText) - Len(ch(i).OldText)
        End If
    Next i
    If PS_TextOf(obj, kind) <> newS Then
        PS_UndoOps obj, kind, ops
        FailAll ch, n, "SKIP:MISMATCH", where
        Exit Sub
    End If
    gPUndo.Add Array(kind, obj, ops)
    gPApplied = gPApplied + cnt
    Exit Sub
EH:
    FailAll ch, n, "SKIP:LOCKED", where & " " & Err.Description
End Sub

Private Sub FailAll(ByRef ch() As YAChange, ByVal n As Long, ByVal reason As String, ByVal where As String)
    Dim i As Long
    For i = 1 To n
        If ch(i).Applied Then
            Rep_Unapply ch(i).RuleId, reason, where & ": " & ch(i).WordText
            ch(i).Applied = False
        End If
    Next i
End Sub

'------------------------------------------------------------------------------
' Text access: kind "tf" = TextFrame2, kind "title" = chart / axis title
'------------------------------------------------------------------------------
Public Function PS_TextOf(ByVal obj As Object, ByVal kind As String) As String
    On Error Resume Next
    If kind = "tf" Then PS_TextOf = obj.TextRange.Text Else PS_TextOf = obj.Text
End Function

Public Sub PS_SetChars(ByVal obj As Object, ByVal kind As String, ByVal p As Long, ByVal ln As Long, ByVal t As String)
    Dim r As Object
    If kind = "tf" Then Set r = obj.TextRange.Characters(p, ln) Else Set r = obj.Characters(p, ln)
    If Len(t) = 0 Then
        r.Delete
    Else
        r.Text = t
    End If
End Sub

' ops: Array(pos, len, text) in "after" coordinates, highest position first
Public Sub PS_UndoOps(ByVal obj As Object, ByVal kind As String, ByVal ops As Collection)
    Dim a As Variant
    On Error Resume Next
    For Each a In ops
        PS_SetChars obj, kind, a(0), a(1), a(2)
    Next a
End Sub

' Builds the reverse operations of edits given as Array(pos, old, new) in
' ORIGINAL coordinates, ascending: result in "after" coordinates, highest first.
Public Function PS_ReverseOps(ByVal edits As Collection) As Collection
    Dim e As Variant, delta As Long, r As Collection
    Set r = New Collection
    For Each e In edits
        If r.Count = 0 Then r.Add Array(e(0) + delta, Len(e(2)), e(1)) Else r.Add Array(e(0) + delta, Len(e(2)), e(1)), , 1
        delta = delta + Len(e(2)) - Len(e(1))
    Next e
    Set PS_ReverseOps = r
End Function

'------------------------------------------------------------------------------
' Review items: one per ambiguous word of a text frame (positions in "after" text)
'------------------------------------------------------------------------------
Private Sub CollectReview(ByVal loc As String, ByVal s As String, ByRef ch() As YAChange, ByVal n As Long, ByVal where As String)
    Dim i As Long, lastW As Long, idx As Long, ops As Collection, wsAfter As Long, w As String
    lastW = -1
    For i = 1 To n
        If Not ch(i).Applied And ch(i).Confidence = YA_AMBIGUOUS Then
            If ch(i).WordStart <> lastW Then
                If ch(i).Reason = "SKIP:RUSSIAN" Then w = Left$(s, 80) Else w = ch(i).WordText
                idx = Rev_Add(w, ch(i).WordNew, ch(i).Reason, where)
                If idx = 0 Then Exit Sub
                If ch(i).Reason = "SKIP:RUSSIAN" Then gRevKey(idx) = "RUS:" & idx
                Set ops = New Collection
                wsAfter = ch(i).WordStart + DeltaBefore(ch, n, ch(i).WordStart)
                gPRevItems.Add Array(loc, wsAfter, ch(i).WordText, ops)
                lastW = ch(i).WordStart
            End If
            ops.Add Array(ch(i).Pos - ch(i).WordStart, ch(i).OldText, ch(i).NewText)
            gRevChanges(gRevN) = gRevChanges(gRevN) + 1
        End If
    Next i
End Sub

Private Function DeltaBefore(ByRef ch() As YAChange, ByVal n As Long, ByVal p As Long) As Long
    Dim i As Long
    For i = 1 To n
        If ch(i).Pos >= p Then Exit For
        If ch(i).Applied And mModify Then DeltaBefore = DeltaBefore + Len(ch(i).NewText) - Len(ch(i).OldText)
    Next i
End Function

'------------------------------------------------------------------------------
' Locator -> text object. sld = the slide (containers s:/n:) or Nothing.
'------------------------------------------------------------------------------
Public Function PS_Resolve(ByVal pres As Object, ByVal loc As String, ByRef kind As String, ByRef obj As Object, _
                           ByRef sld As Object) As Boolean
    Dim p() As String, c() As String, shps As Object, segs() As String, shp As Object, rc() As String
    On Error GoTo EH
    Set obj = Nothing: Set sld = Nothing
    p = Split(loc, "|")
    If UBound(p) < 1 Then Exit Function
    c = Split(p(0), ":")
    Select Case c(0)
        Case "s"
            Set sld = pres.Slides.FindBySlideID(CLng(c(1)))
            Set shps = sld.Shapes
        Case "n"
            Set sld = pres.Slides.FindBySlideID(CLng(c(1)))
            Set shps = sld.NotesPage.Shapes
        Case "m"
            Set shps = pres.Designs(CLng(c(1))).SlideMaster.Shapes
        Case "l"
            Set shps = pres.Designs(CLng(c(1))).SlideMaster.CustomLayouts(CLng(c(2))).Shapes
        Case Else
            Exit Function
    End Select
    segs = Split(p(1), "/")
    Set shp = FindShapeById(shps, CLng(segs(0)))
    If shp Is Nothing Then Exit Function
    kind = "tf"
    If UBound(segs) = 0 Then
        Set obj = shp.TextFrame2
    Else
        Select Case Left$(segs(1), 1)
            Case "t"
                rc = Split(Mid$(segs(1), 2), ",")
                Set obj = shp.Table.Cell(CLng(rc(0)), CLng(rc(1))).Shape.TextFrame2
            Case "n"
                Set obj = shp.GroupItems(CLng(Mid$(segs(1), 2))).TextFrame2
            Case "c"
                Set obj = shp.Chart.ChartTitle
                kind = "title"
            Case "a"
                rc = Split(Mid$(segs(1), 3), ",")
                Set obj = shp.Chart.Axes(CLng(rc(0)), CLng(rc(1))).AxisTitle
                kind = "title"
        End Select
    End If
    PS_Resolve = Not obj Is Nothing
    Exit Function
EH:
    PS_Resolve = False
End Function

Private Function FindShapeById(ByVal shps As Object, ByVal id As Long) As Object
    Dim shp As Object, gi As Object
    For Each shp In shps
        If shp.Id = id Then Set FindShapeById = shp: Exit Function
        If shp.Type = 6 Then
            For Each gi In shp.GroupItems
                If gi.Id = id Then Set FindShapeById = gi: Exit Function
            Next gi
        End If
    Next shp
End Function
