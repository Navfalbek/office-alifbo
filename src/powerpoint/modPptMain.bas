Attribute VB_Name = "modPptMain"
'==============================================================================
' modPptMain - PowerPoint host: ribbon actions (Host_* procedures, same names
' in the Word and Excel add-ins), mandatory backup, own undo log (PowerPoint
' cannot undo macro edits reliably), verification, review, HTML report,
' batch API.
'==============================================================================
Option Explicit

Public gPNoPrompts As Boolean        ' batch / automation: never show dialogs

Private mResForm As Object
Private mResPres As String           ' presentation of the last Check / Review

Public Function Host_Name() As String
    Host_Name = "PowerPoint"
End Function

Public Sub Host_Init()
    Chars_Init
End Sub

Private Function ActivePres() As Object
    On Error Resume Next
    If Presentations.Count > 0 Then Set ActivePres = ActivePresentation
    On Error GoTo 0
    If ActivePres Is Nothing Then MsgBox L("msg_no_document"), vbInformation, YA_PRODUCT
End Function

Private Function FindPres(ByVal fullName As String) As Object
    Dim p As Object
    For Each p In Presentations
        If p.FullName = fullName Then Set FindPres = p: Exit Function
    Next p
End Function

' PpSaveAsFileType for an extension
Private Function PptFormat(ByVal ext As String) As Long
    Select Case LCase$(ext)
        Case "pptx": PptFormat = 24              ' ppSaveAsOpenXMLPresentation
        Case "pptm": PptFormat = 25              ' ppSaveAsOpenXMLPresentationMacroEnabled
        Case "ppt": PptFormat = 1                ' ppSaveAsPresentation
        Case "ppsx": PptFormat = 28              ' ppSaveAsOpenXMLShow
        Case "potx": PptFormat = 26              ' ppSaveAsOpenXMLTemplate
        Case Else: PptFormat = 11                ' ppSaveAsDefault
    End Select
End Function

'------------------------------------------------------------------------------
' Backup (always before an interactive change)
'------------------------------------------------------------------------------
Private Function BackupPres(ByVal pres As Object, ByRef msg As String) As Boolean
    Dim p As String, ext As String, src As String
    On Error GoTo EH
    ext = Fso().GetExtensionName(pres.Name)
    If Len(ext) = 0 Then ext = "pptx"
    If Len(pres.Path) > 0 Then
        src = pres.FullName
    Else
        src = MyDocumentsDir() & "\" & pres.Name & "." & ext
    End If
    p = BackupPathFor(src, ext)
    pres.SaveCopyAs p, PptFormat(ext)
    Rep_AddNote L("msg_backup_created") & " " & p
    BackupPres = True
    Exit Function
EH:
    msg = L("msg_backup_failed") & " " & Err.Description
    BackupPres = False
End Function

'==============================================================================
' Conversion core. scope: Nothing = whole presentation, a SlideRange or a
' ShapeRange (selA/selB = selected characters of a single shape, 0 = all).
' Returns applied changes or -1 (failed and rolled back).
'==============================================================================
Private Function ConvertCore(ByVal pres As Object, ByVal scope As Object, ByVal selA As Long, ByVal selB As Long, _
                             ByVal dirn As Long, ByVal makeBackup As Boolean, ByRef msg As String) As Long
    Dim before As String, after As String, verify As Boolean, t0 As Single
    On Error GoTo EH
    t0 = Timer
    If makeBackup Then
        If Not BackupPres(pres, msg) Then
            Rep_SetVerify msg
            ConvertCore = -1
            Exit Function
        End If
    End If
    verify = CfgBool("PowerPoint", "VerifyAfterConvert", True)
    If verify Then before = PV_Snapshot(pres)
    PS_Begin YA_MODE_CONVERT, dirn
    PS_StartUndo pres
    mResPres = pres.FullName
    ProcessScope pres, scope, selA, selB
    Dbg "ppt convert: " & gPApplied & " changes in " & Format$(Timer - t0, "0.0") & " s"
    If verify Then
        after = PV_Snapshot(pres)
        msg = PV_Compare(before, after)
        If Len(msg) > 0 Then
            UndoLog
            Rep_SetVerify msg
            ConvertCore = -1
            Exit Function
        End If
        Rep_SetVerify "OK"
    End If
    Dbg "ppt convert+verify: " & Format$(Timer - t0, "0.0") & " s"
    ConvertCore = gPApplied
    Exit Function
EH:
    msg = L("msg_error") & " " & Err.Description
    On Error Resume Next
    UndoLog
    Rep_SetVerify msg
    ConvertCore = -1
End Function

Private Sub ProcessScope(ByVal pres As Object, ByVal scope As Object, ByVal selA As Long, ByVal selB As Long)
    Dim o As Object
    If scope Is Nothing Then
        PS_ProcessPresentation pres
    ElseIf TypeName(scope) = "SlideRange" Then
        For Each o In scope
            PS_ProcessSlide o
        Next o
    Else
        For Each o In scope
            PS_ProcessShape o, L("where_selection"), selA, selB
        Next o
    End If
End Sub

' Reverts the undo log (newest first). Returns the number of reverted entries.
Private Function UndoLog() As Long
    Dim i As Long, a As Variant, n As Long
    If gPUndo Is Nothing Then Exit Function
    On Error Resume Next
    For i = gPUndo.Count To 1 Step -1
        a = gPUndo(i)
        PS_UndoOps a(1), a(0), a(2)
        n = n + 1
    Next i
    Set gPUndo = New Collection
    UndoLog = n
End Function

Public Sub YA_UndoLast()
    MsgBox LF("msg_undo_done", UndoLog()), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_UndoLast()
    Dim cnt As Long
    If Not gPUndo Is Nothing Then cnt = gPUndo.Count
    If cnt = 0 Or FindPres(gPUndoPres) Is Nothing Then
        MsgBox L("msg_nothing_undo"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If MsgBox(LF("msg_undo_confirm", cnt, gPUndoPres), vbQuestion + vbYesNo, YA_PRODUCT) <> vbYes Then Exit Sub
    YA_UndoLast
End Sub

Private Sub AfterConvert(ByVal n As Long, ByVal msg As String)
    Dim t As String
    If n < 0 Then
        MsgBox L("msg_verify_failed") & vbCrLf & vbCrLf & msg, vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    t = Rep_Summary()
    If n > 0 Then t = t & vbCrLf & L("msg_ppt_undo_hint")
    If gRevN > 0 And CfgBool("Convert", "OfferReview", True) Then
        If MsgBox(t & vbCrLf & vbCrLf & L("msg_review_now"), vbQuestion + vbYesNo, YA_PRODUCT) = vbYes Then
            ShowReviewForm True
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
    Dim pres As Object, n As Long, msg As String, sel As Object, scope As Object, tr As Object
    Dim selType As Long, a As Long, b As Long, hasTb As Boolean
    Set pres = ActivePres(): If pres Is Nothing Then Exit Sub
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    selType = sel.Type
    Select Case selType
        Case 3                                      ' ppSelectionText
            If sel.HasChildShapeRange Then Set scope = sel.ChildShapeRange Else Set scope = sel.ShapeRange
            Set tr = sel.TextRange2
            hasTb = scope(1).HasTable
            If scope.Count = 1 And Not hasTb And Not tr Is Nothing Then
                If tr.Length > 0 Then a = tr.Start: b = tr.Start + tr.Length
            End If
        Case 2                                      ' ppSelectionShapes
            If sel.HasChildShapeRange Then Set scope = sel.ChildShapeRange Else Set scope = sel.ShapeRange
        Case 1                                      ' ppSelectionSlides
            Set scope = sel.SlideRange
    End Select
    On Error GoTo 0
    If scope Is Nothing Then
        MsgBox L("msg_no_selection"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    Rep_Begin L("rep_title_convert"), pres.Name & " / " & L("where_selection"), CurrentDirection()
    n = ConvertCore(pres, scope, a, b, CurrentDirection(), True, msg)
    AfterConvert n, msg
End Sub

Public Sub Host_ConvertAll()
    Dim pres As Object, n As Long, msg As String
    Set pres = ActivePres(): If pres Is Nothing Then Exit Sub
    Rep_Begin L("rep_title_convert"), pres.FullName, CurrentDirection()
    n = ConvertCore(pres, Nothing, 0, 0, CurrentDirection(), True, msg)
    AfterConvert n, msg
End Sub

Public Sub Host_Preview()
    Dim pres As Object
    Set pres = ActivePres(): If pres Is Nothing Then Exit Sub
    Rep_Begin L("rep_title_preview"), pres.FullName, CurrentDirection()
    PS_Begin YA_MODE_PREVIEW, CurrentDirection()
    PS_ProcessPresentation pres
    If MsgBox(L("msg_preview_head") & vbCrLf & vbCrLf & Rep_Summary() & vbCrLf & vbCrLf & L("msg_open_report"), _
              vbInformation + vbYesNo, YA_PRODUCT) = vbYes Then Host_ShowReport
End Sub

Private Function SimpleModify(ByVal mode As Long, ByVal title As String) As Long
    Dim pres As Object, msg As String
    Set pres = ActivePres(): If pres Is Nothing Then SimpleModify = -1: Exit Function
    Rep_Begin title, pres.FullName, CurrentDirection()
    If Not BackupPres(pres, msg) Then
        MsgBox msg, vbExclamation, YA_PRODUCT
        SimpleModify = -1
        Exit Function
    End If
    PS_Begin mode, CurrentDirection()
    PS_StartUndo pres
    PS_ProcessPresentation pres
    SimpleModify = gPApplied
End Function

Public Sub Host_NormalizeApostrophes()
    Dim n As Long
    n = SimpleModify(YA_MODE_NORMALIZE, L("rb_btnNormalize"))
    If n >= 0 Then MsgBox LF("msg_normalized", n), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_FixLookalikes()
    Dim n As Long
    n = SimpleModify(YA_MODE_FIXLOOK, L("rb_btnFixLook"))
    If n >= 0 Then MsgBox LF("msg_fixed", n), vbInformation, YA_PRODUCT
End Sub

'------------------------------------------------------------------------------
' Check
'------------------------------------------------------------------------------
Private Function RunCheck(ByVal pres As Object) As Long
    Dim keep As Variant, c1 As Collection, i As Long
    PS_Begin YA_MODE_CHECK, CurrentDirection()
    mResPres = pres.FullName
    PS_ProcessPresentation pres
    keep = Res_CompactApos()
    If Not IsEmpty(keep) Then
        Set c1 = New Collection
        For i = 1 To gResN
            c1.Add gPResLoc(keep(i))
        Next i
        Set gPResLoc = c1
    End If
    RunCheck = gResTotal
End Function

Public Sub Host_Check()
    Dim pres As Object
    Set pres = ActivePres(): If pres Is Nothing Then Exit Sub
    If RunCheck(pres) = 0 Then
        MsgBox L("msg_check_clean"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If mResForm Is Nothing Then Set mResForm = New frmResults
    mResForm.RefreshList
    mResForm.Show vbModeless
End Sub

Public Sub Host_RefreshCheck()
    Dim pres As Object
    Set pres = FindPres(mResPres)
    If pres Is Nothing Then Set pres = ActivePres()
    If pres Is Nothing Then Exit Sub
    RunCheck pres
End Sub

Public Sub Host_JumpTo(ByVal i As Long)
    Dim p() As String
    On Error Resume Next
    If gPResLoc Is Nothing Then Exit Sub
    If i < 1 Or i > gPResLoc.Count Then Exit Sub
    p = Split(gPResLoc(i), "|")
    GoToText p(0) & "|" & p(1), CLng(p(2)), CLng(p(3))
End Sub

' Shows the slide of a locator and selects the characters [pos, pos + ln).
Private Sub GoToText(ByVal loc As String, ByVal pos As Long, ByVal ln As Long)
    Dim pres As Object, kind As String, obj As Object, sld As Object, c As String
    On Error Resume Next
    Set pres = FindPres(mResPres)
    If pres Is Nothing Then Exit Sub
    If Not PS_Resolve(pres, loc, kind, obj, sld) Then Exit Sub
    c = Left$(loc, 1)
    If pres.Windows.Count > 0 Then pres.Windows(1).Activate
    If c = "s" Or c = "n" Then
        If ActiveWindow.ViewType <> 9 Then ActiveWindow.ViewType = 9        ' ppViewNormal
        ActiveWindow.View.GotoSlide sld.SlideIndex
        If c = "s" And kind = "tf" Then
            obj.TextRange.Characters(pos, ln).Select
        ElseIf c = "n" Then
            MsgBox L("msg_in_notes"), vbInformation, YA_PRODUCT
        End If
    Else
        MsgBox L("msg_in_master") & " " & loc, vbInformation, YA_PRODUCT
    End If
End Sub

' PowerPoint: no colour marks (the list jumps to every finding)
Public Sub Host_HighlightFindings()
    MsgBox L("msg_ppt_no_highlight"), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_RemoveHighlights()
End Sub

'------------------------------------------------------------------------------
' Review ambiguous words
'------------------------------------------------------------------------------
Public Sub Host_Review()
    Dim pres As Object
    Set pres = ActivePres(): If pres Is Nothing Then Exit Sub
    PS_Begin YA_MODE_REVIEWSCAN, CurrentDirection()
    mResPres = pres.FullName
    PS_ProcessPresentation pres
    If gRevN = 0 Then
        MsgBox L("msg_no_ambiguous"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    ShowReviewForm False
End Sub

Private Sub ShowReviewForm(ByVal afterConvert As Boolean)
    Dim f As frmReview, n As Long, pres As Object, msg As String
    Set pres = FindPres(mResPres)
    If pres Is Nothing Then Exit Sub
    If Not afterConvert Then
        If Not Rep_Active() Then Rep_Begin L("rb_btnReview"), pres.FullName, CurrentDirection()
        If Not BackupPres(pres, msg) Then
            MsgBox msg, vbExclamation, YA_PRODUCT
            Exit Sub
        End If
        PS_StartUndo pres
    End If
    Set f = New frmReview
    f.Show
    n = f.ConvertedCount
    Unload f
    MsgBox LF("rev_done", n), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_RevJump(ByVal i As Long)
    Dim a As Variant
    On Error Resume Next
    a = gPRevItems(i)
    GoToText a(0), a(1), Len(a(2))
End Sub

Public Function Host_RevApply(ByVal i As Long) As Boolean
    Dim a As Variant, pres As Object, kind As String, obj As Object, sld As Object, cur As String
    Dim p As Long, ops As Collection, k As Long, o As Variant, edits As Collection, rev As Collection, expect As String
    On Error GoTo EH
    a = gPRevItems(i)
    Set pres = FindPres(mResPres)
    If pres Is Nothing Then Exit Function
    If Not PS_Resolve(pres, a(0), kind, obj, sld) Then Exit Function
    cur = PS_TextOf(obj, kind)
    p = a(1)
    If Mid$(cur, p, Len(a(2))) <> a(2) Then p = InStr(1, cur, a(2), vbBinaryCompare)
    If p = 0 Then Exit Function
    Set ops = a(3)
    Set edits = New Collection
    For k = 1 To ops.Count                          ' all letters must still be there
        o = ops(k)
        If Mid$(cur, p + o(0), Len(o(1))) <> o(1) Then Exit Function
        edits.Add Array(p + o(0), o(1), o(2))
    Next k
    expect = cur
    For k = ops.Count To 1 Step -1                  ' last to first
        o = ops(k)
        PS_SetChars obj, kind, p + o(0), Len(o(1)), o(2)
        expect = Left$(expect, p + o(0) - 1) & o(2) & Mid$(expect, p + o(0) + Len(o(1)))
    Next k
    Set rev = PS_ReverseOps(edits)
    If PS_TextOf(obj, kind) <> expect Then
        PS_UndoOps obj, kind, rev
        Exit Function
    End If
    If gPUndo Is Nothing Then Set gPUndo = New Collection
    gPUndo.Add Array(kind, obj, rev)
    Host_RevApply = True
    Exit Function
EH:
    Host_RevApply = False
End Function

'------------------------------------------------------------------------------
' Report: an HTML file in %TEMP%, opened in the browser (never the user's file)
'------------------------------------------------------------------------------
Public Sub Host_ShowReport()
    Dim i As Long, r As Long, c As Long, data As Variant, h As String, p As String, parts() As String, m As Long, tg As String
    If Not Rep_Active() Then
        MsgBox L("msg_no_report"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    On Error GoTo EH
    ReDim parts(0 To 1023)
    AddPart parts, m, "<!DOCTYPE html><html><head><meta charset=""utf-8""><title>" & HtmlEsc(L("rep_title")) & "</title>" & _
        "<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}" & _
        "table{border-collapse:collapse;margin:8px 0 24px}td,th{border:1px solid #ccc;padding:4px 8px;text-align:left;vertical-align:top}" & _
        "th{background:#f0f0f0}h1{font-size:20px}h2{font-size:16px;margin-top:20px}</style></head><body>" & _
        "<h1>" & HtmlEsc(YA_PRODUCT & " - " & L("rep_title")) & "</h1>"
    For i = 1 To Rep_SectionCount()
        data = Rep_SectionData(i)
        AddPart parts, m, "<h2>" & HtmlEsc(Rep_SectionTitle(i)) & "</h2><table>"
        For r = 1 To UBound(data, 1)
            h = "<tr>"
            If r = 1 Then tg = "th" Else tg = "td"
            For c = 1 To UBound(data, 2)
                h = h & "<" & tg & ">" & HtmlEsc(CStr(data(r, c))) & "</" & tg & ">"
            Next c
            AddPart parts, m, h & "</tr>"
        Next r
        AddPart parts, m, "</table>"
    Next i
    AddPart parts, m, "</body></html>"
    ReDim Preserve parts(0 To m - 1)
    p = ExpandEnv("%TEMP%") & "\YangiAlifbo_report_" & TimeStamp() & ".html"
    WriteUtf8 p, Join(parts, vbCrLf)
    CreateObject("Shell.Application").ShellExecute p
    Exit Sub
EH:
    MsgBox L("msg_error") & " " & Err.Description, vbExclamation, YA_PRODUCT
End Sub

Private Sub AddPart(ByRef parts() As String, ByRef m As Long, ByVal s As String)
    If m > UBound(parts) Then ReDim Preserve parts(0 To m * 2)
    parts(m) = s
    m = m + 1
End Sub

Private Function HtmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    HtmlEsc = Replace(s, vbCrLf, "<br>")
End Function

'==============================================================================
' Batch / automation API
' Returns "OK|<changes>|<ambiguous>|<message>" or "ERR|0|0|<message>"
'==============================================================================
Public Function Host_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim pres As Object, oldSec As Long, n As Long, msg As String
    On Error GoTo EH
    oldSec = Application.AutomationSecurity
    Application.AutomationSecurity = 3              ' msoAutomationSecurityForceDisable
    gPNoPrompts = True
    Set pres = Presentations.Open(FileName:=inPath, ReadOnly:=-1, Untitled:=0, WithWindow:=0)
    n = ConvertCore(pres, Nothing, 0, 0, dirn, False, msg)
    If n < 0 Then
        pres.Close
        Host_BatchConvertFile = "ERR|0|0|" & L("msg_verify_failed") & " " & Replace(msg, vbCrLf, "; ")
        GoTo Done
    End If
    pres.SaveAs outPath, PptFormat(Fso().GetExtensionName(outPath))
    pres.Close
    Host_BatchConvertFile = "OK|" & n & "|" & gRevN & "|"
Done:
    gPNoPrompts = False
    Set gPUndo = New Collection
    Application.AutomationSecurity = oldSec
    Exit Function
EH:
    Host_BatchConvertFile = "ERR|0|0|" & Err.Description
    On Error Resume Next
    If Not pres Is Nothing Then pres.Close
    Resume Done
End Function

' Called by the Word / Excel add-ins (mixed batch) and by tests\run-integration.ps1
Public Function YA_API_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    If Not Rep_Active() Then Rep_Begin L("rep_batch_title"), inPath, dirn
    YA_API_BatchConvertFile = Host_BatchConvertFile(inPath, outPath, dirn)
End Function

' Test entry: convert a file, then accept EVERY Review item, save.
' Returns "OK|<changes>|<review items applied>|"
Public Function YA_API_ConvertAndReviewAll(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim pres As Object, n As Long, msg As String, i As Long, ok As Long
    On Error GoTo EH
    If Not Rep_Active() Then Rep_Begin L("rep_batch_title"), inPath, dirn
    gPNoPrompts = True
    Set pres = Presentations.Open(FileName:=inPath, ReadOnly:=-1, Untitled:=0, WithWindow:=0)
    n = ConvertCore(pres, Nothing, 0, 0, dirn, False, msg)
    If n < 0 Then pres.Close: YA_API_ConvertAndReviewAll = "ERR|0|0|" & msg: GoTo Done
    For i = 1 To gRevN
        If Host_RevApply(i) Then ok = ok + 1
    Next i
    pres.SaveAs outPath, PptFormat(Fso().GetExtensionName(outPath))
    pres.Close
    YA_API_ConvertAndReviewAll = "OK|" & n & "|" & ok & "|"
Done:
    gPNoPrompts = False
    Set gPUndo = New Collection
    Exit Function
EH:
    YA_API_ConvertAndReviewAll = "ERR|0|0|" & Err.Description
    On Error Resume Next
    If Not pres Is Nothing Then pres.Close
    Resume Done
End Function

' Check a file without changing it; returns "OK|<findings>|<kind=count;...>"
Public Function YA_API_CheckFile(ByVal inPath As String) As String
    Dim pres As Object, i As Long, k As Object, key As Variant, s As String
    On Error GoTo EH
    Set pres = Presentations.Open(FileName:=inPath, ReadOnly:=-1, Untitled:=0, WithWindow:=0)
    RunCheck pres
    Set k = CreateObject("Scripting.Dictionary")
    For i = 1 To gResN
        k(gResRule(i)) = k(gResRule(i)) + 1
    Next i
    For Each key In k.Keys
        s = s & key & "=" & k(key) & ";"
    Next key
    pres.Close
    YA_API_CheckFile = "OK|" & gResTotal & "|" & s
    Exit Function
EH:
    YA_API_CheckFile = "ERR|0|" & Err.Description
    On Error Resume Next
    If Not pres Is Nothing Then pres.Close
End Function
