Attribute VB_Name = "modExcelMain"
'==============================================================================
' modExcelMain - Excel host: ribbon actions (Host_* procedures, same names in
' the Word add-in), mandatory backup, own undo log (Excel cannot undo
' macros), verification, highlights, review, report, batch API.
'==============================================================================
Option Explicit

Private Type TAppState
    su As Boolean
    ev As Boolean
    calc As Long
    alerts As Boolean
    saved As Boolean
End Type

Public gXNoPrompts As Boolean        ' batch / automation: never show dialogs

Private mHl As Collection            ' Array(cell, colorIndex, pattern, color, tint, patternColor)
Private mResForm As Object
Private mResWb As String             ' workbook of the last Check / Review
Private mReviewAfterConvert As Boolean

Public Function Host_Name() As String
    Host_Name = "Excel"
End Function

Public Sub Host_Init()
    Chars_Init
End Sub

Private Sub AppFreeze(ByRef st As TAppState)
    On Error Resume Next
    st.su = Application.ScreenUpdating
    st.ev = Application.EnableEvents
    st.alerts = Application.DisplayAlerts
    st.calc = Application.Calculation
    st.saved = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = -4135             ' xlCalculationManual
End Sub

Private Sub AppRestore(ByRef st As TAppState)
    On Error Resume Next
    If st.saved Then
        Application.Calculation = st.calc
        Application.EnableEvents = st.ev
        Application.ScreenUpdating = st.su
        Application.DisplayAlerts = st.alerts
        st.saved = False
    End If
End Sub

Private Function ActiveWb() As Workbook
    On Error Resume Next
    Set ActiveWb = ActiveWorkbook
    On Error GoTo 0
    If ActiveWb Is Nothing Then
        MsgBox L("msg_no_document"), vbInformation, YA_PRODUCT
    ElseIf ActiveWb Is ThisWorkbook Then
        Set ActiveWb = Nothing
        MsgBox L("msg_no_document"), vbInformation, YA_PRODUCT
    End If
End Function

Private Function FindWb(ByVal fullName As String) As Workbook
    Dim wb As Workbook
    For Each wb In Workbooks
        If wb.FullName = fullName Then Set FindWb = wb: Exit Function
    Next wb
End Function

'------------------------------------------------------------------------------
' Backup (always before an interactive change: Excel cannot undo macros)
'------------------------------------------------------------------------------
Private Function BackupWb(ByVal wb As Workbook, ByRef msg As String) As Boolean
    Dim p As String, ext As String, src As String
    On Error GoTo EH
    ext = Fso().GetExtensionName(wb.Name)
    If Len(ext) = 0 Then ext = "xlsx"
    If Len(wb.Path) > 0 Then src = wb.FullName Else src = MyDocumentsDir() & "\" & wb.Name
    p = BackupPathFor(src, ext)
    wb.SaveCopyAs p
    Rep_AddNote L("msg_backup_created") & " " & p
    BackupWb = True
    Exit Function
EH:
    msg = L("msg_backup_failed") & " " & Err.Description
    BackupWb = False
End Function

'==============================================================================
' Conversion core. Returns applied changes or -1 (failed and rolled back).
'==============================================================================
Private Function ConvertCore(ByVal wb As Workbook, ByVal sel As Range, ByVal dirn As Long, ByVal makeBackup As Boolean, _
                             ByRef msg As String) As Long
    Dim before As String, after As String, verify As Boolean, st As TAppState, t0 As Single
    On Error GoTo EH
    t0 = Timer
    If makeBackup Then
        If Not BackupWb(wb, msg) Then
            Rep_SetVerify msg
            ConvertCore = -1
            Exit Function
        End If
    End If
    verify = CfgBool("Excel", "VerifyAfterConvert", True)
    If verify Then before = XV_Snapshot(wb)
    AppFreeze st
    XS_Begin YA_MODE_CONVERT, dirn
    XS_StartUndo wb
    mResWb = wb.FullName
    If sel Is Nothing Then
        XS_ProcessWorkbook wb
    Else
        XS_ProcessCells sel.Worksheet, sel
    End If
    AppRestore st
    mReviewAfterConvert = True
    Dbg "excel convert: " & gXApplied & " changes in " & Format$(Timer - t0, "0.0") & " s"
    If verify Then
        after = XV_Snapshot(wb)
        msg = XV_Compare(before, after, gXRenames)
        If gXFmtErrors > 0 Then msg = msg & L("verify_numfmt") & " " & gXFmtErrors & vbCrLf
        If Len(msg) > 0 Then
            UndoLog
            Rep_SetVerify msg
            mReviewAfterConvert = False
            ConvertCore = -1
            Exit Function
        End If
        Rep_SetVerify "OK"
    End If
    Dbg "excel convert+verify: " & Format$(Timer - t0, "0.0") & " s"
    If gXApplied > 0 And Not gXNoPrompts Then RegisterOnUndo
    ConvertCore = gXApplied
    Exit Function
EH:
    msg = L("msg_error") & " " & Err.Description
    On Error Resume Next
    AppRestore st
    UndoLog
    Rep_SetVerify msg
    mReviewAfterConvert = False
    ConvertCore = -1
End Function

Private Sub RegisterOnUndo()
    On Error Resume Next
    Application.OnUndo L("undo_name"), "'" & ThisWorkbook.Name & "'!modExcelMain.YA_UndoLast"
End Sub

' Reverts the undo log (newest first). Returns the number of reverted entries.
Private Function UndoLog() As Long
    Dim i As Long, a As Variant, n As Long, st As TAppState
    If gXUndo Is Nothing Then Exit Function
    AppFreeze st
    On Error Resume Next
    For i = gXUndo.Count To 1 Step -1
        a = gXUndo(i)
        Select Case a(0)
            Case "cell": a(1).Value2 = a(2)
            Case "rich": UndoCharOps a(1), a(3)
            Case "obj": ObjUndo a(1), a(2), a(3)
            Case "hf": XS_SetHeader a(1), a(2), a(3)
            Case "dv": XS_SetValidationList a(1), a(3)
            Case "sheet": a(1).Name = a(3)
        End Select
        n = n + 1
    Next i
    AppRestore st
    Set gXUndo = New Collection
    UndoLog = n
End Function

Public Sub YA_UndoLast()
    Dim n As Long
    n = UndoLog()
    MsgBox LF("msg_undo_done", n), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_UndoLast()
    If gXUndo Is Nothing Then
        MsgBox L("msg_nothing_undo"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If gXUndo.Count = 0 Then
        MsgBox L("msg_nothing_undo"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If MsgBox(LF("msg_undo_confirm", gXUndo.Count, gXUndoWb), vbQuestion + vbYesNo, YA_PRODUCT) <> vbYes Then Exit Sub
    YA_UndoLast
End Sub

Private Sub AfterConvert(ByVal n As Long, ByVal msg As String)
    Dim t As String
    If n < 0 Then
        MsgBox L("msg_verify_failed") & vbCrLf & vbCrLf & msg, vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    t = Rep_Summary()
    If n > 0 Then t = t & vbCrLf & L("msg_excel_undo_hint")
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
    Dim wb As Workbook, n As Long, msg As String, sel As Range
    Set wb = ActiveWb(): If wb Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        MsgBox L("msg_no_selection"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    Set sel = Selection
    If sel.Worksheet.ProtectContents Then
        MsgBox L("msg_sheet_protected"), vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    Rep_Begin L("rep_title_convert"), wb.Name & " / " & sel.Worksheet.Name & "!" & sel.Address(False, False), CurrentDirection()
    n = ConvertCore(wb, sel, CurrentDirection(), True, msg)
    AfterConvert n, msg
End Sub

Public Sub Host_ConvertAll()
    Dim wb As Workbook, n As Long, msg As String
    Set wb = ActiveWb(): If wb Is Nothing Then Exit Sub
    Rep_Begin L("rep_title_convert"), wb.FullName, CurrentDirection()
    n = ConvertCore(wb, Nothing, CurrentDirection(), True, msg)
    AfterConvert n, msg
End Sub

Public Sub Host_Preview()
    Dim wb As Workbook, st As TAppState
    Set wb = ActiveWb(): If wb Is Nothing Then Exit Sub
    Rep_Begin L("rep_title_preview"), wb.FullName, CurrentDirection()
    AppFreeze st
    XS_Begin YA_MODE_PREVIEW, CurrentDirection()
    XS_ProcessWorkbook wb
    AppRestore st
    If MsgBox(L("msg_preview_head") & vbCrLf & vbCrLf & Rep_Summary() & vbCrLf & vbCrLf & L("msg_open_report"), _
              vbInformation + vbYesNo, YA_PRODUCT) = vbYes Then Host_ShowReport
End Sub

Private Function SimpleModify(ByVal mode As Long, ByVal title As String) As Long
    Dim wb As Workbook, st As TAppState, msg As String
    Set wb = ActiveWb(): If wb Is Nothing Then SimpleModify = -1: Exit Function
    Rep_Begin title, wb.FullName, CurrentDirection()
    If Not BackupWb(wb, msg) Then
        MsgBox msg, vbExclamation, YA_PRODUCT
        SimpleModify = -1
        Exit Function
    End If
    AppFreeze st
    XS_Begin mode, CurrentDirection()
    XS_StartUndo wb
    If TypeName(Selection) = "Range" And mode = YA_MODE_NORMALIZE And Selection.Count > 1 Then
        XS_ProcessCells Selection.Worksheet, Selection
    Else
        XS_ProcessWorkbook wb
    End If
    AppRestore st
    If gXApplied > 0 Then RegisterOnUndo
    SimpleModify = gXApplied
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
Private Function RunCheck(ByVal wb As Workbook) As Long
    Dim keep As Variant, c1 As Collection, c2 As Collection, i As Long, st As TAppState
    AppFreeze st
    XS_Begin YA_MODE_CHECK, CurrentDirection()
    mResWb = wb.FullName
    XS_ProcessWorkbook wb
    keep = Res_CompactApos()
    If Not IsEmpty(keep) Then
        Set c1 = New Collection: Set c2 = New Collection
        For i = 1 To gResN
            c1.Add gXResLoc(keep(i))
            c2.Add gXResObj(keep(i))
        Next i
        Set gXResLoc = c1: Set gXResObj = c2
    End If
    AppRestore st
    RunCheck = gResTotal
End Function

Public Sub Host_Check()
    Dim wb As Workbook
    Set wb = ActiveWb(): If wb Is Nothing Then Exit Sub
    If RunCheck(wb) = 0 Then
        MsgBox L("msg_check_clean"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    If mResForm Is Nothing Then Set mResForm = New frmResults
    mResForm.RefreshList
    mResForm.Show vbModeless
End Sub

Public Sub Host_RefreshCheck()
    Dim wb As Workbook
    Set wb = FindWb(mResWb)
    If wb Is Nothing Then Set wb = ActiveWb()
    If wb Is Nothing Then Exit Sub
    RunCheck wb
End Sub

Private Function LocCell(ByVal loc As String) As Range
    Dim p() As String, wb As Workbook
    On Error Resume Next
    p = Split(loc, "|")
    Set wb = FindWb(mResWb)
    If wb Is Nothing Then Set wb = ActiveWorkbook
    Set LocCell = wb.Worksheets(p(1)).Range(p(2))
End Function

Public Sub Host_JumpTo(ByVal i As Long)
    Dim p() As String, wb As Workbook, obj As Object
    On Error Resume Next
    If gXResLoc Is Nothing Then Exit Sub
    If i < 1 Or i > gXResLoc.Count Then Exit Sub
    p = Split(gXResLoc(i), "|")
    Set wb = FindWb(mResWb)
    If wb Is Nothing Then Exit Sub
    wb.Activate
    Select Case p(0)
        Case "cell", "comment"
            Application.Goto wb.Worksheets(p(1)).Range(p(2)), False
        Case "shape"
            wb.Worksheets(p(1)).Activate
            Set obj = gXResObj(i)
            obj.Select
        Case "chart", "sheet"
            wb.Sheets(p(1)).Activate
        Case "header"
            wb.Sheets(p(1)).Activate
            MsgBox L("msg_in_header") & " " & p(2), vbInformation, YA_PRODUCT
    End Select
End Sub

'------------------------------------------------------------------------------
' Temporary highlights (cell fill). Original fills are remembered in memory
' and in %APPDATA%\YangiAlifbo\highlights.txt, so they can be removed later.
'------------------------------------------------------------------------------
Private Function HlPath() As String
    HlPath = AppDataDir() & "\highlights.txt"
End Function

Public Sub Host_HighlightFindings()
    Dim i As Long, cell As Range, done As Object, color As Long, ln As String, t As String, p() As String
    If gXResLoc Is Nothing Then Exit Sub
    If mHl Is Nothing Then Set mHl = New Collection
    Set done = CreateObject("Scripting.Dictionary")
    color = CfgLong("Excel", "HighlightColor", 13551615)
    On Error Resume Next
    t = ""
    If FileExists(HlPath()) Then t = ReadUtf8(HlPath())
    For i = 1 To gXResLoc.Count
        p = Split(gXResLoc(i), "|")
        If p(0) = "cell" Or p(0) = "comment" Then
            Set cell = LocCell(gXResLoc(i))
            If Not cell Is Nothing Then
                If Not done.Exists(cell.Worksheet.Name & "!" & cell.Address) Then
                    done(cell.Worksheet.Name & "!" & cell.Address) = True
                    If Not cell.Worksheet.ProtectContents Then
                        With cell.Interior
                            mHl.Add Array(cell, .ColorIndex, .Pattern, .Color, .TintAndShade, .PatternColor)
                            ln = mResWb & vbTab & cell.Worksheet.Name & vbTab & cell.Address & vbTab & .ColorIndex & vbTab & _
                                 .Pattern & vbTab & .Color & vbTab & Str$(.TintAndShade) & vbTab & .PatternColor
                            t = t & ln & vbCrLf
                            .Color = color
                        End With
                    End If
                End If
            End If
        End If
    Next i
    EnsureFolder AppDataDir()
    WriteUtf8 HlPath(), t
End Sub

Private Sub RestoreFill(ByVal cell As Range, ByVal ci As Variant, ByVal pat As Variant, ByVal col As Variant, _
                        ByVal tint As Variant, ByVal pcol As Variant)
    On Error Resume Next
    If CLng(ci) = -4142 Then                    ' xlNone
        cell.Interior.ColorIndex = -4142
    Else
        cell.Interior.Pattern = CLng(pat)
        cell.Interior.Color = CLng(col)
        cell.Interior.TintAndShade = Val(tint)
        cell.Interior.PatternColor = CLng(pcol)
    End If
End Sub

Public Sub Host_RemoveHighlights()
    Dim i As Long, a As Variant, wb As Workbook, t As String, lines() As String, keepT As String, p() As String
    Dim cnt As Long, cell As Range
    On Error Resume Next
    Set wb = ActiveWorkbook
    If Not mHl Is Nothing Then
        For i = mHl.Count To 1 Step -1
            a = mHl(i)
            If a(0).Worksheet.Parent Is wb Then
                RestoreFill a(0), a(1), a(2), a(3), a(4), a(5)
                mHl.Remove i
                cnt = cnt + 1
            End If
        Next i
    End If
    ' remembered in the file (e.g. after the workbook was reopened)
    If FileExists(HlPath()) Then
        t = ReadUtf8(HlPath())
        lines = Split(NormEol(t), vbCrLf)
        For i = 0 To UBound(lines)
            If Len(lines(i)) > 0 Then
                p = Split(lines(i), vbTab)
                If UBound(p) >= 7 And p(0) = wb.FullName Then
                    If cnt = 0 Or mHl Is Nothing Then
                        Set cell = wb.Worksheets(p(1)).Range(p(2))
                        If Not cell Is Nothing Then RestoreFill cell, p(3), p(4), p(5), p(6), p(7)
                    End If
                Else
                    keepT = keepT & lines(i) & vbCrLf
                End If
            End If
        Next i
        WriteUtf8 HlPath(), keepT
    End If
End Sub

' Called by clsAppEvents before a workbook is saved.
Public Sub XH_BeforeSave(ByVal wb As Workbook)
    Dim i As Long, has As Boolean, a As Variant
    On Error Resume Next
    If mHl Is Nothing Then Exit Sub
    For i = 1 To mHl.Count
        a = mHl(i)
        If a(0).Worksheet.Parent Is wb Then has = True: Exit For
    Next i
    If Not has Then Exit Sub
    If MsgBox(L("msg_save_with_hl"), vbQuestion + vbYesNo, YA_PRODUCT) = vbYes Then
        wb.Activate
        Host_RemoveHighlights
    End If
End Sub

'------------------------------------------------------------------------------
' Review ambiguous words (cells)
'------------------------------------------------------------------------------
Public Sub Host_Review()
    Dim wb As Workbook, st As TAppState
    Set wb = ActiveWb(): If wb Is Nothing Then Exit Sub
    AppFreeze st
    XS_Begin YA_MODE_REVIEWSCAN, CurrentDirection()
    mResWb = wb.FullName
    XS_ProcessWorkbook wb
    AppRestore st
    If gRevN = 0 Then
        MsgBox L("msg_no_ambiguous"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    ShowReviewForm False
End Sub

Private Sub ShowReviewForm(ByVal afterConvert As Boolean)
    Dim f As frmReview, n As Long, wb As Workbook, msg As String
    Set wb = FindWb(mResWb)
    If wb Is Nothing Then Exit Sub
    If Not afterConvert Then
        If Not Rep_Active() Then Rep_Begin L("rb_btnReview"), wb.FullName, CurrentDirection()
        If Not BackupWb(wb, msg) Then
            MsgBox msg, vbExclamation, YA_PRODUCT
            Exit Sub
        End If
        XS_StartUndo wb
    End If
    Set f = New frmReview
    f.Show
    n = f.ConvertedCount
    Unload f
    If n > 0 Then RegisterOnUndo
    MsgBox LF("rev_done", n), vbInformation, YA_PRODUCT
End Sub

Public Sub Host_RevJump(ByVal i As Long)
    Dim a As Variant, wb As Workbook
    On Error Resume Next
    a = gXRevItems(i)
    Set wb = FindWb(mResWb)
    wb.Activate
    Application.Goto wb.Worksheets(a(0)).Range(a(1)), False
End Sub

Public Function Host_RevApply(ByVal i As Long) As Boolean
    Dim a As Variant, wb As Workbook, cell As Range, cur As String, p As Long, ops As Collection, k As Long
    Dim o As Variant, pos As Long, rich As Boolean, prefix As String, orig As String, rev As Collection
    On Error GoTo EH
    a = gXRevItems(i)
    Set wb = FindWb(mResWb)
    Set cell = wb.Worksheets(a(0)).Range(a(1))
    If cell.Worksheet.ProtectContents Or cell.HasFormula Then Exit Function
    cur = CStr(cell.Value2)
    orig = cur
    p = a(2)
    If Mid$(cur, p, Len(a(3))) <> a(3) Then p = InStr(1, cur, a(3), vbBinaryCompare)
    If p = 0 Then Exit Function
    Set ops = a(4)
    rich = XS_IsRich(cell)
    prefix = cell.PrefixCharacter
    Set rev = New Collection
    For k = ops.Count To 1 Step -1
        o = ops(k)
        pos = p + o(0)
        If Mid$(cur, pos, Len(o(1))) <> o(1) Then Exit Function
        If rich Then
            cell.Characters(pos, Len(o(1))).Text = o(2)
            rev.Add Array(pos, Len(o(2)), o(1))
        End If
        cur = Left$(cur, pos - 1) & o(2) & Mid$(cur, pos + Len(o(1)))
    Next k
    If rich Then
        If CStr(cell.Value2) <> cur Then UndoCharOps cell, rev: Exit Function
        gXUndo.Add Array("rich", cell, "", rev)
    Else
        cell.Value2 = "'" & cur
        If prefix <> "'" And cell.NumberFormat = "@" Then cell.Value2 = cur
        If CStr(cell.Value2) <> cur Then cell.Value2 = prefix & orig: Exit Function
        gXUndo.Add Array("cell", cell, prefix & orig, Nothing)
    End If
    Host_RevApply = True
    Exit Function
EH:
    Host_RevApply = False
End Function

'------------------------------------------------------------------------------
' Report: a NEW workbook, never the user's file
'------------------------------------------------------------------------------
Public Sub Host_ShowReport()
    Dim nb As Workbook, ws As Worksheet, i As Long, data As Variant, r As Long, c As Long, used As Object, nm As String
    If Not Rep_Active() Then
        MsgBox L("msg_no_report"), vbInformation, YA_PRODUCT
        Exit Sub
    End If
    On Error GoTo EH
    Application.ScreenUpdating = False
    Set nb = Workbooks.Add(-4167)                    ' xlWBATWorksheet
    Set used = CreateObject("Scripting.Dictionary")
    For i = 1 To Rep_SectionCount()
        If i = 1 Then
            Set ws = nb.Worksheets(1)
        Else
            Set ws = nb.Worksheets.Add(After:=nb.Worksheets(nb.Worksheets.Count))
        End If
        nm = SafeSheetName(Rep_SectionTitle(i), i, used)
        ws.Name = nm
        data = Rep_SectionData(i)
        For r = 1 To UBound(data, 1)
            For c = 1 To UBound(data, 2)
                If VarType(data(r, c)) = vbString Then
                    If Len(data(r, c)) > 0 Then
                        If InStr(1, "=+-@", Left$(data(r, c), 1)) > 0 Then data(r, c) = "'" & data(r, c)
                    End If
                End If
            Next c
        Next r
        ws.Range("A1").Resize(UBound(data, 1), UBound(data, 2)).Value = data
        ws.Rows(1).Font.Bold = True
        ws.Columns.AutoFit
        For c = 1 To UBound(data, 2)
            If ws.Columns(c).ColumnWidth > 80 Then ws.Columns(c).ColumnWidth = 80
        Next c
    Next i
    nb.Worksheets(1).Activate
    nb.Saved = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox L("msg_error") & " " & Err.Description, vbExclamation, YA_PRODUCT
End Sub

Private Function SafeSheetName(ByVal s As String, ByVal i As Long, ByVal used As Object) As String
    Dim c As Variant
    For Each c In Array("[", "]", ":", "*", "?", "/", "\", "'")
        s = Replace(s, c, " ")
    Next c
    s = Trim$(Left$(s, 28))
    If Len(s) = 0 Then s = "Sheet"
    If used.Exists(LCase$(s)) Then s = Left$(s, 25) & " " & i
    used(LCase$(s)) = True
    SafeSheetName = s
End Function

'==============================================================================
' Batch / automation API
' Returns "OK|<changes>|<ambiguous>|<message>" or "ERR|0|0|<message>"
'==============================================================================
Public Function Host_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim wb As Workbook, oldSec As Long, n As Long, msg As String, fmt As Long, st As TAppState
    On Error GoTo EH
    oldSec = Application.AutomationSecurity
    Application.AutomationSecurity = 3              ' msoAutomationSecurityForceDisable
    AppFreeze st
    Application.DisplayAlerts = False
    gXNoPrompts = True
    Set wb = Workbooks.Open(Filename:=inPath, UpdateLinks:=0, ReadOnly:=True, Password:="YA#no-password#", _
                            IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
    fmt = wb.FileFormat
    n = ConvertCore(wb, Nothing, dirn, False, msg)
    If n < 0 Then
        wb.Close False
        Host_BatchConvertFile = "ERR|0|0|" & L("msg_verify_failed") & " " & Replace(msg, vbCrLf, "; ")
        GoTo Done
    End If
    wb.CheckCompatibility = False
    wb.SaveAs Filename:=outPath, FileFormat:=fmt, AddToMru:=False
    wb.Close False
    Host_BatchConvertFile = "OK|" & n & "|" & gRevN & "|"
Done:
    gXNoPrompts = False
    Set gXUndo = New Collection
    AppRestore st
    Application.AutomationSecurity = oldSec
    Exit Function
EH:
    Host_BatchConvertFile = "ERR|0|0|" & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Resume Done
End Function

' Called by the Word add-in (mixed batch) and by tests/run-integration.ps1
Public Function YA_API_BatchConvertFile(ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    If Not Rep_Active() Then Rep_Begin L("rep_batch_title"), inPath, dirn
    YA_API_BatchConvertFile = Host_BatchConvertFile(inPath, outPath, dirn)
End Function

' Check a file without changing it; returns "OK|<findings>|<kind=count;...>"
Public Function YA_API_CheckFile(ByVal inPath As String) As String
    Dim wb As Workbook, i As Long, k As Object, key As Variant, s As String
    On Error GoTo EH
    Set wb = Workbooks.Open(Filename:=inPath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    RunCheck wb
    Set k = CreateObject("Scripting.Dictionary")
    For i = 1 To gResN
        k(gResRule(i)) = k(gResRule(i)) + 1
    Next i
    For Each key In k.Keys
        s = s & key & "=" & k(key) & ";"
    Next key
    wb.Close False
    YA_API_CheckFile = "OK|" & gResTotal & "|" & s
    Exit Function
EH:
    YA_API_CheckFile = "ERR|0|" & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
End Function
