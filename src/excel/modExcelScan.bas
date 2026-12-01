Attribute VB_Name = "modExcelScan"
'==============================================================================
' modExcelScan - walks a workbook and converts / checks text.
'
' Safety rules:
'  * Only constant TEXT cells (SpecialCells(xlCellTypeConstants, xlTextValues)).
'    Formulas, numbers, dates, booleans and errors are never touched.
'  * Rich-text cells (mixed formatting inside one cell) are changed with
'    Characters(start, len) only, so per-character formatting is kept.
'  * Plain cells keep their prefix (') and can never turn into numbers,
'    dates or formulas; every write is read back and verified.
'  * Pivot tables, protected sheets and (by default) table headers are skipped.
'  * Every change is written to an undo log (Excel cannot undo macros).
'==============================================================================
Option Explicit

Private mMode As Long
Private mDir As Long
Private mModify As Boolean

Public gXApplied As Long
Public gXFmtErrors As Long
Public gXResLoc As Collection       ' Check: "kind|sheet|locator|pos" (index = gRes index)
Public gXResObj As Collection       ' Check: object (Shape/...) or Nothing, same index
Public gXRevItems As Collection     ' Review: Array(sheet, address, wordStart, wordText, ops Collection)
Public gXUndo As Collection         ' undo log entries (see XS_Undo*)
Public gXUndoWb As String           ' FullName of the workbook the undo log belongs to
Public gXRenames As Object          ' old sheet name -> new sheet name

Private Const XL_CONST As Long = 2          ' xlCellTypeConstants
Private Const XL_TEXT As Long = 2           ' xlTextValues
Private Const XL_FORMULAS As Long = -4123   ' xlCellTypeFormulas
Private Const XL_ALLVALID As Long = -4174   ' xlCellTypeAllValidation

'------------------------------------------------------------------------------
Public Sub XS_Begin(ByVal mode As Long, ByVal dirn As Long)
    mMode = mode: mDir = dirn
    mModify = (mode = YA_MODE_CONVERT Or mode = YA_MODE_NORMALIZE Or mode = YA_MODE_FIXLOOK)
    gXApplied = 0: gXFmtErrors = 0
    Set gXRenames = CreateObject("Scripting.Dictionary")
    If mModify And gXUndo Is Nothing Then Set gXUndo = New Collection
    If mode = YA_MODE_CHECK Then
        Set gXResLoc = New Collection
        Set gXResObj = New Collection
        Res_Clear
        Engine_AposReset
    End If
    If mode = YA_MODE_CONVERT Or mode = YA_MODE_REVIEWSCAN Then
        Set gXRevItems = New Collection
        Rev_Clear
    End If
End Sub

' Starts a fresh undo log for one modifying operation on wb.
Public Sub XS_StartUndo(ByVal wb As Workbook)
    Set gXUndo = New Collection
    gXUndoWb = wb.FullName
End Sub

'------------------------------------------------------------------------------
Public Sub XS_ProcessWorkbook(ByVal wb As Workbook)
    Dim ws As Worksheet, cs As Chart
    For Each ws In wb.Worksheets
        XS_ProcessSheet ws
    Next ws
    If CfgBool("Excel", "ConvertCharts", True) Then
        For Each cs In wb.Charts
            ProcessChart cs, cs.Name, cs.Name
        Next cs
    End If
    If mMode = YA_MODE_CONVERT And CfgBool("Excel", "ConvertSheetNames", False) Then RenameSheets wb
    If mMode = YA_MODE_CHECK Or mMode = YA_MODE_PREVIEW Then CheckSheetNames wb
End Sub

Public Sub XS_ProcessSheet(ByVal ws As Worksheet)
    Dim co As ChartObject, n As Long, pb As Boolean
    If mModify And ws.ProtectContents Then
        Rep_AddSkip "SKIP:PROTECTED", ws.Name
        Exit Sub
    End If
    ' displayed page breaks make Excel re-paginate after every cell write
    On Error Resume Next
    pb = ws.DisplayPageBreaks
    If mModify And pb Then ws.DisplayPageBreaks = False
    On Error GoTo 0
    XS_ProcessCells ws, ws.UsedRange
    If mModify And pb Then
        On Error Resume Next
        ws.DisplayPageBreaks = True
        On Error GoTo 0
    End If
    If CfgBool("Excel", "ConvertComments", True) Then ProcessComments ws
    If CfgBool("Excel", "ConvertShapes", True) And Not (mModify And ws.ProtectDrawingObjects) Then ProcessShapes ws, ws.Shapes
    If CfgBool("Excel", "ConvertCharts", True) And Not (mModify And ws.ProtectDrawingObjects) Then
        For Each co In ws.ChartObjects
            ProcessChart co.Chart, ws.Name, co.Name
        Next co
    End If
    If CfgBool("Excel", "ConvertHeadersFooters", True) Then ProcessHeaders ws
    If CfgBool("Excel", "ConvertValidation", True) Then ProcessValidation ws
    If mMode = YA_MODE_CONVERT Or mMode = YA_MODE_PREVIEW Then ReportFormulaLiterals ws
    On Error Resume Next
    n = ws.PivotTables.Count
    If n > 0 And mModify Then Rep_AddNote LF("msg_pivot_skipped", ws.Name, n)
End Sub

'------------------------------------------------------------------------------
' Cells
'------------------------------------------------------------------------------
Public Sub XS_ProcessCells(ByVal ws As Worksheet, ByVal area As Range)
    Dim rngT As Range, ar As Range, v As Variant, r As Long, c As Long, s As String
    Dim ch() As YAChange, n As Long, cell As Range, excl As Range, pt As Object, lo As Object, areaPlain As Boolean

    On Error Resume Next
    Set rngT = area.SpecialCells(XL_CONST, XL_TEXT)
    If Not rngT Is Nothing Then Set rngT = Application.Intersect(rngT, area)
    ' excluded areas: pivot tables, table headers
    For Each pt In ws.PivotTables
        If excl Is Nothing Then Set excl = pt.TableRange2 Else Set excl = Application.Union(excl, pt.TableRange2)
    Next pt
    If Not CfgBool("Excel", "ConvertTableHeaders", False) Then
        For Each lo In ws.ListObjects
            If Not lo.HeaderRowRange Is Nothing Then
                If excl Is Nothing Then Set excl = lo.HeaderRowRange Else Set excl = Application.Union(excl, lo.HeaderRowRange)
            End If
        Next lo
    End If
    On Error GoTo 0
    If rngT Is Nothing Then Exit Sub

    For Each ar In rngT.Areas
        v = ar.Value2
        ' one font check for the whole block: if it is uniform, no cell in it
        ' can be rich text (saves ten calls per changed cell)
        areaPlain = False
        If mModify Then areaPlain = Not XS_IsRich(ar)
        If ar.Count = 1 Then
            If VarType(v) = vbString Then
                s = v
                n = Engine_GetChanges(s, mMode, mDir, ch)
                If n > 0 Then HandleCell ar.Cells(1, 1), s, ch, n, excl, areaPlain
            End If
        Else
            For r = 1 To UBound(v, 1)
                For c = 1 To UBound(v, 2)
                    If VarType(v(r, c)) = vbString Then
                        s = v(r, c)
                        n = Engine_GetChanges(s, mMode, mDir, ch)
                        If n > 0 Then HandleCell ar.Cells(r, c), s, ch, n, excl, areaPlain
                    End If
                Next c
            Next r
        End If
    Next ar
End Sub

Private Function CellWhere(ByVal cell As Range) As String
    CellWhere = cell.Worksheet.Name & "!" & cell.Address(False, False)
End Function

Private Sub HandleCell(ByVal cell As Range, ByVal s As String, ByRef ch() As YAChange, ByVal n As Long, ByVal excl As Range, _
                       Optional ByVal knownPlain As Boolean = False)
    Dim i As Long, idx As Long, reason As String

    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), CellWhere(cell))
            If idx > 0 Then
                gXResLoc.Add "cell|" & cell.Worksheet.Name & "|" & cell.Address & "|" & ch(i).Pos
                gXResObj.Add Nothing
            End If
        Next i
        Exit Sub
    End If

    ' pivot / table header cells are never changed
    If Not excl Is Nothing Then
        If Not Application.Intersect(cell, excl) Is Nothing Then
            reason = "SKIP:PIVOT"
            On Error Resume Next
            If cell.ListObject Is Nothing Then reason = "SKIP:PIVOT" Else reason = "SKIP:TABLEHEADER"
            On Error GoTo 0
            For i = 1 To n
                If ch(i).Applied Then ch(i).Applied = False: ch(i).Reason = reason
            Next i
        End If
    End If

    If mMode = YA_MODE_REVIEWSCAN Then
        CollectReview cell, s, ch, n
        Exit Sub
    End If
    Rep_AddChanges ch, n
    If mMode = YA_MODE_CONVERT Then CollectReview cell, s, ch, n
    If mModify Then ApplyCell cell, s, ch, n, knownPlain
End Sub

' True when the cell has mixed character formatting.
Public Function XS_IsRich(ByVal cell As Range) As Boolean
    Dim f As Object
    On Error GoTo EH
    Set f = cell.Font
    If IsNull(f.Name) Or IsNull(f.Size) Or IsNull(f.Bold) Or IsNull(f.Italic) Or IsNull(f.Underline) _
       Or IsNull(f.Color) Or IsNull(f.Strikethrough) Or IsNull(f.Superscript) Or IsNull(f.Subscript) _
       Or IsNull(f.FontStyle) Then XS_IsRich = True
    Exit Function
EH:
    XS_IsRich = True
End Function

' Would Excel turn this text into something else (number, date, formula)?
Private Function NeedsGuard(ByVal t As String, ByVal numFmt As String) As Boolean
    If numFmt = "@" Then Exit Function
    If Len(t) = 0 Then Exit Function
    Select Case Left$(t, 1)
        Case "=", "+", "-", "@": NeedsGuard = True: Exit Function
    End Select
    If IsNumeric(t) Then NeedsGuard = True: Exit Function
    If IsDate(t) Then NeedsGuard = True: Exit Function
End Function

Private Sub ApplyCell(ByVal cell As Range, ByVal s As String, ByRef ch() As YAChange, ByVal n As Long, _
                      Optional ByVal knownPlain As Boolean = False)
    Dim newS As String, i As Long, oldFmt As String, prefix As String, ops As Collection, cnt As Long
    Dim cur As Long, delta As Long, vv As Variant, rich As Boolean

    newS = ApplyChanges(s, ch, n)
    If newS = s Then Exit Sub
    For i = 1 To n
        If ch(i).Applied Then cnt = cnt + 1
    Next i
    On Error GoTo EH
    oldFmt = cell.NumberFormat
    If Not knownPlain Then rich = XS_IsRich(cell)
    If rich Then
        ' per-character edits, last to first; record reverse operations
        Set ops = New Collection
        For i = n To 1 Step -1
            If ch(i).Applied Then
                If Len(ch(i).NewText) = 0 Then
                    cell.Characters(ch(i).Pos, Len(ch(i).OldText)).Delete
                Else
                    cell.Characters(ch(i).Pos, Len(ch(i).OldText)).Text = ch(i).NewText
                End If
            End If
        Next i
        ' reverse ops in "after" coordinates, last change first
        delta = 0
        For i = 1 To n
            If ch(i).Applied Then
                cur = ch(i).Pos + delta
                If ops.Count = 0 Then ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText) Else ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText), , 1
                delta = delta + Len(ch(i).NewText) - Len(ch(i).OldText)
            End If
        Next i
        If CStr(cell.Value2) <> newS Then
            UndoCharOps cell, ops
            If CStr(cell.Value2) <> s Then cell.Value2 = IIf(cell.PrefixCharacter = "'", "'", "") & s
            FailAll ch, n, "SKIP:MISMATCH", CellWhere(cell)
            Exit Sub
        End If
        gXUndo.Add Array("rich", cell, "", ops)
    Else
        prefix = cell.PrefixCharacter
        If prefix = "'" Or NeedsGuard(newS, oldFmt) Then
            cell.Value2 = "'" & newS
        Else
            cell.Value2 = newS
        End If
        vv = cell.Value2                       ' read back once: must be exactly the new text
        If VarType(vv) <> vbString Then
            cell.Value2 = "'" & s
            FailAll ch, n, "SKIP:MISMATCH", CellWhere(cell)
            Exit Sub
        End If
        If vv <> newS Then
            cell.Value2 = prefix & s
            FailAll ch, n, "SKIP:MISMATCH", CellWhere(cell)
            Exit Sub
        End If
        gXUndo.Add Array("cell", cell, prefix & s, Nothing)
    End If
    If cell.NumberFormat <> oldFmt Then gXFmtErrors = gXFmtErrors + 1
    gXApplied = gXApplied + cnt
    Exit Sub
EH:
    FailAll ch, n, "SKIP:LOCKED", CellWhere(cell) & " " & Err.Description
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

Public Sub UndoCharOps(ByVal cell As Range, ByVal ops As Collection)
    Dim a As Variant
    On Error Resume Next
    For Each a In ops
        If a(1) = 0 Then
            cell.Characters(a(0), 0).Insert a(2)
        Else
            cell.Characters(a(0), a(1)).Text = a(2)
        End If
    Next a
End Sub

' Review items: one per ambiguous word of a cell (positions in "after" text)
Private Sub CollectReview(ByVal cell As Range, ByVal s As String, ByRef ch() As YAChange, ByVal n As Long)
    Dim i As Long, delta As Long, lastW As Long, idx As Long, ops As Collection, wsAfter As Long, w As String
    lastW = -1
    For i = 1 To n
        If Not ch(i).Applied And ch(i).Confidence = YA_AMBIGUOUS Then
            If ch(i).WordStart <> lastW Then
                If ch(i).Reason = "SKIP:RUSSIAN" Then w = Left$(s, 80) Else w = ch(i).WordText
                idx = Rev_Add(w, ch(i).WordNew, ch(i).Reason, CellWhere(cell))
                If idx = 0 Then Exit Sub
                If ch(i).Reason = "SKIP:RUSSIAN" Then gRevKey(idx) = "RUS:" & idx
                Set ops = New Collection
                wsAfter = ch(i).WordStart + DeltaBefore(ch, n, ch(i).WordStart)
                gXRevItems.Add Array(cell.Worksheet.Name, cell.Address, wsAfter, ch(i).WordText, ops)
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
' Text inside formulas: never changed, listed in the report
'------------------------------------------------------------------------------
Private Sub ReportFormulaLiterals(ByVal ws As Worksheet)
    Dim fr As Range, ar As Range, v As Variant, r As Long, c As Long, cnt As Long, reported As Long
    On Error Resume Next
    Set fr = ws.UsedRange.SpecialCells(XL_FORMULAS)
    On Error GoTo 0
    If fr Is Nothing Then Exit Sub
    For Each ar In fr.Areas                     ' formulas are read area by area, not cell by cell
        v = ar.Formula
        If ar.Count = 1 Then
            If FormulaHasConvertible(CStr(v)) Then Rep_AddSkip "SKIP:FORMULA", CellWhere(ar) & ": " & v: reported = reported + 1
        Else
            For r = 1 To UBound(v, 1)
                For c = 1 To UBound(v, 2)
                    cnt = cnt + 1
                    If FormulaHasConvertible(CStr(v(r, c))) Then
                        reported = reported + 1
                        If reported <= 5000 Then Rep_AddSkip "SKIP:FORMULA", CellWhere(ar.Cells(r, c)) & ": " & v(r, c)
                    End If
                Next c
            Next r
        End If
        If cnt > 500000 Then Exit For
    Next ar
End Sub

' Does a text literal inside the formula contain something the conversion would change?
Private Function FormulaHasConvertible(ByVal f As String) As Boolean
    Dim p As Long, q As Long, lit As String, ch() As YAChange, n As Long, i As Long
    p = InStr(1, f, """")
    Do While p > 0
        q = InStr(p + 1, f, """")
        If q = 0 Then Exit Do
        lit = Mid$(f, p + 1, q - p - 1)
        If Len(lit) > 0 Then
            n = Engine_GetChanges(lit, YA_MODE_PREVIEW, mDir, ch)
            For i = 1 To n
                If ch(i).Applied Then FormulaHasConvertible = True: Exit Function
            Next i
        End If
        p = InStr(q + 1, f, """")
    Loop
End Function

'------------------------------------------------------------------------------
' Comments (notes)
'------------------------------------------------------------------------------
Private Sub ProcessComments(ByVal ws As Worksheet)
    Dim cm As Comment, s As String, ch() As YAChange, n As Long, i As Long, idx As Long, nt As Long
    On Error Resume Next
    nt = ws.CommentsThreaded.Count
    On Error GoTo 0
    If nt > 0 And mModify Then Rep_AddSkip "SKIP:THREADED", ws.Name, nt
    For Each cm In ws.Comments
        s = ""
        On Error Resume Next
        s = cm.Text
        On Error GoTo 0
        If Len(s) > 0 Then
            n = Engine_GetChanges(s, mMode, mDir, ch)
            If n > 0 Then
                If mMode = YA_MODE_CHECK Then
                    For i = 1 To n
                        idx = Res_Add(ch(i), ws.Name & "!" & cm.Parent.Address(False, False) & " (" & L("where_comment") & ")")
                        If idx > 0 Then gXResLoc.Add "comment|" & ws.Name & "|" & cm.Parent.Address & "|" & ch(i).Pos: gXResObj.Add Nothing
                    Next i
                ElseIf mMode <> YA_MODE_REVIEWSCAN Then
                    Rep_AddChanges ch, n
                    If mModify Then ApplyTextObject cm, "cm", s, ch, n, ws.Name & " " & L("where_comment")
                End If
            End If
        End If
    Next cm
End Sub

'------------------------------------------------------------------------------
' Shapes / text boxes (TextFrame2 keeps per-character formatting)
'------------------------------------------------------------------------------
Private Sub ProcessShapes(ByVal ws As Worksheet, ByVal shps As Object)
    Dim shp As Object
    On Error Resume Next
    For Each shp In shps
        ProcessShape ws, shp
    Next shp
End Sub

Private Sub ProcessShape(ByVal ws As Worksheet, ByVal shp As Object)
    Dim gi As Object, s As String, ch() As YAChange, n As Long, i As Long, idx As Long, has As Boolean, t As Long
    On Error Resume Next
    t = shp.Type
    Select Case t
        Case 6                                  ' msoGroup
            For Each gi In shp.GroupItems
                ProcessShape ws, gi
            Next gi
            Exit Sub
        Case 4, 8, 12, 24, 3                    ' comment, form control, OLE control, SmartArt, chart
            Exit Sub
    End Select
    If shp.HasChart Then Exit Sub
    has = False
    has = shp.TextFrame2.HasText
    If Not has Then Exit Sub
    s = shp.TextFrame2.TextRange.Text
    On Error GoTo 0
    If Len(s) = 0 Then Exit Sub
    n = Engine_GetChanges(s, mMode, mDir, ch)
    If n = 0 Then Exit Sub
    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), ws.Name & " / " & shp.Name)
            If idx > 0 Then gXResLoc.Add "shape|" & ws.Name & "|" & shp.Name & "|" & ch(i).Pos: gXResObj.Add shp
        Next i
    ElseIf mMode <> YA_MODE_REVIEWSCAN Then
        Rep_AddChanges ch, n
        If mModify Then ApplyTextObject shp.TextFrame2.TextRange, "tr2", s, ch, n, ws.Name & " / " & shp.Name
    End If
End Sub

' Applies changes to a text object through Characters(start, len):
'   kind "cm"    = Comment (edited via .Shape.TextFrame.Characters, read via .Text)
'   kind "title" = ChartTitle / AxisTitle / DataLabel (.Characters, .Text)
'   kind "tr2"   = TextRange2 of a shape (.Characters, .Text)
Private Function CharsOf(ByVal obj As Object, ByVal kind As String, ByVal p As Long, ByVal ln As Long) As Object
    If kind = "cm" Then
        Set CharsOf = obj.Shape.TextFrame.Characters(p, ln)
    Else
        Set CharsOf = obj.Characters(p, ln)
    End If
End Function

Private Sub ApplyTextObject(ByVal obj As Object, ByVal kind As String, ByVal s As String, ByRef ch() As YAChange, _
                            ByVal n As Long, ByVal where As String)
    Dim i As Long, newS As String, ops As Collection, delta As Long, cur As Long, cnt As Long, got As String
    newS = ApplyChanges(s, ch, n)
    If newS = s Then Exit Sub
    On Error GoTo EH
    For i = n To 1 Step -1
        If ch(i).Applied Then
            If kind = "tr2" And Len(ch(i).NewText) = 0 Then
                CharsOf(obj, kind, ch(i).Pos, Len(ch(i).OldText)).Delete
            Else
                CharsOf(obj, kind, ch(i).Pos, Len(ch(i).OldText)).Text = ch(i).NewText
            End If
            cnt = cnt + 1
        End If
    Next i
    Set ops = New Collection
    delta = 0
    For i = 1 To n
        If ch(i).Applied Then
            cur = ch(i).Pos + delta
            If ops.Count = 0 Then ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText) Else ops.Add Array(cur, Len(ch(i).NewText), ch(i).OldText), , 1
            delta = delta + Len(ch(i).NewText) - Len(ch(i).OldText)
        End If
    Next i
    got = TextOf(obj, kind)
    If got <> newS Then
        ObjUndo obj, kind, ops
        FailAll ch, n, "SKIP:MISMATCH", where
        Exit Sub
    End If
    gXUndo.Add Array("obj", obj, kind, ops)
    gXApplied = gXApplied + cnt
    Exit Sub
EH:
    FailAll ch, n, "SKIP:LOCKED", where & " " & Err.Description
End Sub

Public Function TextOf(ByVal obj As Object, ByVal kind As String) As String
    On Error Resume Next
    TextOf = obj.Text
End Function

Public Sub ObjUndo(ByVal obj As Object, ByVal kind As String, ByVal ops As Collection)
    Dim a As Variant
    On Error Resume Next
    For Each a In ops
        CharsOf(obj, kind, a(0), a(1)).Text = a(2)
    Next a
End Sub

'------------------------------------------------------------------------------
' Charts: titles, axis titles, custom data labels (never linked ones)
'------------------------------------------------------------------------------
Private Sub ProcessChart(ByVal cht As Object, ByVal sheetName As String, ByVal label As String)
    Dim axType As Long, grp As Long, ax As Object, sr As Object, i As Long, pt As Object, cnt As Long
    On Error Resume Next
    If cht.HasTitle Then ProcessTitle cht.ChartTitle, sheetName, label & " " & L("where_charttitle")
    For axType = 1 To 3
        For grp = 1 To 2
            Set ax = Nothing
            If cht.HasAxis(axType, grp) Then
                Set ax = cht.Axes(axType, grp)
                If Not ax Is Nothing Then
                    If ax.HasTitle Then ProcessTitle ax.AxisTitle, sheetName, label & " " & L("where_axistitle")
                End If
            End If
        Next grp
    Next axType
    For Each sr In cht.SeriesCollection
        For i = 1 To sr.Points.Count
            cnt = cnt + 1
            If cnt > 2000 Then Exit Sub
            Set pt = sr.Points(i)
            If pt.HasDataLabel Then
                If Not pt.DataLabel.AutoText Then ProcessTitle pt.DataLabel, sheetName, label & " " & L("where_datalabel")
            End If
        Next i
    Next sr
End Sub

Private Sub ProcessTitle(ByVal tt As Object, ByVal sheetName As String, ByVal where As String)
    Dim s As String, f As String, ch() As YAChange, n As Long, i As Long, idx As Long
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
    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), sheetName & " / " & where)
            If idx > 0 Then gXResLoc.Add "chart|" & sheetName & "||" & ch(i).Pos: gXResObj.Add Nothing
        Next i
    ElseIf mMode <> YA_MODE_REVIEWSCAN Then
        Rep_AddChanges ch, n
        If mModify Then ApplyTextObject tt, "title", s, ch, n, sheetName & " / " & where
    End If
End Sub

'------------------------------------------------------------------------------
' Page headers / footers (format codes like &P, &"Arial,Bold", &12 are masked)
'------------------------------------------------------------------------------
Private Function MaskHeaderCodes(ByVal h As String) As String
    Dim i As Long, r As String, c As String, j As Long
    r = h
    i = 1
    Do While i <= Len(r)
        If Mid$(r, i, 1) = "&" And i < Len(r) Then
            c = Mid$(r, i + 1, 1)
            If c = """" Then
                j = InStr(i + 2, r, """")
                If j = 0 Then j = Len(r)
            ElseIf c Like "#" Then
                j = i + 1
                Do While j + 1 <= Len(r)
                    If Not (Mid$(r, j + 1, 1) Like "#") Then Exit Do
                    j = j + 1
                Loop
            ElseIf UCase$(c) = "K" Then
                j = i + 7
                If j > Len(r) Then j = Len(r)
            Else
                j = i + 1
            End If
            Mid$(r, i, j - i + 1) = Replace(Space$(j - i + 1), " ", CH_MASK)
            i = j + 1
        Else
            i = i + 1
        End If
    Loop
    MaskHeaderCodes = r
End Function

Private Sub ProcessHeaders(ByVal ws As Worksheet)
    Dim ps As Object, props As Variant, p As Variant, s As String, oldPC As Boolean
    On Error Resume Next
    Set ps = ws.PageSetup
    If ps Is Nothing Then Exit Sub
    If mModify Then
        oldPC = Application.PrintCommunication
        Application.PrintCommunication = False
    End If
    props = Array("LeftHeader", "CenterHeader", "RightHeader", "LeftFooter", "CenterFooter", "RightFooter")
    For Each p In props
        HeaderPart ws, ps, CStr(p), Nothing
    Next p
    If ps.DifferentFirstPageHeaderFooter Then
        For Each p In props
            HeaderPart ws, ps, "FirstPage." & p, ps.FirstPage
        Next p
    End If
    If ps.OddAndEvenPagesHeaderFooter Then
        For Each p In props
            HeaderPart ws, ps, "EvenPage." & p, ps.EvenPage
        Next p
    End If
    If mModify Then Application.PrintCommunication = oldPC
End Sub

Private Sub HeaderPart(ByVal ws As Worksheet, ByVal ps As Object, ByVal propPath As String, ByVal pageObj As Object)
    Dim s As String, masked As String, ch() As YAChange, n As Long, i As Long, idx As Long, newS As String
    Dim hf As Object, prop As String
    On Error GoTo EH
    prop = Mid$(propPath, InStrRev(propPath, ".") + 1)
    If pageObj Is Nothing Then
        s = CallByName(ps, prop, VbGet)
    Else
        Set hf = CallByName(pageObj, prop, VbGet)
        s = hf.Text
    End If
    If Len(s) = 0 Then Exit Sub
    masked = MaskHeaderCodes(s)
    n = Engine_GetChanges(masked, mMode, mDir, ch)
    If n = 0 Then Exit Sub
    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), ws.Name & " / " & L("where_header") & " (" & propPath & ")")
            If idx > 0 Then gXResLoc.Add "header|" & ws.Name & "|" & propPath & "|" & ch(i).Pos: gXResObj.Add Nothing
        Next i
        Exit Sub
    End If
    If mMode = YA_MODE_REVIEWSCAN Then Exit Sub
    Rep_AddChanges ch, n
    If Not mModify Then Exit Sub
    newS = ApplyChanges(s, ch, n)
    If newS = s Then Exit Sub
    If pageObj Is Nothing Then
        CallByName ps, prop, VbLet, newS
    Else
        hf.Text = newS
    End If
    gXUndo.Add Array("hf", ws, propPath, s)
    For i = 1 To n
        If ch(i).Applied Then gXApplied = gXApplied + 1
    Next i
    Exit Sub
EH:
    FailAll ch, n, "SKIP:LOCKED", ws.Name & " " & propPath
End Sub

Public Sub XS_SetHeader(ByVal ws As Worksheet, ByVal propPath As String, ByVal value As String)
    Dim prop As String, ps As Object, hf As Object
    On Error Resume Next
    Set ps = ws.PageSetup
    prop = Mid$(propPath, InStrRev(propPath, ".") + 1)
    If Left$(propPath, 10) = "FirstPage." Then
        Set hf = CallByName(ps.FirstPage, prop, VbGet): hf.Text = value
    ElseIf Left$(propPath, 9) = "EvenPage." Then
        Set hf = CallByName(ps.EvenPage, prop, VbGet): hf.Text = value
    Else
        CallByName ps, prop, VbLet, value
    End If
End Sub

'------------------------------------------------------------------------------
' Data validation lists (literal lists only, never range references)
'------------------------------------------------------------------------------
Private Sub ProcessValidation(ByVal ws As Worksheet)
    Dim vr As Range, ar As Range, cell As Range
    On Error Resume Next
    Set vr = ws.Cells.SpecialCells(XL_ALLVALID)
    On Error GoTo 0
    If vr Is Nothing Then Exit Sub
    For Each ar In vr.Areas
        If Not ValidationArea(ws, ar) Then
            If ar.Count <= 2000 Then
                For Each cell In ar.Cells
                    ValidationArea ws, cell
                Next cell
            Else
                Rep_AddSkip "SKIP:VALIDATION", ws.Name & "!" & ar.Address(False, False)
            End If
        End If
    Next ar
End Sub

' False when the validation of the area is mixed (caller then goes cell by cell)
Private Function ValidationArea(ByVal ws As Worksheet, ByVal ar As Range) As Boolean
    Dim v As Object, t As Long, f1 As String, ch() As YAChange, n As Long, newF As String, i As Long, idx As Long
    Dim ib As Boolean, icd As Boolean, sI As Boolean, sE As Boolean, it As String, im As String
    Dim et As String, em As String, al As Long
    On Error Resume Next
    Set v = ar.Validation
    t = -1
    t = v.Type
    If Err.Number <> 0 Or t = -1 Then Exit Function
    ValidationArea = True
    If t <> 3 Then Exit Function                 ' xlValidateList
    f1 = ListFormula(v)
    If Len(f1) = 0 Or Left$(f1, 1) = "=" Then Exit Function
    On Error GoTo 0
    n = Engine_GetChanges(f1, mMode, mDir, ch)
    If n = 0 Then Exit Function
    If mMode = YA_MODE_CHECK Then
        For i = 1 To n
            idx = Res_Add(ch(i), ws.Name & "!" & ar.Address(False, False) & " (" & L("where_validation") & ")")
            If idx > 0 Then gXResLoc.Add "cell|" & ws.Name & "|" & ar.Address & "|" & ch(i).Pos: gXResObj.Add Nothing
        Next i
        Exit Function
    End If
    If mMode = YA_MODE_REVIEWSCAN Then Exit Function
    Rep_AddChanges ch, n
    If Not mModify Then Exit Function
    newF = ApplyChanges(f1, ch, n)
    If newF = f1 Then Exit Function
    If XS_SetValidationList(ar, newF) Then
        gXUndo.Add Array("dv", ar, "", f1)
        For i = 1 To n
            If ch(i).Applied Then gXApplied = gXApplied + 1
        Next i
    Else
        FailAll ch, n, "SKIP:LOCKED", ws.Name & "!" & ar.Address(False, False)
    End If
End Function

Public Function XS_SetValidationList(ByVal ar As Range, ByVal newF As String) As Boolean
    Dim v As Object, ib As Boolean, icd As Boolean, sI As Boolean, sE As Boolean
    Dim it As String, im As String, et As String, em As String, al As Long
    On Error GoTo EH
    Set v = ar.Validation
    ib = v.IgnoreBlank: icd = v.InCellDropdown: sI = v.ShowInput: sE = v.ShowError
    it = v.InputTitle: im = v.InputMessage: et = v.ErrorTitle: em = v.ErrorMessage: al = v.AlertStyle
    v.Modify Type:=3, AlertStyle:=al, Operator:=1, Formula1:=newF
    v.IgnoreBlank = ib: v.InCellDropdown = icd: v.ShowInput = sI: v.ShowError = sE
    v.InputTitle = it: v.InputMessage = im: v.ErrorTitle = et: v.ErrorMessage = em
    XS_SetValidationList = (ListFormula(v) = newF)
    Exit Function
EH:
    XS_SetValidationList = False
End Function

' Validation.Formula1 is READ with the local list separator (";" on Russian
' Windows) but Modify expects commas: always work with the comma form.
Private Function ListFormula(ByVal v As Object) As String
    Dim f As String, sep As String
    f = v.Formula1
    If Left$(f, 1) = "=" Then ListFormula = f: Exit Function
    sep = Application.International(5)          ' xlListSeparator
    If Len(sep) > 0 And sep <> "," Then f = Replace(f, sep, ",")
    ListFormula = f
End Function

'------------------------------------------------------------------------------
' Sheet names (31 characters, unique, workbook structure not protected)
'------------------------------------------------------------------------------
Private Sub RenameSheets(ByVal wb As Workbook)
    Dim sh As Object, nm As String, newN As String, ch() As YAChange, n As Long, other As Object, dup As Boolean
    If wb.ProtectStructure Then
        Rep_AddSkip "SKIP:PROTECTED", L("where_sheetname")
        Exit Sub
    End If
    For Each sh In wb.Sheets
        nm = sh.Name
        n = Engine_GetChanges(nm, YA_MODE_CONVERT, mDir, ch)
        If n > 0 Then
            newN = ApplyChanges(nm, ch, n)
            If newN <> nm Then
                dup = False
                For Each other In wb.Sheets
                    If Not other Is sh Then
                        If StrComp(other.Name, newN, vbTextCompare) = 0 Then dup = True
                    End If
                Next other
                If Len(newN) > 31 Or dup Or Len(newN) = 0 Then
                    Rep_AddSkip "SKIP:SHEETNAME", nm & " " & CH_ARROW & " " & newN
                Else
                    On Error Resume Next
                    sh.Name = newN
                    If Err.Number = 0 Then
                        On Error GoTo 0
                        Rep_AddChanges ch, n
                        gXRenames(nm) = newN
                        gXUndo.Add Array("sheet", sh, "", nm)
                        gXApplied = gXApplied + 1
                    Else
                        Rep_AddSkip "SKIP:SHEETNAME", nm & " " & CH_ARROW & " " & newN & " " & Err.Description
                        On Error GoTo 0
                    End If
                End If
            End If
        End If
    Next sh
    If gXRenames.Count > 0 Then Rep_AddNote L("msg_sheet_rename_warn")
End Sub

Private Sub CheckSheetNames(ByVal wb As Workbook)
    Dim sh As Object, ch() As YAChange, n As Long, i As Long, idx As Long
    For Each sh In wb.Sheets
        n = Engine_GetChanges(sh.Name, mMode, mDir, ch)
        If n > 0 Then
            If mMode = YA_MODE_CHECK Then
                For i = 1 To n
                    idx = Res_Add(ch(i), L("where_sheetname") & ": " & sh.Name)
                    If idx > 0 Then gXResLoc.Add "sheet|" & sh.Name & "||" & ch(i).Pos: gXResObj.Add Nothing
                Next i
            ElseIf CfgBool("Excel", "ConvertSheetNames", False) Then
                Rep_AddChanges ch, n
            End If
        End If
    Next sh
End Sub
