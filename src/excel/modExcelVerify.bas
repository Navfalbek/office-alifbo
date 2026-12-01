Attribute VB_Name = "modExcelVerify"
'==============================================================================
' modExcelVerify - structural snapshot of a workbook before / after a
' conversion: sheets, used ranges, EVERY formula (text must be identical),
' merged areas, objects, defined names. Any difference = conversion undone.
'==============================================================================
Option Explicit

Public Function XV_Snapshot(ByVal wb As Workbook) As String
    Dim s As String, ws As Worksheet, i As Long, nm As Object
    On Error Resume Next
    s = "sheets=" & wb.Sheets.Count & vbLf
    i = 0
    For Each ws In wb.Worksheets
        i = i + 1
        s = s & "sheet" & i & ".used=" & ws.UsedRange.Address & vbLf
        s = s & "sheet" & i & ".formulas=" & FormulaText(ws) & vbLf
        s = s & "sheet" & i & ".merged=" & MergedAreas(ws) & vbLf
        s = s & "sheet" & i & ".objects=" & ws.Shapes.Count & "/" & ws.ListObjects.Count & "/" & _
            ws.PivotTables.Count & "/" & ws.Comments.Count & "/" & ws.ChartObjects.Count & vbLf
        s = s & "sheet" & i & ".protected=" & ws.ProtectContents & vbLf
    Next ws
    s = s & "names=" & wb.Names.Count & vbLf
    For Each nm In wb.Names
        s = s & "name:" & nm.Name & "=" & nm.RefersTo & vbLf
    Next nm
    XV_Snapshot = s
End Function

Private Function FormulaText(ByVal ws As Worksheet) As String
    Dim fr As Range, ar As Range, v As Variant, r As Long, c As Long, t As String, cnt As Long
    On Error Resume Next
    Set fr = ws.UsedRange.SpecialCells(-4123)       ' xlCellTypeFormulas
    On Error GoTo 0
    If fr Is Nothing Then FormulaText = "0": Exit Function
    For Each ar In fr.Areas
        v = ar.Formula
        If ar.Count = 1 Then
            t = t & ar.Address & "=" & v & ChrW(1)
            cnt = cnt + 1
        Else
            For r = 1 To UBound(v, 1)
                For c = 1 To UBound(v, 2)
                    t = t & v(r, c) & ChrW(1)
                    cnt = cnt + 1
                Next c
            Next r
            t = t & "@" & ar.Address & ChrW(2)
        End If
    Next ar
    FormulaText = cnt & "|" & t
End Function

Private Function MergedAreas(ByVal ws As Worksheet) As String
    Dim ur As Range, mc As Variant, c As Range, d As Object, k As Variant, t As String, cnt As Long
    On Error Resume Next
    Set ur = ws.UsedRange
    mc = ur.MergeCells
    If Not IsNull(mc) Then
        If mc = False Then MergedAreas = "none": Exit Function
    End If
    If ur.Count > 300000 Then MergedAreas = "(large)": Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For Each c In ur.Cells
        If c.MergeCells Then d(c.MergeArea.Address) = True
    Next c
    For Each k In d.Keys
        t = t & k & ";"
    Next k
    MergedAreas = d.Count & "|" & t
End Function

' "" when equal. renames (old -> new sheet name) are expected changes:
' Excel rewrites formulas that refer to a renamed sheet.
Public Function XV_Compare(ByVal a As String, ByVal b As String, ByVal renames As Object) As String
    Dim la() As String, lb() As String, i As Long, r As String, k As Variant
    If Not renames Is Nothing Then
        If renames.Count > 0 Then
            a = Replace(a, "'", ""): b = Replace(b, "'", "")
            For Each k In renames.Keys
                a = Replace(a, k & "!", renames(k) & "!")
            Next k
        End If
    End If
    If a = b Then Exit Function
    la = Split(a, vbLf): lb = Split(b, vbLf)
    For i = 0 To IIf(UBound(la) > UBound(lb), UBound(la), UBound(lb))
        If i > UBound(la) Or i > UBound(lb) Then
            r = r & L("verify_changed") & vbCrLf
            Exit For
        End If
        If la(i) <> lb(i) Then
            If Len(la(i)) < 100 And Len(lb(i)) < 100 Then
                r = r & la(i) & "  ->  " & lb(i) & vbCrLf
            Else
                r = r & Left$(la(i), InStr(1, la(i) & "=", "=") - 1) & ": " & L("verify_changed") & vbCrLf
            End If
        End If
    Next i
    XV_Compare = r
End Function
