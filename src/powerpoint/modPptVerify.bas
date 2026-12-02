Attribute VB_Name = "modPptVerify"
'==============================================================================
' modPptVerify - structural snapshot of a presentation before / after a
' conversion: slides, layouts, every shape (id, type, name, group items,
' table size, paragraph count, SmartArt nodes), hyperlink addresses, notes,
' comments, masters and layouts. Any difference = conversion undone.
'==============================================================================
Option Explicit

Public Function PV_Snapshot(ByVal pres As Object) As String
    Dim parts() As String, m As Long, sld As Object, d As Long, j As Long, ms As Object, k As String, hasN As Boolean
    On Error Resume Next
    ReDim parts(0 To 255)
    AddPart parts, m, "slides=" & pres.Slides.Count
    For Each sld In pres.Slides
        k = "slide" & sld.SlideID
        AddPart parts, m, k & ".layout=" & sld.CustomLayout.Name
        AddPart parts, m, k & ".shapes=" & ShapesSig(sld.Shapes)
        AddPart parts, m, k & ".links=" & LinksSig(sld)
        AddPart parts, m, k & ".comments=" & sld.Comments.Count
        hasN = False
        hasN = sld.HasNotesPage
        If hasN Then AddPart parts, m, k & ".notes=" & ShapesSig(sld.NotesPage.Shapes)
    Next sld
    AddPart parts, m, "designs=" & pres.Designs.Count
    For d = 1 To pres.Designs.Count
        Set ms = pres.Designs(d).SlideMaster
        AddPart parts, m, "master" & d & ".shapes=" & ShapesSig(ms.Shapes)
        AddPart parts, m, "master" & d & ".layouts=" & ms.CustomLayouts.Count
        For j = 1 To ms.CustomLayouts.Count
            AddPart parts, m, "layout" & d & "." & j & "=" & ms.CustomLayouts(j).Name & ":" & ShapesSig(ms.CustomLayouts(j).Shapes)
        Next j
    Next d
    ReDim Preserve parts(0 To m - 1)
    PV_Snapshot = Join(parts, vbLf)
End Function

Private Sub AddPart(ByRef parts() As String, ByRef m As Long, ByVal s As String)
    If m > UBound(parts) Then ReDim Preserve parts(0 To m * 2)
    parts(m) = s
    m = m + 1
End Sub

Private Function ShapesSig(ByVal shps As Object) As String
    Dim shp As Object, s As String
    On Error Resume Next
    For Each shp In shps
        s = s & ShapeSig(shp) & ";"
    Next shp
    ShapesSig = shps.Count & ":" & s
End Function

Private Function ShapeSig(ByVal shp As Object) As String
    Dim t As String, gi As Object, tp As Long, b As Boolean
    On Error Resume Next
    tp = -1
    tp = shp.Type
    t = shp.Id & "," & tp & "," & shp.Name
    If tp = 6 Then
        t = t & ",g("
        For Each gi In shp.GroupItems
            t = t & ShapeSig(gi) & "+"
        Next gi
        t = t & ")"
    End If
    b = False: b = shp.HasTable
    If b Then t = t & ",tbl" & shp.Table.Rows.Count & "x" & shp.Table.Columns.Count & "p" & TableParas(shp.Table)
    b = False: b = shp.HasSmartArt
    If b Then t = t & ",sa" & shp.SmartArt.AllNodes.Count
    b = False: b = shp.HasChart
    If b Then t = t & ",chart"
    b = False: b = shp.HasTextFrame
    If b Then
        b = False: b = shp.TextFrame2.HasText
        If b Then t = t & ",p" & shp.TextFrame2.TextRange.Paragraphs.Count
    End If
    ShapeSig = t
End Function

Private Function TableParas(ByVal tb As Object) As Long
    Dim r As Long, c As Long, n As Long
    On Error Resume Next
    For r = 1 To tb.Rows.Count
        For c = 1 To tb.Columns.Count
            n = n + tb.Cell(r, c).Shape.TextFrame2.TextRange.Paragraphs.Count
        Next c
    Next r
    TableParas = n
End Function

Private Function LinksSig(ByVal sld As Object) As String
    Dim hl As Object, s As String
    On Error Resume Next
    For Each hl In sld.Hyperlinks
        s = s & hl.Address & "#" & hl.SubAddress & ";"
    Next hl
    LinksSig = sld.Hyperlinks.Count & ":" & s
End Function

' "" when equal
Public Function PV_Compare(ByVal a As String, ByVal b As String) As String
    Dim la() As String, lb() As String, i As Long, r As String, hi As Long
    If a = b Then Exit Function
    la = Split(a, vbLf): lb = Split(b, vbLf)
    hi = UBound(la): If UBound(lb) > hi Then hi = UBound(lb)
    For i = 0 To hi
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
    PV_Compare = r
End Function
