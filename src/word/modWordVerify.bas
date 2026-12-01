Attribute VB_Name = "modWordVerify"
'==============================================================================
' modWordVerify - structural snapshot of a document, taken before and after
' a conversion. Any difference aborts the conversion (Undo) - the converted
' document must be identical to the original except for the changed letters.
'==============================================================================
Option Explicit

Public Function WV_Snapshot(ByVal doc As Document) As String
    Dim s As String, nT As Long, nR As Long, nC As Long, st As Range, f As Field
    Dim nF As Long, codes As String, h As Hyperlink, links As String, b As Bookmark, bms As String
    Dim showHidden As Boolean, styles As Object, p As Paragraph, k As Variant, styleList As String
    Dim nShapes As Long, junk As Long

    On Error Resume Next
    s = "paragraphs=" & doc.Paragraphs.Count & vbLf
    s = s & "sections=" & doc.Sections.Count & vbLf
    CountTables doc.Tables, nT, nR, nC, 0
    s = s & "tables=" & nT & vbLf & "rows=" & nR & vbLf & "cells=" & nC & vbLf

    ' fields of every story, with their codes (codes must never change)
    Dim parts() As String
    ReDim parts(0 To 63)
    junk = doc.Sections(1).Headers(1).Range.StoryType
    For Each st In doc.StoryRanges
        Do While Not st Is Nothing
            For Each f In st.Fields
                If nF > UBound(parts) Then ReDim Preserve parts(0 To nF * 2)
                parts(nF) = f.Code.Text
                nF = nF + 1
            Next f
            Set st = st.NextStoryRange
        Loop
    Next st
    If nF > 0 Then
        ReDim Preserve parts(0 To nF - 1)
        codes = Join(parts, "|")
    End If
    s = s & "fields=" & nF & vbLf & "fieldcodes=" & codes & vbLf

    For Each h In doc.Hyperlinks
        links = links & h.Address & "#" & h.SubAddress & "|"
    Next h
    s = s & "hyperlinks=" & doc.Hyperlinks.Count & vbLf & "linkaddresses=" & links & vbLf

    showHidden = doc.Bookmarks.ShowHidden
    doc.Bookmarks.ShowHidden = True
    For Each b In doc.Bookmarks
        bms = bms & b.Name & "|"
    Next b
    s = s & "bookmarks=" & doc.Bookmarks.Count & vbLf & "bookmarknames=" & bms & vbLf
    doc.Bookmarks.ShowHidden = showHidden

    s = s & "comments=" & doc.Comments.Count & vbLf
    s = s & "footnotes=" & doc.Footnotes.Count & vbLf
    s = s & "endnotes=" & doc.Endnotes.Count & vbLf
    s = s & "inlineshapes=" & doc.InlineShapes.Count & vbLf
    nShapes = doc.Shapes.Count
    nShapes = nShapes + doc.Sections(1).Headers(1).Shapes.Count
    s = s & "shapes=" & nShapes & vbLf
    s = s & "contentcontrols=" & doc.ContentControls.Count & vbLf
    s = s & "equations=" & doc.OMaths.Count & vbLf

    ' set of paragraph styles in use
    If doc.Paragraphs.Count <= 20000 Then
        Set styles = CreateObject("Scripting.Dictionary")
        For Each p In doc.Paragraphs
            styles(CStr(p.Style)) = True
        Next p
        For Each k In styles.Keys
            styleList = styleList & k & "|"
        Next k
        s = s & "styles=" & styleList & vbLf
    End If
    WV_Snapshot = s
End Function

Private Sub CountTables(ByVal tbls As Tables, ByRef nT As Long, ByRef nR As Long, ByRef nC As Long, ByVal depth As Long)
    Dim t As Table
    On Error Resume Next
    For Each t In tbls
        nT = nT + 1
        nR = nR + t.Rows.Count
        nC = nC + t.Range.Cells.Count
        If depth < 10 And t.Tables.Count > 0 Then CountTables t.Tables, nT, nR, nC, depth + 1
    Next t
End Sub

' "" when equal, otherwise one line per differing item.
Public Function WV_Compare(ByVal a As String, ByVal b As String) As String
    Dim la() As String, lb() As String, i As Long, r As String, ka As String, kb As String, p As Long
    If a = b Then Exit Function
    la = Split(a, vbLf): lb = Split(b, vbLf)
    For i = 0 To IIf(UBound(la) > UBound(lb), UBound(la), UBound(lb))
        ka = "": kb = ""
        If i <= UBound(la) Then ka = la(i)
        If i <= UBound(lb) Then kb = lb(i)
        If ka <> kb Then
            p = InStr(1, ka & kb, "=")
            If Len(ka) < 80 And Len(kb) < 80 Then
                r = r & ka & "  ->  " & Mid$(kb, InStr(1, kb, "=") + 1) & vbCrLf
            Else
                r = r & Left$(ka, InStr(1, ka & "=", "=") - 1) & ": " & L("verify_changed") & vbCrLf
            End If
        End If
    Next i
    WV_Compare = r
End Function
