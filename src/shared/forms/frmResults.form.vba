'==============================================================================
' frmResults - list of "Check" findings. Clicking an item jumps to it.
' Shown modeless so the user can work in the document meanwhile.
' Shared form: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private WithEvents cboFilter As MSForms.ComboBox
Private WithEvents lst As MSForms.ListBox
Private WithEvents btnFix As MSForms.CommandButton
Private WithEvents btnHighlight As MSForms.CommandButton
Private WithEvents btnRemoveHl As MSForms.CommandButton
Private WithEvents btnReview As MSForms.CommandButton
Private WithEvents btnRecheck As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblSummary As MSForms.Label
Private mMap() As Long

Private Function AddC(ByVal progId As String, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                      ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = Me.Controls.Add(progId, nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    On Error Resume Next
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    Set AddC = c
End Function

Private Function AddBtn(ByVal nm As String, ByVal l As Single, ByVal cap As String) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = AddC("Forms.CommandButton.1", nm, l, 340, 98, 24)
    b.Caption = cap
    Set AddBtn = b
End Function

Private Sub UserForm_Initialize()
    Me.Caption = YA_PRODUCT & " - " & L("frm_results")
    Me.Width = 660
    Me.Height = 396
    Set cboFilter = AddC("Forms.ComboBox.1", "cboFilter", 6, 6, 200, 18)
    cboFilter.Style = 2
    cboFilter.AddItem L("flt_all")
    cboFilter.AddItem RuleName("CHK:OLD")
    cboFilter.AddItem RuleName("CHK:HOMOGLYPH")
    cboFilter.AddItem RuleName("CHK:LOOKALIKE")
    cboFilter.AddItem RuleName("CHK:APOS")
    cboFilter.AddItem RuleName("CHK:AMBIG")
    Set lblSummary = AddC("Forms.Label.1", "lblSummary", 214, 8, 430, 16)
    Set lst = AddC("Forms.ListBox.1", "lst", 6, 30, 640, 302)
    lst.ColumnCount = 4
    lst.ColumnWidths = "130 pt;210 pt;150 pt;140 pt"
    Set btnFix = AddBtn("btnFix", 6, L("rb_btnFixLook"))
    Set btnHighlight = AddBtn("btnHighlight", 108, L("btn_highlight"))
    Set btnRemoveHl = AddBtn("btnRemoveHl", 210, L("rb_btnRemoveHl"))
    Set btnReview = AddBtn("btnReview", 312, L("rb_btnReview"))
    Set btnRecheck = AddBtn("btnRecheck", 414, L("btn_recheck"))
    Set btnClose = AddBtn("btnClose", 548, L("btn_close"))
    btnClose.Cancel = True
    cboFilter.ListIndex = 0     ' fills the list
End Sub

Public Sub RefreshList()
    Dim i As Long, m As Long, cat As Long, arr() As Variant, k As Long, j As Long
    cat = cboFilter.ListIndex
    If cat < 0 Then cat = 0
    m = 0
    ReDim mMap(1 To IIf(gResN > 0, gResN, 1))
    For i = 1 To gResN
        If cat = 0 Or Res_Category(gResRule(i)) = cat Then
            m = m + 1
            mMap(m) = i
        End If
    Next i
    lst.Clear
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 3)
        For k = 1 To m
            For j = 1 To 4
                arr(k - 1, j - 1) = Res_Display(mMap(k), j)
            Next j
        Next k
        lst.List = arr
    End If
    If gResTotal > gResN Then
        lblSummary.Caption = LF("res_summary_more", gResTotal, gResN)
    Else
        lblSummary.Caption = LF("res_summary", gResTotal, m)
    End If
End Sub

Private Sub cboFilter_Change()
    RefreshList
End Sub

Private Sub lst_Click()
    If lst.ListIndex < 0 Then Exit Sub
    On Error Resume Next
    Host_JumpTo mMap(lst.ListIndex + 1)
End Sub

Private Sub lst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    lst_Click
End Sub

Private Sub btnFix_Click()
    Host_FixLookalikes
    Host_RefreshCheck
    RefreshList
End Sub

Private Sub btnHighlight_Click()
    Host_HighlightFindings
End Sub

Private Sub btnRemoveHl_Click()
    Host_RemoveHighlights
End Sub

Private Sub btnReview_Click()
    Me.Hide
    Host_Review
End Sub

Private Sub btnRecheck_Click()
    Host_RefreshCheck
    RefreshList
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub
