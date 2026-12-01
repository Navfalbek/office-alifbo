'==============================================================================
' frmReview - goes through ambiguous words one by one:
'   Convert / Skip / Convert all / Skip all / Add to exceptions
' Shared form: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private WithEvents btnConvert As MSForms.CommandButton
Private WithEvents btnSkip As MSForms.CommandButton
Private WithEvents btnConvertAll As MSForms.CommandButton
Private WithEvents btnSkipAll As MSForms.CommandButton
Private WithEvents btnAddExc As MSForms.CommandButton
Private WithEvents btnPrev As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private lblCounter As MSForms.Label
Private lblWord As MSForms.Label
Private lblNew As MSForms.Label
Private lblReason As MSForms.Label
Private lblWhere As MSForms.Label
Private mCur As Long
Private mConverted As Long

Private Function AddC(ByVal progId As String, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                      ByVal w As Single, ByVal h As Single, Optional ByVal cap As String = "") As Object
    Dim c As Object
    Set c = Me.Controls.Add(progId, nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    On Error Resume Next
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    If Len(cap) > 0 Then c.Caption = cap
    Set AddC = c
End Function

Public Property Get ConvertedCount() As Long
    ConvertedCount = mConverted
End Property

Private Sub UserForm_Initialize()
    Me.Caption = YA_PRODUCT & " - " & L("rb_btnReview")
    Me.Width = 470
    Me.Height = 292
    Set lblCounter = AddC("Forms.Label.1", "lblCounter", 8, 8, 440, 16)
    AddC "Forms.Label.1", "capWord", 8, 34, 96, 16, L("rev_word")
    Set lblWord = AddC("Forms.Label.1", "lblWord", 108, 30, 344, 24)
    lblWord.Font.Size = 14: lblWord.Font.Bold = True
    AddC "Forms.Label.1", "capNew", 8, 62, 96, 16, L("rev_new")
    Set lblNew = AddC("Forms.Label.1", "lblNew", 108, 58, 344, 24)
    lblNew.Font.Size = 14
    AddC "Forms.Label.1", "capReason", 8, 90, 96, 16, L("rev_reason")
    Set lblReason = AddC("Forms.Label.1", "lblReason", 108, 90, 344, 30)
    lblReason.WordWrap = True
    AddC "Forms.Label.1", "capWhere", 8, 124, 96, 16, L("rev_where")
    Set lblWhere = AddC("Forms.Label.1", "lblWhere", 108, 124, 344, 30)
    lblWhere.WordWrap = True

    Set btnConvert = AddC("Forms.CommandButton.1", "btnConvert", 8, 162, 108, 24, L("rev_convert"))
    Set btnSkip = AddC("Forms.CommandButton.1", "btnSkip", 120, 162, 108, 24, L("rev_skip"))
    Set btnConvertAll = AddC("Forms.CommandButton.1", "btnConvertAll", 232, 162, 108, 24, L("rev_convertall"))
    Set btnSkipAll = AddC("Forms.CommandButton.1", "btnSkipAll", 344, 162, 108, 24, L("rev_skipall"))
    Set btnAddExc = AddC("Forms.CommandButton.1", "btnAddExc", 8, 192, 220, 24, L("rev_addexc"))
    Set btnPrev = AddC("Forms.CommandButton.1", "btnPrev", 232, 192, 108, 24, L("rev_prev"))
    Set btnClose = AddC("Forms.CommandButton.1", "btnClose", 344, 192, 108, 24, L("btn_close"))
    btnClose.Cancel = True
    btnConvert.Default = True
    With AddC("Forms.Label.1", "lblHint", 8, 224, 444, 30, L("rev_hint"))
        .WordWrap = True
        .ForeColor = &H808080
    End With
    mCur = 0
    GoNext 1
End Sub

' Shows the first pending item at or after index i.
Private Sub GoNext(ByVal i As Long)
    Do While i <= gRevN
        If gRevStatus(i) = 0 Then Exit Do
        i = i + 1
    Loop
    If i > gRevN Then
        ShowDone
        Exit Sub
    End If
    mCur = i
    ShowItem
End Sub

Private Sub ShowItem()
    lblCounter.Caption = LF("rev_counter", mCur, gRevN, PendingCount())
    lblWord.Caption = gRevWord(mCur)
    lblNew.Caption = gRevNew(mCur)
    lblReason.Caption = RuleName(gRevReason(mCur))
    lblWhere.Caption = gRevWhere(mCur)
    btnAddExc.Enabled = (gRevReason(mCur) <> "SKIP:RUSSIAN")
    btnConvertAll.Enabled = (gRevReason(mCur) <> "SKIP:RUSSIAN")
    btnSkipAll.Enabled = (gRevReason(mCur) <> "SKIP:RUSSIAN")
    On Error Resume Next
    Host_RevJump mCur
End Sub

Private Sub ShowDone()
    lblCounter.Caption = LF("rev_done", mConverted)
    lblWord.Caption = "": lblNew.Caption = "": lblReason.Caption = "": lblWhere.Caption = ""
    btnConvert.Enabled = False: btnSkip.Enabled = False
    btnConvertAll.Enabled = False: btnSkipAll.Enabled = False: btnAddExc.Enabled = False
    mCur = gRevN + 1
End Sub

Private Function PendingCount() As Long
    Dim i As Long
    For i = 1 To gRevN
        If gRevStatus(i) = 0 Then PendingCount = PendingCount + 1
    Next i
End Function

Private Sub DoConvert(ByVal i As Long)
    If gRevStatus(i) <> 0 Then Exit Sub
    If Host_RevApply(i) Then
        gRevStatus(i) = 1
        mConverted = mConverted + 1
    Else
        gRevStatus(i) = 2
    End If
End Sub

Private Sub btnConvert_Click()
    If mCur < 1 Or mCur > gRevN Then Exit Sub
    DoConvert mCur
    GoNext mCur + 1
End Sub

Private Sub btnSkip_Click()
    If mCur < 1 Or mCur > gRevN Then Exit Sub
    gRevStatus(mCur) = 2
    GoNext mCur + 1
End Sub

Private Sub btnConvertAll_Click()
    Dim i As Long, k As String
    If mCur < 1 Or mCur > gRevN Then Exit Sub
    k = gRevKey(mCur)
    For i = 1 To gRevN
        If gRevKey(i) = k And gRevStatus(i) = 0 Then DoConvert i
    Next i
    GoNext 1
End Sub

Private Sub btnSkipAll_Click()
    Dim i As Long, k As String
    If mCur < 1 Or mCur > gRevN Then Exit Sub
    k = gRevKey(mCur)
    For i = 1 To gRevN
        If gRevKey(i) = k And gRevStatus(i) = 0 Then gRevStatus(i) = 2
    Next i
    GoNext 1
End Sub

Private Sub btnAddExc_Click()
    If mCur < 1 Or mCur > gRevN Then Exit Sub
    If AppendException("Ignore", gRevWord(mCur)) Then
        MsgBox LF("msg_exc_added", gRevWord(mCur)), vbInformation, YA_PRODUCT
    End If
    btnSkipAll_Click
End Sub

Private Sub btnPrev_Click()
    Dim i As Long
    i = mCur - 1
    If i < 1 Then Exit Sub
    If gRevStatus(i) <> 0 And gRevStatus(i) <> 2 Then
        ' already converted: just show it
    End If
    mCur = i
    btnConvert.Enabled = (gRevStatus(i) <> 1): btnSkip.Enabled = True
    ShowItem
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub
