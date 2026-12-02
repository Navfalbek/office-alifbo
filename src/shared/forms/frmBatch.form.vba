'==============================================================================
' frmBatch - convert every Word / Excel / PowerPoint file in a folder (optionally with
' subfolders) and save the results as new files. Progress bar + Cancel.
' Shared form: identical in the Word, Excel and PowerPoint add-ins.
'==============================================================================
Option Explicit

Private WithEvents btnBrowse As MSForms.CommandButton
Private WithEvents btnBrowseOut As MSForms.CommandButton
Private WithEvents btnStart As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private WithEvents chkOverwrite As MSForms.CheckBox
Private txtFolder As MSForms.TextBox
Private txtSuffix As MSForms.TextBox
Private txtOut As MSForms.TextBox
Private chkSub As MSForms.CheckBox
Private chkWord As MSForms.CheckBox
Private chkExcel As MSForms.CheckBox
Private chkPpt As MSForms.CheckBox
Private optSuffix As MSForms.OptionButton
Private optFolder As MSForms.OptionButton
Private cboDir As MSForms.ComboBox
Private lblProgress As MSForms.Label
Private lblBar As MSForms.Label
Private lstLog As MSForms.ListBox

Private mRunning As Boolean
Private mCancel As Boolean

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

Public Property Get CancelRequested() As Boolean
    DoEvents
    CancelRequested = mCancel
End Property

Public Sub BatchProgress(ByVal i As Long, ByVal total As Long, ByVal text As String)
    lblProgress.Caption = LF("batch_progress", i, total) & "  " & Fso().GetFileName(text)
    If total > 0 Then lblBar.Width = 504 * (i - 1) / total
    DoEvents
End Sub

Public Sub BatchLog(ByVal text As String)
    lstLog.AddItem text
    lstLog.ListIndex = lstLog.ListCount - 1
    DoEvents
End Sub

Private Sub UserForm_Initialize()
    Dim back As MSForms.Label
    Me.Caption = YA_PRODUCT & " - " & L("rb_btnBatch")
    Me.Width = 528
    Me.Height = 476

    AddC "Forms.Label.1", "lblFolder", 6, 8, 500, 14, L("batch_folder")
    Set txtFolder = AddC("Forms.TextBox.1", "txtFolder", 6, 24, 410, 20)
    txtFolder.Text = CfgGet("Batch", "LastFolder", "")
    Set btnBrowse = AddC("Forms.CommandButton.1", "btnBrowse", 422, 23, 88, 22, L("btn_browse"))

    Set chkSub = AddC("Forms.CheckBox.1", "chkSub", 6, 52, 250, 18, L("batch_subfolders"))
    chkSub.Value = CfgBool("Batch", "IncludeSubfolders", True)
    Set chkWord = AddC("Forms.CheckBox.1", "chkWord", 6, 72, 250, 18, L("batch_word"))
    chkWord.Value = CfgBool("Batch", "IncludeWord", True)
    Set chkExcel = AddC("Forms.CheckBox.1", "chkExcel", 6, 92, 250, 18, L("batch_excel"))
    chkExcel.Value = CfgBool("Batch", "IncludeExcel", True)
    Set chkPpt = AddC("Forms.CheckBox.1", "chkPpt", 6, 112, 250, 18, L("batch_ppt"))
    chkPpt.Value = CfgBool("Batch", "IncludePowerPoint", True)

    AddC "Forms.Label.1", "lblDir", 270, 52, 240, 14, L("set_direction")
    Set cboDir = AddC("Forms.ComboBox.1", "cboDir", 270, 68, 240, 20)
    cboDir.Style = 2
    cboDir.AddItem DirName(1): cboDir.AddItem DirName(2): cboDir.AddItem DirName(3): cboDir.AddItem DirName(4)
    cboDir.ListIndex = CurrentDirection() - 1

    Set optSuffix = AddC("Forms.OptionButton.1", "optSuffix", 6, 138, 150, 18, L("batch_opt_suffix"))
    optSuffix.GroupName = "out"
    Set txtSuffix = AddC("Forms.TextBox.1", "txtSuffix", 160, 137, 100, 20)
    txtSuffix.Text = CfgGet("Batch", "Suffix", "_yangi")
    Set optFolder = AddC("Forms.OptionButton.1", "optFolder", 6, 162, 150, 18, L("batch_opt_folder"))
    optFolder.GroupName = "out"
    Set txtOut = AddC("Forms.TextBox.1", "txtOut", 160, 161, 256, 20)
    txtOut.Text = CfgGet("Batch", "OutputFolder", "")
    Set btnBrowseOut = AddC("Forms.CommandButton.1", "btnBrowseOut", 422, 160, 88, 22, L("btn_browse"))
    If LCase$(CfgGet("Batch", "OutputMode", "suffix")) = "folder" Then optFolder.Value = True Else optSuffix.Value = True

    Set chkOverwrite = AddC("Forms.CheckBox.1", "chkOverwrite", 6, 188, 504, 18, L("batch_overwrite"))
    chkOverwrite.Value = False

    Set lblProgress = AddC("Forms.Label.1", "lblProgress", 6, 214, 504, 14, "")
    Set back = AddC("Forms.Label.1", "lblBarBack", 6, 232, 504, 12)
    back.BackColor = &HE0E0E0
    back.SpecialEffect = 2      ' fmSpecialEffectSunken
    Set lblBar = AddC("Forms.Label.1", "lblBar", 6, 232, 0, 12)
    lblBar.BackColor = &HC07000
    Set lstLog = AddC("Forms.ListBox.1", "lstLog", 6, 252, 504, 150)

    Set btnStart = AddC("Forms.CommandButton.1", "btnStart", 310, 412, 96, 24, L("batch_start"))
    btnStart.Default = True
    Set btnCancel = AddC("Forms.CommandButton.1", "btnCancel", 414, 412, 96, 24, L("btn_close"))
End Sub

Private Sub btnBrowse_Click()
    Dim p As String
    p = PickFolder(L("batch_folder"), txtFolder.Text)
    If Len(p) > 0 Then txtFolder.Text = p
End Sub

Private Sub btnBrowseOut_Click()
    Dim p As String
    p = PickFolder(L("batch_opt_folder"), txtOut.Text)
    If Len(p) > 0 Then
        txtOut.Text = p
        optFolder.Value = True
    End If
End Sub

Private Sub chkOverwrite_Click()
    If chkOverwrite.Value Then
        If MsgBox(L("batch_overwrite_warn"), vbExclamation + vbYesNo + vbDefaultButton2, YA_PRODUCT) <> vbYes Then
            chkOverwrite.Value = False
        End If
    End If
End Sub

Private Sub SetInputsEnabled(ByVal en As Boolean)
    txtFolder.Enabled = en: btnBrowse.Enabled = en: chkSub.Enabled = en
    chkWord.Enabled = en: chkExcel.Enabled = en: chkPpt.Enabled = en: cboDir.Enabled = en
    optSuffix.Enabled = en: optFolder.Enabled = en: txtSuffix.Enabled = en
    txtOut.Enabled = en: btnBrowseOut.Enabled = en: chkOverwrite.Enabled = en
    btnStart.Enabled = en
End Sub

Private Sub btnStart_Click()
    Dim folder As String, outMode As String, okCount As Long
    folder = Trim$(txtFolder.Text)
    If Len(folder) = 0 Or Not FolderExists(folder) Then
        MsgBox L("batch_badfolder"), vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    If optFolder.Value And Len(Trim$(txtOut.Text)) = 0 Then
        MsgBox L("batch_badout"), vbExclamation, YA_PRODUCT
        Exit Sub
    End If
    If Not chkWord.Value And Not chkExcel.Value And Not chkPpt.Value Then Exit Sub
    outMode = IIf(optFolder.Value, "folder", "suffix")

    ' remember choices
    CfgSet "Batch", "LastFolder", folder
    CfgSet "Batch", "IncludeSubfolders", IIf(chkSub.Value, "1", "0")
    CfgSet "Batch", "IncludeWord", IIf(chkWord.Value, "1", "0")
    CfgSet "Batch", "IncludeExcel", IIf(chkExcel.Value, "1", "0")
    CfgSet "Batch", "IncludePowerPoint", IIf(chkPpt.Value, "1", "0")
    CfgSet "Batch", "OutputMode", outMode
    CfgSet "Batch", "Suffix", Trim$(txtSuffix.Text)
    CfgSet "Batch", "OutputFolder", Trim$(txtOut.Text)
    On Error Resume Next
    Settings_Save
    On Error GoTo 0

    mRunning = True: mCancel = False
    SetInputsEnabled False
    btnCancel.Caption = L("btn_cancel")
    lstLog.Clear
    okCount = Batch_Run(Me, folder, chkSub.Value, chkWord.Value, chkExcel.Value, chkPpt.Value, cboDir.ListIndex + 1, _
                        outMode, Trim$(txtSuffix.Text), Trim$(txtOut.Text), chkOverwrite.Value)
    mRunning = False
    lblBar.Width = 504
    btnCancel.Caption = L("btn_close")
    SetInputsEnabled True
    If MsgBox(Rep_Summary() & vbCrLf & vbCrLf & L("msg_open_report"), vbInformation + vbYesNo, YA_PRODUCT) = vbYes Then
        Host_ShowReport
    End If
End Sub

Private Sub btnCancel_Click()
    If mRunning Then
        mCancel = True
    Else
        Me.Hide
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If mRunning Then
        mCancel = True
        Cancel = True
    End If
End Sub
