'==============================================================================
' frmSettings - all options, saved to %APPDATA%\YangiAlifbo\settings.ini
' Controls are created at run time (no .frx binary needed; source = text).
' Shared form: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private WithEvents btnOK As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private WithEvents btnFolder As MSForms.CommandButton
Private WithEvents btnMapping As MSForms.CommandButton
Private WithEvents btnExceptions As MSForms.CommandButton
Private WithEvents btnReload As MSForms.CommandButton
Private WithEvents btnBrowseBackup As MSForms.CommandButton

Private mp As MSForms.MultiPage
Private mChecks As Collection
Private cboLang As MSForms.ComboBox
Private cboDir As MSForms.ComboBox
Private cboAmbig As MSForms.ComboBox
Private cboRus As MSForms.ComboBox
Private cboTutuq As MSForms.ComboBox
Private cboOldMod As MSForms.ComboBox
Private txtBackup As MSForms.TextBox
Private mTutuqCodes As Variant
Private mModCodes As Variant

Private Function AddC(ByVal parent As Object, ByVal progId As String, ByVal nm As String, _
                      ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = parent.Add(progId, nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    On Error Resume Next
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    Set AddC = c
End Function

Private Function AddLabel(ByVal parent As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                          ByVal w As Single, ByVal cap As String) As MSForms.Label
    Dim c As MSForms.Label
    Set c = AddC(parent, "Forms.Label.1", nm, l, t + 2, w, 16)
    c.Caption = cap
    Set AddLabel = c
End Function

Private Function AddCombo(ByVal parent As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                          ByVal w As Single, ByVal items As Variant, ByVal sel As Long) As MSForms.ComboBox
    Dim c As MSForms.ComboBox, v As Variant
    Set c = AddC(parent, "Forms.ComboBox.1", nm, l, t, w, 18)
    c.Style = 2                 ' fmStyleDropDownList
    For Each v In items
        c.AddItem CStr(v)
    Next v
    If sel >= 0 And sel < c.ListCount Then c.ListIndex = sel
    Set AddCombo = c
End Function

Private Sub AddCheck(ByVal page As Object, ByVal section As String, ByVal key As String, _
                     ByVal capKey As String, ByVal t As Single, ByVal def As Boolean)
    Dim c As MSForms.CheckBox
    Set c = AddC(page.Controls, "Forms.CheckBox.1", "chk_" & section & "_" & key, 10, t, 430, 18)
    c.Caption = L(capKey)
    c.Value = CfgBool(section, key, def)
    c.Tag = section & "|" & key
    mChecks.Add c
End Sub

Private Function IndexOf(ByVal arr As Variant, ByVal v As String) As Long
    Dim i As Long
    IndexOf = -1
    For i = LBound(arr) To UBound(arr)
        If LCase$(CStr(arr(i))) = LCase$(v) Then IndexOf = i - LBound(arr): Exit Function
    Next i
End Function

Private Sub UserForm_Initialize()
    Dim pg As Object, y As Single, i As Long, cur As String, items() As String, sel As Long

    Set mChecks = New Collection
    Me.Caption = YA_PRODUCT & " - " & L("rb_btnSettings")
    Me.Width = 480
    Me.Height = 462
    On Error Resume Next
    Me.Font.Name = "Segoe UI"
    On Error GoTo 0

    Set mp = AddC(Me.Controls, "Forms.MultiPage.1", "mp", 6, 6, 462, 366)
    Do While mp.Pages.Count < 5
        mp.Pages.Add
    Loop
    mp.Pages(0).Caption = L("set_page_general")
    mp.Pages(1).Caption = L("set_page_word")
    mp.Pages(2).Caption = L("set_page_excel")
    mp.Pages(3).Caption = L("set_page_ppt")
    mp.Pages(4).Caption = L("set_page_backup")

    '---------------- General
    Set pg = mp.Pages(0)
    y = 8
    AddLabel pg.Controls, "lblLang", 10, y, 150, L("set_uilang")
    Set cboLang = AddCombo(pg.Controls, "cboLang", 170, y, 270, _
        Array(L("lang_name_uz"), L("lang_name_ru"), L("lang_name_en")), IndexOf(Array("uz", "ru", "en"), Lang_Code()))
    y = y + 24
    AddLabel pg.Controls, "lblDir", 10, y, 150, L("set_direction")
    Set cboDir = AddCombo(pg.Controls, "cboDir", 170, y, 270, Array(DirName(1), DirName(2), DirName(3), DirName(4)), CurrentDirection() - 1)
    y = y + 24
    AddLabel pg.Controls, "lblAmbig", 10, y, 150, L("set_ambig")
    Set cboAmbig = AddCombo(pg.Controls, "cboAmbig", 170, y, 270, Array(L("opt_skip"), L("opt_convert")), _
        IndexOf(Array("skip", "convert"), CfgGet("Convert", "AmbiguousAction", "skip")))
    y = y + 24
    AddLabel pg.Controls, "lblRus", 10, y, 150, L("set_russian")
    Set cboRus = AddCombo(pg.Controls, "cboRus", 170, y, 270, Array(L("opt_skip"), L("opt_convert"), L("opt_ask")), _
        IndexOf(Array("skip", "convert", "ask"), CfgGet("Convert", "RussianAction", "skip")))
    y = y + 24
    mTutuqCodes = Array(&H2BC, &H2019, &H27, &H2BB)
    AddLabel pg.Controls, "lblTutuq", 10, y, 150, L("set_tutuq")
    Set cboTutuq = AddCombo(pg.Controls, "cboTutuq", 170, y, 270, CharItems(mTutuqCodes), _
        CodeIndex(mTutuqCodes, CfgChar("Convert", "TutuqChar", &H2BC)))
    y = y + 24
    mModCodes = Array(&H2BB, &H2018, &H27, &H2019)
    AddLabel pg.Controls, "lblOldMod", 10, y, 150, L("set_oldmod")
    Set cboOldMod = AddCombo(pg.Controls, "cboOldMod", 170, y, 270, CharItems(mModCodes), _
        CodeIndex(mModCodes, CfgChar("Convert", "OldModifierChar", &H2BB)))
    y = y + 30
    AddCheck pg, "Convert", "SkipCodes", "set_skipcodes", y, True: y = y + 20
    AddCheck pg, "Convert", "SkipForeign", "set_skipforeign", y, True: y = y + 20
    AddCheck pg, "Convert", "SkipLanguageTagged", "set_skiplangtag", y, True: y = y + 20
    AddCheck pg, "Convert", "LanguageTagOverride", "set_langoverride", y, True: y = y + 20
    AddCheck pg, "Convert", "NormalizeTutuq", "set_normtutuq", y, False: y = y + 20
    AddCheck pg, "Convert", "OfferReview", "set_offerreview", y, True: y = y + 20
    AddCheck pg, "Convert", "ShowReport", "set_showreport", y, False: y = y + 20

    '---------------- Word
    Set pg = mp.Pages(1)
    y = 8
    AddCheck pg, "Word", "ConvertComments", "set_w_comments", y, True: y = y + 20
    AddCheck pg, "Word", "ConvertHeadersFooters", "set_w_headers", y, True: y = y + 20
    AddCheck pg, "Word", "ConvertFootnotes", "set_w_footnotes", y, True: y = y + 20
    AddCheck pg, "Word", "ConvertTextBoxes", "set_w_textboxes", y, True: y = y + 20
    AddCheck pg, "Word", "ConvertDocProperties", "set_w_docprops", y, False: y = y + 20
    AddCheck pg, "Word", "TrackChanges", "set_w_track", y, False: y = y + 20
    AddCheck pg, "Word", "VerifyAfterConvert", "set_verify", y, True: y = y + 20
    AddCheck pg, "Word", "BackupInteractive", "set_w_backup", y, False: y = y + 20

    '---------------- Excel
    Set pg = mp.Pages(2)
    y = 8
    AddCheck pg, "Excel", "ConvertSheetNames", "set_x_sheetnames", y, False: y = y + 20
    AddCheck pg, "Excel", "ConvertComments", "set_x_comments", y, True: y = y + 20
    AddCheck pg, "Excel", "ConvertShapes", "set_x_shapes", y, True: y = y + 20
    AddCheck pg, "Excel", "ConvertCharts", "set_x_charts", y, True: y = y + 20
    AddCheck pg, "Excel", "ConvertHeadersFooters", "set_x_headers", y, True: y = y + 20
    AddCheck pg, "Excel", "ConvertValidation", "set_x_validation", y, True: y = y + 20
    AddCheck pg, "Excel", "ConvertTableHeaders", "set_x_tableheaders", y, False: y = y + 20
    AddCheck pg, "Excel", "VerifyAfterConvert", "set_verify", y, True: y = y + 20
    AddLabel pg.Controls, "lblXNote", 10, y + 6, 430, L("set_x_note")

    '---------------- PowerPoint
    Set pg = mp.Pages(3)
    y = 8
    AddCheck pg, "PowerPoint", "ConvertNotes", "set_p_notes", y, True: y = y + 20
    AddCheck pg, "PowerPoint", "ConvertMasters", "set_p_masters", y, True: y = y + 20
    AddCheck pg, "PowerPoint", "ConvertSmartArt", "set_p_smartart", y, True: y = y + 20
    AddCheck pg, "PowerPoint", "ConvertCharts", "set_p_charts", y, True: y = y + 20
    AddCheck pg, "PowerPoint", "VerifyAfterConvert", "set_verify", y, True: y = y + 20
    With AddLabel(pg.Controls, "lblPNote", 10, y + 6, 430, L("set_p_note"))
        .Height = 40
        .WordWrap = True
    End With

    '---------------- Backup
    Set pg = mp.Pages(4)
    y = 8
    AddLabel pg.Controls, "lblBackup", 10, y, 430, L("set_backupfolder")
    y = y + 20
    Set txtBackup = AddC(pg.Controls, "Forms.TextBox.1", "txtBackup", 10, y, 330, 20)
    txtBackup.Text = CfgGet("Backup", "Folder", "")
    Set btnBrowseBackup = AddC(pg.Controls, "Forms.CommandButton.1", "btnBrowseBackup", 346, y - 1, 94, 22)
    btnBrowseBackup.Caption = L("btn_browse")
    y = y + 30
    AddCheck pg, "Backup", "BatchBackup", "set_batchbackup", y, True: y = y + 26
    With AddLabel(pg.Controls, "lblBackupNote", 10, y, 430, L("set_backup_note"))
        .Height = 60
        .WordWrap = True
    End With

    '---------------- buttons
    Set btnFolder = AddC(Me.Controls, "Forms.CommandButton.1", "btnFolder", 6, 380, 112, 24)
    btnFolder.Caption = L("btn_openfolder")
    Set btnMapping = AddC(Me.Controls, "Forms.CommandButton.1", "btnMapping", 122, 380, 112, 24)
    btnMapping.Caption = L("rb_btnMapping")
    Set btnExceptions = AddC(Me.Controls, "Forms.CommandButton.1", "btnExceptions", 238, 380, 112, 24)
    btnExceptions.Caption = L("rb_btnExceptions")
    Set btnReload = AddC(Me.Controls, "Forms.CommandButton.1", "btnReload", 354, 380, 112, 24)
    btnReload.Caption = L("btn_reload")
    Set btnOK = AddC(Me.Controls, "Forms.CommandButton.1", "btnOK", 270, 410, 96, 24)
    btnOK.Caption = L("btn_ok")
    btnOK.Default = True
    Set btnCancel = AddC(Me.Controls, "Forms.CommandButton.1", "btnCancel", 370, 410, 96, 24)
    btnCancel.Caption = L("btn_cancel")
    btnCancel.Cancel = True
End Sub

Private Function CharItems(ByVal codes As Variant) As Variant
    Dim r() As String, i As Long
    ReDim r(0 To UBound(codes) - LBound(codes))
    For i = LBound(codes) To UBound(codes)
        r(i - LBound(codes)) = ChrW(codes(i)) & "   " & UName(ChrW(codes(i)))
    Next i
    CharItems = r
End Function

Private Function CodeIndex(ByVal codes As Variant, ByVal ch As String) As Long
    Dim i As Long
    CodeIndex = 0
    For i = LBound(codes) To UBound(codes)
        If ChrW(codes(i)) = ch Then CodeIndex = i - LBound(codes): Exit Function
    Next i
End Function

Private Sub btnOK_Click()
    Dim c As Variant, p() As String
    For Each c In mChecks
        p = Split(c.Tag, "|")
        CfgSet p(0), p(1), IIf(c.Value, "1", "0")
    Next c
    If cboLang.ListIndex >= 0 Then CfgSet "General", "UILanguage", Choose(cboLang.ListIndex + 1, "uz", "ru", "en")
    If cboDir.ListIndex >= 0 Then CfgSet "General", "Direction", CStr(cboDir.ListIndex + 1)
    If cboAmbig.ListIndex >= 0 Then CfgSet "Convert", "AmbiguousAction", Choose(cboAmbig.ListIndex + 1, "skip", "convert")
    If cboRus.ListIndex >= 0 Then CfgSet "Convert", "RussianAction", Choose(cboRus.ListIndex + 1, "skip", "convert", "ask")
    If cboTutuq.ListIndex >= 0 Then CfgSet "Convert", "TutuqChar", EscU(ChrW(mTutuqCodes(cboTutuq.ListIndex)))
    If cboOldMod.ListIndex >= 0 Then CfgSet "Convert", "OldModifierChar", EscU(ChrW(mModCodes(cboOldMod.ListIndex)))
    CfgSet "Backup", "Folder", Trim$(txtBackup.Text)
    On Error GoTo EH
    Settings_Save
    Lang_Reset
    Engine_Reset
    Me.Hide
    Exit Sub
EH:
    MsgBox L("msg_error") & vbCrLf & Err.Description, vbExclamation, YA_PRODUCT
End Sub

Private Sub btnCancel_Click()
    Me.Hide
End Sub

Private Sub btnFolder_Click()
    OpenFolder AppDataDir()
End Sub

Private Sub btnMapping_Click()
    OpenInNotepad MappingPath()
End Sub

Private Sub btnExceptions_Click()
    OpenInNotepad ExceptionsPath()
End Sub

Private Sub btnReload_Click()
    Settings_Reload
    MsgBox L("msg_reloaded"), vbInformation, YA_PRODUCT
End Sub

Private Sub btnBrowseBackup_Click()
    Dim p As String
    p = PickFolder(L("set_backupfolder"), txtBackup.Text)
    If Len(p) > 0 Then txtBackup.Text = p
End Sub
