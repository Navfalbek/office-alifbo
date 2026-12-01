Attribute VB_Name = "modRibbon"
'==============================================================================
' modRibbon - RibbonX callbacks for the "Yangi alifbo" tab.
' Every label comes from modLang, so the UI language can be switched.
' Host-specific work is delegated to Host_* procedures (modWordMain /
' modExcelMain), which have identical names in both add-ins.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Public gRibbon As IRibbonUI

Public Sub Rb_OnLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
    On Error Resume Next
    EnsureAppData
    Host_Init
End Sub

Public Sub Rb_Invalidate()
    On Error Resume Next
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
End Sub

'------------------------------------------------------------------------------
' Labels / tips
'------------------------------------------------------------------------------
' "rb_<id>_Word" / "rb_<id>_Excel" win over "rb_<id>"
Private Function HostKey(ByVal prefix As String, ByVal id As String) As String
    If Lang_Exists(prefix & id & "_" & Host_Name()) Then
        HostKey = prefix & id & "_" & Host_Name()
    Else
        HostKey = prefix & id
    End If
End Function

Public Sub Rb_GetLabel(control As IRibbonControl, ByRef label)
    label = L(HostKey("rb_", control.ID))
End Sub

Public Sub Rb_GetScreentip(control As IRibbonControl, ByRef screentip)
    screentip = L(HostKey("rb_", control.ID))
End Sub

Public Sub Rb_GetSupertip(control As IRibbonControl, ByRef supertip)
    Dim k As String
    k = HostKey("tip_", control.ID)
    If Lang_Exists(k) Then supertip = L(k) Else supertip = ""
End Sub

'------------------------------------------------------------------------------
' Buttons
'------------------------------------------------------------------------------
Public Sub Rb_OnAction(control As IRibbonControl)
    On Error GoTo EH
    Select Case control.ID
        Case "btnConvertSel": Host_ConvertSelection
        Case "btnConvertAll": Host_ConvertAll
        Case "btnBatch": Batch_Show
        Case "btnCheck": Host_Check
        Case "btnReview": Host_Review
        Case "btnFixLook": Host_FixLookalikes
        Case "btnPreview": Host_Preview
        Case "btnNormalize": Host_NormalizeApostrophes
        Case "btnReport": Host_ShowReport
        Case "btnRemoveHl": Host_RemoveHighlights
        Case "btnUndo": Host_UndoLast
        Case "btnSettings": ShowSettings
        Case "btnExceptions": OpenInNotepad ExceptionsPath()
        Case "btnMapping": OpenInNotepad MappingPath()
        Case "btnAbout": ShowAbout
    End Select
    Exit Sub
EH:
    MsgBox L("msg_error") & vbCrLf & Err.Description, vbExclamation, YA_PRODUCT
End Sub

Public Sub ShowSettings()
    Dim f As frmSettings
    Set f = New frmSettings
    f.Show
    Unload f
    Rb_Invalidate
End Sub

Public Sub ShowAbout()
    MsgBox YA_PRODUCT & " " & YA_VERSION & vbCrLf & vbCrLf & L("about_text") & vbCrLf & vbCrLf & _
           L("about_files") & vbCrLf & AppDataDir(), vbInformation, L("rb_btnAbout")
End Sub

'------------------------------------------------------------------------------
' Direction drop-down
'------------------------------------------------------------------------------
Public Sub Rb_DirCount(control As IRibbonControl, ByRef count)
    count = YA_DIR_MAX
End Sub

Public Sub Rb_DirLabel(control As IRibbonControl, index As Integer, ByRef label)
    label = DirName(index + 1)
End Sub

Public Sub Rb_DirID(control As IRibbonControl, index As Integer, ByRef id)
    id = "dir" & CStr(index + 1)
End Sub

Public Sub Rb_DirSelected(control As IRibbonControl, ByRef index)
    index = CurrentDirection() - 1
End Sub

Public Sub Rb_DirAction(control As IRibbonControl, selectedId As String, selectedIndex As Integer)
    SetCurrentDirection selectedIndex + 1
End Sub

'------------------------------------------------------------------------------
' UI language drop-down
'------------------------------------------------------------------------------
Public Sub Rb_LangCount(control As IRibbonControl, ByRef count)
    count = 3
End Sub

Public Sub Rb_LangLabel(control As IRibbonControl, index As Integer, ByRef label)
    label = L("lang_name_" & Choose(index + 1, "uz", "ru", "en"))
End Sub

Public Sub Rb_LangID(control As IRibbonControl, index As Integer, ByRef id)
    id = "lang_" & Choose(index + 1, "uz", "ru", "en")
End Sub

Public Sub Rb_LangSelected(control As IRibbonControl, ByRef index)
    Select Case Lang_Code()
        Case "ru": index = 1
        Case "en": index = 2
        Case Else: index = 0
    End Select
End Sub

Public Sub Rb_LangAction(control As IRibbonControl, selectedId As String, selectedIndex As Integer)
    Lang_Set Choose(selectedIndex + 1, "uz", "ru", "en")
    If gRibbon Is Nothing Then
        MsgBox L("msg_restart_lang"), vbInformation, YA_PRODUCT
    Else
        Rb_Invalidate
    End If
End Sub

'------------------------------------------------------------------------------
' "Convert with Track Changes" toggle (Word only)
'------------------------------------------------------------------------------
Public Sub Rb_TrackPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = CfgBool("Word", "TrackChanges", False)
End Sub

Public Sub Rb_TrackAction(control As IRibbonControl, pressed As Boolean)
    CfgSet "Word", "TrackChanges", IIf(pressed, "1", "0")
    On Error Resume Next
    Settings_Save
End Sub
