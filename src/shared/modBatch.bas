Attribute VB_Name = "modBatch"
'==============================================================================
' modBatch - "Batch convert folder" for .docx/.doc/.docm and .xlsx/.xls/.xlsm.
'
' Files of the host's own type are converted in this Office instance. Files
' of the other type are converted by starting the other Office application
' in the background and calling the other add-in's YA_API_BatchConvertFile.
'
' Originals are never overwritten unless the user explicitly chooses it
' (and then a backup is made first when Backup.BatchBackup = 1).
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private mXl As Object
Private mWd As Object

Public Sub Batch_Show()
    Dim f As frmBatch
    Set f = New frmBatch
    f.Show
    Unload f
End Sub

Public Function IsWordExt(ByVal ext As String) As Boolean
    Select Case LCase$(ext)
        Case "docx", "doc", "docm": IsWordExt = True
    End Select
End Function

Public Function IsExcelExt(ByVal ext As String) As Boolean
    Select Case LCase$(ext)
        Case "xlsx", "xls", "xlsm": IsExcelExt = True
    End Select
End Function

' Runs the batch. frm must expose CancelRequested, BatchProgress, BatchLog.
' Returns the number of files converted successfully.
Public Function Batch_Run(ByVal frm As Object, ByVal folder As String, ByVal subfolders As Boolean, _
                          ByVal incWord As Boolean, ByVal incExcel As Boolean, ByVal dirn As Long, _
                          ByVal outMode As String, ByVal suffix As String, ByVal outFolder As String, _
                          ByVal overwrite As Boolean) As Long
    Dim files As Collection, f As Variant, i As Long, total As Long, outPath As String
    Dim res As String, parts() As String, ext As String, okCount As Long, msg As String, bak As String

    Set files = New Collection
    CollectFiles folder, subfolders, incWord, incExcel, outMode, suffix, outFolder, files
    total = files.Count
    Rep_Begin L("rep_batch_title"), folder, dirn
    If total = 0 Then
        frm.BatchLog L("batch_nofiles")
        Rep_AddNote L("batch_nofiles")
        Exit Function
    End If

    For Each f In files
        i = i + 1
        DoEvents
        If frm.CancelRequested Then
            Rep_AddNote L("batch_cancelled")
            frm.BatchLog L("batch_cancelled")
            Exit For
        End If
        frm.BatchProgress i, total, CStr(f)
        ext = Fso().GetExtensionName(f)
        outPath = OutputPathFor(CStr(f), folder, outMode, suffix, outFolder, overwrite)
        res = ""
        If overwrite And CfgBool("Backup", "BatchBackup", True) Then
            On Error Resume Next
            bak = BackupPathFor(CStr(f), "")
            Fso().CopyFile CStr(f), bak, True
            If Err.Number <> 0 Then res = "ERR|0|0|" & L("msg_backup_failed") & " " & Err.Description
            On Error GoTo 0
        End If
        If Len(res) = 0 Then
            If IsWordExt(ext) Then
                If Host_Name() = "Word" Then res = Host_BatchConvertFile(CStr(f), outPath, dirn) Else res = CrossApp_Convert("Word", CStr(f), outPath, dirn)
            Else
                If Host_Name() = "Excel" Then res = Host_BatchConvertFile(CStr(f), outPath, dirn) Else res = CrossApp_Convert("Excel", CStr(f), outPath, dirn)
            End If
        End If
        parts = Split(res & "|||", "|")
        msg = parts(3)
        If parts(0) = "OK" Then
            okCount = okCount + 1
            Rep_AddFile CStr(f), L("batch_ok"), Val(parts(1)), outPath & IIf(Len(msg) > 0, " - " & msg, "")
            frm.BatchLog L("batch_ok") & ": " & Fso().GetFileName(f) & " (" & parts(1) & ")"
        Else
            Rep_AddFile CStr(f), L("batch_err"), 0, msg
            frm.BatchLog L("batch_err") & ": " & Fso().GetFileName(f) & " - " & msg
        End If
    Next f
    CrossApp_Shutdown
    Rep_AddNote LF("batch_summary", okCount, total)
    Batch_Run = okCount
End Function

Private Sub CollectFiles(ByVal folder As String, ByVal subfolders As Boolean, ByVal incWord As Boolean, _
                         ByVal incExcel As Boolean, ByVal outMode As String, ByVal suffix As String, _
                         ByVal outFolder As String, ByVal files As Collection)
    Dim fo As Object, fi As Object, sf As Object, ext As String, base As String
    If Not FolderExists(folder) Then Exit Sub
    If LCase$(outMode) = "folder" And Len(outFolder) > 0 Then
        If StrComp(Fso().GetAbsolutePathName(folder), Fso().GetAbsolutePathName(outFolder), vbTextCompare) = 0 Then Exit Sub
    End If
    Set fo = Fso().GetFolder(folder)
    For Each fi In fo.Files
        ext = LCase$(Fso().GetExtensionName(fi.Name))
        base = Fso().GetBaseName(fi.Name)
        If Left$(fi.Name, 2) = "~$" Then
        ElseIf InStr(1, base, "_backup_", vbTextCompare) > 0 Then
        ElseIf LCase$(outMode) <> "folder" And Len(suffix) > 0 And LCase$(Right$(base, Len(suffix))) = LCase$(suffix) Then
        ElseIf (incWord And IsWordExt(ext)) Or (incExcel And IsExcelExt(ext)) Then
            files.Add fi.Path
        End If
    Next fi
    If subfolders Then
        For Each sf In fo.SubFolders
            CollectFiles sf.Path, True, incWord, incExcel, outMode, suffix, outFolder, files
        Next sf
    End If
End Sub

Private Function OutputPathFor(ByVal f As String, ByVal root As String, ByVal outMode As String, _
                               ByVal suffix As String, ByVal outFolder As String, ByVal overwrite As Boolean) As String
    Dim rel As String, target As String
    If overwrite Then OutputPathFor = f: Exit Function
    If LCase$(outMode) = "folder" And Len(outFolder) > 0 Then
        rel = Mid$(f, Len(Fso().GetAbsolutePathName(root)) + 1)
        If Left$(rel, 1) = "\" Then rel = Mid$(rel, 2)
        target = outFolder & "\" & rel
        EnsureFolder Fso().GetParentFolderName(target)
    Else
        If Len(suffix) = 0 Then suffix = "_yangi"
        target = Fso().GetParentFolderName(f) & "\" & Fso().GetBaseName(f) & suffix & "." & Fso().GetExtensionName(f)
    End If
    OutputPathFor = target
End Function

'------------------------------------------------------------------------------
' The other Office application (started on demand, hidden)
'------------------------------------------------------------------------------
Public Function CrossApp_Convert(ByVal appName As String, ByVal inPath As String, ByVal outPath As String, ByVal dirn As Long) As String
    Dim addin As String
    On Error GoTo EH
    If appName = "Excel" Then
        If mXl Is Nothing Then
            addin = CfgGet("Paths", "ExcelAddin", "")
            If Len(addin) = 0 Then addin = ExpandEnv("%APPDATA%") & "\Microsoft\AddIns\YangiAlifbo.xlam"
            If Not FileExists(addin) Then Err.Raise vbObjectError + 1001, , LF("batch_no_addin", addin)
            Set mXl = CreateObject("Excel.Application")
            mXl.Visible = False
            mXl.DisplayAlerts = False
            mXl.Workbooks.Open addin
        End If
        CrossApp_Convert = mXl.Run("'" & Fso().GetFileName(AddinPathXl()) & "'!modExcelMain.YA_API_BatchConvertFile", inPath, outPath, dirn)
    Else
        If mWd Is Nothing Then
            addin = CfgGet("Paths", "WordAddin", "")
            If Len(addin) = 0 Then addin = ExpandEnv("%APPDATA%") & "\Microsoft\Word\STARTUP\YangiAlifbo.dotm"
            If Not FileExists(addin) Then Err.Raise vbObjectError + 1002, , LF("batch_no_addin", addin)
            Set mWd = CreateObject("Word.Application")
            mWd.Visible = False
            mWd.DisplayAlerts = 0
            mWd.AddIns.Add addin, True
        End If
        ' Word's Run accepts "Module.Macro" (not "Project.Module.Macro")
        CrossApp_Convert = mWd.Run("modWordMain.YA_API_BatchConvertFile", inPath, outPath, dirn)
    End If
    Exit Function
EH:
    CrossApp_Convert = "ERR|0|0|" & Err.Description
End Function

Private Function AddinPathXl() As String
    AddinPathXl = CfgGet("Paths", "ExcelAddin", "")
    If Len(AddinPathXl) = 0 Then AddinPathXl = ExpandEnv("%APPDATA%") & "\Microsoft\AddIns\YangiAlifbo.xlam"
End Function

Public Sub CrossApp_Shutdown()
    On Error Resume Next
    If Not mXl Is Nothing Then
        mXl.DisplayAlerts = False
        mXl.Quit
        Set mXl = Nothing
    End If
    If Not mWd Is Nothing Then
        mWd.Quit 0
        Set mWd = Nothing
    End If
End Sub
