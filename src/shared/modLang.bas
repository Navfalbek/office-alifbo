Attribute VB_Name = "modLang"
'==============================================================================
' modLang - user interface strings in Uzbek (new Latin), Russian and English.
'
' The strings live in src/shared/lang.tsv (UTF-8). tools/gen-embedded.ps1
' turns that file into modEmbedded.LangData_Fill with \uXXXX escapes, so the
' VBA source stays pure ASCII.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Private mRaw As Object      ' key -> "en<TAB>ru<TAB>uz" (escaped)
Private mCache As Object    ' "ui|key" -> decoded text
Private mUi As Long         ' 0 = en, 1 = ru, 2 = uz
Private mUiLoaded As Boolean

Public Sub Lang_Reset()
    mUiLoaded = False
    Set mCache = Nothing
End Sub

Private Sub EnsureLang()
    If mRaw Is Nothing Then
        Set mRaw = CreateObject("Scripting.Dictionary")
        mRaw.CompareMode = 1
        LangData_Fill mRaw
    End If
    If mCache Is Nothing Then
        Set mCache = CreateObject("Scripting.Dictionary")
        mCache.CompareMode = 1
    End If
    If Not mUiLoaded Then
        Select Case LCase$(CfgGet("General", "UILanguage", "uz"))
            Case "en": mUi = 0
            Case "ru": mUi = 1
            Case Else: mUi = 2
        End Select
        mUiLoaded = True
    End If
End Sub

' UI language code: "uz", "ru", "en"
Public Function Lang_Code() As String
    EnsureLang
    Lang_Code = Choose(mUi + 1, "en", "ru", "uz")
End Function

Public Sub Lang_Set(ByVal code As String)
    CfgSet "General", "UILanguage", LCase$(code)
    On Error Resume Next
    Settings_Save
    On Error GoTo 0
    Lang_Reset
End Sub

Public Function Lang_Exists(ByVal key As String) As Boolean
    EnsureLang
    Lang_Exists = mRaw.Exists(key)
End Function

' Text for key in the current UI language (English, then key as fallback).
Public Function L(ByVal key As String) As String
    Dim parts() As String, t As String, ck As String
    EnsureLang
    ck = CStr(mUi) & "|" & key
    If mCache.Exists(ck) Then L = mCache(ck): Exit Function
    If mRaw.Exists(key) Then
        parts = Split(mRaw(key), vbTab)
        If UBound(parts) >= mUi Then t = parts(mUi)
        If Len(t) = 0 Then t = parts(0)
        t = Unesc(t)
        t = Replace(t, "\n", vbCrLf)
    Else
        t = key
    End If
    mCache(ck) = t
    L = t
End Function

' L() with {0}, {1}, ... placeholders.
Public Function LF(ByVal key As String, ParamArray args() As Variant) As String
    Dim t As String, i As Long
    t = L(key)
    For i = LBound(args) To UBound(args)
        t = Replace(t, "{" & CStr(i - LBound(args)) & "}", CStr(args(i)))
    Next i
    LF = t
End Function

Public Function DirName(ByVal d As Long) As String
    Select Case d
        Case 2: DirName = L("dir2")
        Case 3: DirName = L("dir3")
        Case 4: DirName = L("dir4")
        Case Else: DirName = L("dir1")
    End Select
End Function

' Human readable name of a rule id or skip reason.
Public Function RuleName(ByVal rule As String) As String
    Dim k As String
    If Len(rule) = 0 Then RuleName = "": Exit Function
    k = "rule_" & Replace(Replace(rule, ":", "_"), "'", "")
    If Left$(rule, 4) = "C2N:" Then
        RuleName = LF("rule_C2N", Mid$(rule, 5))
    ElseIf Left$(rule, 4) = "N2O:" Then
        RuleName = LF("rule_N2O", Mid$(rule, 5))
    ElseIf Left$(rule, 4) = "N2C:" Then
        RuleName = LF("rule_N2C", Mid$(rule, 5))
    ElseIf Lang_Exists(k) Then
        RuleName = L(k)
    Else
        RuleName = rule
    End If
End Function
