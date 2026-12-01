Attribute VB_Name = "modResults"
'==============================================================================
' modResults - display data for the Check results form and the Review form.
' The host keeps its own "where" handles (Word: Range objects, Excel:
' sheet/address) under the same index.
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

Public Const RES_MAX As Long = 5000          ' max findings kept with locations

' ---- Check findings
Public gResN As Long
Public gResRule() As String
Public gResOld() As String
Public gResNew() As String
Public gResWord() As String
Public gResWhere() As String
Public gResFixable() As Boolean
Public gResReason() As String
Public gResTotal As Long                     ' including those beyond RES_MAX

' ---- Review items (one per ambiguous word occurrence / Russian paragraph)
Public gRevN As Long
Public gRevWord() As String
Public gRevNew() As String
Public gRevReason() As String
Public gRevWhere() As String
Public gRevKey() As String                   ' normalised word, for "... all"
Public gRevStatus() As Long                  ' 0 pending, 1 converted, 2 skipped
Public gRevChanges() As Long                 ' number of underlying changes

Public Sub Res_Clear()
    gResN = 0: gResTotal = 0
    ReDim gResRule(1 To 16): ReDim gResOld(1 To 16): ReDim gResNew(1 To 16)
    ReDim gResWord(1 To 16): ReDim gResWhere(1 To 16): ReDim gResFixable(1 To 16)
    ReDim gResReason(1 To 16)
End Sub

' Returns the new index, or 0 when the list is full.
Public Function Res_Add(ByRef c As YAChange, ByVal where As String) As Long
    gResTotal = gResTotal + 1
    If gResN >= RES_MAX Then Exit Function
    If gResN = 0 Then Res_Clear
    If gResN >= UBound(gResRule) Then
        ReDim Preserve gResRule(1 To gResN * 2): ReDim Preserve gResOld(1 To gResN * 2)
        ReDim Preserve gResNew(1 To gResN * 2): ReDim Preserve gResWord(1 To gResN * 2)
        ReDim Preserve gResWhere(1 To gResN * 2): ReDim Preserve gResFixable(1 To gResN * 2)
        ReDim Preserve gResReason(1 To gResN * 2)
    End If
    gResN = gResN + 1
    gResRule(gResN) = c.RuleId
    gResOld(gResN) = c.OldText
    gResNew(gResN) = c.NewText
    gResWord(gResN) = c.WordText
    gResWhere(gResN) = where
    gResFixable(gResN) = c.Fixable
    gResReason(gResN) = c.Reason
    Res_Add = gResN
End Function

Public Sub Rev_Clear()
    gRevN = 0
    ReDim gRevWord(1 To 16): ReDim gRevNew(1 To 16): ReDim gRevReason(1 To 16)
    ReDim gRevWhere(1 To 16): ReDim gRevKey(1 To 16): ReDim gRevStatus(1 To 16)
    ReDim gRevChanges(1 To 16)
End Sub

Public Function Rev_Add(ByVal word As String, ByVal newWord As String, ByVal reason As String, ByVal where As String) As Long
    If gRevN = 0 Then Rev_Clear
    If gRevN >= RES_MAX Then Exit Function
    If gRevN >= UBound(gRevWord) Then
        ReDim Preserve gRevWord(1 To gRevN * 2): ReDim Preserve gRevNew(1 To gRevN * 2)
        ReDim Preserve gRevReason(1 To gRevN * 2): ReDim Preserve gRevWhere(1 To gRevN * 2)
        ReDim Preserve gRevKey(1 To gRevN * 2): ReDim Preserve gRevStatus(1 To gRevN * 2)
        ReDim Preserve gRevChanges(1 To gRevN * 2)
    End If
    gRevN = gRevN + 1
    gRevWord(gRevN) = word
    gRevNew(gRevN) = newWord
    gRevReason(gRevN) = reason
    gRevWhere(gRevN) = where
    gRevKey(gRevN) = Engine_NormWord(word)
    gRevStatus(gRevN) = 0
    gRevChanges(gRevN) = 0
    Rev_Add = gRevN
End Function

' Apostrophe findings are only kept for a role (modifier / tutuq) that is used
' inconsistently in the document. Compacts the arrays and returns the list of
' kept old indices (so the host can compact its locations), or Empty.
Public Function Res_CompactApos() As Variant
    Dim keepMod As Boolean, keepTut As Boolean, i As Long, m As Long, keep() As Long, removed As Boolean
    If gResN = 0 Then Exit Function
    keepMod = Engine_AposInconsistent("MOD")
    keepTut = Engine_AposInconsistent("TUTUQ")
    ReDim keep(1 To gResN)
    For i = 1 To gResN
        If gResRule(i) = "CHK:APOS" And ((gResReason(i) = "MOD" And Not keepMod) Or (gResReason(i) = "TUTUQ" And Not keepTut)) Then
            removed = True
        Else
            m = m + 1
            keep(m) = i
            gResRule(m) = gResRule(i): gResOld(m) = gResOld(i): gResNew(m) = gResNew(i)
            gResWord(m) = gResWord(i): gResWhere(m) = gResWhere(i): gResFixable(m) = gResFixable(i)
            gResReason(m) = gResReason(i)
        End If
    Next i
    If Not removed Then Exit Function
    gResTotal = gResTotal - (gResN - m)
    gResN = m
    If m = 0 Then
        Res_CompactApos = Array()
    Else
        ReDim Preserve keep(1 To m)
        Res_CompactApos = keep
    End If
End Function

' Category of a finding for the results filter.
Public Function Res_Category(ByVal rule As String) As Long
    Select Case rule
        Case "CHK:OLD": Res_Category = 1
        Case "CHK:HOMOGLYPH": Res_Category = 2
        Case "CHK:LOOKALIKE": Res_Category = 3
        Case "CHK:APOS": Res_Category = 4
        Case "CHK:AMBIG": Res_Category = 5
        Case Else: Res_Category = 0
    End Select
End Function

' One display line per finding: type | text | suggestion | where
Public Function Res_Display(ByVal i As Long, ByVal col As Long) As String
    Select Case col
        Case 1: Res_Display = RuleName(gResRule(i))
        Case 2
            If gResRule(i) = "CHK:APOS" Then
                Res_Display = UName(gResOld(i)) & " (" & L("apos_" & LCase$(gResReason(i))) & ")"
            ElseIf gResRule(i) = "CHK:HOMOGLYPH" Or gResRule(i) = "CHK:LOOKALIKE" Then
                Res_Display = gResWord(i) & "  [" & UName(gResOld(i)) & "]"
            Else
                Res_Display = gResWord(i)
            End If
        Case 3
            If gResRule(i) = "CHK:APOS" Or gResRule(i) = "CHK:HOMOGLYPH" Or gResRule(i) = "CHK:LOOKALIKE" Then
                If Len(gResNew(i)) > 0 Then Res_Display = gResNew(i) & " [" & UName(gResNew(i)) & "]" Else Res_Display = "?"
            ElseIf gResRule(i) = "CHK:AMBIG" Then
                Res_Display = RuleName(gResReason(i))
            Else
                Res_Display = gResNew(i)
            End If
        Case 4: Res_Display = gResWhere(i)
    End Select
End Function
