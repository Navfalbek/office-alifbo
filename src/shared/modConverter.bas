Attribute VB_Name = "modConverter"
'==============================================================================
' modConverter - the conversion engine (pure string functions).
'
'   string in  ->  list of "change records" (position, old, new, rule id,
'                  confidence, applied?, reason)  ->  string out
'
' The host (Word / Excel) never rewrites whole paragraphs or cells: it uses the
' change records to replace ONLY the exact characters, so formatting is kept.
'
' All letters come from the mapping table (mapping.ini); exceptions from
' exceptions.txt; options from settings.ini (see modSettings).
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

' --- directions
Public Const YA_DIR_OLD2NEW As Long = 1
Public Const YA_DIR_CYR2NEW As Long = 2
Public Const YA_DIR_NEW2OLD As Long = 3
Public Const YA_DIR_NEW2CYR As Long = 4
Public Const YA_DIR_MAX As Long = 4

' --- engine modes
Public Const YA_MODE_CONVERT As Long = 1     ' compute conversion (host applies)
Public Const YA_MODE_PREVIEW As Long = 2     ' same, host does not apply
Public Const YA_MODE_CHECK As Long = 3       ' findings only
Public Const YA_MODE_NORMALIZE As Long = 4   ' apostrophes only
Public Const YA_MODE_FIXLOOK As Long = 5     ' homoglyph / look-alike fixes
Public Const YA_MODE_REVIEWSCAN As Long = 6  ' conversion, host only collects ambiguous

' --- confidence
Public Const YA_CERTAIN As Long = 1
Public Const YA_AMBIGUOUS As Long = 2

' One change (or finding). Positions are 1-based character positions in the
' string given to the engine.
Public Type YAChange
    Pos As Long             ' position of OldText
    OldText As String
    NewText As String
    RuleId As String        ' O2N:sh, C2N:<letter>, N2O:<letter>, TUTUQ, NORM:APOS, CHK:...
    Confidence As Long      ' YA_CERTAIN / YA_AMBIGUOUS
    Applied As Boolean      ' False = skipped (Reason says why) or a check finding
    Reason As String        ' SKIP:URL, SKIP:FOREIGN, ... (empty when applied)
    WordStart As Long       ' position of the containing word
    WordText As String      ' the containing word
    WordNew As String       ' the word fully converted (proposal)
    GroupId As Long         ' paragraph start (Russian detection groups)
    Fixable As Boolean      ' check findings that "Fix look-alikes" may apply
End Type

' ---------------------------------------------------------------- config
Private mLoaded As Boolean
Private mApos As String             ' apostrophe variants
Private mTutuq As String            ' tutuq output character
Private mOldMod As String           ' old modifier character (New->Old)
Private mNormTutuq As Boolean
Private mSkipCodes As Boolean
Private mSkipForeign As Boolean
Private mAmbigConvert As Boolean
Private mRusDetect As Boolean
Private mSuffixes As Object

' old -> new rules
Private mO2NCount As Long
Private mO2N_A() As String          ' first char (lower)
Private mO2N_B() As String          ' second char (lower); "" = apostrophe modifier
Private mO2N_Lo() As String
Private mO2N_Up() As String
Private mO2N_Key() As String
Private mModBases As String         ' lower-case letters that take the modifier (o, g)

' new -> old rules
Private mN2OCount As Long
Private mN2O_Lc() As String         ' new letter lower
Private mN2O_Uc() As String         ' new letter upper
Private mN2O_Lo() As String         ' old lower
Private mN2O_Ti() As String         ' old title
Private mNewLetters As String       ' all new letters (both cases)

' cyrillic -> new
Private mCyr As Object              ' char (both cases) -> index
Private mCyrCount As Long
Private mCyrLow() As String
Private mCyrOut() As String
Private mCyrAlt() As String
Private mCyrRule() As String
Private mCyrVowels As String
Private mUzCyrLetters As String
Private mRusWords As Object
Private mRusEnd() As String
Private mRusEndN As Long
Private mUzWords As Object

' new latin -> cyrillic
Private mN2C As Object              ' latin key (1-2 chars, lower) -> index
Private mN2CCount As Long
Private mN2COut() As String
Private mN2CAlt() As String
Private mN2CRule() As String
Private mN2CTutuq As String         ' output for the tutuq sign
Private mLatVowels As String
Private mTCKey() As String          ' [ToCyrillic] dictionary
Private mTCVal() As String
Private mTCPref() As Boolean
Private mTCN As Long

' check tables
Private mHomoC2L As Object
Private mHomoL2C As Object
Private mLook As Object
Private mLookHasPairs As Boolean
Private mClusters() As String
Private mClusterN As Long
Private mFCnotH As Boolean
Private mFCamel As Boolean
Private mFNonUz As Boolean

' exceptions
Private mIgnoreExact As Object
Private mIgnorePref() As String
Private mIgnorePrefN As Long
Private mForceExact As Object
Private mForcePref() As String
Private mForcePrefN As Long
Private mNMKey() As String
Private mNMPref() As Boolean
Private mNMSplit() As String
Private mNMN As Long

' apostrophe statistics for "Check" (document-wide, reset by the host)
Private mAposStats As Object

' fixed Cyrillic characters used by the context rules
Private CY_HARD As String, CY_SOFT As String, CY_O As String, CY_IOTATED As String
Private CY_YERY As String, CY_SHCHA As String

'==============================================================================
' Loading
'==============================================================================
Public Sub Engine_Reset()
    mLoaded = False
End Sub

Private Sub EnsureLoaded()
    If mLoaded Then Exit Sub
    Chars_Init
    CY_HARD = ChrW(&H44A): CY_SOFT = ChrW(&H44C): CY_O = ChrW(&H43E)
    CY_IOTATED = ChrW(&H435) & ChrW(&H451) & ChrW(&H44E) & ChrW(&H44F)
    CY_YERY = ChrW(&H44B): CY_SHCHA = ChrW(&H449)
    LoadEngineSettings
    LoadMapping MappingText()
    LoadExceptions ExceptionsText()
    If mAposStats Is Nothing Then Set mAposStats = NewDict()
    mLoaded = True
End Sub

Private Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = 0     ' binary: we normalise case ourselves
End Function

Private Sub LoadEngineSettings()
    Dim v As Variant
    mTutuq = CfgChar("Convert", "TutuqChar", &H2BC)
    mOldMod = CfgChar("Convert", "OldModifierChar", &H2BB)
    mNormTutuq = CfgBool("Convert", "NormalizeTutuq", False)
    mSkipCodes = CfgBool("Convert", "SkipCodes", True)
    mSkipForeign = CfgBool("Convert", "SkipForeign", True)
    mAmbigConvert = (LCase$(CfgGet("Convert", "AmbiguousAction", "skip")) = "convert")
    mRusDetect = (LCase$(CfgGet("Convert", "RussianAction", "skip")) <> "convert")
    Set mSuffixes = NewDict()
    For Each v In Split(LCase$(CfgGet("Convert", "ProtectedSuffixes", "")), ",")
        If Len(Trim$(v)) > 0 Then mSuffixes(Trim$(v)) = True
    Next v
End Sub

Private Function NoSpaces(ByVal s As String) As String
    NoSpaces = Replace(Replace(s, " ", ""), vbTab, "")
End Function

' removes surrounding quotes, "" -> empty, {T} -> tutuq, {M} -> modifier
Private Function CleanOut(ByVal s As String) As String
    s = Trim$(s)
    If s = """""" Then s = ""
    If Len(s) >= 2 And Left$(s, 1) = """" And Right$(s, 1) = """" Then s = Mid$(s, 2, Len(s) - 2)
    s = Replace(s, "{T}", mTutuq)
    s = Replace(s, "{M}", mOldMod)
    CleanOut = s
End Function

Private Sub LoadMapping(ByVal t As String)
    Dim c As Collection, v As Variant, p As Long, lhs As String, rhs As String
    Dim parts() As String, k As Long, at As Long, rule As String, w As Variant

    ' --- apostrophes
    mApos = NoSpaces(IniValue(t, "Apostrophes", "chars"))
    If Len(mApos) = 0 Then mApos = AP_TURNED_COMMA & AP_LSQUO & AP_ASCII & AP_GRAVE & AP_RSQUO & AP_MODIFIER & AP_ACUTE

    ' --- old -> new
    Set c = IniSectionLines(t, "OldToNew")
    ReDim mO2N_A(1 To c.Count + 1): ReDim mO2N_B(1 To c.Count + 1)
    ReDim mO2N_Lo(1 To c.Count + 1): ReDim mO2N_Up(1 To c.Count + 1): ReDim mO2N_Key(1 To c.Count + 1)
    mO2NCount = 0: mModBases = ""
    For Each v In c
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = LowerX(Unesc(Trim$(Left$(v, p - 1))))
            rhs = Unesc(Trim$(Mid$(v, p + 1)))
            parts = Split(rhs, ",")
            If Len(lhs) = 2 And UBound(parts) >= 0 Then
                mO2NCount = mO2NCount + 1: k = mO2NCount
                mO2N_A(k) = Left$(lhs, 1)
                If IsAposChar(Mid$(lhs, 2, 1)) Then
                    mO2N_B(k) = ""
                    mModBases = mModBases & mO2N_A(k)
                    mO2N_Key(k) = mO2N_A(k) & "'"
                Else
                    mO2N_B(k) = Mid$(lhs, 2, 1)
                    mO2N_Key(k) = lhs
                End If
                mO2N_Lo(k) = CleanOut(parts(0))
                If UBound(parts) >= 1 Then mO2N_Up(k) = CleanOut(parts(1)) Else mO2N_Up(k) = UpperX(mO2N_Lo(k))
            End If
        End If
    Next v

    ' --- new -> old
    Set c = IniSectionLines(t, "NewToOld")
    ReDim mN2O_Lc(1 To c.Count + 1): ReDim mN2O_Uc(1 To c.Count + 1)
    ReDim mN2O_Lo(1 To c.Count + 1): ReDim mN2O_Ti(1 To c.Count + 1)
    mN2OCount = 0: mNewLetters = ""
    For Each v In c
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = LowerX(Unesc(Trim$(Left$(v, p - 1))))
            rhs = Unesc(Trim$(Mid$(v, p + 1)))
            parts = Split(rhs, ",")
            If Len(lhs) = 1 And UBound(parts) >= 0 Then
                mN2OCount = mN2OCount + 1: k = mN2OCount
                mN2O_Lc(k) = lhs
                mN2O_Uc(k) = UpperX(lhs)
                mN2O_Lo(k) = CleanOut(parts(0))
                If UBound(parts) >= 1 Then mN2O_Ti(k) = CleanOut(parts(1)) Else mN2O_Ti(k) = TitleX(mN2O_Lo(k))
                mNewLetters = mNewLetters & mN2O_Lc(k) & mN2O_Uc(k)
            End If
        End If
    Next v

    ' --- cyrillic -> new
    Set mCyr = NewDict()
    Set c = IniSectionLines(t, "CyrillicToNew")
    ReDim mCyrLow(1 To c.Count + 1): ReDim mCyrOut(1 To c.Count + 1)
    ReDim mCyrAlt(1 To c.Count + 1): ReDim mCyrRule(1 To c.Count + 1)
    mCyrCount = 0
    For Each v In c
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = LowerX(Unesc(Trim$(Left$(v, p - 1))))
            rhs = Unesc(Trim$(Mid$(v, p + 1)))
            rule = ""
            at = InStr(1, rhs, "@")
            If at > 0 Then
                rule = UCase$(Trim$(Mid$(rhs, at + 1)))
                rhs = Trim$(Left$(rhs, at - 1))
            End If
            If Len(lhs) = 1 Then
                parts = Split(rhs, "|")
                mCyrCount = mCyrCount + 1: k = mCyrCount
                mCyrLow(k) = lhs
                mCyrOut(k) = CleanOut(parts(0))
                If UBound(parts) >= 1 Then mCyrAlt(k) = CleanOut(parts(1)) Else mCyrAlt(k) = mCyrOut(k)
                mCyrRule(k) = rule
                mCyr(lhs) = k
                mCyr(UpperX(lhs)) = k
            End If
        End If
    Next v
    ' --- new latin -> cyrillic
    Set mN2C = NewDict()
    Set c = IniSectionLines(t, "NewToCyrillic")
    ReDim mN2COut(1 To c.Count + 1): ReDim mN2CAlt(1 To c.Count + 1): ReDim mN2CRule(1 To c.Count + 1)
    mN2CCount = 0: mN2CTutuq = ChrW(&H44A)
    For Each v In c
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = LowerX(Unesc(Trim$(Left$(v, p - 1))))
            rhs = Unesc(Trim$(Mid$(v, p + 1)))
            rule = ""
            at = InStr(1, rhs, "@")
            If at > 0 Then
                rule = UCase$(Trim$(Mid$(rhs, at + 1)))
                rhs = Trim$(Left$(rhs, at - 1))
            End If
            parts = Split(rhs, "|")
            If Len(lhs) = 1 And IsAposChar(lhs) Then
                mN2CTutuq = CleanOut(parts(0))
            ElseIf Len(lhs) = 1 Or Len(lhs) = 2 Then
                mN2CCount = mN2CCount + 1: k = mN2CCount
                mN2COut(k) = CleanOut(parts(0))
                If UBound(parts) >= 1 Then mN2CAlt(k) = CleanOut(parts(1)) Else mN2CAlt(k) = mN2COut(k)
                mN2CRule(k) = rule
                mN2C(lhs) = k
            End If
        End If
    Next v
    mLatVowels = LowerX(NoSpaces(IniValue(t, "LatinVowels", "chars")))
    If Len(mLatVowels) = 0 Then mLatVowels = "aeiou" & L_O_UML

    mCyrVowels = LowerX(NoSpaces(IniValue(t, "CyrillicVowels", "chars")))
    mUzCyrLetters = NoSpaces(IniValue(t, "UzbekCyrillicLetters", "chars"))
    mUzCyrLetters = LowerX(mUzCyrLetters) & UpperX(mUzCyrLetters)

    Set mRusWords = NewDict()
    For Each w In Split(LowerX(IniValue(t, "RussianWords", "words")), " ")
        If Len(w) > 0 Then mRusWords(w) = True
    Next w
    Set mUzWords = NewDict()
    For Each w In Split(LowerX(IniValue(t, "UzbekWords", "words")), " ")
        If Len(w) > 0 Then mUzWords(w) = True
    Next w
    mRusEndN = 0
    ReDim mRusEnd(1 To 1)
    For Each w In Split(LowerX(IniValue(t, "RussianEndings", "endings")), " ")
        If Len(w) > 0 Then
            mRusEndN = mRusEndN + 1
            ReDim Preserve mRusEnd(1 To mRusEndN)
            mRusEnd(mRusEndN) = w
        End If
    Next w

    ' --- homoglyphs
    Set mHomoC2L = NewDict(): Set mHomoL2C = NewDict()
    For Each v In IniSectionLines(t, "Homoglyphs")
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = Unesc(Trim$(Left$(v, p - 1))): rhs = Unesc(Trim$(Mid$(v, p + 1)))
            If Len(lhs) = 1 And Len(rhs) = 1 Then
                mHomoC2L(lhs) = rhs
                If Not mHomoL2C.Exists(rhs) Then mHomoL2C(rhs) = lhs
            End If
        End If
    Next v

    ' --- look-alikes
    Set mLook = NewDict(): mLookHasPairs = False
    For Each v In IniSectionLines(t, "Lookalikes")
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = Unesc(Trim$(Left$(v, p - 1))): rhs = Unesc(Trim$(Mid$(v, p + 1)))
            If Len(lhs) >= 1 And Len(lhs) <= 2 Then
                mLook(lhs) = rhs
                If Len(lhs) = 2 Then mLookHasPairs = True
            End If
        End If
    Next v

    ' --- foreign markers
    mClusterN = 0
    ReDim mClusters(1 To 1)
    For Each w In Split(LowerX(IniValue(t, "ForeignMarkers", "clusters")), " ")
        If Len(w) > 0 Then
            mClusterN = mClusterN + 1
            ReDim Preserve mClusters(1 To mClusterN)
            mClusters(mClusterN) = w
        End If
    Next w
    mFCnotH = (IniValue(t, "ForeignMarkers", "c_not_h") <> "0")
    mFCamel = (IniValue(t, "ForeignMarkers", "camel_case") <> "0")
    mFNonUz = (IniValue(t, "ForeignMarkers", "non_uzbek_letters") <> "0")
End Sub

Private Sub LoadExceptions(ByVal t As String)
    Dim v As Variant, e As Variant, s As String, i As Long, splits As String, pos As Long

    LoadWordList IniSectionLines(t, "Ignore"), mIgnoreExact, mIgnorePref, mIgnorePrefN
    LoadWordList IniSectionLines(t, "ForceConvert"), mForceExact, mForcePref, mForcePrefN

    mNMN = 0
    ReDim mNMKey(1 To 1): ReDim mNMPref(1 To 1): ReDim mNMSplit(1 To 1)
    For Each v In IniSectionLines(t, "NoMerge")
        For Each e In Split(Unesc(CStr(v)), ",")
            s = Trim$(e)
            If Len(s) > 0 Then
                mNMN = mNMN + 1
                ReDim Preserve mNMKey(1 To mNMN): ReDim Preserve mNMPref(1 To mNMN): ReDim Preserve mNMSplit(1 To mNMN)
                If Right$(s, 1) = "*" Then
                    mNMPref(mNMN) = True
                    s = Left$(s, Len(s) - 1)
                End If
                ' "|" marks a split point: remember the index of the letter after it
                splits = ""
                pos = 0
                For i = 1 To Len(s)
                    If Mid$(s, i, 1) = "|" Then
                        splits = splits & "," & CStr(pos + 1)
                    Else
                        pos = pos + 1
                    End If
                Next i
                If Len(splits) > 0 Then splits = splits & ","
                mNMSplit(mNMN) = splits
                mNMKey(mNMN) = NormWord(Replace(s, "|", ""))
            End If
        Next e
    Next v

    ' [ToCyrillic]  word = slovo   /   prefix* = slovo
    Dim p As Long, lhs As String
    mTCN = 0
    ReDim mTCKey(1 To 1): ReDim mTCVal(1 To 1): ReDim mTCPref(1 To 1)
    For Each v In IniSectionLines(t, "ToCyrillic")
        p = InStr(1, v, "=")
        If p > 1 Then
            lhs = Trim$(Unesc(Left$(v, p - 1)))
            If Len(lhs) > 0 Then
                mTCN = mTCN + 1
                ReDim Preserve mTCKey(1 To mTCN): ReDim Preserve mTCVal(1 To mTCN): ReDim Preserve mTCPref(1 To mTCN)
                mTCPref(mTCN) = (Right$(lhs, 1) = "*")
                If mTCPref(mTCN) Then lhs = Left$(lhs, Len(lhs) - 1)
                mTCKey(mTCN) = NormWord(lhs)
                mTCVal(mTCN) = LowerX(Trim$(Unesc(Mid$(v, p + 1))))
            End If
        End If
    Next v
End Sub

Private Sub LoadWordList(ByVal c As Collection, ByRef exact As Object, ByRef pref() As String, ByRef prefN As Long)
    Dim v As Variant, e As Variant, s As String
    Set exact = NewDict()
    prefN = 0
    ReDim pref(1 To 1)
    For Each v In c
        For Each e In Split(Unesc(CStr(v)), ",")
            s = Trim$(e)
            If Len(s) > 0 Then
                If Right$(s, 1) = "*" Then
                    prefN = prefN + 1
                    ReDim Preserve pref(1 To prefN)
                    pref(prefN) = NormWord(Left$(s, Len(s) - 1))
                Else
                    exact(NormWord(s)) = True
                End If
            End If
        Next e
    Next v
End Sub

'==============================================================================
' Public API
'==============================================================================

' Computes the change records for one string. Returns their number.
' Records are sorted by position and never overlap (except "Check" findings
' of different kinds).
Public Function Engine_GetChanges(ByVal s As String, ByVal mode As Long, ByVal dirn As Long, ByRef ch() As YAChange) As Long
    Dim n As Long
    EnsureLoaded
    n = 0
    Select Case mode
        Case YA_MODE_CONVERT, YA_MODE_PREVIEW, YA_MODE_REVIEWSCAN
            Select Case dirn
                Case YA_DIR_OLD2NEW: ScanOld2New s, ch, n, mNormTutuq
                Case YA_DIR_CYR2NEW: ScanCyr2New s, ch, n
                Case YA_DIR_NEW2OLD: ScanNew2Old s, ch, n
                Case YA_DIR_NEW2CYR: ScanNew2Cyr s, ch, n
            End Select
        Case YA_MODE_CHECK
            CheckScan s, ch, n
        Case YA_MODE_NORMALIZE
            NormalizeScan s, (dirn = YA_DIR_OLD2NEW), ch, n
        Case YA_MODE_FIXLOOK
            CheckScan s, ch, n
            KeepFixable ch, n
    End Select
    Engine_GetChanges = n
End Function

' Convenience: converts a whole string (used by tests, sheet names, etc.)
Public Function ConvertText(ByVal s As String, ByVal dirn As Long) As String
    Dim ch() As YAChange, n As Long
    n = Engine_GetChanges(s, YA_MODE_CONVERT, dirn, ch)
    ConvertText = ApplyChanges(s, ch, n)
End Function

' Applies the records with Applied = True to s.
Public Function ApplyChanges(ByVal s As String, ByRef ch() As YAChange, ByVal n As Long) As String
    Dim i As Long, r As String, lastPos As Long
    lastPos = 1
    For i = 1 To n
        If ch(i).Applied Then
            If ch(i).Pos >= lastPos Then
                r = r & Mid$(s, lastPos, ch(i).Pos - lastPos) & ch(i).NewText
                lastPos = ch(i).Pos + Len(ch(i).OldText)
            End If
        End If
    Next i
    ApplyChanges = r & Mid$(s, lastPos)
End Function

Public Function Engine_NormWord(ByVal w As String) As String
    EnsureLoaded
    Engine_NormWord = NormWord(w)
End Function

' Heuristic: is this text (one paragraph / cell) probably Russian?
Public Function Engine_IsProbablyRussian(ByVal s As String) As Boolean
    EnsureLoaded
    If Len(s) = 0 Then Exit Function
    Engine_IsProbablyRussian = IsRussianSpan(s, 1, Len(s))
End Function

' How clearly a text is Uzbek (used to override wrong Word language tags).
Public Function Engine_UzbekSignal(ByVal s As String, ByVal dirn As Long) As Long
    Dim i As Long, c As Long, cnt As Long
    EnsureLoaded
    If dirn = YA_DIR_CYR2NEW Then
        For i = 1 To Len(s)
            If InStr(1, mUzCyrLetters, Mid$(s, i, 1), vbBinaryCompare) > 0 Then cnt = cnt + 1
        Next i
    Else
        For i = 1 To Len(s) - 1
            c = LowerCode(CodeAt(s, i))
            If c = 113 Then
                cnt = cnt + 1                                       ' q
            ElseIf InStr(1, mModBases, ChrW(c), vbBinaryCompare) > 0 Then
                If IsAposChar(Mid$(s, i + 1, 1)) Then cnt = cnt + 1 ' o' g'
            ElseIf InStr(1, mNewLetters, Mid$(s, i, 1), vbBinaryCompare) > 0 Then
                cnt = cnt + 1                                       ' new letters
            End If
        Next i
    End If
    Engine_UzbekSignal = cnt
End Function

Public Function Engine_IsApostrophe(ByVal c As String) As Boolean
    EnsureLoaded
    Engine_IsApostrophe = IsAposChar(c)
End Function

' --- apostrophe statistics for "Check" ----------------------------------------
Public Sub Engine_AposReset()
    EnsureLoaded
    Set mAposStats = NewDict()
End Sub

' True when more than one character is used for the role ("MOD" / "TUTUQ").
Public Function Engine_AposInconsistent(ByVal role As String) As Boolean
    Dim k As Variant, cnt As Long
    EnsureLoaded
    For Each k In mAposStats.Keys
        If Left$(k, Len(role) + 1) = role & "|" Then cnt = cnt + 1
    Next k
    Engine_AposInconsistent = (cnt > 1)
End Function

' "MOD: U+02BB x 12, U+0027 x 3; TUTUQ: ..." for the report.
Public Function Engine_AposSummary() As String
    Dim k As Variant, r As String
    EnsureLoaded
    For Each k In mAposStats.Keys
        If Len(r) > 0 Then r = r & "; "
        r = r & Split(k, "|")(0) & " " & UName(Split(k, "|")(1)) & " x " & mAposStats(k)
    Next k
    Engine_AposSummary = r
End Function

'==============================================================================
' Helpers
'==============================================================================
Private Function IsAposChar(ByVal c As String) As Boolean
    If Len(c) <> 1 Then Exit Function
    IsAposChar = (InStr(1, mApos, c, vbBinaryCompare) > 0)
End Function

Private Function IsModBase(ByVal c As String) As Boolean
    If Len(c) <> 1 Then Exit Function
    IsModBase = (InStr(1, mModBases, ChrW(LowerCode(CodeOf(c))), vbBinaryCompare) > 0)
End Function

Private Function IsQuoteChar(ByVal c As String) As Boolean
    Select Case CodeOf(c)
        Case &H27, &H60, &H2018, &H2019: IsQuoteChar = True
    End Select
End Function

' lower case + every apostrophe variant -> ASCII '
Private Function NormWord(ByVal w As String) As String
    Dim i As Long, r As String
    r = LowerX(w)
    For i = 1 To Len(r)
        If IsAposChar(Mid$(r, i, 1)) Then Mid$(r, i, 1) = "'"
    Next i
    NormWord = r
End Function

Private Function InList(ByVal nw As String, ByVal exact As Object, ByRef pref() As String, ByVal prefN As Long) As Boolean
    Dim i As Long
    If exact.Exists(nw) Then InList = True: Exit Function
    For i = 1 To prefN
        If Len(pref(i)) > 0 Then
            If Left$(nw, Len(pref(i))) = pref(i) Then InList = True: Exit Function
        End If
    Next i
End Function

Private Function InIgnore(ByVal nw As String) As Boolean
    InIgnore = InList(nw, mIgnoreExact, mIgnorePref, mIgnorePrefN)
End Function

Private Function InForce(ByVal nw As String) As Boolean
    InForce = InList(nw, mForceExact, mForcePref, mForcePrefN)
End Function

' Must the digraph starting at index k of the (normalised) word stay unmerged?
Private Function NoMergeAt(ByVal nw As String, ByVal k As Long) As Boolean
    Dim i As Long, hit As Boolean
    For i = 1 To mNMN
        If mNMPref(i) Then
            hit = (Left$(nw, Len(mNMKey(i))) = mNMKey(i))
        Else
            hit = (nw = mNMKey(i))
        End If
        If hit Then
            If Len(mNMSplit(i)) = 0 Then NoMergeAt = True: Exit Function
            If InStr(1, mNMSplit(i), "," & CStr(k + 1) & ",", vbBinaryCompare) > 0 Then NoMergeAt = True: Exit Function
        End If
    Next i
End Function

' Old->New rule matching the two characters, 0 if none.
Private Function MatchO2N(ByVal c1 As String, ByVal c2 As String) As Long
    Dim i As Long, l1 As String
    If Len(c1) = 0 Or Len(c2) = 0 Then Exit Function
    l1 = ChrW(LowerCode(CodeOf(c1)))
    For i = 1 To mO2NCount
        If mO2N_A(i) = l1 Then
            If Len(mO2N_B(i)) = 0 Then
                If IsAposChar(c2) Then MatchO2N = i: Exit Function
            ElseIf ChrW(LowerCode(CodeOf(c2))) = mO2N_B(i) Then
                MatchO2N = i: Exit Function
            End If
        End If
    Next i
End Function

Private Function IsAllCaps(ByVal w As String) As Boolean
    Dim i As Long, c As Long, letters As Long, lowers As Long
    For i = 1 To Len(w)
        c = CodeAt(w, i)
        If IsLetterCode(c) And Not IsCombiningCode(c) Then
            letters = letters + 1
            If IsLowerCode(c) Then lowers = lowers + 1
        End If
    Next i
    IsAllCaps = (letters >= 2 And lowers = 0)
End Function

Private Sub AddCh(ByRef ch() As YAChange, ByRef n As Long, ByVal pos As Long, ByVal oldT As String, _
                  ByVal newT As String, ByVal rule As String, ByVal conf As Long, ByVal applied As Boolean, _
                  ByVal reason As String, ByVal wStart As Long, ByVal wText As String, ByVal wNew As String, _
                  ByVal grp As Long)
    If n = 0 Then
        ReDim ch(1 To 32)
    ElseIf n >= UBound(ch) Then
        ReDim Preserve ch(1 To UBound(ch) * 2)
    End If
    n = n + 1
    With ch(n)
        .Pos = pos
        .OldText = oldT
        .NewText = newT
        .RuleId = rule
        .Confidence = conf
        .Applied = applied
        .Reason = reason
        .WordStart = wStart
        .WordText = wText
        .WordNew = wNew
        .GroupId = grp
        .Fixable = False
    End With
End Sub

' Fills WordNew of records first..n with the word converted by all proposals
' except the NoMerge exceptions.
Private Sub FillWordNew(ByRef ch() As YAChange, ByVal first As Long, ByVal n As Long, ByVal w As String, ByVal ws As Long)
    Dim i As Long, r As String, lastPos As Long, rel As Long
    If first > n Then Exit Sub
    lastPos = 1
    For i = first To n
        If ch(i).Reason <> "SKIP:EXCEPTION" Then
            rel = ch(i).Pos - ws + 1
            If rel >= lastPos Then
                r = r & Mid$(w, lastPos, rel - lastPos) & ch(i).NewText
                lastPos = rel + Len(ch(i).OldText)
            End If
        End If
    Next i
    r = r & Mid$(w, lastPos)
    For i = first To n
        ch(i).WordNew = r
    Next i
End Sub

'------------------------------------------------------------------------------
' Protected chunks: URL, e-mail, path, hashtag, @mention, domain/file names
'------------------------------------------------------------------------------
Private Function StripPunct(ByVal s As String) As String
    Const LEADS As String = "([{<""'"
    Const TRAILS As String = ")]}>""'.,;:!?"
    Dim c As Long
    Do While Len(s) > 0
        c = CodeOf(Left$(s, 1))
        If InStr(1, LEADS, Left$(s, 1), vbBinaryCompare) > 0 Or c = &HAB Or c = &H201C Or c = &H201E Or c = &H2018 Then
            s = Mid$(s, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(s) > 0
        c = CodeOf(Right$(s, 1))
        If InStr(1, TRAILS, Right$(s, 1), vbBinaryCompare) > 0 Or c = &HBB Or c = &H201D Or c = &H2019 Or c = &H2026 Then
            s = Left$(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    StripPunct = s
End Function

Private Function IsAlnumChar(ByVal c As String) As Boolean
    Dim k As Long
    If Len(c) = 0 Then Exit Function
    k = CodeOf(c)
    IsAlnumChar = IsLetterCode(k) Or IsDigitCode(k)
End Function

Private Function ProtectKind(ByVal chunk As String) As String
    Dim core As String, lc As String, p As Long, lastDot As Long, suf As String
    core = StripPunct(chunk)
    If Len(core) < 2 Then Exit Function
    lc = LCase$(core)
    If InStr(1, lc, "://", vbBinaryCompare) > 0 Or Left$(lc, 4) = "www." Or Left$(lc, 7) = "mailto:" Then
        ProtectKind = "URL": Exit Function
    End If
    p = InStr(1, core, "@", vbBinaryCompare)
    If p = 1 Then
        If IsAlnumChar(Mid$(core, 2, 1)) Then ProtectKind = "MENTION": Exit Function
    ElseIf p > 1 Then
        If InStr(p + 2, core, ".", vbBinaryCompare) > 0 Then ProtectKind = "EMAIL": Exit Function
    End If
    If Left$(core, 1) = "#" Then
        If IsAlnumChar(Mid$(core, 2, 1)) Then ProtectKind = "HASHTAG": Exit Function
    End If
    If InStr(1, core, "\", vbBinaryCompare) > 0 Then ProtectKind = "PATH": Exit Function
    If Len(core) >= 3 And Mid$(core, 2, 1) = ":" And (Mid$(core, 3, 1) = "/" Or Mid$(core, 3, 1) = "\") Then
        ProtectKind = "PATH": Exit Function
    End If
    If Left$(core, 1) = "/" Or Left$(core, 2) = "./" Or Left$(core, 3) = "../" Or Left$(core, 2) = "~/" Then
        If InStr(2, core, "/", vbBinaryCompare) > 0 Then ProtectKind = "PATH": Exit Function
    End If
    lastDot = InStrRev(core, ".")
    If lastDot > 1 And lastDot < Len(core) Then
        suf = LCase$(Mid$(core, lastDot + 1))
        If mSuffixes.Exists(suf) And IsAlnumChar(Mid$(core, lastDot - 1, 1)) Then
            ProtectKind = "URL": Exit Function
        End If
    End If
End Function

'------------------------------------------------------------------------------
' Codes / identifiers (SH-102, A12B, x86, ABC_DEF)
'------------------------------------------------------------------------------
' noSepRule = True for words that are clearly Uzbek (contain o'/g'), e.g.
' the law number O'RQ-1184 must still be converted.
Private Function IsCodeContext(ByRef s As String, ByVal ws As Long, ByVal we As Long, ByVal cs As Long, ByVal ce As Long, _
                               Optional ByVal noSepRule As Boolean = False) As Boolean
    Dim c As String, letters As Long, i As Long, firstUp As Boolean
    ' digit or underscore glued to the word
    If ws > cs Then
        c = Mid$(s, ws - 1, 1)
        If IsDigitCode(CodeOf(c)) Or c = "_" Then IsCodeContext = True: Exit Function
    End If
    If we < ce Then
        c = Mid$(s, we + 1, 1)
        If IsDigitCode(CodeOf(c)) Or c = "_" Then IsCodeContext = True: Exit Function
    End If
    If noSepRule Then Exit Function
    ' short capitalised word joined to digits by - / .
    For i = ws To we
        If IsLetterCode(CodeAt(s, i)) Then letters = letters + 1
    Next i
    firstUp = IsUpperCode(CodeAt(s, ws))
    If letters <= 4 And firstUp Then
        If ws - 2 >= cs Then
            c = Mid$(s, ws - 1, 1)
            If (c = "-" Or c = "/" Or c = ".") And IsDigitCode(CodeAt(s, ws - 2)) Then IsCodeContext = True: Exit Function
        End If
        If we + 2 <= ce Then
            c = Mid$(s, we + 1, 1)
            If (c = "-" Or c = "/" Or c = ".") And IsDigitCode(CodeAt(s, we + 2)) Then IsCodeContext = True: Exit Function
        End If
    End If
End Function

'------------------------------------------------------------------------------
' Foreign-looking words (returns the marker that triggered, "" = looks Uzbek)
'------------------------------------------------------------------------------
Private Function ForeignMarker(ByVal w As String, ByVal hasModifier As Boolean) As String
    Dim lw As String, i As Long, c As Long
    If hasModifier Then Exit Function                    ' o'/g' = Uzbek
    lw = LowerX(w)
    If InStr(1, lw, "q", vbBinaryCompare) > 0 Then Exit Function   ' q = Uzbek
    If mFNonUz Then
        For i = 1 To Len(lw)
            c = CodeAt(lw, i)
            If IsLatinCode(c) And c > 127 Then
                If InStr(1, mNewLetters, Mid$(lw, i, 1), vbBinaryCompare) = 0 Then
                    ForeignMarker = Mid$(w, i, 1): Exit Function
                End If
            End If
        Next i
    End If
    For i = 1 To mClusterN
        If InStr(1, lw, mClusters(i), vbBinaryCompare) > 0 Then ForeignMarker = mClusters(i): Exit Function
    Next i
    If mFCnotH Then
        For i = 1 To Len(lw)
            If Mid$(lw, i, 1) = "c" Then
                If i = Len(lw) Then
                    ForeignMarker = "c": Exit Function
                ElseIf Mid$(lw, i + 1, 1) <> "h" Then
                    ForeignMarker = "c": Exit Function
                End If
            End If
        Next i
    End If
    If mFCamel Then
        For i = 2 To Len(w)
            If IsLowerCode(CodeAt(w, i - 1)) And IsUpperCode(CodeAt(w, i)) Then
                ' "sH" / "cH" is a mistyped digraph, not an inner capital
                If MatchO2N(Mid$(w, i - 1, 1), Mid$(w, i, 1)) = 0 Then ForeignMarker = "aA": Exit Function
            End If
        Next i
    End If
End Function

' Is there an unmatched opening single quote before position ws (same paragraph)?
Private Function QuoteOpenBefore(ByRef s As String, ByVal ws As Long) As Boolean
    Dim i As Long, bal As Long, lim As Long, prevL As Boolean, nextL As Boolean
    lim = ws - 400
    If lim < 1 Then lim = 1
    For i = ws - 1 To lim Step -1
        If IsParaBreakCode(CodeAt(s, i)) Then Exit For
        If IsQuoteChar(Mid$(s, i, 1)) Then
            prevL = False: nextL = False
            If i > 1 Then prevL = IsLetterCode(CodeAt(s, i - 1))
            If i < Len(s) Then nextL = IsLetterCode(CodeAt(s, i + 1))
            If nextL And Not prevL Then bal = bal + 1
            If prevL And Not nextL Then
                If Not IsModBase(Mid$(s, i - 1, 1)) Then bal = bal - 1
            End If
        End If
    Next i
    QuoteOpenBefore = (bal > 0)
End Function

'==============================================================================
' OLD LATIN -> NEW LATIN
'==============================================================================
' Only the chunks that contain a candidate (a digraph like "sh", or an
' apostrophe after o/g - or any apostrophe when the tutuq is normalised) are
' examined; candidates are found with the native InStr, so long texts without
' old letters cost almost nothing.
Private Sub ScanOld2New(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long, ByVal normTutuq As Boolean)
    Dim L As Long, i As Long, cs As Long, ce As Long, lastCe As Long, mk() As Byte
    L = Len(s)
    If L = 0 Then Exit Sub
    If Not MarkO2NCandidates(s, mk, normTutuq) Then Exit Sub
    For i = 1 To L
        If mk(i) <> 0 Then
            If i > lastCe Then
                ChunkAround s, i, L, cs, ce
                ChunkO2N s, cs, ce, ch, n, normTutuq
                lastCe = ce
            End If
        End If
    Next i
End Sub

' Whitespace-delimited chunk that contains position i.
Private Sub ChunkAround(ByRef s As String, ByVal i As Long, ByVal L As Long, ByRef cs As Long, ByRef ce As Long)
    cs = i
    Do While cs > 1
        If IsSpaceCode(CodeAt(s, cs - 1)) Then Exit Do
        cs = cs - 1
    Loop
    ce = i
    Do While ce < L
        If IsSpaceCode(CodeAt(s, ce + 1)) Then Exit Do
        ce = ce + 1
    Loop
End Sub

Private Function MarkO2NCandidates(ByRef s As String, ByRef mk() As Byte, ByVal normTutuq As Boolean) As Boolean
    Dim lc As String, r As Long, p As Long, pat As String, a As Long, ac As String, found As Boolean
    ReDim mk(1 To Len(s))
    lc = LCase$(s)
    For r = 1 To mO2NCount
        If Len(mO2N_B(r)) > 0 Then
            pat = mO2N_A(r) & mO2N_B(r)
            p = InStr(1, lc, pat, vbBinaryCompare)
            Do While p > 0
                mk(p) = 1: found = True
                p = InStr(p + 1, lc, pat, vbBinaryCompare)
            Loop
        End If
    Next r
    For a = 1 To Len(mApos)
        ac = Mid$(mApos, a, 1)
        p = InStr(1, s, ac, vbBinaryCompare)
        Do While p > 0
            If p > 1 Then
                If normTutuq Or IsModBase(Mid$(s, p - 1, 1)) Then mk(p) = 1: found = True
            End If
            p = InStr(p + 1, s, ac, vbBinaryCompare)
        Loop
    Next a
    MarkO2NCandidates = found
End Function

Private Function HasO2NTrigger(ByRef s As String, ByVal cs As Long, ByVal ce As Long) As Boolean
    Dim k As Long
    For k = cs To ce - 1
        If MatchO2N(Mid$(s, k, 1), Mid$(s, k + 1, 1)) > 0 Then HasO2NTrigger = True: Exit Function
    Next k
End Function

Private Sub ChunkO2N(ByRef s As String, ByVal cs As Long, ByVal ce As Long, ByRef ch() As YAChange, ByRef n As Long, ByVal normTutuq As Boolean)
    Dim pk As String, j As Long, ws As Long, chunk As String
    chunk = Mid$(s, cs, ce - cs + 1)
    pk = ProtectKind(chunk)
    If Len(pk) > 0 Then
        If HasO2NTrigger(s, cs, ce) Then
            AddCh ch, n, cs, chunk, chunk, "PROTECT", YA_CERTAIN, False, "SKIP:" & pk, cs, chunk, chunk, 0
        End If
        Exit Sub
    End If
    j = cs
    Do While j <= ce
        If IsLetterCode(CodeAt(s, j)) Then
            ws = j
            j = WordEndO2N(s, j, ce) + 1
            WordO2N s, ws, j - 1, cs, ce, ch, n, normTutuq
        Else
            j = j + 1
        End If
    Loop
End Sub

' Last index of the word that starts at ws (letters + apostrophes that are
' inside the word or follow o/g).
Private Function WordEndO2N(ByRef s As String, ByVal ws As Long, ByVal ce As Long) As Long
    Dim j As Long
    j = ws
    Do While j <= ce
        If IsLetterCode(CodeAt(s, j)) Then
            j = j + 1
        ElseIf j > ws And IsAposChar(Mid$(s, j, 1)) Then
            If IsAposChar(Mid$(s, j - 1, 1)) Then Exit Do
            If j + 1 <= ce Then
                If IsLetterCode(CodeAt(s, j + 1)) Then
                    j = j + 1
                ElseIf IsModBase(Mid$(s, j - 1, 1)) Then
                    j = j + 1
                    Exit Do
                Else
                    Exit Do
                End If
            ElseIf IsModBase(Mid$(s, j - 1, 1)) Then
                j = j + 1
                Exit Do
            Else
                Exit Do
            End If
        Else
            Exit Do
        End If
    Loop
    WordEndO2N = j - 1
End Function

Private Sub WordO2N(ByRef s As String, ByVal ws As Long, ByVal we As Long, ByVal cs As Long, ByVal ce As Long, _
                    ByRef ch() As YAChange, ByRef n As Long, ByVal normTutuq As Boolean)
    Dim w As String, wl As Long, k As Long, r As Long, nt As Long
    Dim trig() As Long, used() As Boolean, hasMod As Boolean, hasTut As Boolean
    Dim nw As String, skipReason As String, foreign As String, forced As Boolean
    Dim first As Long, newT As String, conf As Long, applied As Boolean, reason As String
    Dim c1 As String

    w = Mid$(s, ws, we - ws + 1)
    wl = Len(w)
    If wl < 1 Then Exit Sub
    ReDim trig(1 To wl): ReDim used(1 To wl)

    ' 1) find triggers left to right (o', g', sh, ch)
    k = 1
    Do While k < wl
        r = MatchO2N(Mid$(w, k, 1), Mid$(w, k + 1, 1))
        If r > 0 Then
            trig(k) = r
            used(k) = True: used(k + 1) = True
            nt = nt + 1
            If Len(mO2N_B(r)) = 0 Then hasMod = True
            k = k + 2
        Else
            k = k + 1
        End If
    Loop
    ' 2) tutuq candidates: apostrophe between two letters, not a modifier
    If normTutuq Then
        For k = 2 To wl - 1
            If Not used(k) Then
                If IsAposChar(Mid$(w, k, 1)) Then
                    If IsLetterCode(CodeAt(w, k - 1)) And IsLetterCode(CodeAt(w, k + 1)) Then
                        If Mid$(w, k, 1) <> mTutuq Then hasTut = True
                    End If
                End If
            End If
        Next k
    End If
    If nt = 0 And Not hasTut Then Exit Sub

    ' 3) classify the word
    nw = NormWord(w)
    If mSkipCodes Then
        If IsCodeContext(s, ws, we, cs, ce, hasMod) Then skipReason = "SKIP:CODE"
    End If
    If Len(skipReason) = 0 Then
        If InIgnore(nw) Then skipReason = "SKIP:IGNORE"
    End If
    If Len(skipReason) = 0 Then
        forced = InForce(nw)
        If mSkipForeign And Not forced Then foreign = ForeignMarker(w, hasMod)
    End If

    ' 4) records, left to right
    first = n + 1
    For k = 1 To wl
        If trig(k) > 0 Then
            r = trig(k)
            c1 = Mid$(w, k, 1)
            If IsUpperCode(CodeOf(c1)) Then newT = mO2N_Up(r) Else newT = mO2N_Lo(r)
            conf = YA_CERTAIN: applied = True: reason = ""
            If Len(skipReason) > 0 Then
                applied = False: reason = skipReason
            ElseIf Len(foreign) > 0 Then
                conf = YA_AMBIGUOUS: applied = mAmbigConvert: reason = "SKIP:FOREIGN"
            ElseIf Len(mO2N_B(r)) > 0 And NoMergeAt(nw, k) Then
                conf = YA_AMBIGUOUS: applied = False: reason = "SKIP:EXCEPTION"
            ElseIf Len(mO2N_B(r)) = 0 And k + 1 = wl Then
                If QuoteOpenBefore(s, ws) Then conf = YA_AMBIGUOUS: applied = mAmbigConvert: reason = "SKIP:QUOTE"
            End If
            If applied Then reason = ""
            AddCh ch, n, ws + k - 1, Mid$(w, k, 2), newT, "O2N:" & mO2N_Key(r), conf, applied, reason, ws, w, "", 0
        ElseIf normTutuq And Not used(k) And k > 1 And k < wl Then
            If IsAposChar(Mid$(w, k, 1)) And Mid$(w, k, 1) <> mTutuq Then
                If IsLetterCode(CodeAt(w, k - 1)) And IsLetterCode(CodeAt(w, k + 1)) Then
                    If Len(skipReason) = 0 And Len(foreign) = 0 Then
                        AddCh ch, n, ws + k - 1, Mid$(w, k, 1), mTutuq, "TUTUQ", YA_CERTAIN, True, "", ws, w, "", 0
                    End If
                End If
            End If
        End If
    Next k
    FillWordNew ch, first, n, w, ws
End Sub

'==============================================================================
' NEW LATIN -> OLD LATIN
'==============================================================================
' Only chunks that contain a new letter (o-umlaut, g-breve, s/c-cedilla) are examined.
Private Sub ScanNew2Old(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long)
    Dim L As Long, i As Long, cs As Long, ce As Long, lastCe As Long, mk() As Byte, p As Long, a As Long
    Dim ac As String, found As Boolean
    L = Len(s)
    If L = 0 Then Exit Sub
    ReDim mk(1 To L)
    For a = 1 To Len(mNewLetters)
        ac = Mid$(mNewLetters, a, 1)
        p = InStr(1, s, ac, vbBinaryCompare)
        Do While p > 0
            mk(p) = 1: found = True
            p = InStr(p + 1, s, ac, vbBinaryCompare)
        Loop
    Next a
    If Not found Then Exit Sub
    For i = 1 To L
        If mk(i) <> 0 Then
            If i > lastCe Then
                ChunkAround s, i, L, cs, ce
                ChunkN2O s, cs, ce, ch, n
                lastCe = ce
            End If
        End If
    Next i
End Sub

Private Sub ChunkN2O(ByRef s As String, ByVal cs As Long, ByVal ce As Long, ByRef ch() As YAChange, ByRef n As Long)
    Dim j As Long, ws As Long, chunk As String, pk As String
    chunk = Mid$(s, cs, ce - cs + 1)
    pk = ProtectKind(chunk)
    If Len(pk) > 0 Then
        If HasNewLetter(chunk) Then AddCh ch, n, cs, chunk, chunk, "PROTECT", YA_CERTAIN, False, "SKIP:" & pk, cs, chunk, chunk, 0
        Exit Sub
    End If
    j = cs
    Do While j <= ce
        If IsLetterCode(CodeAt(s, j)) Then
            ws = j
            Do While j <= ce
                If IsLetterCode(CodeAt(s, j)) Then
                    j = j + 1
                ElseIf j < ce And IsAposChar(Mid$(s, j, 1)) Then
                    If IsLetterCode(CodeAt(s, j + 1)) Then j = j + 1 Else Exit Do
                Else
                    Exit Do
                End If
            Loop
            WordN2O s, ws, j - 1, cs, ce, ch, n
        Else
            j = j + 1
        End If
    Loop
End Sub

Private Function HasNewLetter(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If InStr(1, mNewLetters, Mid$(t, i, 1), vbBinaryCompare) > 0 Then HasNewLetter = True: Exit Function
    Next i
End Function

Private Function N2OIndex(ByVal c As String) As Long
    Dim i As Long
    For i = 1 To mN2OCount
        If mN2O_Lc(i) = c Or mN2O_Uc(i) = c Then N2OIndex = i: Exit Function
    Next i
End Function

Private Sub WordN2O(ByRef s As String, ByVal ws As Long, ByVal we As Long, ByVal cs As Long, ByVal ce As Long, _
                    ByRef ch() As YAChange, ByRef n As Long)
    Dim w As String, k As Long, idx As Long, first As Long, nw As String, skipReason As String
    Dim foreign As Boolean, allUp As Boolean, c As String, out As String, cc As Long
    Dim conf As Long, applied As Boolean, reason As String

    w = Mid$(s, ws, we - ws + 1)
    If Not HasNewLetter(w) Then Exit Sub
    nw = NormWord(w)
    If mSkipCodes Then
        If IsCodeContext(s, ws, we, cs, ce) Then skipReason = "SKIP:CODE"
    End If
    If Len(skipReason) = 0 Then
        If InIgnore(nw) Then skipReason = "SKIP:IGNORE"
    End If
    ' letters that are neither ASCII nor new Uzbek letters (u-umlaut, dotless i ...)
    If mSkipForeign And Len(skipReason) = 0 And Not InForce(nw) Then
        For k = 1 To Len(w)
            cc = CodeAt(w, k)
            If IsLatinCode(cc) And cc > 127 Then
                If InStr(1, mNewLetters, Mid$(w, k, 1), vbBinaryCompare) = 0 Then foreign = True: Exit For
            End If
        Next k
    End If
    allUp = IsAllCaps(w)
    first = n + 1
    For k = 1 To Len(w)
        c = Mid$(w, k, 1)
        idx = N2OIndex(c)
        If idx > 0 Then
            If c = mN2O_Uc(idx) And c <> mN2O_Lc(idx) Then
                If allUp Then out = UpperX(mN2O_Ti(idx)) Else out = mN2O_Ti(idx)
            Else
                out = mN2O_Lo(idx)
            End If
            conf = YA_CERTAIN: applied = True: reason = ""
            If Len(skipReason) > 0 Then
                applied = False: reason = skipReason
            ElseIf foreign Then
                conf = YA_AMBIGUOUS: applied = mAmbigConvert: reason = IIf(applied, "", "SKIP:FOREIGN")
            End If
            AddCh ch, n, ws + k - 1, c, out, "N2O:" & mN2O_Lc(idx), conf, applied, reason, ws, w, "", 0
        End If
    Next k
    FillWordNew ch, first, n, w, ws
End Sub

'==============================================================================
' NEW LATIN -> CYRILLIC
'==============================================================================
Private Sub ScanNew2Cyr(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long)
    Dim L As Long, i As Long, cs As Long, ce As Long, j As Long, ws As Long, chunk As String, pk As String
    L = Len(s)
    i = 1
    Do While i <= L
        If IsSpaceCode(CodeAt(s, i)) Then
            i = i + 1
        Else
            cs = i
            Do While i <= L
                If IsSpaceCode(CodeAt(s, i)) Then Exit Do
                i = i + 1
            Loop
            ce = i - 1
            chunk = Mid$(s, cs, ce - cs + 1)
            pk = ProtectKind(chunk)
            If Len(pk) > 0 Then
                If HasLatinLetter(chunk) Then AddCh ch, n, cs, chunk, chunk, "PROTECT", YA_CERTAIN, False, "SKIP:" & pk, cs, chunk, chunk, 0
            Else
                j = cs
                Do While j <= ce
                    If IsLetterCode(CodeAt(s, j)) Then
                        ws = j
                        Do While j <= ce
                            If IsLetterCode(CodeAt(s, j)) Then
                                j = j + 1
                            ElseIf j < ce And IsAposChar(Mid$(s, j, 1)) Then
                                If IsLetterCode(CodeAt(s, j + 1)) Then j = j + 1 Else Exit Do
                            Else
                                Exit Do
                            End If
                        Loop
                        WordN2C s, ws, j - 1, cs, ce, ch, n
                    Else
                        j = j + 1
                    End If
                Loop
            End If
        End If
    Loop
End Sub

Private Function HasLatinLetter(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If IsLatinCode(CodeAt(t, i)) Then HasLatinLetter = True: Exit Function
    Next i
End Function

' Roman numeral written in capitals (I, IV, XXI, MCMXC ...)
Private Function IsRoman(ByVal w As String) As Boolean
    Dim i As Long, v As Long, cur As Long, nxt As Long, total As Long, canon As String, x As Long
    Dim vals As Variant, syms As Variant
    If Len(w) = 0 Or Len(w) > 15 Then Exit Function
    For i = 1 To Len(w)
        If InStr(1, "IVXLCDM", Mid$(w, i, 1), vbBinaryCompare) = 0 Then Exit Function
    Next i
    For i = 1 To Len(w)
        cur = RomanDigit(Mid$(w, i, 1))
        If i < Len(w) Then nxt = RomanDigit(Mid$(w, i + 1, 1)) Else nxt = 0
        If cur < nxt Then total = total - cur Else total = total + cur
    Next i
    If total <= 0 Or total >= 4000 Then Exit Function
    ' canonical form must give the same text (rejects words like "DIL", "VIL")
    vals = Array(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
    syms = Array("M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I")
    x = total
    For i = 0 To 12
        Do While x >= vals(i)
            canon = canon & syms(i)
            x = x - vals(i)
        Loop
    Next i
    IsRoman = (canon = w)
End Function

Private Function RomanDigit(ByVal c As String) As Long
    Select Case c
        Case "I": RomanDigit = 1
        Case "V": RomanDigit = 5
        Case "X": RomanDigit = 10
        Case "L": RomanDigit = 50
        Case "C": RomanDigit = 100
        Case "D": RomanDigit = 500
        Case "M": RomanDigit = 1000
    End Select
End Function

' Words that should stay Latin inside Cyrillic text (brands, English ...).
' In NEW Latin, "sh" / "ch" never occur in Uzbek words (they are s, c), so they
' also mark a foreign (or still old-alphabet) word.
Private Function ForeignMarkerN2C(ByVal w As String) As String
    Dim lw As String, i As Long, c As Long, m As Variant
    lw = LowerX(w)
    If InStr(1, lw, "q", vbBinaryCompare) > 0 Then Exit Function   ' q = Uzbek
    If HasNewLetter(w) Then Exit Function                         ' o-umlaut, s-cedilla ... = Uzbek
    ' letters that do not exist in the new Uzbek Latin alphabet
    For i = 1 To Len(lw)
        c = CodeAt(lw, i)
        If c = 99 Or c = 119 Then ForeignMarkerN2C = ChrW(c): Exit Function          ' c, w
        If IsLatinCode(c) And c > 127 Then ForeignMarkerN2C = Mid$(w, i, 1): Exit Function
    Next i
    ' digraphs that new Uzbek Latin never writes
    For Each m In Array("sh", "th", "ph")
        If InStr(1, lw, m, vbBinaryCompare) > 0 Then ForeignMarkerN2C = m: Exit Function
    Next m
    If mFCamel Then
        For i = 2 To Len(w)
            If IsLowerCode(CodeAt(w, i - 1)) And IsUpperCode(CodeAt(w, i)) Then ForeignMarkerN2C = "aA": Exit Function
        Next i
    End If
End Function

' [ToCyrillic] dictionary: returns the length of the matched beginning of the
' (normalised) word, 0 if none. Exact entries win over the longest prefix.
Private Function FindToCyr(ByVal nw As String, ByRef outCyr As String) As Long
    Dim i As Long, best As Long
    For i = 1 To mTCN
        If Not mTCPref(i) And nw = mTCKey(i) Then
            outCyr = mTCVal(i): FindToCyr = Len(nw): Exit Function
        End If
    Next i
    For i = 1 To mTCN
        If mTCPref(i) And Len(mTCKey(i)) > best And Len(mTCKey(i)) <= Len(nw) Then
            If Left$(nw, Len(mTCKey(i))) = mTCKey(i) Then
                best = Len(mTCKey(i)): outCyr = mTCVal(i)
            End If
        End If
    Next i
    FindToCyr = best
End Function

Private Function IsLatVowelAt(ByVal w As String, ByVal k As Long) As Boolean
    If k < 1 Or k > Len(w) Then Exit Function
    IsLatVowelAt = (InStr(1, mLatVowels, ChrW(LowerCode(CodeAt(w, k))), vbBinaryCompare) > 0)
End Function

' Case of the output follows the source letters.
Private Function CyrCase(ByVal out As String, ByVal src As String, ByVal allUp As Boolean) As String
    If allUp Then
        CyrCase = UpperX(out)
    ElseIf IsUpperCode(CodeAt(src, 1)) Then
        CyrCase = TitleX(out)
    Else
        CyrCase = out
    End If
End Function

Private Sub WordN2C(ByRef s As String, ByVal ws As Long, ByVal we As Long, ByVal cs As Long, ByVal ce As Long, _
                    ByRef ch() As YAChange, ByRef n As Long)
    Dim w As String, wl As Long, k As Long, nw As String, skipReason As String, foreign As String
    Dim allUp As Boolean, first As Long, outCyr As String, plen As Long, idx As Long, ln As Long
    Dim src As String, out As String, conf As Long, applied As Boolean, reason As String, useAlt As Boolean

    w = Mid$(s, ws, we - ws + 1)
    wl = Len(w)
    If Not HasLatinLetter(w) Then Exit Sub
    nw = NormWord(w)
    If mSkipCodes Then
        If IsCodeContext(s, ws, we, cs, ce) Then skipReason = "SKIP:CODE"
        If IsRoman(w) Then skipReason = "SKIP:CODE"
    End If
    If Len(skipReason) = 0 Then
        If InIgnore(nw) Then skipReason = "SKIP:IGNORE"
    End If
    If Len(skipReason) = 0 And mSkipForeign And Not InForce(nw) Then foreign = ForeignMarkerN2C(w)
    allUp = IsAllCaps(w)
    first = n + 1
    conf = YA_CERTAIN: applied = True: reason = ""
    If Len(skipReason) > 0 Then
        applied = False: reason = skipReason
    ElseIf Len(foreign) > 0 Then
        conf = YA_AMBIGUOUS: applied = mAmbigConvert
        If Not applied Then reason = "SKIP:FOREIGN"
    End If

    ' dictionary (whole word or beginning of the word)
    k = 1
    plen = FindToCyr(nw, outCyr)
    If plen > 0 Then
        src = Mid$(w, 1, plen)
        AddCh ch, n, ws, src, CyrCase(outCyr, src, allUp), "DICT:N2C", conf, applied, reason, ws, w, "", 0
        k = plen + 1
    End If

    Do While k <= wl
        src = Mid$(w, k, 1)
        If IsAposChar(src) Then
            ' tutuq between two letters
            If k > 1 And k < wl Then
                AddCh ch, n, ws + k - 1, src, mN2CTutuq, "N2C:'", conf, applied, reason, ws, w, "", 0
            End If
            k = k + 1
        ElseIf IsLatinCode(CodeAt(w, k)) Then
            idx = 0: ln = 0
            If k < wl Then
                If mN2C.Exists(LowerX(Mid$(w, k, 2))) Then idx = mN2C(LowerX(Mid$(w, k, 2))): ln = 2
            End If
            If idx = 0 Then
                If mN2C.Exists(LowerX(src)) Then idx = mN2C(LowerX(src)): ln = 1
            End If
            If idx > 0 Then
                src = Mid$(w, k, ln)
                useAlt = False
                Select Case mN2CRule(idx)
                    Case "E"     ' word start or after a vowel
                        useAlt = (k = 1) Or IsLatVowelAt(w, k - 1)
                    Case "YE"    ' after a consonant (not after a vowel / tutuq / at start)
                        If k > 1 Then useAlt = IsLatinCode(CodeAt(w, k - 1)) And Not IsLatVowelAt(w, k - 1)
                End Select
                If useAlt Then out = mN2CAlt(idx) Else out = mN2COut(idx)
                AddCh ch, n, ws + k - 1, src, CyrCase(out, src, allUp), "N2C:" & LowerX(src), conf, applied, reason, ws, w, "", 0
                k = k + ln
            Else
                k = k + 1                       ' letter without a rule (w ...): left as it is
            End If
        Else
            k = k + 1                           ' Cyrillic or other letters
        End If
    Loop
    FillWordNew ch, first, n, w, ws
End Sub

'==============================================================================
' CYRILLIC -> NEW LATIN
'==============================================================================
Private Sub ScanCyr2New(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long)
    Dim L As Long, ps As Long, pe As Long, isRus As Boolean
    L = Len(s)
    ps = 1
    Do While ps <= L
        pe = ps
        Do While pe <= L
            If IsParaBreakCode(CodeAt(s, pe)) Then Exit Do
            pe = pe + 1
        Loop
        If pe - 1 >= ps Then
            isRus = False
            If mRusDetect Then isRus = IsRussianSpan(s, ps, pe - 1)
            SpanCyr s, ps, pe - 1, isRus, ch, n
        End If
        ps = pe + 1
    Loop
End Sub

Private Sub SpanCyr(ByRef s As String, ByVal ps As Long, ByVal pe As Long, ByVal isRus As Boolean, _
                    ByRef ch() As YAChange, ByRef n As Long)
    Dim i As Long, cs As Long, ce As Long, j As Long, ws As Long, chunk As String, pk As String
    i = ps
    Do While i <= pe
        If IsSpaceCode(CodeAt(s, i)) Then
            i = i + 1
        Else
            cs = i
            Do While i <= pe
                If IsSpaceCode(CodeAt(s, i)) Then Exit Do
                i = i + 1
            Loop
            ce = i - 1
            chunk = Mid$(s, cs, ce - cs + 1)
            pk = ProtectKind(chunk)
            If Len(pk) > 0 Then
                If HasCyr(chunk) Then AddCh ch, n, cs, chunk, chunk, "PROTECT", YA_CERTAIN, False, "SKIP:" & pk, cs, chunk, chunk, ps
            Else
                j = cs
                Do While j <= ce
                    If IsLetterCode(CodeAt(s, j)) Then
                        ws = j
                        Do While j <= ce
                            If Not IsLetterCode(CodeAt(s, j)) Then Exit Do
                            j = j + 1
                        Loop
                        WordCyr s, ws, j - 1, cs, ce, isRus, ps, ch, n
                    Else
                        j = j + 1
                    End If
                Loop
            End If
        End If
    Loop
End Sub

Private Function HasCyr(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If IsCyrCode(CodeAt(t, i)) Then HasCyr = True: Exit Function
    Next i
End Function

Private Function IsCyrVowel(ByVal c As String) As Boolean
    If Len(c) <> 1 Then Exit Function
    IsCyrVowel = (InStr(1, mCyrVowels, ChrW(LowerCode(CodeOf(c))), vbBinaryCompare) > 0)
End Function

Private Function CyrOut(ByVal w As String, ByVal k As Long, ByVal idx As Long) As String
    Dim prevL As String, nextL As String, useAlt As Boolean
    If k > 1 Then prevL = ChrW(LowerCode(CodeAt(w, k - 1)))
    If k < Len(w) Then nextL = ChrW(LowerCode(CodeAt(w, k + 1)))
    Select Case mCyrRule(idx)
        Case "E"
            If k = 1 Then
                useAlt = True
            Else
                useAlt = IsCyrVowel(prevL) Or prevL = CY_HARD Or prevL = CY_SOFT
            End If
        Case "TS"
            If k > 1 Then useAlt = IsCyrVowel(prevL)
        Case "HARD"
            If Len(nextL) > 0 Then useAlt = (InStr(1, CY_IOTATED, nextL, vbBinaryCompare) > 0)
        Case "SOFT"
            useAlt = (nextL = CY_O)
    End Select
    If useAlt Then CyrOut = mCyrAlt(idx) Else CyrOut = mCyrOut(idx)
End Function

Private Sub WordCyr(ByRef s As String, ByVal ws As Long, ByVal we As Long, ByVal cs As Long, ByVal ce As Long, _
                    ByVal isRus As Boolean, ByVal grp As Long, ByRef ch() As YAChange, ByRef n As Long)
    Dim w As String, k As Long, c As String, idx As Long, out As String, first As Long
    Dim allUp As Boolean, skipReason As String, conf As Long, applied As Boolean, reason As String

    w = Mid$(s, ws, we - ws + 1)
    If Not HasCyr(w) Then Exit Sub
    If mSkipCodes Then
        If IsCodeContext(s, ws, we, cs, ce) Then skipReason = "SKIP:CODE"
    End If
    If Len(skipReason) = 0 Then
        If InIgnore(NormWord(w)) Then skipReason = "SKIP:IGNORE"
    End If
    allUp = IsAllCaps(w)
    first = n + 1
    For k = 1 To Len(w)
        c = Mid$(w, k, 1)
        If mCyr.Exists(c) Then
            idx = mCyr(c)
            out = CyrOut(w, k, idx)
            If IsUpperCode(CodeOf(c)) Then
                If allUp Then out = UpperX(out) Else out = TitleX(out)
            End If
            If out <> c Then
                conf = YA_CERTAIN: applied = True: reason = ""
                If Len(skipReason) > 0 Then
                    applied = False: reason = skipReason
                ElseIf isRus Then
                    conf = YA_AMBIGUOUS: applied = False: reason = "SKIP:RUSSIAN"
                End If
                AddCh ch, n, ws + k - 1, c, out, "C2N:" & mCyrLow(idx), conf, applied, reason, ws, w, "", grp
            End If
        End If
    Next k
    FillWordNew ch, first, n, w, ws
End Sub

' Russian detection for s(ps..pe). See [RussianWords] etc. in mapping.ini.
Private Function IsRussianSpan(ByRef s As String, ByVal ps As Long, ByVal pe As Long) As Boolean
    Dim i As Long, c As Long, cyr As Long, ru As Long, uz As Long, w As String, j As Long, e As Long, hit As Boolean
    For i = ps To pe
        c = CodeAt(s, i)
        If IsCyrCode(c) Then
            cyr = cyr + 1
            If InStr(1, mUzCyrLetters, ChrW(c), vbBinaryCompare) > 0 Then Exit Function
        End If
    Next i
    If cyr = 0 Then Exit Function
    i = ps
    Do While i <= pe
        If IsCyrCode(CodeAt(s, i)) Then
            j = i
            Do While j <= pe
                If Not IsCyrCode(CodeAt(s, j)) Then Exit Do
                j = j + 1
            Loop
            w = LowerX(Mid$(s, i, j - i))
            If mUzWords.Exists(w) Then
                uz = uz + 1
            ElseIf mRusWords.Exists(w) Then
                ru = ru + 1
            ElseIf InStr(1, w, CY_YERY, vbBinaryCompare) > 0 Or InStr(1, w, CY_SHCHA, vbBinaryCompare) > 0 Then
                ru = ru + 1
            Else
                hit = False
                For e = 1 To mRusEndN
                    If Len(w) > Len(mRusEnd(e)) + 1 Then
                        If Right$(w, Len(mRusEnd(e))) = mRusEnd(e) Then hit = True: Exit For
                    End If
                Next e
                If hit Then ru = ru + 1
            End If
            i = j
        Else
            i = i + 1
        End If
    Loop
    If uz > 0 And uz >= ru Then Exit Function
    IsRussianSpan = (ru > 0)
End Function

'==============================================================================
' CHECK (findings only)
'==============================================================================
Private Sub CheckScan(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long)
    Dim a() As YAChange, na As Long, b() As YAChange, nb As Long, t() As YAChange, nt As Long, i As Long

    ' 1) remaining old forms + ambiguous words
    ScanOld2New s, t, nt, False
    For i = 1 To nt
        With t(i)
            If .Confidence = YA_AMBIGUOUS Then
                AddCh a, na, .Pos, .OldText, .NewText, "CHK:AMBIG", YA_AMBIGUOUS, False, .Reason, .WordStart, .WordText, .WordNew, 0
            ElseIf .Applied Then
                AddCh a, na, .Pos, .OldText, .NewText, "CHK:OLD", YA_CERTAIN, False, "", .WordStart, .WordText, .WordNew, 0
            End If
        End With
    Next i
    ' 2) look-alike characters, homoglyphs and apostrophes (one sorted list)
    LookHomoAposScan s, b, nb
    ' merge both sorted lists
    MergeLists a, na, b, nb, ch, n
End Sub

Private Sub MergeLists(ByRef a() As YAChange, ByVal na As Long, ByRef b() As YAChange, ByVal nb As Long, _
                       ByRef out() As YAChange, ByRef n As Long)
    Dim i As Long, j As Long
    n = 0
    If na + nb = 0 Then Exit Sub
    ReDim out(1 To na + nb)
    i = 1: j = 1
    Do While i <= na Or j <= nb
        n = n + 1
        If j > nb Then
            out(n) = a(i): i = i + 1
        ElseIf i > na Then
            out(n) = b(j): j = j + 1
        ElseIf a(i).Pos <= b(j).Pos Then
            out(n) = a(i): i = i + 1
        Else
            out(n) = b(j): j = j + 1
        End If
    Loop
End Sub

Private Sub LookHomoAposScan(ByRef s As String, ByRef ch() As YAChange, ByRef n As Long)
    Dim L As Long, i As Long, ws As Long, we As Long, k As Long, c As Long, cs As String
    Dim lat As Long, cyr As Long, pLat As Long, pCyr As Long, latMajor As Boolean, fixCh As String
    Dim w As String, role As String, target As String, key As String

    L = Len(s)
    i = 1
    Do While i <= L
        c = CodeAt(s, i)
        If IsLetterCode(c) Then
            ' ---- a word: letters only
            ws = i
            Do While i <= L
                If Not IsLetterCode(CodeAt(s, i)) Then Exit Do
                i = i + 1
            Loop
            we = i - 1
            w = Mid$(s, ws, we - ws + 1)
            lat = 0: cyr = 0: pLat = 0: pCyr = 0
            For k = 1 To Len(w)
                c = CodeAt(w, k)
                cs = Mid$(w, k, 1)
                If IsCyrCode(c) Then
                    cyr = cyr + 1
                    If Not mHomoC2L.Exists(cs) Then pCyr = pCyr + 1
                ElseIf IsLatinCode(c) Then
                    lat = lat + 1
                    If Not mHomoL2C.Exists(cs) Then pLat = pLat + 1
                End If
            Next k
            ' look-alikes inside the word (pairs with combining marks first)
            k = 1
            Do While k <= Len(w)
                key = ""
                If mLookHasPairs And k < Len(w) Then
                    If IsCombiningCode(CodeAt(w, k + 1)) Then
                        If mLook.Exists(Mid$(w, k, 2)) Then key = Mid$(w, k, 2)
                    End If
                End If
                If Len(key) = 0 Then
                    If mLook.Exists(Mid$(w, k, 1)) Then key = Mid$(w, k, 1)
                End If
                If Len(key) > 0 Then
                    AddCh ch, n, ws + k - 1, key, mLook(key), "CHK:LOOKALIKE", YA_CERTAIN, False, "", ws, w, "", 0
                    ch(n).Fixable = True
                    k = k + Len(key)
                Else
                    ' homoglyph: minority script letter inside a mixed word
                    If lat > 0 And cyr > 0 Then
                        If pLat > pCyr Then
                            latMajor = True
                        ElseIf pCyr > pLat Then
                            latMajor = False
                        Else
                            latMajor = (lat >= cyr)
                        End If
                        c = CodeAt(w, k)
                        cs = Mid$(w, k, 1)
                        fixCh = ""
                        If latMajor And IsCyrCode(c) Then
                            If mHomoC2L.Exists(cs) Then fixCh = mHomoC2L(cs)
                            AddCh ch, n, ws + k - 1, cs, fixCh, "CHK:HOMOGLYPH", YA_CERTAIN, False, IIf(Len(fixCh) > 0, "", "NOFIX"), ws, w, "", 0
                            ch(n).Fixable = (Len(fixCh) > 0)
                        ElseIf (Not latMajor) And IsLatinCode(c) Then
                            If mHomoL2C.Exists(cs) Then fixCh = mHomoL2C(cs)
                            AddCh ch, n, ws + k - 1, cs, fixCh, "CHK:HOMOGLYPH", YA_CERTAIN, False, IIf(Len(fixCh) > 0, "", "NOFIX"), ws, w, "", 0
                            ch(n).Fixable = (Len(fixCh) > 0)
                        End If
                    End If
                    k = k + 1
                End If
            Loop
        ElseIf IsAposChar(Mid$(s, i, 1)) Then
            ' ---- apostrophe: modifier (after o/g) or tutuq (between letters)
            role = ""
            If i > 1 And i < L Then
                If IsModBase(Mid$(s, i - 1, 1)) And IsLetterCode(CodeAt(s, i - 1)) Then
                    role = "MOD"
                ElseIf IsLetterCode(CodeAt(s, i - 1)) And IsLetterCode(CodeAt(s, i + 1)) Then
                    role = "TUTUQ"
                End If
            ElseIf i > 1 Then
                If IsModBase(Mid$(s, i - 1, 1)) Then role = "MOD"
            End If
            If Len(role) > 0 Then
                key = role & "|" & Mid$(s, i, 1)
                mAposStats(key) = mAposStats(key) + 1
                If role = "MOD" Then target = mOldMod Else target = mTutuq
                If Mid$(s, i, 1) <> target Then
                    AddCh ch, n, i, Mid$(s, i, 1), target, "CHK:APOS", YA_CERTAIN, False, role, i, Mid$(s, i, 1), target, 0
                    ch(n).Fixable = True
                End If
            End If
            i = i + 1
        Else
            ' stand-alone look-alike that is not a letter (rare)
            If mLook.Exists(Mid$(s, i, 1)) Then
                AddCh ch, n, i, Mid$(s, i, 1), mLook(Mid$(s, i, 1)), "CHK:LOOKALIKE", YA_CERTAIN, False, "", i, Mid$(s, i, 1), "", 0
                ch(n).Fixable = True
            End If
            i = i + 1
        End If
    Loop
End Sub

' Keeps only fixable homoglyph / look-alike findings and marks them applied.
Private Sub KeepFixable(ByRef ch() As YAChange, ByRef n As Long)
    Dim i As Long, m As Long, lastEnd As Long
    m = 0: lastEnd = 0
    For i = 1 To n
        If ch(i).Fixable And (ch(i).RuleId = "CHK:LOOKALIKE" Or ch(i).RuleId = "CHK:HOMOGLYPH") Then
            If ch(i).Pos > lastEnd Then
                m = m + 1
                ch(m) = ch(i)
                ch(m).Applied = True
                lastEnd = ch(m).Pos + Len(ch(m).OldText) - 1
            End If
        End If
    Next i
    n = m
End Sub

'==============================================================================
' NORMALIZE APOSTROPHES
'   oldMode = True : modifier after o/g -> OldModifierChar, others -> tutuq
'   oldMode = False: every apostrophe between letters -> tutuq
'==============================================================================
Private Sub NormalizeScan(ByRef s As String, ByVal oldMode As Boolean, ByRef ch() As YAChange, ByRef n As Long)
    Dim L As Long, i As Long, cs As Long, ce As Long, j As Long, ws As Long, we As Long, k As Long
    Dim w As String, target As String, nw As String, isMod As Boolean, first As Long
    L = Len(s)
    i = 1
    Do While i <= L
        If IsSpaceCode(CodeAt(s, i)) Then
            i = i + 1
        Else
            cs = i
            Do While i <= L
                If IsSpaceCode(CodeAt(s, i)) Then Exit Do
                i = i + 1
            Loop
            ce = i - 1
            If Len(ProtectKind(Mid$(s, cs, ce - cs + 1))) = 0 Then
                j = cs
                Do While j <= ce
                    If IsLetterCode(CodeAt(s, j)) Then
                        ws = j
                        If oldMode Then
                            we = WordEndO2N(s, j, ce)
                        Else
                            we = j
                            Do While we + 1 <= ce
                                If IsLetterCode(CodeAt(s, we + 1)) Then
                                    we = we + 1
                                ElseIf we + 2 <= ce And IsAposChar(Mid$(s, we + 1, 1)) Then
                                    If IsLetterCode(CodeAt(s, we + 2)) Then we = we + 1 Else Exit Do
                                Else
                                    Exit Do
                                End If
                            Loop
                        End If
                        j = we + 1
                        w = Mid$(s, ws, we - ws + 1)
                        nw = NormWord(w)
                        If Not InIgnore(nw) Then
                            first = n + 1
                            For k = 2 To Len(w)
                                If IsAposChar(Mid$(w, k, 1)) Then
                                    isMod = False
                                    If oldMode Then isMod = IsModBase(Mid$(w, k - 1, 1))
                                    target = ""
                                    If isMod Then
                                        target = mOldMod
                                    ElseIf k < Len(w) Then
                                        If IsLetterCode(CodeAt(w, k - 1)) And IsLetterCode(CodeAt(w, k + 1)) Then target = mTutuq
                                    End If
                                    If Len(target) > 0 And Mid$(w, k, 1) <> target Then
                                        AddCh ch, n, ws + k - 1, Mid$(w, k, 1), target, "NORM:APOS", YA_CERTAIN, True, "", ws, w, "", 0
                                    End If
                                End If
                            Next k
                            FillWordNew ch, first, n, w, ws
                        End If
                    Else
                        j = j + 1
                    End If
                Loop
            End If
        End If
    Loop
End Sub
