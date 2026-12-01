Attribute VB_Name = "modChars"
'==============================================================================
' modChars - every special (non-ASCII) character used by Yangi Alifbo, plus
' Unicode-safe character classification and case helpers.
'
' The VBA editor is NOT Unicode-safe, so no literal non-ASCII character
' appears anywhere in the VBA source. All are built here with ChrW().
' Text resources use \uXXXX escapes and are decoded with Unesc().
'
' Shared module: identical in the Word and the Excel add-in.
'==============================================================================
Option Explicit

' --- new alphabet letters
Public U_G_BREVE As String      ' U+011E
Public L_G_BREVE As String      ' U+011F
Public U_O_UML As String        ' U+00D6
Public L_O_UML As String        ' U+00F6
Public U_S_CED As String        ' U+015E
Public L_S_CED As String        ' U+015F
Public U_C_CED As String        ' U+00C7
Public L_C_CED As String        ' U+00E7

' --- apostrophe family
Public AP_TURNED_COMMA As String ' U+02BB  modifier letter turned comma (o-ukalka)
Public AP_LSQUO As String        ' U+2018  left single quotation mark
Public AP_ASCII As String        ' U+0027  apostrophe
Public AP_GRAVE As String        ' U+0060  grave accent
Public AP_RSQUO As String        ' U+2019  right single quotation mark
Public AP_MODIFIER As String     ' U+02BC  modifier letter apostrophe (tutuq)
Public AP_ACUTE As String        ' U+00B4  acute accent

' --- misc
Public CH_MASK As String         ' U+FFFC  placeholder for masked (protected) characters
Public CH_NBSP As String         ' U+00A0
Public CH_ARROW As String        ' U+2192  arrow used in reports
Public CH_BOM As String          ' U+FEFF
Public CH_ELLIPSIS As String     ' U+2026

Private mInit As Boolean

'------------------------------------------------------------------------------
Public Sub Chars_Init()
    If mInit Then Exit Sub
    U_G_BREVE = ChrW(&H11E): L_G_BREVE = ChrW(&H11F)
    U_O_UML = ChrW(&HD6):    L_O_UML = ChrW(&HF6)
    U_S_CED = ChrW(&H15E):   L_S_CED = ChrW(&H15F)
    U_C_CED = ChrW(&HC7):    L_C_CED = ChrW(&HE7)

    AP_TURNED_COMMA = ChrW(&H2BB)
    AP_LSQUO = ChrW(&H2018)
    AP_ASCII = ChrW(&H27)
    AP_GRAVE = ChrW(&H60)
    AP_RSQUO = ChrW(&H2019)
    AP_MODIFIER = ChrW(&H2BC)
    AP_ACUTE = ChrW(&HB4)

    CH_MASK = ChrW(&HFFFC&)
    CH_NBSP = ChrW(&HA0)
    CH_ARROW = ChrW(&H2192)
    CH_BOM = ChrW(&HFEFF&)
    CH_ELLIPSIS = ChrW(&H2026)
    mInit = True
End Sub

'------------------------------------------------------------------------------
' Code point (0..65535) of the character at position i (1-based).
Public Function CodeAt(ByRef s As String, ByVal i As Long) As Long
    CodeAt = AscW(Mid$(s, i, 1)) And &HFFFF&
End Function

Public Function CodeOf(ByVal ch As String) As Long
    If Len(ch) = 0 Then CodeOf = 0 Else CodeOf = AscW(ch) And &HFFFF&
End Function

'------------------------------------------------------------------------------
' Character classes
'------------------------------------------------------------------------------
Public Function IsDigitCode(ByVal c As Long) As Boolean
    IsDigitCode = (c >= 48 And c <= 57)
End Function

Public Function IsLatinCode(ByVal c As Long) As Boolean
    Select Case c
        Case 65 To 90, 97 To 122: IsLatinCode = True
        Case &HC0 To &HD6, &HD8 To &HF6, &HF8 To &H24F: IsLatinCode = True
        Case &H1E00 To &H1EFF: IsLatinCode = True
        Case Else: IsLatinCode = False
    End Select
End Function

Public Function IsCyrCode(ByVal c As Long) As Boolean
    IsCyrCode = (c >= &H400 And c <= &H52F)
End Function

Public Function IsCombiningCode(ByVal c As Long) As Boolean
    IsCombiningCode = (c >= &H300 And c <= &H36F)
End Function

' Letters (any script we care about) incl. combining marks, which belong to
' the preceding letter. Apostrophes are NOT letters.
Public Function IsLetterCode(ByVal c As Long) As Boolean
    Select Case c
        Case 65 To 90, 97 To 122: IsLetterCode = True
        Case &HAA, &HB5, &HBA: IsLetterCode = True
        Case &HC0 To &HD6, &HD8 To &HF6, &HF8 To &H24F: IsLetterCode = True
        Case &H250 To &H2AF: IsLetterCode = True
        Case &H300 To &H36F: IsLetterCode = True
        Case &H370 To &H3FF: IsLetterCode = True
        Case &H400 To &H52F: IsLetterCode = True
        Case &H1E00 To &H1FFF: IsLetterCode = True
        Case Else: IsLetterCode = False
    End Select
End Function

' Word/paragraph separators. Chr(7) is the Word end-of-cell mark.
Public Function IsSpaceCode(ByVal c As Long) As Boolean
    Select Case c
        Case 7, 9, 10, 11, 12, 13, 32, &HA0: IsSpaceCode = True
        Case &H2000 To &H200B, &H2028, &H2029, &H202F, &H205F, &H3000: IsSpaceCode = True
        Case Else: IsSpaceCode = False
    End Select
End Function

Public Function IsParaBreakCode(ByVal c As Long) As Boolean
    Select Case c
        Case 7, 10, 12, 13, &H2029: IsParaBreakCode = True
        Case Else: IsParaBreakCode = False
    End Select
End Function

'------------------------------------------------------------------------------
' Case conversion with explicit tables for Latin-1, Latin Extended-A/B and
' Cyrillic, so the result never depends on the system code page.
'------------------------------------------------------------------------------
Public Function UpperCode(ByVal c As Long) As Long
    UpperCode = c
    Select Case c
        Case 97 To 122: UpperCode = c - 32
        Case &HE0 To &HF6, &HF8 To &HFE: UpperCode = c - 32
        Case &HFF: UpperCode = &H178
        Case &H100 To &H12F, &H132 To &H137, &H14A To &H177
            If (c Mod 2) = 1 Then UpperCode = c - 1
        Case &H131: UpperCode = 73                 ' dotless i -> I
        Case &H139 To &H148, &H179 To &H17E
            If (c Mod 2) = 0 Then UpperCode = c - 1
        Case &H1DE To &H1EF, &H1F8 To &H21F, &H222 To &H233
            If (c Mod 2) = 1 Then UpperCode = c - 1
        Case &H430 To &H44F: UpperCode = c - 32
        Case &H450 To &H45F: UpperCode = c - 80
        Case &H460 To &H481, &H48A To &H4BF, &H4D0 To &H52F
            If (c Mod 2) = 1 Then UpperCode = c - 1
        Case &H4C1 To &H4CE
            If (c Mod 2) = 0 Then UpperCode = c - 1
        Case &H4CF: UpperCode = &H4C0
        Case &H1E00 To &H1E95, &H1EA0 To &H1EFF
            If (c Mod 2) = 1 Then UpperCode = c - 1
    End Select
End Function

Public Function LowerCode(ByVal c As Long) As Long
    LowerCode = c
    Select Case c
        Case 65 To 90: LowerCode = c + 32
        Case &HC0 To &HD6, &HD8 To &HDE: LowerCode = c + 32
        Case &H178: LowerCode = &HFF
        Case &H100 To &H12F, &H132 To &H137, &H14A To &H177
            If (c Mod 2) = 0 Then LowerCode = c + 1
        Case &H130: LowerCode = 105                ' dotted I -> i
        Case &H139 To &H148, &H179 To &H17E
            If (c Mod 2) = 1 Then LowerCode = c + 1
        Case &H1DE To &H1EF, &H1F8 To &H21F, &H222 To &H233
            If (c Mod 2) = 0 Then LowerCode = c + 1
        Case &H410 To &H42F: LowerCode = c + 32
        Case &H400 To &H40F: LowerCode = c + 80
        Case &H460 To &H481, &H48A To &H4BF, &H4D0 To &H52F
            If (c Mod 2) = 0 Then LowerCode = c + 1
        Case &H4C1 To &H4CE
            If (c Mod 2) = 1 Then LowerCode = c + 1
        Case &H4C0: LowerCode = &H4CF
        Case &H1E00 To &H1E95, &H1EA0 To &H1EFF
            If (c Mod 2) = 0 Then LowerCode = c + 1
    End Select
End Function

Public Function IsUpperCode(ByVal c As Long) As Boolean
    IsUpperCode = (LowerCode(c) <> c)
End Function

Public Function IsLowerCode(ByVal c As Long) As Boolean
    IsLowerCode = (UpperCode(c) <> c)
End Function

Public Function UpperX(ByVal s As String) As String
    Dim i As Long, r As String
    r = s
    For i = 1 To Len(r)
        Mid$(r, i, 1) = ChrW(UpperCode(CodeAt(r, i)))
    Next i
    UpperX = r
End Function

Public Function LowerX(ByVal s As String) As String
    Dim i As Long, r As String
    r = s
    For i = 1 To Len(r)
        Mid$(r, i, 1) = ChrW(LowerCode(CodeAt(r, i)))
    Next i
    LowerX = r
End Function

' First letter upper, the rest lower ("yo" -> "Yo").
Public Function TitleX(ByVal s As String) As String
    If Len(s) = 0 Then TitleX = "": Exit Function
    TitleX = UpperX(Left$(s, 1)) & LowerX(Mid$(s, 2))
End Function

'------------------------------------------------------------------------------
' \uXXXX escapes  <->  characters
'------------------------------------------------------------------------------
Public Function Unesc(ByVal s As String) As String
    Dim p As Long, hexs As String, r As String, startAt As Long
    If InStr(1, s, "\u", vbBinaryCompare) = 0 Then Unesc = s: Exit Function
    startAt = 1
    r = ""
    Do
        p = InStr(startAt, s, "\u", vbBinaryCompare)
        If p = 0 Then
            r = r & Mid$(s, startAt)
            Exit Do
        End If
        hexs = Mid$(s, p + 2, 4)
        If Len(hexs) = 4 And IsHex4(hexs) Then
            r = r & Mid$(s, startAt, p - startAt) & ChrW(CLng("&H" & hexs))
            startAt = p + 6
        Else
            r = r & Mid$(s, startAt, p - startAt + 2)
            startAt = p + 2
        End If
    Loop
    Unesc = r
End Function

Private Function IsHex4(ByVal h As String) As Boolean
    Dim i As Long, c As String
    For i = 1 To 4
        c = UCase$(Mid$(h, i, 1))
        If InStr(1, "0123456789ABCDEF", c, vbBinaryCompare) = 0 Then Exit Function
    Next i
    IsHex4 = True
End Function

' Escape every non-ASCII character as \uXXXX (used when writing INI values).
Public Function EscU(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = CodeAt(s, i)
        If c < 32 Or c > 126 Then
            r = r & "\u" & Right$("0000" & Hex$(c), 4)
        Else
            r = r & ChrW(c)
        End If
    Next i
    EscU = r
End Function

' "U+02BC" style name of the first character.
Public Function UName(ByVal s As String) As String
    If Len(s) = 0 Then UName = "": Exit Function
    UName = "U+" & Right$("0000" & Hex$(CodeOf(Left$(s, 1))), 4)
End Function
