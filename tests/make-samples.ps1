<#
.SYNOPSIS
  Creates tests\samples\sample.docx and tests\samples\sample.xlsx: documents in
  old Uzbek Latin that exercise every document-safety rule (styles, sections,
  headers/footers incl. first page, footnotes, endnotes, nested + merged tables,
  text boxes, grouped shapes, comments, tracked changes, TOC / PAGE fields,
  hyperlinks, inline shapes, content controls, equations, bookmarks, hidden text,
  language tags; formulas, rich text, merged cells, protected sheet, chart,
  notes, pivot table, ListObject, validation list, header codes, names).
  Also tests\samples\check.docx with homoglyphs / look-alikes for "Check".
#>
$ErrorActionPreference = 'Stop'
# Excel parses number formats in the caller's culture: use en-US
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('en-US')
$dir = Join-Path $PSScriptRoot 'samples'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
function U([string]$s) { [regex]::Replace($s, '\\u([0-9A-Fa-f]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) }) }
function Invoke-Com($o, [string]$n, [object[]]$a) { [System.__ComObject].InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $o, $a) }

# ============================================================== Word
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Add()
    function NewPara([string]$text) {
        $d.Range().InsertParagraphAfter()
        $e = $d.Range(); $e.Collapse(0); $e.InsertAfter($text)
        return $d.Paragraphs($d.Paragraphs.Count).Range
    }
    $r = $d.Paragraphs(1).Range
    $r.Text = "O'zbekiston Respublikasi Davlat statistika qo'mitasi"
    $d.Paragraphs(1).Range.Style = $d.Styles.Item(-2)                    # Heading 1

    $p = NewPara 'TOC'
    [void]$d.TablesOfContents.Add($p, $true, 1, 3)

    $p = NewPara 'Toshkent shahri - poytaxt.'
    $p.Style = $d.Styles.Item(-1)
    $d.Range($p.Start, $p.Start + 2).Font.Italic = $true                 # "To" italic
    $d.Range($p.Start + 2, $p.Start + 4).Font.Bold = $true               # "sh" bold

    $p = NewPara 'Ikkinchi bob: choy va chorvachilik'
    $p.Style = $d.Styles.Item(-3)                                         # Heading 2

    $p = NewPara "Izohli matn: ma'lumotlar 2024-yil bo'yicha."
    [void]$d.Footnotes.Add($d.Range($p.End - 2, $p.End - 2), [Type]::Missing, (U "Manba: O'zbekiston statistikasi, Toshkent"))
    [void]$d.Endnotes.Add($d.Range($p.Start + 5, $p.Start + 5), [Type]::Missing, 'Oxirgi izoh: shahar')

    $p = NewPara 'Sharh berilgan so''z: tekshirish.'
    [void]$d.Comments.Add($d.Range($p.Start, $p.Start + 5), 'Sharh: tekshirish kerak, choy')

    $p = NewPara 'Sayt: '
    $a = $d.Range($p.End - 1, $p.End - 1)
    [void]$d.Hyperlinks.Add($a, 'http://www.shahar.uz/choy', '', '', 'Shahar sayti')

    $p = NewPara 'Kontrol: '
    $a = $d.Range($p.End - 1, $p.End - 1)
    $a.InsertAfter('Boshqarma nomi: Chilonzor')
    $cc = $d.ContentControls.Add(1, $d.Range($a.Start, $a.Start + 25))   # rich text
    $p = NewPara 'Bo''sh kontrol: '
    $a = $d.Range($p.End - 1, $p.End - 1)
    [void]$d.ContentControls.Add(0, $a)                                   # plain text, placeholder

    $p = NewPara 'x+y'
    [void]$d.OMaths.Add($d.Range($p.Start, $p.End - 1))

    $p = NewPara 'Manzil: Navoiy ko''chasi, 5-uy.'
    [void]$d.Bookmarks.Add('Manzil', $d.Range($p.Start + 8, $p.Start + 22))

    $p = NewPara 'Yashirin qism: maxfiy shartnoma.'
    $d.Range($p.Start + 15, $p.Start + 30).Font.Hidden = $true

    $pEn = NewPara 'Fish and chips shop'                                                  # English
    $p = NewPara 'Chicago, ChatGPT, SH-102, shahar@stat.uz, www.choy.uz'
    $pRu = NewPara (U '\u0413\u043E\u0441\u0443\u0434\u0430\u0440\u0441\u0442\u0432\u0435\u043D\u043D\u044B\u0439 \u043A\u043E\u043C\u0438\u0442\u0435\u0442')

    $p = NewPara 'Chiziq: '
    [void]$d.InlineShapes.AddHorizontalLineStandard($d.Range($p.End - 1, $p.End - 1))

    # tracked changes
    $p = NewPara 'Eskicha matn va yangi qo''shimcha.'
    $d.TrackRevisions = $true
    $d.Range($p.Start, $p.Start + 7).Delete() | Out-Null
    $e = $d.Range($p.End - 1, $p.End - 1); $e.InsertAfter(' Kech qo''shilgan.')
    $d.TrackRevisions = $false

    # table 3x3 with nested table and merged row
    $p = NewPara ''
    $t = $d.Tables.Add($p, 3, 3)
    $t.Borders.Enable = $true
    $t.Cell(1, 1).Range.Text = 'Shahar'
    $t.Cell(1, 2).Range.Text = 'Soni'
    $t.Cell(1, 3).Range.Text = 'Izoh'
    $t.Cell(2, 1).Range.Text = 'Chirchiq'
    $t.Cell(2, 2).Range.Text = '12'
    $nested = $t.Cell(2, 3).Tables.Add($t.Cell(2, 3).Range, 1, 2)
    $nested.Cell(1, 1).Range.Text = 'ichki jadval'
    $nested.Cell(1, 2).Range.Text = 'g''alla'
    $t.Cell(3, 1).Merge($t.Cell(3, 3))
    $t.Cell(3, 1).Range.Text = 'Birlashgan katak: jami ishchilar'

    $p = NewPara 'Oxirgi paragraf.'

    # text box + group
    $tb = $d.Shapes.AddTextbox(1, 300, 100, 150, 40)
    $tb.TextFrame.TextRange.Text = 'Matn maydonidagi so''z'
    $g1 = $d.Shapes.AddShape(1, 300, 200, 120, 30); $g1.TextFrame.TextRange.Text = 'Guruh: shahar'
    $g2 = $d.Shapes.AddShape(1, 300, 240, 120, 30); $g2.TextFrame.TextRange.Text = 'Guruh: choy'
    try { [void]$d.Shapes.Range([object[]]@($g1.Name, $g2.Name)).Group() } catch { Write-Warning "group: $($_.Exception.Message)" }

    # second section with different first page header
    $e = $d.Range(); $e.Collapse(0); $e.InsertBreak(2)                   # wdSectionBreakNextPage
    $e = $d.Range(); $e.Collapse(0); $e.InsertAfter('Ikkinchi bo''lim matni: shaharcha.')
    $s1 = $d.Sections.Item(1)
    $s1.Headers.Item(1).Range.Text = 'Choy hisoboti (sarlavha)'
    [void]$s1.Footers.Item(1).Range.Fields.Add($s1.Footers.Item(1).Range, 33)   # PAGE
    $s2 = $d.Sections.Item(2)
    $s2.Headers.Item(1).LinkToPrevious = $false
    $s2.PageSetup.DifferentFirstPageHeaderFooter = -1
    $s2.Headers.Item(1).Range.Text = 'Ikkinchi bo''lim sarlavhasi'
    $s2.Headers.Item(2).Range.Text = 'Birinchi sahifa sarlavhasi: shahar'
    $hs = $s1.Headers.Item(1).Shapes.AddTextbox(1, 400, 20, 120, 30)
    $hs.TextFrame.TextRange.Text = 'Sarlavhadagi shakl'
    $d.TablesOfContents.Item(1).Update()
    # whole document Uzbek (Latin), one English and one Russian paragraph
    $d.Content.LanguageID = 1091
    $pEn.LanguageID = 1033
    $pRu.LanguageID = 1049

    $out = Join-Path $dir 'sample.docx'
    if (Test-Path $out) { Remove-Item $out -Force }
    [void](Invoke-Com $d 'SaveAs2' @([string]$out, 16))
    $d.Close([ref]0)
    Write-Host "created $out"

    # ---- check.docx: problems for the Check function
    $d = $w.Documents.Add()
    $d.Range().Text = (U 'Toshkent \u0422o\u015Fkent To\u0219kent Tos\u0327kent ma''lumot ma\u02BClumot Chicago')
    $out = Join-Path $dir 'check.docx'
    if (Test-Path $out) { Remove-Item $out -Force }
    [void](Invoke-Com $d 'SaveAs2' @([string]$out, 16))
    $d.Close([ref]0)
    Write-Host "created $out"
} finally { $w.Quit([ref]0) }

# ============================================================== Excel
$x = New-Object -ComObject Excel.Application
$x.Visible = $false
$x.DisplayAlerts = $false
try {
    $wb = $x.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 4) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
    $ws = $wb.Worksheets.Item(1); $ws.Name = "Ma'lumot"
    $ws2 = $wb.Worksheets.Item(2); $ws2.Name = 'Himoya'
    $ws3 = $wb.Worksheets.Item(3); $ws3.Name = 'Jadval'
    $ws4 = $wb.Worksheets.Item(4); $ws4.Name = 'Pivot'

    $ws.Range('A1').Value2 = 'Toshkent shahri'
    $ws.Range('A2').Value2 = "Qo'qon choyxonasi"
    $ws.Range('A2').Characters(1, 6).Font.Bold = $true
    $ws.Range('A2').Characters(1, 6).Font.Color = 255
    $ws.Range('A3').Formula = '="Toshkent"&" shahar"'
    $ws.Range('A4').Value2 = 12345
    $ws.Range('A5').Value2 = 45352.5
    [void][System.__ComObject].InvokeMember('NumberFormat', [Reflection.BindingFlags]::SetProperty, $null, $ws.Range('A5'), @('0.00'), $null, [Globalization.CultureInfo]::GetCultureInfo('en-US'), $null)
    $ws.Range('A6').Value2 = '1-chorak'
    $ws.Range('A7').Value2 = $true
    $ws.Range('A8').Value2 = 'Birlashgan katak: shahar'
    $ws.Range('A8:C8').Merge()
    $ws.Range('A9').Value2 = "'Choy"
    $ws.Range('A10').Value2 = 'Chicago'
    $ws.Range('A11').Value2 = 'SH-102'
    $ws.Range('A12').Value2 = [string](U '\u0413\u043E\u0441\u0443\u0434\u0430\u0440\u0441\u0442\u0432\u0435\u043D\u043D\u044B\u0439 \u043A\u043E\u043C\u0438\u0442\u0435\u0442')
    $ws.Range('B1').Formula = '=LEN(A1)'
    $ws.Range('B2').Formula = '=A1&"-shahar"'
    $ws.Range('A13').Value2 = 'Shaxsiy hisob'
    $ws.Range('A13').NumberFormat = '@'
    [void]$ws.Range('A1').AddComment('Izoh: shahar markazi')
    $s = $ws.Shapes.AddTextbox(1, 300, 250, 200, 50)
    $s.TextFrame2.TextRange.Text = 'Shakl ichidagi matn'
    $s.TextFrame2.TextRange.Characters(1, 5).Font.Bold = -1
    $e1 = $ws.Shapes.AddTextbox(1, 520, 250, 120, 30); $e1.TextFrame2.TextRange.Text = 'Guruh: shahar'
    $e2 = $ws.Shapes.AddTextbox(1, 520, 290, 120, 30); $e2.TextFrame2.TextRange.Text = 'Guruh: choy'
    [void]$ws.Shapes.Range([object[]]@($e1.Name, $e2.Name)).Group()
    $ws.PageSetup.CenterHeader = '&"Arial,Bold"Choy hisoboti &P'
    $ws.Range('D1').Validation.Add(3, 1, 1, "Toshkent,Samarqand,Buxoro,Qo'qon")

    $ws2.Range('A1').Value2 = 'Shahar (himoyalangan)'
    $ws2.Protect()

    $ws3.Range('A1').Value2 = 'Shahar'; $ws3.Range('B1').Value2 = 'Soni'
    $ws3.Range('A2').Value2 = 'Toshkent'; $ws3.Range('B2').Value2 = 10
    $ws3.Range('A3').Value2 = 'Chirchiq'; $ws3.Range('B3').Value2 = 5
    $lo = $ws3.ListObjects.Add(1, $ws3.Range('A1:B3'), [Type]::Missing, 1)
    $lo.Name = 'Shaharlar'
    $ws3.Range('D1').Formula = '=SUM(Shaharlar[Soni])'
    [void]$wb.Names.Add('Hudud', '=Jadval!$A$2:$A$3')

    $co = $ws.ChartObjects().Add(300, 10, 300, 200)
    $co.Chart.SetSourceData($ws3.Range('A1:B3'))
    $co.Chart.HasTitle = $true
    $co.Chart.ChartTitle.Text = 'Choy ishlab chiqarish'

    $pc = $wb.PivotCaches().Create(1, 'Jadval!R1C1:R3C2')
    $pt = $pc.CreatePivotTable('Pivot!R3C1', 'PT1')
    $pt.PivotFields('Shahar').Orientation = 1
    [void]$pt.AddDataField($pt.PivotFields('Soni'))

    $out = Join-Path $dir 'sample.xlsx'
    if (Test-Path $out) { Remove-Item $out -Force }
    [void](Invoke-Com $wb 'SaveAs' @([string]$out, 51))
    $wb.Close($false)
    Write-Host "created $out"
} finally { $x.Quit() }
