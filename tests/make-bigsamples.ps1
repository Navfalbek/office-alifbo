<#
.SYNOPSIS
  Creates large benchmark files in tests\out\ (not committed):
    big.docx  - about 100+ pages of old-Latin Uzbek: 2000 paragraphs, 40 tables,
                60 footnotes, bold words, a TOC and page fields
    big.xlsx  - 3 sheets x 30 000 rows: text, numbers, formulas, some rich text
  Use with tests\benchmark.ps1.
#>
param([int]$Paragraphs = 2000, [int]$Rows = 30000, [string]$Name = 'big', [switch]$WordOnly)
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'out'
New-Item -ItemType Directory -Force -Path $out | Out-Null
function Invoke-Com($o, [string]$n, [object[]]$a) { [System.__ComObject].InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $o, $a) }

$sent = @(
    "O'zbekiston Respublikasi Davlat statistika qo'mitasi ma'lumotlariga ko'ra, {0}-yil {1}-chorakda Toshkent shahrida ishchilar soni {2} kishini tashkil etdi.",
    "Chilonzor va Shayxontohur tumanlarida g'alla yetishtirish {3} foizga oshdi, choy va sharbat ishlab chiqarish esa barqaror bo'ldi.",
    "Qishloq xo'jaligi korxonalarida o'rtacha oylik ish haqi {2} ming so'mni, ko'chmas mulk bo'yicha shartnomalar soni {1} mingni tashkil qildi.",
    "Hisobotda Microsoft Excel jadvallari, www.stat.uz sayti va SH-{3} kodli ko'rsatkichlar keltirilgan."
)

# ============================================================== Word
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Add()
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("Statistik axborotnoma`r")
    for ($i = 1; $i -le $Paragraphs; $i++) {
        $a = $sent[$i % 4] -f (2000 + $i % 25), (1 + $i % 4), (1000 + $i * 7), ($i % 97)
        $b = $sent[($i + 1) % 4] -f (2001 + $i % 25), (1 + ($i + 1) % 4), (2000 + $i * 3), ($i % 89)
        [void]$sb.Append("$a $b`r")
    }
    $d.Content.Text = $sb.ToString()
    $d.Paragraphs.Item(1).Range.Style = $d.Styles.Item(-2)
    # bold first word of every 10th paragraph (mixed formatting inside paragraphs)
    for ($i = 2; $i -le $d.Paragraphs.Count; $i += 10) {
        $r = $d.Paragraphs.Item($i).Range
        if ($r.End - $r.Start -gt 12) { $d.Range($r.Start, $r.Start + 11).Font.Bold = $true }
    }
    # tables
    $tbl = New-Object Text.StringBuilder
    for ($t = 1; $t -le 40; $t++) {
        [void]$tbl.Clear()
        [void]$tbl.Append("Hudud`tShahar`tIshchilar`tIzoh`r")
        for ($k = 1; $k -le 20; $k++) { [void]$tbl.Append("Chilonzor tumani`tToshkent`t$($k * 113)`tqo'shimcha ma'lumot yo'q`r") }
        $e = $d.Range(); $e.Collapse(0)
        $start = $e.Start
        $e.InsertAfter($tbl.ToString())
        $tr = $d.Range($start, $d.Content.End - 1)
        [void]$tr.ConvertToTable(1, 21, 4)
    }
    # footnotes
    for ($f = 1; $f -le 60; $f++) {
        $r = $d.Paragraphs.Item(1 + $f * 30).Range
        [void]$d.Footnotes.Add($d.Range($r.End - 2, $r.End - 2), [Type]::Missing, "Manba: Toshkent shahar statistika boshqarmasi, $f-son hisobot")
    }
    $s1 = $d.Sections.Item(1)
    $s1.Headers.Item(1).Range.Text = "Statistik axborotnoma - Toshkent shahri"
    [void]$s1.Footers.Item(1).Range.Fields.Add($s1.Footers.Item(1).Range, 33)
    $d.Content.LanguageID = 1033
    $file = Join-Path $out ($Name + '.docx')
    if (Test-Path $file) { Remove-Item $file -Force }
    [void](Invoke-Com $d 'SaveAs2' @([string]$file, 16))
    "big.docx: paragraphs=$($d.Paragraphs.Count) chars=$($d.Characters.Count) pages=$($d.ComputeStatistics(2))"
    $d.Close([ref]0)
} finally { $w.Quit([ref]0) }

# ============================================================== Excel
$x = New-Object -ComObject Excel.Application
$x.Visible = $false
$x.DisplayAlerts = $false
try {
    $wb = $x.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 3) { [void]$wb.Worksheets.Add() }
    $names = @("Toshkent shahri", "Chilonzor tumani", "Shayxontohur tumani", "Qo'qon shahri", "G'ijduvon tumani", "Samarqand", "1-chorak", "Chicago", "SH-102", "Buxoro")
    $texts = @("o'rtacha ish haqi", "g'alla yetishtirish", "choy ishlab chiqarish", "ko'chmas mulk", "ma'lumot yo'q", "jami", "sharbat")
    foreach ($s in 1..3) {
        $ws = $wb.Worksheets.Item($s)
        $arr = New-Object 'object[,]' $Rows, 3
        for ($r = 0; $r -lt $Rows; $r++) {
            $arr[$r, 0] = $names[($r + $s) % $names.Count]
            $arr[$r, 1] = ($r * 17) % 1000
            $arr[$r, 2] = $texts[($r * 3 + $s) % $texts.Count]
        }
        $ws.Range("A1").Resize($Rows, 3).Value2 = $arr
        $ws.Range("D1").Resize($Rows, 1).Formula = '=B1*2'
        $ws.Range("E1").Resize($Rows, 1).Formula = '=A1&" - "&C1'
        for ($r = 1; $r -le 200; $r++) { $ws.Cells.Item($r * 50, 1).Characters(1, 4).Font.Bold = $true }
    }
    $file = Join-Path $out ($Name + '.xlsx')
    if (Test-Path $file) { Remove-Item $file -Force }
    [void](Invoke-Com $wb 'SaveAs' @([string]$file, 51))
    "big.xlsx: sheets=3 rows=$Rows text cells=$($Rows * 2 * 3) formulas=$($Rows * 2 * 3)"
    $wb.Close($false)
} finally { $x.Quit() }
