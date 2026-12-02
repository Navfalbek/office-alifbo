<#
.SYNOPSIS
  Integration test: converts tests\samples\sample.docx / .xlsx / .pptx through the
  BUILT add-ins (dist\) and checks, independently of the add-ins' own
  verification, that
    * the structure is identical (counts, field codes, formulas, merges, ...)
    * the expected letters changed - and only those
    * formatting inside words was kept
  Also runs "Check" on check.docx. Prints PASS/FAIL per check.
  Run tests\make-samples.ps1 first. Needs no special Office settings.
#>
param([switch]$SkipWord, [switch]$SkipExcel, [switch]$SkipPowerPoint)
$ErrorActionPreference = 'Stop'
# Excel parses number formats in the caller's culture: use en-US
[Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('en-US')
$root = Split-Path -Parent $PSScriptRoot
$samples = Join-Path $root 'tests\samples'
$outDir = Join-Path $root 'tests\out'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$script:fail = 0; $script:pass = 0
function U([string]$s) { [string]([regex]::Replace($s, '\\u([0-9A-Fa-f]{4})', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })) }
function Check([string]$name, [bool]$ok, [string]$detail = '') {
    if ($ok) { $script:pass++; Write-Host "PASS  $name" -ForegroundColor Green }
    else { $script:fail++; Write-Host "FAIL  $name  $detail" -ForegroundColor Red }
}
function Has([string]$hay, [string]$needle) { return ($hay.IndexOf($needle, [StringComparison]::Ordinal) -ge 0) }
function Invoke-Com($o, [string]$n, [object[]]$a) { [System.__ComObject].InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $o, $a) }

# ============================================================== WORD
if (-not $SkipWord) {
$inDoc = Join-Path $samples 'sample.docx'
$outDoc = Join-Path $outDir 'sample_yangi.docx'
if (Test-Path $outDoc) { Remove-Item $outDoc -Force }
$w = New-Object -ComObject Word.Application
$w.DisplayAlerts = 0
try {
    [void]$w.AddIns.Add((Join-Path $root 'dist\YangiAlifbo.dotm'), $true)
    $a1 = [string]$inDoc; $a2 = [string]$outDoc; $a3 = 1
    $res = $w.Run('modWordMain.YA_API_BatchConvertFile', [ref]$a1, [ref]$a2, [ref]$a3)
    Write-Host "Word convert: $res"
    Check 'Word: conversion result OK' ($res -like 'OK|*') $res

    function WordFacts($doc) {
        $f = [ordered]@{}
        $f.paragraphs = $doc.Paragraphs.Count
        $f.sections = $doc.Sections.Count
        $f.tables = $doc.Tables.Count
        $f.comments = $doc.Comments.Count
        $f.footnotes = $doc.Footnotes.Count
        $f.endnotes = $doc.Endnotes.Count
        $f.inlineshapes = $doc.InlineShapes.Count
        $f.shapes = $doc.Shapes.Count
        $f.contentcontrols = $doc.ContentControls.Count
        $f.equations = $doc.OMaths.Count
        $f.revisions = $doc.Revisions.Count
        $f.hyperlinks = (@($doc.Hyperlinks | ForEach-Object { $_.Address }) -join '|')
        $doc.Bookmarks.ShowHidden = $true
        $f.bookmarks = (@($doc.Bookmarks | ForEach-Object { $_.Name }) -join '|')
        $codes = @()
        $junk = $doc.Sections.Item(1).Headers.Item(1).Range.StoryType
        foreach ($st in $doc.StoryRanges) { $s = $st; while ($s) { foreach ($fl in $s.Fields) { $codes += $fl.Code.Text }; $s = $s.NextStoryRange } }
        $f.fieldcodes = ($codes -join '|')
        return $f
    }
    function AllText($doc) {
        $t = ''
        $junk = $doc.Sections.Item(1).Headers.Item(1).Range.StoryType
        foreach ($st in $doc.StoryRanges) {
            $s = $st
            while ($s) { $s.TextRetrievalMode.IncludeHiddenText = $true; $t += $s.Text + "`n"; $s = $s.NextStoryRange }
        }
        foreach ($sh in $doc.Shapes) { try { $t += $sh.TextFrame.TextRange.Text + "`n" } catch { } }
        foreach ($sh in $doc.Sections.Item(1).Headers.Item(1).Shapes) { try { $t += $sh.TextFrame.TextRange.Text + "`n" } catch { } }
        return $t
    }
    $d0 = $w.Documents.Open($inDoc, $false, $true)
    $d1 = $w.Documents.Open($outDoc, $false, $true)
    $f0 = WordFacts $d0; $f1 = WordFacts $d1
    foreach ($k in $f0.Keys) { Check "Word structure: $k" ($f0[$k] -eq $f1[$k]) "before=$($f0[$k]) after=$($f1[$k])" }
    $t1 = AllText $d1
    $t0 = AllText $d0
    $expect = @(
        "\u00D6zbekiston Respublikasi Davlat statistika q\u00F6mitasi",
        "To\u015Fkent \u015Fahri",
        "\u00D6zbekiston statistikasi, To\u015Fkent",
        "Oxirgi izoh: \u015Fahar",
        "\u015Earh: tek\u015Firi\u015F kerak, \u00E7oy",
        "\u015Eahar sayti",
        "Bo\u015Fqarma nomi: \u00C7ilonzor",
        "Navoiy k\u00F6\u00E7asi",
        "maxfiy \u015Fartnoma",
        "\u00C7ir\u00E7iq",
        "i\u00E7ki jadval",
        "\u011Falla",
        "Birla\u015Fgan katak: jami i\u015F\u00E7ilar",
        "Matn maydonidagi s\u00F6z",
        "Guruh: \u015Fahar",
        "\u00C7oy hisoboti (sarlavha)",
        "Birin\u00E7i sahifa sarlavhasi: \u015Fahar",
        "Sarlavhadagi \u015Fakl",
        "Ikkin\u00E7i bob: \u00E7oy va \u00E7orva\u00E7ilik"
    )
    foreach ($e in $expect) { $s = U $e; Check "Word text: $e" (Has $t1 $s) }
    $unchanged = @('Fish and chips shop', 'Chicago, ChatGPT, SH-102, shahar@stat.uz, www.choy.uz',
                   '\u0413\u043E\u0441\u0443\u0434\u0430\u0440\u0441\u0442\u0432\u0435\u043D\u043D\u044B\u0439 \u043A\u043E\u043C\u0438\u0442\u0435\u0442')
    foreach ($e in $unchanged) { $s = U $e; Check "Word unchanged: $e" ((Has $t1 $s) -and (Has $t0 $s)) }
    Check 'Word: hyperlink address unchanged' ($d1.Hyperlinks.Item(1).Address -eq 'http://www.shahar.uz/choy') $d1.Hyperlinks.Item(1).Address
    Check 'Word: bookmark kept and text converted' ($d1.Bookmarks.Item('Manzil').Range.Text -ceq (U 'Navoiy k\u00F6\u00E7as')) $d1.Bookmarks.Item('Manzil').Range.Text
    # formatting inside a word: "To" italic, the new letter bold, "kent" plain
    $rng = $d1.Content
    $found = $rng.Find.Execute((U 'To\u015Fkent \u015Fahri'))
    if ($found) {
        $st = $rng.Start
        Check 'Word format: T italic' ($d1.Range($st, $st + 1).Font.Italic -eq -1)
        Check 'Word format: s-cedilla bold (was "sh")' ($d1.Range($st + 2, $st + 3).Font.Bold -eq -1)
        Check 'Word format: k plain' ($d1.Range($st + 3, $st + 4).Font.Bold -eq 0)
    } else { Check 'Word format: word found' $false }
    $d0.Close([ref]0); $d1.Close([ref]0)

    # Check function
    $a1 = [string](Join-Path $samples 'check.docx')
    $chk = $w.Run('modWordMain.YA_API_CheckFile', [ref]$a1)
    Write-Host "Word check: $chk"
    foreach ($kind in 'CHK:OLD', 'CHK:HOMOGLYPH', 'CHK:LOOKALIKE', 'CHK:AMBIG', 'CHK:APOS') { Check "Word check finds $kind" (Has $chk $kind) }

    # ---- second stage: new Latin -> Cyrillic (direction 4) on the converted document
    $kDoc = Join-Path $outDir 'sample_kirill.docx'
    if (Test-Path $kDoc) { Remove-Item $kDoc -Force }
    $a1 = [string]$outDoc; $a2 = [string]$kDoc; $a3 = 4
    $res = $w.Run('modWordMain.YA_API_BatchConvertFile', [ref]$a1, [ref]$a2, [ref]$a3)
    Write-Host "Word to Cyrillic: $res"
    Check 'Word N2C: conversion result OK' ($res -like 'OK|*') $res
    $d1 = $w.Documents.Open($outDoc, $false, $true)
    $d2 = $w.Documents.Open($kDoc, $false, $true)
    $f1 = WordFacts $d1; $f2 = WordFacts $d2
    foreach ($k in $f1.Keys) { Check "Word N2C structure: $k" ($f1[$k] -eq $f2[$k]) "before=$($f1[$k]) after=$($f2[$k])" }
    $t2 = AllText $d2
    $expectK = @(
        '\u040E\u0437\u0431\u0435\u043A\u0438\u0441\u0442\u043E\u043D \u0420\u0435\u0441\u043F\u0443\u0431\u043B\u0438\u043A\u0430\u0441\u0438 \u0414\u0430\u0432\u043B\u0430\u0442 \u0441\u0442\u0430\u0442\u0438\u0441\u0442\u0438\u043A\u0430 \u049B\u045E\u043C\u0438\u0442\u0430\u0441\u0438',
        '\u0422\u043E\u0448\u043A\u0435\u043D\u0442 \u0448\u0430\u04B3\u0440\u0438',
        '\u040E\u0437\u0431\u0435\u043A\u0438\u0441\u0442\u043E\u043D \u0441\u0442\u0430\u0442\u0438\u0441\u0442\u0438\u043A\u0430\u0441\u0438, \u0422\u043E\u0448\u043A\u0435\u043D\u0442',
        '\u0427\u0438\u0440\u0447\u0438\u049B',
        '\u041C\u0430\u0442\u043D \u043C\u0430\u0439\u0434\u043E\u043D\u0438\u0434\u0430\u0433\u0438 \u0441\u045E\u0437',
        '\u0427\u043E\u0439 \u04B3\u0438\u0441\u043E\u0431\u043E\u0442\u0438 (\u0441\u0430\u0440\u043B\u0430\u0432\u04B3\u0430)'
    )
    foreach ($e in $expectK) { $s = U $e; Check "Word N2C text: $e" (Has $t2 $s) }
    foreach ($e in @('Fish and chips shop', 'Chicago, ChatGPT, SH-102, shahar@stat.uz, www.choy.uz')) { Check "Word N2C stays Latin: $e" (Has $t2 $e) }
    Check 'Word N2C: hyperlink address unchanged' ($d2.Hyperlinks.Item(1).Address -eq 'http://www.shahar.uz/choy') $d2.Hyperlinks.Item(1).Address
    $rng = $d2.Content
    if ($rng.Find.Execute((U '\u0422\u043E\u0448\u043A\u0435\u043D\u0442 \u0448\u0430\u04B3\u0440\u0438'))) {
        $st = $rng.Start
        Check 'Word N2C format: first letter italic' ($d2.Range($st, $st + 1).Font.Italic -eq -1)
        Check 'Word N2C format: sh-letter bold' ($d2.Range($st + 2, $st + 3).Font.Bold -eq -1)
    } else { Check 'Word N2C format: word found' $false }
    $d1.Close([ref]0); $d2.Close([ref]0)

    # ---- Review: convert, then accept every ambiguous item (positions shift after conversion)
    $rDoc = Join-Path $outDir 'sample_review.docx'
    if (Test-Path $rDoc) { Remove-Item $rDoc -Force }
    $a1 = [string]$inDoc; $a2 = [string]$rDoc; $a3 = 1
    $res = $w.Run('modWordMain.YA_API_ConvertAndReviewAll', [ref]$a1, [ref]$a2, [ref]$a3)
    Write-Host "Word review-all: $res"
    Check 'Word review: result OK and items applied' (($res -like 'OK|*') -and ([int]($res -split '\|')[2] -ge 1)) $res
    $d0 = $w.Documents.Open($inDoc, $false, $true)
    $d3 = $w.Documents.Open($rDoc, $false, $true)
    $f0 = WordFacts $d0; $f3 = WordFacts $d3
    foreach ($k in $f0.Keys) { Check "Word review structure: $k" ($f0[$k] -eq $f3[$k]) "before=$($f0[$k]) after=$($f3[$k])" }
    $t3 = AllText $d3
    Check 'Word review: foreign words converted on request' (Has $t3 (U '\u00C7icago, \u00C7atGPT')) ($t3.Substring([Math]::Max(0, $t3.IndexOf('icago') - 5), 30))
    Check 'Word review: normal conversion still there' (Has $t3 (U 'To\u015Fkent \u015Fahri'))
    $d0.Close([ref]0); $d3.Close([ref]0)
} finally { $w.Quit([ref]0) }

}
# ============================================================== EXCEL
if (-not $SkipExcel) {
$inX = Join-Path $samples 'sample.xlsx'
$outX = Join-Path $outDir 'sample_yangi.xlsx'
if (Test-Path $outX) { Remove-Item $outX -Force }
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false
try {
    [void]$x.Workbooks.Open([string](Join-Path $root 'dist\YangiAlifbo.xlam'))
    $res = Invoke-Com $x 'Run' @("'YangiAlifbo.xlam'!modExcelMain.YA_API_BatchConvertFile", [string]$inX, [string]$outX, 1)
    Write-Host "Excel convert: $res"
    Check 'Excel: conversion result OK' ($res -like 'OK|*') $res

    $b0 = $x.Workbooks.Open($inX, 0, $true)
    $b1 = $x.Workbooks.Open($outX, 0, $true)
    Check 'Excel: sheet names' ((@($b0.Worksheets | % { $_.Name }) -join '|') -eq (@($b1.Worksheets | % { $_.Name }) -join '|'))
    foreach ($i in 1..$b0.Worksheets.Count) {
        $s0 = $b0.Worksheets.Item($i); $s1 = $b1.Worksheets.Item($i)
        Check "Excel $($s0.Name): used range" ($s0.UsedRange.Address() -eq $s1.UsedRange.Address())
        $fa = @(); $fb = @()
        foreach ($c in $s0.UsedRange.Cells) { if ($c.HasFormula) { $fa += $c.Address() + '=' + $c.Formula } }
        foreach ($c in $s1.UsedRange.Cells) { if ($c.HasFormula) { $fb += $c.Address() + '=' + $c.Formula } }
        Check "Excel $($s0.Name): formulas byte-for-byte ($($fa.Count))" (($fa -join "`n") -ceq ($fb -join "`n"))
        $m0 = @(); $m1 = @()
        foreach ($c in $s0.UsedRange.Cells) { if ($c.MergeCells -and $c.Address() -eq $c.MergeArea.Cells.Item(1).Address()) { $m0 += $c.MergeArea.Address() } }
        foreach ($c in $s1.UsedRange.Cells) { if ($c.MergeCells -and $c.Address() -eq $c.MergeArea.Cells.Item(1).Address()) { $m1 += $c.MergeArea.Address() } }
        Check "Excel $($s0.Name): merged areas" (($m0 -join ',') -eq ($m1 -join ','))
        Check "Excel $($s0.Name): protection" ($s0.ProtectContents -eq $s1.ProtectContents)
        Check "Excel $($s0.Name): objects" ("$($s0.Shapes.Count)/$($s0.ListObjects.Count)/$($s0.PivotTables().Count)/$($s0.Comments.Count)" -eq "$($s1.Shapes.Count)/$($s1.ListObjects.Count)/$($s1.PivotTables().Count)/$($s1.Comments.Count)")
    }
    $ws = $b1.Worksheets.Item(1)
    Check 'Excel A1 plain text' ($ws.Range('A1').Value2 -ceq (U 'To\u015Fkent \u015Fahri')) $ws.Range('A1').Value2
    Check 'Excel A2 rich text' ($ws.Range('A2').Value2 -ceq (U 'Q\u00F6qon \u00E7oyxonasi')) $ws.Range('A2').Value2
    Check 'Excel A2 rich: first word still bold+red' (($ws.Range('A2').Characters(1, 5).Font.Bold -eq $true) -and ($ws.Range('A2').Characters(1, 5).Font.Color -eq 255))
    Check 'Excel A2 rich: second word not bold' ($ws.Range('A2').Characters(7, 5).Font.Bold -eq $false)
    Check 'Excel A3 formula result untouched' ($ws.Range('A3').Value2 -ceq 'Toshkent shahar')
    Check 'Excel A4 number' ($ws.Range('A4').Value2 -eq 12345)
    Check 'Excel A5 date format' ($ws.Range('A5').NumberFormat -eq $b0.Worksheets.Item(1).Range('A5').NumberFormat)
    Check 'Excel A6 1-chorak' ($ws.Range('A6').Value2 -ceq (U '1-\u00E7orak'))
    Check 'Excel A7 boolean' ($ws.Range('A7').Value2 -eq $true)
    Check 'Excel A8 merged text' ($ws.Range('A8').Value2 -ceq (U 'Birla\u015Fgan katak: \u015Fahar'))
    Check 'Excel A9 prefix kept' (($ws.Range('A9').Value2 -ceq (U '\u00C7oy')) -and ($ws.Range('A9').PrefixCharacter -eq "'"))
    Check 'Excel A10 foreign unchanged' ($ws.Range('A10').Value2 -ceq 'Chicago')
    Check 'Excel A11 code unchanged' ($ws.Range('A11').Value2 -ceq 'SH-102')
    Check 'Excel A12 Russian unchanged' ($ws.Range('A12').Value2 -ceq $b0.Worksheets.Item(1).Range('A12').Value2)
    Check 'Excel A13 text format kept' (($ws.Range('A13').Value2 -ceq (U '\u015Eaxsiy hisob')) -and ($ws.Range('A13').NumberFormat -eq '@'))
    Check 'Excel note' ($ws.Range('A1').Comment.Text() -ceq (U 'Izoh: \u015Fahar markazi')) $ws.Range('A1').Comment.Text()
    $shpText = $ws.Shapes.Item(1).TextFrame2.TextRange.Text
    Check 'Excel shape text' ($shpText -ceq (U '\u015Eakl i\u00E7idagi matn')) $shpText
    Check 'Excel shape: bold kept on first word' ($ws.Shapes.Item(1).TextFrame2.TextRange.Characters(1, 4).Font.Bold -eq -1)
    $grp = @($ws.Shapes | Where-Object { $_.Type -eq 6 })[0]
    Check 'Excel grouped shapes converted' (($grp.GroupItems.Item(1).TextFrame2.TextRange.Text -ceq (U 'Guruh: \u015Fahar')) -and ($grp.GroupItems.Item(2).TextFrame2.TextRange.Text -ceq (U 'Guruh: \u00E7oy')))
    Check 'Excel chart title' ($ws.ChartObjects(1).Chart.ChartTitle.Text -ceq (U '\u00C7oy i\u015Flab \u00E7iqari\u015F')) $ws.ChartObjects(1).Chart.ChartTitle.Text
    Check 'Excel header codes kept' ($ws.PageSetup.CenterHeader -ceq (U '&"Arial,Bold"\u00C7oy hisoboti &P')) $ws.PageSetup.CenterHeader
    $sep = $x.International(5); Check 'Excel validation list (4 items)' ($ws.Range('D1').Validation.Formula1 -ceq (U ('To\u015Fkent,Samarqand,Buxoro,Q\u00F6qon'.Replace(',', $sep)))) $ws.Range('D1').Validation.Formula1
    Check 'Excel protected sheet unchanged' ($b1.Worksheets.Item(2).Range('A1').Value2 -ceq 'Shahar (himoyalangan)')
    $wj = $b1.Worksheets.Item(3)
    Check 'Excel table header unchanged' ($wj.Range('A1').Value2 -ceq 'Shahar')
    Check 'Excel table body converted' (($wj.Range('A2').Value2 -ceq (U 'To\u015Fkent')) -and ($wj.Range('A3').Value2 -ceq (U '\u00C7ir\u00E7iq')))
    Check 'Excel structured reference formula' ($wj.Range('D1').Formula -ceq '=SUM(Shaharlar[Soni])') $wj.Range('D1').Formula
    Check 'Excel defined name' ($b1.Names.Item('Hudud').RefersTo -eq $b0.Names.Item('Hudud').RefersTo)
    $p0 = (@($b0.Worksheets.Item(4).UsedRange.Value2) -join '|'); $p1 = (@($b1.Worksheets.Item(4).UsedRange.Value2) -join '|')
    Check 'Excel pivot cells unchanged' ($p0 -ceq $p1)
    $b0.Close($false); $b1.Close($false)

    # ---- second stage: new Latin -> Cyrillic (direction 4) on the converted workbook
    $kX = Join-Path $outDir 'sample_kirill.xlsx'
    if (Test-Path $kX) { Remove-Item $kX -Force }
    $res = Invoke-Com $x 'Run' @("'YangiAlifbo.xlam'!modExcelMain.YA_API_BatchConvertFile", [string]$outX, [string]$kX, 4)
    Write-Host "Excel to Cyrillic: $res"
    Check 'Excel N2C: conversion result OK' ($res -like 'OK|*') $res
    $c1 = $x.Workbooks.Open($outX, 0, $true)
    $c2 = $x.Workbooks.Open($kX, 0, $true)
    foreach ($i in 1..$c1.Worksheets.Count) {
        $s1 = $c1.Worksheets.Item($i); $s2 = $c2.Worksheets.Item($i)
        $fa = @(); $fb = @()
        foreach ($c in $s1.UsedRange.Cells) { if ($c.HasFormula) { $fa += $c.Address() + '=' + $c.Formula } }
        foreach ($c in $s2.UsedRange.Cells) { if ($c.HasFormula) { $fb += $c.Address() + '=' + $c.Formula } }
        Check "Excel N2C $($s1.Name): formulas byte-for-byte" (($fa -join "`n") -ceq ($fb -join "`n"))
        Check "Excel N2C $($s1.Name): used range" ($s1.UsedRange.Address() -eq $s2.UsedRange.Address())
    }
    $ws = $c2.Worksheets.Item(1)
    Check 'Excel N2C A1' ($ws.Range('A1').Value2 -ceq (U '\u0422\u043E\u0448\u043A\u0435\u043D\u0442 \u0448\u0430\u04B3\u0440\u0438')) $ws.Range('A1').Value2
    Check 'Excel N2C A2 rich text' ($ws.Range('A2').Value2 -ceq (U '\u049A\u045E\u049B\u043E\u043D \u0447\u043E\u0439\u0445\u043E\u043D\u0430\u0441\u0438')) $ws.Range('A2').Value2
    Check 'Excel N2C A2 first word still bold' ($ws.Range('A2').Characters(1, 5).Font.Bold -eq $true)
    Check 'Excel N2C A10 foreign stays Latin' ($ws.Range('A10').Value2 -ceq 'Chicago')
    Check 'Excel N2C A11 code stays Latin' ($ws.Range('A11').Value2 -ceq 'SH-102')
    Check 'Excel N2C chart title' ($ws.ChartObjects(1).Chart.ChartTitle.Text -ceq (U '\u0427\u043E\u0439 \u0438\u0448\u043B\u0430\u0431 \u0447\u0438\u049B\u0430\u0440\u0438\u0448')) $ws.ChartObjects(1).Chart.ChartTitle.Text
    Check 'Excel N2C header codes kept' ($ws.PageSetup.CenterHeader -ceq (U '&"Arial,Bold"\u0427\u043E\u0439 \u04B3\u0438\u0441\u043E\u0431\u043E\u0442\u0438 &P')) $ws.PageSetup.CenterHeader
    $wj = $c2.Worksheets.Item(3)
    Check 'Excel N2C table body' (($wj.Range('A2').Value2 -ceq (U '\u0422\u043E\u0448\u043A\u0435\u043D\u0442')) -and ($wj.Range('A3').Value2 -ceq (U '\u0427\u0438\u0440\u0447\u0438\u049B')))
    $c1.Close($false); $c2.Close($false)
} finally { $x.Quit() }
# the saved file must keep a comma-separated list (one item per entry)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($outX); $sr = New-Object IO.StreamReader($z.GetEntry('xl/worksheets/sheet1.xml').Open()); $xml = $sr.ReadToEnd(); $sr.Close(); $z.Dispose()
$f1 = [regex]::Match($xml, '<formula1>(.*?)</formula1>').Groups[1].Value
Check 'Excel validation list stored with commas (xml)' ($f1 -ceq ('"' + (U 'To\u015Fkent,Samarqand,Buxoro,Q\u00F6qon') + '"')) $f1

}
# ============================================================== POWERPOINT
if (-not $SkipPowerPoint) {
# a PowerPoint that was just quit (previous script) may need a few seconds to exit
for ($wi = 0; $wi -lt 60 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $wi++) { Start-Sleep -Milliseconds 250 }
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'Close PowerPoint first (it runs only once; this test quits it), or use -SkipPowerPoint.' }
$inP = Join-Path $samples 'sample.pptx'
$outP = Join-Path $outDir 'sample_yangi.pptx'
$kirP = Join-Path $outDir 'sample_kirill.pptx'
$revP = Join-Path $outDir 'sample_review.pptx'
foreach ($f in $outP, $kirP, $revP) { if (Test-Path $f) { Remove-Item $f -Force } }
# the built project as a presentation (build\tmp): opening it does not register an add-in
$pptm = Join-Path $root 'build\tmp\YangiAlifbo_pp.pptm'
$im = [Reflection.BindingFlags]::InvokeMethod
$gpf = [Reflection.BindingFlags]::GetProperty
$pp = New-Object -ComObject PowerPoint.Application
function PRun([string]$macro, [object[]]$a) { [string][System.__ComObject].InvokeMember('Run', $im, $null, $pp, ([object[]](@("YangiAlifbo_pp.pptm!modPptMain.$macro") + $a))) }
function POpen([string]$p) { [System.__ComObject].InvokeMember('Open', $im, $null, $pp.Presentations, @([string]$p, -1, 0, 0)) }
function Get-PProp($o, [string]$n) { [System.__ComObject].InvokeMember($n, $gpf, $null, $o, $null) }
function PptShapeText($shp) {
    $t = ''
    if ($shp.Type -eq 6) { foreach ($g in $shp.GroupItems) { $t += (PptShapeText $g) }; return $t }
    if ((Get-PProp $shp 'HasTable') -eq -1) {
        $tb = $shp.Table
        for ($r = 1; $r -le $tb.Rows.Count; $r++) { for ($c = 1; $c -le $tb.Columns.Count; $c++) { $t += $tb.Cell($r, $c).Shape.TextFrame2.TextRange.Text + "`n" } }
        return $t
    }
    if ((Get-PProp $shp 'HasSmartArt') -eq -1) {
        $nodes = [System.__ComObject].InvokeMember('AllNodes', $gpf, $null, (Get-PProp $shp 'SmartArt'), $null)
        $cnt = [System.__ComObject].InvokeMember('Count', $gpf, $null, $nodes, $null)
        for ($i = 1; $i -le $cnt; $i++) { $t += ([System.__ComObject].InvokeMember('Item', [Reflection.BindingFlags]::InvokeMethod, $null, $nodes, @($i))).TextFrame2.TextRange.Text + "`n" }
        return $t
    }
    if ((Get-PProp $shp 'HasTextFrame') -eq -1) { if ($shp.TextFrame2.HasText -eq -1) { $t += $shp.TextFrame2.TextRange.Text + "`n" } }
    return $t
}
function PptAllText($pres) {
    $t = ''
    foreach ($s in $pres.Slides) {
        foreach ($shp in $s.Shapes) { $t += PptShapeText $shp }
        foreach ($shp in $s.NotesPage.Shapes) { $t += PptShapeText $shp }
    }
    foreach ($shp in $pres.SlideMaster.Shapes) { $t += PptShapeText $shp }
    return $t
}
function PptFacts($pres) {
    $f = [ordered]@{}
    $f.slides = $pres.Slides.Count
    foreach ($s in $pres.Slides) {
        $k = "slide$($s.SlideIndex)"
        $f["$k.shapes"] = (@($s.Shapes | ForEach-Object { $_.Name + ':' + $_.Type }) -join '|')
        $f["$k.links"] = (@($s.Hyperlinks | ForEach-Object { $_.Address }) -join '|')
        $f["$k.comments"] = $s.Comments.Count
        $f["$k.notes"] = $s.NotesPage.Shapes.Count
    }
    $f.master = (@($pres.SlideMaster.Shapes | ForEach-Object { $_.Name }) -join '|')
    $f.layouts = $pres.SlideMaster.CustomLayouts.Count
    return $f
}
function SubTitle($pres) { return $pres.Slides.Item(1).Shapes.Placeholders.Item(2).TextFrame2.TextRange }
try {
    $proj = POpen $pptm
    # ---- Old Latin -> New
    $res = PRun 'YA_API_BatchConvertFile' @([string]$inP, [string]$outP, 1)
    Write-Host "PowerPoint convert: $res"
    Check 'PowerPoint: conversion result OK' ($res -like 'OK|*') $res
    $p0 = POpen $inP; $p1 = POpen $outP
    $f0 = PptFacts $p0; $f1 = PptFacts $p1
    foreach ($k in $f0.Keys) { Check "PowerPoint structure: $k" ($f0[$k] -eq $f1[$k]) "before=$($f0[$k]) after=$($f1[$k])" }
    $t1 = PptAllText $p1
    foreach ($e in @(
        '\u00D6zbekiston Respublikasi Davlat statistika q\u00F6mitasi',
        'To\u015Fkent \u015Fahri - poytaxt.',
        'Ikkin\u00E7i bob: \u00E7oy va \u00E7orva\u00E7ilik',
        'Birin\u00E7i band: \u015Fahar',
        'Ikkin\u00E7i band: \u00C7ir\u00E7iq',
        '\u015Eahar', 'To\u015Fkent',
        'Guruh: \u015Fahar', 'Guruh: \u00E7oy',
        '\u015Eahar sayti',
        'Izoh: tek\u015Firi\u015F kerak, \u00E7oy',
        '\u015Eahar statistikasi',
        '\u015Eahar markazi', '\u00C7oyxona',
        '\u015Eahar logotipi')) {
        Check "PowerPoint text: $e" (Has $t1 (U $e))
    }
    foreach ($e in @('Fish and chips shop', 'Chicago, ChatGPT, SH-102, shahar@stat.uz, www.choy.uz')) {
        Check "PowerPoint unchanged: $e" (Has $t1 $e)
    }
    $st = SubTitle $p1
    Check 'PowerPoint format: T italic' ($st.Characters(1, 1).Font.Italic -eq -1)
    Check 'PowerPoint format: s-cedilla bold (was "sh")' ($st.Characters(3, 1).Font.Bold -eq -1)
    Check 'PowerPoint format: k plain' ($st.Characters(4, 1).Font.Bold -eq 0)
    $p0.Close(); $p1.Close()

    # ---- Check (nothing changed)
    $res = PRun 'YA_API_CheckFile' @([string]$inP)
    Write-Host "PowerPoint check: $res"
    Check 'PowerPoint check finds CHK:OLD' ($res -like 'OK|*CHK:OLD=*') $res

    # ---- New Latin -> Cyrillic
    $res = PRun 'YA_API_BatchConvertFile' @([string]$outP, [string]$kirP, 4)
    Write-Host "PowerPoint to Cyrillic: $res"
    Check 'PowerPoint N2C: conversion result OK' ($res -like 'OK|*') $res
    $p1 = POpen $outP; $p2 = POpen $kirP
    $f1 = PptFacts $p1; $f2 = PptFacts $p2
    foreach ($k in $f1.Keys) { Check "PowerPoint N2C structure: $k" ($f1[$k] -eq $f2[$k]) "before=$($f1[$k]) after=$($f2[$k])" }
    $t2 = PptAllText $p2
    foreach ($e in @(
        '\u040E\u0437\u0431\u0435\u043A\u0438\u0441\u0442\u043E\u043D \u0420\u0435\u0441\u043F\u0443\u0431\u043B\u0438\u043A\u0430\u0441\u0438 \u0414\u0430\u0432\u043B\u0430\u0442 \u0441\u0442\u0430\u0442\u0438\u0441\u0442\u0438\u043A\u0430 \u049B\u045E\u043C\u0438\u0442\u0430\u0441\u0438',
        '\u0422\u043E\u0448\u043A\u0435\u043D\u0442 \u0448\u0430\u04B3\u0440\u0438',
        '\u0427\u0438\u0440\u0447\u0438\u049B')) {
        Check "PowerPoint N2C text: $e" (Has $t2 (U $e))
    }
    foreach ($e in @('Fish and chips shop', 'Chicago, ChatGPT, SH-102, shahar@stat.uz, www.choy.uz')) {
        Check "PowerPoint N2C stays Latin: $e" (Has $t2 $e)
    }
    $st = SubTitle $p2
    Check 'PowerPoint N2C format: first letter italic' ($st.Characters(1, 1).Font.Italic -eq -1)
    Check 'PowerPoint N2C format: sh-letter bold' ($st.Characters(3, 1).Font.Bold -eq -1)
    $p1.Close(); $p2.Close()

    # ---- Review: convert, then accept every ambiguous item
    $res = PRun 'YA_API_ConvertAndReviewAll' @([string]$inP, [string]$revP, 1)
    Write-Host "PowerPoint review-all: $res"
    Check 'PowerPoint review: result OK and items applied' (($res -like 'OK|*') -and ([int]($res -split '\|')[2] -ge 1)) $res
    $p0 = POpen $inP; $p3 = POpen $revP
    $f0 = PptFacts $p0; $f3 = PptFacts $p3
    foreach ($k in $f0.Keys) { Check "PowerPoint review structure: $k" ($f0[$k] -eq $f3[$k]) "before=$($f0[$k]) after=$($f3[$k])" }
    $t3 = PptAllText $p3
    Check 'PowerPoint review: foreign words converted on request' (Has $t3 (U '\u00C7icago, \u00C7atGPT'))
    Check 'PowerPoint review: normal conversion still there' (Has $t3 (U 'To\u015Fkent \u015Fahri'))
    $p0.Close(); $p3.Close()
    $proj.Close()
} finally { [void][System.__ComObject].InvokeMember('Quit', $im, $null, $pp, @()) }
}
Write-Host ''
Write-Host "Integration: $script:pass passed, $script:fail failed" -ForegroundColor $(if ($script:fail -eq 0) { 'Green' } else { 'Red' })
if ($script:fail -gt 0) { exit 1 }
