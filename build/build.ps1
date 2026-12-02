<#
.SYNOPSIS
  Builds dist\YangiAlifbo.dotm (Word), dist\YangiAlifbo.xlam (Excel) and
  dist\YangiAlifbo.ppam (PowerPoint) from the text sources in src\, injects the
  ribbon XML and runs the converter tests.

.DESCRIPTION
  Needs Word, Excel and PowerPoint (2013 or newer) and "Trust access to the VBA project
  object model" (File > Options > Trust Center > Trust Center Settings >
  Macro Settings). See README.md.

  -AllowVbomTemporarily   switches that option on for the build only and
                          restores the previous value afterwards.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File build\build.ps1
#>
param(
    [switch]$SkipWord,
    [switch]$SkipExcel,
    [switch]$SkipPowerPoint,
    [switch]$SkipTests,
    [switch]$AllowVbomTemporarily,
    [int]$TestTimeoutSeconds = 300
)
$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $PSScriptRoot
$Dist = Join-Path $Root 'dist'
$Tmp = Join-Path $Root 'build\tmp'
New-Item -ItemType Directory -Force -Path $Dist, $Tmp | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

# ---------------------------------------------------------------- sources
$Shared = 'modChars', 'modSettings', 'modEmbedded', 'modConverter', 'modLang', 'modReport',
          'modResults', 'modTests', 'modRibbon', 'modBatch' | ForEach-Object { Join-Path $Root "src\shared\$_.bas" }
$Forms = 'frmSettings', 'frmResults', 'frmReview', 'frmBatch'
$WordMods = 'modWordStories', 'modWordVerify', 'modWordMain' | ForEach-Object { Join-Path $Root "src\word\$_.bas" }
$ExcelMods = 'modExcelScan', 'modExcelVerify', 'modExcelMain' | ForEach-Object { Join-Path $Root "src\excel\$_.bas" }
$ExcelClasses = @(Join-Path $Root 'src\excel\clsAppEvents.cls')
$PptMods = 'modPptScan', 'modPptVerify', 'modPptMain' | ForEach-Object { Join-Path $Root "src\powerpoint\$_.bas" }

# PowerPoint runs only once per user: a build would take over (and quit) a running PowerPoint
if (-not $SkipPowerPoint) {
# a PowerPoint that was just quit (previous script) may need a few seconds to exit
for ($wi = 0; $wi -lt 60 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $wi++) { Start-Sleep -Milliseconds 250 }
}
if (-not $SkipPowerPoint -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)) {
    throw 'Close PowerPoint first (the build starts its own PowerPoint and quits it), or use -SkipPowerPoint.'
}

$version = (Select-String -Path (Join-Path $Root 'src\shared\modSettings.bas') -Pattern 'YA_VERSION As String = "([^"]+)"').Matches[0].Groups[1].Value
Write-Host "Yangi Alifbo $version" -ForegroundColor Cyan

Write-Host 'Generating modEmbedded.bas ...'
& (Join-Path $Root 'tools\gen-embedded.ps1') -Root $Root

# ---------------------------------------------------------------- helpers
# Raw IDispatch access: the Office PIAs may hide VBIDE objects from PowerShell.
function Get-ComProp($o, [string]$name, [object[]]$a = $null) {
    # unary comma: never let PowerShell unroll a returned COM collection
    return , ([System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::GetProperty, $null, $o, $a))
}
function Set-ComProp($o, [string]$name, $value) {
    [void][System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::SetProperty, $null, $o, @($value))
}
function Invoke-ComMethod($o, [string]$name, [object[]]$a = @()) {
    # unwrap PSObjects, COM wants the raw .NET values
    $raw = [object[]]@($a | ForEach-Object { if ($_ -is [psobject]) { $_.psobject.BaseObject } else { $_ } })
    return , ([System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::InvokeMethod, $null, $o, $raw))
}

function Assert-Ascii([string]$path) {
    $bytes = [IO.File]::ReadAllBytes($path)
    for ($i = 0; $i -lt $bytes.Length; $i++) {
        if ($bytes[$i] -gt 126) { throw "Non-ASCII byte in $path at offset $i (the VBA editor is not Unicode-safe; use ChrW / \uXXXX)." }
    }
}

# VBA import needs CRLF line endings; copy to tmp with CRLF.
function Get-CrlfCopy([string]$path) {
    Assert-Ascii $path
    $t = [IO.File]::ReadAllText($path, [Text.Encoding]::ASCII)
    $t = ($t -replace "`r`n", "`n") -replace "`n", "`r`n"
    $dst = Join-Path $Tmp ([IO.Path]::GetFileName($path))
    [IO.File]::WriteAllText($dst, $t, [Text.Encoding]::ASCII)
    return $dst
}

function Set-CodeModule($component, [string]$codePath) {
    Assert-Ascii $codePath
    $code = [IO.File]::ReadAllText($codePath, [Text.Encoding]::ASCII)
    $code = ($code -replace "`r`n", "`n") -replace "`n", "`r`n"
    $cm = Get-ComProp $component 'CodeModule'
    $n = Get-ComProp $cm 'CountOfLines'
    if ($n -gt 0) { [void](Invoke-ComMethod $cm 'DeleteLines' @(1, $n)) }
    [void](Invoke-ComMethod $cm 'AddFromString' @($code))
}

function Import-Project($vbp, [string[]]$modules, [string[]]$classes) {
    $comps = Get-ComProp $vbp 'VBComponents'
    foreach ($m in $modules + $classes) {
        [void](Invoke-ComMethod $comps 'Import' @((Get-CrlfCopy $m)))
        Write-Host "  + $([IO.Path]::GetFileName($m))"
    }
    foreach ($f in $Forms) {
        $c = Invoke-ComMethod $comps 'Add' @(3)          # vbext_ct_MSForm
        Set-ComProp $c 'Name' $f
        Set-CodeModule $c (Join-Path $Root "src\shared\forms\$f.form.vba")
        Write-Host "  + $f (form)"
    }
}

function Get-Component($vbp, [string]$name) {
    return , (Invoke-ComMethod (Get-ComProp $vbp 'VBComponents') 'Item' @($name))
}

function Add-Ribbon([string]$package, [string]$xmlPath) {
    $zip = [IO.Compression.ZipFile]::Open($package, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $old = $zip.GetEntry('customUI/customUI14.xml'); if ($old) { $old.Delete() }
        $entry = $zip.CreateEntry('customUI/customUI14.xml')
        $bytes = [IO.File]::ReadAllBytes($xmlPath)
        $s = $entry.Open(); $s.Write($bytes, 0, $bytes.Length); $s.Close()
        $rels = $zip.GetEntry('_rels/.rels')
        $sr = New-Object IO.StreamReader($rels.Open()); $txt = $sr.ReadToEnd(); $sr.Close()
        if ($txt -notmatch 'customUI/customUI14\.xml') {
            $rel = '<Relationship Id="rYangiAlifboUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
            $txt = $txt -replace '</Relationships>', "$rel</Relationships>"
            $rels.Delete()
            $ne = $zip.CreateEntry('_rels/.rels')
            $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false)))
            $sw.Write($txt); $sw.Close()
        }
    } finally { $zip.Dispose() }
}

function Get-VbomKey([string]$app, [string]$ver) { "HKCU:\Software\Microsoft\Office\$ver\$app\Security" }

# Office version without starting the application (AccessVBOM is read at start-up,
# so it must be set BEFORE Word/Excel is launched).
function Get-OfficeVersion([string]$app) {
    foreach ($v in '16.0', '15.0') {
        if (Test-Path "HKLM:\SOFTWARE\Microsoft\Office\$v\$app") { return $v }
        if (Test-Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\$v\$app") { return $v }
        if (Test-Path "HKCU:\Software\Microsoft\Office\$v\$app") { return $v }
    }
    return '16.0'
}

function Test-Vbom([string]$app, [string]$ver) {
    $k = Get-VbomKey $app $ver
    if (-not (Test-Path $k)) { return $false }
    return ((Get-ItemProperty $k -ErrorAction SilentlyContinue).AccessVBOM -eq 1)
}

$restore = @()
function Enable-VbomIfNeeded([string]$app, [string]$ver) {
    if (Test-Vbom $app $ver) { return }
    if (-not $AllowVbomTemporarily) {
        throw @"
$app : "Trust access to the VBA project object model" is OFF.
Enable it in $app > File > Options > Trust Center > Trust Center Settings > Macro Settings,
or run build.ps1 -AllowVbomTemporarily (switches it on for the build and restores it afterwards).
"@
    }
    $k = Get-VbomKey $app $ver
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    $prev = (Get-ItemProperty $k -ErrorAction SilentlyContinue).AccessVBOM
    Set-ItemProperty -Path $k -Name AccessVBOM -Value 1 -Type DWord
    $script:restore += , @($k, $prev)
    Write-Host "  (AccessVBOM temporarily enabled for $app)" -ForegroundColor Yellow
}

function Restore-Vbom {
    foreach ($r in $script:restore) {
        if ($null -eq $r[1]) { Remove-ItemProperty -Path $r[0] -Name AccessVBOM -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $r[0] -Name AccessVBOM -Value $r[1] -Type DWord }
    }
    $script:restore = @()
}

function Release($o) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }

# ---------------------------------------------------------------- build
$dotm = Join-Path $Dist 'YangiAlifbo.dotm'
$xlam = Join-Path $Dist 'YangiAlifbo.xlam'
$ppam = Join-Path $Dist 'YangiAlifbo.ppam'
# the same PowerPoint project as a presentation: the tests open it (loading an
# .ppam would register it in the user's PowerPoint add-in list)
$pptm = Join-Path $Tmp 'YangiAlifbo_pp.pptm'
try {
    if (-not $SkipWord) {
        Write-Host 'Building Word add-in ...' -ForegroundColor Cyan
        Enable-VbomIfNeeded 'Word' (Get-OfficeVersion 'Word')
        $w = New-Object -ComObject Word.Application
        try {
            $w.Visible = $false
            $w.DisplayAlerts = 0
            $doc = $w.Documents.Add()
            $vbp = Get-ComProp $doc 'VBProject'
            Set-ComProp $vbp 'Name' 'YangiAlifbo'
            Import-Project $vbp ($Shared + $WordMods) @()
            try { Set-ComProp (Get-ComProp $doc 'BuiltInDocumentProperties' @('Title')) 'Value' "Yangi Alifbo $version" } catch { }
            if (Test-Path $dotm) { Remove-Item $dotm -Force }
            [void](Invoke-ComMethod $doc 'SaveAs2' @([string]$dotm, 15))     # wdFormatXMLTemplateMacroEnabled
            [void](Invoke-ComMethod $doc 'Close' @(0))
        } finally { $w.Quit([ref]0); Release $w }
        Add-Ribbon $dotm (Join-Path $Root 'src\ribbon\word_customUI14.xml')
        Write-Host "  -> $dotm" -ForegroundColor Green
    }

    if (-not $SkipExcel) {
        Write-Host 'Building Excel add-in ...' -ForegroundColor Cyan
        Enable-VbomIfNeeded 'Excel' (Get-OfficeVersion 'Excel')
        $x = New-Object -ComObject Excel.Application
        try {
            $x.Visible = $false
            $x.DisplayAlerts = $false
            $wb = $x.Workbooks.Add()
            $vbp = Get-ComProp $wb 'VBProject'
            Set-ComProp $vbp 'Name' 'YangiAlifboXL'
            Import-Project $vbp ($Shared + $ExcelMods) $ExcelClasses
            Set-CodeModule (Get-Component $vbp $wb.CodeName) (Join-Path $Root 'src\excel\ThisWorkbook.vba')
            Write-Host '  + ThisWorkbook'
            try {
                Set-ComProp (Get-ComProp $wb 'BuiltinDocumentProperties' @('Title')) 'Value' 'Yangi Alifbo'
                Set-ComProp (Get-ComProp $wb 'BuiltinDocumentProperties' @('Comments')) 'Value' "Yangi Alifbo $version - new Uzbek Latin alphabet"
            } catch { }
            if (Test-Path $xlam) { Remove-Item $xlam -Force }
            [void](Invoke-ComMethod $wb 'SaveAs' @([string]$xlam, 55))       # xlOpenXMLAddIn
            [void](Invoke-ComMethod $wb 'Close' @($false))
        } finally { $x.Quit(); Release $x }
        Add-Ribbon $xlam (Join-Path $Root 'src\ribbon\excel_customUI14.xml')
        Write-Host "  -> $xlam" -ForegroundColor Green
    }

    if (-not $SkipPowerPoint) {
        Write-Host 'Building PowerPoint add-in ...' -ForegroundColor Cyan
        Enable-VbomIfNeeded 'PowerPoint' (Get-OfficeVersion 'PowerPoint')
        $pp = New-Object -ComObject PowerPoint.Application
        try {
            $pres = Invoke-ComMethod (Get-ComProp $pp 'Presentations') 'Add' @(0)      # without a window
            $vbp = Get-ComProp $pres 'VBProject'
            Set-ComProp $vbp 'Name' 'YangiAlifboPP'
            Import-Project $vbp ($Shared + $PptMods) @()
            foreach ($f in $ppam, $pptm) { if (Test-Path $f) { Remove-Item $f -Force } }
            [void](Invoke-ComMethod $pres 'SaveAs' @([string]$pptm, 25))          # ppSaveAsOpenXMLPresentationMacroEnabled
            [void](Invoke-ComMethod $pres 'SaveAs' @([string]$ppam, 30))          # ppSaveAsOpenXMLAddin
            [void](Invoke-ComMethod $pres 'Close')
        } finally {
            # every reference must go, or the windowless PowerPoint stays alive
            Release $vbp; Release $pres; $vbp = $null; $pres = $null
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            [void](Invoke-ComMethod $pp 'Quit'); Release $pp; $pp = $null
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        }
        Add-Ribbon $ppam (Join-Path $Root 'src\ribbon\ppt_customUI14.xml')
        Write-Host "  -> $ppam" -ForegroundColor Green
    }
} finally {
    Restore-Vbom
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ---------------------------------------------------------------- tests
if (-not $SkipTests) {
    $corpus = Join-Path $Root 'tests\corpus.txt'
    $job = Start-Job -ArgumentList $xlam, $dotm, $pptm, $corpus, $SkipExcel.IsPresent, $SkipWord.IsPresent, $SkipPowerPoint.IsPresent -ScriptBlock {
        param($xlam, $dotm, $pptm, $corpus, $skipX, $skipW, $skipP)
        $res = @()
        if (-not $skipX) {
            $x = New-Object -ComObject Excel.Application
            try {
                $x.DisplayAlerts = $false
                [void]$x.Workbooks.Open([string]$xlam)
                $res += 'Excel: ' + [System.__ComObject].InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $x, @("'YangiAlifbo.xlam'!modTests.YA_API_RunTests", [string]$corpus))
            } finally { $x.Quit() }
        }
        if (-not $skipW) {
            $w = New-Object -ComObject Word.Application
            try {
                $w.DisplayAlerts = 0
                [void]$w.AddIns.Add($dotm, $true)
                $res += 'Word:  ' + $w.Run('modTests.YA_API_RunTests', [ref]$corpus)
            } finally { $w.Quit([ref]0) }
        }
        if (-not $skipP) {
            $im = [Reflection.BindingFlags]::InvokeMethod
            $pp = New-Object -ComObject PowerPoint.Application
            try {
                $pres = [System.__ComObject].InvokeMember('Open', $im, $null, $pp.Presentations, @([string]$pptm, -1, 0, 0))
                $res += 'PowerPoint: ' + [System.__ComObject].InvokeMember('Run', $im, $null, $pp, @('YangiAlifbo_pp.pptm!modTests.YA_API_RunTests', [string]$corpus))
                [void][System.__ComObject].InvokeMember('Close', $im, $null, $pres, @())
            } finally {
                $pres = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
                [void][System.__ComObject].InvokeMember('Quit', $im, $null, $pp, @())
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($pp); $pp = $null
                [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            }
        }
        $res
    }
    if (-not (Wait-Job $job -Timeout $TestTimeoutSeconds)) {
        Stop-Job $job
        throw "Tests did not finish within $TestTimeoutSeconds s (a VBA compile error dialog may be open in a hidden Office window)."
    }
    $out = @(Receive-Job $job 2>&1)
    Remove-Job $job
    $failed = ($out.Count -eq 0)
    if ($failed) { Write-Host 'Tests produced no output.' -ForegroundColor Red }
    foreach ($line in $out) {
        if ($line -match ':\s+PASS \d') { Write-Host $line -ForegroundColor Green }
        else { Write-Host $line -ForegroundColor Red; $failed = $true }
    }
    if ($failed) { throw 'Tests failed. See tests\corpus.result.txt' }
}
Write-Host "Done. Version $version" -ForegroundColor Cyan
