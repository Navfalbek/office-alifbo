<#
.SYNOPSIS
  Times the conversion of tests\out\<Source>.docx and <Source>.xlsx through the
  built add-ins (batch API, verification on). Run tests\make-bigsamples.ps1 first.
  Output: tests\out\<Source>_d<Direction>.docx / .xlsx
  Example (new Latin -> Cyrillic on an already converted file):
    tests\benchmark.ps1 -Direction 4 -Source big_d1
#>
param([int]$Direction = 1, [string]$Source = 'big', [switch]$SkipWord, [switch]$SkipExcel)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'tests\out'

if (-not $SkipWord) {
    $w = New-Object -ComObject Word.Application
    $w.DisplayAlerts = 0
    try {
        [void]$w.AddIns.Add((Join-Path $root 'dist\YangiAlifbo.dotm'), $true)
        $a1 = [string](Join-Path $out "$Source.docx"); $a2 = [string](Join-Path $out "${Source}_d$Direction.docx"); $a3 = $Direction
        if (Test-Path $a2) { Remove-Item $a2 -Force }
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $res = $w.Run('modWordMain.YA_API_BatchConvertFile', [ref]$a1, [ref]$a2, [ref]$a3)
        $sw.Stop()
        "Word : {0,7:N1} s   {1}" -f $sw.Elapsed.TotalSeconds, $res
    } finally { $w.Quit([ref]0) }
}
if (-not $SkipExcel) {
    $x = New-Object -ComObject Excel.Application
    $x.DisplayAlerts = $false
    try {
        [void]$x.Workbooks.Open([string](Join-Path $root 'dist\YangiAlifbo.xlam'))
        $in = [string](Join-Path $out "$Source.xlsx"); $o = [string](Join-Path $out "${Source}_d$Direction.xlsx")
        if (Test-Path $o) { Remove-Item $o -Force }
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $res = [System.__ComObject].InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $x, @("'YangiAlifbo.xlam'!modExcelMain.YA_API_BatchConvertFile", $in, $o, $Direction))
        $sw.Stop()
        "Excel: {0,7:N1} s   {1}" -f $sw.Elapsed.TotalSeconds, $res
    } finally { $x.Quit() }
}
