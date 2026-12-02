<#
.SYNOPSIS
  Installs the Yangi Alifbo add-ins for the CURRENT user (no admin rights).

  Word : dist\YangiAlifbo.dotm -> %APPDATA%\Microsoft\Word\STARTUP  (loads automatically)
  Excel: dist\YangiAlifbo.xlam -> %APPDATA%\Microsoft\AddIns        (registered + loads automatically)
  PowerPoint: dist\YangiAlifbo.ppam -> %APPDATA%\Microsoft\AddIns   (registered + loads automatically)

  These folders are Office "trusted locations" by default, so the macros run
  without a security prompt. Close Word, Excel and PowerPoint before running.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File install.ps1
  powershell -ExecutionPolicy Bypass -File install.ps1 -WordOnly
#>
param([switch]$WordOnly, [switch]$ExcelOnly, [switch]$PowerPointOnly)
$ErrorActionPreference = 'Stop'
$dist = Join-Path $PSScriptRoot 'dist'
$only = $WordOnly -or $ExcelOnly -or $PowerPointOnly
$doWord = $WordOnly -or -not $only
$doExcel = $ExcelOnly -or -not $only
$doPpt = ($PowerPointOnly -or -not $only) -and (Test-Path (Join-Path $dist 'YangiAlifbo.ppam'))

if ($doWord -and (Get-Process WINWORD -ErrorAction SilentlyContinue)) { throw 'Close Word first (Word must not be running).' }
if ($doExcel -and (Get-Process EXCEL -ErrorAction SilentlyContinue)) { throw 'Close Excel first (Excel must not be running).' }
if ($doPpt -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)) { throw 'Close PowerPoint first (PowerPoint must not be running).' }

if ($doWord) {
    $src = Join-Path $dist 'YangiAlifbo.dotm'
    if (-not (Test-Path $src)) { throw "Not found: $src (run build\build.ps1 first)" }
    $startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
    New-Item -ItemType Directory -Force -Path $startup | Out-Null
    $dst = Join-Path $startup 'YangiAlifbo.dotm'
    Copy-Item $src $dst -Force
    Unblock-File $dst
    Write-Host "Word : $dst" -ForegroundColor Green
}

if ($doExcel) {
    $src = Join-Path $dist 'YangiAlifbo.xlam'
    if (-not (Test-Path $src)) { throw "Not found: $src (run build\build.ps1 first)" }
    $addins = Join-Path $env:APPDATA 'Microsoft\AddIns'
    New-Item -ItemType Directory -Force -Path $addins | Out-Null
    $dst = Join-Path $addins 'YangiAlifbo.xlam'
    Copy-Item $src $dst -Force
    Unblock-File $dst
    # register the add-in so that Excel loads it at every start
    $registered = $false
    try {
        $x = New-Object -ComObject Excel.Application
        try {
            $x.DisplayAlerts = $false
            $wb = $x.Workbooks.Add()                      # AddIns.Add needs an open workbook
            $ai = $x.AddIns.Add($dst, $false)
            $ai.Installed = $true
            $wb.Close($false)
            $registered = $true
        } finally { $x.Quit() }
    } catch {
        Write-Warning "COM registration failed: $($_.Exception.Message) - using the registry."
    }
    if (-not $registered) {
        $ver = if (Test-Path 'HKCU:\Software\Microsoft\Office\16.0\Excel') { '16.0' } else { '15.0' }
        $opt = "HKCU:\Software\Microsoft\Office\$ver\Excel\Options"
        New-Item -Path $opt -Force | Out-Null
        $props = (Get-ItemProperty $opt).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
        if (-not ($props | Where-Object { $_.Value -like '*YangiAlifbo.xlam*' })) {
            $i = 0
            while ($props | Where-Object { $_.Name -eq $(if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }) }) { $i++ }
            $name = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
            Set-ItemProperty -Path $opt -Name $name -Value ('"' + $dst + '"')
        }
    }
    Write-Host "Excel: $dst" -ForegroundColor Green
}

if ($doPpt) {
    $src = Join-Path $dist 'YangiAlifbo.ppam'
    $addins = Join-Path $env:APPDATA 'Microsoft\AddIns'
    New-Item -ItemType Directory -Force -Path $addins | Out-Null
    $dst = Join-Path $addins 'YangiAlifbo.ppam'
    Copy-Item $src $dst -Force
    Unblock-File $dst
    # PowerPoint loads the add-ins listed under ...\PowerPoint\AddIns at every start
    $ver = if (Test-Path 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint') { '16.0' } else { '15.0' }
    $key = "HKCU:\Software\Microsoft\Office\$ver\PowerPoint\AddIns\YangiAlifbo"
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty -Path $key -Name Path -Value $dst
    Set-ItemProperty -Path $key -Name AutoLoad -Value 1 -Type DWord
    Write-Host "PowerPoint: $dst" -ForegroundColor Green
}
Write-Host 'Installed. Start Word / Excel / PowerPoint: the "Yangi alifbo" tab appears on the ribbon.' -ForegroundColor Cyan
