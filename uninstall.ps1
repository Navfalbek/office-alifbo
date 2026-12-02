<#
.SYNOPSIS
  Removes the Yangi Alifbo add-ins of the current user.
  -RemoveSettings also deletes %APPDATA%\YangiAlifbo (settings, mapping, exceptions).
  Close Word, Excel and PowerPoint before running.
#>
param([switch]$RemoveSettings)
$ErrorActionPreference = 'Stop'
if (Get-Process WINWORD, EXCEL, POWERPNT -ErrorAction SilentlyContinue) { throw 'Close Word, Excel and PowerPoint first.' }

# Excel: unregister, then delete
$xlam = Join-Path $env:APPDATA 'Microsoft\AddIns\YangiAlifbo.xlam'
try {
    $x = New-Object -ComObject Excel.Application
    try {
        $x.DisplayAlerts = $false
        $wb = $x.Workbooks.Add()
        foreach ($ai in $x.AddIns) { if ($ai.Name -eq 'YangiAlifbo.xlam') { $ai.Installed = $false } }
        $wb.Close($false)
    } finally { $x.Quit() }
} catch { Write-Warning "Excel: $($_.Exception.Message)" }
foreach ($ver in '16.0', '15.0') {
    $opt = "HKCU:\Software\Microsoft\Office\$ver\Excel\Options"
    if (Test-Path $opt) {
        (Get-ItemProperty $opt).PSObject.Properties |
            Where-Object { $_.Name -match '^OPEN\d*$' -and $_.Value -like '*YangiAlifbo.xlam*' } |
            ForEach-Object { Remove-ItemProperty -Path $opt -Name $_.Name }
    }
}
if (Test-Path $xlam) { Remove-Item $xlam -Force; Write-Host "removed $xlam" }

# PowerPoint: unregister, then delete
foreach ($ver in '16.0', '15.0') {
    $key = "HKCU:\Software\Microsoft\Office\$ver\PowerPoint\AddIns\YangiAlifbo"
    if (Test-Path $key) { Remove-Item $key -Recurse -Force }
}
$ppam = Join-Path $env:APPDATA 'Microsoft\AddIns\YangiAlifbo.ppam'
if (Test-Path $ppam) { Remove-Item $ppam -Force; Write-Host "removed $ppam" }

# Word
$dotm = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\YangiAlifbo.dotm'
if (Test-Path $dotm) { Remove-Item $dotm -Force; Write-Host "removed $dotm" }

if ($RemoveSettings) {
    $cfg = Join-Path $env:APPDATA 'YangiAlifbo'
    if (Test-Path $cfg) { Remove-Item $cfg -Recurse -Force; Write-Host "removed $cfg" }
}
Write-Host 'Uninstalled.' -ForegroundColor Cyan
