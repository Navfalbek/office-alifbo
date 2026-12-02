<#
.SYNOPSIS
  Developer check: builds one add-in, compiles the whole VBA project
  (Debug > Compile VBAProject) and reports the first compile error with its
  module and procedure. If everything compiles, runs the corpus tests.
  Output: build\tmp\devcheck.log

  -App Excel|Word|PowerPoint   which add-in to check (default Excel)
  -AllowVbomTemporarily  switches "Trust access to the VBA project object model"
                         on for the run and REMOVES the value afterwards
                         (back to the Office default = off).
#>
param([switch]$AllowVbomTemporarily, [switch]$NoBuild, [ValidateSet('Excel', 'Word', 'PowerPoint')][string]$App = 'Excel')
$ErrorActionPreference = 'Continue'
$Root = Split-Path -Parent $PSScriptRoot
$log = Join-Path $Root 'build\tmp\devcheck.log'
New-Item -ItemType Directory -Force -Path (Split-Path $log) | Out-Null
Set-Content -Path $log -Value '' -Encoding UTF8
function Write-Log([string]$s) { Write-Host $s; Add-Content -Path $log -Value $s -Encoding UTF8 }

$proc = @{ Excel = 'EXCEL'; Word = 'WINWORD'; PowerPoint = 'POWERPNT' }[$App]
if ($App -eq 'PowerPoint' -and (Get-Process POWERPNT -ErrorAction SilentlyContinue)) { Write-Host 'Close PowerPoint first.'; return }
$k = "HKCU:\Software\Microsoft\Office\16.0\$App\Security"
$before = @((Get-Process $proc -ErrorAction SilentlyContinue).Id)
$job = $null
try {
    if (-not $NoBuild) {
        if ($App -eq 'Excel') { & (Join-Path $Root 'build\build.ps1') -SkipWord -SkipPowerPoint -SkipTests -AllowVbomTemporarily:$AllowVbomTemporarily *> $null }
        elseif ($App -eq 'Word') { & (Join-Path $Root 'build\build.ps1') -SkipExcel -SkipPowerPoint -SkipTests -AllowVbomTemporarily:$AllowVbomTemporarily *> $null }
        else { & (Join-Path $Root 'build\build.ps1') -SkipWord -SkipExcel -SkipTests -AllowVbomTemporarily:$AllowVbomTemporarily *> $null }
        if (-not $?) { Write-Log 'build: FAILED'; return }
        Write-Log "build: ok ($App)"
    }
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    Add-Type -Namespace DevChk -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern bool PostMessage(System.IntPtr h, uint m, System.IntPtr w, System.IntPtr l);'
    if ($AllowVbomTemporarily) { Set-ItemProperty -Path $k -Name AccessVBOM -Value 1 -Type DWord }

    $corpus = Join-Path $Root 'tests\corpus.txt'
    $job = Start-Job -ArgumentList $App, $Root, $corpus -ScriptBlock {
        param($App, $Root, $corpus)
        function Get-ComP($o, $n, $a = $null) { return , ([System.__ComObject].InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $o, $a)) }
        function Invoke-ComM($o, $n, $a = @()) { return , ([System.__ComObject].InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $o, $a)) }
        if ($App -eq 'Excel') {
            $x = New-Object -ComObject Excel.Application
            try {
                $x.DisplayAlerts = $false
                [void]$x.Workbooks.Open((Join-Path $Root 'dist\YangiAlifbo.xlam'))
                $vbe = Get-ComP $x 'VBE'
                [void](Invoke-ComM (Invoke-ComM (Get-ComP $vbe 'CommandBars') 'FindControl' @(1, 578)) 'Execute')
                'COMPILED'
                Invoke-ComM $x 'Run' @("'YangiAlifbo.xlam'!modTests.YA_API_RunTests", $corpus)
            } catch { 'JOB ERROR: ' + $_.Exception.Message } finally { try { $x.Quit() } catch { } }
        } elseif ($App -eq 'PowerPoint') {
            $pp = New-Object -ComObject PowerPoint.Application
            try {
                $pres = Invoke-ComM (Get-ComP $pp 'Presentations') 'Open' @([string](Join-Path $Root 'build\tmp\YangiAlifbo_pp.pptm'), -1, 0, 0)
                $vbe = Get-ComP $pp 'VBE'
                # PowerPoint's VBE has no active project until one is set
                [void][System.__ComObject].InvokeMember('ActiveVBProject', [Reflection.BindingFlags]::SetProperty, $null, $vbe, @((Get-ComP $pres 'VBProject')))
                [void](Invoke-ComM (Invoke-ComM (Get-ComP $vbe 'CommandBars') 'FindControl' @(1, 578)) 'Execute')
                'COMPILED'
                Invoke-ComM $pp 'Run' @('YangiAlifbo_pp.pptm!modTests.YA_API_RunTests', [string]$corpus)
                [void](Invoke-ComM $pres 'Close')
            } catch { 'JOB ERROR: ' + $_.Exception.Message } finally { try { [void](Invoke-ComM $pp 'Quit') } catch { } }
        } else {
            $w = New-Object -ComObject Word.Application
            try {
                $w.DisplayAlerts = 0
                'step: open'
                $d = $w.Documents.Open([string](Join-Path $Root 'dist\YangiAlifbo.dotm'))
                'step: vbe'
                $vbe = Get-ComP $w 'VBE'
                $bars = Get-ComP $vbe 'CommandBars'
                'step: compile'
                [void](Invoke-ComM (Invoke-ComM $bars 'FindControl' @(1, 578)) 'Execute')
                'COMPILED'
                $w.Run('modTests.YA_API_RunTests', [ref]$corpus)
                $d.Close([ref]0)
            } catch { 'JOB ERROR: ' + $_.Exception.Message } finally { try { [void](Invoke-ComM $w 'Quit' @(0)) } catch { } }
        }
    }
    $root = [Windows.Automation.AutomationElement]::RootElement
    $deadline = (Get-Date).AddSeconds(240)
    $reported = $false
    while ((Get-Date) -lt $deadline -and $job.State -eq 'Running' -and -not $reported) {
        Start-Sleep -Milliseconds 800
        foreach ($p in @(Get-Process $proc -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })) {
            $cond = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$p.Id)
            foreach ($win in $root.FindAll([Windows.Automation.TreeScope]::Children, $cond)) {
                if ($win.Current.ClassName -ne '#32770') { continue }
                $items = @($win.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition))
                $static = @($items | Where-Object { $_.Current.ClassName -eq 'Static' -and $_.Current.Name })
                if ($static.Count -gt 0) {
                    Write-Log ('DIALOG: ' + (($static | ForEach-Object { $_.Current.Name }) -join ' | '))
                    $reported = $true
                }
            }
            if ($reported) {
                Start-Sleep -Milliseconds 500
                foreach ($w2 in $root.FindAll([Windows.Automation.TreeScope]::Children, $cond)) {
                    foreach ($e in $w2.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)) {
                        if ($e.Current.ClassName -eq 'VbaWindow' -or $e.Current.ControlType.ProgrammaticName -eq 'ControlType.ComboBox') {
                            Write-Log ('  at: ' + $e.Current.ClassName + ' ' + $e.Current.Name)
                        }
                    }
                }
            }
        }
    }
    if (-not $reported) {
        Wait-Job $job -Timeout 60 | Out-Null
        foreach ($r in @(Receive-Job $job 2>&1)) { Write-Log "RESULT: $r" }
    }
} finally {
    if ($job) { Stop-Job $job -ErrorAction SilentlyContinue; Remove-Job $job -Force -ErrorAction SilentlyContinue }
    foreach ($p in @(Get-Process $proc -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })) {
        Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
    }
    if ($AllowVbomTemporarily) { Remove-ItemProperty -Path $k -Name AccessVBOM -ErrorAction SilentlyContinue }
    Write-Log ('AccessVBOM now: ' + (Get-ItemProperty $k -ErrorAction SilentlyContinue).AccessVBOM)
    Write-Log 'devcheck: end'
}
