<#
.SYNOPSIS
Run every stage of docs/EXCEL_EVIDENCE.md on the checked-out commit and write
one evidence record.

.DESCRIPTION
The runner of decision E1: a person starts it on the Excel host and stays at
it, Excel is visible throughout, and macros are enabled only through the
host's own trust mechanism. For the clean checkout of the candidate, it:
1. creates a new record folder, build\evidence-SHORTSHA-TIME of the checkout
   by default (Git ignores build\), and starts session.log there;
2. records the host and the security context as found: Windows, Excel version
   and build, Office bitness, the macro setting and "Trust access to the VBA
   project object model". It never changes any of them;
3. stage 1: builds the test workbook with tools\Build-Workbook.ps1;
4. stage 2: opens it with macros disabled and runs Debug > Compile
   VBAProject; when the result cannot be read, it asks the operator;
5. stages 3 and 4: reopens it afresh following the Trust Center macro setting
   (the operator clicks Enable Content if asked), reads the four Excel
   settings, runs TEST_Harness.TEST_Run, the injected run and a normal run
   again, reading the Tests table after each, and the settings again; then
   runs the example EXAMPLE_Rates.EXAMPLE_Rates_Run (#44) and keeps its lines
   for a section of its own, which is not a stage and does not change the
   result;
6. stage 5: closes the workbook without saving and checks that its SHA-256
   did not change;
7. stage 6: exports it with tools\Export-Workbook.ps1 and compares it with
   the commit (tools\components.py stage and compare);
8. stages 1, 2 and 6 again for the production build;
9. writes evidence.md, one outcome per stage with the lines that support it,
   and the security context again at the end.
The exit code is 0 only when every stage is PASS on 64-bit Excel; 2 when
every stage passed on 32-bit or undetermined Excel (best effort, not
certification); 1 otherwise.

.REQUIREMENTS
- Windows desktop Excel; Python 3.10+ with tools\requirements-build.txt.
- "Trust access to the VBA project object model" already on, for the build
  and the export. The script stops when it is off and never turns it on.
- A clean checkout of the commit to certify.

.EXAMPLE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-Workbook.ps1
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RecordDir,

    [Parameter(Mandatory = $false)]
    [string]$Operator = 'Repository owner, local Windows workstation',

    [Parameter(Mandatory = $false)]
    [string]$Python = 'python'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$RepoRoot = Split-Path -Parent $PSScriptRoot
$Utf8 = New-Object System.Text.UTF8Encoding $false
$InjectedCase = 'RATE-CONV-02'
$ExampleMacro = 'EXAMPLE_Rates.EXAMPLE_Rates_Run'
$ExampleExpected = 'EXAMPLE_Rates_Run: 4 of 4 as expected'
$CompileControlId = 578            # Debug > Compile VBAProject
$ForceDisable = 3                  # msoAutomationSecurityForceDisable
$ByUI = 2                          # msoAutomationSecurityByUI: the Trust Center decides
$Stages = [ordered]@{}
$Lines = New-Object System.Collections.Generic.List[string]

function Get-Stamp { (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz') }

function Write-Session([string]$Text) {
    $Line = '{0}  {1}' -f (Get-Date).ToString('HH:mm:ss'), $Text
    Write-Host $Line
    [System.IO.File]::AppendAllText($script:SessionLog, $Line + "`r`n", $Utf8)
}

function Set-Stage([string]$Key, [string]$Outcome, [string[]]$Evidence) {
    $script:Stages[$Key] = [ordered]@{ outcome = $Outcome; evidence = @($Evidence) }
    Write-Session "$Key -> $Outcome"
}

function Invoke-Native([string]$File, [string[]]$Arguments) {
    # Windows PowerShell turns native stderr into errors under 'Stop'; keep it as text.
    $Saved = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $Output = & $File @Arguments 2>&1 | ForEach-Object { [string]$_ }
    $Code = $LASTEXITCODE
    $ErrorActionPreference = $Saved
    foreach ($Line in $Output) { Write-Session "  $Line" }
    return [pscustomobject]@{ Code = $Code; Output = @($Output) }
}

function Invoke-Excel([scriptblock]$Call) {
    # Excel rejects COM calls while it is busy (RPC_E_CALL_REJECTED); retry for up to two minutes.
    $Deadline = (Get-Date).AddMinutes(2)
    while ($true) {
        try { return & $Call }
        catch {
            # RPC_E_CALL_REJECTED (0x80010001) and RPC_E_SERVERCALL_RETRYLATER (0x8001010A).
            $Busy = @(-2147418111, -2147417846) -contains $_.Exception.HResult -or $_.Exception.Message -match '0x80010001|0x8001010A'
            if (-not $Busy -or (Get-Date) -gt $Deadline) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
}

# Calls by name through IDispatch. PowerShell's COM adapter does not always expose the VBE
# objects of an out-of-process Excel: under strict mode, reading MainWindow from the VBE of
# Excel.Application stopped stage 2 on 2026-12-11 with "The property 'MainWindow' cannot be
# found on this object". The unary comma returns a collection (CommandBars) as one object:
# PowerShell would otherwise enumerate it into its items.
function Get-ComValue($Object, [string]$Name) {
    if ($null -eq $Object) { throw "Cannot read $Name of a missing COM object." }
    return ,([System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::GetProperty,
        $null, $Object.psobject.BaseObject, $null))
}

function Set-ComValue($Object, [string]$Name, $Value) {
    if ($null -eq $Object) { throw "Cannot set $Name of a missing COM object." }
    [void][System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::SetProperty,
        $null, $Object.psobject.BaseObject, @($Value.psobject.BaseObject))
}

function Invoke-ComMethod($Object, [string]$Name, [object[]]$Arguments) {
    if ($null -eq $Object) { throw "Cannot call $Name of a missing COM object." }
    return ,([System.__ComObject].InvokeMember($Name, [System.Reflection.BindingFlags]::InvokeMethod,
        $null, $Object.psobject.BaseObject, $Arguments))
}

function Get-Security {
    $Version = $null
    foreach ($Key in Get-ChildItem 'HKCU:\Software\Microsoft\Office' -ErrorAction SilentlyContinue) {
        if ($Key.PSChildName -match '^\d+\.\d+$' -and (Test-Path "$($Key.PSPath)\Excel")) { $Version = $Key.PSChildName }
    }
    $Warnings = $null; $Access = $null
    if ($Version) {
        foreach ($Root in 'HKCU:\Software\Policies\Microsoft\Office', 'HKCU:\Software\Microsoft\Office') {
            $Item = Get-ItemProperty -LiteralPath "$Root\$Version\Excel\Security" -ErrorAction SilentlyContinue
            if ($Item) {
                if ($null -eq $Warnings -and $Item.PSObject.Properties['VBAWarnings']) { $Warnings = $Item.VBAWarnings }
                if ($null -eq $Access -and $Item.PSObject.Properties['AccessVBOM']) { $Access = $Item.AccessVBOM }
            }
        }
    }
    $Macro = switch ($Warnings) {
        1 { 'Enable VBA macros' }
        2 { 'Disable VBA macros with notification' }
        3 { 'Disable VBA macros except digitally signed macros' }
        4 { 'Disable VBA macros without notification' }
        default { 'Disable VBA macros with notification (default; no setting found)' }
    }
    $Vbom = if ($Access -eq 1) { 'On' } else { 'Off' }
    return [pscustomobject]@{ Macro = $Macro; Vbom = $Vbom }
}

function Close-Excel($Excel, $Book) {
    if ($null -ne $Book) {
        try { $Book.Close($false) | Out-Null } catch { Write-Session "Could not close the workbook: $($_.Exception.Message)" }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Book)
    }
    if ($null -ne $Excel) {
        try { $Excel.Quit() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

function Invoke-Build([string]$Build, [string]$Workbook) {
    Write-Session "Stage 1 ($Build): tools\Build-Workbook.ps1"
    $Result = Invoke-Native 'powershell.exe' @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $PSScriptRoot 'Build-Workbook.ps1'), '-Build', $Build, '-OutputPath', $Workbook, '-Python', $Python)
    $Pass = @($Result.Output | Where-Object { $_ -like 'PASS:*' })
    if ($Result.Code -eq 0 -and $Pass.Count -eq 1 -and (Test-Path -LiteralPath ($Workbook + '.build.json'))) {
        Set-Stage "1 Clean build ($Build)" 'PASS' ($Pass + "Build record: $([System.IO.Path]::GetFileName($Workbook)).build.json")
        return $true
    }
    Set-Stage "1 Clean build ($Build)" 'FAIL' (@("Build-Workbook.ps1 exit code $($Result.Code)") + ($Result.Output | Select-Object -Last 5))
    return $false
}

function Invoke-Compile([string]$Build, [string]$Workbook) {
    Write-Session "Stage 2 ($Build): Debug > Compile VBAProject, macros disabled"
    $Excel = $null; $Book = $null
    try {
        $Excel = New-Object -ComObject Excel.Application
        $Excel.Visible = $true
        $Excel.AutomationSecurity = $ForceDisable
        $Book = Invoke-Excel { $Excel.Workbooks.Open($Workbook, 0, $true) }
        # The VBE is reached from the project, the object the builder already uses, by name.
        $Project = $Book.VBProject
        $Vbe = Get-ComValue $Project 'VBE'
        if ($null -eq $Vbe) { throw 'The VBE of the workbook project is not available.' }
        try { Set-ComValue (Get-ComValue $Vbe 'MainWindow') 'Visible' $true } catch { Write-Session "Could not show the VBE: $($_.Exception.Message)" }
        try { Set-ComValue $Vbe 'ActiveVBProject' $Project } catch { Write-Session "Could not select the project: $($_.Exception.Message)" }
        $Bars = Get-ComValue $Vbe 'CommandBars'
        $Control = Invoke-ComMethod $Bars 'FindControl' @(1, $CompileControlId)
        if ($null -eq $Control) { throw 'Debug > Compile VBAProject was not found in the VBE.' }
        Write-Host 'If a compile error dialog appears, copy its text, click OK and answer N below.'
        if (Get-ComValue $Control 'Enabled') { Invoke-Excel { Invoke-ComMethod $Control 'Execute' @() } | Out-Null }
        $Compiled = $false
        for ($I = 0; $I -lt 10 -and -not $Compiled; $I++) {
            Start-Sleep -Milliseconds 500
            $Compiled = -not (Get-ComValue (Invoke-ComMethod $Bars 'FindControl' @(1, $CompileControlId)) 'Enabled')
        }
        if ($Compiled) {
            Set-Stage "2 Compile ($Build)" 'PASS' @('Debug > Compile VBAProject completed; the command is greyed out')
        } else {
            Write-Host ''
            Write-Host 'The compile result could not be read. In the VBE window, choose Debug > Compile VBAProject.'
            $Answer = Read-Host 'Did it complete with no error dialog? (Y/N)'
            if ($Answer -match '^\s*y') {
                Set-Stage "2 Compile ($Build)" 'PASS' @('Debug > Compile VBAProject completed with no error, as the operator saw in the VBE')
            } else {
                $Text = Read-Host 'Paste the error text and the highlighted module and line'
                Set-Stage "2 Compile ($Build)" 'FAIL' @("Compile error, as the operator saw: $Text")
            }
        }
    } catch {
        Set-Stage "2 Compile ($Build)" 'FAIL' @("Stopped: $($_.Exception.Message)")
    } finally {
        Close-Excel $Excel $Book
    }
    return $Stages["2 Compile ($Build)"].outcome -eq 'PASS'
}

function Get-ExcelState($Excel) {
    return '{0}, {1}, {2}, {3}' -f $Excel.Calculation, $Excel.EnableEvents, $Excel.ScreenUpdating, $Excel.DisplayAlerts
}

function Get-Cases($Book) {
    $Header = $Book.Names.Item('Tests_Cases').RefersToRange
    $Rows = @()
    for ($R = 1; $R -le 1000; $R++) {
        $Id = [string]$Header.Offset($R, 0).Value2
        if ([string]::IsNullOrEmpty($Id)) { break }
        $Rows += [pscustomobject]@{
            Id = $Id; Outcome = [string]$Header.Offset($R, 1).Value2
            Injected = [string]$Header.Offset($R, 2).Value2; Message = [string]$Header.Offset($R, 3).Value2
        }
    }
    return $Rows
}

function Invoke-Harness([string]$Workbook) {
    Write-Session 'Stages 3 and 4: reopening the test workbook afresh, macros by the Trust Center setting'
    $Excel = $null; $Book = $null
    $Before = (Get-FileHash -LiteralPath $Workbook -Algorithm SHA256).Hash
    try {
        $Excel = New-Object -ComObject Excel.Application
        $Excel.Visible = $true
        $Excel.AutomationSecurity = $ByUI
        $Book = Invoke-Excel { $Excel.Workbooks.Open($Workbook) }
        $Macro = "'" + $Book.Name + "'!"
        while ($true) {
            try { [void](Invoke-Excel { $Excel.Run($Macro + 'PREPAY_DatasetRunId') }); break }
            catch {
                Write-Host ''
                Write-Host 'The macros are disabled. In the Excel window, click Enable Content in the message bar'
                Write-Host '(or File > Info > Enable Content), then press Enter here.'
                if ((Read-Host 'Press Enter to try again, or type Q to stop') -match '^\s*q') { throw 'Stopped by the operator: macros not enabled.' }
            }
        }
        Write-Session 'Macros enabled through the host trust mechanism'
        $StateBefore = Get-ExcelState $Excel
        $Normal = [string](Invoke-Excel { $Excel.Run($Macro + 'TEST_Harness.TEST_Run', '') })
        $Cases = @(Get-Cases $Book)
        $StateAfter = Get-ExcelState $Excel
        $Total = $Cases.Count
        $Status = [string]$Book.Names.Item('Tests_Status').RefersToRange.Value2
        $Table = @($Cases | ForEach-Object { "| $($_.Id) | $($_.Outcome) | $($_.Injected) | $($_.Message -replace '\|', '/') |" })
        $Script:CaseTable = @('| case_id | outcome | injected | message |', '| --- | --- | --- | --- |') + $Table
        $Smoke = @("TEST_Run: $Normal", "Tests_Status: $Status",
                   "Calculation, EnableEvents, ScreenUpdating, DisplayAlerts before: $StateBefore",
                   "Calculation, EnableEvents, ScreenUpdating, DisplayAlerts after: $StateAfter")
        $SmokePass = $Total -gt 0 -and $Normal -eq "$Total of $Total PASS" -and $StateBefore -eq $StateAfter -and
                     @($Cases | Where-Object { $_.Outcome -ne 'PASS' }).Count -eq 0
        Set-Stage '3 Smoke run' $(if ($SmokePass) { 'PASS' } else { 'FAIL' }) $Smoke

        $Injected = [string](Invoke-Excel { $Excel.Run($Macro + 'TEST_Harness.TEST_Run', $InjectedCase) })
        $InjectedCases = @(Get-Cases $Book)
        $Row = @($InjectedCases | Where-Object { $_.Id -eq $InjectedCase })
        $Others = @($InjectedCases | Where-Object { $_.Id -ne $InjectedCase -and $_.Outcome -ne 'PASS' })
        $Again = [string](Invoke-Excel { $Excel.Run($Macro + 'TEST_Harness.TEST_Run', '') })
        $Failure = @("Injected run: $Injected")
        if ($Row.Count -eq 1) { $Failure += "$InjectedCase row: $($Row[0].Outcome) | $($Row[0].Injected) | $($Row[0].Message)" }
        $Failure += "Normal run again: $Again"
        $FailurePass = $Injected -eq "$($Total - 1) of $Total PASS (injected failure in $InjectedCase)" -and
                       $Row.Count -eq 1 -and $Row[0].Outcome -eq 'FAIL' -and $Row[0].Message.StartsWith('INJECTED:') -and
                       $Others.Count -eq 0 -and $Again -eq "$Total of $Total PASS"
        Set-Stage '4 Failure path' $(if ($FailurePass) { 'PASS' } else { 'FAIL' }) $Failure

        # The example of #44 (examples\README.md): its own section of the record, not a stage.
        try {
            $Example = [string](Invoke-Excel { $Excel.Run($Macro + $ExampleMacro) })
            $Script:ExampleLines = @($Example -split "`n")
        } catch {
            $Script:ExampleLines = @("Stopped: $($_.Exception.Message)")
        }
        Write-Session "Example: $($Script:ExampleLines[-1])"
    } catch {
        foreach ($Key in '3 Smoke run', '4 Failure path') {
            if (-not $Stages.Contains($Key)) { Set-Stage $Key 'FAIL' @("Stopped: $($_.Exception.Message)") }
        }
    } finally {
        $Closed = $false
        if ($null -ne $Book) {
            try { $Book.Close($false) | Out-Null; $Closed = $true } catch { Write-Session "Could not close: $($_.Exception.Message)" }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Book)
            $Book = $null
        }
        Close-Excel $Excel $null
        $After = (Get-FileHash -LiteralPath $Workbook -Algorithm SHA256).Hash
        $Unchanged = $Before -eq $After
        Set-Stage '5 Cleanup' $(if ($Closed -and $Unchanged) { 'PASS' } else { 'FAIL' }) @(
            "Closed without saving: $Closed", "Workbook SHA-256 unchanged by the run: $Unchanged ($($After.ToLowerInvariant()))")
    }
}

function Invoke-RoundTrip([string]$Build, [string]$Workbook, [string]$Commit) {
    $Name = $Build.ToLowerInvariant()
    Write-Session "Stage 6 ($Build): export, stage and compare"
    $Export = Join-Path $RecordDir "export-$Name"
    $Stage = Join-Path $RecordDir "stage-$Name"
    $Result = Invoke-Native 'powershell.exe' @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
        (Join-Path $PSScriptRoot 'Export-Workbook.ps1'), '-WorkbookPath', $Workbook, '-OutputFolder', $Export)
    if ($Result.Code -eq 0) {
        $Result = Invoke-Native $Python @((Join-Path $PSScriptRoot 'components.py'), 'stage', '--build', $Name, '--commit', $Commit, '--out', $Stage)
    }
    if ($Result.Code -eq 0) {
        $Result = Invoke-Native $Python @((Join-Path $PSScriptRoot 'components.py'), 'compare',
            '--manifest', (Join-Path $Stage 'manifest.json'), '--export', $Export)
    }
    $Evidence = @($Result.Output | Select-Object -Last 3)
    $References = Join-Path $Export 'references.json'
    if (Test-Path -LiteralPath $References) {
        $Evidence += 'References: ' + ((Get-Content -LiteralPath $References -Raw | ConvertFrom-Json) -join ', ')
    }
    $Pass = $Result.Code -eq 0 -and @($Result.Output | Where-Object { $_ -like 'PASS:*' }).Count -eq 1
    Set-Stage "6 Source round trip ($Build)" $(if ($Pass) { 'PASS' } else { 'FAIL' }) $Evidence
}

# ----------------------------------------------------------------------------
# Candidate, record folder, host and security context as found
# ----------------------------------------------------------------------------
$Commit = (& git -C $RepoRoot rev-parse HEAD).Trim()
if ($LASTEXITCODE -ne 0 -or $Commit -notmatch '^[0-9a-f]{40}$') { throw "Cannot read the checked-out commit of $RepoRoot." }
$Dirty = & git -C $RepoRoot status --porcelain --untracked-files=no
if ($LASTEXITCODE -ne 0 -or $Dirty) { throw 'The checkout has uncommitted changes; certify only a clean checkout (git status).' }
if ([string]::IsNullOrWhiteSpace($RecordDir)) {
    $RecordDir = Join-Path $RepoRoot ('build\evidence-' + $Commit.Substring(0, 7) + '-' + (Get-Date).ToString('yyyyMMdd-HHmmss'))
}
$RecordDir = [System.IO.Path]::GetFullPath($RecordDir)
if ((Test-Path -LiteralPath $RecordDir) -and @(Get-ChildItem -LiteralPath $RecordDir -Force).Count -gt 0) {
    throw "The record folder is not empty: $RecordDir. A record is never overwritten."
}
New-Item -ItemType Directory -Force -Path $RecordDir | Out-Null
$script:SessionLog = Join-Path $RecordDir 'session.log'
$Started = Get-Stamp
Write-Session "Excel evidence run of candidate $Commit"
Write-Session "Record folder: $RecordDir"

$Os = Get-CimInstance -ClassName Win32_OperatingSystem
$OsText = '{0} (version {1}, build {2}), {3}' -f ($Os.Caption -replace '^Microsoft\s+', ''), $Os.Version, $Os.BuildNumber, $Os.OSArchitecture
$ClickToRun = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
$Bitness = 'unknown'
if ($ClickToRun -and $ClickToRun.PSObject.Properties['Platform']) {
    $Bitness = switch ($ClickToRun.Platform) { 'x64' { '64-bit' } 'x86' { '32-bit' } default { 'unknown' } }
}
$Probe = New-Object -ComObject Excel.Application
$ExcelText = 'Excel {0} (build {1})' -f $Probe.Version, $Probe.Build
if ($Bitness -eq 'unknown' -and $Os.OSArchitecture -match '64') {
    # Without a Click-to-Run record, the install folder tells: 32-bit Office sits under Program Files (x86).
    $ExcelPath = [string]$Probe.Path
    $X86 = ${env:ProgramFiles(x86)}
    if ($X86 -and $ExcelPath.StartsWith($X86, [System.StringComparison]::OrdinalIgnoreCase)) { $Bitness = '32-bit' }
    elseif ($env:ProgramW6432 -and $ExcelPath.StartsWith($env:ProgramW6432, [System.StringComparison]::OrdinalIgnoreCase)) { $Bitness = '64-bit' }
}
if ($ClickToRun -and $ClickToRun.PSObject.Properties['VersionToReport']) { $ExcelText += ", version $($ClickToRun.VersionToReport)" }
Close-Excel $Probe $null
$SecurityStart = Get-Security
$PythonVersion = (Invoke-Native $Python @('--version')).Output -join ' '
Write-Session "Host: $ExcelText, $Bitness; Windows $OsText; $PythonVersion"
Write-Session "Security as found: macro setting '$($SecurityStart.Macro)'; Trust access to the VBA project object model: $($SecurityStart.Vbom)"
if ($SecurityStart.Vbom -ne 'On') {
    Write-Session ('Stopped: "Trust access to the VBA project object model" is off. The build and the export need it. ' +
                   'Turn it on yourself (File > Options > Trust Center > Trust Center Settings > Macro Settings) ' +
                   'if your policy allows, rerun, and turn it off afterwards. This script never changes it.')
    exit 1
}

# ----------------------------------------------------------------------------
# Stages
# ----------------------------------------------------------------------------
$Script:CaseTable = @()
$Script:ExampleLines = @()
$TestBook = Join-Path $RecordDir 'prepay-test.xlsm'
$ProductionBook = Join-Path $RecordDir 'prepay.xlsm'
if (Invoke-Build 'Test' $TestBook) {
    if (Invoke-Compile 'Test' $TestBook) { Invoke-Harness $TestBook }
    Invoke-RoundTrip 'Test' $TestBook $Commit
}
if (Invoke-Build 'Production' $ProductionBook) {
    [void](Invoke-Compile 'Production' $ProductionBook)
    Invoke-RoundTrip 'Production' $ProductionBook $Commit
}
$Required = @('1 Clean build (Test)', '2 Compile (Test)', '3 Smoke run', '4 Failure path', '5 Cleanup',
              '6 Source round trip (Test)', '1 Clean build (Production)', '2 Compile (Production)',
              '6 Source round trip (Production)')
foreach ($Key in $Required) {
    if (-not $Stages.Contains($Key)) { Set-Stage $Key 'NOT_RUN' @('An earlier stage of this build did not pass') }
}

# ----------------------------------------------------------------------------
# Record
# ----------------------------------------------------------------------------
$SecurityEnd = Get-Security
$Finished = Get-Stamp
$AllPass = @($Required | Where-Object { $Stages[$_].outcome -ne 'PASS' }).Count -eq 0
# Only 64-bit Excel certifies; elsewhere a pass is best-effort evidence (docs/EXCEL_EVIDENCE.md, Bitness).
$Certified = $AllPass -and $Bitness -eq '64-bit'
$Result = if ($Certified) { 'PASS' } elseif ($AllPass) { "BEST_EFFORT: every stage passed on $Bitness Excel, which is not certification" } else { 'FAIL' }
$Lines.Add("# Excel evidence record for $($Commit.Substring(0, 7))")
$Lines.Add('')
$Lines.Add("- Candidate: ``$Commit``, clean checkout")
$Lines.Add("- Operator: $Operator; started $Started, finished $Finished")
$Lines.Add("- Host: $ExcelText, $Bitness; Windows $OsText; $PythonVersion")
$Lines.Add("- Security context as found: macro setting '$($SecurityStart.Macro)'; Trust access to the VBA project object model $($SecurityStart.Vbom). Not changed by the script.")
$Lines.Add("- Security context at the end: macro setting '$($SecurityEnd.Macro)'; Trust access to the VBA project object model $($SecurityEnd.Vbom).")
$Lines.Add('- Runner: tools/Certify-Workbook.ps1 (decision E1)')
$Lines.Add('')
$Lines.Add('| Stage | Outcome | Evidence |')
$Lines.Add('| --- | --- | --- |')
foreach ($Key in $Required) {
    $Lines.Add("| $Key | $($Stages[$Key].outcome) | $((($Stages[$Key].evidence) -join '<br>') -replace '\|', '/') |")
}
$Lines.Add('')
$Lines.Add("Result: **$Result**")
$ExampleOutcome = if ($Script:ExampleLines.Count -eq 0) { 'NOT_RUN: the test workbook did not reach it' }
                  elseif ($Script:ExampleLines[-1] -eq $ExampleExpected) { 'PASS' } else { 'FAIL' }
$Lines.Add('')
$Lines.Add('## Example run (#44)')
$Lines.Add('')
$Lines.Add("$ExampleMacro in the test workbook, after stage 4; not a stage of this record and outside its result: **$ExampleOutcome**")
if ($Script:ExampleLines.Count -gt 0) {
    $Lines.Add('')
    $Lines.Add('```text')
    foreach ($Line in $Script:ExampleLines) { $Lines.Add($Line) }
    $Lines.Add('```')
}
if ($Script:CaseTable.Count -gt 0) {
    $Lines.Add('')
    $Lines.Add('## Tests table after the smoke run')
    $Lines.Add('')
    foreach ($Line in $Script:CaseTable) { $Lines.Add($Line) }
}
$Record = Join-Path $RecordDir 'evidence.md'
[System.IO.File]::WriteAllText($Record, ($Lines -join "`r`n") + "`r`n", $Utf8)
Write-Session "Finished at $Finished"
Write-Host ''
Write-Host "Evidence record: $Record"
if ($SecurityEnd.Vbom -eq 'On') {
    Write-Host 'If you turned on "Trust access to the VBA project object model" only for this run, turn it off now.'
}
if ($Certified) {
    Write-Host 'RESULT=PASS: every stage passed on 64-bit Excel.'
    exit 0
}
if ($AllPass) {
    Write-Host "RESULT=$Result. Send evidence.md all the same."
    exit 2
}
Write-Host 'RESULT=FAIL: see evidence.md and session.log. Keep the record folder as it is.'
exit 1
