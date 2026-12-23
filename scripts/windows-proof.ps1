# The proof on Windows: a wizard for niko86/vbasplice#46 and #37.
#
# It walks the owner, at a Windows machine with Excel, through proving
# office-oracle's `ran` on Windows (#46, PR niko86/excel-oracle#4's procedure)
# and then running vbasplice's survey there for #29's Windows rows (#37).
#
#   powershell -ExecutionPolicy Bypass -File scripts\windows-proof.ps1
#
# Each stage checks whether it is already done and offers to skip it, so the
# wizard can be stopped with Ctrl+C and started again. Every package Excel saves
# carries its user's name, so every folder it writes to is refused if it lies
# inside a git repository. It posts nothing anywhere: it drafts the comment for
# #46 into a file, and the owner reads it and posts it.
#
# -DryRun runs no Excel, no cargo and no git that changes anything: it prints
# what it would run. -Root moves every folder it uses (default: the profile).
#
# Kept to ASCII and to Windows PowerShell 5.1: 5.1 reads a script with no BOM
# in the ANSI code page, so anything else would be mangled.

param([switch]$DryRun, [string]$Root)

$IsWin = $env:OS -eq 'Windows_NT'
if (-not $Root) { if ($env:USERPROFILE) { $Root = $env:USERPROFILE } else { $Root = $HOME } }
$WorkRoot = Join-Path $Root 'windows-proof'
$StateFile = Join-Path $WorkRoot 'state.json'
$MacStem = 'mac-16.115.3'
$Total = 8
$script:Index = 0
$script:Outcomes = New-Object System.Collections.Generic.List[string]

# ---------------------------------------------------------------- the library

function Say([string]$Text) { Write-Host "  $Text" }
function Step([string]$Text) { Write-Host "  * $Text" -ForegroundColor White }
function Note([string]$Text) { Write-Host "  $Text" -ForegroundColor DarkGray }
function Warn([string]$Text) { Write-Host "  ! $Text" -ForegroundColor Yellow }
function Good([string]$Text) { Write-Host "  ok: $Text" -ForegroundColor Green }
function Show-Code([string[]]$Lines) { Write-Host ''; foreach ($l in $Lines) { Write-Host "      $l" -ForegroundColor Green }; Write-Host '' }
function Wait-Enter([string]$Text = 'Press Enter when done') { [void](Read-Host "  $Text") }

function Read-Answer([string]$Question, [string]$Default = '') {
    $prompt = '  ' + $Question.TrimEnd(':')
    if ($Default) { $prompt += " [Enter keeps $Default]" }
    $a = Read-Host $prompt
    if ($a) { return $a.Trim() } else { return $Default }
}

function Confirm-Step([string]$Question, [switch]$DefaultYes) {
    if ($DefaultYes) { $hint = '[Y/n]' } else { $hint = '[y/N]' }
    $a = Read-Host "  ? $Question $hint"
    if (-not $a) { return [bool]$DefaultYes }
    return $a.Trim() -match '^[Yy]'
}

function Show-Stage([string]$Title) {
    $script:Index++
    if (-not $DryRun) { Clear-Host }
    Write-Host ''
    Write-Host ("== Stage {0} of {1}: {2}" -f $script:Index, $Total, $Title) -ForegroundColor Cyan
    Note ("   {0} of {1} stages left after this one." -f ($Total - $script:Index), $Total)
    Write-Host ''
}

# A stage that looks done is offered as a skip, and the answer is recorded.
function Test-Skip([string]$Title, [string]$Why) {
    Good "this stage looks done already: $Why"
    if (Confirm-Step 'Skip it?' -DefaultYes) { $script:Outcomes.Add("$Title : skipped, already done"); return $true }
    return $false
}
function Add-Outcome([string]$Title, [string]$What) { $script:Outcomes.Add("$Title : $What") }

function Stop-Wizard([string]$Why) {
    Warn $Why
    Warn 'Stopped. Fix that and run the wizard again: finished stages are offered as skips.'
    Show-Summary
    exit 1
}

function Show-Summary {
    Write-Host ''
    Write-Host '== Summary of this run' -ForegroundColor Cyan
    foreach ($o in $script:Outcomes) { Note "  $o" }
    Note "  Logs, drafts and answers: $WorkRoot"
    Write-Host ''
}

function Read-State {
    $s = @{}
    if (Test-Path -LiteralPath $StateFile) {
        $o = Get-Content -LiteralPath $StateFile -Raw | ConvertFrom-Json
        foreach ($p in $o.PSObject.Properties) { $s[$p.Name] = $p.Value }
    }
    return $s
}
function Save-State { New-Item -ItemType Directory -Force -Path $WorkRoot | Out-Null; $State | ConvertTo-Json | Set-Content -LiteralPath $StateFile -Encoding UTF8 }

function Write-Utf8([string]$Path, [string]$Text) { [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding $false)) }

# Replaces the profile path, the user's name, the machine's name and its
# domain with placeholders, in anything the owner may send back.
function Hide-Identity([string]$Text) {
    $known = [ordered]@{ '%USERPROFILE%' = $env:USERPROFILE; '%HOME%' = $HOME; '%USERDOMAIN%' = $env:USERDOMAIN
        '%COMPUTERNAME%' = $env:COMPUTERNAME; '%USERNAME%' = $env:USERNAME; '%USER%' = $env:USER }
    foreach ($k in $known.Keys) {
        $v = $known[$k]
        if (-not $v -or $v.Length -lt 3) { continue }
        if ($k -match 'PROFILE|HOME') { $Text = $Text -replace [regex]::Escape($v), $k }
        else { $Text = $Text -replace ('(?<![A-Za-z0-9])' + [regex]::Escape($v) + '(?![A-Za-z0-9])'), $k }
    }
    return $Text
}
function Protect-Log([string]$Path) {
    if (Test-Path -LiteralPath $Path) { Write-Utf8 $Path (Hide-Identity (Get-Content -LiteralPath $Path -Raw)) }
}

# True when $Path, or the nearest folder above it that exists, is not inside a
# git repository.
function Test-OutsideRepo([string]$Path) {
    $at = $Path
    while ($at -and -not (Test-Path -LiteralPath $at)) { $at = Split-Path -Parent $at }
    if (-not $at) { return $true }
    $said = & git -C $at rev-parse --is-inside-work-tree --is-inside-git-dir 2>$null
    return -not ($said -contains 'true')
}

# Asks for a folder outside every repository, creates it, and returns it.
function Read-OutsideFolder([string]$Question, [string]$Default) {
    while ($true) {
        $f = Read-Answer $Question $Default
        if (-not (Test-OutsideRepo $f)) { Warn "$f is inside a git repository. Packages Excel saved must never be. Pick another folder."; continue }
        New-Item -ItemType Directory -Force -Path $f | Out-Null
        return (Resolve-Path -LiteralPath $f).Path
    }
}

# Runs a program with its output on screen and appended to $Log.
function Invoke-Logged([string]$Log, [string]$Exe, [string[]]$Arguments) {
    $line = "> $Exe " + ($Arguments -join ' ')
    Write-Host "  $line" -ForegroundColor Cyan
    Add-Content -LiteralPath $Log -Value $line -Encoding UTF8
    if ($DryRun) { Add-Content -LiteralPath $Log -Value '(dry run: not run)' -Encoding UTF8; return 0 }
    & $Exe @Arguments 2>&1 | ForEach-Object { $text = "$_"; Write-Host $text; Add-Content -LiteralPath $Log -Value $text -Encoding UTF8 }
    return $LASTEXITCODE
}

# Sets the variables in this process, so that the child sees them, runs the
# block, and puts them back. A variable the child does not see turns
# `require` off and makes skips look like verdicts.
function Invoke-WithEnv([hashtable]$Vars, [scriptblock]$Body) {
    $saved = @{}
    foreach ($k in $Vars.Keys) {
        $saved[$k] = [Environment]::GetEnvironmentVariable($k)
        [Environment]::SetEnvironmentVariable($k, $Vars[$k])
        Write-Host ("  `$env:{0} = '{1}'" -f $k, $Vars[$k]) -ForegroundColor Cyan
    }
    try { & $Body } finally { foreach ($k in $saved.Keys) { [Environment]::SetEnvironmentVariable($k, $saved[$k]) } }
}

function Wait-ExcelClosed {
    if ($DryRun -or -not $IsWin) { return }
    while (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) {
        Warn 'Excel is running. Save your work and close every Excel window: a package held open cannot be asked about.'
        Note 'An Excel with no window, left over from an earlier run, shows in Task Manager as Microsoft Excel.'
        $a = Read-Host '  Press Enter to look again, or type stop to stop every Excel now (unsaved work is lost)'
        if ($a -eq 'stop') { Stop-Process -Name EXCEL -Force; Start-Sleep -Seconds 2 }
    }
}

function Show-HangAdvice {
    Warn 'If nothing moves for three minutes, an invisible Excel is waiting on a prompt nobody can see.'
    Say  'Do not press Ctrl+C here. Open a second PowerShell window and run:'
    Show-Code @('Stop-Process -Name EXCEL')
    Say  'Note the last line shown above when it hung, and what, if anything, was on screen. Stage 4 asks.'
}

# True when the file is a zip holding a VBA project: a package saved as
# .xlsm, not one renamed from .xlsx.
function Test-HasVba([string]$Path) {
    try {
        $z = [IO.Compression.ZipFile]::OpenRead($Path)
        try { return [bool]$z.GetEntry('xl/vbaProject.bin') } finally { $z.Dispose() }
    } catch { return $false }
}

# Windows marks a file that came from another machine, and Excel then blocks
# its macros. Offers to take the mark off.
function Clear-WebMark([string]$Path) {
    if (-not $IsWin) { return }
    if (Get-Item -LiteralPath $Path -Stream Zone.Identifier -ErrorAction SilentlyContinue) {
        Warn "$(Split-Path -Leaf $Path) is marked as coming from another computer, so Excel would block its macros."
        if (Confirm-Step 'Unblock it?' -DefaultYes) { Unblock-File -LiteralPath $Path }
    }
}

# needs-repair.xlsm: returns-old.xlsm with its worksheet's `dimension` moved
# after `sheetData`. The part stays well-formed XML and the container intact,
# and Excel minds the order. xlsplice's oracle builds its own the same way.
function New-NeedsRepair([string]$From, [string]$To) {
    Copy-Item -LiteralPath $From -Destination $To -Force -ErrorAction Stop
    $zip = [IO.Compression.ZipFile]::Open($To, 'Update')
    try {
        $entry = $zip.GetEntry('xl/worksheets/sheet1.xml')
        if (-not $entry) { throw 'returns-old.xlsm has no xl/worksheets/sheet1.xml' }
        $reader = New-Object IO.StreamReader($entry.Open())
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $dimension = [regex]::Match($xml, '<dimension\b[^>]*/>')
        if (-not $dimension.Success) { throw 'the worksheet has no dimension element' }
        $moved = $xml.Remove($dimension.Index, $dimension.Length)
        $data = [regex]::Match($moved, '<sheetData\s*/>|</sheetData>')
        if (-not $data.Success) { throw 'the worksheet has no sheetData element' }
        $moved = $moved.Insert($data.Index + $data.Length, $dimension.Value)
        $entry.Delete()
        $writer = New-Object IO.StreamWriter($zip.CreateEntry('xl/worksheets/sheet1.xml').Open(), (New-Object Text.UTF8Encoding $false))
        try { $writer.Write($moved) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
}

$ProbeVba = @('Public Function Probe() As String', '    Probe = "old"', 'End Function')
$RaisesVba = @('Public Function Probe() As String', '    Err.Raise 5', 'End Function')

# How to save a package by hand in the Excel under test.
function Show-SaveByHand([string[]]$Vba, [string]$Name, [string]$Folder) {
    Step 'Open Excel and make a Blank workbook.'
    Step 'Press Alt+F11 to open the Visual Basic editor.'
    Step 'Insert > Module. It is named Module1. Paste exactly this into it:'
    Show-Code $Vba
    Step 'Debug > Compile VBAProject. Nothing should appear. Then close the editor (Alt+Q).'
    Step 'Leave the sheet empty. File > Save As > Browse.'
    Step 'Save as type: Excel Macro-Enabled Workbook (*.xlsm).'
    Step "File name: $Name   Folder: $Folder"
    Step 'Close the workbook. Close Excel.'
}

# The part of each line of $Log that matches $Pattern. libtest prints a test's
# name and then the test's own first line on the same line, so a pattern that
# wants that line must not be anchored to its start.
function Select-LogText([string]$Log, [string]$Pattern) {
    if (-not (Test-Path -LiteralPath $Log)) { return @() }
    return @(Get-Content -LiteralPath $Log | ForEach-Object { if ($_ -match $Pattern) { $Matches[0] } })
}

# The survey's table, from its count line to the blank line after it.
function Save-SurveyTable([string]$Log, [string]$To) {
    $lines = @(Get-Content -LiteralPath $Log); $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) { if ($lines[$i] -match '\d+ of \d+ packages answered:') { $start = $i } }
    if ($start -lt 0) { return $false }
    $table = New-Object System.Collections.Generic.List[string]
    $table.Add($lines[$start].Substring([regex]::Match($lines[$start], '\d+ of \d+ packages answered:').Index))
    for ($i = $start + 1; $i -lt $lines.Count -and $lines[$i].Trim(); $i++) { $table.Add($lines[$i]) }
    Write-Utf8 $To ($table -join "`r`n")
    return $true
}

# ------------------------------------------------------------------ the stages

Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$State = Read-State
if (-not $DryRun) { Clear-Host }
Write-Host ''
Write-Host '  The proof on Windows: #46, then #37' -ForegroundColor Cyan
Note "  $Total stages. Stop any time with Ctrl+C and run again: a finished stage is offered as a skip."
if ($DryRun) { Warn 'Dry run: no Excel, no cargo, no git that changes anything.' }
Say '1 Prerequisites  2 #46 packages  3 #46 run  4 #46 recording'
Say '5 #37 starting package  6 #37 survey  7 Hand back  8 The other bitness'
Wait-Enter 'Press Enter to start'

# 1 -------------------------------------------------------------------------
$t = 'Prerequisites'; Show-Stage $t
foreach ($tool in 'git', 'cargo') {
    if (Get-Command $tool -ErrorAction SilentlyContinue) { Good "$tool found" }
    else { Stop-Wizard "$tool is not on PATH. Install it (git-scm.com, rustup.rs), open a new PowerShell and run again." }
}
if ($IsWin -and -not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Excel.Application')) { Stop-Wizard 'Excel is not registered for automation on this machine.' }

if ($State.OpenedBy -and $State.Oracle -and (Test-Skip $t "this Excel is $($State.OpenedBy); the checkouts are set")) { } else {
    $here = Split-Path -Parent $PSScriptRoot
    $State.Vbasplice = Read-Answer 'The vbasplice checkout:' $(if ($State.Vbasplice) { $State.Vbasplice } else { $here })
    if (-not (Test-Path (Join-Path $State.Vbasplice 'Cargo.toml'))) { Stop-Wizard "No vbasplice checkout at $($State.Vbasplice)." }
    $pin = ([regex]::Match((Get-Content (Join-Path $State.Vbasplice 'Cargo.toml') -Raw), 'office-oracle\s*=.*rev\s*=\s*"([0-9a-f]+)"')).Groups[1].Value
    if (-not $pin) { Stop-Wizard 'No office-oracle rev found in vbasplice''s Cargo.toml.' }
    Say "vbasplice pins office-oracle at $pin. The counts #46 expects are from its PR #4, and a later pin has more cases."
    $State.Oracle = Read-Answer 'The office-oracle checkout:' $(if ($State.Oracle) { $State.Oracle } else { Join-Path (Split-Path -Parent $State.Vbasplice) 'office-oracle' })
    if (-not (Test-Path (Join-Path $State.Oracle 'Cargo.toml'))) {
        if (-not (Confirm-Step "No checkout there. Clone https://github.com/niko86/office-oracle into it?" -DefaultYes)) { Stop-Wizard 'office-oracle is needed for #46.' }
        if ($DryRun) { Note "(dry run) git clone https://github.com/niko86/office-oracle $($State.Oracle)" } else { & git clone https://github.com/niko86/office-oracle $State.Oracle }
    }
    $head = & git -C $State.Oracle rev-parse HEAD 2>$null
    if ($head -ne $pin) {
        Warn "office-oracle is at $head, not at the pin."
        $dirty = & git -C $State.Oracle status --porcelain 2>$null
        if ($dirty) { Warn 'Its working tree has changes, so it is left as it is.' }
        elseif (Confirm-Step "Check out the pin there (detached; 'git checkout master' goes back)?" -DefaultYes) {
            if ($DryRun) { Note "(dry run) git -C ... checkout --detach $pin" }
            else { & git -C $State.Oracle fetch origin; & git -C $State.Oracle checkout --detach $pin }
        }
    }

    $c2r = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($c2r) { $State.Platform = $c2r.Platform; $State.Version = $c2r.VersionToReport } else { $State.Platform = 'not found' }
    if ($IsWin -and -not $DryRun -and (Confirm-Step 'Start Excel invisibly for a few seconds to read its build and macro setting (PR #4 records these)?' -DefaultYes)) {
        Wait-ExcelClosed
        $e = New-Object -ComObject Excel.Application
        try { $State.Com = "$($e.Version) build $($e.Build)"; $State.AutomationSecurity = "$($e.AutomationSecurity)"; if (-not $State.Version) { $State.Version = "$($e.Version).$($e.Build)" } }
        finally { $e.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($e); [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
        Say "Excel says: $($State.Com); AutomationSecurity $($State.AutomationSecurity) (1 is low: macros run)."
    }
    Note 'To check by eye: in Excel, File > Account > About Excel. Its first line gives the version, the build and 32-bit or 64-bit.'
    $State.Version = Read-Answer 'Excel version string (16.0.<build>, for example 16.0.18025.20104):' $State.Version
    $bits = switch ($State.Platform) { 'x64' { '64' } 'x86' { '32' } default { '' } }
    do { $State.Bits = Read-Answer 'Is this Excel 32-bit or 64-bit? Type 32 or 64:' $(if ($bits) { $bits } else { $State.Bits }) } until ($State.Bits -match '^(32|64)$')
    if (-not $State.AutomationSecurity) { $State.AutomationSecurity = 'not read' }
    do { $State.OpenedBy = Read-Answer 'Name for this Excel, VBASPLICE_OPENED_BY (letters, digits, dots, hyphens):' "win$($State.Bits)-$($State.Version)" }
    until ($State.OpenedBy -match '^[A-Za-z0-9.-]+$')
}
$Work = Join-Path $WorkRoot $State.OpenedBy
if (-not (Test-OutsideRepo $Work)) { Stop-Wizard "$Work is inside a git repository. Run with -Root pointing elsewhere." }
New-Item -ItemType Directory -Force -Path $Work | Out-Null
Save-State; if ($script:Outcomes.Count -eq 0) { Add-Outcome $t "done: $($State.OpenedBy)" }

# 2 -------------------------------------------------------------------------
$t = '#46 packages'; Show-Stage $t
$Need = 'returns-old.xlsm', 'raises.xlsm', 'needs-repair.xlsm', 'fails-to-load.xlsm'
$key = "Packages:$($State.OpenedBy)"
$Packages = Read-OutsideFolder 'Folder for EXCEL_ORACLE_PACKAGES, for this Excel only, outside every repository:' $(if ($State[$key]) { $State[$key] } else { Join-Path (Join-Path $Root 'excel-oracle-packages') $State.OpenedBy })
$State[$key] = $Packages; Save-State
$missing = { @($Need | Where-Object { -not (Test-Path (Join-Path $Packages $_)) }) }
if ((& $missing).Count -eq 0 -and (Test-Skip $t 'all four packages are there')) { } else {
    Say 'office-oracle needs four packages in that folder. Two you save by hand in THIS Excel, one the wizard makes, one comes from the Mac.'
    while ((& $missing).Count -gt 0) {
        $gone = & $missing
        Write-Host ''; Say ('Missing: ' + ($gone -join ', '))
        if ($gone -contains 'returns-old.xlsm') { Say 'returns-old.xlsm, saved by hand:'; Show-SaveByHand $ProbeVba 'returns-old.xlsm' $Packages }
        if ($gone -contains 'raises.xlsm') { Say 'raises.xlsm, saved by hand the same way, with this instead:'; Show-SaveByHand $RaisesVba 'raises.xlsm' $Packages }
        if ($gone -contains 'fails-to-load.xlsm') {
            Say 'fails-to-load.xlsm cannot be made in Excel. Copy the Mac''s, from its EXCEL_ORACLE_PACKAGES folder,'
            Say 'into the folder above, by USB stick or the like. It is vbasplice''s raw-chunk variant. Never through a repository.'
        }
        $old = Join-Path $Packages 'returns-old.xlsm'
        if (($gone -contains 'needs-repair.xlsm') -and (Test-Path $old) -and (Confirm-Step 'Make needs-repair.xlsm from returns-old.xlsm now (dimension moved after sheetData)?' -DefaultYes)) {
            try { New-NeedsRepair $old (Join-Path $Packages 'needs-repair.xlsm'); Good 'needs-repair.xlsm made' } catch { Warn "could not make it: $_" }
            continue
        }
        if ($gone -contains 'needs-repair.xlsm') { Note 'needs-repair.xlsm: the wizard makes it once returns-old.xlsm is there.' }
        $a = Read-Host '  Press Enter to look again, or type q to stop'
        if ($a -eq 'q') { Stop-Wizard 'The packages are not all there yet.' }
    }
    Add-Outcome $t 'done'
}
foreach ($n in $Need) { Clear-WebMark (Join-Path $Packages $n) }
foreach ($n in 'returns-old.xlsm', 'raises.xlsm') { if (-not (Test-HasVba (Join-Path $Packages $n))) { Warn "$n holds no VBA project. Was it saved as Excel Macro-Enabled Workbook?" } }

# 3 -------------------------------------------------------------------------
$t = '#46 run'; Show-Stage $t
$L = @{ Unit = Join-Path $Work '46-unit-tests.log'; Questions = Join-Path $Work '46-questions.log'; Suite = Join-Path $Work '46-whole-suite.log' }
$Draft = Join-Path $Work 'comment-46.md'
$ran = @($L.Values | Where-Object { Test-Path $_ }).Count -eq 3
if ($ran -and (Test-Skip $t 'its three logs are there')) { } else {
    Say 'This runs office-oracle PR #4''s procedure, in the office-oracle checkout, in three steps.'
    Note 'The first build compiles everything and takes a few minutes. Expected results are shown after each step.'
    Wait-ExcelClosed; Show-HangAdvice; Wait-Enter 'Press Enter to start'
    foreach ($f in @($L.Values) + $Draft) { Remove-Item -LiteralPath $f -ErrorAction SilentlyContinue }
    Push-Location $State.Oracle
    try {
        [void](Invoke-Logged $L.Unit 'cargo' @('test', '--locked'))
        Note 'Expected: 13 passed (lib), then 5 passed; 0 failed; 7 ignored (tests/oracle.rs).'
        Wait-Enter 'Press Enter for the questions'
        Invoke-WithEnv @{ OFFICE_ORACLE = 'require'; OFFICE_ORACLE_TRACE = '1'; EXCEL_ORACLE_PACKAGES = $Packages } {
            [void](Invoke-Logged $L.Questions 'cargo' @('test', '--locked', '--test', 'oracle', '--', '--ignored', '--nocapture', 'on_windows'))
            Note 'Expected: returns-old Probe Ok(Returned("old")); raises Probe Ok(Failed("#VALUE!"));'
            Note '          returns-old NoSuchFunction Ok(Failed("#NAME?")); needs-repair Err(Repair(None)); fails-to-load: whatever it says.'
            Wait-Enter 'Press Enter for the whole suite'
            Wait-ExcelClosed
            [void](Invoke-Logged $L.Suite 'cargo' @('test', '--locked', '--', '--ignored', '--test-threads=1'))
            Note 'Expected: every case passes, except perhaps a_module_that_will_not_load...: its panic message is the record.'
        }
    } finally { Pop-Location }
    foreach ($f in $L.Values) { Protect-Log $f }
    Add-Outcome $t 'done'
}
Wait-Enter 'Press Enter to record what happened'

# 4 -------------------------------------------------------------------------
$t = '#46 recording'; Show-Stage $t
if ((Test-Path $Draft) -and (Test-Skip $t "the draft is at $Draft")) { } else {
    $answers = @(Select-LogText $L.Questions '(returns-old|raises|needs-repair|fails-to-load)\.xlsm \w+: .*')
    Say 'What the questions answered:'; foreach ($a in $answers) { Note "  $a" }
    $ranOld = [bool]($answers -match 'returns-old\.xlsm Probe: Ok\(Returned\("old"\)\)')
    $prompted = Confirm-Step 'While the cases ran, did Excel put anything on screen, such as a prompt about macros?'
    $seen = ''; if ($prompted) { $seen = Read-Answer 'What was it? Its title, its words, its buttons:' }
    $hung = Confirm-Step 'Did any run hang, so that you stopped Excel?'
    $hang = ''; if ($hung) { $hang = Read-Answer 'On which package, what was on screen, and what stopped it:' }
    $trust = ''
    if (-not $ranOld) { $trust = Read-Answer 'Macros did not run. File > Options > Trust Center > Trust Center Settings > Macro Settings: which is selected?' }
    $load = Read-Answer 'fails-to-load.xlsm: anything you saw on screen while it ran (Enter for nothing):'

    $f = '```'; $o = New-Object System.Collections.Generic.List[string]
    $o.Add("## The proof on Windows, $(Get-Date -Format yyyy-MM-dd): $($State.OpenedBy)"); $o.Add('')
    $o.Add("**Excel:** $($State.Version), $($State.Bits)-bit. Click-to-Run platform: $($State.Platform). ``AutomationSecurity``: $($State.AutomationSecurity).")
    $o.Add("**office-oracle:** ``$((& git -C $State.Oracle rev-parse --short HEAD 2>$null))``, run with ``OFFICE_ORACLE=require``, ``OFFICE_ORACLE_TRACE=1`` and ``EXCEL_ORACLE_PACKAGES`` set in the same process.")
    $o.Add('**Packages:** `returns-old.xlsm` and `raises.xlsm` saved by hand by this Excel. `needs-repair.xlsm` is `returns-old.xlsm` with its worksheet''s `dimension` moved after `sheetData`. `fails-to-load.xlsm` is the Mac''s raw-chunk package, carried over by hand. All kept outside every repository.'); $o.Add('')
    $o.Add('**`cargo test --locked`** (expected: 13 passed, then 5 passed, 0 failed, 7 ignored):'); $o.Add($f)
    foreach ($x in (Select-LogText $L.Unit '^test result:.*')) { $o.Add($x) }; $o.Add($f); $o.Add('')
    $o.Add('**The questions** (`cargo test --locked --test oracle -- --ignored --nocapture on_windows`):'); $o.Add($f)
    foreach ($x in $answers) { $o.Add($x) }; $o.Add($f)
    $o.Add('<details><summary>The trace</summary>'); $o.Add(''); $o.Add($f)
    foreach ($x in (Select-LogText $L.Questions '^oracle: .*')) { $o.Add($x) }; $o.Add($f); $o.Add('</details>'); $o.Add('')
    if ($ranOld -and -not $prompted -and -not $hung) { $o.Add('**Enable Macros under automation:** macros ran without a prompt: `returns-old.xlsm` answered `"old"`, nothing appeared on screen and nothing waited.') }
    else { $o.Add("**Enable Macros under automation:** returns-old.xlsm $(if ($ranOld) { 'answered' } else { 'did not answer' }) ``""old""``. Something on screen: $(if ($prompted) { $seen } else { 'no' }). Trust Center macro setting: $(if ($trust) { $trust } else { 'not asked' }).") }
    $o.Add('')
    $o.Add('**A project that will not load:** ' + $(if ($answers -match '^fails-to-load') { '`' + ($answers -match '^fails-to-load')[0] + '`' } else { 'no answer line' }) + '. Seen on screen: ' + $(if ($load) { $load } else { 'nothing' }) + '.'); $o.Add('')
    $o.Add('**Hangs:** ' + $(if ($hung) { $hang } else { 'none.' })); $o.Add('')
    $o.Add('**The whole suite** (`cargo test --locked -- --ignored --test-threads=1`):'); $o.Add($f)
    foreach ($x in (Select-LogText $L.Suite '^test result:.*|.*\.\.\. FAILED$|.*panicked at.*|^\s+(left|right).*|.*Visual Basic.*')) { $o.Add($x) }; $o.Add($f); $o.Add('')
    $o.Add('Not run here: xlsplice''s oracle suite through office-oracle, which is #46''s fourth criterion.')
    Write-Utf8 $Draft (Hide-Identity ($o -join "`r`n"))
    Good "drafted: $Draft"
    Note 'Read it before posting. The wizard posts nothing.'
    Add-Outcome $t "drafted $Draft"
}
Wait-Enter 'Press Enter for #37'

# 5 -------------------------------------------------------------------------
$t = '#37 starting package'; Show-Stage $t
$State.Probe = Read-OutsideFolder 'Folder for VBASPLICE_PROBE, outside every repository:' $(if ($State.Probe) { $State.Probe } else { Join-Path $Root 'vbasplice-probe' })
Save-State
$mine = Join-Path $State.Probe "$($State.OpenedBy).xlsm"
if ((Test-Path $mine) -and (Test-Skip $t "$($State.OpenedBy).xlsm is there")) { } else {
    Say "The starting package: Module1 holding Probe, returning ""old"", saved by this Excel as $($State.OpenedBy).xlsm."
    Say 'That is the recipe returns-old.xlsm was saved to, and the Mac''s starting package is its returns-old.xlsm too.'
    $old = Join-Path $Packages 'returns-old.xlsm'
    if ((Test-Path $old) -and (Confirm-Step "Copy this Excel's returns-old.xlsm as $($State.OpenedBy).xlsm?" -DefaultYes)) { Copy-Item -LiteralPath $old -Destination $mine }
    while (-not (Test-Path $mine)) {
        Show-SaveByHand $ProbeVba "$($State.OpenedBy).xlsm" $State.Probe
        $a = Read-Host '  Press Enter to look again, or type q to stop'
        if ($a -eq 'q') { Stop-Wizard 'The starting package is not there yet.' }
    }
    Good "$($State.OpenedBy).xlsm is there"; Add-Outcome $t 'done'
}
while (-not (Test-Path (Join-Path $State.Probe "$MacStem.xlsm"))) {
    Warn "The Mac's starting package is not there. For the cross runs (saved by Mac, opened here), copy the Mac's"
    Say  "hand-saved returns-old.xlsm (office-oracle's) into this folder by hand, renamed $MacStem.xlsm. It is never committed."
    $a = Read-Host '  Press Enter to look again, or type skip to run without it'
    if ($a -eq 'skip') { break }
}
Say 'Starting packages in the probe folder, each a "saved by" row set:'
foreach ($p in Get-ChildItem -LiteralPath $State.Probe -Filter *.xlsm -File) { Note "  $($p.Name)"; Clear-WebMark $p.FullName }

# 6 -------------------------------------------------------------------------
$t = '#37 survey'; Show-Stage $t
$Survey = Join-Path $Work '37-survey.log'; $Table = Join-Path $Work '37-table.txt'
if ((Test-Path $Survey) -and (Test-Skip $t "the survey log is there, from $((Get-Item $Survey).LastWriteTime). Run again if the probe folder gained a package since")) { } else {
    Wait-ExcelClosed; Show-HangAdvice; Wait-Enter 'Press Enter to start'
    Remove-Item -LiteralPath $Survey -ErrorAction SilentlyContinue
    Push-Location $State.Vbasplice
    try {
        Invoke-WithEnv @{ VBASPLICE_PROBE = $State.Probe; VBASPLICE_OPENED_BY = $State.OpenedBy; OFFICE_ORACLE = 'require' } {
            [void](Invoke-Logged $Survey 'cargo' @('test', '--test', 'survey', '--', '--ignored', '--nocapture', '--test-threads=1'))
        }
    } finally { Pop-Location }
    Protect-Log $Survey
    if (Save-SurveyTable $Survey $Table) { Good "the table: $Table" } else { Warn 'No table in the log. Read its end for why.' }
    Add-Outcome $t 'done'
}

# 7 -------------------------------------------------------------------------
$t = 'Hand back'; Show-Stage $t
Say "Everything is in $Work :"
foreach ($p in Get-ChildItem -LiteralPath $Work -File) { Note "  $($p.Name)" }
Write-Host ''
Step "comment-46.md: read it, then post it on #46 yourself, or hand it to the orchestrator."
Step '37-table.txt and 37-survey.log: send them back for #29''s table. The logs had the profile path,'
Say  '  user, machine and domain names replaced with placeholders. Read them before sending all the same.'
Step "Copy $($State.OpenedBy).xlsm from $($State.Probe) to the Mac's VBASPLICE_PROBE folder, by hand,"
Say  '  so the Mac runs the cross row (saved by Windows, opened by Mac). Never through a repository.'
Note 'No package was copied into any repository. Excel''s own saved files stay outside them.'
Add-Outcome $t 'shown'
Wait-Enter 'Press Enter'

# 8 -------------------------------------------------------------------------
$t = 'The other bitness'; Show-Stage $t
$other = if ($State.Bits -eq '64') { '32' } else { '64' }
if (Confirm-Step "Is there a $other-bit Excel to run as well (on another machine, or after reinstalling Office)?") {
    Step "On that Excel, run this wizard again. It keeps a separate folder per Excel name."
    Step "Before stage 6 there, copy into its probe folder: $MacStem.xlsm and $($State.OpenedBy).xlsm."
    Step "Afterwards, copy that Excel's starting package here, into $($State.Probe), and to the Mac."
    Step 'Then run this wizard here again and re-run only stage 6, so this Excel opens that package too.'
    Add-Outcome $t "owed: the $other-bit Excel"
} else { Add-Outcome $t "no $other-bit Excel: its rows stay Not checked" }
Show-Summary
