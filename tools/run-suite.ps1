<#
.SYNOPSIS
  The fuller live test suite: scenarios beyond the basic copy in run-tests.ps1. Every scenario is a LIVE action against your TEST tenants.

.DESCRIPTION
  Uses a kept "suite" seed in the TEST source mailbox: a nested mail tree, messages in the real Inbox/Sent/Drafts/Deleted/Junk, and calendar events and
  contacts (default and additional calendars and contact folders). The seed is built once (seed-state.json) and reused until you remove it.
  Other seeds in the source (for example the 10,000-message volume seed of run-tests.ps1) are left alone and left out of every copy
  (--exclude-folder-names), so the suite stays small and the big seed waits for a full test.

  Scenarios (-Only picks some, for example -Only S1,S2):
    S1  Container copy of the whole tree: counts, every message identical, and the Excel report READ BACK (totals, per-mailbox result, per-folder rows,
        nothing needing a look, the Outbox listed as left out).
    S2  Re-runs: (a) the same copy again must import nothing (resume journal); (b) with the journal deleted (--fresh) it must still import nothing,
        because mail already in the target is skipped (duplicate protection). Needs S1, which runs first.
    S3  The wizard's own path: copy-batch with --app-only (application permissions, no sign-in window), checked like S1.
    S4  Filters: --exclude-folders user (no user-created folders arrive), --since in the far future (nothing arrives), --max-item-mb.
    S5  Calendar and contacts with --include-pim --pim-only, app-only: default and additional calendars and contact folders arrive with matching
        counts; a second run imports nothing. This ADDS items to the target's default Calendar and Contacts, which the tool cannot remove.
        Counts and reconciliation only: events and contacts are not yet compared field by field.
    S7  Parallel mailboxes: copy-batch --parallel 2 over TWO test mailbox pairs (needs source2Upn and target2Upn in the config; the second source must already hold some synthetic mail, for example seeded with the seeder's --mailbox option). Checks both finish clean, the log lines are tagged [#1] and [#2], the two copies overlapped in time, and each mailbox's counts and field-by-field comparison are right.
    S8  Tasks, notes, journal, the in-place archive and Inbox rules, app-only. Only with -Only S8: it needs extra permissions (target app:
        MailboxFolder.ReadWrite.All, MailboxSettings.ReadWrite; source app: MailboxSettings.Read; seed app delegated: Tasks.ReadWrite,
        MailboxSettings.ReadWrite). ADDS tasks and switched-off rules to the target, which you remove by hand. For the archive, turn on the
        in-place archive for both test mailboxes and move a few test messages into the source's archive first.
    S6  Interruption: a copy is killed part-way, then run again: it must resume, end with exactly the source's counts (no duplicates) and identical messages.

  Target containers are named ZZ-Suite-<time>-<letter>; delete them in Outlook when finished (the tool has no delete on the target by design).
  Remembered sign-ins (see run-tests.ps1) make repeated runs prompt-free. Nothing here prints mail content.

.PARAMETER Only
  Run only these scenarios.
.PARAMETER Reseed
  Remove whatever seed is in the source and build the suite seed again.
.PARAMETER Cleanup
  Remove the seed from the source at the end (and forget it).
.PARAMETER Yes
  Skip the confirmation prompt.
#>
param(
    [ValidateSet('S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8')][string[]]$Only,
    [switch]$Reseed,
    [switch]$Cleanup,
    [switch]$Yes
)

$ErrorActionPreference = 'Stop'
$env:SMARTMAILBOXCOPY_TEST_HARNESS = '1'   # lets the seeder and the CLI remember sign-ins for the tenants listed in the config (see run-tests.ps1)
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo
$cfgPath = Join-Path $repo 'smartmailboxcopy.config.json'
if (-not (Test-Path $cfgPath)) { throw "smartmailboxcopy.config.json not found in $repo" }
$cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json

$seedUpn = $cfg.seedUpn
if ([string]::IsNullOrWhiteSpace($seedUpn) -or $seedUpn.StartsWith('<')) { throw 'seedUpn is not set in the config.' }
if ($cfg.targetUpn -eq $seedUpn) { throw 'The seed account is the target account. Refusing.' }
if (@($cfg.protectedMailboxes) -contains $seedUpn -or @($cfg.protectedMailboxes) -contains $cfg.targetUpn) { throw 'A protected mailbox is configured as the seed or target account. Refusing.' }
foreach ($k in 'sourceClientSecret', 'targetClientSecret') {
    if ([string]::IsNullOrWhiteSpace($cfg.$k) -or ([string]$cfg.$k).StartsWith('<')) { throw "S3 and S5 use application permissions: '$k' is not filled in the config." }
}

$pair2 = (-not [string]::IsNullOrWhiteSpace($cfg.source2Upn)) -and (-not ([string]$cfg.source2Upn).StartsWith('<')) -and (-not [string]::IsNullOrWhiteSpace($cfg.target2Upn)) -and (-not ([string]$cfg.target2Upn).StartsWith('<'))
if ($pair2) {
    if (@($cfg.protectedMailboxes) -contains $cfg.target2Upn) { throw 'target2Upn is a protected mailbox. Refusing.' }
    if ($cfg.target2Upn -eq $cfg.targetUpn -or $cfg.source2Upn -eq $cfg.sourceUpn -or $cfg.target2Upn -eq $cfg.sourceUpn -or $cfg.target2Upn -eq $seedUpn) { throw 'source2Upn/target2Upn must be different mailboxes from the first pair (and the target must not be the seed account). Refusing.' }
}
if ($Only -contains 'S7' -and -not $pair2) { throw 'S7 needs source2Upn and target2Upn (a second pair of TEST mailboxes) in smartmailboxcopy.config.json.' }

function Want([string]$Id) { ((-not $Only) -and $Id -ne 'S8') -or ($Only -contains $Id) -or ($Id -eq 'S1' -and ($Only -contains 'S2')) }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$outDir = Join-Path $env:LOCALAPPDATA 'SmartMailboxCopy\test-runs'
New-Item -ItemType Directory -Force $outDir | Out-Null
$transcript = Join-Path $outDir "suite-$stamp.txt"
. (Join-Path $PSScriptRoot 'TestSeeds.ps1')
$markerPath = Join-Path $outDir 'seed-state.json'
$seedState = Get-SeedState $markerPath
$saved = $seedState['suite']
$otherSeeds = @(Get-OtherSeedFolders $seedState 'suite')
$reuseSeed = (-not $Reseed) -and $saved

Write-Host ''
Write-Host 'This suite will:' -ForegroundColor Cyan
if ($reuseSeed) { Write-Host "  - REUSE the suite seed in the TEST mailbox $seedUpn ($($saved.folder), seeded $($saved.seededAt))" }
else { Write-Host "  - WRITE a suite seed into the TEST mailbox ${seedUpn}: mail tree, Inbox/Sent/Drafts/Deleted/Junk mail, contacts and events$(if ($saved) { ' (after removing the old seed)' })" }
if ($otherSeeds.Count -gt 0) { Write-Host "  - LEAVE ALONE the other seed$(if ($otherSeeds.Count -gt 1) { 's' }) in the source ($($otherSeeds -join ', ')); $(if ($otherSeeds.Count -eq 1) { 'it is' } else { 'they are' }) left out of every copy" }
Write-Host "  - COPY it into new ZZ-Suite-$stamp-* folders in $($cfg.targetUpn): container copies (S1, S2, S3, S4, S6$(if ($pair2) { ', S7' }))"
if (Want 'S5') { Write-Host "  - ADD calendar events and contacts to the DEFAULT Calendar and Contacts of $($cfg.targetUpn) (S5). The tool cannot remove them." }
Write-Host "  - Scenarios: $(if ($Only) { ($Only -join ', ') } else { 'S1, S2, S3, S4, S5, S6' + $(if ($pair2) { ', S7 (two mailboxes at once, into ' + $cfg.target2Upn + ')' } else { '' }) }); S3, S5 and S7 use application permissions; S6 kills a copy part-way on purpose"
if ($Cleanup) { Write-Host "  - DELETE the suite seed from $seedUpn at the end" } else { Write-Host '  - KEEP the seed in the source for the next run' }
Write-Host 'The source is only read during copies. Your protected mailbox is never used.'
if (-not $Yes) { if ((Read-Host 'Type YES to start') -ne 'YES') { Write-Host 'Cancelled.'; exit 1 } }

# ---------------------------------------------------------------- helpers
function Run-Step([string]$Name, [string]$Exe, [string[]]$StepArgs) {
    Write-Host "`n##### $Name" -ForegroundColor Cyan
    $lines = New-Object System.Collections.Generic.List[string]
    & $Exe @StepArgs 2>&1 | ForEach-Object { $s = "$_"; $lines.Add($s); if ($s -notmatch '^\s+(folder [0-9.]+ \[|…compared|progress:)') { Write-Host $s } }
    $code = $LASTEXITCODE
    Add-Content -Path $transcript -Value "##### $Name (exit code $code)"
    Add-Content -Path $transcript -Value $lines
    [pscustomobject]@{ Code = $code; Text = ($lines -join "`n") }
}

$results = [ordered]@{}
$failures = New-Object System.Collections.Generic.List[string]
function Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    $results[$Name] = $Ok
    if (-not $Ok) { $failures.Add("$Name $Detail".Trim()) }
    Write-Host ("  [{0}] {1} {2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $Detail) -ForegroundColor $(if ($Ok) { 'Green' } else { 'Red' })
}

function N($v) { $d = 0; if ([int]::TryParse([string]$v, [ref]$d)) { $d } else { 0 } }

# Reads the workbook the tool writes (inline strings and numbers): sheet name -> rows, each row a hashtable of column letter -> text.
function Read-Xlsx([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        function Part([string]$n) { $e = $zip.GetEntry($n); $r = New-Object IO.StreamReader($e.Open()); $t = $r.ReadToEnd(); $r.Close(); $t }
        [xml]$wb = Part 'xl/workbook.xml'
        $book = [ordered]@{}; $i = 0
        foreach ($s in $wb.workbook.sheets.sheet) {
            $i++; [xml]$x = Part "xl/worksheets/sheet$i.xml"; $rows = @()
            foreach ($r in $x.worksheet.sheetData.row) {
                $cells = @{}
                foreach ($c in $r.c) {
                    $col = ($c.r -replace '\d', '')
                    $val = if ($c.t -eq 'inlineStr') { $t = $c.is.t; if ($t -is [string]) { $t } else { $t.'#text' } } else { $c.v }
                    $cells[$col] = [string]$val
                }
                $rows += , $cells
            }
            $book[$s.name] = $rows
        }
        $book
    } finally { $zip.Dispose() }
}

# The first row under a titled section of the Summary sheet whose label is $Label (labels such as "Copied" repeat between sections).
function Summary-Get($rows, [string]$Section, [string]$Label) {
    $inSection = $false
    foreach ($r in $rows) {
        if ($r['A'] -eq $Section -and -not $r.ContainsKey('B')) { $inSection = $true; continue }
        if ($inSection -and $r['A'] -eq $Label) { return $r['B'] }
    }
    $null
}

function Get-ExcelPath([string]$Text) { $m = [regex]::Match($Text, 'excel:\s+(\S.*\.xlsx)'); if ($m.Success) { $m.Groups[1].Value.Trim() } else { $null } }

# The log checks every copy must pass. Returns the number of items imported (or -1).
function Assert-Copy([string]$Id, $R, [switch]$AllowZero, [switch]$NoCompare) {
    Check "$Id exit code 0" ($R.Code -eq 0) "(exit $($R.Code))"
    $m = [regex]::Match($R.Text, 'Imported (\d+), failed (\d+)')
    Check "$Id no item failed to import" ($m.Success -and $m.Groups[2].Value -eq '0')
    Check "$Id every folder count reconciles" ($R.Text -match "Every folder's item count matches" -or $R.Text -match 'Every folder holds at least')
    if (-not $NoCompare) {
        $v = [regex]::Match($R.Text, '(\d+) of (\d+) items identical on every compared field; (\d+) could not be paired')
        # messages an earlier run already found identical are not compared again, so a re-run can rightly compare none
        $earlier = $R.Text -match '[1-9]\d* messages were found identical by an earlier run'
        $ok = $v.Success -and $v.Groups[1].Value -eq $v.Groups[2].Value -and $v.Groups[3].Value -eq '0' -and ($AllowZero -or $earlier -or [int]$v.Groups[2].Value -gt 0)
        Check "$Id every message identical field by field" $ok $(if ($v.Success) { "($($v.Groups[1].Value) of $($v.Groups[2].Value), $($v.Groups[3].Value) unpaired)" } else { '(verification did not run)' })
    }
    if ($m.Success) { [int]$m.Groups[1].Value } else { -1 }
}

# Reads the Excel report back and checks it says what the log says.
function Check-Excel([string]$Id, [string]$Text, [int]$Imported, [switch]$ExpectNoUserFolders) {
    $path = Get-ExcelPath $Text
    Check "$Id Excel report written" ($path -and (Test-Path $path)) $(if ($path) { "($path)" } else { '(no excel: line)' })
    if (-not $path -or -not (Test-Path $path)) { return }
    $x = Read-Xlsx $path
    $missingSheets = @('Summary', 'Mailboxes', 'Folders', 'Needs a look', 'Left out') | Where-Object { -not $x.Contains($_) }
    Check "$Id Excel has all five sheets" (@($missingSheets).Count -eq 0) $(if ($missingSheets) { "(missing: $($missingSheets -join ', '))" } else { '' })
    $sum = $x['Summary']
    $result = ($sum | Where-Object { $_['A'] -eq 'Result' } | Select-Object -First 1)['B']
    Check "$Id Excel summary says complete" ($result -like 'Complete*') "('$result')"
    $copied = Summary-Get $sum 'Messages and items' 'Copied'
    if ($Imported -ge 0) { Check "$Id Excel items copied equals the log ($Imported)" ((N $copied) -eq $Imported) "(Excel: $copied)" }
    $mb = @($x['Mailboxes'] | Select-Object -Skip 1)
    Check "$Id Excel Mailboxes: every row Copied" ($mb.Count -ge 1 -and @($mb | Where-Object { $_['D'] -ne 'Copied' }).Count -eq 0)
    $fo = @($x['Folders'] | Select-Object -Skip 1)
    $sumCopied = ($fo | ForEach-Object { N $_['G'] } | Measure-Object -Sum).Sum
    if ($Imported -ge 0) { Check "$Id Excel Folders: per-folder copied adds up to the total" ($sumCopied -eq $Imported) "(folders: $sumCopied)" }
    Check "$Id Excel Folders: no folder failed or differs" (@($fo | Where-Object { $_['K'] -match 'failed|differs|Not created' }).Count -eq 0)
    $nl = @($x['Needs a look'] | Select-Object -Skip 1)
    Check "$Id Excel Needs a look: nothing" ($nl.Count -eq 1 -and $nl[0]['E'] -eq 'Nothing')
    $lo = ($x['Left out'] | ForEach-Object { $_['C'] }) -join "`n"
    Check "$Id Excel Left out: lists the Outbox" ($lo -match 'outbox')
    # --exclude-folders user leaves out the person's TOP-LEVEL folders (a top-level position has no dot, like "16"); a user folder inside the Inbox ("7.1") still arrives.
    if ($ExpectNoUserFolders) { Check "$Id Excel Folders: no top-level folder the person created" (@($fo | Where-Object { $_['E'] -eq 'Folder the person created' -and $_['C'] -notmatch '\.' }).Count -eq 0) }
    $x
}

# ---------------------------------------------------------------- build
Write-Host "`n##### Build" -ForegroundColor Cyan
foreach ($proj in 'src\SmartMailboxCopy.Cli\SmartMailboxCopy.Cli.csproj', 'tools\SmartMailboxCopy.Seed\SmartMailboxCopy.Seed.csproj') {
    dotnet build $proj -v q --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Build failed: $proj" }
}
$cli = Join-Path $repo 'src\SmartMailboxCopy.Cli\bin\Debug\net8.0\SmartMailboxCopyCli.dll'
$seed = Join-Path $repo 'tools\SmartMailboxCopy.Seed\bin\Debug\net8.0\SmartMailboxCopySeed.dll'

# ---------------------------------------------------------------- seed (kept between runs)
if ($reuseSeed) {
    Write-Host "`n##### Reusing the suite seed $($saved.folder); the source mailbox is not written to" -ForegroundColor Cyan
    Check 'Seed reused' $true "($($saved.folder))"
} else {
    if ($saved) {   # the suite seed also lives in the real folders (well-known mail, contacts, events), so remove everything EXCEPT the other seeds
        $keepArgs = if ($otherSeeds.Count -gt 0) { @('--keep', ($otherSeeds -join ';')) } else { @() }
        $old = Run-Step 'Remove the old suite seed (other seeds stay)' 'dotnet' (@($seed, 'cleanup', '--confirm-test-mailbox', $seedUpn) + $keepArgs)
        Check 'Old seed removed' ($old.Code -eq 0)
        if ($old.Code -eq 0) { $seedState.Remove('suite'); Save-SeedState $markerPath $seedState }
    }
    $s = Run-Step 'Seed the test source mailbox (mail tree, well-known folders, contacts and events, extra calendar and contact folder)' 'dotnet' @($seed, 'seed', '--confirm-test-mailbox', $seedUpn, '--size', 'small', '--wellknown', '--pim', '--pim-extra')
    Check 'Seed finished' ($s.Code -eq 0)
    $seedFolder = if ($s.Text -match 'Seeding (ZZ-Seed-[0-9-]+)') { $Matches[1] } else { '' }
    Check 'Seed created messages with no failures' ($s.Text -match 'Done\. (\d+) messages created, 0 bulk failures')
    if ($s.Code -eq 0 -and $seedFolder -and $s.Text -match 'Done\. (\d+) messages created') {
        $seedState['suite'] = [pscustomobject]@{ folder = $seedFolder; messages = [int]$Matches[1]; seededAt = (Get-Date -Format 'yyyy-MM-dd HH:mm') }
        Save-SeedState $markerPath $seedState
    }
}

$seedOk = ($failures.Count -eq 0)   # only a failed seed stops the suite; one scenario failing never hides the others
if (-not $seedOk) { Write-Host 'The seed step failed, so no scenario can run.' -ForegroundColor Red }
$map = Join-Path $outDir "suite-map-$stamp.csv"
"source,target`n$($cfg.sourceUpn),$($cfg.targetUpn)" | Set-Content $map
$containers = New-Object System.Collections.Generic.List[string]
function New-Container([string]$Letter) { $n = "ZZ-Suite-$stamp-$Letter"; $containers.Add($n); $n }
$cliBase = Add-SeedExcludes @($cli, 'copy-tree', '--max', '20000') $seedState 'suite'   # the other seeds' folders stay out of every copy
$batchExclude = if ($otherSeeds.Count -gt 0) { @('--exclude-folder-names', ($otherSeeds -join ';')) } else { @() }
$importedS1 = -1

# ---------------------------------------------------------------- S1
if ($seedOk -and (Want 'S1')) {
    $a = New-Container 'A'
    $r = Run-Step "S1 container copy into '$a'" 'dotnet' ($cliBase + @('--target-container', $a))
    $importedS1 = Assert-Copy 'S1' $r
    Check 'S1 copied something' ($importedS1 -gt 0) "($importedS1 items)"
    $null = Check-Excel 'S1' $r.Text $importedS1
}

# ---------------------------------------------------------------- S2
if ($seedOk -and (Want 'S2') -and $importedS1 -gt 0) {
    $a = $containers[0]
    $r = Run-Step 'S2a the same copy again: the resume journal must make it import nothing' 'dotnet' ($cliBase + @('--target-container', $a))
    $n = Assert-Copy 'S2a' $r
    Check 'S2a imported nothing' ($n -eq 0) "(imported $n)"
    $resumed = [regex]::Match($r.Text, 'Resuming: (\d+) items were already imported')
    Check 'S2a the journal knew every earlier item' ($resumed.Success -and [int]$resumed.Groups[1].Value -eq $importedS1) "($($resumed.Groups[1].Value) of $importedS1)"

    $r = Run-Step 'S2b journal deleted (--fresh): mail already in the target must still not be copied twice' 'dotnet' ($cliBase + @('--target-container', $a, '--fresh', '--allow-existing'))
    $n = Assert-Copy 'S2b' $r
    Check 'S2b imported nothing (duplicate protection)' ($n -eq 0) "(imported $n)"
    Check 'S2b said which items it skipped' ($r.Text -match 'already exist in the target \(same internet message id\)')
}

# ---------------------------------------------------------------- S3
if ($seedOk -and (Want 'S3')) {
    $b = New-Container 'B'
    $r = Run-Step "S3 app-only batch into '$b' (the wizard's path, no sign-in windows)" 'dotnet' (@($cli, 'copy-batch', '--map', $map, '--target-container', $b, '--app-only') + $batchExclude)
    $n = Assert-Copy 'S3' $r
    Check 'S3 no sign-in window was needed' ($r.Text -notmatch 'SIGN IN NOW')
    Check 'S3 batch finished with one clean mailbox' ($r.Text -match 'Batch finished: 1 done, 0 with problems, 0 failed, 0 not run')
    $rc = [regex]::Match($r.Text, 'results:\s+(\S.*\.csv)')
    Check 'S3 results CSV written and says Done' ($rc.Success -and (Test-Path $rc.Groups[1].Value.Trim()) -and ((Get-Content $rc.Groups[1].Value.Trim() -Raw) -match ',Done,'))
    if ($importedS1 -gt 0) { Check 'S3 imported what the interactive copy did' ($n -eq $importedS1) "($n vs $importedS1)" }
    $null = Check-Excel 'S3' $r.Text $n
}

# ---------------------------------------------------------------- S4
if ($seedOk -and (Want 'S4')) {
    $c4a = New-Container 'D'
    $r = Run-Step "S4a leave out the folders people created (--exclude-folders user) into '$c4a'" 'dotnet' ($cliBase + @('--target-container', $c4a, '--exclude-folders', 'user'))
    $n = Assert-Copy 'S4a' $r
    if ($importedS1 -gt 0) { Check 'S4a copied less than the full copy' ($n -ge 0 -and $n -lt $importedS1) "($n vs $importedS1)" }
    $null = Check-Excel 'S4a' $r.Text $n -ExpectNoUserFolders

    $c4b = New-Container 'E'
    $r = Run-Step "S4b only mail from the year 2099 (--since): nothing qualifies, into '$c4b'" 'dotnet' ($cliBase + @('--target-container', $c4b, '--since', '2099-01-01'))
    $n = Assert-Copy 'S4b' $r -AllowZero
    Check 'S4b copied nothing' ($n -eq 0) "(imported $n)"

    $c4c = New-Container 'F'
    $r = Run-Step "S4c skip messages over 1 MB (--max-item-mb 1) into '$c4c'" 'dotnet' ($cliBase + @('--target-container', $c4c, '--max-item-mb', '1'))
    $n = Assert-Copy 'S4c' $r -AllowZero
    if ($importedS1 -gt 0) { Check 'S4c copied no more than the full copy' ($n -ge 0 -and $n -le $importedS1) "($n vs $importedS1)" }
}

# ---------------------------------------------------------------- S5
if ($seedOk -and (Want 'S5')) {
    $pimArgs = @($cli, 'copy-batch', '--map', $map, '--merge-wellknown', '--include-pim', '--pim-only', '--allow-nonempty', '--app-only')
    $r = Run-Step 'S5a calendar events and contacts only, app-only (default and additional calendars and contact folders)' 'dotnet' $pimArgs
    $n = Assert-Copy 'S5a' $r -NoCompare
    # The merge journal remembers earlier runs, so with a reused seed nothing is copied again (and nothing is added to the target twice): that also passes.
    $journaled = [regex]::Match($r.Text, 'Resuming: (\d+) items were already imported')
    Check 'S5a copied calendar events and contacts (or the journal already holds them from an earlier run)' ($n -gt 0 -or ($journaled.Success -and [int]$journaled.Groups[1].Value -gt 0)) "($n items now, $(if ($journaled.Success) { $journaled.Groups[1].Value } else { 0 }) remembered)"
    Check 'S5a no sign-in window was needed' ($r.Text -notmatch 'SIGN IN NOW')
    Check 'S5a additional calendar and contact folders were created or reused' (([regex]::Matches($r.Text, '\[calendar\]: (created|an existing)')).Count -ge 1 -and ([regex]::Matches($r.Text, '\[contact\]: (created|an existing)')).Count -ge 1)
    Check 'S5a said events and contacts are counted, not compared' ($r.Text -match 'counted and reconciled but not yet compared field by field')
    $path = Get-ExcelPath $r.Text
    if ($path -and (Test-Path $path)) {
        $x = Read-Xlsx $path
        $fo = @($x['Folders'] | Select-Object -Skip 1)
        $pim = @($fo | Where-Object { $_['E'] -in 'Calendar', 'Contacts' })
        Check 'S5a Excel Folders: the default Calendar and Contacts are there' ($pim.Count -ge 2)
        Check 'S5a Excel Folders: every folder done, none failed' (@($fo | Where-Object { $_['K'] -ne 'Done' -and $_['K'] -ne 'Left out' }).Count -eq 0)
        Check 'S5a Excel Folders: copied + already there = the source items, in every folder' (@($fo | Where-Object { (N $_['G']) + (N $_['H']) -ne (N $_['F']) }).Count -eq 0)
        Check 'S5a Excel Folders: the target holds at least the source items' (@($fo | Where-Object { $_['J'] -ne '' -and (N $_['J']) -lt (N $_['F']) }).Count -eq 0)
    } else { Check 'S5a Excel report written' $false }

    $r = Run-Step 'S5b the same again: events and contacts are not checked for duplicates, so the journal alone must make it import nothing' 'dotnet' $pimArgs
    $n = Assert-Copy 'S5b' $r -NoCompare
    Check 'S5b imported nothing' ($n -eq 0) "(imported $n)"
}

# ---------------------------------------------------------------- S6
if ($seedOk -and (Want 'S6')) {
    $g = New-Container 'G'
    $args6 = $cliBase + @('--target-container', $g)
    $out6 = Join-Path $outDir "suite-s6-$stamp.out.txt"; $err6 = Join-Path $outDir "suite-s6-$stamp.err.txt"
    Write-Host "`n##### S6 start a copy into '$g' and kill it part-way" -ForegroundColor Cyan
    $p = Start-Process dotnet -ArgumentList $args6 -RedirectStandardOutput $out6 -RedirectStandardError $err6 -PassThru -WindowStyle Hidden
    $deadline = (Get-Date).AddMinutes(6); $killed = $false
    while ((Get-Date) -lt $deadline -and -not $p.HasExited) {
        if (Test-Path $out6) { if (Select-String -Path $out6 -Pattern 'progress: (50|75|100|125|150) imported' -Quiet) { break } }
        Start-Sleep -Seconds 2
    }
    if (-not $p.HasExited) { taskkill /PID $p.Id /T /F | Out-Null; $killed = $true; Start-Sleep 2 }
    $partial = if (Test-Path $out6) { (Select-String -Path $out6 -Pattern 'progress: (\d+) imported' | Select-Object -Last 1) } else { $null }
    Check 'S6 the copy was interrupted part-way' ($killed -and $partial) $(if ($partial) { "($($partial.Matches[0].Groups[0].Value))" } else { '' })
    if ($killed -and $partial) {
        $r = Run-Step 'S6 run it again: it must resume where it stopped' 'dotnet' $args6
        $n = Assert-Copy 'S6' $r   # container mode: the counts must EQUAL the source's, so a duplicate would show as a mismatch here
        $res = [regex]::Match($r.Text, 'Resuming: (\d+) items were already imported')
        Check 'S6 it resumed from the journal' ($res.Success -and [int]$res.Groups[1].Value -gt 0) "($($res.Groups[1].Value) already done, $n imported now)"
        # Items imported just before the kill may not have reached the journal; the duplicate check then skips them ("N items already exist in the target"), so they count too.
        $dupSkipped = 0; foreach ($mm in [regex]::Matches($r.Text, '(\d+) items already exist in the target \(same internet message id\)')) { $dupSkipped += [int]$mm.Groups[1].Value }
        if ($importedS1 -gt 0 -and $res.Success) { Check 'S6 resumed plus duplicate-skipped plus new equals the whole tree' (([int]$res.Groups[1].Value + $dupSkipped + $n) -eq $importedS1) "($($res.Groups[1].Value) journaled + $dupSkipped found already in the target + $n imported now vs $importedS1)" }
    }
}

# ---------------------------------------------------------------- S7
if ($seedOk -and $pair2 -and (Want 'S7')) {
    $h = New-Container 'H'
    $map2 = Join-Path $outDir "suite-map2-$stamp.csv"
    "source,target`n$($cfg.sourceUpn),$($cfg.targetUpn)`n$($cfg.source2Upn),$($cfg.target2Upn)" | Set-Content $map2
    $r = Run-Step "S7 two mailboxes at the same time (--parallel 2) into '$h' in both targets" 'dotnet' (@($cli, 'copy-batch', '--map', $map2, '--target-container', $h, '--app-only', '--parallel', '2') + $batchExclude)
    Check 'S7 exit code 0' ($r.Code -eq 0) "(exit $($r.Code))"
    Check 'S7 batch finished with two clean mailboxes' ($r.Text -match 'Batch finished: 2 done, 0 with problems, 0 failed, 0 not run')
    Check 'S7 the log said two mailboxes run together' ($r.Text -match 'Copying 2 mailboxes at the same time')
    $lines = $r.Text -split "`n"
    foreach ($k in 1, 2) {
        Check "S7 mailbox $k lines are tagged [#$k]" (@($lines | Where-Object { $_ -match "\[#$k\] " }).Count -gt 10)
        Check "S7 mailbox $k imported with no failure" ($r.Text -match "\[#$k\] .*Imported (\d+), failed 0")
        Check "S7 mailbox $k counts reconcile" ($r.Text -match "\[#$k\] Every folder's item count matches")
        $v = [regex]::Match($r.Text, "\[#$k\] (\d+) of (\d+) items identical on every compared field; (\d+) could not be paired")
        Check "S7 mailbox $k every message identical" ($v.Success -and $v.Groups[1].Value -eq $v.Groups[2].Value -and $v.Groups[3].Value -eq '0' -and [int]$v.Groups[2].Value -gt 0) $(if ($v.Success) { "($($v.Groups[1].Value) of $($v.Groups[2].Value))" } else { '(verification did not run)' })
    }
    # overlap: mailbox 2 must have STARTED before mailbox 1 finished, otherwise nothing ran in parallel
    $start2 = ($lines | Select-String -Pattern '\[#2\] ##### Mailbox 2 of 2' | Select-Object -First 1).LineNumber
    $end1 = ($lines | Select-String -Pattern '\[#1\] .*Done in' | Select-Object -Last 1).LineNumber
    Check 'S7 the two copies overlapped in time' ($start2 -and $end1 -and $start2 -lt $end1) "(mailbox 2 started at log line $start2, mailbox 1 finished at $end1)"
    $rc = [regex]::Match($r.Text, 'results:\s+(\S.*\.csv)')
    Check 'S7 results CSV lists both mailboxes as Done' ($rc.Success -and (Test-Path $rc.Groups[1].Value.Trim()) -and ([regex]::Matches((Get-Content $rc.Groups[1].Value.Trim() -Raw), ',Done,')).Count -eq 2)
    $il = [regex]::Match($r.Text, 'Item list:\s+(\S.*\.csv)')
    if ($il.Success -and (Test-Path $il.Groups[1].Value.Trim())) {
        $boxes = @(Import-Csv $il.Groups[1].Value.Trim() | Select-Object -ExpandProperty mailbox -Unique | Sort-Object)
        Check 'S7 the item list names both mailboxes (1 and 2)' (($boxes -join ',') -eq '1,2') "(found: $($boxes -join ','))"
    } else { Check 'S7 the item list was written' $false }
    $thr = [regex]::Matches($r.Text, 'Throttle responses: (\d+)') | ForEach-Object { [int]$_.Groups[1].Value }
    Write-Host "  [info] Throttle responses per mailbox: $($thr -join ', ')  (a few are normal; many means use --parallel 1)" -ForegroundColor Yellow
}

# ---------------------------------------------------------------- S8
if ($seedOk -and (Want 'S8')) {
    $k = Run-Step 'S8 seed tasks and Inbox rules into the source' 'dotnet' @($seed, 'seed', '--confirm-test-mailbox', $seedUpn, '--count', '0', '--other', '--rules')
    Check 'S8 seed finished' ($k.Code -eq 0)
    $leaveOut = @($otherSeeds) + @([regex]::Matches($k.Text, 'ZZ-Seed-\d{8}-\d{6}') | ForEach-Object Value) + @($seedState['suite'].folder) | Where-Object { $_ } | Select-Object -Unique
    $s8 = @($cli, 'copy-batch', '--map', $map, '--merge-wellknown', '--allow-nonempty', '--include-other', '--include-archive', '--include-rules',
        '--exclude-folders', 'inbox,sentitems,drafts,deleteditems,junkemail,archive', '--app-only')
    if ($leaveOut) { $s8 += @('--exclude-folder-names', ($leaveOut -join ';')) }
    $r = Run-Step 'S8a tasks, notes, journal, archive and rules' 'dotnet' $s8
    Check 'S8a exit code 0' ($r.Code -eq 0) "(exit $($r.Code))"
    Check 'S8a no sign-in window was needed' ($r.Text -notmatch 'SIGN IN NOW')
    Check 'S8a rules were created switched off' ($r.Text -match 'created, switched off' -or $r.Text -match 'already in the target')
    Check 'S8a the archive was handled' ($r.Text -match '=== Archive mailbox')
    if ($r.Text -match 'the source mailbox has no in-place archive') { Write-Host '  [info] No archive on the source, so this run did not copy one.' -ForegroundColor Yellow }
    $r = Run-Step 'S8b the same again: nothing may be copied twice' 'dotnet' $s8
    Check 'S8b imported nothing' (([regex]::Matches($r.Text, 'Imported [1-9]\d*, failed')).Count -eq 0)
    Check 'S8b rules left as they are' ($r.Text -notmatch 'created, switched off')
    Write-Host "  Check by hand in $($cfg.targetUpn): the tasks in To Do/Outlook, and two ZZ-Seed- Inbox rules that are OFF." -ForegroundColor Yellow
}

# ---------------------------------------------------------------- cleanup and verdict
if ($Cleanup) {
    $keepArgs = if ($otherSeeds.Count -gt 0) { @('--keep', ($otherSeeds -join ';')) } else { @() }
    $k = Run-Step 'Remove the suite seed from the source (other seeds stay)' 'dotnet' (@($seed, 'cleanup', '--confirm-test-mailbox', $seedUpn) + $keepArgs)
    Check 'Cleanup finished' ($k.Code -eq 0)
    if ($k.Code -eq 0) { $seedState.Remove('suite'); Save-SeedState $markerPath $seedState }
}

Write-Host ''
$pass = $failures.Count -eq 0
Write-Host ("RESULT: {0}  ({1} of {2} checks passed)" -f $(if ($pass) { 'PASS' } else { 'FAIL' }), @($results.Values | Where-Object { $_ }).Count, $results.Count) -ForegroundColor $(if ($pass) { 'Green' } else { 'Red' })
if (-not $pass) { $failures | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red } }
Write-Host "Transcript: $transcript"
if ($containers.Count -gt 0) { Write-Host "Delete these folders from $($cfg.targetUpn) in Outlook when finished: $($containers -join ', ')" }
if ($pair2 -and (Want 'S7')) { Write-Host "S7 also created the ZZ-Suite-$stamp-H folder in $($cfg.target2Upn) (and in $($cfg.targetUpn)); delete both in Outlook when finished." }
if (Want 'S5') { Write-Host "S5 added calendar events and contacts to the default Calendar and Contacts of $($cfg.targetUpn); remove them in Outlook if you do not want them." }
if (-not $Cleanup) { Write-Host 'The suite seed stays in the source and is reused next time (-Cleanup removes it, -Reseed rebuilds it).' }
exit $(if ($pass) { 0 } else { 1 })
