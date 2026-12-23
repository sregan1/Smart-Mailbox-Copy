<#
.SYNOPSIS
  Automated end-to-end test: seed a TEST source mailbox, copy the whole tree to the target, verify, report PASS or FAIL.

.DESCRIPTION
  Steps (each is a LIVE action; the script asks once at the start, and you must be at the keyboard for the browser sign-ins):
    1. Build.
    2. Seed   (sign in as the seed account)        writes synthetic mail into the TEST source mailbox only.
    3. Copy   (sign in as source, then as target)   copy-tree into a new, timestamped container folder, then
                                                      reconcile counts and compare every message field by field.
    4. Cleanup (optional, -Cleanup; one more sign-in as the seed account) deletes the ZZ-Seed-* folders from the source.
  The script never reads or prints mail content. The target container is NOT deleted: the tool has no delete on the target by design.
  Delete the ZZ-Test-* folder in the target mailbox yourself when you are done.

.PARAMETER Size
  small (about 110 messages, the DEFAULT) or volume (about 10,000 messages and three 25 MB attachments: the full test).
  Each size is its own seed, KEPT in the source between runs (test-runs\seed-state.json), so the big one is built once. Both can sit in the source at
  once: a run copies only its own seed and leaves the other seeds' folders out (--exclude-folder-names), so the everyday small test stays small while
  the 10,000-message seed waits for a full test. Use -Reseed to rebuild this size's seed and -Cleanup to remove it (other seeds are untouched).
  Note: with -Merge, a reused seed was already merged by an earlier run, so the resume journal skips those items; use -Reseed to test a fresh merge.

.PARAMETER Cleanup
  Remove this run's seed folder from the source after the copy (and forget it). Off by default so the seed can be reused.
.PARAMETER Reseed
  Remove this size's saved seed and build a new one, even if it exists.
.PARAMETER Yes
  Skip the confirmation prompt (use only when you are sure).
#>
param(
    [ValidateSet('small', 'volume')][string]$Size = 'small',
    [switch]$Cleanup,
    [switch]$Reseed,
    [switch]$Merge,         # M2: merge into the target's REAL Inbox/Sent/etc. instead of a ZZ-Test container (adds mail that cannot be removed by the tool)
    [switch]$AllowNonEmpty,  # with -Merge: add alongside mail already in the target's folders
    [switch]$Yes
)

$ErrorActionPreference = 'Stop'
# Test harness only: lets the seeder and the CLI REMEMBER their interactive sign-ins between runs (encrypted for your Windows user), but only for
# the tenant IDs listed under "rememberSignInTenants" in smartmailboxcopy.config.json. Nothing outside this harness sets this, so a normal CLI run
# or the wizard never remembers anything. Clear what was remembered with tools\Forget-TestSignins.ps1.
$env:SMARTMAILBOXCOPY_TEST_HARNESS = '1'
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo
$cfgPath = Join-Path $repo 'smartmailboxcopy.config.json'
if (-not (Test-Path $cfgPath)) { throw "smartmailboxcopy.config.json not found in $repo" }
$cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json

$seedUpn = $cfg.seedUpn
if ([string]::IsNullOrWhiteSpace($seedUpn) -or $seedUpn.StartsWith('<')) { throw 'seedUpn is not set in the config.' }
if ($cfg.targetUpn -eq $seedUpn) { throw 'The seed account is the target account. Refusing.' }
if (@($cfg.protectedMailboxes) -contains $seedUpn -or @($cfg.protectedMailboxes) -contains $cfg.targetUpn) { throw 'A protected mailbox is configured as the seed or target account. Refusing.' }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$container = "ZZ-Test-$stamp"
$outDir = Join-Path $env:LOCALAPPDATA 'SmartMailboxCopy\test-runs'
New-Item -ItemType Directory -Force $outDir | Out-Null
$transcript = Join-Path $outDir "test-$stamp.txt"

# Each size's seed lives in the source mailbox until -Cleanup; seed-state.json says which are there, so each is built once and reused.
. (Join-Path $PSScriptRoot 'TestSeeds.ps1')
$markerPath = Join-Path $outDir 'seed-state.json'
$seedState = Get-SeedState $markerPath
$saved = $seedState[$Size]
$otherSeeds = @(Get-OtherSeedFolders $seedState $Size)
$reuseSeed = (-not $Reseed) -and $saved

Write-Host ''
Write-Host 'This test will:' -ForegroundColor Cyan
if ($reuseSeed) { Write-Host "  1. REUSE the seed already in the TEST mailbox $seedUpn ($($saved.folder), seeded $($saved.seededAt); nothing is written to it)" }
else { Write-Host "  1. WRITE $(if ($Size -eq 'volume') { 'about 10,000' } else { 'about 110' }) synthetic messages into the TEST mailbox $seedUpn (sign-in 1)$(if ($saved) { ' after removing the old seed of this size' })" }
if ($otherSeeds.Count -gt 0) { Write-Host "     (the other seed$(if ($otherSeeds.Count -gt 1) { 's' }) in the source, $($otherSeeds -join ', '), stay$(if ($otherSeeds.Count -eq 1) { 's' }) untouched and $(if ($otherSeeds.Count -eq 1) { 'is' } else { 'are' }) left out of this copy)" }
if ($Merge) { Write-Host "  2. MERGE that mailbox's whole mail tree into the REAL Inbox, Sent Items, Drafts etc. of $($cfg.targetUpn) (sign-ins 2 and 3). The tool cannot remove what it adds." }
else { Write-Host "  2. COPY that mailbox's whole mail tree into a new folder '$container' in $($cfg.targetUpn) (sign-ins 2 and 3)" }
Write-Host '  3. Verify counts and every message, field by field'
if ($Cleanup) { Write-Host "  4. DELETE the ZZ-Seed-* folders from $seedUpn (sign-in 4)" } else { Write-Host '  4. KEEP the seed in the source for the next run (use -Cleanup to remove it)' }
Write-Host "The source is only read during the copy. Your protected mailbox is never used."
if (-not $Yes) { if ((Read-Host 'Type YES to start') -ne 'YES') { Write-Host 'Cancelled.'; exit 1 } }

function Run-Step([string]$Name, [string]$Exe, [string[]]$StepArgs) {
    Write-Host "`n##### $Name" -ForegroundColor Cyan
    $lines = New-Object System.Collections.Generic.List[string]
    & $Exe @StepArgs 2>&1 | ForEach-Object { $s = "$_"; $lines.Add($s); Write-Host $s }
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

# ---- 1. build ----
Write-Host "`n##### Build" -ForegroundColor Cyan
# Only what the harness runs: the command line and the seeder. (Building the whole solution also rebuilds the wizard, which fails while the wizard
# or Visual Studio has its files open.)
foreach ($proj in 'src\SmartMailboxCopy.Cli\SmartMailboxCopy.Cli.csproj', 'tools\SmartMailboxCopy.Seed\SmartMailboxCopy.Seed.csproj') {
    dotnet build $proj -v q --nologo | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Build failed: $proj" }
}
$cli = Join-Path $repo 'src\SmartMailboxCopy.Cli\bin\Debug\net8.0\SmartMailboxCopyCli.dll'
$seed = Join-Path $repo 'tools\SmartMailboxCopy.Seed\bin\Debug\net8.0\SmartMailboxCopySeed.dll'

# ---- 2. seed ----
if ($reuseSeed) {
    Write-Host "`n##### Reusing the saved seed $($saved.folder) ($($saved.messages) messages); the source mailbox is not written to" -ForegroundColor Cyan
    $seedFolder = $saved.folder
    Check 'Seed reused' $true "($($saved.folder))"
} else {
    if ($saved) {   # -Reseed: remove just this size's old seed (other seeds stay)
        $old = Run-Step 'Remove the old seed of this size' 'dotnet' @($seed, 'cleanup', '--confirm-test-mailbox', $seedUpn, '--only', $saved.folder)
        Check 'Old seed removed' ($old.Code -eq 0)
        if ($old.Code -eq 0) { $seedState.Remove($Size); Save-SeedState $markerPath $seedState }
    }
    $s = Run-Step 'Seed the test source mailbox' 'dotnet' @($seed, 'seed', '--confirm-test-mailbox', $seedUpn, '--size', $Size)
    Check 'Seed finished' ($s.Code -eq 0)
    $seedFolder = if ($s.Text -match 'Seeding (ZZ-Seed-[0-9-]+)') { $Matches[1] } else { '' }
    Check 'Seed created messages with no failures' ($s.Text -match 'Done\. (\d+) messages created, 0 bulk failures') ($(if ($s.Text -match 'Done\. (\d+) messages created') { "($($Matches[1]) messages)" } else { '' }))
    if ($s.Code -eq 0 -and $seedFolder -and $s.Text -match 'Done\. (\d+) messages created') {
        $seedState[$Size] = [pscustomobject]@{ folder = $seedFolder; messages = [int]$Matches[1]; seededAt = (Get-Date -Format 'yyyy-MM-dd HH:mm') }
        Save-SeedState $markerPath $seedState
    }
}

# ---- 3. copy ----
if ($failures.Count -eq 0) {
    $copyArgs = Add-SeedExcludes @($cli, 'copy-tree', '--max', '20000') $seedState $Size   # leaves the other seeds' folders out of this copy
    if ($Merge) { $copyArgs += '--merge-wellknown'; if ($AllowNonEmpty) { $copyArgs += '--allow-nonempty' } } else { $copyArgs += @('--target-container', $container) }
    $c = Run-Step "$(if ($Merge) { 'Merge the whole tree into the real folders' } else { "Copy the whole tree into '$container'" }) and verify" 'dotnet' $copyArgs
    Check 'Copy exited cleanly (exit code 0)' ($c.Code -eq 0) "(exit code $($c.Code))"
    Check 'No item failed to import' ($c.Text -match 'failed 0\.' -or $c.Text -match 'Imported \d+, failed 0')
    Check 'Every folder count matches' ($c.Text -match "Every folder's item count matches" -or $c.Text -match 'Every folder holds at least its source')
    $m = [regex]::Match($c.Text, '(\d+) of (\d+) items identical on every compared field; (\d+) could not be paired')
    Check 'Every message identical field by field' ($m.Success -and $m.Groups[1].Value -eq $m.Groups[2].Value -and [int]$m.Groups[2].Value -gt 0 -and $m.Groups[3].Value -eq '0') $(if ($m.Success) { "($($m.Groups[1].Value) of $($m.Groups[2].Value) identical, $($m.Groups[3].Value) unpaired)" } else { '(verification did not run)' })
    $x = [regex]::Match($c.Text, 'excel:\s+(\S.*\.xlsx)')
    Check 'Excel report written' ($x.Success -and (Test-Path $x.Groups[1].Value.Trim())) $(if ($x.Success) { "($($x.Groups[1].Value.Trim()))" } else { '(no excel: line in the output)' })
    $tot = [regex]::Match($c.Text, '(\d+) folders to copy, \d+ skipped, (\d+) items in total')
    if ($tot.Success) { Write-Host "  Copied tree: $($tot.Groups[1].Value) folders, $($tot.Groups[2].Value) items." }
    $ver = [regex]::Match($c.Text, 'Fields that differed, by number of items: (.+)')
    if ($ver.Success) { Write-Host "  Fields that differed: $($ver.Groups[1].Value)" }
}

# ---- 4. cleanup ----
if ($Cleanup) {
    $k = Run-Step 'Clean up this run''s seed in the source (other seeds stay)' 'dotnet' @($seed, 'cleanup', '--confirm-test-mailbox', $seedUpn, '--only', $seedFolder)
    Check 'Cleanup finished' ($k.Code -eq 0)
    if ($k.Code -eq 0) { $seedState.Remove($Size); Save-SeedState $markerPath $seedState }
}

# ---- verdict ----
Write-Host ''
$pass = $failures.Count -eq 0
Write-Host ("RESULT: {0}  ({1} of {2} checks passed)" -f $(if ($pass) { 'PASS' } else { 'FAIL' }), @($results.Values | Where-Object { $_ }).Count, $results.Count) -ForegroundColor $(if ($pass) { 'Green' } else { 'Red' })
if (-not $pass) { $failures | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red } }
Write-Host "Transcript: $transcript"
Write-Host "Logs:       $env:LOCALAPPDATA\SmartMailboxCopy\logs   Reports: $env:LOCALAPPDATA\SmartMailboxCopy\reports"
if (-not $Merge) { Write-Host "The target container '$container' remains in $($cfg.targetUpn); delete it in Outlook when finished." }
else { Write-Host "Mail was added to the real folders of $($cfg.targetUpn); remove it in Outlook if you do not want it." }
if (-not $Cleanup -and $seedFolder) { Write-Host "The seeded folder '$seedFolder' stays in the source and is reused by the next run of the same -Size. Run with -Cleanup (or -Reseed to rebuild it) when you want it gone." }
exit $(if ($pass) { 0 } else { 1 })
