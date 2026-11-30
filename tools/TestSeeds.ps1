# Shared by run-tests.ps1 and run-suite.ps1 (dot-sourced). Keeps track of which seeds are in the TEST source mailbox.
#
# Several seeds can sit in the source at once, one per profile:
#   small   about 110 messages: the default of run-tests.ps1
#   suite   the seed of run-suite.ps1: a small tree, well-known-folder mail, contacts and events
#   volume  about 10,000 messages and three 25 MB attachments: kept for a full test (run-tests.ps1 -Size volume)
# A copy reads the whole source tree, so each run leaves the OTHER profiles' seed folders out of its copy (--exclude-folder-names) and tests only
# its own. State lives in %LOCALAPPDATA%\SmartMailboxCopy\test-runs\seed-state.json.

function Get-SeedState([string]$Path) {
    $state = [ordered]@{}
    if (-not (Test-Path $Path)) { return $state }
    $j = Get-Content $Path -Raw | ConvertFrom-Json
    if ($j.PSObject.Properties.Name -contains 'seeds') {
        foreach ($p in $j.seeds.PSObject.Properties) { $state[$p.Name] = $p.Value }
    } elseif ($j.PSObject.Properties.Name -contains 'size') {   # the earlier single-seed format
        $state[[string]$j.size] = [pscustomobject]@{ folder = $j.folder; messages = $j.messages; seededAt = $j.seededAt }
    }
    $state
}

function Save-SeedState([string]$Path, $State) {
    if ($State.Count -eq 0) { Remove-Item $Path -Force -ErrorAction SilentlyContinue; return }
    @{ seeds = $State } | ConvertTo-Json -Depth 4 | Set-Content $Path
}

# The seed folders of every profile except this one.
function Get-OtherSeedFolders($State, [string]$Profile) {
    @($State.Keys | Where-Object { $_ -ne $Profile } | ForEach-Object { $State[$_].folder })
}

# Adds --exclude-folder-names for the other profiles' seed folders to a copy command line.
function Add-SeedExcludes([string[]]$CopyArgs, $State, [string]$Profile) {
    $others = Get-OtherSeedFolders $State $Profile
    if ($others.Count -gt 0) { $CopyArgs + @('--exclude-folder-names', ($others -join ';')) } else { $CopyArgs }
}
