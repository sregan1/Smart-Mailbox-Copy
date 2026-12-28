# Used by the app's "Mailbox permissions" window.  Reads permissions in the source, shows what would be granted in the target, and grants
# only after the caller answers YES on standard input.  Each sign-in is checked against the mailbox domains before anything is read or written.
param(
    [Parameter(Mandatory)][string]$Map,
    [Parameter(Mandatory)][string]$File,
    [string]$SourceAdmin = '',
    [string]$TargetAdmin = ''
)
$ErrorActionPreference = 'Stop'
$copy = Join-Path $PSScriptRoot 'Copy-MailboxPermissions.ps1'
if (-not (Get-Command Connect-ExchangeOnline -ErrorAction SilentlyContinue)) { Write-Host '::NOMODULE::'; exit 3 }

function Connect-Side($admin, $side) {
    Write-Host "Sign in to the $($side.ToUpper()) tenant with an Exchange administrator..."
    $p = @{ ShowBanner = $false }
    if ($admin) { $p.UserPrincipalName = $admin }
    if ((Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')) { $p.DisableWAM = $true }
    Connect-ExchangeOnline @p
    $domains = @(Get-AcceptedDomain | ForEach-Object { "$($_.DomainName)".ToLowerInvariant() })
    $wanted = @(Import-Csv $Map | ForEach-Object { ("$($_.$side)" -split '@')[-1].Trim().ToLowerInvariant() } | Sort-Object -Unique)
    $missing = @($wanted | Where-Object { $_ -notin $domains })
    if ($missing) { throw "Signed in to the wrong tenant: it does not have the $side domain $($missing -join ', ').  Nothing was changed." }
}

$connected = $false
try {
    Connect-Side $SourceAdmin 'source'; $connected = $true
    & $copy -Export -Map $Map -File $File
    Disconnect-ExchangeOnline -Confirm:$false; $connected = $false
    if (-not (Test-Path $File) -or -not @(Import-Csv $File)) { Write-Host 'There are no permissions to copy.'; return }
    Connect-Side $TargetAdmin 'target'; $connected = $true
    $protected = Join-Path (Split-Path $Map) 'protected.txt'
    & $copy -Apply -Map $Map -File $File -ProtectedFile $protected
    Write-Host '::CONFIRM::'
    if ([Console]::In.ReadLine() -eq 'YES') { & $copy -Apply -Map $Map -File $File -ProtectedFile $protected -Commit }
    else { Write-Host 'Nothing was granted.' }
}
finally { if ($connected) { Disconnect-ExchangeOnline -Confirm:$false } }
