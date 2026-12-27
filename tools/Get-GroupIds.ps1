# Used by the app's "Group mailboxes" window.  READ-ONLY: signs in to each tenant and reports the tenant id and the group's mailbox
# (Exchange) GUID, which only Exchange PowerShell knows.
param(
    [Parameter(Mandatory)][string]$SourceGroup,
    [Parameter(Mandatory)][string]$TargetGroup,
    [string]$SourceAdmin = '',
    [string]$TargetAdmin = ''
)
$ErrorActionPreference = 'Stop'
if (-not (Get-Command Connect-ExchangeOnline -ErrorAction SilentlyContinue)) { Write-Host '::NOMODULE::'; exit 3 }

foreach ($side in @(@('source', $SourceGroup, $SourceAdmin), @('target', $TargetGroup, $TargetAdmin))) {
    $name, $group, $admin = $side
    Write-Host "Sign in to the $($name.ToUpper()) tenant with an Exchange administrator..."
    $p = @{ ShowBanner = $false }
    if ($admin) { $p.UserPrincipalName = $admin }
    if ((Get-Command Connect-ExchangeOnline).Parameters.ContainsKey('DisableWAM')) { $p.DisableWAM = $true }
    Connect-ExchangeOnline @p
    try {
        $tenant = @(Get-ConnectionInformation)[0].TenantID
        $g = Get-UnifiedGroup -Identity $group
        if (@($g).Count -ne 1) { throw "More than one group matches the $name group.  Use its email address." }
        Write-Host "::GROUP::$name::$tenant::$($g.ExchangeGuid)"
    }
    finally { Disconnect-ExchangeOnline -Confirm:$false }
}
