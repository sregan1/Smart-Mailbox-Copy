# Offline tests for the two PowerShell tools: Exchange and Graph calls are replaced by fakes.  Run: pwsh tests/Test-Scripts.ps1
$ErrorActionPreference = 'Stop'
$tools = Join-Path $PSScriptRoot '..\tools'
$dir = Join-Path ([IO.Path]::GetTempPath()) "smc-test-$([guid]::NewGuid().ToString('N'))"
New-Item -ItemType Directory $dir | Out-Null
$script:fails = 0
function Assert($ok, $name) { if ($ok) { Write-Host "PASS $name" } else { Write-Host "FAIL $name"; $script:fails++ } }

$global:writes = [System.Collections.Generic.List[string]]::new()
function global:Get-Recipient { param($Identity, $ErrorAction) if ($Identity -like '*@*') { [pscustomobject]@{ PrimarySmtpAddress = $Identity } } }
function global:Get-MailboxPermission { param($Identity)
    [pscustomobject]@{ User = 'bob@a.test'; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false }
    [pscustomobject]@{ User = 'NT AUTHORITY\SELF'; AccessRights = @('FullAccess'); IsInherited = $false; Deny = $false }
    [pscustomobject]@{ User = 'admin@a.test'; AccessRights = @('FullAccess'); IsInherited = $true; Deny = $false } }
function global:Get-RecipientPermission { param($Identity) [pscustomobject]@{ Trustee = 'bob@a.test'; AccessRights = @('SendAs') } }
function global:Get-Mailbox { param($Identity) [pscustomobject]@{ GrantSendOnBehalfTo = @('stranger@a.test') } }
function global:Get-MailboxFolderStatistics { param($Identity, $FolderScope) [pscustomobject]@{ FolderType = $FolderScope; FolderPath = "/$FolderScope" } }
function global:Get-MailboxFolderPermission { param($Identity)
    [pscustomobject]@{ User = 'Default'; AccessRights = @('AvailabilityOnly') }
    if ($Identity -like '*Calendar') { [pscustomobject]@{ User = 'bob@a.test'; AccessRights = @('Editor') } } }
function global:Add-MailboxPermission { param($Identity, $User, $AccessRights, $InheritanceType, [switch]$Confirm) $global:writes.Add("full $Identity $User") }
function global:Add-RecipientPermission { param($Identity, $Trustee, $AccessRights, [switch]$Confirm) $global:writes.Add("sendas $Identity $Trustee") }
function global:Set-Mailbox { param($Identity, $GrantSendOnBehalfTo) $global:writes.Add("behalf $Identity") }
function global:Add-MailboxFolderPermission { param($Identity, $User, $AccessRights) $global:writes.Add("folder $Identity $User $AccessRights") }

try {
    $map = Join-Path $dir 'map.csv'; $file = Join-Path $dir 'perms.csv'
    "source,target`nann@a.test,ann@b.test`nbob@a.test,bob@b.test" | Set-Content $map
    $script = Join-Path $tools 'Copy-MailboxPermissions.ps1'

    & $script -Export -Map $map -File $file 6>$null
    $rows = @(Import-Csv $file | Where-Object Mailbox -eq 'ann@a.test')
    Assert ($rows.Count -eq 4) 'export finds full access, send as, send on behalf and the calendar permission'
    Assert (-not ($rows.Trustee -match 'SELF|admin@')) 'export leaves out self and inherited entries'
    Assert ($global:writes.Count -eq 0) 'export changes nothing'

    & $script -Apply -Map $map -File $file 6>$null 3>$null
    Assert ($global:writes.Count -eq 0) 'apply without -Commit changes nothing'

    & $script -Apply -Map $map -File $file -Commit 6>$null 3>$null
    Assert ($global:writes -contains 'full ann@b.test bob@b.test') 'full access is granted to the mapped person'
    Assert ($global:writes -contains 'sendas ann@b.test bob@b.test') 'send as is granted'
    Assert ($global:writes -contains 'folder ann@b.test:\Calendar bob@b.test Editor') 'calendar permission is granted'
    Assert (-not ($global:writes -match 'behalf|stranger')) 'a delegate who is not in the map is skipped'

    $threw = $false; try { & $script -Map $map -File $file } catch { $threw = $true }
    Assert $threw 'neither -Export nor -Apply is refused'

    # group probe: one token request and one read, nothing else
    $global:calls = [System.Collections.Generic.List[string]]::new()
    function global:Invoke-RestMethod { param($Method, $Uri, $Body, $Headers) $global:calls.Add("$Method $Uri")
        if ($Uri -like '*token') { [pscustomobject]@{ access_token = 't' } } else { [pscustomobject]@{ value = @([pscustomobject]@{ type = 'IPF.Note' }) } } }
    $cfg = Join-Path $dir 'cfg.json'
    '{"sourceTenant":"t","sourceClientId":"c","sourceClientSecret":"s"}' | Set-Content $cfg
    & (Join-Path $tools 'Probe-GroupMailbox.ps1') -MailboxGuid ([guid]::NewGuid()) -Config $cfg 6>$null
    Assert ($global:calls.Count -eq 2 -and $global:calls[1] -like 'Get *admin/exchange/mailboxes/MBX:*') 'group probe only reads'

    # the app's driver: checks the tenant at each sign-in and grants only after YES
    $global:domains = @{ source = 'a.test'; target = 'b.test' }; $global:side = 0
    function global:Connect-ExchangeOnline { param($ShowBanner, $UserPrincipalName, [switch]$DisableWAM) $global:side++ }
    function global:Disconnect-ExchangeOnline { param($Confirm) }
    function global:Get-AcceptedDomain { [pscustomobject]@{ DomainName = $(if ($global:side % 2 -eq 1) { $global:domains.source } else { $global:domains.target }) } }
    $driver = Join-Path $tools 'Invoke-PermissionCopy.ps1'; $stdin = [Console]::In
    foreach ($answer in 'NO', 'YES') {
        $global:writes.Clear(); $global:side = 0
        [Console]::SetIn([IO.StringReader]::new($answer))
        & $driver -Map $map -File $file 6>$null 3>$null
        if ($answer -eq 'NO') { Assert ($global:writes.Count -eq 0) 'driver grants nothing without YES' }
        else { Assert ($global:writes.Count -eq 3) 'driver grants after YES' }
    }
    $global:writes.Clear(); $global:side = 0; $global:domains.target = 'other.test'
    [Console]::SetIn([IO.StringReader]::new('YES'))
    $threw = $false; try { & $driver -Map $map -File $file 6>$null 3>$null } catch { $threw = $true }
    Assert ($threw -and $global:writes.Count -eq 0) 'driver refuses a sign-in to the wrong tenant'
    [Console]::SetIn($stdin)
}
finally { Remove-Item -Recurse -Force $dir }
if ($script:fails) { Write-Host "$($script:fails) failed"; exit 1 }
Write-Host 'All script tests passed.'
