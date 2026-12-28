<#
.SYNOPSIS
Copies mailbox permissions and a few Exchange settings between tenants in two steps: export from the source (read only), then apply to the target.
.DESCRIPTION
Sign in yourself first with Connect-ExchangeOnline (ExchangeOnlineManagement module), to the SOURCE tenant for -Export and to the
TARGET tenant for -Apply.  Covers Full Access, Send As, Send on Behalf, and the permissions on the Calendar and Inbox folders.  It also adds each source mailbox's
old internal address to the target as an X500 alias (so replies to old mail still arrive), copies booking rules of room and equipment
mailboxes and the safe and blocked sender lists, and reports forwarding without ever setting it.
The map is the same source,target CSV that copy-batch uses.  It must list the mailboxes AND the people who have access to them.
-Apply only shows what it would do unless -Commit is given.  Nothing is ever removed.
.EXAMPLE
.\Copy-MailboxPermissions.ps1 -Export -Map map.csv -File permissions.csv
.\Copy-MailboxPermissions.ps1 -Apply -Map map.csv -File permissions.csv
.\Copy-MailboxPermissions.ps1 -Apply -Map map.csv -File permissions.csv -Commit
#>
[CmdletBinding()]
param(
    [switch]$Export,
    [switch]$Apply,
    [Parameter(Mandatory)][string]$Map,
    [Parameter(Mandatory)][string]$File,
    [switch]$Commit,
    # a text file with one address per line: a target mailbox that has any of them is never changed
    [string]$ProtectedFile = ''
)
$ErrorActionPreference = 'Stop'
if ($Export -eq $Apply) { throw 'Give exactly one of -Export or -Apply.' }

$pairs = @{}
foreach ($row in Import-Csv $Map) { if ($row.source -and $row.target) { $pairs[$row.source.Trim().ToLowerInvariant()] = $row.target.Trim() } }

function Get-Address($who) {
    if (-not $who) { return $null }
    $r = Get-Recipient -Identity "$who" -ErrorAction SilentlyContinue
    if ($r) { return "$($r.PrimarySmtpAddress)" }
    if ("$who" -like '*@*') { return "$who" }
    return $null
}

$bookingSettings = 'AutomateProcessing', 'BookingWindowInDays', 'MaximumDurationInMinutes', 'AllowConflicts', 'AllowRecurringMeetings', 'AllBookInPolicy', 'DeleteSubject', 'AddOrganizerToSubject'

if ($Export) {
    $found = [System.Collections.Generic.List[object]]::new()
    function Add-Found($mailbox, $kind, $who, $rights, $folder) {
        $address = Get-Address $who
        if ($address -and $address -ne $mailbox) {
            $found.Add([pscustomobject]@{ Mailbox = $mailbox; Kind = $kind; Trustee = $address; Rights = $rights; Folder = $folder })
        }
    }
    foreach ($mailbox in $pairs.Keys) {
        Get-MailboxPermission -Identity $mailbox |
            Where-Object { -not $_.IsInherited -and -not $_.Deny -and "$($_.User)" -ne 'NT AUTHORITY\SELF' -and "$($_.AccessRights)" -match 'FullAccess' } |
            ForEach-Object { Add-Found $mailbox 'FullAccess' $_.User 'FullAccess' '' }
        Get-RecipientPermission -Identity $mailbox |
            Where-Object { "$($_.Trustee)" -ne 'NT AUTHORITY\SELF' -and "$($_.AccessRights)" -match 'SendAs' } |
            ForEach-Object { Add-Found $mailbox 'SendAs' $_.Trustee 'SendAs' '' }
        $info = Get-Mailbox -Identity $mailbox
        foreach ($who in $info.GrantSendOnBehalfTo) { Add-Found $mailbox 'SendOnBehalf' $who 'SendOnBehalf' '' }
        function Add-Setting($kind, $value, $part) { if ("$value") { $found.Add([pscustomobject]@{ Mailbox = $mailbox; Kind = $kind; Trustee = ''; Rights = "$value"; Folder = $part }) } }
        if ($info.LegacyExchangeDN) { Add-Setting 'X500' "X500:$($info.LegacyExchangeDN)" '' }
        foreach ($address in $info.EmailAddresses) { if ("$address" -like 'x500:*') { Add-Setting 'X500' "X500:$("$address".Substring(5))" '' } }
        Add-Setting 'Forwarding' $info.ForwardingSmtpAddress ''
        Add-Setting 'Forwarding' $info.ForwardingAddress ''
        if ("$($info.RecipientTypeDetails)" -in 'RoomMailbox', 'EquipmentMailbox') {
            $booking = Get-CalendarProcessing -Identity $mailbox
            foreach ($name in $bookingSettings) { Add-Setting 'Booking' $booking.$name $name }
            foreach ($who in $booking.ResourceDelegates) { Add-Found $mailbox 'ResourceDelegate' $who 'ResourceDelegate' '' }
        }
        if (Get-Command Get-MailboxJunkEmailConfiguration -ErrorAction SilentlyContinue) {
            $junk = Get-MailboxJunkEmailConfiguration -Identity $mailbox
            foreach ($entry in $junk.TrustedSendersAndDomains) { Add-Setting 'Junk' $entry 'TrustedSendersAndDomains' }
            foreach ($entry in $junk.BlockedSendersAndDomains) { Add-Setting 'Junk' $entry 'BlockedSendersAndDomains' }
        }
        foreach ($type in 'Calendar', 'Inbox') {
            $folder = Get-MailboxFolderStatistics -Identity $mailbox -FolderScope $type | Where-Object { "$($_.FolderType)" -eq $type } | Select-Object -First 1
            if (-not $folder) { continue }
            Get-MailboxFolderPermission -Identity "${mailbox}:$("$($folder.FolderPath)".Replace('/', '\'))" |
                Where-Object { "$($_.User)" -notin 'Default', 'Anonymous' } |
                ForEach-Object { Add-Found $mailbox 'Folder' $(if ($_.User.ADRecipient) { $_.User.ADRecipient.PrimarySmtpAddress } else { "$($_.User)" }) ($_.AccessRights -join ';') $type }
        }
    }
    $found | Export-Csv -Path $File -NoTypeInformation -Encoding utf8
    Write-Host "Exported $($found.Count) permissions and settings from $($pairs.Count) mailboxes.  Nothing was changed."
    return
}

$protected = @()
if ($ProtectedFile -and (Test-Path $ProtectedFile)) { $protected = @(Get-Content $ProtectedFile | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ }) }
$checked = @{}
function Test-Protected($address) {
    if (-not $protected) { return $false }
    if (-not $checked.ContainsKey($address)) {
        $all = @($address)
        $r = Get-Recipient -Identity $address -ErrorAction SilentlyContinue
        if ($r) { $all += "$($r.PrimarySmtpAddress)"; $all += @($r.EmailAddresses | ForEach-Object { "$_" -replace '^smtp:', '' }); $all += "$($r.WindowsLiveID)" }
        $checked[$address] = [bool]($all | Where-Object { "$_".ToLowerInvariant() -in $protected })
    }
    return $checked[$address]
}

$done = 0; $skipped = 0; $failed = 0
foreach ($p in Import-Csv $File) {
    $mailbox = $pairs["$($p.Mailbox)".ToLowerInvariant()]
    $setting = $p.Kind -in 'X500', 'Booking', 'Junk', 'Forwarding'
    $trustee = if ($setting) { '' } else { $pairs["$($p.Trustee)".ToLowerInvariant()] }
    if (-not $mailbox -or (-not $setting -and -not $trustee)) { Write-Warning "Skipped $($p.Kind) on $($p.Mailbox) for $($p.Trustee): not both in the map."; $skipped++; continue }
    if (Test-Protected $mailbox) { Write-Warning "Skipped $($p.Kind) on $($mailbox): it is on the never-write-to list."; $skipped++; continue }
    if ($p.Kind -eq 'Forwarding') { Write-Host "Not set (reported only): $($p.Mailbox) forwards to $($p.Rights)"; continue }
    $what = if ($setting) { "$($p.Kind) $($p.Folder) on $mailbox ($($p.Rights))" } else { "$($p.Kind) $($p.Folder) on $mailbox for $trustee ($($p.Rights))" }
    if (-not $Commit) { Write-Host "Would grant: $what"; continue }
    try {
        switch ($p.Kind) {
            'FullAccess' { Add-MailboxPermission -Identity $mailbox -User $trustee -AccessRights FullAccess -InheritanceType All -Confirm:$false | Out-Null }
            'SendAs' { Add-RecipientPermission -Identity $mailbox -Trustee $trustee -AccessRights SendAs -Confirm:$false | Out-Null }
            'SendOnBehalf' { Set-Mailbox -Identity $mailbox -GrantSendOnBehalfTo @{ Add = $trustee } }
            'Folder' {
                $folder = Get-MailboxFolderStatistics -Identity $mailbox -FolderScope $p.Folder | Where-Object { "$($_.FolderType)" -eq $p.Folder } | Select-Object -First 1
                if (-not $folder) { throw "the target has no $($p.Folder) folder" }
                Add-MailboxFolderPermission -Identity "${mailbox}:$("$($folder.FolderPath)".Replace('/', '\'))" -User $trustee -AccessRights ($p.Rights -split ';') | Out-Null
            }
            'X500' { Set-Mailbox -Identity $mailbox -EmailAddresses @{ Add = $p.Rights } }
            'ResourceDelegate' { Set-CalendarProcessing -Identity $mailbox -ResourceDelegates @{ Add = $trustee } }
            'Booking' {
                if ($p.Folder -notin $bookingSettings) { throw "unknown booking setting" }
                $value = if ($p.Rights -in 'True', 'False') { $p.Rights -eq 'True' } else { $p.Rights }
                $change = @{ Identity = $mailbox; "$($p.Folder)" = $value }
                Set-CalendarProcessing @change
            }
            'Junk' {
                if ($p.Folder -notin 'TrustedSendersAndDomains', 'BlockedSendersAndDomains') { throw "unknown list" }
                $change = @{ Identity = $mailbox; "$($p.Folder)" = @{ Add = $p.Rights } }
                Set-MailboxJunkEmailConfiguration @change
            }
            default { throw "unknown kind" }
        }
        Write-Host "Granted: $what"; $done++
    }
    catch { Write-Warning "Failed: $what - $($_.Exception.Message)"; $failed++ }
}
if ($Commit) { Write-Host "Granted $done, skipped $skipped, failed $failed." }
else { Write-Host "Dry run: nothing was changed ($skipped would be skipped).  Add -Commit to grant." }
