<#
.SYNOPSIS
Copies mailbox permissions between tenants in two steps: export from the source (read only), then apply to the target.
.DESCRIPTION
Sign in yourself first with Connect-ExchangeOnline (ExchangeOnlineManagement module), to the SOURCE tenant for -Export and to the
TARGET tenant for -Apply.  Covers Full Access, Send As, Send on Behalf, and the permissions on the Calendar and Inbox folders.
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
    [switch]$Commit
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
        foreach ($who in (Get-Mailbox -Identity $mailbox).GrantSendOnBehalfTo) { Add-Found $mailbox 'SendOnBehalf' $who 'SendOnBehalf' '' }
        foreach ($type in 'Calendar', 'Inbox') {
            $folder = Get-MailboxFolderStatistics -Identity $mailbox -FolderScope $type | Where-Object { "$($_.FolderType)" -eq $type } | Select-Object -First 1
            if (-not $folder) { continue }
            Get-MailboxFolderPermission -Identity "${mailbox}:$("$($folder.FolderPath)".Replace('/', '\'))" |
                Where-Object { "$($_.User)" -notin 'Default', 'Anonymous' } |
                ForEach-Object { Add-Found $mailbox 'Folder' $(if ($_.User.ADRecipient) { $_.User.ADRecipient.PrimarySmtpAddress } else { "$($_.User)" }) ($_.AccessRights -join ';') $type }
        }
    }
    $found | Export-Csv -Path $File -NoTypeInformation -Encoding utf8
    Write-Host "Exported $($found.Count) permissions from $($pairs.Count) mailboxes.  Nothing was changed."
    return
}

$done = 0; $skipped = 0; $failed = 0
foreach ($p in Import-Csv $File) {
    $mailbox = $pairs["$($p.Mailbox)".ToLowerInvariant()]
    $trustee = $pairs["$($p.Trustee)".ToLowerInvariant()]
    if (-not $mailbox -or -not $trustee) { Write-Warning "Skipped $($p.Kind) on $($p.Mailbox) for $($p.Trustee): not both in the map."; $skipped++; continue }
    $what = "$($p.Kind) $($p.Folder) on $mailbox for $trustee ($($p.Rights))"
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
            default { throw "unknown kind" }
        }
        Write-Host "Granted: $what"; $done++
    }
    catch { Write-Warning "Failed: $what - $($_.Exception.Message)"; $failed++ }
}
if ($Commit) { Write-Host "Granted $done, skipped $skipped, failed $failed." }
else { Write-Host "Dry run: nothing was changed ($skipped would be skipped).  Add -Commit to grant." }
