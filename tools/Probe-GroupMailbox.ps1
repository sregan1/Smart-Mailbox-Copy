<#
.SYNOPSIS
READ-ONLY experiment: can the mailbox import/export API see a Microsoft 365 group mailbox?
.DESCRIPTION
Microsoft does not document group mailboxes for this API, so the product does not copy them.  This lists the folders (names are not
printed) to find out.  Uses the SOURCE application credentials from the config file.  The app may also need the Exchange
administrator role.  Get the GUID with:  (Get-MailboxFolderStatistics <group> | ...) or Get-UnifiedGroup <group> | fl ExchangeGuid
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][guid]$MailboxGuid,
    [string]$Config = (Join-Path $PSScriptRoot '..\smartmailboxcopy.config.json')
)
$ErrorActionPreference = 'Stop'
$c = Get-Content $Config -Raw | ConvertFrom-Json
$app = if ($c.sourceAppClientId) { $c.sourceAppClientId } else { $c.sourceClientId }
$token = (Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($c.sourceTenant)/oauth2/v2.0/token" -Body @{
        client_id = $app; client_secret = $c.sourceClientSecret; grant_type = 'client_credentials'; scope = 'https://graph.microsoft.com/.default' }).access_token
$id = "MBX:$MailboxGuid@$($c.sourceTenant)"
$folders = (Invoke-RestMethod -Method Get -Headers @{ Authorization = "Bearer $token" } -Uri "https://graph.microsoft.com/v1.0/admin/exchange/mailboxes/$id/folders?`$top=100").value
Write-Host "The API returned $(@($folders).Count) folders for the group mailbox."
$folders | Group-Object type | ForEach-Object { Write-Host "  $($_.Name): $($_.Count)" }
