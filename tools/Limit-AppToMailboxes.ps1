<#
.SYNOPSIS
Limits one of the tool's app registrations to the members of a group, using Exchange Online's RBAC for Applications.
.DESCRIPTION
Run it once per tenant after Connect-ExchangeOnline as an Exchange administrator.  It shows what it would do unless -Commit is given.
Exchange permissions granted here ADD to the ones consented in Microsoft Entra, so afterwards remove the matching application permissions
(Mail.*, MailboxItem.*, MailboxFolder.*, Calendars.*, Contacts.*, MailboxSettings.*) from the app registration, or the limit does nothing.
Some organizations must run Enable-OrganizationCustomization once before -Commit can create the management scope (Exchange says so
if it is needed).  It applies to the whole organization, so decide on it before running it.
User.Read.All stays in Entra.  Permissions granted this way do not appear in the app's token, so the tool's connection check reports them as
missing although the copy works for members of the group.  Changes can take up to two hours to apply.
.EXAMPLE
.\Limit-AppToMailboxes.ps1 -Side Source -AppId <client id> -ObjectId <enterprise application object id> -Group migration-mailboxes@contoso.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Source', 'Target')][string]$Side,
    [Parameter(Mandatory)][guid]$AppId,
    [Parameter(Mandatory)][guid]$ObjectId,
    [Parameter(Mandatory)][string]$Group,
    [switch]$Commit
)
$ErrorActionPreference = 'Stop'
$roles = if ($Side -eq 'Source') { 'Application Mail.Read', 'Application MailboxItem.Export.All', 'Application MailboxItem.Read.All', 'Application MailboxFolder.Read.All' }
         else { 'Application Mail.ReadWrite', 'Application MailboxItem.ImportExport.All', 'Application MailboxItem.Read.All', 'Application MailboxFolder.Read.All', 'Application Calendars.ReadWrite', 'Application Contacts.ReadWrite' }
$dn = (Get-DistributionGroup -Identity $Group).DistinguishedName
$scope = "SmartMailboxCopy-$Side-$AppId"
$filter = "MemberOfGroup -eq '$($dn.Replace("'", "''"))'"
if (-not $Commit) {
    Write-Host "Would register app $AppId, create the management scope $scope ($filter) and assign: $($roles -join ', ')."
    Write-Host 'Nothing was changed.  Add -Commit to do it.'
    return
}
if (-not (Get-ServicePrincipal -Identity $ObjectId -ErrorAction SilentlyContinue)) { New-ServicePrincipal -AppId $AppId -ObjectId $ObjectId -DisplayName "Smart Mailbox Copy $Side" | Out-Null }
if (-not (Get-ManagementScope -Identity $scope -ErrorAction SilentlyContinue)) { New-ManagementScope -Name $scope -RecipientRestrictionFilter $filter | Out-Null }
foreach ($role in $roles) {
    try { New-ManagementRoleAssignment -App $ObjectId -Role $role -CustomResourceScope $scope | Out-Null; Write-Host "Assigned $role" }
    catch { Write-Warning "Not assigned: $role - $($_.Exception.Message)" }
}
Write-Host 'Done.  Now remove those application permissions from the app registration in Microsoft Entra.'
