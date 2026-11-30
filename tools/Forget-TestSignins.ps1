<#
.SYNOPSIS
  Deletes the sign-ins the test harness remembered (tools\run-tests.ps1 and the seeder), so the next harness run signs in again.

.DESCRIPTION
  The harness remembers interactive sign-ins only for the tenant IDs listed under "rememberSignInTenants" in smartmailboxcopy.config.json.
  They are kept, encrypted for your Windows user, in %LOCALAPPDATA%\SmartMailboxCopy\signin-cache. This removes those files. It touches nothing else.
#>
$dir = Join-Path $env:LOCALAPPDATA 'SmartMailboxCopy\signin-cache'
if (-not (Test-Path $dir)) { Write-Host 'Nothing remembered.'; exit 0 }
$files = @(Get-ChildItem $dir -File)
$files | Remove-Item -Force
Write-Host "Removed $($files.Count) remembered sign-in file(s) from $dir. The next harness run signs in again."
