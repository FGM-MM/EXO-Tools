#Requires -Version 7.6
<#
.SYNOPSIS
    Retrieves all mailbox permissions granted to a specific user in Exchange Online.

.DESCRIPTION
    This script connects to Exchange Online using app-only authentication (certificate)
    and finds all mailboxes where the specified user has been delegated access via:
      - Full Access (open / manage mailbox)
      - Send As (send email as the mailbox owner)
      - Send on Behalf (send email on behalf of the mailbox owner)

    The last line of stdout is a single JSON object that the web app parses:
      { "permissions": [ ... ], "warnings": [ ... ] }
    A lookup that fails is never skipped silently: it adds an entry to "warnings",
    so an incomplete result cannot be mistaken for "no permissions".

    Only access granted directly to the user is reported. Access the user has through
    membership of a group is not resolved.

.PARAMETER UserPrincipalName
    The UPN of the user whose mailbox permissions should be enumerated.

.PARAMETER AppId
    The Application (client) ID of the Azure AD app registration used for EXO app-only auth.

.PARAMETER CertificatePath
    Path to the PFX certificate file for app-only authentication.

.PARAMETER Organization
    The primary domain of the M365 tenant, e.g. contoso.onmicrosoft.com

.NOTES
    Requires ExchangeOnlineManagement module v3.10.1 or later, which needs PowerShell 7.6.
    The PFX password (if any) is read from the EXO_CERT_PASSWORD environment variable, not
    from a parameter, because command lines are visible to every process on the host.
    The app registration must have the Exchange.ManageAsApp permission granted
    and the app must be assigned the "Exchange Administrator" (or equivalent) role.
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $true)]
    [string]$UserPrincipalName,

    [Parameter(Mandatory = $true)]
    [string]$AppId,

    [Parameter(Mandatory = $true)]
    [string]$CertificatePath,

    [Parameter(Mandatory = $true)]
    [string]$Organization
)

$ErrorActionPreference = "Stop"

$certificatePassword = $env:EXO_CERT_PASSWORD
Remove-Item Env:EXO_CERT_PASSWORD -ErrorAction SilentlyContinue

# Write a plain message to stderr and stop. (Write-Error would throw here because of
# $ErrorActionPreference, and would bury the message under colour codes and source lines.)
function Stop-WithError {
    param([string]$Message)
    [Console]::Error.WriteLine($Message)
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
    exit 1
}

# ---------------------------------------------------------------------------
# Ensure the ExchangeOnlineManagement module is available
# ---------------------------------------------------------------------------
$minVersion = [Version]"3.10.1"
$module = Get-Module -ListAvailable -Name ExchangeOnlineManagement |
    Sort-Object Version -Descending |
    Select-Object -First 1

if (-not $module -or $module.Version -lt $minVersion) {
    Write-Host "Installing ExchangeOnlineManagement module (minimum v$minVersion)..." -ForegroundColor Yellow
    try {
        Install-Module -Name ExchangeOnlineManagement `
            -MinimumVersion $minVersion.ToString() `
            -Force -AllowClobber -Scope CurrentUser -Repository PSGallery
    } catch {
        Stop-WithError "Failed to install ExchangeOnlineManagement: $_"
    }
}

Import-Module ExchangeOnlineManagement -MinimumVersion $minVersion.ToString() -ErrorAction Stop

# ---------------------------------------------------------------------------
# Connect to Exchange Online (app-only)
# ---------------------------------------------------------------------------
try {
    if ($certificatePassword) {
        $secPwd = ConvertTo-SecureString -String $certificatePassword -AsPlainText -Force
        Connect-ExchangeOnline `
            -AppId $AppId `
            -CertificateFilePath $CertificatePath `
            -CertificatePassword $secPwd `
            -Organization $Organization `
            -ShowBanner:$false `
            -ErrorAction Stop
    } else {
        Connect-ExchangeOnline `
            -AppId $AppId `
            -CertificateFilePath $CertificatePath `
            -Organization $Organization `
            -ShowBanner:$false `
            -ErrorAction Stop
    }
} catch {
    Stop-WithError "Failed to connect to Exchange Online: $_"
}

# ---------------------------------------------------------------------------
# Helper – resolve the target user's identity properties
# ---------------------------------------------------------------------------
try {
    $targetUser = Get-User -Identity $UserPrincipalName -ErrorAction Stop
} catch {
    Stop-WithError "Could not look up user '$UserPrincipalName' in Exchange Online: $_"
}

$results  = [System.Collections.Generic.List[hashtable]]::new()
$warnings = [System.Collections.Generic.List[string]]::new()

# ---------------------------------------------------------------------------
# Retrieve all mailboxes once (reused for all three permission types)
# ---------------------------------------------------------------------------
Write-Host "Retrieving all mailboxes..." -ForegroundColor Cyan
try {
    # GrantSendOnBehalfTo is not in the default (Minimum) property set and must be requested.
    $allMailboxes = @(Get-EXOMailbox -ResultSize Unlimited -PropertySets Minimum `
        -Properties GrantSendOnBehalfTo -ErrorAction Stop)
} catch {
    Stop-WithError "Failed to retrieve mailboxes: $_"
}
Write-Host "Checking permissions across $($allMailboxes.Count) mailbox(es)..." -ForegroundColor Cyan

# ---------------------------------------------------------------------------
# 1. Full Access
# ---------------------------------------------------------------------------
Write-Host "Checking Full Access permissions..." -ForegroundColor Yellow
$fullAccessCount = 0
$fullAccessErrors = [System.Collections.Generic.List[string]]::new()

foreach ($mbx in $allMailboxes) {
    # A null identity would make the cmdlet return every object, so never pass one.
    $mailboxId = $mbx.Identity ? $mbx.Identity : $mbx.UserPrincipalName
    try {
        $perms = Get-MailboxPermission -Identity $mailboxId -User $UserPrincipalName -ErrorAction Stop
        if ($perms) {
            foreach ($p in $perms) {
                if (($p.AccessRights -contains "FullAccess") -and ($p.Deny -eq $false) -and ($p.IsInherited -eq $false)) {
                    $results.Add(@{
                        MailboxDisplayName = $mbx.DisplayName
                        MailboxUPN         = $mbx.UserPrincipalName
                        MailboxType        = $mbx.RecipientTypeDetails.ToString()
                        PermissionType     = "FullAccess"
                        AccessRights       = ($p.AccessRights -join ", ")
                        IsInherited        = $false
                    })
                    $fullAccessCount++
                }
            }
        }
    } catch {
        $fullAccessErrors.Add("$($mbx.UserPrincipalName): $($_.Exception.Message)")
    }
}
if ($fullAccessErrors.Count) {
    $warnings.Add("Full Access could not be checked for $($fullAccessErrors.Count) of " +
        "$($allMailboxes.Count) mailbox(es). First error: $($fullAccessErrors[0])")
}
Write-Host "  Full Access: $fullAccessCount permission(s) found." -ForegroundColor Green

# ---------------------------------------------------------------------------
# 2. Send As  (Get-RecipientPermission is efficient – single query by trustee)
# ---------------------------------------------------------------------------
Write-Host "Checking Send As permissions..." -ForegroundColor Yellow
$sendAsCount = 0

try {
    $sendAsPerms = Get-RecipientPermission -Trustee $UserPrincipalName -ResultSize Unlimited -ErrorAction Stop
    foreach ($p in $sendAsPerms) {
        if ($p.AccessControlType -eq "Allow") {
            # Look up the matching mailbox for display name / type
            $mbxInfo = $allMailboxes | Where-Object { $_.Identity -eq $p.Identity } | Select-Object -First 1
            $results.Add(@{
                MailboxDisplayName = if ($mbxInfo) { $mbxInfo.DisplayName } else { $p.Identity }
                MailboxUPN         = if ($mbxInfo) { $mbxInfo.UserPrincipalName } else { $p.Identity }
                MailboxType        = if ($mbxInfo) { $mbxInfo.RecipientTypeDetails.ToString() } else { "Unknown" }
                PermissionType     = "SendAs"
                AccessRights       = "SendAs"
                IsInherited        = $false
            })
            $sendAsCount++
        }
    }
} catch {
    $warnings.Add("Send As permissions could not be retrieved: $($_.Exception.Message)")
}
Write-Host "  Send As: $sendAsCount permission(s) found." -ForegroundColor Green

# ---------------------------------------------------------------------------
# 3. Send on Behalf  (stored in GrantSendOnBehalfTo on each mailbox)
# ---------------------------------------------------------------------------
Write-Host "Checking Send on Behalf permissions..." -ForegroundColor Yellow
$sobCount = 0

# Values that identify the target user uniquely. DisplayName is deliberately not one of
# them because two users can share it.
$uniqueIds = @(
    $UserPrincipalName
    $targetUser.UserPrincipalName
    $targetUser.Name
    $targetUser.Identity
    $targetUser.Id
    $targetUser.DistinguishedName
    $targetUser.Guid
    $targetUser.ExternalDirectoryObjectId
) | Where-Object { $_ } | ForEach-Object { $_.ToString() }

$targetGuids = @($targetUser.Guid, $targetUser.ExternalDirectoryObjectId) |
    Where-Object { $_ } | ForEach-Object { $_.ToString() }

# Decide whether one GrantSendOnBehalfTo entry is the target user. Comparison is exact
# ("Jan Meier" must not match "Jan Meiers"). An entry in another format is resolved to a
# recipient and compared by ID; answers are cached because delegates repeat a lot.
$delegateCache = @{}
# Most delegates are mailboxes that are already loaded; those need no extra query.
foreach ($mbx in $allMailboxes) {
    $ids = @($mbx.Guid, $mbx.ExternalDirectoryObjectId) | Where-Object { $_ } | ForEach-Object { "$_" }
    if (-not $ids -or ($ids | Where-Object { $targetGuids -contains $_ })) { continue }
    foreach ($id in @($mbx.Name, $mbx.Identity, $mbx.DistinguishedName) + $ids) {
        if ($id) { $delegateCache["$id"] = $false }
    }
}
$unresolvedDelegates = [System.Collections.Generic.List[string]]::new()
function Test-IsTargetUser {
    param([string]$Entry)
    if ([string]::IsNullOrWhiteSpace($Entry)) { return $false }
    if ($uniqueIds -contains $Entry) { return $true }
    if ($delegateCache.ContainsKey($Entry)) { return $delegateCache[$Entry] }

    $isTarget = $false
    try {
        $recipient = @(Get-Recipient -Identity $Entry -ErrorAction Stop)
        if ($recipient.Count -eq 1) {
            $ids = @($recipient[0].Guid, $recipient[0].ExternalDirectoryObjectId) |
                Where-Object { $_ } | ForEach-Object { $_.ToString() }
            $isTarget = [bool]($ids | Where-Object { $targetGuids -contains $_ })
        } else {
            $unresolvedDelegates.Add("'$Entry' matches $($recipient.Count) recipients")
        }
    } catch {
        # A deleted delegate stays in the list and cannot be resolved; that is not the
        # target user, who exists. Anything else, or an entry that carries the target's
        # display name, is reported because it might be.
        if ($_.Exception.Message -notmatch "ManagementObjectNotFound|couldn.t be found|could not be found" -or
            $Entry -eq $targetUser.DisplayName) {
            $unresolvedDelegates.Add("'$Entry': $($_.Exception.Message)")
        }
    }
    $delegateCache[$Entry] = $isTarget
    return $isTarget
}

foreach ($mbx in $allMailboxes) {
    if (-not $mbx.GrantSendOnBehalfTo -or $mbx.GrantSendOnBehalfTo.Count -eq 0) { continue }

    $isDelegate = $false
    foreach ($entry in $mbx.GrantSendOnBehalfTo) {
        if (Test-IsTargetUser -Entry "$entry") {
            $isDelegate = $true
            break
        }
    }

    if ($isDelegate) {
        $results.Add(@{
            MailboxDisplayName = $mbx.DisplayName
            MailboxUPN         = $mbx.UserPrincipalName
            MailboxType        = $mbx.RecipientTypeDetails.ToString()
            PermissionType     = "SendOnBehalf"
            AccessRights       = "SendOnBehalf"
            IsInherited        = $false
        })
        $sobCount++
    }
}
if ($unresolvedDelegates.Count) {
    $warnings.Add("$($unresolvedDelegates.Count) Send on Behalf delegate(s) could not be " +
        "identified. First: $($unresolvedDelegates[0])")
}
Write-Host "  Send on Behalf: $sobCount permission(s) found." -ForegroundColor Green

Write-Host "Total permissions found: $($results.Count)" -ForegroundColor Cyan

# ---------------------------------------------------------------------------
# Disconnect and output JSON
# ---------------------------------------------------------------------------
try {
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
} catch { }

# Emit the result as the last stdout line. Non-ASCII characters are escaped so the output
# does not depend on the console encoding.
[ordered]@{
    permissions = $results.ToArray()
    warnings    = $warnings.ToArray()
} | ConvertTo-Json -Depth 4 -Compress -EscapeHandling EscapeNonAscii
