# Stand-in for the real module, used by test/powershell.test.js. The tenant is described
# as JSON in $env:STUB_TENANT. Like the real Get-EXOMailbox, the stub returns
# GrantSendOnBehalfTo only when it is requested.
$tenant = $env:STUB_TENANT | ConvertFrom-Json -AsHashtable

function Connect-ExchangeOnline {
    [CmdletBinding()]
    param($AppId, $CertificateFilePath, [securestring]$CertificatePassword, $Organization, [switch]$ShowBanner)
    if ($tenant.connectError) { throw $tenant.connectError }
    if ($tenant.expectPassword) {
        $actual = if ($CertificatePassword) { ConvertFrom-SecureString $CertificatePassword -AsPlainText }
        if ($actual -ne $tenant.expectPassword) { throw "wrong certificate password" }
        if ($env:EXO_CERT_PASSWORD) { throw "password is still in the environment" }
    }
}

function Disconnect-ExchangeOnline { [CmdletBinding(SupportsShouldProcess)] param() }

function Get-User {
    [CmdletBinding()] param($Identity)
    if ($tenant.userError) { throw $tenant.userError }
    [pscustomobject]$tenant.user
}

function Get-EXOMailbox {
    [CmdletBinding()] param($ResultSize, [string[]]$PropertySets, [string[]]$Properties)
    foreach ($m in $tenant.mailboxes) {
        $props = @{
            Identity = $m.name; Name = $m.name; Guid = $m.guid; DisplayName = $m.name; UserPrincipalName = $m.upn
            RecipientTypeDetails = 'SharedMailbox'
        }
        if ($Properties -contains 'GrantSendOnBehalfTo' -or $PropertySets -contains 'Delivery') {
            $props.GrantSendOnBehalfTo = $m.onBehalf
        }
        [pscustomobject]$props
    }
}

function Get-MailboxPermission {
    [CmdletBinding()] param($Identity, $User)
    $m = $tenant.mailboxes | Where-Object { $_.name -eq $Identity }
    if ($m.error) { Write-Error $m.error; return }
    if ($m.fullAccess) {
        [pscustomobject]@{ AccessRights = @('FullAccess'); Deny = $false; IsInherited = $false }
    }
}

function Get-RecipientPermission {
    [CmdletBinding()] param($Trustee, $ResultSize)
    if ($tenant.sendAsError) { throw $tenant.sendAsError }
    $tenant.mailboxes | Where-Object { $_.sendAs } | ForEach-Object {
        [pscustomobject]@{ Identity = $_.name; AccessControlType = 'Allow' }
    }
}

function Get-Recipient {
    [CmdletBinding()] param($Identity)
    $r = $tenant.recipients[$Identity]
    if (-not $r) { throw "The operation couldn't be performed because object '$Identity' couldn't be found." }
    if ($r.error) { throw $r.error }
    [pscustomobject]$r
}
