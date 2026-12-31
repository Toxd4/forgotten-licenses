<#
.SYNOPSIS
    Finds Microsoft 365 accounts that are disabled, expired or gone, but still hold a paid license.

.DESCRIPTION
    Compares three things for every licensed user:
      - the account state in Microsoft Entra ID (via Microsoft Graph)
      - the account state in the on-premises Active Directory (via LDAP, optional)
      - the way the license was assigned (directly or through a group)

    The script is read-only. It sends only GET requests to Graph and only searches Active Directory.

    On-premises accounts are matched by SID, so running it from the wrong domain never produces false matches.

.PARAMETER TenantId
    Tenant ID or domain, for example contoso.com. Needed if you manage several tenants.

.PARAMETER SharedMailbox
    User principal names of shared, room and equipment mailboxes. A disabled account is normal for them,
    so they are rated "Review" instead of "Alert". See the README for how to export the list.

.PARAMETER Price
    Monthly price per license, by SKU part number: @{ SPB = 20.60; EXCHANGESTANDARD = 3.70 }

.PARAMETER ExcludeSku
    SKU part numbers to ignore. The default covers common free licenses.

.PARAMETER SkipActiveDirectory
    Do not query the on-premises Active Directory.

.PARAMETER Demo
    Show the report with fictional data. No sign-in, no module needed.

.EXAMPLE
    .\Find-ForgottenLicense.ps1 -Demo | Format-Table

.EXAMPLE
    .\Find-ForgottenLicense.ps1 -TenantId contoso.com -Price @{ SPB = 20.60 } | Export-Csv report.csv -NoTypeInformation

.OUTPUTS
    One object per account: Rating, Reason, Name, Account, Licenses, Assignment, Source, LastSignIn, MonthlyCost

.LINK
    https://stacklog.net
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [string]$TenantId,
    [string[]]$SharedMailbox = @(),
    [hashtable]$Price = @{},
    [string[]]$ExcludeSku = @('FLOW_FREE', 'POWER_BI_STANDARD', 'TEAMS_EXPLORATORY', 'WINDOWS_STORE', 'RIGHTSMANAGEMENT_ADHOC'),
    [switch]$SkipActiveDirectory,
    [switch]$Demo
)

# Shown in the window. Raise it with every release.
$ForgottenLicensesVersion = '0.9.0'

# Single place for Graph requests. Only GET, on purpose.
function Invoke-GraphGet([string]$Uri) {
    Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
}

# Follows @odata.nextLink until all pages are loaded.
function Get-GraphAll([string]$Uri) {
    while ($Uri) {
        $page = Invoke-GraphGet $Uri
        $page.value
        $Uri = $page.'@odata.nextLink'
    }
}

function Get-EntraUser {
    $select = 'displayName,userPrincipalName,accountEnabled,assignedLicenses,licenseAssignmentStates,onPremisesSyncEnabled,onPremisesSecurityIdentifier'
    try {
        @(Get-GraphAll "/v1.0/users?`$top=500&`$select=$select,signInActivity")
    }
    catch {
        # The last sign-in needs Entra ID P1. The rest of the report works without it.
        Write-Verbose "Request with signInActivity failed: $_"
        $users = @(Get-GraphAll "/v1.0/users?`$top=999&`$select=$select")
        Write-Warning 'Last sign-in is not available. It needs Entra ID P1 or P2 and an account that may read sign-in logs.'
        $users
    }
}

function ConvertTo-SidString([byte[]]$Bytes) {
    (New-Object Security.Principal.SecurityIdentifier($Bytes, 0)).Value
}

# Domain of the signed-in Windows account.
function Get-AdDomainInfo {
    Add-Type -AssemblyName System.DirectoryServices
    $domain = [DirectoryServices.ActiveDirectory.Domain]::GetCurrentDomain()
    $root = $domain.GetDirectoryEntry()
    [pscustomobject]@{ Name = [string]$domain.Name; Sid = ConvertTo-SidString $root.Properties['objectSid'].Value; Root = $root }
}

function Get-AdAccount($Root) {
    $searcher = New-Object DirectoryServices.DirectorySearcher($Root, '(&(objectCategory=person)(objectClass=user))',
        [string[]]('objectSid', 'userAccountControl', 'accountExpires'))
    $searcher.PageSize = 1000   # without paging, AD stops after 1,000 accounts
    $results = $searcher.FindAll()
    try {
        foreach ($r in $results) {
            [pscustomobject]@{
                Sid     = ConvertTo-SidString $r.Properties['objectsid'][0]
                Uac     = [int]$r.Properties['useraccountcontrol'][0]
                Expires = [long]$r.Properties['accountexpires'][0]
            }
        }
    }
    finally { $results.Dispose(); $searcher.Dispose() }
}

# Disabled, Expired or Active. 0 and the maximum value both mean "never expires".
function Get-AdState($Account, [datetime]$Now) {
    if ($Account.Uac -band 2) { return 'disabled' }
    if ($Account.Expires -gt 0 -and $Account.Expires -lt [datetime]::MaxValue.ToFileTimeUtc() -and
        [datetime]::FromFileTimeUtc($Account.Expires) -lt $Now.ToUniversalTime()) { return 'expired' }
    'active'
}

# The comparison itself. Takes plain data, so it can be tested without a tenant.
function Compare-LicenseHolder {
    param($Sku, $User, $AdDomain, $AdAccount, [string[]]$SharedMailbox, [hashtable]$Price, [string[]]$ExcludeSku,
        [datetime]$Now = (Get-Date))

    $skuName = @{}; foreach ($s in $Sku) { $skuName[[string]$s.skuId] = [string]$s.skuPartNumber }
    $adBySid = @{}; foreach ($a in $AdAccount) { $adBySid[$a.Sid] = $a }
    # An empty result means "not readable", not "everybody was deleted"
    $adUsable = $AdDomain -and $adBySid.Count -gt 0
    $checked = 0; $unchecked = 0

    $rows = foreach ($u in $User) {
        $names = @($u.assignedLicenses | Where-Object { $_ } | ForEach-Object {
                if ($skuName.ContainsKey([string]$_.skuId)) { $skuName[[string]$_.skuId] } else { [string]$_.skuId }
            } | Where-Object { $_ -notin $ExcludeSku })
        if (-not $names.Count) { continue }

        $adState = $null
        if ($u.onPremisesSyncEnabled) {
            $sid = [string]$u.onPremisesSecurityIdentifier
            if ($adUsable -and $sid.StartsWith("$($AdDomain.Sid)-", [StringComparison]::Ordinal)) {
                $checked++
                $adState = if ($adBySid.ContainsKey($sid)) { Get-AdState $adBySid[$sid] $Now } else { 'not found' }
            }
            else { $unchecked++ }
        }

        $rating = 'Alert'
        if ($u.accountEnabled) {
            if (-not $adState -or $adState -eq 'active') { continue }
            $reason = "On-premises $adState, still active in the cloud"
            if ($adState -eq 'not found') { $rating = 'Review' }   # could also be missing read permission
        }
        elseif (-not $adState) { $reason = 'Disabled in the cloud' }
        elseif ($adState -eq 'disabled') { $reason = 'Disabled on-premises and in the cloud' }
        else { $reason = "Disabled in the cloud, on-premises $adState" }

        if ($u.userPrincipalName -in $SharedMailbox) {
            $rating = 'Review'; $reason = "Shared or resource mailbox, license needed? $reason"
        }

        # The same license can come from a group and be assigned directly as well
        $states = @($u.licenseAssignmentStates | Where-Object { $_ -and $skuName[[string]$_.skuId] -in $names })
        $viaGroup = @($states | Where-Object { $_.assignedByGroup }).Count
        $assignment = if (-not $viaGroup) { 'Direct' } elseif ($viaGroup -eq $states.Count) { 'Group' } else { 'Direct and group' }

        $priced = @($names | Where-Object { $Price.ContainsKey($_) })
        $lastSignIn = $u.signInActivity.lastSuccessfulSignInDateTime
        if (-not $lastSignIn) { $lastSignIn = $u.signInActivity.lastSignInDateTime }

        [pscustomobject]@{
            Rating      = $rating
            Reason      = $reason
            Name        = [string]$u.displayName
            Account     = [string]$u.userPrincipalName
            Licenses    = $names -join ', '
            Assignment  = $assignment
            Source      = if ($u.onPremisesSyncEnabled) { 'Active Directory' } else { 'Cloud' }
            LastSignIn  = if ($lastSignIn) { [datetime]$lastSignIn } else { $null }
            MonthlyCost = if ($priced.Count) { [decimal]($priced | ForEach-Object { $Price[$_] } | Measure-Object -Sum).Sum } else { $null }
        }
    }
    [pscustomobject]@{ Rows = @($rows | Sort-Object Rating, Reason, Name); Checked = $checked; Unchecked = $unchecked }
}

# Fictional company, same shape as the real answers.
function Get-DemoData {
    $user = {
        param($name, $enabled, $rid, $days, $sku = 'a', $group)
        [pscustomobject]@{
            displayName = $name; userPrincipalName = ($name.ToLower().Replace(' ', '.') + '@contoso.com'); accountEnabled = $enabled
            assignedLicenses = @([pscustomobject]@{ skuId = $sku })
            licenseAssignmentStates = @([pscustomobject]@{ skuId = $sku; assignedByGroup = $group })
            onPremisesSyncEnabled = [bool]$rid; onPremisesSecurityIdentifier = $(if ($rid) { "S-1-5-21-1-2-3-$rid" })
            signInActivity = [pscustomobject]@{ lastSuccessfulSignInDateTime = (Get-Date).Date.AddDays(-$days).AddHours(9) }
        }
    }
    $never = [long]::MaxValue; $lastMonth = (Get-Date).AddDays(-30).ToFileTimeUtc()
    @{
        Sku       = @([pscustomobject]@{ skuId = 'a'; skuPartNumber = 'SPB' }, [pscustomobject]@{ skuId = 'b'; skuPartNumber = 'EXCHANGESTANDARD' })
        User      = @((& $user 'Anna Berg' $true 1101 0), (& $user 'Lea Brandt' $true 1102 41), (& $user 'Paul Winter' $false 1103 60 'a' 'g'),
            (& $user 'Tom Alt' $true 1104 33), (& $user 'Mira Scholz' $false $null 120), (& $user 'Info' $false $null 400 'b'))
        AdDomain  = [pscustomobject]@{ Name = 'contoso.local'; Sid = 'S-1-5-21-1-2-3' }
        AdAccount = @([pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1101'; Uac = 512; Expires = $never },
            [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1102'; Uac = 514; Expires = $never },
            [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1103'; Uac = 514; Expires = 0 },
            [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1104'; Uac = 512; Expires = $lastMonth })
    }
}

# Dot-sourcing loads the functions only (used by the tests)
if ($MyInvocation.InvocationName -eq '.') { return }
$ErrorActionPreference = 'Stop'

# PowerShell reads "--demo" as a plain value, so it would end up as the tenant name
if ($TenantId -eq '--demo') { $Demo = $true }
elseif ($TenantId -like '-*') { throw "Unknown option '$TenantId'. PowerShell parameters start with a single dash, for example -Demo." }

if ($Demo) {
    $data = Get-DemoData
    if (-not $SharedMailbox) { $SharedMailbox = 'info@contoso.com' }
    if (-not $Price.Count) { $Price = @{ SPB = 20; EXCHANGESTANDARD = 4 } }
}
else {
    if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
        throw 'Module missing. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Authentication
    $connect = @{ Scopes = 'User.Read.All', 'LicenseAssignment.Read.All', 'Organization.Read.All', 'AuditLog.Read.All'
        ContextScope = 'Process'; NoWelcome = $true   # the sign-in is not stored on disk
    }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect | Out-Null
    try {
        Write-Verbose "Signed in as $((Get-MgContext).Account)"
        $data = @{ Sku = @(Get-GraphAll '/v1.0/subscribedSkus'); User = @(Get-EntraUser); AdDomain = $null; AdAccount = @() }
        $org = @((Invoke-GraphGet '/v1.0/organization?$select=onPremisesSyncEnabled,onPremisesLastSyncDateTime').value)[0]
    }
    finally { Disconnect-MgGraph | Out-Null }

    if ($org.onPremisesSyncEnabled -and $org.onPremisesLastSyncDateTime) {
        $lastSync = ([datetime]$org.onPremisesLastSyncDateTime).ToUniversalTime()
        if ($lastSync -lt [datetime]::UtcNow.AddHours(-3)) {
            Write-Warning "Last directory sync: $($lastSync.ToString('yyyy-MM-dd HH:mm')) UTC. Normal is every 30 minutes, so the cloud state may be outdated."
        }
    }
    if (-not $SkipActiveDirectory -and @($data.User | Where-Object { $_.onPremisesSyncEnabled }).Count) {
        try {
            $data.AdDomain = Get-AdDomainInfo
            $data.AdAccount = @(Get-AdAccount $data.AdDomain.Root)
        }
        catch { Write-Verbose "Active Directory: $_"; $data.AdDomain = $null; $data.AdAccount = @() }
    }
}

$result = Compare-LicenseHolder @data -SharedMailbox $SharedMailbox -Price $Price -ExcludeSku $ExcludeSku
# Say what was not checked instead of hiding it
if ($result.Unchecked) {
    Write-Warning ("$($result.Unchecked) synced account(s) were not compared with Active Directory. " +
        'Run the script on a PC in their domain to include them.')
}
$result.Rows
