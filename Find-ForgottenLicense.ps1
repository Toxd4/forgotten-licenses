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
    One object per account: Rating, Reason, Name, Account, Licenses, Assignment, Source, LastSignIn, MonthlyCost, Sku
    Licenses holds the product names, Sku the part numbers used by -Price and -ExcludeSku.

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
$ForgottenLicensesVersion = '1.1.0'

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

# Product names from Microsoft's public list, by SKU ID. Without the file, the report shows the part numbers.
function Get-LicenseName([string]$Path) {
    $names = @{}
    if (Test-Path -LiteralPath $Path) {
        Import-Csv -LiteralPath $Path -Encoding UTF8 | ForEach-Object { $names[$_.SkuId] = $_ }
    }
    else {
        Write-Warning 'license-names.csv not found next to the script. Showing part numbers instead of product names.'
    }
    $names
}

function Get-EntraUser {
    $select = @(
        'displayName', 'userPrincipalName', 'accountEnabled', 'assignedLicenses', 'licenseAssignmentStates',
        'onPremisesSyncEnabled', 'onPremisesSecurityIdentifier'
    ) -join ','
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
    [pscustomobject]@{
        Name = [string]$domain.Name
        Sid  = ConvertTo-SidString $root.Properties['objectSid'].Value
        Root = $root
    }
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

# Returns disabled, expired or active.
function Get-AdState($Account, [datetime]$Now) {
    if ($Account.Uac -band 2) { return 'disabled' }

    # 0 and the maximum value both mean "never expires"
    $canExpire = $Account.Expires -gt 0 -and $Account.Expires -lt [datetime]::MaxValue.ToFileTimeUtc()
    if ($canExpire -and [datetime]::FromFileTimeUtc($Account.Expires) -lt $Now.ToUniversalTime()) { return 'expired' }
    'active'
}

# Paid licenses of a user, with part number and product name.
function Get-PaidLicense($User, [hashtable]$SkuById, [hashtable]$LicenseName, [string[]]$ExcludeSku) {
    foreach ($license in $User.assignedLicenses) {
        if (-not $license) { continue }
        $id = [string]$license.skuId
        $known = $LicenseName[$id]

        # A license whose subscription is gone is missing in the tenant's own list
        $sku = $SkuById[$id]
        if (-not $sku -and $known) { $sku = $known.Sku }
        if (-not $sku) { $sku = $id }

        if ($sku -in $ExcludeSku) { continue }
        [pscustomobject]@{
            Id   = $id
            Sku  = $sku
            Name = if ($known) { $known.Name } else { $sku }
        }
    }
}

# Rating and reason, or nothing if the account is fine. AdState is empty if AD was not checked.
function Get-Verdict([bool]$CloudEnabled, [string]$AdState, [bool]$IsShared) {
    if ($CloudEnabled -and $AdState -in '', 'active') { return }

    $rating = 'Alert'
    if ($CloudEnabled) {
        $reason = "On-premises $AdState, still active in the cloud"
        # Could also be missing read permission
        if ($AdState -eq 'not found') { $rating = 'Review' }
    }
    elseif (-not $AdState) { $reason = 'Disabled in the cloud' }
    elseif ($AdState -eq 'disabled') { $reason = 'Disabled on-premises and in the cloud' }
    else { $reason = "Disabled in the cloud, on-premises $AdState" }

    if ($IsShared) {
        $rating = 'Review'
        $reason = "Shared or resource mailbox, license needed? $reason"
    }
    [pscustomobject]@{ Rating = $rating; Reason = $reason }
}

# The same license can come from a group and be assigned directly as well.
function Get-AssignmentType($User, $License) {
    $states = @($User.licenseAssignmentStates | Where-Object { $_ -and $_.skuId -in $License.Id })
    $viaGroup = @($states | Where-Object { $_.assignedByGroup })

    if (-not $viaGroup.Count) { return 'Direct' }
    if ($viaGroup.Count -eq $states.Count) { return 'Group' }
    'Direct and group'
}

function Get-LastSignIn($User) {
    $activity = $User.signInActivity
    if ($activity.lastSuccessfulSignInDateTime) { return [datetime]$activity.lastSuccessfulSignInDateTime }
    if ($activity.lastSignInDateTime) { return [datetime]$activity.lastSignInDateTime }
    $null
}

# Empty if no price is known, so "unknown" does not look like "free".
function Get-MonthlyCost($License, [hashtable]$Price) {
    $priced = @($License | Where-Object { $Price.ContainsKey($_.Sku) })
    if (-not $priced.Count) { return $null }
    [decimal]($priced | ForEach-Object { $Price[$_.Sku] } | Measure-Object -Sum).Sum
}

# The comparison itself. Takes plain data, so it can be tested without a tenant.
function Compare-LicenseHolder {
    param(
        $Sku,
        $User,
        $AdDomain,
        $AdAccount,
        [hashtable]$LicenseName = @{},
        [string[]]$SharedMailbox,
        [hashtable]$Price,
        [string[]]$ExcludeSku,
        [datetime]$Now = (Get-Date)
    )

    $skuById = @{}
    foreach ($s in $Sku) { $skuById[[string]$s.skuId] = [string]$s.skuPartNumber }
    $adBySid = @{}
    foreach ($a in $AdAccount) { $adBySid[$a.Sid] = $a }

    # An empty result means "not readable", not "everybody was deleted"
    $adUsable = $AdDomain -and $adBySid.Count -gt 0
    $checked = 0
    $unchecked = 0

    $rows = foreach ($u in $User) {
        $licenses = @(Get-PaidLicense $u $skuById $LicenseName $ExcludeSku)
        if (-not $licenses.Count) { continue }

        $adState = ''
        if ($u.onPremisesSyncEnabled) {
            $sid = [string]$u.onPremisesSecurityIdentifier
            if ($adUsable -and $sid.StartsWith("$($AdDomain.Sid)-", [StringComparison]::Ordinal)) {
                $checked++
                $adState = if ($adBySid.ContainsKey($sid)) { Get-AdState $adBySid[$sid] $Now } else { 'not found' }
            }
            else { $unchecked++ }
        }

        $verdict = Get-Verdict $u.accountEnabled $adState ($u.userPrincipalName -in $SharedMailbox)
        if (-not $verdict) { continue }

        [pscustomobject]@{
            Rating      = $verdict.Rating
            Reason      = $verdict.Reason
            Name        = [string]$u.displayName
            Account     = [string]$u.userPrincipalName
            Licenses    = $licenses.Name -join ', '
            Assignment  = Get-AssignmentType $u $licenses
            Source      = if ($u.onPremisesSyncEnabled) { 'Active Directory' } else { 'Cloud' }
            LastSignIn  = Get-LastSignIn $u
            MonthlyCost = Get-MonthlyCost $licenses $Price
            Sku         = $licenses.Sku -join ', '
        }
    }
    [pscustomobject]@{
        Rows      = @($rows | Sort-Object Rating, Reason, Name)
        Checked   = $checked
        Unchecked = $unchecked
    }
}

# Fictional company, same shape as the real answers.
function Get-DemoData {
    $premium = 'cbdc14ab-d96c-4c30-b9f4-6ada7cdc1d46'
    $exchange = '4b9405b0-7788-4568-add1-99614e613b69'
    $domainSid = 'S-1-5-21-1-2-3'

    function New-DemoUser($Name, [bool]$Enabled, $Rid, [int]$LastSeen, $SkuId = $premium, $Group) {
        $sid = if ($Rid) { "$domainSid-$Rid" } else { $null }
        [pscustomobject]@{
            displayName                  = $Name
            userPrincipalName            = $Name.ToLower().Replace(' ', '.') + '@contoso.com'
            accountEnabled               = $Enabled
            assignedLicenses             = @([pscustomobject]@{ skuId = $SkuId })
            licenseAssignmentStates      = @([pscustomobject]@{ skuId = $SkuId; assignedByGroup = $Group })
            onPremisesSyncEnabled        = [bool]$Rid
            onPremisesSecurityIdentifier = $sid
            signInActivity               = [pscustomobject]@{
                lastSuccessfulSignInDateTime = (Get-Date).Date.AddDays(-$LastSeen).AddHours(9)
            }
        }
    }
    function New-DemoAdAccount($Rid, [int]$Uac, [long]$Expires) {
        [pscustomobject]@{ Sid = "$domainSid-$Rid"; Uac = $Uac; Expires = $Expires }
    }

    @{
        Sku       = @(
            [pscustomobject]@{ skuId = $premium; skuPartNumber = 'SPB' }
            [pscustomobject]@{ skuId = $exchange; skuPartNumber = 'EXCHANGESTANDARD' }
        )
        User      = @(
            New-DemoUser 'Anna Berg' $true 1101 0
            New-DemoUser 'Lea Brandt' $true 1102 41
            New-DemoUser 'Paul Winter' $false 1103 60 -Group 'sales'
            New-DemoUser 'Tom Alt' $true 1104 33
            New-DemoUser 'Mira Scholz' $false $null 120
            New-DemoUser 'Info' $false $null 400 $exchange
        )
        AdDomain  = [pscustomobject]@{ Name = 'contoso.local'; Sid = $domainSid }
        AdAccount = @(
            New-DemoAdAccount 1101 512 0
            New-DemoAdAccount 1102 514 0
            New-DemoAdAccount 1103 514 0
            New-DemoAdAccount 1104 512 (Get-Date).AddDays(-30).ToFileTimeUtc()
        )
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
    $connect = @{
        Scopes       = 'User.Read.All', 'LicenseAssignment.Read.All', 'Organization.Read.All', 'AuditLog.Read.All'
        ContextScope = 'Process'   # the sign-in is not stored on disk
        NoWelcome    = $true
    }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect | Out-Null
    try {
        Write-Verbose "Signed in as $((Get-MgContext).Account)"
        $data = @{
            Sku       = @(Get-GraphAll '/v1.0/subscribedSkus')
            User      = @(Get-EntraUser)
            AdDomain  = $null
            AdAccount = @()
        }
        $org = @((Invoke-GraphGet '/v1.0/organization?$select=onPremisesSyncEnabled,onPremisesLastSyncDateTime').value)[0]
    }
    finally { Disconnect-MgGraph | Out-Null }

    if ($org.onPremisesSyncEnabled -and $org.onPremisesLastSyncDateTime) {
        $lastSync = ([datetime]$org.onPremisesLastSyncDateTime).ToUniversalTime()
        if ($lastSync -lt [datetime]::UtcNow.AddHours(-3)) {
            Write-Warning ("Last directory sync: $($lastSync.ToString('yyyy-MM-dd HH:mm')) UTC. " +
                'Normal is every 30 minutes, so the cloud state may be outdated.')
        }
    }
    if (-not $SkipActiveDirectory -and @($data.User | Where-Object { $_.onPremisesSyncEnabled }).Count) {
        try {
            $data.AdDomain = Get-AdDomainInfo
            $data.AdAccount = @(Get-AdAccount $data.AdDomain.Root)
        }
        catch {
            Write-Verbose "Active Directory: $_"
            $data.AdDomain = $null
            $data.AdAccount = @()
        }
    }
}

$licenseName = Get-LicenseName (Join-Path $PSScriptRoot 'license-names.csv')
$options = @{ LicenseName = $licenseName; SharedMailbox = $SharedMailbox; Price = $Price; ExcludeSku = $ExcludeSku }
$result = Compare-LicenseHolder @data @options
# Say what was not checked instead of hiding it
if ($result.Unchecked) {
    Write-Warning ("$($result.Unchecked) synced account(s) were not compared with Active Directory. " +
        'Run the script on a PC in their domain to include them.')
}
$result.Rows
