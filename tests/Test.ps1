# Tests for Find-ForgottenLicense.ps1. No tenant, no domain and no extra module needed.
$ErrorActionPreference = 'Stop'   # an unexpected error must not end in ALL OK
$failed = 0
function Check($Name, $Ok) { if (-not $Ok) { $script:failed++ }; "$(if ($Ok) { 'ok    ' } else { 'FAILED' }) $Name" }
$script = Join-Path $PSScriptRoot '..\Find-ForgottenLicense.ps1'
. $script

function U($n, $on, $sid, $sku = '1', $group) {
    [pscustomobject]@{ displayName = $n; userPrincipalName = "$n@x.com"; accountEnabled = $on
        assignedLicenses = @($sku | ForEach-Object { [pscustomobject]@{ skuId = $_ } })
        licenseAssignmentStates = @($sku | ForEach-Object { [pscustomobject]@{ skuId = $_; assignedByGroup = $group } })
        onPremisesSyncEnabled = [bool]$sid; onPremisesSecurityIdentifier = $sid }
}
$sku = @([pscustomobject]@{ skuId = '1'; skuPartNumber = 'SPB' }, [pscustomobject]@{ skuId = '2'; skuPartNumber = 'FLOW_FREE' })
$past = ([datetime]'2020-01-01').ToFileTimeUtc(); $future = ([datetime]'2099-01-01').ToFileTimeUtc()
$ad = @([pscustomobject]@{ Sid = 'S-9-1'; Uac = 512; Expires = $future }, [pscustomobject]@{ Sid = 'S-9-2'; Uac = 514; Expires = 0 },
    [pscustomobject]@{ Sid = 'S-9-3'; Uac = 512; Expires = $past }, [pscustomobject]@{ Sid = 'S-9-5'; Uac = 512; Expires = [long]::MaxValue })
$users = @((U a $true 'S-9-1'), (U b $true 'S-9-2'), (U c $true 'S-9-3'), (U d $true 'S-9-4'), (U e $false 'S-9-5'), (U f $false $null '1' 'g'),
    (U g $true $null), (U h $false $null), (U i $true 'S-99-1'), (U j $false $null '2'), (U k $false $null @()))
$common = @{ Sku = $sku; User = $users; SharedMailbox = 'H@x.com'; Price = @{ SPB = 20.5 }; ExcludeSku = 'FLOW_FREE' }
function Short($r) { ($r.Rows | Sort-Object Name | ForEach-Object { $_.Name + $_.Rating[0] }) -join ',' }
function Row($r, $n) { $r.Rows | Where-Object Name -eq $n }

$r = Compare-LicenseHolder @common -AdDomain ([pscustomobject]@{ Sid = 'S-9' }) -AdAccount $ad
Check 'Disabled, expired, missing, shared; free and unlicensed ignored' ((Short $r) -eq 'bA,cA,dR,eA,fA,hR')
Check 'Reasons' ((Row $r b).Reason -eq 'On-premises disabled, still active in the cloud' -and (Row $r c).Reason -like 'On-premises expired*' -and
    (Row $r e).Reason -eq 'Disabled in the cloud, on-premises active' -and (Row $r h).Reason -like 'Shared*')
Check 'Assignment and cost' ((Row $r f).Assignment -eq 'Group' -and (Row $r b).Assignment -eq 'Direct' -and (Row $r f).MonthlyCost -eq 20.5)
Check 'Account from another domain is counted as not checked' ($r.Checked -eq 5 -and $r.Unchecked -eq 1)
$r = Compare-LicenseHolder @common -AdDomain ([pscustomobject]@{ Sid = 'S-7' }) -AdAccount ([pscustomobject]@{ Sid = 'S-7-1'; Uac = 514; Expires = 0 })
Check 'Foreign domain gives no on-premises matches' ((Short $r) -eq 'eA,fA,hR' -and $r.Unchecked -eq 6)
$r = Compare-LicenseHolder @common -AdDomain ([pscustomobject]@{ Sid = 'S-9' }) -AdAccount @()
Check 'Unreadable AD does not report everybody as deleted' ((Short $r) -eq 'eA,fA,hR')
$r = Compare-LicenseHolder @common -AdDomain $null -AdAccount @()
Check 'Works without AD' ((Short $r) -eq 'eA,fA,hR')

$names = Get-LicenseName (Join-Path $PSScriptRoot '..\license-names.csv')
$gone = U m $false $null @('4ef96642-f096-40de-a3e9-d83fb2f90211', '1', '00000000-0000-0000-0000-000000000009')
$r = Compare-LicenseHolder -Sku $sku -User $gone -LicenseName $names -Price @{ SPB = 5 }
Check 'Product names, also without a subscription; unknown stays readable' ($r.Rows[0].Licenses -eq
    'Microsoft Defender for Office 365 (Plan 1), SPB, 00000000-0000-0000-0000-000000000009' -and $r.Rows[0].Sku -like 'ATP_ENTERPRISE, SPB*' -and $r.Rows[0].MonthlyCost -eq 5)
$r = Compare-LicenseHolder -Sku $sku -User $gone -LicenseName $names -Price @{} -ExcludeSku 'ATP_ENTERPRISE'
Check 'Excluding works by part number' ($r.Rows[0].Licenses -notlike '*Defender*')
Check 'Missing name list is not an error' ((Get-LicenseName 'missing.csv' 3>$null).Count -eq 0)

# Paging and the fallback without Entra ID P1. Anything but GET fails.
function Invoke-MgGraphRequest { param($Method, $Uri, $OutputType)
    if ($Method -ne 'GET') { throw 'Only GET is allowed' }
    if ($Uri -like '*signInActivity*') { throw 'Forbidden' }
    if ($Uri -eq 'page2') { return [pscustomobject]@{ value = @(2) } }
    [pscustomobject]@{ value = @(1); '@odata.nextLink' = 'page2' } }
$u = @(Get-EntraUser -WarningAction SilentlyContinue 3>$null)
Check 'Loads all pages, also without sign-in data' (($u -join ',') -eq '1,2')

$d = @(& $script -Demo)
Check 'Demo' ($d.Count -eq 5 -and @($d | Where-Object Rating -eq 'Alert').Count -eq 4 -and $d[0].Licenses -eq 'Microsoft 365 Business Premium')

Check 'Demo with two dashes' (@(& $script --demo).Count -eq 5)
$message = ''; try { & $script --help } catch { $message = [string]$_ }
Check 'Other options with two dashes give a hint' ($message -like '*single dash*')

$text = [IO.File]::ReadAllText((Resolve-Path $script))
Check 'Script is plain ASCII' ($text -notmatch '[^\x00-\x7F]')
Check 'No writing Graph or AD calls' ($text -notmatch '-Method (?!GET)|CommitChanges|SetInfo|Update-Mg|Set-Mg|Remove-Mg|Set-AD|Disable-AD')
if ($failed) { "$failed FAILED"; exit 1 } else { 'ALL OK' }
