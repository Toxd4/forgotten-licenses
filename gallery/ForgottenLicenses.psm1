# Module for the PowerShell Gallery. A thin layer around the two scripts, which publish.ps1 copies next to this file.

function Find-ForgottenLicense {
    <#
    .SYNOPSIS
        Finds Microsoft 365 accounts that are disabled, expired or gone, but still hold a paid license. Read-only.
    .PARAMETER TenantId
        Tenant ID or domain, for example contoso.com.
    .PARAMETER SharedMailbox
        User principal names to rate as Review, because a disabled account is normal for them.
    .PARAMETER Price
        Monthly price per license, by SKU part number: @{ SPB = 20.60 }
    .PARAMETER ExcludeSku
        SKU part numbers to ignore. The default covers common free licenses.
    .PARAMETER SkipActiveDirectory
        Do not query the on-premises Active Directory.
    .PARAMETER Demo
        Fictional data, no sign-in.
    .EXAMPLE
        Find-ForgottenLicense -Demo | Format-Table
    .EXAMPLE
        Find-ForgottenLicense -TenantId contoso.com | Export-Csv report.csv -NoTypeInformation
    .LINK
        https://github.com/Toxd4/forgotten-licenses
    #>
    [CmdletBinding()]
    param(
        [string]$TenantId,
        [string[]]$SharedMailbox,
        [hashtable]$Price,
        [string[]]$ExcludeSku,
        [switch]$SkipActiveDirectory,
        [switch]$Demo
    )
    & "$PSScriptRoot\Find-ForgottenLicense.ps1" @PSBoundParameters
}

function Show-ForgottenLicense {
    <#
    .SYNOPSIS
        Opens the window for Find-ForgottenLicense.
    .PARAMETER Demo
        Start with fictional data.
    .EXAMPLE
        Show-ForgottenLicense
    .LINK
        https://github.com/Toxd4/forgotten-licenses
    #>
    [CmdletBinding()]
    param([switch]$Demo)
    & "$PSScriptRoot\Start-Gui.ps1" @PSBoundParameters
}

Export-ModuleMember -Function Find-ForgottenLicense, Show-ForgottenLicense
