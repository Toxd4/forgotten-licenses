# Builds the module and publishes it to the PowerShell Gallery. Without -Publish it only builds and checks.
# The API key comes from PSGALLERY_API_KEY (GitHub Actions) or is typed in hidden. It is never stored.
param(
    [switch]$Publish,
    [string]$Tag    # release tag, must match the version in the script
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = 'Tls12'

$root = Split-Path $PSScriptRoot
$version = & { . "$root\Find-ForgottenLicense.ps1"; $ForgottenLicensesVersion }
if ($Tag -and $Tag -ne "v$version") { throw "The tag $Tag does not match version $version in Find-ForgottenLicense.ps1." }
$temp = Join-Path ([IO.Path]::GetTempPath()) "fl-gallery-$([guid]::NewGuid())"
$module = Join-Path $temp 'ForgottenLicenses'
try {
    [void](New-Item -ItemType Directory $module)
    $files = 'Find-ForgottenLicense.ps1', 'Start-Gui.ps1', 'license-names.csv', 'LICENSE'
    Copy-Item ($files | ForEach-Object { Join-Path $root $_ }) $module
    Copy-Item "$PSScriptRoot\ForgottenLicenses.psm1" $module

    $manifest = @{
        Path                 = "$module\ForgottenLicenses.psd1"
        RootModule           = 'ForgottenLicenses.psm1'
        ModuleVersion        = $version
        Guid                 = '6d0f3c52-8a41-4b7e-9c35-2f7e1ab94d08'   # identifies the module, never change it
        Author               = 'Toxd4'
        CompanyName          = 'Toxd4'
        Copyright            = '(c) 2026 Toxd4. MIT License.'
        Description          = 'Finds Microsoft 365 accounts that are disabled in Entra ID or disabled, expired or missing in ' +
            'on-premises Active Directory, but still hold a paid license. Read-only, with an optional window.'
        PowerShellVersion    = '5.1'
        CompatiblePSEditions = 'Desktop'
        RequiredModules      = 'Microsoft.Graph.Authentication'
        FunctionsToExport    = 'Find-ForgottenLicense', 'Show-ForgottenLicense'
        CmdletsToExport      = @()
        AliasesToExport      = @()
        VariablesToExport    = @()
        Tags                 = 'Microsoft365', 'EntraID', 'ActiveDirectory', 'License', 'Offboarding', 'MicrosoftGraph', 'Windows'
        ProjectUri           = 'https://github.com/Toxd4/forgotten-licenses'
        LicenseUri           = 'https://github.com/Toxd4/forgotten-licenses/blob/main/LICENSE'
        ReleaseNotes         = 'https://github.com/Toxd4/forgotten-licenses/releases'
    }
    New-ModuleManifest @manifest
    [void](Test-ModuleManifest $manifest.Path)

    # In a separate process, so nothing stays loaded here
    $check = "Import-Module '$($manifest.Path)'; @(Find-ForgottenLicense -Demo).Count"
    $rows = & "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -Command $check
    if ($rows -ne 5) { throw "The built module does not work: $rows" }
    "Module $version built and checked."
    if (-not $Publish) { 'Nothing was published. Use -Publish for that.'; return }

    # The PowerShellGet that ships with Windows is too old, so load the current tool for this run only
    'Loading the publishing tool ...'
    Save-Module Microsoft.PowerShell.PSResourceGet -Path "$temp\tool" -Repository PSGallery -Force
    Import-Module (Get-ChildItem "$temp\tool\Microsoft.PowerShell.PSResourceGet\*\*.psd1" | Select-Object -First 1).FullName
    $plain = $env:PSGALLERY_API_KEY
    if (-not $plain) {
        if ($env:GITHUB_ACTIONS) { throw 'The repository secret PSGALLERY_API_KEY is missing.' }
        $key = Read-Host 'API key from powershellgallery.com' -AsSecureString
        $plain = (New-Object Net.NetworkCredential('', $key)).Password
    }
    Publish-PSResource -Path $module -Repository PSGallery -ApiKey $plain
    "Published: https://www.powershellgallery.com/packages/ForgottenLicenses/$version"
}
finally { Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue }
