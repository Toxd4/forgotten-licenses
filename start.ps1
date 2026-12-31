# Starts Forgotten Licenses without installing it:
#   irm https://raw.githubusercontent.com/Toxd4/forgotten-licenses/main/start.ps1 | iex
#
# Downloads the latest release from GitHub to a temporary folder, opens the window and deletes the folder afterwards.
# No admin rights needed. The only thing that can stay is the Microsoft Graph module, and only if you say yes.
& {
    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'   # the progress bar slows down downloads in Windows PowerShell
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

    $zip = 'https://github.com/Toxd4/forgotten-licenses/releases/latest/download/forgotten-licenses.zip'
    $folder = Join-Path ([IO.Path]::GetTempPath()) "forgotten-licenses-$([guid]::NewGuid())"
    # A separate process, so the execution policy of this PC and this session stay as they are
    $shell = "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe"
    $module = 'Microsoft.Graph.Authentication'
    try {
        Write-Host 'Loading Forgotten Licenses from GitHub ...'
        [void](New-Item -ItemType Directory $folder)
        Invoke-WebRequest $zip -OutFile "$folder\app.zip" -UseBasicParsing
        Expand-Archive "$folder\app.zip" $folder

        $found = & $shell -NoProfile -ExecutionPolicy Bypass -Command "if (Get-Module -ListAvailable $module) { 'yes' }"
        if (-not $found) {
            Write-Host "The module $module from Microsoft is missing. The demo works without it, a real check does not."
            if ((Read-Host 'Install it for your Windows account now? (y/n)') -match '^[yj]') {
                $install = @(
                    "[Net.ServicePointManager]::SecurityProtocol = 'Tls12'"
                    '[void](Install-PackageProvider NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force)'
                    "Install-Module $module -Repository PSGallery -Scope CurrentUser -Force"
                ) -join '; '
                & $shell -NoProfile -ExecutionPolicy Bypass -Command $install
            }
        }
        Write-Host 'Keep this window open while you use the tool.'
        & $shell -NoProfile -ExecutionPolicy Bypass -File "$folder\forgotten-licenses\Start-Gui.ps1"
    }
    catch { Write-Host "Could not start: $($_.Exception.Message)" -ForegroundColor Red }
    finally { Remove-Item $folder -Recurse -Force -ErrorAction SilentlyContinue }
}
