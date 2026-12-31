# Tests for Start-Gui.ps1. Opens the window for a moment, uses the demo data only.
# With -Picture <folder> it also saves the screenshots for the README.
param([string]$Picture)
$ErrorActionPreference = 'Stop'   # an unexpected error must not end in ALL OK
$failed = 0
function Check($Name, $Ok) { if (-not $Ok) { $script:failed++ }; "$(if ($Ok) { 'ok    ' } else { 'FAILED' }) $Name" }
. (Join-Path $PSScriptRoot '..\Start-Gui.ps1')
function Wait-Ui([scriptblock]$Until) {
    $end = (Get-Date).AddSeconds(20)
    do {
        $frame = New-Object Windows.Threading.DispatcherFrame
        [void]$ui.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, [action]{ $frame.Continue = $false })
        [Windows.Threading.Dispatcher]::PushFrame($frame); Start-Sleep -Milliseconds 30
    } until ((& $Until) -or (Get-Date) -gt $end)
}
function Click($Name) { $ui[$Name].RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }

$p = ConvertTo-PriceTable ' SPB = 20.60; EXCHANGESTANDARD=3,70 ;'
Check 'Prices with point and comma' ($p.SPB -eq 20.6 -and $p.EXCHANGESTANDARD -eq 3.7 -and (ConvertTo-PriceTable '').Count -eq 0)
$m = ''; try { ConvertTo-PriceTable 'SPB 20' } catch { $m = [string]$_ }
Check 'Wrong price gives a hint' ($m -like "*'SPB 20'*")
Check 'No formulas in the CSV file' ((Protect-Cell '=1+1') -eq "'=1+1" -and (Protect-Cell 'Anna') -eq 'Anna')

$w = New-MainWindow; $w.Show()
Check 'Starts with the theme of Windows' ($state.Theme -eq (Get-WindowsTheme))
$before = $state.Theme; Click Theme; $middle = $state.Theme; $back = $w.Background.Color.ToString(); Click Theme
Check 'Switch changes the theme and back' ($before -ne $middle -and $state.Theme -eq $before -and $w.Background.Color.ToString() -ne $back)
Check 'Both themes have the same colors' (-not (Compare-Object @($themes.Light.Keys) @($themes.Dark.Keys)))
function Light([string]$Hex) {
    $c = [Windows.Media.ColorConverter]::ConvertFromString($Hex)
    $v = $c.R, $c.G, $c.B | ForEach-Object { $s = $_ / 255; if ($s -le 0.03928) { $s / 12.92 } else { [Math]::Pow(($s + 0.055) / 1.055, 2.4) } }
    0.2126 * $v[0] + 0.7152 * $v[1] + 0.0722 * $v[2] }
foreach ($n in $themes.Keys) {
    $c = $themes[$n]; $weak = foreach ($pair in 'Text Back', 'Text Surface', 'Text Head', 'Text Selected', 'Muted Back', 'Muted Surface', 'Alert Surface', 'Accent Back', 'OnAccent Accent') {
        $a, $b = $pair -split ' '; $l = @((Light $c[$a]), (Light $c[$b]) | Sort-Object)
        if (($l[1] + 0.05) / ($l[0] + 0.05) -lt 4.5) { $pair } }
    Check "$n theme is readable (contrast 4.5:1) $weak" (-not $weak)
}
Check 'Version is shown' ($ui.Version.Text -match '^v\d+\.\d+\.\d+$')
Click Run
Check 'Empty tenant: hint instead of sign-in' ($ui.Status.Text -like '*enter the tenant*' -and -not $state.Shell)
$ui.Tenant.Text = 'contoso.com'; $ui.Prices.Text = 'nonsense'; Click Run
Check 'Wrong price: hint instead of sign-in' ($ui.Status.Text -like 'Price not understood*' -and -not $state.Shell)
$ui.Prices.Text = ''
Click DemoRun
Check 'Busy while running' (-not $ui.Run.IsEnabled)
Wait-Ui { -not $state.Shell }
Check 'Demo fills the list' ($ui.List.Items.Count -eq 5 -and $ui.Export.IsEnabled -and $ui.Run.IsEnabled)
Check 'Status sums up alerts only' ($ui.Status.Text -like '4 to act on, 1 to review. Alerts cost 80.00*')
if ($Picture) { foreach ($n in 'Light', 'Dark') {
    Set-Theme $n
    $ui.Tenant.Text = ''; $e = $w.Content; Wait-Ui { $true }
    # Twice the size, so the picture stays sharp on high-resolution screens
    $width = $e.ActualWidth + 40; $height = $e.ActualHeight + 28
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]($width * 2)), ([int]($height * 2)), 192, 192, ([Windows.Media.PixelFormats]::Pbgra32)
    $v = New-Object Windows.Media.DrawingVisual; $dc = $v.RenderOpen()
    $dc.DrawRectangle($w.Background, $null, (New-Object Windows.Rect 0, 0, $width, $height)); $dc.Close(); $bmp.Render($v); $bmp.Render($e)
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $f = [IO.File]::Create($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath((Join-Path $Picture "gui-$($n.ToLower()).png"))); $enc.Save($f); $f.Close()
} }
Start-Check @{ TenantId = '--help' }
Wait-Ui { -not $state.Shell }
Check 'Errors are shown, window stays usable' ($ui.Status.Text -like 'Not finished:*single dash*' -and $ui.Run.IsEnabled -and $ui.List.Items.Count -eq 0)
$w.Close()
Check 'Script is plain ASCII' ([IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\Start-Gui.ps1')) -notmatch '[^\x00-\x7F]')
if ($failed) { "$failed FAILED"; exit 1 } else { 'ALL OK' }
