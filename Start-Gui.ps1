<#
.SYNOPSIS
    Small window for Find-ForgottenLicense.ps1. Keep all files in the same folder.

.DESCRIPTION
    The window only collects the input and shows the result. All checks are done by Find-ForgottenLicense.ps1.
    It is just as read-only: the only thing it writes is the CSV file you ask for.

.PARAMETER Demo
    Start with fictional data.

.EXAMPLE
    .\Start-Gui.ps1
#>
#Requires -Version 5.1
[CmdletBinding()]
param([switch]$Demo)

$core = Join-Path $PSScriptRoot 'Find-ForgottenLicense.ps1'
$projectUrl = 'https://github.com/Toxd4/forgotten-licenses'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Data

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" Title="Forgotten Licenses" Width="1290" Height="560"
        MinWidth="820" MinHeight="460" WindowStartupLocation="CenterScreen" Background="{DynamicResource Back}"
        Foreground="{DynamicResource Text}" FontFamily="Segoe UI" FontSize="13.5">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Border}"/>
      <Setter Property="Padding" Value="14,7"/>
      <Setter Property="Margin" Value="8,0,0,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
                    BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="B" Property="Opacity" Value="0.85"/>
              </Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource Text}"/>
                <Setter TargetName="B" Property="BorderThickness" Value="2"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="B" Property="Opacity" Value="0.45"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
    </Style>
    <Style x:Key="Thumb" TargetType="Thumb">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Thumb">
            <Border Background="{DynamicResource Border}" CornerRadius="4" Margin="3"/>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="14"/>
      <Setter Property="MinWidth" Value="0"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Grid Background="{DynamicResource Head}">
              <Track x:Name="PART_Track" IsDirectionReversed="True">
                <Track.Thumb>
                  <Thumb Style="{StaticResource Thumb}"/>
                </Track.Thumb>
              </Track>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
      <Style.Triggers>
        <Trigger Property="Orientation" Value="Horizontal">
          <Setter Property="Width" Value="Auto"/>
          <Setter Property="Height" Value="14"/>
          <Setter Property="MinHeight" Value="0"/>
          <Setter Property="Template">
            <Setter.Value>
              <ControlTemplate TargetType="ScrollBar">
                <Grid Background="{DynamicResource Head}">
                  <Track x:Name="PART_Track">
                    <Track.Thumb>
                      <Thumb Style="{StaticResource Thumb}"/>
                    </Track.Thumb>
                  </Track>
                </Grid>
              </ControlTemplate>
            </Setter.Value>
          </Setter>
        </Trigger>
      </Style.Triggers>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Background" Value="{DynamicResource Surface}"/>
      <Setter Property="Foreground" Value="{DynamicResource Text}"/>
      <Setter Property="CaretBrush" Value="{DynamicResource Text}"/>
      <Setter Property="Padding" Value="6,6"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Border}"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
    </Style>
    <Style x:Key="Caption" TargetType="TextBlock">
      <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
      <Setter Property="FontSize" Value="12.5"/>
      <Setter Property="Margin" Value="0,0,0,4"/>
    </Style>
  </Window.Resources>
  <DockPanel Margin="20,16,20,12">
    <StackPanel DockPanel.Dock="Top">
      <DockPanel>
        <Button x:Name="Theme" DockPanel.Dock="Right" VerticalAlignment="Top"/>
        <TextBlock Text="Forgotten Licenses" FontSize="22" FontWeight="SemiBold"/>
      </DockPanel>
      <TextBlock Text="Disabled or expired accounts that still hold a paid Microsoft 365 license. Read-only."
                 Foreground="{DynamicResource Muted}" Margin="0,2,0,14"/>
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <StackPanel>
          <TextBlock Style="{StaticResource Caption}" Text="Tenant (domain or ID)"/>
          <TextBox x:Name="Tenant" AutomationProperties.Name="Tenant"/>
        </StackPanel>
        <StackPanel Grid.Column="1" Margin="12,0,0,0">
          <TextBlock Style="{StaticResource Caption}"
                     Text="Monthly prices, optional: SPB = 20.60; EXCHANGESTANDARD = 3.70"/>
          <TextBox x:Name="Prices" AutomationProperties.Name="Monthly prices"/>
        </StackPanel>
        <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Bottom" Margin="4,0,0,0">
          <Button x:Name="Run" Content="Check tenant" IsDefault="True" Background="{DynamicResource Accent}"
                  BorderBrush="{DynamicResource Accent}" Foreground="{DynamicResource OnAccent}"
                  FontWeight="SemiBold"/>
          <Button x:Name="DemoRun" Content="Show demo"/>
        </StackPanel>
      </Grid>
      <DockPanel Margin="0,12,0,12">
        <Button x:Name="Export" Content="Save as CSV" DockPanel.Dock="Right" IsEnabled="False"/>
        <CheckBox x:Name="UseAd" IsChecked="True" VerticalAlignment="Center" Content="Compare with Active Directory"
                  ToolTip="Works on a PC in the domain, signed in with a domain account."/>
        <Button x:Name="Shared" Content="Load shared mailboxes" Margin="18,0,0,0"
                ToolTip="CSV file with the column UserPrincipalName. These accounts are rated Review instead of Alert."/>
        <TextBlock x:Name="SharedInfo" Foreground="{DynamicResource Muted}" VerticalAlignment="Center"
                   Margin="10,0,0,0"/>
      </DockPanel>
    </StackPanel>
    <DockPanel DockPanel.Dock="Bottom" Margin="0,10,0,0">
      <TextBlock DockPanel.Dock="Right" Foreground="{DynamicResource Muted}" VerticalAlignment="Bottom"
                 Margin="20,0,0,0">
        <Run x:Name="Version"/><Run Text=" &#183; "/><Hyperlink x:Name="Link" Foreground="{DynamicResource Accent}">GitHub</Hyperlink>
      </TextBlock>
      <TextBlock x:Name="Status" TextWrapping="Wrap" AutomationProperties.LiveSetting="Polite"/>
    </DockPanel>
    <DataGrid x:Name="List" AutoGenerateColumns="False" IsReadOnly="True" Foreground="{DynamicResource Text}"
              HeadersVisibility="Column" GridLinesVisibility="Horizontal"
              HorizontalGridLinesBrush="{DynamicResource Line}" Background="{DynamicResource Surface}"
              BorderBrush="{DynamicResource Edge}" RowHeight="34" RowBackground="{DynamicResource Surface}"
              CanUserAddRows="False" AutomationProperties.Name="Result">
      <DataGrid.Resources>
        <Style TargetType="DataGridColumnHeader">
          <Setter Property="Padding" Value="10,8"/>
          <Setter Property="Background" Value="{DynamicResource Head}"/>
          <Setter Property="Foreground" Value="{DynamicResource Text}"/>
          <Setter Property="FontWeight" Value="SemiBold"/>
          <Setter Property="BorderBrush" Value="{DynamicResource Edge}"/>
          <Setter Property="BorderThickness" Value="0,0,0,1"/>
        </Style>
        <Style TargetType="DataGridCell">
          <Setter Property="BorderThickness" Value="0"/>
          <Style.Triggers>
            <Trigger Property="IsSelected" Value="True">
              <Setter Property="Background" Value="{DynamicResource Selected}"/>
              <Setter Property="Foreground" Value="{DynamicResource Text}"/>
            </Trigger>
          </Style.Triggers>
        </Style>
        <Style x:Key="Cell" TargetType="TextBlock">
          <Setter Property="Margin" Value="10,0"/>
          <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="Rate" TargetType="TextBlock" BasedOn="{StaticResource Cell}">
          <Setter Property="FontWeight" Value="SemiBold"/>
          <Setter Property="Foreground" Value="{DynamicResource Muted}"/>
          <Style.Triggers>
            <DataTrigger Binding="{Binding Rating}" Value="Alert">
              <Setter Property="Foreground" Value="{DynamicResource Alert}"/>
            </DataTrigger>
          </Style.Triggers>
        </Style>
        <Style x:Key="Number" TargetType="TextBlock" BasedOn="{StaticResource Cell}">
          <Setter Property="HorizontalAlignment" Value="Right"/>
        </Style>
      </DataGrid.Resources>
      <DataGrid.Columns>
        <DataGridTextColumn Header="Rating" Binding="{Binding Rating}" ElementStyle="{StaticResource Rate}"/>
        <DataGridTextColumn Header="Reason" Binding="{Binding Reason}" ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Name" Binding="{Binding Name}" ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Account" Binding="{Binding Account}" ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Licenses" Binding="{Binding Licenses}" ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Assigned" Binding="{Binding Assignment}" ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Last sign-in" Binding="{Binding LastSignIn, StringFormat=yyyy-MM-dd}"
                            ElementStyle="{StaticResource Cell}"/>
        <DataGridTextColumn Header="Per month" Binding="{Binding MonthlyCost, StringFormat=0.00}"
                            ElementStyle="{StaticResource Number}"/>
        <DataGridTextColumn Header="SKU (for prices)" Binding="{Binding Sku}" ElementStyle="{StaticResource Cell}"/>
      </DataGrid.Columns>
    </DataGrid>
  </DockPanel>
</Window>
'@

# Colors of both themes. The window refers to them by name.
$themes = @{
    Light = @{
        Back = '#F6F7F9'; Surface = '#FFFFFF'; Head = '#EBEEF2'; Selected = '#D5E8EE'
        Text = '#1B2430'; Muted = '#4A5565'; Alert = '#B3261E'
        Border = '#7D8796'; Line = '#E3E7EC'; Edge = '#C9D0D9'
        Accent = '#0B5C74'; OnAccent = '#FFFFFF'
    }
    Dark  = @{
        Back = '#14181D'; Surface = '#1D232A'; Head = '#252C35'; Selected = '#1F4352'
        Text = '#E6EAEF'; Muted = '#A3AEBB'; Alert = '#FF8A80'
        Border = '#7A8694'; Line = '#2A323B'; Edge = '#39434E'
        Accent = '#7CC4DA'; OnAccent = '#0B1A20'
    }
}

# Theme chosen in Windows. Light if Windows does not say.
function Get-WindowsTheme {
    $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
    if ((Get-ItemProperty $key -ErrorAction SilentlyContinue).AppsUseLightTheme -eq 0) { 'Dark' } else { 'Light' }
}

function Set-Theme([string]$Name) {
    $state.Theme = $Name
    foreach ($c in $themes[$Name].GetEnumerator()) {
        $brush = New-Object Windows.Media.SolidColorBrush ([Windows.Media.ColorConverter]::ConvertFromString($c.Value))
        $ui.Window.Resources[$c.Key] = $brush.PSObject.BaseObject   # WPF rejects the wrapper PowerShell puts around objects
    }
    $ui.Theme.Content = if ($Name -eq 'Dark') { 'Light mode' } else { 'Dark mode' }
    Set-TitleBar
}

# The title bar belongs to Windows and has to be asked. Older versions ignore this, then it simply stays light.
function Set-TitleBar {
    $handle = (New-Object Windows.Interop.WindowInteropHelper $ui.Window).Handle
    if ($handle -eq [IntPtr]::Zero) { return }
    try {
        if (-not ('ForgottenLicenses.Dwm' -as [type])) {
            Add-Type -Namespace ForgottenLicenses -Name Dwm -MemberDefinition @'
[DllImport("dwmapi.dll")]
public static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);
'@
        }
        $dark = [int]($state.Theme -eq 'Dark')
        [void][ForgottenLicenses.Dwm]::DwmSetWindowAttribute($handle, 20, [ref]$dark, 4)
    }
    catch { Write-Verbose "Title bar: $_" }
}

# "SPB = 20.60; EXCHANGESTANDARD = 3,70" becomes a hashtable
function ConvertTo-PriceTable([string]$Text) {
    $table = @{}
    foreach ($part in $Text -split ';' | Where-Object { $_.Trim() }) {
        if ($part -notmatch '^\s*([\w-]+)\s*=\s*(\d+(?:[.,]\d+)?)\s*$') {
            throw "Price not understood: '$($part.Trim())'. Example: SPB = 20.60"
        }
        $table[$Matches[1]] = [decimal]::Parse($Matches[2].Replace(',', '.'), [cultureinfo]::InvariantCulture)
    }
    $table
}

# A DataTable sorts and binds reliably, PowerShell objects do not
function ConvertTo-Table($Rows) {
    $t = New-Object Data.DataTable
    foreach ($c in 'Rating', 'Reason', 'Name', 'Account', 'Licenses', 'Assignment', 'Source', 'Sku') {
        [void]$t.Columns.Add($c, [string])
    }
    [void]$t.Columns.Add('LastSignIn', [datetime])
    [void]$t.Columns.Add('MonthlyCost', [decimal])
    foreach ($r in $Rows) {
        $n = $t.NewRow()
        foreach ($c in $t.Columns) {
            $value = $r.($c.ColumnName)
            $n[$c] = if ($null -eq $value) { [DBNull]::Value } else { $value }
        }
        $t.Rows.Add($n)
    }
    , $t
}

# A display name like "=HYPERLINK(...)" must not become a formula in Excel
function Protect-Cell($Value) {
    if ($Value -is [string] -and $Value -match '^[=+\-@\t\r]') { return "'$Value" }
    $Value
}

function Set-Busy([bool]$On) {
    foreach ($n in 'Run', 'DemoRun', 'Shared', 'Tenant', 'Prices', 'UseAd') { $ui[$n].IsEnabled = -not $On }
    $ui.Export.IsEnabled = -not $On -and $state.Rows.Count -gt 0
}

# Runs the script in a second PowerShell runspace, so the window stays responsive
function Start-Check([hashtable]$Options) {
    $state.Rows = @()
    $ui.List.ItemsSource = $null
    Set-Busy $true
    $ui.Status.Text = if ($Options.Demo) { 'Loading ...' }
    else { 'Waiting for Microsoft. Confirm the sign-in within 2 minutes. Its window may be hidden behind this one.' }
    $state.Shell = [powershell]::Create()
    [void]$state.Shell.AddScript('param($file, $options) & $file @options').AddArgument($core).AddArgument($Options)
    $state.Job = $state.Shell.BeginInvoke()
    $state.Timer.Start()
}

function Complete-Check {
    if (-not $state.Job.IsCompleted) { return }
    $state.Timer.Stop()
    try {
        $state.Rows = @($state.Shell.EndInvoke($state.Job))
        $ui.List.ItemsSource = (ConvertTo-Table $state.Rows).DefaultView
        $alerts = @($state.Rows | Where-Object Rating -eq 'Alert')
        $text = "$($alerts.Count) to act on, $($state.Rows.Count - $alerts.Count) to review."
        $cost = ($alerts | Measure-Object MonthlyCost -Sum).Sum
        if ($cost) { $text += " Alerts cost $($cost.ToString('0.00', [cultureinfo]::InvariantCulture)) per month." }
        if ($alerts) { $text += ' Before removing a license, save the mailbox: it is deleted after 30 days.' }
        $ui.Status.Text = (@($text) + @($state.Shell.Streams.Warning | ForEach-Object { $_.Message })) -join "`n"
    }
    catch {
        $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
        $ui.Status.Text = "Not finished: $($e.Message)"
    }
    finally { $state.Shell.Dispose(); $state.Shell = $null; Set-Busy $false }
}

function New-MainWindow {
    $window = [Windows.Markup.XamlReader]::Load((New-Object Xml.XmlNodeReader $xaml))
    $script:ui = @{ Window = $window }
    $names = 'Tenant', 'Prices', 'Run', 'DemoRun', 'UseAd', 'Shared', 'SharedInfo', 'Export', 'List', 'Status', 'Version',
        'Link', 'Theme'
    foreach ($n in $names) { $ui[$n] = $window.FindName($n) }
    $script:state = @{
        Theme     = ''
        Rows      = @()
        Mailboxes = @()
        Shell     = $null
        Job       = $null
        Timer     = New-Object Windows.Threading.DispatcherTimer
    }
    $state.Timer.Interval = [timespan]::FromMilliseconds(200)
    $state.Timer.Add_Tick({ Complete-Check })
    Set-Theme (Get-WindowsTheme)
    $window.Add_SourceInitialized({ Set-TitleBar })
    $ui.Theme.Add_Click({ Set-Theme $(if ($state.Theme -eq 'Dark') { 'Light' } else { 'Dark' }) })
    # Child scope, so the parameters of the script do not overwrite ours
    $ui.Version.Text = 'v' + (& { . $core; $ForgottenLicensesVersion })
    $ui.Status.Text = 'Enter a tenant and check it, or look at the demo first.'

    $ui.Run.Add_Click({
        $tenant = $ui.Tenant.Text.Trim()
        if (-not $tenant) {
            $ui.Status.Text = 'Please enter the tenant, for example contoso.com.'
            [void]$ui.Tenant.Focus()
            return
        }
        try { $price = ConvertTo-PriceTable $ui.Prices.Text }
        catch {
            $ui.Status.Text = [string]$_
            [void]$ui.Prices.Focus()
            return
        }
        Start-Check @{
            TenantId            = $tenant
            Price               = $price
            SharedMailbox       = [string[]]$state.Mailboxes
            SkipActiveDirectory = -not $ui.UseAd.IsChecked
        }
    })
    $ui.DemoRun.Add_Click({ Start-Check @{ Demo = $true } })
    $ui.Shared.Add_Click({
        $d = New-Object Microsoft.Win32.OpenFileDialog
        $d.Filter = 'CSV file|*.csv'
        if (-not $d.ShowDialog()) { return }
        try { $rows = Import-Csv -LiteralPath $d.FileName -ErrorAction Stop }
        catch {
            $ui.Status.Text = "File not readable: $_"
            return
        }
        $state.Mailboxes = @($rows | ForEach-Object { $_.UserPrincipalName } | Where-Object { $_ })
        $ui.SharedInfo.Text = if ($state.Mailboxes) { "$($state.Mailboxes.Count) loaded" }
        else { 'No column UserPrincipalName found' }
    })
    $ui.Export.Add_Click({
        $d = New-Object Microsoft.Win32.SaveFileDialog
        $d.Filter = 'CSV file|*.csv'
        $d.FileName = 'forgotten-licenses.csv'
        if (-not $d.ShowDialog()) { return }
        try {
            $safe = foreach ($row in $state.Rows) {
                $o = [ordered]@{}
                foreach ($p in $row.PSObject.Properties) { $o[$p.Name] = Protect-Cell $p.Value }
                [pscustomobject]$o
            }
            $safe | Export-Csv -LiteralPath $d.FileName -NoTypeInformation -Encoding UTF8 -UseCulture -ErrorAction Stop
            $ui.Status.Text = "Saved: $($d.FileName)"
        }
        catch { $ui.Status.Text = "Not saved: $_" }
    })
    $ui.Link.Add_Click({ Start-Process $projectUrl })
    $window.Add_Closed({
        $state.Timer.Stop()
        if ($state.Shell) { [void]$state.Shell.BeginStop($null, $null) }
    })
    $window
}

# Dot-sourcing loads the functions only (used by the tests)
if ($MyInvocation.InvocationName -eq '.') { return }
$window = New-MainWindow
if ($Demo) { Start-Check @{ Demo = $true } }
[void]$window.ShowDialog()
