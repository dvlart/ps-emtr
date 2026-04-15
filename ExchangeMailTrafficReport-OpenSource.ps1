<#
.SYNOPSIS
Open-source Exchange Online mail traffic report tool.

.DESCRIPTION
Launches a WPF desktop UI for running Exchange Online mail traffic reports,
previewing the result, and exporting it to CSV. Authentication runs in a
separate visible PowerShell window so the Microsoft sign-in prompt can appear
normally.

.NOTES
Version: 1.0.0
Created by: dvlart
License: MIT
#>

[CmdletBinding()]
param(
    [switch]$WorkerMode,
    [string]$WorkerStartDate,
    [string]$WorkerEndDate,
    [string]$WorkerCategory,
    [string]$WorkerExportPath,
    [string]$WorkerStatusPath,
    [string]$WorkerUserPrincipalName,
    [switch]$WorkerForceReconnect
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:App = [ordered]@{
    Name        = 'Exchange Mail Traffic Report'
    Version     = '1.0.0'
    Author      = 'dvlart'
    Footer      = 'MIT Licensed Open Source | Version 1.0.0 | Created by dvlart'
    Categories  = @(
        'TopMailRecipient',
        'TopMailSender',
        'TopSpamRecipient',
        'TopMalwareRecipient',
        'TopMalware',
        'TopPhishRecipient',
        'TopIntraOrgRecipient',
        'TopIntraOrgSender'
    )
}

function Get-WindowsPowerShellPath {
    Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
}

function Test-SupportedPowerShellHost {
    $isDesktop = $PSVersionTable.PSEdition -eq 'Desktop'
    $isSupportedCore = $PSVersionTable.PSEdition -eq 'Core' -and $PSVersionTable.PSVersion -ge [version]'7.4'

    if ($isDesktop -or $isSupportedCore) {
        return
    }

    if (-not $PSCommandPath) {
        throw 'The script must be saved to a file before it can restart itself in a supported PowerShell host.'
    }

    $powershellExe = Get-WindowsPowerShellPath
    if (-not (Test-Path -LiteralPath $powershellExe)) {
        throw 'Windows PowerShell 5.1 was not found on this machine.'
    }

    $argumentList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $PSCommandPath))

    if ($WorkerMode) {
        $argumentList += @(
            '-WorkerMode',
            '-WorkerStartDate', $WorkerStartDate,
            '-WorkerEndDate', $WorkerEndDate,
            '-WorkerCategory', $WorkerCategory,
            '-WorkerExportPath', ('"{0}"' -f $WorkerExportPath),
            '-WorkerStatusPath', ('"{0}"' -f $WorkerStatusPath)
        )

        if ($WorkerUserPrincipalName) {
            $argumentList += @('-WorkerUserPrincipalName', $WorkerUserPrincipalName)
        }

        if ($WorkerForceReconnect) {
            $argumentList += '-WorkerForceReconnect'
        }
    }

    Start-Process -FilePath $powershellExe -ArgumentList $argumentList | Out-Null
    exit
}

Test-SupportedPowerShellHost

function Save-WorkerResult {
    param(
        [bool]$Success,
        [string]$Message,
        [int]$RowCount = 0
    )

    if (-not $WorkerStatusPath) {
        return
    }

    $statusDirectory = Split-Path -Path $WorkerStatusPath -Parent
    if ($statusDirectory -and -not (Test-Path -LiteralPath $statusDirectory)) {
        New-Item -ItemType Directory -Path $statusDirectory -Force | Out-Null
    }

    $payload = [ordered]@{
        success  = $Success
        message  = $Message
        csvPath  = $WorkerExportPath
        rowCount = $RowCount
    }

    $payload | ConvertTo-Json | Set-Content -Path $WorkerStatusPath -Encoding UTF8
}

function Write-WorkerInfo {
    param([string]$Message)
    Write-Host "[INFO] $Message" -ForegroundColor Cyan
}

function Test-Tls12 {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
}

function Test-NuGetProvider {
    if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) {
        Write-WorkerInfo 'Installing NuGet package provider...'
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force | Out-Null
    }
}

function Test-PowerShellGallery {
    $repository = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue

    if (-not $repository) {
        Write-WorkerInfo 'Registering PowerShell Gallery...'
        Register-PSRepository -Default
        $repository = Get-PSRepository -Name PSGallery -ErrorAction Stop
    }

    if ($repository.InstallationPolicy -ne 'Trusted') {
        Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
    }
}

function Test-ExchangeOnlineModule {
    $module = Get-Module -ListAvailable -Name ExchangeOnlineManagement |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if (-not $module) {
        Write-WorkerInfo 'Installing ExchangeOnlineManagement for the current user...'
        Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
        $module = Get-Module -ListAvailable -Name ExchangeOnlineManagement |
            Sort-Object Version -Descending |
            Select-Object -First 1
    }

    if (-not $module) {
        throw 'ExchangeOnlineManagement could not be installed or located.'
    }

    Import-Module ExchangeOnlineManagement -RequiredVersion $module.Version -Force
}

function Disconnect-ExchangeIfRequested {
    param([bool]$ForceReconnect)

    if (-not $ForceReconnect) {
        return
    }

    $connections = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' })
    if (@($connections).Count -eq 0) {
        return
    }

    Write-WorkerInfo 'Disconnecting existing Exchange Online session(s)...'
    $connectionIds = @($connections | ForEach-Object { $_.ConnectionId } | Where-Object { $_ })

    if (@($connectionIds).Count -gt 0) {
        Disconnect-ExchangeOnline -ConnectionId $connectionIds -Confirm:$false -ErrorAction SilentlyContinue
    }
    else {
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }
}

function Invoke-WorkerReportRun {
    if (-not $WorkerStartDate -or -not $WorkerEndDate -or -not $WorkerCategory -or -not $WorkerExportPath -or -not $WorkerStatusPath) {
        throw 'Worker mode is missing one or more required parameters.'
    }

    $start = [datetime]::ParseExact($WorkerStartDate, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    $end = [datetime]::ParseExact($WorkerEndDate, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)

    Test-Tls12
    Test-NuGetProvider
    Test-PowerShellGallery
    Test-ExchangeOnlineModule
    Disconnect-ExchangeIfRequested -ForceReconnect ($WorkerForceReconnect -eq $true)

    Write-WorkerInfo 'Starting Exchange Online sign-in in this PowerShell window...'
    Write-Host 'If the wrong Microsoft account appears, choose "Use another account".' -ForegroundColor Yellow

    $connectParams = @{
        DisableWAM = $true
        ShowBanner = $false
    }

    if ($WorkerUserPrincipalName) {
        $connectParams.UserPrincipalName = $WorkerUserPrincipalName
    }

    Connect-ExchangeOnline @connectParams

    if (-not (Get-Command Get-MailTrafficSummaryReport -ErrorAction SilentlyContinue)) {
        throw 'Get-MailTrafficSummaryReport is not available in this session. The signed-in account likely lacks Exchange reporting permissions.'
    }

    Write-WorkerInfo "Running $WorkerCategory report from $WorkerStartDate to $WorkerEndDate..."
    $rawReport = @(Get-MailTrafficSummaryReport -Category $WorkerCategory -StartDate $start -EndDate $end)
    $report = @($rawReport | Select-Object C1, C2)

    $exportDirectory = Split-Path -Path $WorkerExportPath -Parent
    if ($exportDirectory -and -not (Test-Path -LiteralPath $exportDirectory)) {
        New-Item -ItemType Directory -Path $exportDirectory -Force | Out-Null
    }

    $report | Export-Csv -Path $WorkerExportPath -NoTypeInformation -Encoding UTF8

    if (@($report).Count -gt 0) {
        Write-Host ''
        Write-Host 'Preview:' -ForegroundColor Green
        $report | Format-Table -AutoSize
    }
    else {
        Write-Host 'The report returned no rows for the selected period.' -ForegroundColor Yellow
    }

    Save-WorkerResult -Success $true -Message 'Report completed successfully.' -RowCount @($report).Count
}

if ($WorkerMode) {
    try {
        Invoke-WorkerReportRun
        Write-Host ''
        Write-Host "CSV saved to: $WorkerExportPath" -ForegroundColor Green
        exit 0
    }
    catch {
        Save-WorkerResult -Success $false -Message $_.Exception.Message
        Write-Host ''
        Write-Host $_.Exception.Message -ForegroundColor Red
        exit 1
    }
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase

function Get-PreviousBusinessWeek {
    $today = (Get-Date).Date
    $daysSinceMonday = ([int]$today.DayOfWeek + 6) % 7
    $currentWeekMonday = $today.AddDays(-$daysSinceMonday)
    $previousWeekMonday = $currentWeekMonday.AddDays(-7)

    [pscustomobject]@{
        Start = $previousWeekMonday
        End   = $previousWeekMonday.AddDays(4)
    }
}

function Get-DefaultCsvPath {
    param(
        [datetime]$Start,
        [datetime]$End,
        [string]$Category
    )

    $workingDirectory = $PWD.Path
    if (-not $workingDirectory) {
        $workingDirectory = [Environment]::GetFolderPath('Desktop')
    }

    $fileName = '{0}_{1}_{2}.csv' -f $Category, $Start.ToString('yyyyMMdd'), $End.ToString('yyyyMMdd')
    Join-Path $workingDirectory $fileName
}

function Convert-ToPreviewRows {
    param([object[]]$InputObject)

    if (-not $InputObject) {
        return @()
    }

    @($InputObject | Select-Object C1, C2)
}

function Set-StatusMessage {
    param(
        [string]$Message,
        [string]$Brush = '#243B53'
    )

    $script:StatusText.Text = $Message
    $script:StatusText.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString($Brush)
}

function Show-UiException {
    param([string]$Message)

    Set-StatusMessage -Message $Message -Brush '#B42318'
    [System.Windows.MessageBox]::Show(
        $Message,
        $script:App.Name,
        [System.Windows.MessageBoxButton]::OK,
        [System.Windows.MessageBoxImage]::Error
    ) | Out-Null
}

function Test-DateWindow {
    param(
        [datetime]$Start,
        [datetime]$End
    )

    if ($End.Date -lt $Start.Date) {
        throw 'End date cannot be earlier than start date.'
    }

    $today = (Get-Date).Date
    if ($End.Date -gt $today) {
        throw 'End date cannot be in the future.'
    }

    if ($Start.Date -lt $today.AddDays(-90)) {
        $choice = [System.Windows.MessageBox]::Show(
            'This report supports only the last 90 days. Older dates may return no data.' + [Environment]::NewLine + [Environment]::NewLine + 'Do you want to continue anyway?',
            'Date Range Warning',
            [System.Windows.MessageBoxButton]::YesNo,
            [System.Windows.MessageBoxImage]::Warning
        )

        if ($choice -ne [System.Windows.MessageBoxResult]::Yes) {
            throw 'The selected date range was cancelled by the user.'
        }
    }
}

function Update-PreviewGrid {
    param([object[]]$Rows)

    $normalizedRows = @(Convert-ToPreviewRows -InputObject $Rows)
    $script:PreviewRows = @($normalizedRows)
    $script:ResultsGrid.ItemsSource = $null
    $script:ResultsGrid.ItemsSource = @($normalizedRows)
    $script:ExportButton.IsEnabled = (@($normalizedRows).Count -gt 0) -and -not $script:IsBusy
}

function Set-BusyState {
    param([bool]$Busy)

    $script:IsBusy = $Busy
    $script:RunButton.IsEnabled = -not $Busy
    $script:BrowseButton.IsEnabled = -not $Busy
    $script:BackWeekButton.IsEnabled = -not $Busy
    $script:ForwardWeekButton.IsEnabled = -not $Busy
    $script:ExportButton.IsEnabled = (-not $Busy) -and (@($script:PreviewRows).Count -gt 0)
}

function Refresh-ExportPathSuggestion {
    $start = $script:StartPicker.SelectedDate
    $end = $script:EndPicker.SelectedDate
    $category = [string]$script:CategoryBox.SelectedItem

    if (-not $start -or -not $end -or -not $category) {
        return
    }

    $suggestedPath = Get-DefaultCsvPath -Start ([datetime]$start).Date -End ([datetime]$end).Date -Category $category

    if ([string]::IsNullOrWhiteSpace($script:ExportPathBox.Text) -or $script:ExportPathBox.Text -eq $script:LastSuggestedPath) {
        $script:ExportPathBox.Text = $suggestedPath
    }

    $script:LastSuggestedPath = $suggestedPath
}

function Shift-SelectedWeekRange {
    param([int]$Days)

    if (-not $script:StartPicker.SelectedDate -or -not $script:EndPicker.SelectedDate) {
        return
    }

    $script:StartPicker.SelectedDate = ([datetime]$script:StartPicker.SelectedDate).Date.AddDays($Days)
    $script:EndPicker.SelectedDate = ([datetime]$script:EndPicker.SelectedDate).Date.AddDays($Days)
}

function Export-PreviewRows {
    param([string]$Path)

    if (-not $script:PreviewRows -or @($script:PreviewRows).Count -eq 0) {
        throw 'There is no loaded report to export yet.'
    }

    $directory = Split-Path -Path $Path -Parent
    if ($directory -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    @($script:PreviewRows) | Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8
}

function Start-ReportWorker {
    param(
        [datetime]$Start,
        [datetime]$End,
        [string]$Category,
        [string]$CsvPath,
        [string]$UserPrincipalName,
        [bool]$ForceReconnect
    )

    if (-not $PSCommandPath) {
        throw 'The script must be saved to a file before it can launch the report worker.'
    }

    $powershellExe = Get-WindowsPowerShellPath
    if (-not (Test-Path -LiteralPath $powershellExe)) {
        throw "Windows PowerShell executable was not found at '$powershellExe'."
    }

    $statusPath = Join-Path ([IO.Path]::GetTempPath()) ("exchange-report-status-{0}.json" -f ([guid]::NewGuid().ToString()))
    $arguments = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', ('"{0}"' -f $PSCommandPath),
        '-WorkerMode',
        '-WorkerStartDate', $Start.ToString('yyyy-MM-dd'),
        '-WorkerEndDate', $End.ToString('yyyy-MM-dd'),
        '-WorkerCategory', $Category,
        '-WorkerExportPath', ('"{0}"' -f $CsvPath),
        '-WorkerStatusPath', ('"{0}"' -f $statusPath)
    )

    if ($UserPrincipalName) {
        $arguments += @('-WorkerUserPrincipalName', $UserPrincipalName)
    }

    if ($ForceReconnect) {
        $arguments += '-WorkerForceReconnect'
    }

    $script:WorkerProcess = Start-Process -FilePath $powershellExe -ArgumentList $arguments -PassThru -WindowStyle Normal
    $script:WorkerStatusPath = $statusPath
    $script:WorkerCsvPath = $CsvPath
    $script:WorkerPollTimer.Start()
}

function Complete-ReportWorker {
    $script:WorkerPollTimer.Stop()

    $statusPath = $script:WorkerStatusPath
    $csvPath = $script:WorkerCsvPath
    $script:WorkerProcess = $null
    $script:WorkerStatusPath = $null
    $script:WorkerCsvPath = $null

    try {
        if (-not $statusPath -or -not (Test-Path -LiteralPath $statusPath)) {
            throw 'The report worker did not return a status file.'
        }

        $status = Get-Content -LiteralPath $statusPath -Raw | ConvertFrom-Json
        if (-not $status.success) {
            throw [string]$status.message
        }

        if (-not (Test-Path -LiteralPath $csvPath)) {
            throw 'The report finished, but the CSV output was not created.'
        }

        $rows = @(Import-Csv -LiteralPath $csvPath | Select-Object C1, C2)
        Update-PreviewGrid -Rows $rows

        if (@($rows).Count -eq 0) {
            Set-StatusMessage -Message 'The report returned no rows for the selected period.' -Brush '#B54708'
            [System.Windows.MessageBox]::Show(
                'The report returned no rows for the selected period.',
                $script:App.Name,
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Information
            ) | Out-Null
        }
        else {
            Set-StatusMessage -Message "Report loaded and exported to $csvPath" -Brush '#067647'
            [System.Windows.MessageBox]::Show(
                "Report loaded successfully.`n`nRows: $(@($rows).Count)`nCSV: $csvPath",
                $script:App.Name,
                [System.Windows.MessageBoxButton]::OK,
                [System.Windows.MessageBoxImage]::Information
            ) | Out-Null
        }
    }
    catch {
        Show-UiException -Message $_.Exception.Message
    }
    finally {
        if ($statusPath) {
            Remove-Item -LiteralPath $statusPath -Force -ErrorAction SilentlyContinue
        }

        Set-BusyState -Busy $false
    }
}

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Exchange Mail Traffic Report"
        WindowState="Maximized"
        WindowStartupLocation="CenterScreen"
        Background="#EEF2F6">
    <Grid Margin="20">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
            <RowDefinition Height="Auto" />
        </Grid.RowDefinitions>
        <Border Grid.Row="0" CornerRadius="24" Padding="24" Margin="0,0,0,20">
            <Border.Background>
                <LinearGradientBrush StartPoint="0,0.7" EndPoint="1,0">
                    <GradientStop Color="#12344D" Offset="0" />
                    <GradientStop Color="#236ea3" Offset="1" />
                </LinearGradientBrush>
            </Border.Background>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*" />
                    <ColumnDefinition Width="Auto" />
                </Grid.ColumnDefinitions>
                <StackPanel>
                    <TextBlock x:Name="TitleText" FontSize="30" FontWeight="SemiBold" Foreground="White" />
                    <TextBlock Margin="0,8,0,0" FontSize="14" Foreground="#D9E7EF"
                               Text="Open-source WPF utility for running Exchange Online traffic reports with CSV export and preview." />
                    <TextBlock x:Name="RepoLink" Margin="0,6,0,0" FontSize="12" Foreground="#D9E7EF" Cursor="Hand" TextDecorations="Underline"
                               Text="https://github.com/dvlart/ps-emtr" />
                </StackPanel>
                <Border Grid.Column="1" CornerRadius="18" Padding="14,8" Background="#12344D" VerticalAlignment="Top">
                    <TextBlock x:Name="VersionText" Foreground="White" FontWeight="SemiBold" />
                </Border>
            </Grid>
        </Border>
        <Grid Grid.Row="1">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="360" />
                <ColumnDefinition Width="20" />
                <ColumnDefinition Width="*" />
            </Grid.ColumnDefinitions>
            <Border Grid.Column="0" CornerRadius="22" Padding="20" Background="White" BorderBrush="#D8E1EB" BorderThickness="1">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <StackPanel>
                        <TextBlock Text="Report Setup" FontSize="20" FontWeight="SemiBold" Foreground="#102A43" />
                        <TextBlock Margin="0,8,0,0" Foreground="#486581" TextWrapping="Wrap"
                                   Text="Choose a week, sign-in preference, and export destination. The report worker opens in a separate PowerShell window." />
                        <TextBlock Margin="0,20,0,6" Text="Week Navigation" FontWeight="SemiBold" Foreground="#334E68" />
                        <Grid>
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="44" />
                                <ColumnDefinition Width="*" />
                                <ColumnDefinition Width="44" />
                            </Grid.ColumnDefinitions>
                            <Button x:Name="BackWeekButton" Grid.Column="0" Height="36" Content="&lt;" FontSize="18" Background="#E7EDF3" BorderBrush="#D8E1EB" />
                            <Border Grid.Column="1" Margin="12,0" CornerRadius="12" Background="#F8FAFC" BorderBrush="#E4EAF0" BorderThickness="1" Padding="10,8">
                                <TextBlock x:Name="WeekHintText" HorizontalAlignment="Center" TextAlignment="Center" Foreground="#334E68" />
                            </Border>
                            <Button x:Name="ForwardWeekButton" Grid.Column="2" Height="36" Content="&gt;" FontSize="18" Background="#E7EDF3" BorderBrush="#D8E1EB" />
                        </Grid>
                        <TextBlock Margin="0,18,0,6" Text="Start Date" FontWeight="SemiBold" Foreground="#334E68" />
                        <DatePicker x:Name="StartPicker" Height="36" SelectedDateFormat="Short" />
                        <TextBlock Margin="0,14,0,6" Text="End Date" FontWeight="SemiBold" Foreground="#334E68" />
                        <DatePicker x:Name="EndPicker" Height="36" SelectedDateFormat="Short" />
                        <TextBlock Margin="0,14,0,6" Text="Category" FontWeight="SemiBold" Foreground="#334E68" />
                        <ComboBox x:Name="CategoryBox" Height="36" />
                        <CheckBox x:Name="ReconnectCheckBox" Margin="0,18,0,0" Content="Disconnect existing EXO session before connecting" Foreground="#243B53" />
                        <TextBlock Margin="0,18,0,6" Text="Sign-In UPN (Optional)" FontWeight="SemiBold" Foreground="#334E68" />
                        <TextBox x:Name="UpnBox" Height="36" />
                        <TextBlock Margin="0,18,0,6" Text="CSV Export Path" FontWeight="SemiBold" Foreground="#334E68" />
                        <TextBox x:Name="ExportPathBox" Height="36" TextWrapping="Wrap" />
                        <Grid Margin="0,18,0,0">
                            <Grid.ColumnDefinitions>
                                <ColumnDefinition Width="*" />
                                <ColumnDefinition Width="*" />
                            </Grid.ColumnDefinitions>
                            <Button x:Name="BrowseButton" Grid.Column="0" Height="38" Margin="0,0,8,0" Content="Browse..." Background="#E7EDF3" BorderBrush="#D8E1EB" />
                            <Button x:Name="RunButton" Grid.Column="1" Height="38" Margin="8,0,0,0" Content="Run Report" Background="#177245" Foreground="White" BorderBrush="#177245" FontWeight="SemiBold" />
                        </Grid>
                    </StackPanel>
                </ScrollViewer>
            </Border>
            <Border Grid.Column="2" CornerRadius="22" Padding="20" Background="White" BorderBrush="#D8E1EB" BorderThickness="1">
                <Grid>
                    <Grid.RowDefinitions>
                        <RowDefinition Height="Auto" />
                        <RowDefinition Height="*" />
                        <RowDefinition Height="Auto" />
                    </Grid.RowDefinitions>
                    <Grid Grid.Row="0" Margin="0,0,0,16">
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="*" />
                            <ColumnDefinition Width="Auto" />
                        </Grid.ColumnDefinitions>
                        <StackPanel>
                            <TextBlock Text="Results Preview" FontSize="20" FontWeight="SemiBold" Foreground="#102A43" />
                            <TextBlock Margin="0,8,0,0" Foreground="#486581"
                                       Text="Only the C1 and C2 columns are shown and exported in this open-source edition." />
                        </StackPanel>
                        <Button x:Name="ExportButton" Grid.Column="1" Width="150" Height="38" Content="Export Preview" Background="#E7EDF3" BorderBrush="#D8E1EB" IsEnabled="False" />
                    </Grid>
                    <DataGrid x:Name="ResultsGrid"
                              Grid.Row="1"
                              AutoGenerateColumns="True"
                              IsReadOnly="True"
                              CanUserAddRows="False"
                              HeadersVisibility="Column"
                              SelectionUnit="FullRow"
                              SelectionMode="Single"
                              GridLinesVisibility="Horizontal"
                              RowBackground="White"
                              AlternatingRowBackground="#F8FAFC"
                              BorderBrush="#D8E1EB"
                              BorderThickness="1"
                              HorizontalGridLinesBrush="#E4EAF0"
                              VerticalGridLinesBrush="#FFFFFF" />
                    <Border Grid.Row="2" Margin="0,16,0,0" Padding="14,10" CornerRadius="14" Background="#F8FAFC" BorderBrush="#E4EAF0" BorderThickness="1">
                        <TextBlock Text="The report launches in a visible PowerShell window so the Exchange Online sign-in prompt can display normally." Foreground="#486581" TextWrapping="Wrap" />
                    </Border>
                </Grid>
            </Border>
        </Grid>
        <Border Grid.Row="2" Margin="0,20,0,0" CornerRadius="18" Background="White" BorderBrush="#D8E1EB" BorderThickness="1" Padding="16,12">
            <StackPanel>
                <TextBlock x:Name="StatusText" Text="Ready." Foreground="#243B53" HorizontalAlignment="Center" />
                <TextBlock x:Name="FooterText" Margin="0,6,0,0" FontSize="11" Foreground="#7B8794" HorizontalAlignment="Center" TextAlignment="Center" />
            </StackPanel>
        </Border>
    </Grid>
</Window>
'@

$reader = [System.Xml.XmlNodeReader]::new($xaml)
$script:Window = [Windows.Markup.XamlReader]::Load($reader)

$script:TitleText = $script:Window.FindName('TitleText')
$script:VersionText = $script:Window.FindName('VersionText')
$script:BackWeekButton = $script:Window.FindName('BackWeekButton')
$script:ForwardWeekButton = $script:Window.FindName('ForwardWeekButton')
$script:WeekHintText = $script:Window.FindName('WeekHintText')
$script:StartPicker = $script:Window.FindName('StartPicker')
$script:EndPicker = $script:Window.FindName('EndPicker')
$script:CategoryBox = $script:Window.FindName('CategoryBox')
$script:ReconnectCheckBox = $script:Window.FindName('ReconnectCheckBox')
$script:UpnBox = $script:Window.FindName('UpnBox')
$script:ExportPathBox = $script:Window.FindName('ExportPathBox')
$script:BrowseButton = $script:Window.FindName('BrowseButton')
$script:RunButton = $script:Window.FindName('RunButton')
$script:ResultsGrid = $script:Window.FindName('ResultsGrid')
$script:ExportButton = $script:Window.FindName('ExportButton')
$script:StatusText = $script:Window.FindName('StatusText')
$script:FooterText = $script:Window.FindName('FooterText')
$script:RepoLink = $script:Window.FindName('RepoLink')

$script:PreviewRows = @()
$script:LastSuggestedPath = $null
$script:IsBusy = $false
$script:WorkerProcess = $null
$script:WorkerStatusPath = $null
$script:WorkerCsvPath = $null

if ($script:RepoLink) {
    try {
        $script:RepoLink.Add_MouseLeftButtonUp({
            try {
                Start-Process 'https://github.com/dvlart/ps-emtr'
            }
            catch {
                Show-UiException -Message $_.Exception.Message
            }
        })
    }
    catch {
        # Ignore if event hookup fails
    }
}

$script:WorkerPollTimer = [System.Windows.Threading.DispatcherTimer]::new()
$script:WorkerPollTimer.Interval = [TimeSpan]::FromMilliseconds(350)
$script:WorkerPollTimer.Add_Tick({
    if ($script:WorkerProcess -and $script:WorkerProcess.HasExited) {
        Complete-ReportWorker
    }
})

# Initial UI state
$script:TitleText.Text = $script:App.Name
$script:VersionText.Text = "v$($script:App.Version)"
$script:FooterText.Text = $script:App.Footer

$defaultWeek = Get-PreviousBusinessWeek
$script:StartPicker.SelectedDate = $defaultWeek.Start
$script:EndPicker.SelectedDate = $defaultWeek.End

foreach ($category in $script:App.Categories) {
    [void]$script:CategoryBox.Items.Add($category)
}

$script:CategoryBox.SelectedItem = 'TopMailRecipient'
Update-PreviewGrid -Rows @()
Refresh-ExportPathSuggestion

function Update-WeekHint {
    if ($script:StartPicker.SelectedDate -and $script:EndPicker.SelectedDate) {
        $startText = ([datetime]$script:StartPicker.SelectedDate).ToString('dd MMM yyyy')
        $endText = ([datetime]$script:EndPicker.SelectedDate).ToString('dd MMM yyyy')
        $script:WeekHintText.Text = "$startText to $endText"
    }
    else {
        $script:WeekHintText.Text = 'Choose a valid date range'
    }
}

Update-WeekHint

$script:BackWeekButton.Add_Click({
    Shift-SelectedWeekRange -Days -7
    Update-WeekHint
    Refresh-ExportPathSuggestion
})

$script:ForwardWeekButton.Add_Click({
    Shift-SelectedWeekRange -Days 7
    Update-WeekHint
    Refresh-ExportPathSuggestion
})

$script:StartPicker.Add_SelectedDateChanged({
    Update-WeekHint
    Refresh-ExportPathSuggestion
})

$script:EndPicker.Add_SelectedDateChanged({
    Update-WeekHint
    Refresh-ExportPathSuggestion
})

$script:CategoryBox.Add_SelectionChanged({
    Refresh-ExportPathSuggestion
})

$script:BrowseButton.Add_Click({
    try {
        $dialog = [Microsoft.Win32.SaveFileDialog]::new()
        $dialog.Filter = 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
        $dialog.OverwritePrompt = $true
        $dialog.FileName = [IO.Path]::GetFileName($script:ExportPathBox.Text)

        $initialDirectory = Split-Path -Path $script:ExportPathBox.Text -Parent
        if ($initialDirectory -and (Test-Path -LiteralPath $initialDirectory)) {
            $dialog.InitialDirectory = $initialDirectory
        }

        if ($dialog.ShowDialog()) {
            $script:ExportPathBox.Text = $dialog.FileName
        }
    }
    catch {
        Show-UiException -Message $_.Exception.Message
    }
})

$script:RunButton.Add_Click({
    try {
        if ($script:IsBusy) {
            return
        }

        if (-not $script:StartPicker.SelectedDate -or -not $script:EndPicker.SelectedDate) {
            throw 'Please choose both start and end dates.'
        }

        $start = ([datetime]$script:StartPicker.SelectedDate).Date
        $end = ([datetime]$script:EndPicker.SelectedDate).Date
        $category = [string]$script:CategoryBox.SelectedItem
        $csvPath = $script:ExportPathBox.Text.Trim()
        $upn = $script:UpnBox.Text.Trim()
        $forceReconnect = $script:ReconnectCheckBox.IsChecked -eq $true

        if (-not $category) {
            throw 'Please choose a report category.'
        }

        if (-not $csvPath) {
            $csvPath = Get-DefaultCsvPath -Start $start -End $end -Category $category
            $script:ExportPathBox.Text = $csvPath
        }

        Test-DateWindow -Start $start -End $end
        Set-BusyState -Busy $true
        Set-StatusMessage -Message 'Opening a visible PowerShell window for Exchange sign-in and report generation...' -Brush '#0B4F6C'
        Start-ReportWorker -Start $start -End $end -Category $category -CsvPath $csvPath -UserPrincipalName $upn -ForceReconnect $forceReconnect
    }
    catch {
        Set-BusyState -Busy $false
        Show-UiException -Message $_.Exception.Message
    }
})

$script:ExportButton.Add_Click({
    try {
        $targetPath = $script:ExportPathBox.Text.Trim()
        if (-not $targetPath) {
            throw 'Please choose an export path first.'
        }

        Export-PreviewRows -Path $targetPath
        Set-StatusMessage -Message "CSV exported to $targetPath" -Brush '#067647'
        [System.Windows.MessageBox]::Show(
            "CSV exported to:`n$targetPath",
            $script:App.Name,
            [System.Windows.MessageBoxButton]::OK,
            [System.Windows.MessageBoxImage]::Information
        ) | Out-Null
    }
    catch {
        Show-UiException -Message $_.Exception.Message
    }
})

# Create a system tray icon with a context menu: Application -> Exit, About -> Information
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:TrayIcon = New-Object System.Windows.Forms.NotifyIcon
$script:TrayIcon.Icon = [System.Drawing.SystemIcons]::Application
$script:TrayIcon.Text = $script:App.Name
$script:TrayIcon.Visible = $true

$context = New-Object System.Windows.Forms.ContextMenuStrip

$appMenu = New-Object System.Windows.Forms.ToolStripMenuItem('Application')
$exitItem = New-Object System.Windows.Forms.ToolStripMenuItem('Exit')
$exitItem.Add_Click({
    try {
        if ($script:WorkerProcess -and -not $script:WorkerProcess.HasExited) {
            $script:WorkerProcess.Kill()
        }
    } catch {}

    $script:TrayIcon.Visible = $false
    $script:TrayIcon.Dispose()
    if ($script:Window) { $script:Window.Close() }
})
$appMenu.DropDownItems.Add($exitItem) | Out-Null

$aboutItem = New-Object System.Windows.Forms.ToolStripMenuItem('About')
$aboutItem.Add_Click({
    [System.Windows.MessageBox]::Show(
        "$($script:App.Name)`nVersion $($script:App.Version)`n$($script:App.Footer)",
        'About',
        [System.Windows.MessageBoxButton]::OK,
        [System.Windows.MessageBoxImage]::Information
    ) | Out-Null
})

$context.Items.Add($appMenu) | Out-Null
$context.Items.Add($aboutItem) | Out-Null

$script:TrayIcon.ContextMenuStrip = $context

# Double-click the tray icon to restore/activate the main window
$script:TrayIcon.add_DoubleClick({
    try {
        if ($script:Window) {
            $script:Window.WindowState = [System.Windows.WindowState]::Normal
            $script:Window.Activate()
        }
    } catch {}
})

[void]$script:Window.ShowDialog()
