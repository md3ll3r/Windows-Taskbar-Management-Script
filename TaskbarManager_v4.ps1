#Requires -Version 5.1
<#
.SYNOPSIS
    Windows 11 Taskbar Manager v4 (GUI + CLI)
.DESCRIPTION
    Manages pinned Windows 11 taskbar apps via LayoutModification.xml.
    Supports both traditional desktop executables (.exe) and modern Store/MSIX/UWP apps
    discovered via Get-StartApps, as well as unattended CLI deployment.

.PARAMETER Apply
    Applies the saved layout from saved_apps.json silently without opening the GUI.
.PARAMETER Restore
    Restores the most recent (or specified) LayoutModification.xml backup.
.PARAMETER ListStartApps
    Lists installed Start/Store apps and their AppUserModelIDs in the console.
.PARAMETER ConfigPath
    Optional path to a custom JSON configuration file. Defaults to saved_apps.json next to the script.
.PARAMETER Placement
    Taskbar pin placement mode for -Apply: 'Replace' (default) or 'Append'.
.PARAMETER NoRestart
    Skips restarting explorer.exe after -Apply or -Restore (useful during provisioning/logon scripts).
.PARAMETER BackupFile
    Specific backup XML file to restore when using -Restore.

.EXAMPLE
    .\TaskbarManager_v4.ps1
    Launches the interactive GUI.

.EXAMPLE
    .\TaskbarManager_v4.ps1 -Apply -Placement Replace
    Applies the saved layout silently and restarts Explorer.

.EXAMPLE
    .\TaskbarManager_v4.ps1 -Apply -ConfigPath "\\server\share\corp_taskbar.json" -NoRestart
    Applies a shared configuration silently without restarting Explorer.

.EXAMPLE
    .\TaskbarManager_v4.ps1 -Restore
    Restores the latest backup of LayoutModification.xml.
#>

[CmdletBinding(DefaultParameterSetName = 'Gui')]
param(
    [Parameter(ParameterSetName = 'Apply', Mandatory)]
    [switch]$Apply,

    [Parameter(ParameterSetName = 'Restore', Mandatory)]
    [switch]$Restore,

    [Parameter(ParameterSetName = 'ListStartApps', Mandatory)]
    [switch]$ListStartApps,

    [Parameter(ParameterSetName = 'Gui')]
    [Parameter(ParameterSetName = 'Apply')]
    [string]$ConfigPath,

    [Parameter(ParameterSetName = 'Apply')]
    [ValidateSet('Replace', 'Append')]
    [string]$Placement = 'Replace',

    [Parameter(ParameterSetName = 'Apply')]
    [Parameter(ParameterSetName = 'Restore')]
    [switch]$NoRestart,

    [Parameter(ParameterSetName = 'Restore')]
    [string]$BackupFile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --- 1. Setup Environment & Paths ---

$BaseDir = if ($PSScriptRoot) {
    $PSScriptRoot
} else {
    try {
        [System.AppDomain]::CurrentDomain.BaseDirectory.TrimEnd('\')
    } catch {
        Join-Path $env:APPDATA 'TaskbarManagerShortcuts'
    }
}

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $BaseDir 'saved_apps.json'
}

$ShortcutStorage = Join-Path $env:APPDATA 'TaskbarManagerShortcuts\Links'
$BackupDir = Join-Path $env:APPDATA 'TaskbarManagerShortcuts\Backups'
$LayoutDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Shell'
$LayoutPath = Join-Path $LayoutDir 'LayoutModification.xml'

foreach ($dir in @($ShortcutStorage, $BackupDir)) {
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
}

# --- 2. Start Apps Discovery & Default Catalog ---

function Get-InstalledStartApps {
    try {
        return @(Get-StartApps | Where-Object { -not [string]::IsNullOrWhiteSpace($_.AppID) } | Sort-Object Name)
    } catch {
        return @()
    }
}

$script:InstalledStartApps = Get-InstalledStartApps
$script:InstalledStartAppIds = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($sa in $script:InstalledStartApps) {
    [void]$script:InstalledStartAppIds.Add([string]$sa.AppID)
}

function Resolve-FirstExistingPath {
    param([Parameter(Mandatory)][string[]]$Candidates)
    foreach ($candidate in $Candidates) {
        $expanded = [System.Environment]::ExpandEnvironmentVariables($candidate)
        if (Test-Path -LiteralPath $expanded) {
            return $expanded
        }
    }
    return [System.Environment]::ExpandEnvironmentVariables($Candidates[0])
}

$script:CustomApps = [System.Collections.Generic.List[PSCustomObject]]::new()
$script:SavedOrder = [System.Collections.Generic.List[string]]::new()
$script:SavedChecked = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$DefaultApps = @(
    [PSCustomObject]@{
        Name      = 'Google Chrome'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
            "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
            "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft Edge'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
            "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft Word'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\WINWORD.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\WINWORD.EXE"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft Excel'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\EXCEL.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\EXCEL.EXE"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft PowerPoint'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\POWERPNT.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\POWERPNT.EXE"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft Outlook'
        Type      = 'Desktop'
        Path      = Resolve-FirstExistingPath @(
            "$env:ProgramFiles\Microsoft Office\root\Office16\OUTLOOK.EXE",
            "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OUTLOOK.EXE"
        )
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Microsoft Teams'
        Type      = 'UWA'
        Path      = $null
        AppId     = 'MSTeams_8wekyb3d8bbwe!MSTeams'
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Windows Terminal'
        Type      = 'UWA'
        Path      = $null
        AppId     = 'Microsoft.WindowsTerminal_8wekyb3d8bbwe!App'
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'File Explorer'
        Type      = 'Desktop'
        Path      = Join-Path $env:SystemRoot 'explorer.exe'
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Command Prompt'
        Type      = 'Desktop'
        Path      = Join-Path $env:SystemRoot 'System32\cmd.exe'
        AppId     = $null
        IsDefault = $true
    },
    [PSCustomObject]@{
        Name      = 'Notepad'
        Type      = 'Desktop'
        Path      = Join-Path $env:SystemRoot 'System32\notepad.exe'
        AppId     = $null
        IsDefault = $true
    }
)

# --- 3. Core Logic Functions ---

function Get-SafeFileName {
    param([Parameter(Mandatory)][string]$Name)
    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    $sanitized = $Name
    foreach ($ch in $invalidChars) {
        $sanitized = $sanitized.Replace($ch, '_')
    }
    return $sanitized.Trim().TrimEnd('.')
}

function Test-AppAvailable {
    param([Parameter(Mandatory)]$App)
    if ($App.Type -eq 'Desktop') {
        if ([string]::IsNullOrWhiteSpace($App.Path)) { return $false }
        $expanded = [System.Environment]::ExpandEnvironmentVariables($App.Path)
        return (Test-Path -LiteralPath $expanded)
    }
    if (-not [string]::IsNullOrWhiteSpace($App.AppId)) {
        return $script:InstalledStartAppIds.Contains([string]$App.AppId)
    }
    return $false
}

function Get-AllApps {
    $all = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($app in $DefaultApps) { $all.Add($app) }
    foreach ($app in $script:CustomApps) { $all.Add($app) }
    return $all
}

function ConvertTo-CustomAppEntry {
    param($Item)
    if ($null -eq $Item -or [string]::IsNullOrWhiteSpace($Item.Name)) { return $null }

    $hasType = $null -ne $Item.PSObject.Properties['Type'] -and -not [string]::IsNullOrWhiteSpace($Item.Type)
    $hasAppId = $null -ne $Item.PSObject.Properties['AppId'] -and -not [string]::IsNullOrWhiteSpace($Item.AppId)
    $hasPath = $null -ne $Item.PSObject.Properties['Path'] -and -not [string]::IsNullOrWhiteSpace($Item.Path)

    $type = if ($hasType) {
        [string]$Item.Type
    } elseif ($hasAppId) {
        if ([string]$Item.AppId -like '*!*') { 'UWA' } else { 'DesktopId' }
    } else {
        'Desktop'
    }

    if ($type -eq 'Desktop' -and -not $hasPath) { return $null }
    if ($type -ne 'Desktop' -and -not $hasAppId) { return $null }

    return [PSCustomObject]@{
        Name      = [string]$Item.Name
        Type      = $type
        Path      = if ($hasPath) { [string]$Item.Path } else { $null }
        AppId     = if ($hasAppId) { [string]$Item.AppId } else { $null }
        IsDefault = $false
    }
}

function Import-AppConfig {
    param([switch]$Quiet)

    $script:CustomApps.Clear()
    $script:SavedOrder.Clear()
    $script:SavedChecked.Clear()

    if (-not (Test-Path -LiteralPath $ConfigPath)) { return }

    try {
        $raw = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8
        if ([string]::IsNullOrWhiteSpace($raw)) { return }

        $json = $raw | ConvertFrom-Json

        # Support both v4 object format and legacy v3 array/object format
        if ($null -ne $json.PSObject.Properties['CustomApps']) {
            foreach ($item in @($json.CustomApps)) {
                $entry = ConvertTo-CustomAppEntry -Item $item
                if ($entry) { $script:CustomApps.Add($entry) }
            }
            if ($null -ne $json.PSObject.Properties['Order']) {
                foreach ($name in @($json.Order)) {
                    if (-not [string]::IsNullOrWhiteSpace($name)) {
                        $script:SavedOrder.Add([string]$name)
                    }
                }
            }
            if ($null -ne $json.PSObject.Properties['Checked']) {
                foreach ($name in @($json.Checked)) {
                    if (-not [string]::IsNullOrWhiteSpace($name)) {
                        [void]$script:SavedChecked.Add([string]$name)
                    }
                }
            }
        } else {
            foreach ($item in @($json)) {
                $entry = ConvertTo-CustomAppEntry -Item $item
                if ($entry) { $script:CustomApps.Add($entry) }
            }
        }
    } catch {
        if ($Quiet) {
            throw "Failed to load configuration from '$ConfigPath': $($_.Exception.Message)"
        }
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to load configuration from:`n$ConfigPath`n`n$($_.Exception.Message)",
            'Configuration Warning',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
    }
}

function Export-AppConfig {
    param(
        [string[]]$Order = @(),
        [string[]]$Checked = @(),
        [switch]$Quiet
    )

    try {
        $payload = [PSCustomObject]@{
            Version    = 4
            CustomApps = @($script:CustomApps | ForEach-Object {
                [PSCustomObject]@{
                    Name  = $_.Name
                    Type  = $_.Type
                    Path  = $_.Path
                    AppId = $_.AppId
                }
            })
            Order      = @($Order)
            Checked    = @($Checked)
        }
        $json = ConvertTo-Json -InputObject $payload -Depth 4
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($ConfigPath, $json, $utf8NoBom)
    } catch {
        if ($Quiet) { throw }
        [System.Windows.Forms.MessageBox]::Show(
            "Could not save configuration to:`n$ConfigPath`n`n$($_.Exception.Message)",
            'Save Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
}

function New-AppShortcut {
    param(
        [Parameter(Mandatory)][string]$TargetExe,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)]$WshShell
    )

    $expandedPath = [System.Environment]::ExpandEnvironmentVariables($TargetExe)
    if (-not (Test-Path -LiteralPath $expandedPath)) {
        return $null
    }

    $safeName = Get-SafeFileName -Name $Name
    if ([string]::IsNullOrWhiteSpace($safeName)) {
        throw "App name '$Name' does not contain valid filename characters."
    }

    $linkPath = Join-Path $ShortcutStorage "$safeName.lnk"
    $shortcut = $WshShell.CreateShortcut($linkPath)
    try {
        $shortcut.TargetPath = $expandedPath
        $shortcut.WorkingDirectory = Split-Path -Path $expandedPath -Parent
        $shortcut.IconLocation = "$expandedPath,0"
        $shortcut.Save()
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shortcut)
    }

    return $linkPath
}

function Build-PinQueue {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$AppsToPin
    )

    $pins = [System.Collections.Generic.List[PSCustomObject]]::new()
    $missing = [System.Collections.Generic.List[string]]::new()

    $wshShell = New-Object -ComObject WScript.Shell
    try {
        foreach ($app in $AppsToPin) {
            if ($app.Type -eq 'Desktop') {
                $lnk = New-AppShortcut -TargetExe $app.Path -Name $app.Name -WshShell $wshShell
                if ($lnk) {
                    $pins.Add([PSCustomObject]@{ Kind = 'DesktopLink'; Value = $lnk })
                } else {
                    $missing.Add($app.Name)
                }
            } elseif ($app.Type -eq 'UWA') {
                if (Test-AppAvailable -App $app) {
                    $pins.Add([PSCustomObject]@{ Kind = 'UWA'; Value = $app.AppId })
                } else {
                    $missing.Add($app.Name)
                }
            } elseif ($app.Type -eq 'DesktopId') {
                if (Test-AppAvailable -App $app) {
                    $pins.Add([PSCustomObject]@{ Kind = 'DesktopId'; Value = $app.AppId })
                } else {
                    $missing.Add($app.Name)
                }
            }
        }
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshShell)
    }

    return [PSCustomObject]@{
        Pins    = $pins.ToArray()
        Missing = $missing.ToArray()
    }
}

function Backup-CurrentTaskbarState {
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'

    if (Test-Path -LiteralPath $LayoutPath) {
        Copy-Item -LiteralPath $LayoutPath -Destination (Join-Path $BackupDir "LayoutModification_$timestamp.xml") -Force
    }

    $taskbandReg = 'HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband'
    if (Test-Path -LiteralPath "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband") {
        $regBackupPath = Join-Path $BackupDir "Taskband_$timestamp.reg"
        & reg.exe export $taskbandReg $regBackupPath /y 2>&1 | Out-Null
    }
}

function Restart-ExplorerShell {
    Stop-Process -Name 'explorer' -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
    if (-not (Get-Process -Name 'explorer' -ErrorAction SilentlyContinue)) {
        Start-Process 'explorer.exe'
    }
}

function Clear-TaskbarCache {
    $regCloudStore = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\CloudStore\Store\Cache\DefaultAccount'
    $regTaskband = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband'

    if (Test-Path -LiteralPath $regCloudStore) {
        Get-ChildItem -LiteralPath $regCloudStore -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -like '*taskbar*' } |
            Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -LiteralPath $regTaskband) {
        Remove-Item -LiteralPath $regTaskband -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Set-TaskbarLayout {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$OrderedPins,
        [ValidateSet('Replace', 'Append')][string]$PlacementMode = 'Replace',
        [switch]$SkipRestart
    )

    if (-not (Test-Path -LiteralPath $LayoutDir)) {
        New-Item -ItemType Directory -Force -Path $LayoutDir | Out-Null
    }

    Backup-CurrentTaskbarState

    $pinLines = foreach ($pin in $OrderedPins) {
        $escaped = [System.Security.SecurityElement]::Escape([string]$pin.Value)
        switch ($pin.Kind) {
            'DesktopLink' { "        <taskbar:DesktopApp DesktopApplicationLinkPath=`"$escaped`" />" }
            'DesktopId'   { "        <taskbar:DesktopApp DesktopApplicationID=`"$escaped`" />" }
            'UWA'         { "        <taskbar:UWA AppUserModelID=`"$escaped`" />" }
        }
    }
    $pinBlock = $pinLines -join "`r`n"

    $xml = @"
<?xml version="1.0" encoding="utf-8"?>
<LayoutModificationTemplate
    xmlns="http://schemas.microsoft.com/Start/2014/LayoutModification"
    xmlns:defaultlayout="http://schemas.microsoft.com/Start/2014/FullDefaultLayout"
    xmlns:start="http://schemas.microsoft.com/Start/2014/StartLayout"
    xmlns:taskbar="http://schemas.microsoft.com/Start/2014/TaskbarLayout"
    Version="1">
  <CustomTaskbarLayoutCollection PinListPlacement="$PlacementMode">
    <defaultlayout:TaskbarLayout>
      <taskbar:TaskbarPinList>
$pinBlock
      </taskbar:TaskbarPinList>
    </defaultlayout:TaskbarLayout>
  </CustomTaskbarLayoutCollection>
</LayoutModificationTemplate>
"@

    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($LayoutPath, $xml, $utf8NoBom)

    Clear-TaskbarCache

    if (-not $SkipRestart) {
        Restart-ExplorerShell
    }
}

function Restore-TaskbarBackup {
    param(
        [string]$SourceBackupFile,
        [switch]$SkipRestart
    )

    if ([string]::IsNullOrWhiteSpace($SourceBackupFile)) {
        $latest = Get-ChildItem -LiteralPath $BackupDir -Filter 'LayoutModification_*.xml' -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 1
        if (-not $latest) {
            throw "No LayoutModification.xml backups found in '$BackupDir'."
        }
        $SourceBackupFile = $latest.FullName
    }

    if (-not (Test-Path -LiteralPath $SourceBackupFile)) {
        throw "Backup file not found: '$SourceBackupFile'"
    }

    if (-not (Test-Path -LiteralPath $LayoutDir)) {
        New-Item -ItemType Directory -Force -Path $LayoutDir | Out-Null
    }

    Copy-Item -LiteralPath $SourceBackupFile -Destination $LayoutPath -Force
    Clear-TaskbarCache

    if (-not $SkipRestart) {
        Restart-ExplorerShell
    }

    return $SourceBackupFile
}

# --- 4. CLI / Headless Modes ---

if ($ListStartApps) {
    $script:InstalledStartApps | ForEach-Object {
        [PSCustomObject]@{
            Name    = $_.Name
            PinType = if ($_.AppID -like '*!*') { 'UWA' } else { 'DesktopId' }
            AppID   = $_.AppID
        }
    } | Format-Table -AutoSize
    exit 0
}

if ($Restore) {
    try {
        $restored = Restore-TaskbarBackup -SourceBackupFile $BackupFile -SkipRestart:$NoRestart
        Write-Output "Restored taskbar layout from: $restored"
        exit 0
    } catch {
        Write-Error $_.Exception.Message
        exit 1
    }
}

if ($Apply) {
    try {
        if (-not (Test-Path -LiteralPath $ConfigPath)) {
            throw "Configuration file not found: '$ConfigPath'"
        }

        Import-AppConfig -Quiet
        $allApps = Get-AllApps
        $appMap = @{}
        foreach ($app in $allApps) {
            $appMap[$app.Name.ToLowerInvariant()] = $app
        }

        $orderedApps = [System.Collections.Generic.List[PSCustomObject]]::new()
        $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

        # Follow saved order first
        foreach ($name in $script:SavedOrder) {
            $key = $name.ToLowerInvariant()
            if ($script:SavedChecked.Contains($name) -and $appMap.ContainsKey($key) -and $seen.Add($name)) {
                $orderedApps.Add($appMap[$key])
            }
        }
        # Include any checked apps not present in SavedOrder
        foreach ($name in $script:SavedChecked) {
            $key = $name.ToLowerInvariant()
            if ($appMap.ContainsKey($key) -and $seen.Add($name)) {
                $orderedApps.Add($appMap[$key])
            }
        }

        $queue = Build-PinQueue -AppsToPin $orderedApps.ToArray()
        if ($queue.Missing.Count -gt 0) {
            Write-Warning ("Skipped missing apps: " + ($queue.Missing -join ', '))
        }

        Set-TaskbarLayout -OrderedPins $queue.Pins -PlacementMode $Placement -SkipRestart:$NoRestart
        Write-Output "Applied $($queue.Pins.Count) taskbar pin(s) ($Placement mode)."
        exit 0
    } catch {
        Write-Error $_.Exception.Message
        exit 1
    }
}

# --- 5. Interactive WinForms GUI ---

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

Import-AppConfig

function Show-NamePrompt {
    param(
        [string]$Title = 'Shortcut Name',
        [string]$Prompt = 'Enter a display name for this app:',
        [string]$DefaultValue = ''
    )

    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = $Title
    $dialog.Size = New-Object System.Drawing.Size(360, 150)
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(12, 12)
    $lbl.Size = New-Object System.Drawing.Size(320, 20)
    $lbl.Text = $Prompt
    $dialog.Controls.Add($lbl)

    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Location = New-Object System.Drawing.Point(12, 38)
    $txt.Size = New-Object System.Drawing.Size(320, 23)
    $txt.Text = $DefaultValue
    $dialog.Controls.Add($txt)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = 'OK'
    $btnOk.Location = New-Object System.Drawing.Point(176, 74)
    $btnOk.Size = New-Object System.Drawing.Size(75, 26)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dialog.AcceptButton = $btnOk
    $dialog.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'Cancel'
    $btnCancel.Location = New-Object System.Drawing.Point(257, 74)
    $btnCancel.Size = New-Object System.Drawing.Size(75, 26)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dialog.CancelButton = $btnCancel
    $dialog.Controls.Add($btnCancel)

    $result = $dialog.ShowDialog()
    $value = if ($result -eq [System.Windows.Forms.DialogResult]::OK) { $txt.Text.Trim() } else { $null }
    $dialog.Dispose()
    return $value
}

function Show-StartAppPicker {
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = 'Add Store / Start Menu App'
    $dialog.Size = New-Object System.Drawing.Size(520, 440)
    $dialog.StartPosition = 'CenterParent'
    $dialog.FormBorderStyle = 'FixedDialog'
    $dialog.MaximizeBox = $false
    $dialog.MinimizeBox = $false

    $lblSearch = New-Object System.Windows.Forms.Label
    $lblSearch.Location = New-Object System.Drawing.Point(12, 12)
    $lblSearch.Size = New-Object System.Drawing.Size(480, 20)
    $lblSearch.Text = 'Filter installed apps (UWP / MSIX / Start Menu):'
    $dialog.Controls.Add($lblSearch)

    $txtFilter = New-Object System.Windows.Forms.TextBox
    $txtFilter.Location = New-Object System.Drawing.Point(12, 35)
    $txtFilter.Size = New-Object System.Drawing.Size(480, 23)
    $dialog.Controls.Add($txtFilter)

    $listView = New-Object System.Windows.Forms.ListView
    $listView.Location = New-Object System.Drawing.Point(12, 66)
    $listView.Size = New-Object System.Drawing.Size(480, 285)
    $listView.View = [System.Windows.Forms.View]::Details
    $listView.FullRowSelect = $true
    $listView.MultiSelect = $false
    $listView.GridLines = $true
    [void]$listView.Columns.Add('App Name', 210)
    [void]$listView.Columns.Add('Type', 75)
    [void]$listView.Columns.Add('AppUserModelID', 175)
    $dialog.Controls.Add($listView)

    $populatePicker = {
        param([string]$FilterText)
        $listView.BeginUpdate()
        try {
            $listView.Items.Clear()
            foreach ($app in $script:InstalledStartApps) {
                if ([string]::IsNullOrWhiteSpace($FilterText) -or
                    $app.Name -like "*$FilterText*" -or
                    $app.AppID -like "*$FilterText*") {
                    $pinType = if ($app.AppID -like '*!*') { 'UWA' } else { 'DesktopId' }
                    $lvi = New-Object System.Windows.Forms.ListViewItem([string]$app.Name)
                    [void]$lvi.SubItems.Add($pinType)
                    [void]$lvi.SubItems.Add([string]$app.AppID)
                    $lvi.Tag = [PSCustomObject]@{
                        Name  = [string]$app.Name
                        Type  = $pinType
                        AppId = [string]$app.AppID
                    }
                    [void]$listView.Items.Add($lvi)
                }
            }
        } finally {
            $listView.EndUpdate()
        }
    }

    & $populatePicker ''
    $txtFilter.Add_TextChanged({ & $populatePicker $txtFilter.Text.Trim() })

    $btnAdd = New-Object System.Windows.Forms.Button
    $btnAdd.Text = 'Add Selected'
    $btnAdd.Location = New-Object System.Drawing.Point(312, 362)
    $btnAdd.Size = New-Object System.Drawing.Size(95, 28)
    $btnAdd.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dialog.AcceptButton = $btnAdd
    $dialog.Controls.Add($btnAdd)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'Cancel'
    $btnCancel.Location = New-Object System.Drawing.Point(412, 362)
    $btnCancel.Size = New-Object System.Drawing.Size(80, 28)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dialog.CancelButton = $btnCancel
    $dialog.Controls.Add($btnCancel)

    $listView.Add_DoubleClick({
        if ($listView.SelectedItems.Count -gt 0) {
            $dialog.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dialog.Close()
        }
    })

    $selected = $null
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK -and $listView.SelectedItems.Count -gt 0) {
        $selected = $listView.SelectedItems[0].Tag
    }
    $dialog.Dispose()
    return $selected
}

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Taskbar Manager v4'
$form.Size = New-Object System.Drawing.Size(535, 640)
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false

$label = New-Object System.Windows.Forms.Label
$label.Location = New-Object System.Drawing.Point(15, 15)
$label.Size = New-Object System.Drawing.Size(495, 20)
$label.Text = 'Check apps to pin and use Move Up / Move Down to reorder:'
$label.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($label)

$checkedList = New-Object System.Windows.Forms.CheckedListBox
$checkedList.Location = New-Object System.Drawing.Point(15, 42)
$checkedList.Size = New-Object System.Drawing.Size(385, 380)
$checkedList.CheckOnClick = $false
$checkedList.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.Controls.Add($checkedList)

function Get-DisplayLabel {
    param([Parameter(Mandatory)]$App)
    $suffix = ''
    if ($App.Type -ne 'Desktop') { $suffix += ' [Store]' }
    if (-not (Test-AppAvailable -App $App)) { $suffix += ' [MISSING]' }
    return "$($App.Name)$suffix"
}

function Get-CleanName {
    param([Parameter(Mandatory)][string]$DisplayText)
    return ($DisplayText -replace '( \[Store\])?( \[MISSING\])?$', '')
}

function Get-CurrentUiState {
    $order = [System.Collections.Generic.List[string]]::new()
    $checked = [System.Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $checkedList.Items.Count; $i++) {
        $name = Get-CleanName -DisplayText ([string]$checkedList.Items[$i])
        $order.Add($name)
        if ($checkedList.GetItemChecked($i)) {
            $checked.Add($name)
        }
    }
    return @{ Order = $order.ToArray(); Checked = $checked.ToArray() }
}

function Save-CurrentState {
    $state = Get-CurrentUiState
    Export-AppConfig -Order $state.Order -Checked $state.Checked
}

function Update-AppList {
    $checkedList.BeginUpdate()
    try {
        $checkedList.Items.Clear()
        $allApps = Get-AllApps
        $appMap = @{}
        foreach ($app in $allApps) {
            $appMap[$app.Name.ToLowerInvariant()] = $app
        }

        $added = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

        foreach ($savedName in $script:SavedOrder) {
            $key = $savedName.ToLowerInvariant()
            if ($appMap.ContainsKey($key) -and $added.Add($savedName)) {
                $app = $appMap[$key]
                $idx = $checkedList.Items.Add((Get-DisplayLabel -App $app))
                if ($script:SavedChecked.Contains($app.Name)) {
                    $checkedList.SetItemChecked($idx, $true)
                }
            }
        }

        foreach ($app in $allApps) {
            if ($added.Add($app.Name)) {
                $idx = $checkedList.Items.Add((Get-DisplayLabel -App $app))
                if ($script:SavedChecked.Contains($app.Name)) {
                    $checkedList.SetItemChecked($idx, $true)
                }
            }
        }
    } finally {
        $checkedList.EndUpdate()
    }
}

Update-AppList

# --- SIDE BUTTONS ---

$btnUp = New-Object System.Windows.Forms.Button
$btnUp.Location = New-Object System.Drawing.Point(410, 42)
$btnUp.Size = New-Object System.Drawing.Size(98, 38)
$btnUp.Text = 'Move Up'
$btnUp.Add_Click({
    $idx = $checkedList.SelectedIndex
    if ($idx -gt 0) {
        $item = $checkedList.Items[$idx]
        $isChecked = $checkedList.GetItemChecked($idx)
        $prevChecked = $checkedList.GetItemChecked($idx - 1)

        $checkedList.Items[$idx] = $checkedList.Items[$idx - 1]
        $checkedList.SetItemChecked($idx, $prevChecked)
        $checkedList.Items[$idx - 1] = $item
        $checkedList.SetItemChecked($idx - 1, $isChecked)
        $checkedList.SelectedIndex = $idx - 1
        Save-CurrentState
    }
})
$form.Controls.Add($btnUp)

$btnDown = New-Object System.Windows.Forms.Button
$btnDown.Location = New-Object System.Drawing.Point(410, 90)
$btnDown.Size = New-Object System.Drawing.Size(98, 38)
$btnDown.Text = 'Move Down'
$btnDown.Add_Click({
    $idx = $checkedList.SelectedIndex
    if ($idx -ge 0 -and $idx -lt ($checkedList.Items.Count - 1)) {
        $item = $checkedList.Items[$idx]
        $isChecked = $checkedList.GetItemChecked($idx)
        $nextChecked = $checkedList.GetItemChecked($idx + 1)

        $checkedList.Items[$idx] = $checkedList.Items[$idx + 1]
        $checkedList.SetItemChecked($idx, $nextChecked)
        $checkedList.Items[$idx + 1] = $item
        $checkedList.SetItemChecked($idx + 1, $isChecked)
        $checkedList.SelectedIndex = $idx + 1
        Save-CurrentState
    }
})
$form.Controls.Add($btnDown)

$btnRemove = New-Object System.Windows.Forms.Button
$btnRemove.Location = New-Object System.Drawing.Point(410, 150)
$btnRemove.Size = New-Object System.Drawing.Size(98, 38)
$btnRemove.Text = 'Remove'
$btnRemove.ForeColor = [System.Drawing.Color]::DarkRed
$btnRemove.Add_Click({
    $idx = $checkedList.SelectedIndex
    if ($idx -lt 0) { return }

    $name = Get-CleanName -DisplayText ([string]$checkedList.Items[$idx])
    $customIndex = -1
    for ($i = 0; $i -lt $script:CustomApps.Count; $i++) {
        if ($script:CustomApps[$i].Name -ieq $name) {
            $customIndex = $i
            break
        }
    }

    if ($customIndex -ge 0) {
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "Are you sure you want to remove '$name' from the list?",
            'Remove App',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($confirm -eq [System.Windows.Forms.DialogResult]::Yes) {
            $removed = $script:CustomApps[$customIndex]
            $script:CustomApps.RemoveAt($customIndex)

            if ($removed.Type -eq 'Desktop') {
                $safeName = Get-SafeFileName -Name $name
                $oldLink = Join-Path $ShortcutStorage "$safeName.lnk"
                if (Test-Path -LiteralPath $oldLink) {
                    Remove-Item -LiteralPath $oldLink -Force -ErrorAction SilentlyContinue
                }
            }

            $checkedList.Items.RemoveAt($idx)
            Save-CurrentState
        }
    } else {
        [System.Windows.Forms.MessageBox]::Show(
            "Built-in default apps cannot be removed.`n(Uncheck them if you don't want them pinned.)",
            'Restricted',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
    }
})
$form.Controls.Add($btnRemove)

$btnRestore = New-Object System.Windows.Forms.Button
$btnRestore.Location = New-Object System.Drawing.Point(410, 384)
$btnRestore.Size = New-Object System.Drawing.Size(98, 38)
$btnRestore.Text = 'Restore...'
$btnRestore.Add_Click({
    $openBackup = New-Object System.Windows.Forms.OpenFileDialog
    $openBackup.InitialDirectory = $BackupDir
    $openBackup.Filter = 'Layout Backups (*.xml)|*.xml'
    $openBackup.Title = 'Select a LayoutModification.xml Backup to Restore'
    try {
        if ($openBackup.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $confirm = [System.Windows.Forms.MessageBox]::Show(
                "Restore backup '$(Split-Path $openBackup.FileName -Leaf)' and restart Explorer?",
                'Confirm Restore',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Question
            )
            if ($confirm -eq [System.Windows.Forms.DialogResult]::Yes) {
                try {
                    [void](Restore-TaskbarBackup -SourceBackupFile $openBackup.FileName)
                    [System.Windows.Forms.MessageBox]::Show(
                        'Backup restored successfully.',
                        'Restore Complete',
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Information
                    ) | Out-Null
                } catch {
                    [System.Windows.Forms.MessageBox]::Show(
                        "Restore failed:`n$($_.Exception.Message)",
                        'Restore Error',
                        [System.Windows.Forms.MessageBoxButtons]::OK,
                        [System.Windows.Forms.MessageBoxIcon]::Error
                    ) | Out-Null
                }
            }
        }
    } finally {
        $openBackup.Dispose()
    }
})
$form.Controls.Add($btnRestore)

# --- BOTTOM CONTROLS ---

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Location = New-Object System.Drawing.Point(15, 434)
$btnBrowse.Size = New-Object System.Drawing.Size(118, 34)
$btnBrowse.Text = 'Add .EXE...'
$btnBrowse.Add_Click({
    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $openFileDialog.Filter = 'Executables (*.exe)|*.exe|All Files (*.*)|*.*'
    try {
        if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $filePath = $openFileDialog.FileName
            $defaultName = [System.IO.Path]::GetFileNameWithoutExtension($filePath)
            $friendlyName = Show-NamePrompt -Title 'Add Desktop App' -Prompt 'Enter a shortcut name:' -DefaultValue $defaultName

            if ([string]::IsNullOrWhiteSpace($friendlyName)) { return }

            $existing = Get-AllApps | Where-Object { $_.Name -ieq $friendlyName } | Select-Object -First 1
            if ($existing) {
                [System.Windows.Forms.MessageBox]::Show(
                    "An app named '$friendlyName' already exists in the list. Please choose a different name.",
                    'Duplicate Name',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
                return
            }

            $newApp = [PSCustomObject]@{
                Name      = $friendlyName
                Type      = 'Desktop'
                Path      = $filePath
                AppId     = $null
                IsDefault = $false
            }
            $script:CustomApps.Add($newApp)

            $idx = $checkedList.Items.Add((Get-DisplayLabel -App $newApp))
            $checkedList.SetItemChecked($idx, $true)
            $checkedList.SelectedIndex = $idx
            Save-CurrentState
        }
    } finally {
        $openFileDialog.Dispose()
    }
})
$form.Controls.Add($btnBrowse)

$btnAddStore = New-Object System.Windows.Forms.Button
$btnAddStore.Location = New-Object System.Drawing.Point(141, 434)
$btnAddStore.Size = New-Object System.Drawing.Size(128, 34)
$btnAddStore.Text = 'Add Store App...'
$btnAddStore.Add_Click({
    $picked = Show-StartAppPicker
    if (-not $picked) { return }

    $friendlyName = Show-NamePrompt -Title 'Add Store / Start App' -Prompt 'Confirm display name:' -DefaultValue $picked.Name
    if ([string]::IsNullOrWhiteSpace($friendlyName)) { return }

    $existing = Get-AllApps | Where-Object { $_.Name -ieq $friendlyName } | Select-Object -First 1
    if ($existing) {
        [System.Windows.Forms.MessageBox]::Show(
            "An app named '$friendlyName' already exists in the list. Please choose a different name.",
            'Duplicate Name',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }

    $newApp = [PSCustomObject]@{
        Name      = $friendlyName
        Type      = $picked.Type
        Path      = $null
        AppId     = $picked.AppId
        IsDefault = $false
    }
    $script:CustomApps.Add($newApp)

    $idx = $checkedList.Items.Add((Get-DisplayLabel -App $newApp))
    $checkedList.SetItemChecked($idx, $true)
    $checkedList.SelectedIndex = $idx
    Save-CurrentState
})
$form.Controls.Add($btnAddStore)

$btnCheckAll = New-Object System.Windows.Forms.Button
$btnCheckAll.Location = New-Object System.Drawing.Point(277, 434)
$btnCheckAll.Size = New-Object System.Drawing.Size(112, 34)
$btnCheckAll.Text = 'Check Existing'
$btnCheckAll.Add_Click({
    for ($i = 0; $i -lt $checkedList.Items.Count; $i++) {
        $isMissing = ([string]$checkedList.Items[$i]).EndsWith(' [MISSING]')
        $checkedList.SetItemChecked($i, -not $isMissing)
    }
    Save-CurrentState
})
$form.Controls.Add($btnCheckAll)

$btnUncheck = New-Object System.Windows.Forms.Button
$btnUncheck.Location = New-Object System.Drawing.Point(397, 434)
$btnUncheck.Size = New-Object System.Drawing.Size(111, 34)
$btnUncheck.Text = 'Uncheck All'
$btnUncheck.Add_Click({
    for ($i = 0; $i -lt $checkedList.Items.Count; $i++) {
        $checkedList.SetItemChecked($i, $false)
    }
    Save-CurrentState
})
$form.Controls.Add($btnUncheck)

$chkAppend = New-Object System.Windows.Forms.CheckBox
$chkAppend.Location = New-Object System.Drawing.Point(15, 480)
$chkAppend.Size = New-Object System.Drawing.Size(490, 22)
$chkAppend.Text = 'Append to existing taskbar pins instead of replacing all pins'
$chkAppend.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.Controls.Add($chkAppend)

$btnApply = New-Object System.Windows.Forms.Button
$btnApply.Location = New-Object System.Drawing.Point(15, 514)
$btnApply.Size = New-Object System.Drawing.Size(493, 52)
$btnApply.Text = 'APPLY LAYOUT (Restarts Explorer)'
$btnApply.BackColor = [System.Drawing.Color]::LightGreen
$btnApply.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$btnApply.Add_Click({
    Save-CurrentState

    $selectedApps = [System.Collections.Generic.List[PSCustomObject]]::new()
    $allApps = Get-AllApps

    for ($i = 0; $i -lt $checkedList.Items.Count; $i++) {
        if ($checkedList.GetItemChecked($i)) {
            $itemName = Get-CleanName -DisplayText ([string]$checkedList.Items[$i])
            $appData = $allApps | Where-Object { $_.Name -ieq $itemName } | Select-Object -First 1
            if ($appData) { $selectedApps.Add($appData) }
        }
    }

    try {
        $queue = Build-PinQueue -AppsToPin $selectedApps.ToArray()
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to prepare taskbar pins:`n$($_.Exception.Message)",
            'Preparation Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
        return
    }

    if ($queue.Missing.Count -gt 0) {
        $missingList = $queue.Missing -join "`n - "
        $skipConfirm = [System.Windows.Forms.MessageBox]::Show(
            "The following checked apps were not found and will be skipped:`n - $missingList`n`nContinue anyway?",
            'Missing Apps',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($skipConfirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    $placementMode = if ($chkAppend.Checked) { 'Append' } else { 'Replace' }

    if ($queue.Pins.Count -eq 0 -and $placementMode -eq 'Replace') {
        $emptyConfirm = [System.Windows.Forms.MessageBox]::Show(
            'No valid apps are checked. Applying with Replace mode will clear all pinned taskbar icons. Continue?',
            'Clear Taskbar Warning',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($emptyConfirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    $confirm = [System.Windows.Forms.MessageBox]::Show(
        "Explorer will now restart to apply $($queue.Pins.Count) taskbar pin(s) ($placementMode mode).`nContinue?",
        'Confirm Apply',
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    try {
        Set-TaskbarLayout -OrderedPins $queue.Pins -PlacementMode $placementMode
        [System.Windows.Forms.MessageBox]::Show(
            'Taskbar layout applied successfully.',
            'Done',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Failed to apply taskbar layout:`n$($_.Exception.Message)",
            'Apply Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
})
$form.Controls.Add($btnApply)

$form.Add_FormClosing({
    Save-CurrentState
})

[void]$form.ShowDialog()
$form.Dispose()
