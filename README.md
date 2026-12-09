# Windows 11 Taskbar Manager

A lightweight PowerShell utility (GUI + CLI) for managing pinned Windows 11 taskbar apps using `LayoutModification.xml`. Supports both traditional desktop executables (`.exe`) and modern Microsoft Store / MSIX / UWP apps (via `Get-StartApps`), with portable JSON configuration and automatic backups.

## Features

- **Desktop & Store/MSIX App Support**: Pin traditional `.exe` apps as well as modern Windows 11 Store/UWP apps (Windows Terminal, New Microsoft Teams, Calculator, Settings, etc.) using the built-in searchable **Add Store App...** picker.
- **Visual Ordering & Persistent State**: Reorder pins with **Move Up / Move Down** and persist custom apps, order, and checked state in `saved_apps.json` (backwards-compatible with v3 configs).
- **Replace or Append Mode**: Choose whether to replace all existing taskbar pins or append to the current taskbar.
- **Automatic Backups & Restore**: Backs up existing `LayoutModification.xml` and the `HKCU\...\Explorer\Taskband` registry key before applying changes, with one-click restore in the GUI or via `-Restore`.
- **Unattended CLI Mode**: Deploy a saved `saved_apps.json` layout silently via Intune, GPO, or logon scripts without launching the GUI.
- **No Administrator Privileges Required**: Operates strictly on the current user's profile (`%LOCALAPPDATA%` and `HKCU:\`), avoiding wrong-profile issues in split-token admin environments.

## Requirements

- Windows 11
- Windows PowerShell 5.1 or PowerShell 7+

## Usage

### Interactive GUI

Run the script with no arguments:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\TaskbarManager_v4.ps1
```

1. Check the apps you want pinned to the taskbar (items not found on the current machine are marked `[MISSING]`).
2. Click **Add .EXE...** to add a desktop executable, or **Add Store App...** to search and add any installed Store/MSIX/Start Menu app.
3. Use **Move Up** / **Move Down** to arrange the icon order, or **Remove** to delete custom apps.
4. Optionally check **Append to existing taskbar pins** if you do not want to replace existing pins.
5. Click **APPLY LAYOUT (Restarts Explorer)**.

### CLI / Silent Deployment

Configure your desired layout once in the GUI (which saves `saved_apps.json`), then deploy it silently on other machines:

```powershell
# Apply saved layout and restart Explorer
.\TaskbarManager_v4.ps1 -Apply

# Apply a shared config file in Append mode without restarting Explorer (e.g., logon script)
.\TaskbarManager_v4.ps1 -Apply -ConfigPath "\\server\share\taskbar.json" -Placement Append -NoRestart

# Restore the most recent LayoutModification.xml backup
.\TaskbarManager_v4.ps1 -Restore

# Restore a specific backup file
.\TaskbarManager_v4.ps1 -Restore -BackupFile "$env:APPDATA\TaskbarManagerShortcuts\Backups\LayoutModification_20261209_210000.xml"

# List all installed Start/Store apps and their AppUserModelIDs
.\TaskbarManager_v4.ps1 -ListStartApps
```

## Configuration Format (`saved_apps.json`)

The script saves its configuration alongside the script in `saved_apps.json`:

```json
{
  "Version": 4,
  "CustomApps": [
    {
      "Name": "VS Code",
      "Type": "Desktop",
      "Path": "C:\\Users\\user\\AppData\\Local\\Programs\\Microsoft VS Code\\Code.exe",
      "AppId": null
    },
    {
      "Name": "Calculator",
      "Type": "UWA",
      "Path": null,
      "AppId": "Microsoft.WindowsCalculator_8wekyb3d8bbwe!App"
    }
  ],
  "Order": [
    "File Explorer",
    "Google Chrome",
    "VS Code",
    "Windows Terminal",
    "Calculator"
  ],
  "Checked": [
    "File Explorer",
    "Google Chrome",
    "VS Code",
    "Windows Terminal",
    "Calculator"
  ]
}
```

> Legacy v3 `saved_apps.json` files (flat arrays of `{ Name, Path }`) are automatically imported.

## File Locations

- **Shortcuts**: `%APPDATA%\TaskbarManagerShortcuts\Links\`
- **Backups**: `%APPDATA%\TaskbarManagerShortcuts\Backups\`
- **Windows Layout File**: `%LOCALAPPDATA%\Microsoft\Windows\Shell\LayoutModification.xml`

## Notes

- Applying or restoring a layout clears the per-user taskbar cache (`Taskband` and taskbar entries under `CloudStore`) and restarts `explorer.exe` so Windows reloads `LayoutModification.xml`.
- If you run the script in a managed enterprise environment where Start/Taskbar layout is enforced by MDM/GPO policy, policy settings may override local `LayoutModification.xml` changes.
