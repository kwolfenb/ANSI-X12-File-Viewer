#Requires -Version 5.1
<#
.SYNOPSIS
    Creates a movable Desktop shortcut ("ANSI X12 Viewer") pointing to this folder
    and unblocks downloaded scripts. No administrator rights required.
.DESCRIPTION
    Run once after placing the ANSI X12 837P / 835 Viewer folder anywhere on your PC,
    OneDrive, or a shared network drive. The created .lnk shortcut stores the full
    path to Start-Viewer.ps1 so coworkers can move, copy, or pin the shortcut anywhere
    (Desktop, Taskbar, Start Menu, or another folder) and still launch the app cleanly.
.EXAMPLE
    .\Install-Shortcut.ps1
.EXAMPLE
    .\Install-Shortcut.ps1 -Quiet
#>
[CmdletBinding()]
param(
    [string]$ShortcutDir = '',
    [string]$ShortcutName = 'ANSI X12 Viewer',
    [switch]$Quiet,
    [switch]$NoLaunchPrompt
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$srcDir      = $PSScriptRoot
$appDir      = Split-Path -Parent $srcDir
$startScript = Join-Path $srcDir 'Start-Viewer.ps1'
$icoPath     = Join-Path $appDir 'assets\app.ico'

if (-not (Test-Path -LiteralPath $startScript)) {
    $errMsg = "Could not find src\Start-Viewer.ps1 in:`r`n$appDir`r`n`r`nPlease run Install-Shortcut.cmd from inside the application folder."
    if (-not $Quiet) {
        Add-Type -AssemblyName System.Windows.Forms
        [System.Windows.Forms.MessageBox]::Show(
            $errMsg,
            'ANSI X12 Viewer - Setup Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
    throw $errMsg
}

# 1. Remove Windows Mark-of-the-Web (Zone.Identifier) from downloaded scripts/assets
$unblockedCount = 0
$filesToUnblock = @(Get-ChildItem -LiteralPath $appDir -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { $_.Extension -in @('.ps1', '.cmd', '.ico', '.png') })
foreach ($f in $filesToUnblock) {
    try {
        Unblock-File -LiteralPath $f.FullName -ErrorAction SilentlyContinue
        $unblockedCount++
    } catch {
        # Best-effort: ignore read-only network shares where Zone.Identifier cannot be modified
    }
}

# 2. Resolve destination folder (defaults to user's Desktop — respects OneDrive Known Folder Move)
$wsh = New-Object -ComObject WScript.Shell
try {
    if ([string]::IsNullOrWhiteSpace($ShortcutDir)) {
        $ShortcutDir = [Environment]::GetFolderPath('Desktop')
        if ([string]::IsNullOrWhiteSpace($ShortcutDir)) {
            $ShortcutDir = [string]$wsh.SpecialFolders.Item('Desktop')
        }
    }
    if (-not (Test-Path -LiteralPath $ShortcutDir)) {
        [System.IO.Directory]::CreateDirectory($ShortcutDir) | Out-Null
    }

    $cleanName    = ($ShortcutName -replace '[\\/:*?"<>|]', '').Trim()
    if ([string]::IsNullOrWhiteSpace($cleanName)) { $cleanName = 'ANSI X12 Viewer' }
    $shortcutPath = Join-Path $ShortcutDir "$cleanName.lnk"

    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $psExe)) { $psExe = 'powershell.exe' }

    $psArgs = '-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $startScript
    $iconLoc = if (Test-Path -LiteralPath $icoPath) {
        "$icoPath,0"
    } else {
        "$env:SystemRoot\System32\shell32.dll,70"
    }

    $shortcut = $wsh.CreateShortcut($shortcutPath)
    $shortcut.TargetPath       = $psExe
    $shortcut.Arguments        = $psArgs
    $shortcut.WorkingDirectory = $appDir
    $shortcut.Description      = 'ANSI X12 837P / 835 File Viewer (Read-Only)'
    $shortcut.WindowStyle      = 7
    $shortcut.IconLocation     = $iconLoc
    $shortcut.Save()

    $result = [PSCustomObject]@{
        ShortcutPath     = $shortcutPath
        TargetPath       = $psExe
        Arguments        = $psArgs
        WorkingDirectory = $appDir
        IconLocation     = $iconLoc
        UnblockedCount   = $unblockedCount
    }

    if (-not $Quiet) {
        Add-Type -AssemblyName System.Windows.Forms
        [System.Windows.Forms.Application]::EnableVisualStyles()

        $bul = [string][char]0x2022
        $msgLines = @(
            "Shortcut created successfully:"
            "  $shortcutPath"
            ""
            "App folder:"
            "  $appDir"
            ""
            "Tips:"
            "  $bul You can move this shortcut anywhere, or right-click it to Pin to Taskbar / Start."
            "  $bul You can also drag and drop 837P / 835 files directly onto the icon."
            "  $bul If you ever move the app folder itself, just run Install-Shortcut.cmd again."
        )

        if ($NoLaunchPrompt) {
            [System.Windows.Forms.MessageBox]::Show(
                ($msgLines -join "`r`n"),
                'ANSI X12 Viewer - Shortcut Installed',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            ) | Out-Null
        } else {
            $msgLines += ""
            $msgLines += "Would you like to open ANSI X12 Viewer now?"
            $choice = [System.Windows.Forms.MessageBox]::Show(
                ($msgLines -join "`r`n"),
                'ANSI X12 Viewer - Shortcut Installed',
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
            if ($choice -eq [System.Windows.Forms.DialogResult]::Yes) {
                Start-Process -FilePath $psExe -ArgumentList $psArgs -WorkingDirectory $appDir -WindowStyle Hidden
            }
        }
    } else {
        return $result
    }
} finally {
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch { }
}
