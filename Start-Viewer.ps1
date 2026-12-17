#Requires -Version 5.1
<#
.SYNOPSIS
    Launches the ANSI X12 837P / 835 Viewer (WinForms) in STA mode.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + Windows Forms entry point.
    Automatically relaunches in -STA mode if started from an MTA shell.
    Optionally accepts one or more 837P / 835 file or folder paths to load immediately on startup.
.EXAMPLE
    .\Start-Viewer.ps1
.EXAMPLE
    .\Start-Viewer.ps1 -Files ".\test-files\deid\837P_G_test_DEID.clm"
#>
[CmdletBinding()]
param(
    [Parameter(ValueFromRemainingArguments = $true)]
    [AllowNull()]
    [AllowEmptyCollection()]
    [AllowEmptyString()]
    [string[]]$Files
)

# WinForms Drag-and-Drop and File Dialogs require Single-Threaded Apartment (STA) mode.
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne [System.Threading.ApartmentState]::STA) {
    $argList = @(
        '-NoProfile'
        '-STA'
        '-ExecutionPolicy', 'Bypass'
        '-File', ('"{0}"' -f $PSCommandPath)
    )
    if ($Files -and $Files.Count -gt 0) {
        foreach ($f in $Files) {
            if (-not [string]::IsNullOrWhiteSpace($f)) {
                $argList += ('"{0}"' -f $f)
            }
        }
    }
    Start-Process -FilePath 'powershell.exe' -ArgumentList $argList
    return
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

[System.Windows.Forms.Application]::EnableVisualStyles()
try {
    [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false)
} catch {
    # Ignore if a WinForms control was already created in this AppDomain
}

# Load core engine & UI modules in dependency order
$srcDir = Join-Path $PSScriptRoot 'src'
. (Join-Path $srcDir 'X12.Core.ps1')
. (Join-Path $srcDir 'X12.Cache.ps1')
. (Join-Path $srcDir 'X12.837P.ps1')
. (Join-Path $srcDir 'X12.835.ps1')
. (Join-Path $srcDir 'UI.Cms1500Form.ps1')
. (Join-Path $srcDir 'UI.EobForm.ps1')
. (Join-Path $srcDir 'UI.ViewsAndAsync.ps1')
. (Join-Path $srcDir 'UI.MainForm.ps1')

$form = New-X12ViewerForm

# If files were passed on the command line (or dropped onto Launch-Viewer.cmd), queue them for import after cache restore
if ($Files -and $Files.Count -gt 0) {
    $form.Tag.PendingInitialFiles = @($Files)
}

try {
    [System.Windows.Forms.Application]::Run($form)
} finally {
    if ($null -ne $form -and -not $form.IsDisposed) {
        $form.Dispose()
    }
}
