#Requires -Version 5.1
<#
.SYNOPSIS
    High-performance sorting, multi-core RunspacePool async import/restore,
    835 Check View, and 837P/835 File Views for the ANSI X12 Viewer.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + Windows Forms + built-in .NET Framework 4.x.
    Zero external modules, zero Add-Type C# compilation, zero closure traps.
#>

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

#region Fast .NET Typed Array Sorter (30x-50x faster than PowerShell Sort-Object)

$script:X12NumericSortCols = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($nc in @(
    'TotalCharge', 'TotalPaid', 'PatientResponsibility', 'TotalAdjustments',
    'ServiceLineCount', 'CheckAmount', 'SumClaimCharges', 'SumClaimPaid',
    'SumPatientResp', 'SumClaimAdj', 'SumPlb', 'PlbItemCount', 'ClaimCount',
    'LineCount', 'CheckCount', 'FileSize', 'CompressedBytes', 'WarningCount',
    'CheckIndex', 'ClaimIndex'
)) { [void]$script:X12NumericSortCols.Add($nc) }

function Sort-X12ObjectListFast {
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[object]]$List,
        [Parameter(Mandatory)]
        [string]$PropertyName,
        [bool]$Ascending = $true
    )

    $n = $List.Count
    if ($n -le 1) { return }

    [object[]]$items = $List.ToArray()
    $isNum = $script:X12NumericSortCols.Contains($PropertyName)

    if ($isNum) {
        [decimal[]]$keys = [decimal[]]::new($n)
        for ($i = 0; $i -lt $n; $i++) {
            $val = $items[$i].$PropertyName
            if ($null -ne $val) {
                $keys[$i] = [decimal]$val
            } else {
                $keys[$i] = [decimal]0
            }
        }
        [System.Array]::Sort([System.Array]$keys, [System.Array]$items)
    } else {
        [string[]]$keys = [string[]]::new($n)
        for ($i = 0; $i -lt $n; $i++) {
            $val = $items[$i].$PropertyName
            if ($null -ne $val) {
                $keys[$i] = [string]$val
            } else {
                $keys[$i] = ''
            }
        }
        [System.Array]::Sort([System.Array]$keys, [System.Array]$items, [System.StringComparer]::OrdinalIgnoreCase)
    }

    if (-not $Ascending) {
        [System.Array]::Reverse($items)
    }

    $List.Clear()
    $List.AddRange($items)
}

#endregion

#region Progress Bar & Background Multi-Core RunspacePool Import / Restore

function Show-X12ViewerProgressBar {
    param(
        [Parameter(Mandatory)]$Ctx,
        [string]$Message,
        [int]$Maximum = 100,
        [int]$Value = 0,
        [bool]$Marquee = $false,
        [bool]$AllowCancel = $true
    )
    if ($null -eq $Ctx.ProgressPanel) { return }
    $Ctx.ProgressLabel.Text = $Message
    $Ctx.BtnCancelWork.Visible = $AllowCancel
    $Ctx.BtnCancelWork.Enabled = $AllowCancel
    if ($Marquee) {
        $Ctx.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $Ctx.ProgressBar.MarqueeAnimationSpeed = 25
    } else {
        $Ctx.ProgressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        $Ctx.ProgressBar.Minimum = 0
        $Ctx.ProgressBar.Maximum = [Math]::Max(1, $Maximum)
        $Ctx.ProgressBar.Value   = [Math]::Min($Ctx.ProgressBar.Maximum, [Math]::Max(0, $Value))
    }
    $Ctx.ProgressPanel.Visible = $true
}

function Hide-X12ViewerProgressBar {
    param([Parameter(Mandatory)]$Ctx)
    if ($null -eq $Ctx.ProgressPanel) { return }
    $Ctx.ProgressPanel.Visible = $false
}

function Dispose-X12BackgroundJobs {
    param([Parameter(Mandatory)]$Ctx)
    if ($null -eq $Ctx -or $null -eq $Ctx.State) { return }
    $ij = $Ctx.State.AsyncImportJob
    if ($null -ne $ij) {
        $Ctx.State.AsyncImportJob = $null
        $ij.Canceled = $true
        foreach ($t in @($ij.Tasks)) {
            if ($null -eq $t) { continue }
            try { $t.PS.Stop() } catch { }
            try { $t.PS.Dispose() } catch { }
        }
        try { $ij.Pool.Close(); $ij.Pool.Dispose() } catch { }
    }
    $rj = $Ctx.State.AsyncRestoreJob
    if ($null -ne $rj) {
        $Ctx.State.AsyncRestoreJob = $null
        try { $rj.PS.Stop() } catch { }
        try { $rj.PS.Dispose() } catch { }
    }
}

function Stop-X12BackgroundImport {
    param([Parameter(Mandatory)]$Ctx)
    $job = $Ctx.State.AsyncImportJob
    if ($null -eq $job) { return }
    $job.Canceled = $true
    if ($null -ne $Ctx.BtnCancelWork) { $Ctx.BtnCancelWork.Enabled = $false }
    if ($null -ne $Ctx.ProgressLabel) { $Ctx.ProgressLabel.Text = 'Canceling remaining files...' }
    $Ctx.StatusLabel.Text = 'Canceling file import...'
}

function Start-X12BackgroundImport {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][string[]]$FilesToLoad,
        [switch]$QuietDialogs
    )

    if ($null -ne $Ctx.State.AsyncImportJob) {
        $Ctx.StatusLabel.Text = 'An import is already in progress. Please wait or click Cancel.'
        return
    }

    $srcDir = $PSScriptRoot
    $corePath  = Join-Path $srcDir 'X12.Core.ps1'
    $cachePath = Join-Path $srcDir 'X12.Cache.ps1'
    $p837Path  = Join-Path $srcDir 'X12.837P.ps1'
    $p835Path  = Join-Path $srcDir 'X12.835.ps1'

    $cores       = [Environment]::ProcessorCount
    $workerCount = [Math]::Min(4, [Math]::Max(2, ($cores - 1)))
    $workerCount = [Math]::Min($workerCount, $FilesToLoad.Length)
    if ($workerCount -lt 1) { $workerCount = 1 }

    $pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, $workerCount)
    $pool.ApartmentState = [System.Threading.ApartmentState]::MTA
    $pool.Open()

    $workerScript = {
        param(
            [string]$FilePath,
            [string]$CacheRoot,
            [string]$CoreScript,
            [string]$CacheScript,
            [string]$P837Script,
            [string]$P835Script
        )
        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        if (-not (Get-Command -Name 'Read-X12File' -ErrorAction SilentlyContinue)) {
            . $CoreScript
            . $CacheScript
            . $P837Script
            . $P835Script
        }

        $fn = [System.IO.Path]::GetFileName($FilePath)
        try {
            $x12      = Read-X12File -Path $FilePath
            $typeInfo = Get-X12FileTypeInfo -Segments $x12.Segments -Delimiters $x12.Delimiters

            if ($typeInfo.FileType -eq '837P') {
                $indexed = ConvertFrom-X12837PIndex -X12File $x12
                $entry   = Save-X12ParsedFilePayloads -IndexedResult $indexed -Segments $x12.Segments -CacheRoot $CacheRoot
                return [PSCustomObject]@{
                    Status          = 'OK'
                    FileName        = $fn
                    FileType        = '837P'
                    IndexedResult   = $indexed
                    Segments        = $x12.Segments
                    ManifestEntry   = $entry
                    Message         = ''
                }
            } elseif ($typeInfo.FileType -eq '835') {
                $indexed = ConvertFrom-X12835Index -X12File $x12
                $entry   = Save-X12ParsedFilePayloads -IndexedResult $indexed -Segments $x12.Segments -CacheRoot $CacheRoot
                return [PSCustomObject]@{
                    Status          = 'OK'
                    FileName        = $fn
                    FileType        = '835'
                    IndexedResult   = $indexed
                    Segments        = $x12.Segments
                    ManifestEntry   = $entry
                    Message         = ''
                }
            } else {
                return [PSCustomObject]@{
                    Status          = 'SKIP'
                    FileName        = $fn
                    FileType        = $typeInfo.FileType
                    IndexedResult   = $null
                    Segments        = $null
                    ManifestEntry   = $null
                    Message         = "$fn : detected $($typeInfo.FileType) (only 837P and 835 files are supported)"
                }
            }
        } catch {
            return [PSCustomObject]@{
                Status          = 'ERROR'
                FileName        = $fn
                FileType        = 'ERROR'
                IndexedResult   = $null
                Segments        = $null
                ManifestEntry   = $null
                Message         = "$fn : $($_.Exception.Message)"
            }
        }
    }

    $tasks = [System.Collections.Generic.List[object]]::new()
    foreach ($fp in $FilesToLoad) {
        $ps = [powershell]::Create()
        $ps.RunspacePool = $pool
        [void]$ps.AddScript($workerScript)
        [void]$ps.AddArgument($fp)
        [void]$ps.AddArgument($Ctx.State.CacheRoot)
        [void]$ps.AddArgument($corePath)
        [void]$ps.AddArgument($cachePath)
        [void]$ps.AddArgument($p837Path)
        [void]$ps.AddArgument($p835Path)
        $handle = $ps.BeginInvoke()
        $tasks.Add([PSCustomObject]@{
            FilePath = $fp
            FileName = [System.IO.Path]::GetFileName($fp)
            PS       = $ps
            Handle   = $handle
            Done     = $false
        })
    }

    $Ctx.State.AsyncImportJob = [PSCustomObject]@{
        Pool            = $pool
        Tasks           = $tasks
        TotalCount      = $FilesToLoad.Length
        CompletedCount  = 0
        AddedCount      = 0
        Added837Count   = 0
        Added835Count   = 0
        ManifestEntries = [System.Collections.Generic.List[object]]::new()
        SkippedMsgs     = [System.Collections.Generic.List[string]]::new()
        Stopwatch       = [System.Diagnostics.Stopwatch]::StartNew()
        QuietDialogs    = [bool]$QuietDialogs
        Canceled        = $false
        WorkerCount     = $workerCount
    }

    Show-X12ViewerProgressBar -Ctx $Ctx -Message ("Indexing {0} file(s) across {1} worker threads..." -f $FilesToLoad.Length, $workerCount) -Maximum $FilesToLoad.Length -Value 0 -Marquee:$false -AllowCancel:$true
    $Ctx.StatusLabel.Text = "Indexing $($FilesToLoad.Length) file(s) in background..."
    $Ctx.ImportPollTimer.Start()
}

function Step-X12BackgroundImport {
    param([Parameter(Mandatory)]$Ctx)

    $job = $Ctx.State.AsyncImportJob
    if ($null -eq $job) {
        $Ctx.ImportPollTimer.Stop()
        return
    }

    $anyFinishedNow = $false
    $lastFileName   = ''

    foreach ($t in $job.Tasks) {
        if ($t.Done) { continue }
        if ($job.Canceled) {
            try { $t.PS.Stop() } catch { }
            try { $t.PS.Dispose() } catch { }
            $t.Done = $true
            $job.CompletedCount++
            $anyFinishedNow = $true
            continue
        }
        if ($t.Handle.IsCompleted) {
            $t.Done = $true
            $job.CompletedCount++
            $anyFinishedNow = $true
            $lastFileName = $t.FileName
            try {
                $resList = $t.PS.EndInvoke($t.Handle)
                $res = if ($null -ne $resList -and $resList.Count -gt 0) { $resList[0] } else { $null }
                if ($null -eq $res) {
                    $errTxt = if ($t.PS.Streams.Error.Count -gt 0) { ($t.PS.Streams.Error | ForEach-Object { $_.ToString() }) -join '; ' } else { 'No output returned' }
                    $job.SkippedMsgs.Add("$($t.FileName) : $errTxt")
                } elseif ($res.Status -eq 'OK') {
                    $job.ManifestEntries.Add($res.ManifestEntry)
                    $cb = [int64](Get-SafeProp $res.ManifestEntry 'CompressedBytes' 0)
                    $added = Add-X12IndexedResultToSession -Session $Ctx.State.Session -IndexedResult $res.IndexedResult -Segments $res.Segments -CompressedBytes $cb
                    if ($added) {
                        $job.AddedCount++
                        if ($res.FileType -eq '835') { $job.Added835Count++ } else { $job.Added837Count++ }
                    }
                } else {
                    $job.SkippedMsgs.Add($res.Message)
                }
            } catch {
                $job.SkippedMsgs.Add("$($t.FileName) : $($_.Exception.Message)")
            } finally {
                try { $t.PS.Dispose() } catch { }
            }
        }
    }

    if ($anyFinishedNow) {
        $msg = if ($job.Canceled) {
            "Canceled ($($job.CompletedCount) / $($job.TotalCount))..."
        } else {
            "Processed $($job.CompletedCount) of $($job.TotalCount) file(s)... ($lastFileName)"
        }
        Show-X12ViewerProgressBar -Ctx $Ctx -Message $msg -Maximum $job.TotalCount -Value $job.CompletedCount -Marquee:$false -AllowCancel:(-not $job.Canceled)
    }

    if ($job.CompletedCount -ge $job.TotalCount) {
        $Ctx.ImportPollTimer.Stop()
        $job.Stopwatch.Stop()
        try { $job.Pool.Close(); $job.Pool.Dispose() } catch { }
        $Ctx.State.AsyncImportJob = $null
        Hide-X12ViewerProgressBar -Ctx $Ctx

        if ($job.ManifestEntries.Count -gt 0) {
            Register-X12ManifestEntries -Entries $job.ManifestEntries.ToArray() -CacheRoot $Ctx.State.CacheRoot
        }

        Invoke-X12ViewerRefreshDropdowns -Ctx $Ctx
        Invoke-X12ViewerRefreshDropdowns835 -Ctx $Ctx
        Invoke-X12ViewerApplyFilters -Ctx $Ctx
        Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
        Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
        Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx

        if ($null -ne $Ctx.TabControl) {
            if ($job.Added835Count -gt 0 -and $job.Added837Count -eq 0) {
                $Ctx.TabControl.SelectedTab = $Ctx.Tab835
            } elseif ($job.Added837Count -gt 0 -and $job.Added835Count -eq 0) {
                $Ctx.TabControl.SelectedTab = $Ctx.Tab837P
            }
        }
        Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx

        $state = $Ctx.State
        $prefix = if ($job.Canceled) { 'Import canceled. ' } else { '' }
        $msg = ("{0}Loaded {1} new file(s) in {2:N1} sec ({3} threads). Session: {4} file(s) ({5:N0} 837P claims, {6:N0} 835 invoices / {7} checks)." -f `
            $prefix, $job.AddedCount, $job.Stopwatch.Elapsed.TotalSeconds, $job.WorkerCount, `
            $state.Session.LoadedFiles.Count, $state.Session.Claims837P.Count, `
            $state.Session.Claims835.Count, $state.Session.Checks835.Count)
        if ($job.SkippedMsgs.Count -gt 0) {
            $msg += " ($($job.SkippedMsgs.Count) skipped)"
            if (-not $job.QuietDialogs) {
                [System.Windows.Forms.MessageBox]::Show(
                    "Some files were skipped:`r`n`r`n" + ($job.SkippedMsgs -join "`r`n"),
                    'Files Skipped',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                ) | Out-Null
            }
        }
        $Ctx.StatusLabel.Text = $msg
    }
}

function Start-X12BackgroundRestore {
    param([Parameter(Mandatory)]$Ctx)

    $manifest = Get-X12CacheManifest -CacheRoot $Ctx.State.CacheRoot
    $entries  = @($manifest.Files | Where-Object { $null -ne $_ })
    if ($entries.Count -eq 0) {
        $Ctx.State.Session = New-X12SessionStore -CacheRoot $Ctx.State.CacheRoot
        Invoke-X12ViewerRefreshDropdowns -Ctx $Ctx
        Invoke-X12ViewerRefreshDropdowns835 -Ctx $Ctx
        Invoke-X12ViewerApplyFilters -Ctx $Ctx
        Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
        Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
        Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx
        if ($Ctx.PendingInitialFiles -and @($Ctx.PendingInitialFiles).Count -gt 0) {
            $pending = @($Ctx.PendingInitialFiles)
            $Ctx.PendingInitialFiles = @()
            Invoke-X12ViewerImportFiles -Ctx $Ctx -InputPaths $pending
        } else {
            $Ctx.StatusLabel.Text = 'Ready. Drag & drop 837P or 835 files anywhere on this window to begin.'
        }
        return
    }

    $srcDir    = $PSScriptRoot
    $corePath  = Join-Path $srcDir 'X12.Core.ps1'
    $cachePath = Join-Path $srcDir 'X12.Cache.ps1'

    $ps = [powershell]::Create()
    $restoreScript = {
        param([string]$CacheRoot, [string]$CoreScript, [string]$CacheScript)
        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'
        . $CoreScript
        . $CacheScript
        return (Restore-X12SessionFromCache -CacheRoot $CacheRoot)
    }
    [void]$ps.AddScript($restoreScript)
    [void]$ps.AddArgument($Ctx.State.CacheRoot)
    [void]$ps.AddArgument($corePath)
    [void]$ps.AddArgument($cachePath)
    $handle = $ps.BeginInvoke()

    $Ctx.State.AsyncRestoreJob = [PSCustomObject]@{
        PS        = $ps
        Handle    = $handle
        FileCount = $entries.Count
        Stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    }

    Show-X12ViewerProgressBar -Ctx $Ctx -Message "Restoring $($entries.Count) cached file(s)..." -Marquee:$true -AllowCancel:$false
    $Ctx.StatusLabel.Text = "Restoring $($entries.Count) file(s) from local cache..."
    $Ctx.RestorePollTimer.Start()
}

function Step-X12BackgroundRestore {
    param([Parameter(Mandatory)]$Ctx)

    $job = $Ctx.State.AsyncRestoreJob
    if ($null -eq $job) {
        $Ctx.RestorePollTimer.Stop()
        return
    }
    if (-not $job.Handle.IsCompleted) { return }

    $Ctx.RestorePollTimer.Stop()
    $job.Stopwatch.Stop()
    $Ctx.State.AsyncRestoreJob = $null
    Hide-X12ViewerProgressBar -Ctx $Ctx

    try {
        $resList = $job.PS.EndInvoke($job.Handle)
        if ($null -ne $resList -and $resList.Count -gt 0 -and $null -ne $resList[0]) {
            $Ctx.State.Session = $resList[0]
        } else {
            $Ctx.State.Session = New-X12SessionStore -CacheRoot $Ctx.State.CacheRoot
        }
    } catch {
        $Ctx.State.Session = New-X12SessionStore -CacheRoot $Ctx.State.CacheRoot
        $Ctx.StatusLabel.Text = "Cache restore warning: $($_.Exception.Message)"
    } finally {
        try { $job.PS.Dispose() } catch { }
    }

    Invoke-X12ViewerRefreshDropdowns -Ctx $Ctx
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $Ctx
    Invoke-X12ViewerApplyFilters -Ctx $Ctx
    Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
    Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
    Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
    Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
    Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx

    if ($Ctx.PendingInitialFiles -and @($Ctx.PendingInitialFiles).Count -gt 0) {
        $pending = @($Ctx.PendingInitialFiles)
        $Ctx.PendingInitialFiles = @()
        Invoke-X12ViewerImportFiles -Ctx $Ctx -InputPaths $pending
    } elseif ($Ctx.State.Session.LoadedFiles.Count -gt 0) {
        if ($Ctx.State.Session.Claims835.Count -gt 0 -and $Ctx.State.Session.Claims837P.Count -eq 0) {
            $Ctx.TabControl.SelectedTab = $Ctx.Tab835
        }
        Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx
        $Ctx.StatusLabel.Text = ("Restored {0} file(s) ({1:N0} 837P claims, {2:N0} 835 invoices / {3} checks) from local cache in {4} ms." -f `
            $Ctx.State.Session.LoadedFiles.Count, $Ctx.State.Session.Claims837P.Count, `
            $Ctx.State.Session.Claims835.Count, $Ctx.State.Session.Checks835.Count, $job.Stopwatch.ElapsedMilliseconds)
    } else {
        $Ctx.StatusLabel.Text = 'Ready. Drag & drop 837P or 835 files anywhere on this window to begin.'
    }
}

#endregion

#region Segmented View Switcher Styling Helper

function Update-X12ViewSwitcherButtons {
    param(
        [Parameter(Mandatory)][hashtable]$ButtonMap,
        [Parameter(Mandatory)][string]$ActiveKey,
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold
    )

    $actBg = [System.Drawing.Color]::FromArgb(37, 99, 235)   # Blue 600
    $actFg = [System.Drawing.Color]::White
    $inBg  = [System.Drawing.Color]::White
    $inFg  = [System.Drawing.Color]::FromArgb(51, 65, 85)    # Slate 700
    $inBdr = [System.Drawing.Color]::FromArgb(203, 213, 225) # Slate 300

    foreach ($k in $ButtonMap.Keys) {
        $btn = $ButtonMap[$k]
        if ($null -eq $btn) { continue }
        if ($k -eq $ActiveKey) {
            $btn.BackColor = $actBg
            $btn.ForeColor = $actFg
            $btn.Font      = $FontBold
            $btn.FlatAppearance.BorderColor = $actBg
        } else {
            $btn.BackColor = $inBg
            $btn.ForeColor = $inFg
            $btn.Font      = $FontRegular
            $btn.FlatAppearance.BorderColor = $inBdr
        }
    }
}

#endregion

#region 835 CHECK VIEW (Check Grid + Rich Check Summary & Full Check-Level PLBs)

function New-X12ViewerCheckView835 {
    param(
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSection,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSmall,
        [Parameter(Mandatory)][System.Drawing.Font]$FontMono
    )

    $clrPageBg   = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $clrBorder   = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $clrPayerBg  = [System.Drawing.Color]::FromArgb(239, 246, 255)
    $clrPayerFg  = [System.Drawing.Color]::FromArgb(30, 58, 138)
    $clrSecFg    = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $clrCardHdr  = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $clrSlate800 = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $clrAccent   = [System.Drawing.Color]::FromArgb(37, 99, 235)

    $split = [System.Windows.Forms.SplitContainer]::new()
    $split.Size = [System.Drawing.Size]::new(1360, 640)
    $split.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $split.SplitterWidth = 6
    $split.Panel1MinSize = 150
    $split.Panel2MinSize = 180
    $split.SplitterDistance = 270
    $split.Dock = [System.Windows.Forms.DockStyle]::Fill
    $split.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $split.Visible = $false

    # Top: Checks Grid
    $dgv = [System.Windows.Forms.DataGridView]::new()
    $dgv.Dock = [System.Windows.Forms.DockStyle]::Fill
    $dgv.ReadOnly = $true
    $dgv.AllowUserToAddRows = $false
    $dgv.AllowUserToDeleteRows = $false
    $dgv.AllowUserToResizeRows = $false
    $dgv.AllowDrop = $true
    $dgv.MultiSelect = $false
    $dgv.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgv.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::Disable
    $dgv.RowHeadersVisible = $false
    $dgv.BackgroundColor = [System.Drawing.Color]::White
    $dgv.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $dgv.GridColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = $clrPageBg
    $dgv.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgv.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $dgv.ColumnHeadersHeight = 30
    $dgv.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgv.EnableHeadersVisualStyles = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor = $clrCardHdr
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor = $clrSlate800
    $dgv.ColumnHeadersDefaultCellStyle.Font = $FontBold
    $dgv.RowTemplate.Height = 25
    Enable-DoubleBuffer -Control $dgv

    $cols = @(
        @{ Name = 'TraceNumber';      Header = 'Check #';     Width = 126; Align = 'Left'   },
        @{ Name = 'PaymentDate';      Header = 'Paid Date';   Width = 88;  Align = 'Left'   },
        @{ Name = 'PaymentMethod';    Header = 'Method';      Width = 64;  Align = 'Center' },
        @{ Name = 'PayerName';        Header = 'Payer';       Width = 200; Align = 'Left'   },
        @{ Name = 'PayerId';          Header = 'Payer ID';    Width = 92;  Align = 'Left'   },
        @{ Name = 'PayeeName';        Header = 'Payee';       Width = 175; Align = 'Left'   },
        @{ Name = 'ClaimCount';       Header = 'Invoices';    Width = 68;  Align = 'Right'  },
        @{ Name = 'ServiceLineCount'; Header = 'Lines';       Width = 56;  Align = 'Right'  },
        @{ Name = 'SumClaimCharges';  Header = 'Billed';      Width = 96;  Align = 'Right'  },
        @{ Name = 'SumClaimPaid';     Header = 'Claims Paid'; Width = 98;  Align = 'Right'  },
        @{ Name = 'SumClaimAdj';      Header = 'Adjusted';    Width = 94;  Align = 'Right'  },
        @{ Name = 'PlbItemCount';     Header = 'PLBs';        Width = 54;  Align = 'Right'  },
        @{ Name = 'SumPlb';           Header = 'PLB Net';     Width = 96;  Align = 'Right'  },
        @{ Name = 'CheckAmount';      Header = 'Check Total'; Width = 100; Align = 'Right'  },
        @{ Name = 'BalanceStatus';    Header = 'Balance';     Width = 82;  Align = 'Center' },
        @{ Name = 'FileName';         Header = 'Source File'; Width = 160; Align = 'Left'   }
    )
    foreach ($cd in $cols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $cd.Name
        $col.HeaderText = $cd.Header
        $col.Tag = $cd.Header
        $col.Width = $cd.Width
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::Programmatic
        switch ($cd.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgv.Columns.Add($col)
    }
    $split.Panel1.Controls.Add($dgv)

    # Bottom: Check Summary + Full Check-Level PLB Panel
    $pnlHost = [System.Windows.Forms.Panel]::new()
    $pnlHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlHost.BackColor = [System.Drawing.Color]::White

    $pnlBar = [System.Windows.Forms.Panel]::new()
    $pnlBar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlBar.Height = 36
    $pnlBar.BackColor = $clrCardHdr
    $pnlBar.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlBar.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblTitle = [System.Windows.Forms.Label]::new()
    $lblTitle.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblTitle.Font = $FontBold
    $lblTitle.ForeColor = $clrSlate800
    $lblTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblTitle.AutoEllipsis = $true
    $lblTitle.Text = 'Select a check above to view payment summary and check-level PLB adjustments'

    $flpBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpBtns.AutoSize = $true
    $flpBtns.WrapContents = $false
    $flpBtns.BackColor = $clrCardHdr

    $btnViewInvoices = [System.Windows.Forms.Button]::new()
    $btnViewInvoices.Text = 'View Invoices on This Check'
    $btnViewInvoices.Size = [System.Drawing.Size]::new(186, 25)
    $btnViewInvoices.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnViewInvoices.BackColor = $clrAccent
    $btnViewInvoices.ForeColor = [System.Drawing.Color]::White
    $btnViewInvoices.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnViewInvoices.FlatAppearance.BorderSize = 0
    $btnViewInvoices.Font = $FontBold
    $btnViewInvoices.Enabled = $false

    $btnChkDetails = [System.Windows.Forms.Button]::new()
    $btnChkDetails.Text = 'Check Summary'
    $btnChkDetails.Size = [System.Drawing.Size]::new(108, 25)
    $btnChkDetails.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnChkDetails.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnChkDetails.FlatAppearance.BorderSize = 1

    $btnChkX12 = [System.Windows.Forms.Button]::new()
    $btnChkX12.Text = 'ANSI X12'
    $btnChkX12.Size = [System.Drawing.Size]::new(82, 25)
    $btnChkX12.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnChkX12.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnChkX12.FlatAppearance.BorderSize = 1

    Update-X12ViewerModeButtons -BtnDetails $btnChkDetails -BtnX12 $btnChkX12 -Mode 'Details' -FontRegular $FontRegular -FontBold $FontBold

    $flpBtns.Controls.AddRange(@($btnViewInvoices, $btnChkDetails, $btnChkX12))
    $pnlBar.Controls.Add($lblTitle)
    $pnlBar.Controls.Add($flpBtns)

    # Scrollable Check Details stack
    $pnlScroll = [System.Windows.Forms.Panel]::new()
    $pnlScroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScroll.AutoScroll = $true
    $pnlScroll.BackColor = $clrPageBg
    $pnlScroll.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    Enable-DoubleBuffer -Control $pnlScroll

    $lblEmpty = [System.Windows.Forms.Label]::new()
    $lblEmpty.Text = 'Select a check above to inspect payer/payee info, check math, and all check-level PLB adjustments.'
    $lblEmpty.Font = $FontRegular
    $lblEmpty.ForeColor = $clrSecFg
    $lblEmpty.AutoSize = $true
    $lblEmpty.Location = [System.Drawing.Point]::new(14, 14)

    $tlpStack = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpStack.ColumnCount = 1
    [void]$tlpStack.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpStack.RowCount = 2
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpStack.AutoSize = $true
    $tlpStack.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpStack.Location = [System.Drawing.Point]::new(10, 8)
    $tlpStack.BackColor = $clrPageBg
    $tlpStack.Visible = $false
    Enable-DoubleBuffer -Control $tlpStack

    # Card 1: Check Summary Card
    $cardSumWrap = [System.Windows.Forms.Panel]::new()
    $cardSumWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardSumWrap.AutoSize = $true
    $cardSumWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardSumWrap.BackColor = $clrBorder
    $cardSumWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardSumWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

    $tlpCard = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCard.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpCard.ColumnCount = 1
    [void]$tlpCard.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpCard.RowCount = 3
    for ($ri = 0; $ri -lt 3; $ri++) { [void]$tlpCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize)) }
    $tlpCard.AutoSize = $true
    $tlpCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCard.BackColor = [System.Drawing.Color]::White

    # Row 0: Payer & Payee Banner
    $pnlPayStrip = [System.Windows.Forms.TableLayoutPanel]::new()
    $pnlPayStrip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPayStrip.ColumnCount = 1
    [void]$pnlPayStrip.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $pnlPayStrip.RowCount = 2
    [void]$pnlPayStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlPayStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $pnlPayStrip.AutoSize = $true
    $pnlPayStrip.BackColor = $clrPayerBg
    $pnlPayStrip.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlPayStrip.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblPayerLine = [System.Windows.Forms.Label]::new()
    $lblPayerLine.Font = $FontBold
    $lblPayerLine.ForeColor = $clrPayerFg
    $lblPayerLine.AutoSize = $true
    $lblPayerLine.Dock = [System.Windows.Forms.DockStyle]::Fill

    $lblPayeeLine = [System.Windows.Forms.Label]::new()
    $lblPayeeLine.Font = $FontSmall
    $lblPayeeLine.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblPayeeLine.AutoSize = $true
    $lblPayeeLine.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPayeeLine.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $pnlPayStrip.Controls.Add($lblPayerLine, 0, 0)
    $pnlPayStrip.Controls.Add($lblPayeeLine, 0, 1)
    $tlpCard.Controls.Add($pnlPayStrip, 0, 0)

    # Row 1: 3-Column Check Summary
    $tlp3 = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp3.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlp3.ColumnCount = 3
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 34.0))
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 32.0))
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 34.0))
    $tlp3.RowCount = 1
    [void]$tlp3.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlp3.AutoSize = $true
    $tlp3.BackColor = [System.Drawing.Color]::White
    $tlp3.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 8)
    $tlp3.Margin = [System.Windows.Forms.Padding]::new(0)

    $cols3 = @()
    $secTitles = @('PAYMENT & DATES', 'VOLUME & CONTACTS', 'CHECK TOTALS & BALANCE')
    for ($ci = 0; $ci -lt 3; $ci++) {
        $ct = [System.Windows.Forms.TableLayoutPanel]::new()
        $ct.Dock = [System.Windows.Forms.DockStyle]::Fill
        $ct.ColumnCount = 2
        [void]$ct.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
        [void]$ct.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
        $ct.RowCount = 1
        [void]$ct.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
        $ct.AutoSize = $true
        $ct.BackColor = [System.Drawing.Color]::White
        $ct.Margin = [System.Windows.Forms.Padding]::new(0, 0, $(if ($ci -lt 2) { 12 } else { 0 }), 0)

        $lSec = [System.Windows.Forms.Label]::new()
        $lSec.Text = $secTitles[$ci]
        $lSec.Font = $FontSection
        $lSec.ForeColor = $clrSecFg
        $lSec.AutoSize = $true
        $lSec.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
        $ct.Controls.Add($lSec, 0, 0)
        $ct.SetColumnSpan($lSec, 2)
        $tlp3.Controls.Add($ct, $ci, 0)
        $cols3 += $ct
    }

    $kvCheckNo  = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Check #:'     -KeyFont $FontBold -ValFont $FontBold
    $kvMethod   = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Method:'      -KeyFont $FontBold -ValFont $FontRegular
    $kvHandling = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Handling:'    -KeyFont $FontBold -ValFont $FontRegular
    $kvPaidDate = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Paid Date:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvProdDate = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Prod Date:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvOrigCo   = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Orig Co ID:'  -KeyFont $FontBold -ValFont $FontRegular

    $kvCounts   = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Payments:'    -KeyFont $FontBold -ValFont $FontRegular
    $kvRevs     = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Reversals:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvPlbSum   = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'PLB Codes:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvContact  = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Payer Info:'  -KeyFont $FontBold -ValFont $FontSmall
    $kvSrcFile  = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Source File:' -KeyFont $FontBold -ValFont $FontSmall

    $kvBilled   = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Total Billed:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvClmPaid  = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Invoices Paid:'  -KeyFont $FontBold -ValFont $FontRegular
    $kvPatResp  = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Patient Resp:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvAdj      = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Total Adjusted:' -KeyFont $FontBold -ValFont $FontRegular
    $kvPlbNet   = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'PLB Net:'        -KeyFont $FontBold -ValFont $FontRegular
    $kvChkTotal = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Check Total:'    -KeyFont $FontBold -ValFont $FontBold

    $tlpCard.Controls.Add($tlp3, 0, 1)

    # Row 2: Reconciliation Math Strip
    $pnlMath = [System.Windows.Forms.Panel]::new()
    $pnlMath.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlMath.AutoSize = $true
    $pnlMath.BackColor = [System.Drawing.Color]::FromArgb(240, 253, 244)
    $pnlMath.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlMath.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblMath = [System.Windows.Forms.Label]::new()
    $lblMath.Font = $FontBold
    $lblMath.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
    $lblMath.AutoSize = $true
    $lblMath.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlMath.Controls.Add($lblMath)
    $tlpCard.Controls.Add($pnlMath, 0, 2)

    $cardSumWrap.Controls.Add($tlpCard)
    $tlpStack.Controls.Add($cardSumWrap, 0, 0)

    # Card 2: Full Check-Level PLB Adjustments
    $cardPlbWrap = [System.Windows.Forms.Panel]::new()
    $cardPlbWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardPlbWrap.AutoSize = $true
    $cardPlbWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardPlbWrap.BackColor = $clrBorder
    $cardPlbWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardPlbWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 6)

    $pnlPlbInner = [System.Windows.Forms.Panel]::new()
    $pnlPlbInner.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPlbInner.AutoSize = $true
    $pnlPlbInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlPlbInner.BackColor = [System.Drawing.Color]::White

    $pnlPlbHdr = [System.Windows.Forms.Panel]::new()
    $pnlPlbHdr.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPlbHdr.Height = 28
    $pnlPlbHdr.BackColor = $clrCardHdr
    $pnlPlbHdr.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblPlbHdr = [System.Windows.Forms.Label]::new()
    $lblPlbHdr.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPlbHdr.Font = $FontBold
    $lblPlbHdr.ForeColor = $clrSlate800
    $lblPlbHdr.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblPlbHdr.Text = 'Check-Level Provider Adjustments (PLB)'
    $pnlPlbHdr.Controls.Add($lblPlbHdr)

    $lblNoPlb = [System.Windows.Forms.Label]::new()
    $lblNoPlb.Text = 'No check-level PLB adjustments were reported on this check.'
    $lblNoPlb.Font = $FontRegular
    $lblNoPlb.ForeColor = $clrSecFg
    $lblNoPlb.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblNoPlb.Height = 32
    $lblNoPlb.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 4)
    $lblNoPlb.Visible = $false

    $dgvPlb = New-X12ViewerDetailGrid -FontRegular $FontRegular -FontBold $FontBold
    $dgvPlb.Height = 140
    $plbCols = @(
        @{ Name = 'ProviderId';  Header = 'Provider ID';         Width = 115; Align = 'Left';   Fill = $false },
        @{ Name = 'FiscalDate';  Header = 'Fiscal Date';         Width = 92;  Align = 'Left';   Fill = $false },
        @{ Name = 'Reason';      Header = 'Reason';              Width = 64;  Align = 'Center'; Fill = $false },
        @{ Name = 'Description'; Header = 'Description';         Width = 220; Align = 'Left';   Fill = $true  },
        @{ Name = 'ReferenceId'; Header = 'Reference / Invoice'; Width = 170; Align = 'Left';   Fill = $false },
        @{ Name = 'Amount';      Header = 'PLB Amt (+ Deducts)'; Width = 128; Align = 'Right';  Fill = $false }
    )
    foreach ($pc in $plbCols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $pc.Name
        $col.HeaderText = $pc.Header
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
        if ($pc.Fill) {
            $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
            $col.MinimumWidth = $pc.Width
        } else {
            $col.Width = $pc.Width
        }
        switch ($pc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgvPlb.Columns.Add($col)
    }

    $pnlPlbInner.Controls.Add($dgvPlb)
    $pnlPlbInner.Controls.Add($lblNoPlb)
    $pnlPlbInner.Controls.Add($pnlPlbHdr)
    $cardPlbWrap.Controls.Add($pnlPlbInner)
    $tlpStack.Controls.Add($cardPlbWrap, 0, 1)

    $pnlScroll.Controls.Add($tlpStack)
    $pnlScroll.Controls.Add($lblEmpty)

    $rtbX12 = [System.Windows.Forms.RichTextBox]::new()
    $rtbX12.Dock = [System.Windows.Forms.DockStyle]::Fill
    $rtbX12.ReadOnly = $true
    $rtbX12.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $rtbX12.BackColor = [System.Drawing.Color]::White
    $rtbX12.Font = $FontMono
    $rtbX12.WordWrap = $false
    $rtbX12.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
    $rtbX12.Visible = $false

    $pnlHost.Controls.Add($pnlScroll)
    $pnlHost.Controls.Add($rtbX12)
    $pnlHost.Controls.Add($pnlBar)
    $split.Panel2.Controls.Add($pnlHost)

    return [PSCustomObject]@{
        Split           = $split
        Grid            = $dgv
        TitleLabel      = $lblTitle
        BtnViewInvoices = $btnViewInvoices
        BtnModeDetails  = $btnChkDetails
        BtnModeX12      = $btnChkX12
        ScrollPanel     = $pnlScroll
        Stack           = $tlpStack
        EmptyLabel      = $lblEmpty
        RawBox          = $rtbX12
        PayerLine       = $lblPayerLine
        PayeeLine       = $lblPayeeLine
        KvCheckNo       = $kvCheckNo
        KvMethod        = $kvMethod
        KvHandling      = $kvHandling
        KvPaidDate      = $kvPaidDate
        KvProdDate      = $kvProdDate
        KvOrigCo        = $kvOrigCo
        KvCounts        = $kvCounts
        KvRevs          = $kvRevs
        KvPlbSum        = $kvPlbSum
        KvContact       = $kvContact
        KvSrcFile       = $kvSrcFile
        KvBilled        = $kvBilled
        KvClmPaid       = $kvClmPaid
        KvPatResp       = $kvPatResp
        KvAdj           = $kvAdj
        KvPlbNet        = $kvPlbNet
        KvChkTotal      = $kvChkTotal
        MathPanel       = $pnlMath
        MathLabel       = $lblMath
        PlbHeaderPanel  = $pnlPlbHdr
        PlbHeaderLabel  = $lblPlbHdr
        NoPlbLabel      = $lblNoPlb
        PlbGrid         = $dgvPlb
    }
}

function Invoke-X12ViewerRefreshChecks835 {
    param([Parameter(Mandatory)]$Ctx)

    $cv = $Ctx.CheckView835
    if ($null -eq $cv -or $null -eq $Ctx.State.Session) { return }

    $state = $Ctx.State
    $comp  = [System.StringComparison]::OrdinalIgnoreCase
    $q     = $Ctx.SearchBox835.Text.Trim()

    $fileNameFilter = ''
    if ($Ctx.FileFilter835.SelectedIndex -gt 0 -and $Ctx.FileFilter835.SelectedIndex -lt $state.FileDropdownMap835.Count) {
        $fileNameFilter = [string]$state.FileDropdownMap835[$Ctx.FileFilter835.SelectedIndex].FileName
    }
    $payerFilter = ''
    if ($Ctx.PayerFilter835.SelectedIndex -gt 0) {
        $payerFilter = ([string]$Ctx.PayerFilter835.SelectedItem) -replace '\s+\(\d+\)$', ''
    }

    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($chk in @($state.Session.Checks835)) {
        if ($null -eq $chk) { continue }
        if ($fileNameFilter -and -not [string]::Equals([string]$chk.FileName, $fileNameFilter, $comp)) { continue }
        if ($payerFilter -and -not [string]::Equals([string]$chk.PayerName, $payerFilter, $comp)) { continue }
        if ($q) {
            $blob = "$(Get-SafeProp $chk 'TraceNumber')|$(Get-SafeProp $chk 'PayerName')|$(Get-SafeProp $chk 'PayerId')|$(Get-SafeProp $chk 'PayeeName')|$(Get-SafeProp $chk 'FileName')"
            if ($blob.IndexOf($q, $comp) -lt 0) { continue }
        }
        $list.Add($chk)
    }

    $sortProp = switch ($state.SortColumnChecks835) {
        'PaymentDate'   { 'PaymentDateIso' }
        'BalanceStatus' { 'IsBalanced' }
        default         { $state.SortColumnChecks835 }
    }
    if (-not $sortProp) { $sortProp = 'PaymentDateIso' }
    Sort-X12ObjectListFast -List $list -PropertyName $sortProp -Ascending ([bool]$state.SortAscendingChecks835)

    $state.FilteredChecks835 = $list
    $dgv = $cv.Grid
    $dgv.SuspendLayout()
    try {
        $dgv.Rows.Clear()
        foreach ($chk in $list) {
            $sumAdj = [decimal](Get-SafeProp $chk 'SumClaimAdj' ([decimal]$chk.SumClaimCharges - [decimal]$chk.SumClaimPaid))
            $balTxt = if ([bool](Get-SafeProp $chk 'IsBalanced' $true)) { 'Balanced' } else { ("Diff {0:C2}" -f [decimal](Get-SafeProp $chk 'CheckBalanceDiff' 0)) }
            $rIdx = $dgv.Rows.Add(
                [string](Get-SafeProp $chk 'TraceNumber' ''),
                [string](Get-SafeProp $chk 'PaymentDate' ''),
                [string](Get-SafeProp $chk 'PaymentMethod' ''),
                [string](Get-SafeProp $chk 'PayerName' ''),
                [string](Get-SafeProp $chk 'PayerId' ''),
                [string](Get-SafeProp $chk 'PayeeName' ''),
                [int](Get-SafeProp $chk 'ClaimCount' 0),
                [int](Get-SafeProp $chk 'ServiceLineCount' 0),
                ("{0:C2}" -f [decimal](Get-SafeProp $chk 'SumClaimCharges' 0)),
                ("{0:C2}" -f [decimal](Get-SafeProp $chk 'SumClaimPaid' 0)),
                ("{0:C2}" -f $sumAdj),
                [int](Get-SafeProp $chk 'PlbItemCount' 0),
                ("{0:C2}" -f [decimal](Get-SafeProp $chk 'SumPlb' 0)),
                ("{0:C2}" -f [decimal](Get-SafeProp $chk 'CheckAmount' 0)),
                $balTxt,
                [string](Get-SafeProp $chk 'FileName' '')
            )
            $rowObj = $dgv.Rows[$rIdx]
            $rowObj.Tag = $chk
            if ([bool](Get-SafeProp $chk 'IsBalanced' $true)) {
                $rowObj.Cells['BalanceStatus'].Style.BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
                $rowObj.Cells['BalanceStatus'].Style.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } else {
                $rowObj.Cells['BalanceStatus'].Style.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
                $rowObj.Cells['BalanceStatus'].Style.ForeColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
            }
            if ([int](Get-SafeProp $chk 'PlbItemCount' 0) -gt 0) {
                $rowObj.Cells['PlbItemCount'].Style.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
                $rowObj.Cells['PlbItemCount'].Style.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
            }
        }
    } finally {
        $dgv.ResumeLayout($true)
    }

    Update-X12ViewerSortHeaders -Grid $dgv -SortColumn $state.SortColumnChecks835 -Ascending ([bool]$state.SortAscendingChecks835)

    if ($dgv.Rows.Count -gt 0) {
        $dgv.ClearSelection()
        $dgv.Rows[0].Selected = $true
        Invoke-X12ViewerLoadSelectedCheck835 -Ctx $Ctx
    } else {
        $state.SelectedCheckViewObj = $null
        $cv.BtnViewInvoices.Enabled = $false
        $cv.Stack.Visible = $false
        $cv.EmptyLabel.Visible = $true
        $cv.RawBox.Text = ''
        $cv.TitleLabel.Text = 'No 835 checks loaded.'
    }
}

function Invoke-X12ViewerLoadSelectedCheck835 {
    param([Parameter(Mandatory)]$Ctx)

    $cv = $Ctx.CheckView835
    if ($null -eq $cv) { return }
    $dgv = $cv.Grid
    if ($dgv.SelectedRows.Count -eq 0) {
        $cv.BtnViewInvoices.Enabled = $false
        $cv.Stack.Visible = $false
        $cv.EmptyLabel.Visible = $true
        return
    }

    $chk = $dgv.SelectedRows[0].Tag
    if ($null -eq $chk) { return }
    $Ctx.State.SelectedCheckViewObj = $chk
    $cv.BtnViewInvoices.Enabled = $true

    $detail = $null
    try {
        $segs    = Get-X12SessionSegments -Session $Ctx.State.Session -FileId $chk.FileId
        $fileIdx = $Ctx.State.Session.LoadedFiles[$chk.FileId]
        if (Get-Command -Name 'ConvertFrom-X12835CheckDetail' -ErrorAction SilentlyContinue) {
            $detail = ConvertFrom-X12835CheckDetail -CheckSummary $chk -Segments $segs -Delimiters $fileIdx.Delimiters
        }
    } catch { }

    $trNo   = [string](Get-SafeProp $chk 'TraceNumber' '(none)')
    $payNm  = [string](Get-SafeProp $chk 'PayerName' '')
    $payId  = [string](Get-SafeProp $chk 'PayerId' '')
    $payee  = [string](Get-SafeProp $chk 'PayeeName' '')
    $pNpi   = [string](Get-SafeProp $chk 'PayeeNpi' '')
    $pTax   = [string](Get-SafeProp $chk 'PayeeTaxId' '')
    $chkAmt = [decimal](Get-SafeProp $chk 'CheckAmount' 0)
    $sPaid  = [decimal](Get-SafeProp $chk 'SumClaimPaid' 0)
    $sBld   = [decimal](Get-SafeProp $chk 'SumClaimCharges' 0)
    $sPr    = [decimal](Get-SafeProp $chk 'SumPatientResp' 0)
    $sAdj   = [decimal](Get-SafeProp $chk 'SumClaimAdj' ($sBld - $sPaid))
    $sPlb   = [decimal](Get-SafeProp $chk 'SumPlb' 0)
    $isBal  = [bool](Get-SafeProp $chk 'IsBalanced' $true)
    $diff   = [decimal](Get-SafeProp $chk 'CheckBalanceDiff' 0)

    $cv.TitleLabel.Text = ("Check #{0}  |  {1}  |  Paid Date: {2}  |  Check Total: {3:C2}  |  {4} Invoice(s)" -f `
        $trNo, $payNm, (Get-SafeProp $chk 'PaymentDate' 'N/A'), $chkAmt, (Get-SafeProp $chk 'ClaimCount' 0))

    $cv.Stack.SuspendLayout()
    try {
        $cv.EmptyLabel.Visible = $false
        $cv.Stack.Visible = $true

        $payerAddr = ''
        $payeeAddr = ''
        $contactsTxt = ''
        if ($null -ne $detail) {
            $po = Get-SafeProp $detail 'Payer' $null
            if ($null -ne $po) {
                $pa = @(@((Get-SafeProp $po 'Address1'), (Get-SafeProp $po 'City'), (Get-SafeProp $po 'State'), (Get-SafeProp $po 'Zip')) | Where-Object { $_ })
                if ($pa.Count -gt 0) { $payerAddr = "  |  $($pa -join ', ')" }
                $cList = [System.Collections.Generic.List[string]]::new()
                foreach ($per in @(Get-SafeProp $po 'Contacts' @())) {
                    foreach ($cm in @(Get-SafeProp $per 'Communications' @())) {
                        $num = [string](Get-SafeProp $cm 'Number' '')
                        if ($num) { $cList.Add("$(Get-SafeProp $cm 'Qualifier'): $num") }
                    }
                }
                if ($cList.Count -gt 0) { $contactsTxt = ($cList -join '  |  ') }
            }
            $pe = Get-SafeProp $detail 'Payee' $null
            if ($null -ne $pe) {
                $pea = @(@((Get-SafeProp $pe 'Address1'), (Get-SafeProp $pe 'City'), (Get-SafeProp $pe 'State'), (Get-SafeProp $pe 'Zip')) | Where-Object { $_ })
                if ($pea.Count -gt 0) { $payeeAddr = "  |  $($pea -join ', ')" }
            }
        }

        $cv.PayerLine.Text = "Payer: $payNm$(if ($payId) { "  [ID: $payId]" })$payerAddr"
        $payeeBits = [System.Collections.Generic.List[string]]::new()
        if ($payee) { $payeeBits.Add("Payee: $payee") } else { $payeeBits.Add('Payee: (Not specified)') }
        if ($pNpi)  { $payeeBits.Add("NPI: $pNpi") }
        if ($pTax)  { $payeeBits.Add("Tax ID: $pTax") }
        $cv.PayeeLine.Text = ($payeeBits -join '  |  ') + $payeeAddr

        $methStr = "$(Get-SafeProp $chk 'PaymentMethod') - $(Get-SafeProp $chk 'PaymentMethodLabel')"
        if (Get-SafeProp $chk 'PaymentFormat') { $methStr += " ($(Get-SafeProp $chk 'PaymentFormat'))" }
        if (Get-SafeProp $chk 'CreditDebit')   { $methStr += " [$(Get-SafeProp $chk 'CreditDebit')]" }

        Set-X12ViewerKvRow -RowRef $cv.KvCheckNo  -Value $trNo
        Set-X12ViewerKvRow -RowRef $cv.KvMethod   -Value $methStr
        Set-X12ViewerKvRow -RowRef $cv.KvHandling -Value "$(Get-SafeProp $chk 'HandlingCode') - $(Get-SafeProp $chk 'HandlingLabel')"
        Set-X12ViewerKvRow -RowRef $cv.KvPaidDate -Value ([string](Get-SafeProp $chk 'PaymentDate' 'N/A'))
        Set-X12ViewerKvRow -RowRef $cv.KvProdDate -Value ([string](Get-SafeProp $chk 'ProductionDate' '')) -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $cv.KvOrigCo   -Value ([string](Get-SafeProp $chk 'OriginatingCompanyId' '')) -HideWhenEmpty

        Set-X12ViewerKvRow -RowRef $cv.KvCounts  -Value ("{0:N0} invoice(s)  |  {1:N0} service line(s)" -f (Get-SafeProp $chk 'ClaimCount' 0), (Get-SafeProp $chk 'ServiceLineCount' 0))
        Set-X12ViewerKvRow -RowRef $cv.KvRevs    -Value $(if ([bool](Get-SafeProp $chk 'HasReversals' $false)) { 'Yes (contains takeback/reversals)' } else { 'No' })
        Set-X12ViewerKvRow -RowRef $cv.KvPlbSum  -Value ([string](Get-SafeProp $chk 'PlbReasonSummary' 'None'))
        Set-X12ViewerKvRow -RowRef $cv.KvContact -Value $contactsTxt -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $cv.KvSrcFile -Value ([string](Get-SafeProp $chk 'FileName' ''))

        Set-X12ViewerKvRow -RowRef $cv.KvBilled   -Value ("{0:C2}" -f $sBld)
        Set-X12ViewerKvRow -RowRef $cv.KvClmPaid  -Value ("{0:C2}" -f $sPaid)
        Set-X12ViewerKvRow -RowRef $cv.KvPatResp  -Value ("{0:C2}" -f $sPr)
        Set-X12ViewerKvRow -RowRef $cv.KvAdj      -Value ("{0:C2}" -f $sAdj)
        Set-X12ViewerKvRow -RowRef $cv.KvPlbNet   -Value ("{0:C2}" -f $sPlb)
        Set-X12ViewerKvRow -RowRef $cv.KvChkTotal -Value ("{0:C2}" -f $chkAmt)

        $expected = $sPaid - $sPlb
        $cv.MathLabel.Text = ("Check Math:  Sum(Invoices Paid) {0:C2}  -  PLB Net {1:C2}  =  Expected {2:C2}   vs   Check Total {3:C2}   [{4}]" -f `
            $sPaid, $sPlb, $expected, $chkAmt, $(if ($isBal) { 'BALANCED' } else { "VARIANCE: $("{0:C2}" -f $diff)" }))
        if ($isBal) {
            $cv.MathPanel.BackColor = [System.Drawing.Color]::FromArgb(240, 253, 244)
            $cv.MathLabel.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
        } else {
            $cv.MathPanel.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
            $cv.MathLabel.ForeColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
        }

        # Populate Check-Level PLB Grid
        $plbItems = @(if ($null -ne $detail) { Get-SafeProp $detail 'PlbAdjustments' @() })
        $cv.PlbHeaderLabel.Text = ("Check-Level Provider Adjustments / PLB ({0} item(s)  |  Net PLB: {1:C2})" -f $plbItems.Count, $sPlb)
        if ($plbItems.Count -gt 0) {
            $cv.PlbHeaderPanel.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
            $cv.PlbHeaderLabel.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
            $cv.NoPlbLabel.Visible = $false
            $cv.PlbGrid.Visible    = $true
            $cv.PlbGrid.Rows.Clear()
            foreach ($pi in $plbItems) {
                $rc = [string](Get-SafeProp $pi 'ReasonCode' '')
                $rl = [string](Get-SafeProp $pi 'ReasonLabel' '')
                if ([string]::IsNullOrEmpty($rl) -and $rc -and (Get-Command -Name 'Get-X12PlbReasonLabel' -ErrorAction SilentlyContinue)) {
                    $rl = Get-X12PlbReasonLabel $rc
                }
                [void]$cv.PlbGrid.Rows.Add(
                    [string](Get-SafeProp $pi 'ProviderId' ''),
                    [string](Get-SafeProp $pi 'FiscalPeriodDate' ''),
                    $rc,
                    $rl,
                    [string](Get-SafeProp $pi 'ReferenceId' ''),
                    ("{0:C2}" -f [decimal](Get-SafeProp $pi 'Amount' 0))
                )
            }
            $cv.PlbGrid.Height = [Math]::Min(240, [Math]::Max(76, 26 + ($cv.PlbGrid.Rows.Count * 24) + 18))
            $cv.PlbGrid.ClearSelection()
        } else {
            $cv.PlbHeaderPanel.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
            $cv.PlbHeaderLabel.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
            $cv.PlbGrid.Rows.Clear()
            $cv.PlbGrid.Visible    = $false
            $cv.NoPlbLabel.Visible = $true
        }
    } finally {
        $cv.Stack.ResumeLayout($true)
    }

    # Raw X12 check header + PLB segments
    $x12Sb = [System.Text.StringBuilder]::new(1024)
    if ($null -ne $detail) {
        $hdrSegs = @(Get-SafeProp $detail 'RawHeaderSegments' @())
        $plbSegs = @(Get-SafeProp $detail 'RawPlbSegments' @())
        $emDash = [string][char]0x2014
        [void]$x12Sb.AppendLine("ANSI X12 835 CHECK HEADER & PLB SEGMENTS $emDash Check #$trNo ($($hdrSegs.Count) header + $($plbSegs.Count) PLB segments)")
        [void]$x12Sb.AppendLine(("-" * 96))
        foreach ($s in $hdrSegs) { [void]$x12Sb.AppendLine("$s~") }
        if ($plbSegs.Count -gt 0) {
            [void]$x12Sb.AppendLine("")
            [void]$x12Sb.AppendLine("--- PLB SEGMENTS ---")
            foreach ($s in $plbSegs) { [void]$x12Sb.AppendLine("$s~") }
        }
    }
    $cv.RawBox.Text = $x12Sb.ToString()
    $cv.RawBox.SelectionStart = 0
    $cv.RawBox.ScrollToCaret()

    Sync-X12ViewerDetailWidth -ScrollHost $cv.ScrollPanel -Stack $cv.Stack
}

function Invoke-X12ViewerSetCheckMode835 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Details', 'X12')][string]$Mode
    )
    $cv = $Ctx.CheckView835
    if ($null -eq $cv) { return }
    $Ctx.State.CheckDetailMode835 = $Mode
    Update-X12ViewerModeButtons -BtnDetails $cv.BtnModeDetails -BtnX12 $cv.BtnModeX12 -Mode $Mode -FontRegular $Ctx.FontRegular -FontBold $Ctx.FontBold
    if ($Mode -eq 'Details') {
        $cv.RawBox.Visible      = $false
        $cv.ScrollPanel.Visible = $true
        Sync-X12ViewerDetailWidth -ScrollHost $cv.ScrollPanel -Stack $cv.Stack
    } else {
        $cv.ScrollPanel.Visible = $false
        $cv.RawBox.Visible      = $true
    }
}

#endregion

#region 837P & 835 FILE VIEWS (Loaded File Grid + File Envelope & Batch Summary)

function New-X12ViewerFileView {
    param(
        [Parameter(Mandatory)][ValidateSet('837P', '835')][string]$FileType,
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSection,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSmall
    )

    $clrPageBg   = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $clrBorder   = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $clrPayerBg  = [System.Drawing.Color]::FromArgb(239, 246, 255)
    $clrPayerFg  = [System.Drawing.Color]::FromArgb(30, 58, 138)
    $clrSecFg    = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $clrCardHdr  = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $clrSlate800 = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $clrAccent   = [System.Drawing.Color]::FromArgb(37, 99, 235)

    $split = [System.Windows.Forms.SplitContainer]::new()
    $split.Size = [System.Drawing.Size]::new(1360, 640)
    $split.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $split.SplitterWidth = 6
    $split.Panel1MinSize = 150
    $split.Panel2MinSize = 160
    $split.SplitterDistance = 280
    $split.Dock = [System.Windows.Forms.DockStyle]::Fill
    $split.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $split.Visible = $false

    $dgv = [System.Windows.Forms.DataGridView]::new()
    $dgv.Dock = [System.Windows.Forms.DockStyle]::Fill
    $dgv.ReadOnly = $true
    $dgv.AllowUserToAddRows = $false
    $dgv.AllowUserToDeleteRows = $false
    $dgv.AllowUserToResizeRows = $false
    $dgv.AllowDrop = $true
    $dgv.MultiSelect = $false
    $dgv.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgv.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::Disable
    $dgv.RowHeadersVisible = $false
    $dgv.BackgroundColor = [System.Drawing.Color]::White
    $dgv.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $dgv.GridColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = $clrPageBg
    $dgv.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgv.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $dgv.ColumnHeadersHeight = 30
    $dgv.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgv.EnableHeadersVisualStyles = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor = $clrCardHdr
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor = $clrSlate800
    $dgv.ColumnHeadersDefaultCellStyle.Font = $FontBold
    $dgv.RowTemplate.Height = 25
    Enable-DoubleBuffer -Control $dgv

    $cols = if ($FileType -eq '835') {
        @(
            @{ Name = 'FileName';         Header = 'File Name';      Width = 210; Align = 'Left'   },
            @{ Name = 'IsaControlNo';     Header = 'ISA Control #';  Width = 104; Align = 'Left'   },
            @{ Name = 'IsaDate';          Header = 'ISA Date';       Width = 88;  Align = 'Left'   },
            @{ Name = 'IsaSenderId';      Header = 'Sender';         Width = 120; Align = 'Left'   },
            @{ Name = 'IsaReceiverId';    Header = 'Receiver';       Width = 120; Align = 'Left'   },
            @{ Name = 'EnvelopeStatus';   Header = 'Envelope';       Width = 74;  Align = 'Center' },
            @{ Name = 'CheckCount';       Header = 'Checks';         Width = 62;  Align = 'Right'  },
            @{ Name = 'ClaimCount';       Header = 'Invoices';       Width = 72;  Align = 'Right'  },
            @{ Name = 'LineCount';        Header = 'Lines';          Width = 64;  Align = 'Right'  },
            @{ Name = 'TotalCharges';     Header = 'Total Billed';   Width = 102; Align = 'Right'  },
            @{ Name = 'TotalPaid';        Header = 'Invoices Paid';  Width = 104; Align = 'Right'  },
            @{ Name = 'TotalPlb';         Header = 'PLB Net';        Width = 96;  Align = 'Right'  },
            @{ Name = 'TotalCheckAmount'; Header = 'Check Total';    Width = 104; Align = 'Right'  },
            @{ Name = 'WarningCount';     Header = 'Warnings';       Width = 72;  Align = 'Right'  },
            @{ Name = 'CacheSize';        Header = 'Cache KB';       Width = 76;  Align = 'Right'  }
        )
    } else {
        @(
            @{ Name = 'FileName';       Header = 'File Name';      Width = 230; Align = 'Left'   },
            @{ Name = 'IsaControlNo';   Header = 'ISA Control #';  Width = 110; Align = 'Left'   },
            @{ Name = 'IsaDate';        Header = 'ISA Date';       Width = 92;  Align = 'Left'   },
            @{ Name = 'IsaSenderId';    Header = 'Sender';         Width = 135; Align = 'Left'   },
            @{ Name = 'IsaReceiverId';  Header = 'Receiver';       Width = 135; Align = 'Left'   },
            @{ Name = 'EnvelopeStatus'; Header = 'Envelope';       Width = 78;  Align = 'Center' },
            @{ Name = 'ClaimCount';     Header = 'Claims';         Width = 72;  Align = 'Right'  },
            @{ Name = 'LineCount';      Header = 'Lines';          Width = 68;  Align = 'Right'  },
            @{ Name = 'TotalCharges';   Header = 'Total Charges';  Width = 110; Align = 'Right'  },
            @{ Name = 'WarningCount';   Header = 'Warnings';       Width = 74;  Align = 'Right'  },
            @{ Name = 'RawSize';        Header = 'Raw KB';         Width = 78;  Align = 'Right'  },
            @{ Name = 'CacheSize';      Header = 'Cache KB';       Width = 78;  Align = 'Right'  }
        )
    }

    foreach ($cd in $cols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $cd.Name
        $col.HeaderText = $cd.Header
        $col.Tag = $cd.Header
        $col.Width = $cd.Width
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
        switch ($cd.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgv.Columns.Add($col)
    }
    $split.Panel1.Controls.Add($dgv)

    # Bottom File Detail Pane
    $pnlHost = [System.Windows.Forms.Panel]::new()
    $pnlHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlHost.BackColor = [System.Drawing.Color]::White

    $pnlBar = [System.Windows.Forms.Panel]::new()
    $pnlBar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlBar.Height = 36
    $pnlBar.BackColor = $clrCardHdr
    $pnlBar.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlBar.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblTitle = [System.Windows.Forms.Label]::new()
    $lblTitle.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblTitle.Font = $FontBold
    $lblTitle.ForeColor = $clrSlate800
    $lblTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblTitle.AutoEllipsis = $true
    $lblTitle.Text = "Select a loaded $FileType file above to view batch totals and envelope metadata"

    $flpBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpBtns.AutoSize = $true
    $flpBtns.WrapContents = $false
    $flpBtns.BackColor = $clrCardHdr

    $btnDrillPrimary = [System.Windows.Forms.Button]::new()
    $btnDrillPrimary.Text = if ($FileType -eq '835') { 'View Invoices in File' } else { 'View Claims in File' }
    $btnDrillPrimary.Size = [System.Drawing.Size]::new(150, 25)
    $btnDrillPrimary.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnDrillPrimary.BackColor = $clrAccent
    $btnDrillPrimary.ForeColor = [System.Drawing.Color]::White
    $btnDrillPrimary.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDrillPrimary.FlatAppearance.BorderSize = 0
    $btnDrillPrimary.Font = $FontBold
    $btnDrillPrimary.Enabled = $false

    $btnDrillChecks = $null
    if ($FileType -eq '835') {
        $btnDrillChecks = [System.Windows.Forms.Button]::new()
        $btnDrillChecks.Text = 'View Checks in File'
        $btnDrillChecks.Size = [System.Drawing.Size]::new(142, 25)
        $btnDrillChecks.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
        $btnDrillChecks.BackColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        $btnDrillChecks.ForeColor = [System.Drawing.Color]::White
        $btnDrillChecks.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnDrillChecks.FlatAppearance.BorderSize = 0
        $btnDrillChecks.Font = $FontBold
        $btnDrillChecks.Enabled = $false
    }

    $btnRemoveThis = [System.Windows.Forms.Button]::new()
    $btnRemoveThis.Text = 'Remove File'
    $btnRemoveThis.Size = [System.Drawing.Size]::new(98, 25)
    $btnRemoveThis.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnRemoveThis.BackColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $btnRemoveThis.ForeColor = [System.Drawing.Color]::White
    $btnRemoveThis.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRemoveThis.FlatAppearance.BorderSize = 0
    $btnRemoveThis.Enabled = $false

    if ($null -ne $btnDrillChecks) {
        $flpBtns.Controls.AddRange(@($btnDrillPrimary, $btnDrillChecks, $btnRemoveThis))
    } else {
        $flpBtns.Controls.AddRange(@($btnDrillPrimary, $btnRemoveThis))
    }
    $pnlBar.Controls.Add($lblTitle)
    $pnlBar.Controls.Add($flpBtns)

    $pnlScroll = [System.Windows.Forms.Panel]::new()
    $pnlScroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScroll.AutoScroll = $true
    $pnlScroll.BackColor = $clrPageBg
    $pnlScroll.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    Enable-DoubleBuffer -Control $pnlScroll

    $lblEmpty = [System.Windows.Forms.Label]::new()
    $lblEmpty.Text = "No $FileType files loaded yet. Drag and drop files anywhere on this window to begin."
    $lblEmpty.Font = $FontRegular
    $lblEmpty.ForeColor = $clrSecFg
    $lblEmpty.AutoSize = $true
    $lblEmpty.Location = [System.Drawing.Point]::new(14, 14)

    $tlpStack = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpStack.ColumnCount = 1
    [void]$tlpStack.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpStack.RowCount = 1
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpStack.AutoSize = $true
    $tlpStack.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpStack.Location = [System.Drawing.Point]::new(10, 8)
    $tlpStack.BackColor = $clrPageBg
    $tlpStack.Visible = $false

    $cardWrap = [System.Windows.Forms.Panel]::new()
    $cardWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardWrap.AutoSize = $true
    $cardWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardWrap.BackColor = $clrBorder
    $cardWrap.Padding = [System.Windows.Forms.Padding]::new(1)

    $tlpCard = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCard.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpCard.ColumnCount = 1
    [void]$tlpCard.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpCard.RowCount = 3
    for ($ri = 0; $ri -lt 3; $ri++) { [void]$tlpCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize)) }
    $tlpCard.AutoSize = $true
    $tlpCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCard.BackColor = [System.Drawing.Color]::White

    $pnlBanner = [System.Windows.Forms.Panel]::new()
    $pnlBanner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBanner.AutoSize = $true
    $pnlBanner.BackColor = $clrPayerBg
    $pnlBanner.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlBanner.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblBanner = [System.Windows.Forms.Label]::new()
    $lblBanner.Font = $FontBold
    $lblBanner.ForeColor = $clrPayerFg
    $lblBanner.AutoSize = $true
    $lblBanner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBanner.Controls.Add($lblBanner)
    $tlpCard.Controls.Add($pnlBanner, 0, 0)

    $tlp3 = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp3.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlp3.ColumnCount = 3
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 34.0))
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.0))
    [void]$tlp3.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.0))
    $tlp3.RowCount = 1
    [void]$tlp3.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlp3.AutoSize = $true
    $tlp3.BackColor = [System.Drawing.Color]::White
    $tlp3.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 8)
    $tlp3.Margin = [System.Windows.Forms.Padding]::new(0)

    $cols3 = @()
    $titles3 = @('ENVELOPE & TRANSMISSION', 'BATCH COUNTS & STORAGE', 'FINANCIAL TOTALS')
    for ($ci = 0; $ci -lt 3; $ci++) {
        $ct = [System.Windows.Forms.TableLayoutPanel]::new()
        $ct.Dock = [System.Windows.Forms.DockStyle]::Fill
        $ct.ColumnCount = 2
        [void]$ct.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
        [void]$ct.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
        $ct.RowCount = 1
        [void]$ct.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
        $ct.AutoSize = $true
        $ct.BackColor = [System.Drawing.Color]::White
        $ct.Margin = [System.Windows.Forms.Padding]::new(0, 0, $(if ($ci -lt 2) { 12 } else { 0 }), 0)

        $lSec = [System.Windows.Forms.Label]::new()
        $lSec.Text = $titles3[$ci]
        $lSec.Font = $FontSection
        $lSec.ForeColor = $clrSecFg
        $lSec.AutoSize = $true
        $lSec.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
        $ct.Controls.Add($lSec, 0, 0)
        $ct.SetColumnSpan($lSec, 2)
        $tlp3.Controls.Add($ct, $ci, 0)
        $cols3 += $ct
    }

    $kvPath     = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Source Path:'  -KeyFont $FontBold -ValFont $FontSmall
    $kvGuide    = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'X12 Guide:'    -KeyFont $FontBold -ValFont $FontRegular
    $kvIsaCtrl  = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'ISA Control:'  -KeyFont $FontBold -ValFont $FontRegular
    $kvIsaDate  = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'ISA Date:'     -KeyFont $FontBold -ValFont $FontRegular
    $kvParties  = New-X12ViewerKvRow -Table $cols3[0] -KeyText 'Sender/Recv:'  -KeyFont $FontBold -ValFont $FontRegular

    $kvEnv      = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Envelope:'     -KeyFont $FontBold -ValFont $FontBold
    $kvDelims   = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Delimiters:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvSegs     = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Segments:'     -KeyFont $FontBold -ValFont $FontRegular
    $kvCounts   = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Volume:'       -KeyFont $FontBold -ValFont $FontRegular
    $kvSizes    = New-X12ViewerKvRow -Table $cols3[1] -KeyText 'Size / Cache:' -KeyFont $FontBold -ValFont $FontRegular

    $kvFin1     = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Total Billed:' -KeyFont $FontBold -ValFont $FontBold
    $kvFin2     = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Total Paid:'   -KeyFont $FontBold -ValFont $FontRegular
    $kvFin3     = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'PLB Net:'      -KeyFont $FontBold -ValFont $FontRegular
    $kvFin4     = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Check Total:'  -KeyFont $FontBold -ValFont $FontBold
    $kvTopPay   = New-X12ViewerKvRow -Table $cols3[2] -KeyText 'Top Payers:'   -KeyFont $FontBold -ValFont $FontSmall

    $tlpCard.Controls.Add($tlp3, 0, 1)

    $pnlWarn = [System.Windows.Forms.Panel]::new()
    $pnlWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.AutoSize = $true
    $pnlWarn.BackColor = [System.Drawing.Color]::FromArgb(255, 247, 237)
    $pnlWarn.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlWarn.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlWarn.Visible = $false

    $lblWarn = [System.Windows.Forms.Label]::new()
    $lblWarn.Font = $FontSmall
    $lblWarn.ForeColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
    $lblWarn.AutoSize = $true
    $lblWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.Controls.Add($lblWarn)
    $tlpCard.Controls.Add($pnlWarn, 0, 2)

    $cardWrap.Controls.Add($tlpCard)
    $tlpStack.Controls.Add($cardWrap, 0, 0)
    $pnlScroll.Controls.Add($tlpStack)
    $pnlScroll.Controls.Add($lblEmpty)

    $pnlHost.Controls.Add($pnlScroll)
    $pnlHost.Controls.Add($pnlBar)
    $split.Panel2.Controls.Add($pnlHost)

    return [PSCustomObject]@{
        FileType        = $FileType
        Split           = $split
        Grid            = $dgv
        TitleLabel      = $lblTitle
        BtnDrillPrimary = $btnDrillPrimary
        BtnDrillChecks  = $btnDrillChecks
        BtnRemoveFile   = $btnRemoveThis
        ScrollPanel     = $pnlScroll
        Stack           = $tlpStack
        EmptyLabel      = $lblEmpty
        BannerLabel     = $lblBanner
        KvPath          = $kvPath
        KvGuide         = $kvGuide
        KvIsaCtrl       = $kvIsaCtrl
        KvIsaDate       = $kvIsaDate
        KvParties       = $kvParties
        KvEnv           = $kvEnv
        KvDelims        = $kvDelims
        KvSegs          = $kvSegs
        KvCounts        = $kvCounts
        KvSizes         = $kvSizes
        KvFin1          = $kvFin1
        KvFin2          = $kvFin2
        KvFin3          = $kvFin3
        KvFin4          = $kvFin4
        KvTopPay        = $kvTopPay
        WarnPanel       = $pnlWarn
        WarnLabel       = $lblWarn
    }
}

function Invoke-X12ViewerRefreshFileViewCore {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)]$FileView,
        [Parameter(Mandatory)][ValidateSet('837P', '835')][string]$FileType
    )

    if ($null -eq $FileView -or $null -eq $Ctx.State.Session) { return }
    $sess = $Ctx.State.Session
    $files = @($sess.LoadedFiles.Values | Where-Object { (Get-SafeProp $_ 'FileType' '837P') -eq $FileType } | Sort-Object FileName)

    $dgv = $FileView.Grid
    $dgv.SuspendLayout()
    try {
        $dgv.Rows.Clear()
        foreach ($f in $files) {
            $envObj  = Get-SafeProp $f 'EnvelopeCheck' $null
            $envOk   = [bool](Get-SafeProp $envObj 'IsValid' $true)
            $envTxt  = if ($envOk) { 'Valid' } else { 'Errors' }
            $warnCnt = @(Get-SafeProp $f 'Warnings' @()).Count
            $rawKb   = [Math]::Round(([double](Get-SafeProp $f 'FileSize' 0)) / 1024.0, 1)
            $cb      = if ($sess.FileCompressedBytes.ContainsKey($f.FileId)) { $sess.FileCompressedBytes[$f.FileId] } else { [int64]0 }
            $cacheKb = [Math]::Round(([double]$cb) / 1024.0, 1)

            if ($FileType -eq '835') {
                $rIdx = $dgv.Rows.Add(
                    [string]$f.FileName,
                    [string](Get-SafeProp $f 'IsaControlNo' ''),
                    [string](Get-SafeProp $f 'IsaDate' ''),
                    [string](Get-SafeProp $f 'IsaSenderId' ''),
                    [string](Get-SafeProp $f 'IsaReceiverId' ''),
                    $envTxt,
                    [int](Get-SafeProp $f 'CheckCount' 0),
                    [int](Get-SafeProp $f 'ClaimCount' 0),
                    [int](Get-SafeProp $f 'LineCount' 0),
                    ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalCharges' 0)),
                    ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalPaid' 0)),
                    ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalPlb' 0)),
                    ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalCheckAmount' 0)),
                    $warnCnt,
                    ("{0:N1}" -f $cacheKb)
                )
            } else {
                $rIdx = $dgv.Rows.Add(
                    [string]$f.FileName,
                    [string](Get-SafeProp $f 'IsaControlNo' ''),
                    [string](Get-SafeProp $f 'IsaDate' ''),
                    [string](Get-SafeProp $f 'IsaSenderId' ''),
                    [string](Get-SafeProp $f 'IsaReceiverId' ''),
                    $envTxt,
                    [int](Get-SafeProp $f 'ClaimCount' 0),
                    [int](Get-SafeProp $f 'LineCount' 0),
                    ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalCharges' 0)),
                    $warnCnt,
                    ("{0:N1}" -f $rawKb),
                    ("{0:N1}" -f $cacheKb)
                )
            }
            $rowObj = $dgv.Rows[$rIdx]
            $rowObj.Tag = $f
            if ($envOk) {
                $rowObj.Cells['EnvelopeStatus'].Style.BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
                $rowObj.Cells['EnvelopeStatus'].Style.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } else {
                $rowObj.Cells['EnvelopeStatus'].Style.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
                $rowObj.Cells['EnvelopeStatus'].Style.ForeColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
            }
            if ($warnCnt -gt 0) {
                $rowObj.Cells['WarningCount'].Style.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
                $rowObj.Cells['WarningCount'].Style.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
            }
        }
    } finally {
        $dgv.ResumeLayout($true)
    }

    if ($dgv.Rows.Count -gt 0) {
        $dgv.ClearSelection()
        $dgv.Rows[0].Selected = $true
        Invoke-X12ViewerLoadSelectedFileCore -Ctx $Ctx -FileView $FileView
    } else {
        $FileView.BtnDrillPrimary.Enabled = $false
        if ($null -ne $FileView.BtnDrillChecks) { $FileView.BtnDrillChecks.Enabled = $false }
        $FileView.BtnRemoveFile.Enabled = $false
        $FileView.Stack.Visible = $false
        $FileView.EmptyLabel.Visible = $true
        $FileView.TitleLabel.Text = "No $FileType files loaded."
    }
}

function Invoke-X12ViewerLoadSelectedFileCore {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)]$FileView
    )

    if ($null -eq $FileView) { return }
    $dgv = $FileView.Grid
    if ($dgv.SelectedRows.Count -eq 0) {
        $FileView.BtnDrillPrimary.Enabled = $false
        if ($null -ne $FileView.BtnDrillChecks) { $FileView.BtnDrillChecks.Enabled = $false }
        $FileView.BtnRemoveFile.Enabled = $false
        $FileView.Stack.Visible = $false
        $FileView.EmptyLabel.Visible = $true
        return
    }

    $f = $dgv.SelectedRows[0].Tag
    if ($null -eq $f) { return }

    $sess   = $Ctx.State.Session
    $is835  = ($FileView.FileType -eq '835')
    $envObj = Get-SafeProp $f 'EnvelopeCheck' $null
    $envOk  = [bool](Get-SafeProp $envObj 'IsValid' $true)
    $delims = Get-SafeProp $f 'Delimiters' $null
    $ti     = Get-SafeProp $f 'FileTypeInfo' $null
    $warns  = @(Get-SafeProp $f 'Warnings' @())
    $rawB   = [double](Get-SafeProp $f 'FileSize' 0)
    $cb     = if ($sess.FileCompressedBytes.ContainsKey($f.FileId)) { [double]$sess.FileCompressedBytes[$f.FileId] } else { 0.0 }
    $pct    = if ($rawB -gt 0 -and $cb -gt 0) { [Math]::Round((1.0 - ($cb / $rawB)) * 100.0, 1) } else { 0.0 }

    $FileView.BtnDrillPrimary.Enabled = $true
    if ($null -ne $FileView.BtnDrillChecks) { $FileView.BtnDrillChecks.Enabled = $true }
    $FileView.BtnRemoveFile.Enabled = $true
    $FileView.TitleLabel.Text = "File: $($f.FileName)  |  $($FileView.FileType)  |  $(Get-SafeProp $f 'ClaimCount' 0) $(if ($is835) { 'invoice(s)' } else { 'claim(s)' })"

    $FileView.Stack.SuspendLayout()
    try {
        $FileView.EmptyLabel.Visible = $false
        $FileView.Stack.Visible = $true

        $FileView.BannerLabel.Text = "$($f.FileName)   |   File ID: $($f.FileId)   |   Guide: $(Get-SafeProp $ti 'ImplementationGuide' $FileView.FileType)"

        Set-X12ViewerKvRow -RowRef $FileView.KvPath    -Value ([string](Get-SafeProp $f 'FilePath' ''))
        Set-X12ViewerKvRow -RowRef $FileView.KvGuide   -Value "$(Get-SafeProp $ti 'FileType' $FileView.FileType) ($(Get-SafeProp $ti 'ImplementationGuide' ''))"
        Set-X12ViewerKvRow -RowRef $FileView.KvIsaCtrl -Value ([string](Get-SafeProp $f 'IsaControlNo' '(cached before ISA capture)'))
        Set-X12ViewerKvRow -RowRef $FileView.KvIsaDate -Value ([string](Get-SafeProp $f 'IsaDate' '')) -HideWhenEmpty
        $sId = [string](Get-SafeProp $f 'IsaSenderId' '')
        $rId = [string](Get-SafeProp $f 'IsaReceiverId' '')
        Set-X12ViewerKvRow -RowRef $FileView.KvParties -Value $(if ($sId -or $rId) { "$sId -> $rId" } else { '' }) -HideWhenEmpty

        Set-X12ViewerKvRow -RowRef $FileView.KvEnv -Value $(if ($envOk) { "Valid (ISA:$(Get-SafeProp $envObj 'IsaCount' 1) GS:$(Get-SafeProp $envObj 'GsCount' 1) ST:$(Get-SafeProp $envObj 'StCount' 1))" } else { 'Envelope Warnings/Errors' })
        $FileView.KvEnv.ValueLabel.ForeColor = if ($envOk) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(153, 27, 27) }
        $delStr = if ($null -ne $delims) { "elem='$(Get-SafeProp $delims 'ElementSeparator')' comp='$(Get-SafeProp $delims 'ComponentSeparator')' term='$(Get-SafeProp $delims 'SegmentTerminator')'" } else { '' }
        Set-X12ViewerKvRow -RowRef $FileView.KvDelims -Value $delStr -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $FileView.KvSegs   -Value ("{0:N0} segments" -f [int](Get-SafeProp $f 'SegmentCount' 0))
        $volStr = if ($is835) {
            "{0} check(s)  |  {1:N0} invoice(s)  |  {2:N0} service line(s)" -f (Get-SafeProp $f 'CheckCount' 0), (Get-SafeProp $f 'ClaimCount' 0), (Get-SafeProp $f 'LineCount' 0)
        } else {
            "{0:N0} claim(s)  |  {1:N0} service line(s)" -f (Get-SafeProp $f 'ClaimCount' 0), (Get-SafeProp $f 'LineCount' 0)
        }
        Set-X12ViewerKvRow -RowRef $FileView.KvCounts -Value $volStr
        $sizeStr = if ($cb -gt 0) {
            "{0:N1} KB raw -> {1:N1} KB cached ({2}% smaller)" -f ($rawB / 1024.0), ($cb / 1024.0), $pct
        } else {
            "{0:N1} KB raw" -f ($rawB / 1024.0)
        }
        Set-X12ViewerKvRow -RowRef $FileView.KvSizes -Value $sizeStr

        Set-X12ViewerKvRow -RowRef $FileView.KvFin1 -Value ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalCharges' 0))
        if ($is835) {
            Set-X12ViewerKvRow -RowRef $FileView.KvFin2 -Value ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalPaid' 0))
            Set-X12ViewerKvRow -RowRef $FileView.KvFin3 -Value ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalPlb' 0))
            Set-X12ViewerKvRow -RowRef $FileView.KvFin4 -Value ("{0:C2}" -f [decimal](Get-SafeProp $f 'TotalCheckAmount' 0))
        } else {
            Set-X12ViewerKvRow -RowRef $FileView.KvFin2 -Value '' -HideWhenEmpty
            Set-X12ViewerKvRow -RowRef $FileView.KvFin3 -Value '' -HideWhenEmpty
            Set-X12ViewerKvRow -RowRef $FileView.KvFin4 -Value '' -HideWhenEmpty
        }

        # Top payers in this file
        $fClaims = @(Get-SafeProp $f 'Claims' @())
        $topPayerStr = ''
        if ($fClaims.Count -gt 0) {
            $pCounts = @{}
            foreach ($fc in $fClaims) {
                $pn = [string](Get-SafeProp $fc 'PayerName' '')
                if ($pn) {
                    if ($pCounts.ContainsKey($pn)) { $pCounts[$pn] = $pCounts[$pn] + 1 } else { $pCounts[$pn] = 1 }
                }
            }
            $top3 = @($pCounts.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 3 | ForEach-Object { "$($_.Key) ($($_.Value))" })
            $topPayerStr = $top3 -join '; '
        }
        Set-X12ViewerKvRow -RowRef $FileView.KvTopPay -Value $topPayerStr -HideWhenEmpty

        if ($warns.Count -gt 0) {
            $bul = [string][char]0x2022
            $FileView.WarnLabel.Text    = "Parser Notes ($($warns.Count)):`r`n  $bul " + (($warns | Select-Object -First 8) -join "`r`n  $bul ")
            $FileView.WarnPanel.Visible = $true
        } else {
            $FileView.WarnLabel.Text    = ''
            $FileView.WarnPanel.Visible = $false
        }
    } finally {
        $FileView.Stack.ResumeLayout($true)
    }

    Sync-X12ViewerDetailWidth -ScrollHost $FileView.ScrollPanel -Stack $FileView.Stack
}

function Invoke-X12ViewerRefreshFiles837 {
    param([Parameter(Mandatory)]$Ctx)
    Invoke-X12ViewerRefreshFileViewCore -Ctx $Ctx -FileView $Ctx.FileView837 -FileType '837P'
}

function Invoke-X12ViewerRefreshFiles835 {
    param([Parameter(Mandatory)]$Ctx)
    Invoke-X12ViewerRefreshFileViewCore -Ctx $Ctx -FileView $Ctx.FileView835 -FileType '835'
}

#endregion

#region View Switcher Controllers (837P: Claim | File  and  835: Invoice | Check | File)

function Invoke-X12ViewerSetView837 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Claim', 'File')][string]$View
    )
    $Ctx.State.View837 = $View
    Update-X12ViewSwitcherButtons -ButtonMap @{ Claim = $Ctx.BtnView837Claim; File = $Ctx.BtnView837File } -ActiveKey $View -FontRegular $Ctx.FontRegular -FontBold $Ctx.FontBold

    $isClaim = ($View -eq 'Claim')
    $Ctx.SplitMain.Visible         = $isClaim
    $Ctx.FileView837.Split.Visible = (-not $isClaim)
    if (-not $isClaim) {
        Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
    } else {
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
    }
}

function Invoke-X12ViewerSetView835 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Invoice', 'Check', 'File')][string]$View
    )
    $Ctx.State.View835 = $View
    Update-X12ViewSwitcherButtons -ButtonMap @{ Invoice = $Ctx.BtnView835Invoice; Check = $Ctx.BtnView835Check; File = $Ctx.BtnView835File } -ActiveKey $View -FontRegular $Ctx.FontRegular -FontBold $Ctx.FontBold

    $Ctx.SplitMain835.Visible       = ($View -eq 'Invoice')
    $Ctx.CheckView835.Split.Visible = ($View -eq 'Check')
    $Ctx.FileView835.Split.Visible  = ($View -eq 'File')

    if ($View -eq 'Check') {
        Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
    } elseif ($View -eq 'File') {
        Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
    } else {
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
    }
}

#endregion
