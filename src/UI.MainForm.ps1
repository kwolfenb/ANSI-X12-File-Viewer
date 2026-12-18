#Requires -Version 5.1
<#
.SYNOPSIS
    WinForms Multi-File Claim & Remittance Browser for ANSI X12 837P/835 Viewer.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + WinForms + built-in .NET Framework 4.x.
    Uses top-level context-driven functions (-Ctx) and Control.Tag bindings to avoid
    PowerShell 5.1 scriptblock closure scoping pitfalls.
    Features:
      - Tabbed workspace: 837P Claims tab + 835 Remittances tab with live counts
      - Drag-and-drop multiple 837P and/or 835 X12 files (or folders) anywhere on the window
      - Persistent local GZip cache (survives app close & reopen)
      - Double-buffered VirtualMode DataGridViews with high-visibility programmatic column sorting
      - Right-click context menu & Ctrl+C copy on main tables and detail line grids
      - Debounced instant search, dynamic Check/Trace filtering, Payer/Status/File filters, and quick flags
      - Color-coded 835 claim statuses (Denied, Reversal, Paid, Forwarded)
      - Polished graphical Claim Details & ANSI X12 2-mode toggle bottom panes with Pop-Out / Pop-In floating window
      - Inline collapsible COB (837P) & Check PLB (835) sections positioned below service lines (collapsed by default)
      - Drill-down launch to CMS-1500 View (837P) and EOB / Remittance View (835)
      - Context-aware filtered CSV export for active tab
#>

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

if (-not (Get-Command -Name 'Sort-X12ObjectListFast' -ErrorAction SilentlyContinue)) {
    $viewsAndAsyncPath = Join-Path $PSScriptRoot 'UI.ViewsAndAsync.ps1'
    if (Test-Path -LiteralPath $viewsAndAsyncPath) { . $viewsAndAsyncPath }
}

# Encoding-safe Unicode symbols for Windows PowerShell 5.1
$script:SymUpArrow     = [string][char]0x25B2
$script:SymDownArrow   = [string][char]0x25BC
$script:SymPopOut      = [string][char]0x2197
$script:SymPopIn       = [string][char]0x2199
$script:SymRightTri    = [string][char]0x25B6
$script:SymMidDot      = [string][char]0x00B7
$script:SymEmDash      = [string][char]0x2014
$script:SymSearchArrow = [string][char]0x2192

#region Shared Helpers

function Get-SafeProp {
    param(
        $Obj,
        [string]$Key,
        $Default = ''
    )
    if ($null -eq $Obj) { return $Default }
    if ($Obj -is [System.Collections.IDictionary]) {
        if ($Obj.Contains($Key) -and $null -ne $Obj[$Key]) { return $Obj[$Key] }
        return $Default
    }
    $prop = $Obj.PSObject.Properties[$Key]
    if ($null -ne $prop -and $null -ne $prop.Value) { return $prop.Value }
    return $Default
}

function Enable-DoubleBuffer {
    param([System.Windows.Forms.Control]$Control)
    try {
        $prop = $Control.GetType().GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic')
        if ($null -ne $prop) { $prop.SetValue($Control, $true, $null) }
    } catch { }
}

function Format-X12CompactDecimal {
    param($Value)
    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return '' }
    try {
        $d = [decimal]$Value
        if ($d -eq [Math]::Truncate($d)) {
            return ([string]([int64]$d))
        }
        return $d.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture)
    } catch {
        return [string]$Value
    }
}

function Get-X12FilingShortCode {
    param($ClaimSummary)
    if ($null -eq $ClaimSummary) { return '' }
    $code = [string](Get-SafeProp $ClaimSummary 'FilingOrderCode' '')
    if (-not [string]::IsNullOrWhiteSpace($code)) {
        return $code.Trim().Substring(0, 1).ToUpperInvariant()
    }
    $fo = [string](Get-SafeProp $ClaimSummary 'FilingOrder' '')
    if (-not [string]::IsNullOrWhiteSpace($fo)) {
        return $fo.Trim().Substring(0, 1).ToUpperInvariant()
    }
    return ''
}

function Get-X12ViewerCheckSummaryForClaim {
    param(
        $Session,
        $ClaimSummary
    )
    if ($null -eq $Session -or $null -eq $ClaimSummary) { return $null }
    $fId   = [string](Get-SafeProp $ClaimSummary 'FileId' '')
    $cIdx  = [int](Get-SafeProp $ClaimSummary 'CheckIndex' 0)
    $trace = [string](Get-SafeProp $ClaimSummary 'TraceNumber' '')

    foreach ($chk in @($Session.Checks835)) {
        if ($null -eq $chk) { continue }
        if ((Get-SafeProp $chk 'FileId' '') -eq $fId -and [int](Get-SafeProp $chk 'CheckIndex' -1) -eq $cIdx) {
            return $chk
        }
    }
    if ($trace -and $Session.TraceCheckIndex.ContainsKey($trace)) {
        $list = $Session.TraceCheckIndex[$trace]
        if ($list.Count -gt 0) { return $list[0] }
    }
    return $null
}

function Format-X12835ClaimFlags {
    param($ClaimSummary)
    if ($null -eq $ClaimSummary) { return '' }
    $flags = [System.Collections.Generic.List[string]]::new()
    if ([bool](Get-SafeProp $ClaimSummary 'HasLinkedPlb' $false)) {
        $flags.Add('PLB*')
    } elseif ([bool](Get-SafeProp $ClaimSummary 'CheckHasPlb' $false)) {
        $flags.Add('PLB')
    }
    if ([bool](Get-SafeProp $ClaimSummary 'HasRemarks' $false)) {
        $rarcs = @(Get-SafeProp $ClaimSummary 'RarcCodes' @())
        $hasMoaStyle = $false
        foreach ($rc in $rarcs) {
            $s = [string]$rc
            if ($s.StartsWith('MA', [System.StringComparison]::OrdinalIgnoreCase)) {
                $hasMoaStyle = $true
                break
            }
        }
        if ($hasMoaStyle) { $flags.Add('MOA') } else { $flags.Add('RARC') }
    }
    if ([bool](Get-SafeProp $ClaimSummary 'IsCrossover' $false)) {
        $flags.Add('XOVR')
    }
    return ($flags -join ' ')
}

function Get-X12ViewerCacheKb {
    param(
        [string]$CacheRoot,
        [string]$FileType = '',
        $Session = $null
    )
    if ($null -ne $Session -and $null -ne $Session.PSObject.Properties['FileCompressedBytes']) {
        $bytes = 0.0
        $cbMap = $Session.FileCompressedBytes
        foreach ($kv in $Session.LoadedFiles.Values) {
            if ($null -eq $kv) { continue }
            if ($FileType) {
                $ft = [string](Get-SafeProp $kv 'FileType' '837P')
                if (-not [string]::Equals($ft, $FileType, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            }
            if ($cbMap.ContainsKey($kv.FileId)) {
                $bytes += [double]$cbMap[$kv.FileId]
            }
        }
        return [Math]::Round($bytes / 1024.0, 1)
    }

    $manifest = Get-X12CacheManifest -CacheRoot $CacheRoot
    $bytes = 0.0
    foreach ($entry in @($manifest.Files)) {
        if ($null -eq $entry) { continue }
        if ($FileType) {
            $ft = [string](Get-SafeProp $entry 'FileType' '837P')
            if (-not [string]::Equals($ft, $FileType, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
        }
        $bytes += [double](Get-SafeProp $entry 'CompressedBytes' 0)
    }
    return [Math]::Round($bytes / 1024.0, 1)
}

function Update-X12ViewerSortHeaders {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [string]$SortColumn,
        [bool]$Ascending
    )

    $activeBg = [System.Drawing.Color]::FromArgb(219, 234, 254) # #DBEAFE
    $activeFg = [System.Drawing.Color]::FromArgb(30, 58, 138)   # #1E3A8A
    $arrow    = if ($Ascending) { $script:SymUpArrow } else { $script:SymDownArrow }

    foreach ($col in $Grid.Columns) {
        $col.HeaderCell.SortGlyphDirection = [System.Windows.Forms.SortOrder]::None
        $baseText = if ($null -ne $col.Tag -and -not [string]::IsNullOrEmpty([string]$col.Tag)) {
            [string]$col.Tag
        } else {
            $col.HeaderText
        }
        if ($col.Name -eq $SortColumn) {
            $col.HeaderText = "$baseText $arrow"
            $col.HeaderCell.Style.BackColor = $activeBg
            $col.HeaderCell.Style.ForeColor = $activeFg
        } else {
            $col.HeaderText = $baseText
            $col.HeaderCell.Style.BackColor = [System.Drawing.Color]::Empty
            $col.HeaderCell.Style.ForeColor = [System.Drawing.Color]::Empty
        }
    }
}

function Invoke-X12ViewerSetClipboardText {
    param(
        [AllowNull()][AllowEmptyString()][string]$Text,
        $Ctx = $null
    )
    if ([string]::IsNullOrEmpty($Text)) { return $false }
    try {
        [System.Windows.Forms.Clipboard]::SetDataObject($Text, $true, 5, 50)
        if ($null -ne $Ctx -and $null -ne $Ctx.PSObject.Properties['StatusLabel'] -and $null -ne $Ctx.StatusLabel) {
            $Ctx.StatusLabel.Text = 'Copied to clipboard.'
        }
        return $true
    } catch {
        try {
            [System.Windows.Forms.Clipboard]::SetText($Text)
            if ($null -ne $Ctx -and $null -ne $Ctx.PSObject.Properties['StatusLabel'] -and $null -ne $Ctx.StatusLabel) {
                $Ctx.StatusLabel.Text = 'Copied to clipboard.'
            }
            return $true
        } catch {
            return $false
        }
    }
}

function Get-X12ViewerCellText {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [int]$RowIndex,
        [int]$ColIndex
    )
    if ($RowIndex -lt 0 -or $RowIndex -ge $Grid.RowCount) { return '' }
    if ($ColIndex -lt 0 -or $ColIndex -ge $Grid.ColumnCount) { return '' }
    $cell = $Grid.Rows[$RowIndex].Cells[$ColIndex]
    $val = $cell.FormattedValue
    if ($null -eq $val -or [string]::IsNullOrEmpty([string]$val)) {
        $val = $cell.Value
    }
    if ($null -eq $val) { return '' }
    return [string]$val
}

function Invoke-X12ViewerCopyGridCell {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [int]$RowIndex = -1,
        [int]$ColIndex = -1,
        $Ctx = $null
    )

    $r = $RowIndex
    $c = $ColIndex
    if ($r -lt 0 -or $c -lt 0) {
        if ($null -ne $Grid.CurrentCell) {
            $r = $Grid.CurrentCell.RowIndex
            $c = $Grid.CurrentCell.ColumnIndex
        } elseif ($Grid.SelectedRows.Count -gt 0) {
            $r = $Grid.SelectedRows[0].Index
            $c = 0
        }
    }
    if ($r -lt 0 -or $r -ge $Grid.RowCount -or $c -lt 0 -or $c -ge $Grid.ColumnCount) { return '' }

    $val = Get-X12ViewerCellText -Grid $Grid -RowIndex $r -ColIndex $c
    if ([string]::IsNullOrEmpty($val) -and $c -ne 0 -and $Grid.ColumnCount -gt 0) {
        # Fallback to Invoice (column 0) when cell is empty on Ctrl+C
        $val = Get-X12ViewerCellText -Grid $Grid -RowIndex $r -ColIndex 0
    }
    if (-not [string]::IsNullOrEmpty($val)) {
        [void](Invoke-X12ViewerSetClipboardText -Text $val -Ctx $Ctx)
    }
    return $val
}

function Invoke-X12ViewerCopyGridRow {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [int]$RowIndex = -1,
        $Ctx = $null
    )

    $r = $RowIndex
    if ($r -lt 0) {
        if ($null -ne $Grid.CurrentCell) { $r = $Grid.CurrentCell.RowIndex }
        elseif ($Grid.SelectedRows.Count -gt 0) { $r = $Grid.SelectedRows[0].Index }
    }
    if ($r -lt 0 -or $r -ge $Grid.RowCount) { return '' }

    $vals = [System.Collections.Generic.List[string]]::new()
    for ($ci = 0; $ci -lt $Grid.ColumnCount; $ci++) {
        if (-not $Grid.Columns[$ci].Visible) { continue }
        $vals.Add((Get-X12ViewerCellText -Grid $Grid -RowIndex $r -ColIndex $ci))
    }
    $tsv = ($vals.ToArray()) -join "`t"
    if (-not [string]::IsNullOrEmpty($tsv)) {
        [void](Invoke-X12ViewerSetClipboardText -Text $tsv -Ctx $Ctx)
    }
    return $tsv
}

function Get-X12ViewerMatchingCounterparts {
    param(
        $Session,
        [AllowNull()][AllowEmptyString()][string]$Invoice,
        [Parameter(Mandatory)][ValidateSet('837P', '835')][string]$TargetFileType
    )
    if ($null -eq $Session -or [string]::IsNullOrWhiteSpace($Invoice)) { return @() }
    $key = $Invoice.Trim()
    if (-not $Session.InvoiceIndex.ContainsKey($key)) { return @() }
    $hits = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $Session.InvoiceIndex[$key]) {
        if ($null -eq $item) { continue }
        $ft = [string](Get-SafeProp $item 'FileType' '837P')
        if ([string]::Equals($ft, $TargetFileType, [System.StringComparison]::OrdinalIgnoreCase)) {
            $hits.Add($item)
        }
    }
    return $hits.ToArray()
}

function Invoke-X12ViewerJumpToMatching835 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [string]$Invoice = ''
    )
    $inv = if (-not [string]::IsNullOrWhiteSpace($Invoice)) { $Invoice.Trim() } elseif ($null -ne $Ctx.State.SelectedClaim) { [string]$Ctx.State.SelectedClaim.Invoice } else { '' }
    if ([string]::IsNullOrWhiteSpace($inv)) { return $false }

    $matches = @(Get-X12ViewerMatchingCounterparts -Session $Ctx.State.Session -Invoice $inv -TargetFileType '835')
    if ($matches.Count -eq 0) {
        $Ctx.StatusLabel.Text = "No matching 835 remittance loaded for Invoice $inv."
        return $false
    }

    $Ctx.State.SuppressEvents = $true
    try {
        $Ctx.SearchBox835.Text = $inv
        if ($Ctx.FileFilter835.Items.Count -gt 0)   { $Ctx.FileFilter835.SelectedIndex = 0 }
        if ($Ctx.PayerFilter835.Items.Count -gt 0)  { $Ctx.PayerFilter835.SelectedIndex = 0 }
        if ($Ctx.StatusFilter835.Items.Count -gt 0) { $Ctx.StatusFilter835.SelectedIndex = 0 }
        Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $Ctx
        if ($Ctx.CheckFilter835.Items.Count -gt 0)  { $Ctx.CheckFilter835.SelectedIndex = 0 }
    } finally {
        $Ctx.State.SuppressEvents = $false
    }

    Invoke-X12ViewerSetView835 -Ctx $Ctx -View 'Invoice'
    Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
    $Ctx.TabControl.SelectedTab = $Ctx.Tab835
    $Ctx.StatusLabel.Text = "Jumped to $($matches.Count) matching 835 remittance(s) for Invoice $inv."
    return $true
}

function Invoke-X12ViewerJumpToMatching837 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [string]$Invoice = ''
    )
    $inv = if (-not [string]::IsNullOrWhiteSpace($Invoice)) { $Invoice.Trim() } elseif ($null -ne $Ctx.State.SelectedClaim835) { [string]$Ctx.State.SelectedClaim835.Invoice } else { '' }
    if ([string]::IsNullOrWhiteSpace($inv)) { return $false }

    $matches = @(Get-X12ViewerMatchingCounterparts -Session $Ctx.State.Session -Invoice $inv -TargetFileType '837P')
    if ($matches.Count -eq 0) {
        $Ctx.StatusLabel.Text = "No matching 837P claim loaded for Invoice $inv."
        return $false
    }

    $Ctx.State.SuppressEvents = $true
    try {
        $Ctx.SearchBox.Text = $inv
        if ($Ctx.FileFilter.Items.Count -gt 0)  { $Ctx.FileFilter.SelectedIndex = 0 }
        if ($Ctx.PayerFilter.Items.Count -gt 0) { $Ctx.PayerFilter.SelectedIndex = 0 }
    } finally {
        $Ctx.State.SuppressEvents = $false
    }

    Invoke-X12ViewerSetView837 -Ctx $Ctx -View 'Claim'
    Invoke-X12ViewerApplyFilters -Ctx $Ctx
    $Ctx.TabControl.SelectedTab = $Ctx.Tab837P
    $Ctx.StatusLabel.Text = "Jumped to $($matches.Count) matching 837P claim(s) for Invoice $inv."
    return $true
}

function Show-X12ViewerGridContextMenu {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [Parameter(Mandatory)]$Ctx,
        [int]$RowIndex,
        [int]$ColIndex,
        [ValidateSet('837P', '835', 'Detail')][string]$GridKind,
        [System.Drawing.Point]$ClientPoint
    )

    if ($RowIndex -lt 0 -or $RowIndex -ge $Grid.RowCount) { return }
    if ($ColIndex -lt 0 -or $ColIndex -ge $Grid.ColumnCount) { return }

    try {
        $Grid.ClearSelection()
        $Grid.Rows[$RowIndex].Selected = $true
        $Grid.CurrentCell = $Grid.Rows[$RowIndex].Cells[$ColIndex]
    } catch { }

    $cellVal = Get-X12ViewerCellText -Grid $Grid -RowIndex $RowIndex -ColIndex $ColIndex
    $dispVal = if ($cellVal.Length -gt 40) { $cellVal.Substring(0, 37) + '...' } else { $cellVal }

    $cms = $Ctx.GridContextMenu
    if ($null -eq $cms -or $cms.IsDisposed) {
        $cms = [System.Windows.Forms.ContextMenuStrip]::new()
        $Ctx.GridContextMenu = $cms
    }
    $cms.Items.Clear()

    # 1. Copy Cell Value
    $miCopyCell = [System.Windows.Forms.ToolStripMenuItem]::new()
    if ([string]::IsNullOrEmpty($cellVal)) {
        $miCopyCell.Text = '(Empty cell)'
        $miCopyCell.Enabled = $false
    } else {
        $miCopyCell.Text = ('Copy "{0}"' -f $dispVal)
        $miCopyCell.Tag = [PSCustomObject]@{ Ctx = $Ctx; Text = $cellVal }
        $miCopyCell.add_Click({
            param($sender, $e)
            $d = $sender.Tag
            [void](Invoke-X12ViewerSetClipboardText -Text $d.Text -Ctx $d.Ctx)
        })
    }
    [void]$cms.Items.Add($miCopyCell)

    # 2. Copy Invoice (main tables only)
    if ($GridKind -eq '837P' -or $GridKind -eq '835') {
        $claimObj = $null
        if ($GridKind -eq '837P' -and $RowIndex -lt $Ctx.State.FilteredClaims.Count) {
            $claimObj = $Ctx.State.FilteredClaims[$RowIndex]
        } elseif ($GridKind -eq '835' -and $RowIndex -lt $Ctx.State.FilteredClaims835.Count) {
            $claimObj = $Ctx.State.FilteredClaims835[$RowIndex]
        }
        $inv = if ($null -ne $claimObj) { [string](Get-SafeProp $claimObj 'Invoice' '') } else { '' }
        $miCopyInv = [System.Windows.Forms.ToolStripMenuItem]::new()
        $miCopyInv.Text = if ($inv) { "Copy Invoice ($inv)" } else { 'Copy Invoice' }
        $miCopyInv.Enabled = (-not [string]::IsNullOrEmpty($inv))
        $miCopyInv.Tag = [PSCustomObject]@{ Ctx = $Ctx; Text = $inv }
        $miCopyInv.add_Click({
            param($sender, $e)
            $d = $sender.Tag
            [void](Invoke-X12ViewerSetClipboardText -Text $d.Text -Ctx $d.Ctx)
        })
        [void]$cms.Items.Add($miCopyInv)
    }

    # 3. Copy Full Row (Tab-Separated)
    $miCopyRow = [System.Windows.Forms.ToolStripMenuItem]::new()
    $miCopyRow.Text = 'Copy Full Row (Tab-Separated)'
    $miCopyRow.Tag = [PSCustomObject]@{ Ctx = $Ctx; Grid = $Grid; RowIndex = $RowIndex }
    $miCopyRow.add_Click({
        param($sender, $e)
        $d = $sender.Tag
        [void](Invoke-X12ViewerCopyGridRow -Grid $d.Grid -RowIndex $d.RowIndex -Ctx $d.Ctx)
    })
    [void]$cms.Items.Add($miCopyRow)

    # 4 & 5. Separator + Drill-Down View (main tables only)
    if ($GridKind -eq '837P' -or $GridKind -eq '835') {
        [void]$cms.Items.Add([System.Windows.Forms.ToolStripSeparator]::new())
        $miOpen = [System.Windows.Forms.ToolStripMenuItem]::new()
        $miOpen.Tag = $Ctx
        if ($GridKind -eq '837P') {
            $miOpen.Text = 'Open CMS-1500 View'
            $miOpen.add_Click({
                param($sender, $e)
                Invoke-X12ViewerOpenCms1500 -Ctx $sender.Tag
            })
        } else {
            $miOpen.Text = 'Open EOB View'
            $miOpen.add_Click({
                param($sender, $e)
                Invoke-X12ViewerOpenEob -Ctx $sender.Tag
            })
        }
        [void]$cms.Items.Add($miOpen)

        # Cross-Tab O(1) Counterpart Jump (837P <-> 835)
        $targetFt = if ($GridKind -eq '837P') { '835' } else { '837P' }
        $xMatches = @(Get-X12ViewerMatchingCounterparts -Session $Ctx.State.Session -Invoice $inv -TargetFileType $targetFt)
        $miJump = [System.Windows.Forms.ToolStripMenuItem]::new()
        $miJump.Tag = [PSCustomObject]@{ Ctx = $Ctx; Invoice = $inv; Target = $targetFt }
        if ($GridKind -eq '837P') {
            $miJump.Text = if ($xMatches.Count -gt 0) { "Jump to Matching 835 Payment ($($xMatches.Count))" } else { 'Jump to Matching 835 Payment (none loaded)' }
        } else {
            $miJump.Text = if ($xMatches.Count -gt 0) { "Jump to Matching 837P Claim ($($xMatches.Count))" } else { 'Jump to Matching 837P Claim (none loaded)' }
        }
        $miJump.Enabled = ($xMatches.Count -gt 0)
        $miJump.add_Click({
            param($sender, $e)
            $d = $sender.Tag
            if ($d.Target -eq '835') {
                [void](Invoke-X12ViewerJumpToMatching835 -Ctx $d.Ctx -Invoice $d.Invoice)
            } else {
                [void](Invoke-X12ViewerJumpToMatching837 -Ctx $d.Ctx -Invoice $d.Invoice)
            }
        })
        [void]$cms.Items.Add($miJump)
    }

    $screenPt = $Grid.PointToScreen($ClientPoint)
    $cms.Show($screenPt)
}

function Sync-X12ViewerDetailWidth {
    param(
        [System.Windows.Forms.Panel]$ScrollHost,
        [System.Windows.Forms.TableLayoutPanel]$Stack
    )
    if ($null -eq $ScrollHost -or $null -eq $Stack) { return }
    if ($ScrollHost.IsDisposed -or $Stack.IsDisposed) { return }
    $w = [Math]::Max(680, $ScrollHost.ClientSize.Width - 26)
    if ($Stack.Width -ne $w -or $Stack.MinimumSize.Width -ne $w) {
        $Stack.SuspendLayout()
        try {
            $Stack.MinimumSize = [System.Drawing.Size]::new($w, 0)
            $Stack.MaximumSize = [System.Drawing.Size]::new($w, 0)
            $Stack.Width = $w
        } finally {
            $Stack.ResumeLayout($true)
        }
    }
}

function Set-X12ViewerKvRow {
    param(
        [Parameter(Mandatory)]$RowRef,
        [AllowNull()][AllowEmptyString()][string]$Value,
        [switch]$HideWhenEmpty
    )
    $isEmpty = [string]::IsNullOrWhiteSpace($Value)
    if ($HideWhenEmpty -and $isEmpty) {
        if ($RowRef.KeyLabel.Visible)   { $RowRef.KeyLabel.Visible   = $false }
        if ($RowRef.ValueLabel.Visible) { $RowRef.ValueLabel.Visible = $false }
        if ($RowRef.ValueLabel.Text -ne '') { $RowRef.ValueLabel.Text = '' }
    } else {
        $newTxt = if ($isEmpty) { $script:SymEmDash } else { $Value }
        if (-not $RowRef.KeyLabel.Visible)   { $RowRef.KeyLabel.Visible   = $true }
        if (-not $RowRef.ValueLabel.Visible) { $RowRef.ValueLabel.Visible = $true }
        if ($RowRef.ValueLabel.Text -ne $newTxt) { $RowRef.ValueLabel.Text = $newTxt }
    }
}

function New-X12ViewerKvRow {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.TableLayoutPanel]$Table,
        [Parameter(Mandatory)][string]$KeyText,
        [Parameter(Mandatory)][System.Drawing.Font]$KeyFont,
        [Parameter(Mandatory)][System.Drawing.Font]$ValFont,
        [System.Drawing.Color]$KeyColor = [System.Drawing.Color]::FromArgb(100, 116, 139),
        [System.Drawing.Color]$ValColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    )

    $rowIdx = $Table.RowCount
    $Table.RowCount = $rowIdx + 1
    [void]$Table.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))

    $lblK = [System.Windows.Forms.Label]::new()
    $lblK.Text = $KeyText
    $lblK.Font = $KeyFont
    $lblK.ForeColor = $KeyColor
    $lblK.AutoSize = $true
    $lblK.Margin = [System.Windows.Forms.Padding]::new(0, 2, 8, 2)

    $lblV = [System.Windows.Forms.Label]::new()
    $lblV.Text = ''
    $lblV.Font = $ValFont
    $lblV.ForeColor = $ValColor
    $lblV.AutoSize = $true
    $lblV.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblV.Margin = [System.Windows.Forms.Padding]::new(0, 2, 4, 2)

    $Table.Controls.Add($lblK, 0, $rowIdx)
    $Table.Controls.Add($lblV, 1, $rowIdx)

    return [PSCustomObject]@{
        KeyLabel   = $lblK
        ValueLabel = $lblV
    }
}

function New-X12ViewerDetailGrid {
    param(
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold
    )

    $g = [System.Windows.Forms.DataGridView]::new()
    $g.ReadOnly = $true
    $g.AllowUserToAddRows = $false
    $g.AllowUserToDeleteRows = $false
    $g.AllowUserToResizeRows = $false
    $g.AllowDrop = $true
    $g.MultiSelect = $false
    $g.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $g.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::Disable
    $g.RowHeadersVisible = $false
    $g.BackgroundColor = [System.Drawing.Color]::White
    $g.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $g.GridColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $g.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $g.DefaultCellStyle.Font = $FontRegular
    $g.DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $g.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $g.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $g.ColumnHeadersHeight = 26
    $g.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $g.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $g.ColumnHeadersDefaultCellStyle.Font = $FontBold
    $g.RowTemplate.Height = 24
    $g.Dock = [System.Windows.Forms.DockStyle]::Top
    Enable-DoubleBuffer -Control $g
    return $g
}

function Get-X12ViewerVisibleControlText {
    param([System.Windows.Forms.Control]$Root)
    if ($null -eq $Root) { return '' }
    $sb = [System.Text.StringBuilder]::new(1024)
    $stack = [System.Collections.Generic.Stack[System.Windows.Forms.Control]]::new()
    $stack.Push($Root)
    while ($stack.Count -gt 0) {
        $ctrl = $stack.Pop()
        if ($null -eq $ctrl -or -not $ctrl.Visible) { continue }
        if ($ctrl -is [System.Windows.Forms.Label] -or $ctrl -is [System.Windows.Forms.Button]) {
            if (-not [string]::IsNullOrWhiteSpace($ctrl.Text)) {
                [void]$sb.AppendLine($ctrl.Text)
            }
        }
        for ($i = $ctrl.Controls.Count - 1; $i -ge 0; $i--) {
            $stack.Push($ctrl.Controls[$i])
        }
    }
    return $sb.ToString()
}

function Get-X12ViewerDetailText837 {
    param([Parameter(Mandatory)]$Ctx)
    return Get-X12ViewerVisibleControlText -Root $Ctx.DetailPanel837
}

function Get-X12ViewerDetailText835 {
    param([Parameter(Mandatory)]$Ctx)
    return Get-X12ViewerVisibleControlText -Root $Ctx.DetailPanel835
}

function Update-X12ViewerModeButtons {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.Button]$BtnDetails,
        [Parameter(Mandatory)][System.Windows.Forms.Button]$BtnX12,
        [ValidateSet('Details', 'X12')][string]$Mode,
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold
    )

    $actBg = [System.Drawing.Color]::FromArgb(30, 41, 59)    # Slate 800
    $actFg = [System.Drawing.Color]::White
    $inBg  = [System.Drawing.Color]::FromArgb(226, 232, 240) # Slate 200
    $inFg  = [System.Drawing.Color]::FromArgb(51, 65, 85)    # Slate 700
    $inBdr = [System.Drawing.Color]::FromArgb(203, 213, 225) # Slate 300

    if ($Mode -eq 'Details') {
        $BtnDetails.BackColor = $actBg
        $BtnDetails.ForeColor = $actFg
        $BtnDetails.Font      = $FontBold
        $BtnDetails.FlatAppearance.BorderColor = $actBg

        $BtnX12.BackColor = $inBg
        $BtnX12.ForeColor = $inFg
        $BtnX12.Font      = $FontRegular
        $BtnX12.FlatAppearance.BorderColor = $inBdr
    } else {
        $BtnDetails.BackColor = $inBg
        $BtnDetails.ForeColor = $inFg
        $BtnDetails.Font      = $FontRegular
        $BtnDetails.FlatAppearance.BorderColor = $inBdr

        $BtnX12.BackColor = $actBg
        $BtnX12.ForeColor = $actFg
        $BtnX12.Font      = $FontBold
        $BtnX12.FlatAppearance.BorderColor = $actBg
    }
}

#endregion

#region Context-Driven UI Controller Functions

function Invoke-X12ViewerUpdateTabTitles {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $f837  = 0
    $f835  = 0
    if ($null -ne $state.Session) {
        foreach ($kv in $state.Session.LoadedFiles.Values) {
            if ($null -eq $kv) { continue }
            $ft = [string](Get-SafeProp $kv 'FileType' '837P')
            if ($ft -eq '835') { $f835++ } else { $f837++ }
        }
    }
    if ($null -ne $Ctx.Tab837P) {
        $Ctx.Tab837P.Text = "837P Claims ($f837)"
    }
    if ($null -ne $Ctx.Tab835) {
        $Ctx.Tab835.Text = "835 ERAs ($f835)"
    }
}

function Invoke-X12ViewerUpdateRemoveFileButton {
    param([Parameter(Mandatory)]$Ctx)

    if ($null -eq $Ctx.BtnRemoveFile) { return }
    if ($null -ne $Ctx.TabControl -and $Ctx.TabControl.SelectedTab -eq $Ctx.Tab835) {
        $Ctx.BtnRemoveFile.Enabled = ($null -ne $Ctx.FileFilter835 -and $Ctx.FileFilter835.SelectedIndex -gt 0)
    } else {
        $Ctx.BtnRemoveFile.Enabled = ($null -ne $Ctx.FileFilter -and $Ctx.FileFilter.SelectedIndex -gt 0)
    }
}

#region 837P Controllers (Preview Modes, COB Toggle, Pop-Out/Pop-In, Filters, Sort, CMS-1500)

function Invoke-X12ViewerSetPreviewMode {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Details', 'X12')][string]$Mode
    )

    $Ctx.State.PreviewMode = $Mode
    Update-X12ViewerModeButtons `
        -BtnDetails  $Ctx.BtnModeDetails `
        -BtnX12      $Ctx.BtnModeX12 `
        -Mode        $Mode `
        -FontRegular $Ctx.FontRegular `
        -FontBold    $Ctx.FontBold

    if ($Mode -eq 'Details') {
        $Ctx.PreviewBox.Visible     = $false
        $Ctx.DetailPanel837.Visible = $true
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
    } else {
        $Ctx.DetailPanel837.Visible = $false
        $Ctx.PreviewBox.Visible     = $true
    }
}

function Invoke-X12ViewerToggleCob {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.SelectedDetail) { return }
    $hasCob = ($null -ne $state.SelectedDetail.PSObject.Properties['COB'] -and @($state.SelectedDetail.COB).Count -gt 0)
    if (-not $hasCob) { return }

    $state.CobExpanded = -not $state.CobExpanded
    Invoke-X12ViewerUpdateCobVisual -Ctx $Ctx
}

function Invoke-X12ViewerUpdateCobVisual {
    param(
        [Parameter(Mandatory)]$Ctx,
        [switch]$SkipWidthSync
    )

    $state   = $Ctx.State
    $detail  = $state.SelectedDetail
    $summary = $state.SelectedClaim

    if ($null -eq $detail -or $null -eq $summary) {
        $Ctx.DetailCobCard837.Visible = $false
        return
    }

    $cobList = @(if ($null -ne $detail.PSObject.Properties['COB']) { $detail.COB })
    if ($cobList.Count -eq 0) {
        $Ctx.DetailCobCard837.Visible = $false
        return
    }

    $Ctx.DetailCobCard837.Visible = $true
    $priorPaid = [decimal]0
    foreach ($cob in $cobList) {
        $pAmt = Get-SafeProp $cob 'PayerPaidAmount' $null
        if ($null -ne $pAmt) { $priorPaid += [decimal]$pAmt }
    }

    $tri  = if ($state.CobExpanded) { $script:SymDownArrow } else { $script:SymRightTri }
    $hint = if ($state.CobExpanded) { '[Click to Collapse]' } else { '[Click to Expand]' }
    $em   = $script:SymEmDash
    $paidStr = "{0:C2}" -f $priorPaid

    if ([bool](Get-SafeProp $summary 'IsSecondaryOrHigher' $false)) {
        $Ctx.DetailCobHeader837.Text = ("  {0}  Prior Payer / COB Details ({1} payer(s) {2} Prior Paid: {3})   {4}" -f `
            $tri, $cobList.Count, $em, $paidStr, $hint)
    } else {
        $Ctx.DetailCobHeader837.Text = ("  {0}  Supplemental Coverage / COB Details ({1} payer(s) {2} Other Payer Paid: {3})   {4}" -f `
            $tri, $cobList.Count, $em, $paidStr, $hint)
    }

    $Ctx.DetailCobBody837.Visible = [bool]$state.CobExpanded
    if (-not $SkipWidthSync) {
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
    }
}

function Invoke-X12ViewerDockBackPopOut {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if (-not $state.IsPoppedOut) { return }

    $state.IsPoppedOut = $false
    $pf = $state.PopOutForm
    $state.PopOutForm = $null

    $hostPanel = $Ctx.PreviewHost
    $split     = $Ctx.SplitMain

    if ($null -ne $pf -and -not $pf.IsDisposed -and $pf.Controls.Contains($hostPanel)) {
        $pf.Controls.Remove($hostPanel)
    }
    if (-not $split.IsDisposed -and -not $split.Panel2.Controls.Contains($hostPanel)) {
        $hostPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
        $split.Panel2.Controls.Add($hostPanel)
    }
    if (-not $split.IsDisposed) {
        $split.Panel2Collapsed = $false
    }

    $Ctx.BtnPopOut.Text = $script:SymPopOut
    if ($null -ne $Ctx.ToolTip) {
        $Ctx.ToolTip.SetToolTip($Ctx.BtnPopOut, 'Pop out pane into floating window')
    }
    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
}

function Invoke-X12ViewerTogglePopOut {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($state.IsPoppedOut) {
        $oldForm = $state.PopOutForm
        Invoke-X12ViewerDockBackPopOut -Ctx $Ctx
        if ($null -ne $oldForm -and -not $oldForm.IsDisposed) {
            try { $oldForm.Close() } catch { }
            try { $oldForm.Dispose() } catch { }
        }
        return
    }

    $split     = $Ctx.SplitMain
    $hostPanel = $Ctx.PreviewHost

    $popForm = [System.Windows.Forms.Form]::new()
    $invSuffix = if ($null -ne $state.SelectedClaim -and $state.SelectedClaim.Invoice) { " ($($state.SelectedClaim.Invoice))" } else { '' }
    $popForm.Text = "Claim Details $($script:SymEmDash) 837P$invSuffix"
    $popForm.Size = [System.Drawing.Size]::new(1120, 520)
    $popForm.MinimumSize = [System.Drawing.Size]::new(760, 360)
    $popForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $popForm.Font = $Ctx.FontRegular
    $popForm.BackColor = [System.Drawing.Color]::White
    if ($null -ne $Ctx.Form -and $null -ne $Ctx.Form.Icon) {
        try { $popForm.Icon = $Ctx.Form.Icon } catch { }
    }
    $popForm.Tag = $Ctx

    $split.Panel2.Controls.Remove($hostPanel)
    $hostPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $popForm.Controls.Add($hostPanel)
    $split.Panel2Collapsed = $true

    $state.IsPoppedOut = $true
    $state.PopOutForm  = $popForm

    $Ctx.BtnPopOut.Text = $script:SymPopIn
    if ($null -ne $Ctx.ToolTip) {
        $Ctx.ToolTip.SetToolTip($Ctx.BtnPopOut, 'Dock pane back into main window')
    }

    $popForm.add_FormClosing({
        param($sender, $e)
        Invoke-X12ViewerDockBackPopOut -Ctx $sender.Tag
    })

    if ($Ctx.Form.Visible) {
        $popForm.Show($Ctx.Form)
    } else {
        try { $popForm.Owner = $Ctx.Form } catch { }
    }
    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
}

function Invoke-X12ViewerRenderPreview {
    param([Parameter(Mandatory)]$Ctx)

    $state   = $Ctx.State
    $detail  = $state.SelectedDetail
    $summary = $state.SelectedClaim
    $refs    = $Ctx.DetailRefs837

    if ($null -eq $detail -or $null -eq $summary) {
        $Ctx.PreviewTitle.Text = 'Select a claim above to inspect details'
        if ($null -ne $Ctx.BtnOpenCms1500) { $Ctx.BtnOpenCms1500.Enabled = $false }
        if ($null -ne $Ctx.BtnJumpTo835)   { $Ctx.BtnJumpTo835.Visible   = $false }
        $Ctx.PreviewBox.Text = ''
        $refs.EmptyLabel.Visible = $true
        $Ctx.DetailStack837.Visible = $false
        if ($state.IsPoppedOut -and $null -ne $state.PopOutForm -and -not $state.PopOutForm.IsDisposed) {
            $state.PopOutForm.Text = "Claim Details $($script:SymEmDash) 837P"
        }
        return
    }

    if ($null -ne $Ctx.BtnOpenCms1500) { $Ctx.BtnOpenCms1500.Enabled = $true }
    if ($null -ne $Ctx.BtnJumpTo835) {
        $m835 = @(Get-X12ViewerMatchingCounterparts -Session $state.Session -Invoice $summary.Invoice -TargetFileType '835')
        if ($m835.Count -gt 0) {
            $Ctx.BtnJumpTo835.Text    = "Jump to 835 ($($m835.Count))"
            $Ctx.BtnJumpTo835.Visible = $true
        } else {
            $Ctx.BtnJumpTo835.Visible = $false
        }
    }
    $refs.EmptyLabel.Visible = $false
    $Ctx.DetailStack837.Visible = $true

    $filingShort = Get-X12FilingShortCode -ClaimSummary $summary
    $filingDesc  = if ($filingShort -and $summary.FilingOrder) { "$filingShort - $($summary.FilingOrder)" } elseif ($summary.FilingOrder) { $summary.FilingOrder } else { $filingShort }
    $icnPart     = if ($summary.DisplayICN) { "  |  ICN: $($summary.DisplayICN)" } else { '' }
    $Ctx.PreviewTitle.Text = ("Invoice: {0}  |  {1}  |  {2}  |  Charges: {3:C2}{4}" -f `
        $summary.Invoice, $summary.PatientName, $filingDesc, [decimal]$summary.TotalCharge, $icnPart)

    if ($state.IsPoppedOut -and $null -ne $state.PopOutForm -and -not $state.PopOutForm.IsDisposed) {
        $state.PopOutForm.Text = "Claim Details $($script:SymEmDash) 837P ($($summary.Invoice))"
    }

    $Ctx.DetailPanel837.SuspendLayout()
    $Ctx.DetailStack837.SuspendLayout()
    try {
        # 1. Primary Claim Summary Card (NO CMS-1500 Box Numbers!)
        $payName = [string](Get-SafeProp $detail.Payer 'FormattedName' $summary.PayerName)
        $payId   = [string](Get-SafeProp $detail.Payer 'Id' $summary.PayerId)
        $cfi     = [string](Get-SafeProp $summary 'ClaimFilingIndicator' '')
        $cfiPart = if ($cfi) { " ($cfi)" } else { '' }
        $refs.PayerStripLabel.Text = "Payer: $payName$(if ($payId) { "  [ID: $payId]" })  |  Filing: $filingDesc$cfiPart"

        $payAddrParts = @(@((Get-SafeProp $detail.Payer 'Address1'), (Get-SafeProp $detail.Payer 'City'), (Get-SafeProp $detail.Payer 'State'), (Get-SafeProp $detail.Payer 'Zip')) | Where-Object { $_ })
        if ($payAddrParts.Count -gt 0) {
            $refs.PayerAddrLabel.Text = "Address: $($payAddrParts -join ', ')"
            $refs.PayerAddrLabel.Visible = $true
        } else {
            $refs.PayerAddrLabel.Text = ''
            $refs.PayerAddrLabel.Visible = $false
        }

        # Col 1: Patient & Member
        $subName = [string](Get-SafeProp $detail.Subscriber 'FormattedName' $summary.MemberName)
        $subId   = [string](Get-SafeProp $detail.Subscriber 'Id' $summary.MemberId)
        $subDmg  = Get-SafeProp $detail.Subscriber 'Demographics' $null
        $patObj  = if ($null -ne $detail.PSObject.Properties['Patient']) { $detail.Patient } else { $detail.Subscriber }
        $patDmg  = Get-SafeProp $patObj 'Demographics' $subDmg
        $patDob  = [string](Get-SafeProp $patDmg 'BirthDate' '')
        $patSex  = [string](Get-SafeProp $patDmg 'Gender' '')
        $dobSex  = @($patDob, $patSex | Where-Object { $_ }) -join '  |  '
        $grpNo   = [string](Get-SafeProp (Get-SafeProp $detail.Subscriber 'SBR' $null) 'GroupOrPolicyNumber' '')

        Set-X12ViewerKvRow -RowRef $refs.KvPatient  -Value $summary.PatientName
        Set-X12ViewerKvRow -RowRef $refs.KvDobSex   -Value $dobSex -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvRel      -Value $summary.PatientRelationship
        Set-X12ViewerKvRow -RowRef $refs.KvMember   -Value $subName
        Set-X12ViewerKvRow -RowRef $refs.KvMemberId -Value $subId
        Set-X12ViewerKvRow -RowRef $refs.KvGroup    -Value $grpNo -HideWhenEmpty

        # Col 2: Providers
        $bpName  = [string](Get-SafeProp $detail.BillingProvider 'FormattedName' $summary.BillingProviderName)
        $bpNpi   = [string](Get-SafeProp $detail.BillingProvider 'Id' $summary.BillingProviderNpi)
        $bpTax   = [string](Get-SafeProp $summary 'BillingProviderTaxId' '')
        $bpDisp  = if ($bpNpi) { "$bpName  [NPI: $bpNpi]" } else { $bpName }

        $clmProvs = if ($null -ne $detail.PSObject.Properties['ClaimProviders']) { $detail.ClaimProviders } else { $null }
        $rendObj  = Get-SafeProp $clmProvs 'RenderingProvider' $null
        $facObj   = Get-SafeProp $clmProvs 'ServiceFacility' $null
        $refObj   = Get-SafeProp $clmProvs 'ReferringProvider' $null

        $rendDisp = if ($null -ne $rendObj) {
            $rn = [string](Get-SafeProp $rendObj 'FormattedName' '')
            $ri = [string](Get-SafeProp $rendObj 'Id' '')
            if ($ri) { "$rn  [NPI: $ri]" } else { $rn }
        } else { '' }
        $facDisp = if ($null -ne $facObj) {
            $fn = [string](Get-SafeProp $facObj 'FormattedName' '')
            $fi = [string](Get-SafeProp $facObj 'Id' '')
            if ($fi) { "$fn  [NPI: $fi]" } else { $fn }
        } else { '' }
        $refDisp = if ($null -ne $refObj) {
            $rfn = [string](Get-SafeProp $refObj 'FormattedName' '')
            $rfi = [string](Get-SafeProp $refObj 'Id' '')
            if ($rfi) { "$rfn  [NPI: $rfi]" } else { $rfn }
        } else { '' }

        Set-X12ViewerKvRow -RowRef $refs.KvBilling   -Value $bpDisp
        Set-X12ViewerKvRow -RowRef $refs.KvTaxId     -Value $bpTax -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvRendering -Value $rendDisp -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvFacility  -Value $facDisp -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvReferring -Value $refDisp -HideWhenEmpty

        # Col 3: Claim & Clinical
        $freqDisp = if ($summary.FrequencyLabel) { "$($summary.FrequencyCode) - $($summary.FrequencyLabel)" } else { $summary.FrequencyCode }
        $patPaid  = Get-SafeProp $detail.Claim 'PatientAmountPaid' $null
        $patPaidS = if ($null -ne $patPaid) { "{0:C2}" -f [decimal]$patPaid } else { '' }
        $mrn      = [string](Get-SafeProp $detail.Claim 'MedicalRecordNumber' '')
        $auth     = [string](Get-SafeProp $detail.Claim 'PriorAuthorization' '')
        $mrnAuthParts = [System.Collections.Generic.List[string]]::new()
        if ($mrn)  { $mrnAuthParts.Add("MRN: $mrn") }
        if ($auth) { $mrnAuthParts.Add("Auth: $auth") }

        $dxList = @(Get-SafeProp $detail.Claim 'Diagnoses' @())
        $dxFormatted = if ($dxList.Count -gt 0) {
            ($dxList | ForEach-Object { "[$($_.Pointer)] $($_.FormattedCode)" }) -join ',  '
        } else { '' }

        Set-X12ViewerKvRow -RowRef $refs.KvPos      -Value $summary.PlaceOfService
        Set-X12ViewerKvRow -RowRef $refs.KvFreq     -Value $freqDisp
        # ICN shown ONLY when FrequencyCode != '1'
        $icnDisplay = if ($summary.FrequencyCode -ne '1' -and $summary.DisplayICN) { [string]$summary.DisplayICN } else { '' }
        Set-X12ViewerKvRow -RowRef $refs.KvIcn      -Value $icnDisplay -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvPatPaid  -Value $patPaidS -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvMrnAuth  -Value ($mrnAuthParts -join '  |  ') -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvDx       -Value $dxFormatted -HideWhenEmpty

        # Remarks callout (NTE)
        $notes = @(Get-SafeProp $detail.Claim 'Notes' @())
        if ($notes.Count -gt 0) {
            $noteTxt = ($notes | ForEach-Object { "[$($_.Code)] $($_.Text)" }) -join '  |  '
            $refs.RemarksLabel.Text = "Remarks: $noteTxt"
            $refs.RemarksPanel.Visible = $true
        } else {
            $refs.RemarksLabel.Text = ''
            $refs.RemarksPanel.Visible = $false
        }

        # Parser notes (Blank NM101 warnings)
        $bWarns = @(if ($null -ne $detail.PSObject.Properties['BlankEntityWarnings']) { $detail.BlankEntityWarnings })
        if ($bWarns.Count -gt 0) {
            $bwTxt = ($bWarns | ForEach-Object { [string](Get-SafeProp $_ 'RawSegment' '') }) -join '  |  '
            $refs.ParserWarnLabel.Text = "Parser Note (Blank NM101 tolerated): $bwTxt"
            $refs.ParserWarnPanel.Visible = $true
        } else {
            $refs.ParserWarnLabel.Text = ''
            $refs.ParserWarnPanel.Visible = $false
        }

        # 2. Claim Line Details Grid (including 2420A Rendering Provider & 2410 NDC/Drug)
        $svcLines = @($detail.ServiceLines)
        $refs.LinesHeaderLabel.Text = ("Claim Line Details ({0} line(s) {1} Total Charges: {2:C2})" -f `
            $svcLines.Count, $script:SymEmDash, [decimal]$summary.TotalCharge)

        $dgvLines = $Ctx.DetailLinesGrid837
        $dgvLines.Rows.Clear()
        foreach ($sl in $svcLines) {
            $ln   = [string](Get-SafeProp $sl 'LineNumber' '')
            $dos  = [string](Get-SafeProp $sl 'ServiceDate' '')
            $lpos = [string](Get-SafeProp $sl 'PlaceOfService' $summary.PlaceOfService)
            $proc = [string](Get-SafeProp $sl 'ProcedureCode' '')
            $mods = @(Get-SafeProp $sl 'Modifiers' @())
            $procDisplay = if ($mods.Count -gt 0) { "$proc : $($mods -join ', ')" } else { $proc }
            $units = Format-X12CompactDecimal (Get-SafeProp $sl 'Units' 0)
            $chg   = "{0:C2}" -f [decimal](Get-SafeProp $sl 'ChargeAmount' 0)
            $resDx = @(Get-SafeProp $sl 'ResolvedDiagnoses' @())
            $dxStr = if ($resDx.Count -gt 0) { $resDx -join ', ' } else { (@(Get-SafeProp $sl 'DiagnosisPointers' @()) -join ',') }

            # Line-level 2420A Rendering Provider
            $slProvs = Get-SafeProp $sl 'Providers' $null
            $slRend  = Get-SafeProp $slProvs 'RenderingProvider' $null
            $slRendStr = ''
            if ($null -ne $slRend) {
                $srName = [string](Get-SafeProp $slRend 'FormattedName' '')
                $srId   = [string](Get-SafeProp $slRend 'Id' '')
                if ($srName -and $srId) { $slRendStr = "$srName [$srId]" }
                elseif ($srName)        { $slRendStr = $srName }
                elseif ($srId)          { $slRendStr = "[$srId]" }
            }

            # Line-level 2410 NDC / Drug
            $drug = Get-SafeProp $sl 'Drug' $null
            $ndcStr = ''
            if ($null -ne $drug) {
                $ndcCode = [string](Get-SafeProp $drug 'NdcCode' '')
                if ($ndcCode) {
                    $dq = [string](Get-SafeProp $drug 'Quantity' '')
                    $du = [string](Get-SafeProp $drug 'UnitOfMeasure' '')
                    if ($dq) {
                        $ndcStr = if ($du) { "$ndcCode ($dq $du)" } else { "$ndcCode ($dq)" }
                    } else {
                        $ndcStr = $ndcCode
                    }
                }
            }

            # Line Notes + Line 2430 COB badge
            $ex = [System.Collections.Generic.List[string]]::new()
            $lNotes = @(Get-SafeProp $sl 'Notes' @())
            if ($lNotes.Count -gt 0) {
                $ex.Add((($lNotes | ForEach-Object { [string](Get-SafeProp $_ 'Text' '') }) | Where-Object { $_ }) -join '; ')
            }
            $adjs = @(Get-SafeProp $sl 'Adjudications' @())
            if ($adjs.Count -gt 0) {
                $paidSum = [decimal]0
                foreach ($adjItem in $adjs) {
                    $paidSum += [decimal](Get-SafeProp $adjItem 'PaidAmount' 0)
                }
                $ex.Add(("[COB Paid: {0:C2}]" -f $paidSum))
            }

            [void]$dgvLines.Rows.Add($ln, $dos, $lpos, $procDisplay, $units, $chg, $dxStr, $slRendStr, $ndcStr, ($ex -join ' | '))
        }
        $calcH = 26 + ($dgvLines.Rows.Count * 24) + 18
        $dgvLines.Height = [Math]::Min(240, [Math]::Max(78, $calcH))
        $dgvLines.ClearSelection()

        # 3. Expandable COB / Prior Payer Section BELOW Claim Line Details (collapsed by default!)
        $cobList = @(if ($null -ne $detail.PSObject.Properties['COB']) { $detail.COB })
        if ($cobList.Count -gt 0) {
            $cobSb = [System.Text.StringBuilder]::new(512)
            foreach ($cob in $cobList) {
                $sbr    = Get-SafeProp $cob 'SBR' $null
                $op     = Get-SafeProp $cob 'OtherPayer' $null
                $seqLbl = [string](Get-SafeProp $sbr 'PayerSequenceLabel' '')
                $opName = [string](Get-SafeProp $op 'FormattedName' '(unknown payer)')
                $opId   = [string](Get-SafeProp $op 'Id' '')
                $paid   = Get-SafeProp $cob 'PayerPaidAmount' $null
                $remPat = Get-SafeProp $cob 'RemainingPatientLiability' $null
                $nonCov = Get-SafeProp $cob 'NonCoveredAmount' $null
                $adjDt  = [string](Get-SafeProp $cob 'AdjudicationDate' '')

                $cParts = [System.Collections.Generic.List[string]]::new()
                if ($adjDt)            { $cParts.Add("Adj Date: $adjDt") }
                if ($null -ne $paid)   { $cParts.Add("Paid: $("{0:C2}" -f [decimal]$paid)") }
                if ($null -ne $remPat) { $cParts.Add("Rem Pat Liab: $("{0:C2}" -f [decimal]$remPat)") }
                if ($null -ne $nonCov) { $cParts.Add("Non-Cov: $("{0:C2}" -f [decimal]$nonCov)") }

                $seqTag = if ($seqLbl) { "[$seqLbl] " } else { '' }
                $idTag  = if ($opId) { " [ID: $opId]" } else { '' }
                [void]$cobSb.AppendLine(("{0}{1}{2}{3}" -f $seqTag, $opName, $idTag, $(if ($cParts.Count -gt 0) { "  |  " + ($cParts -join '  |  ') } else { '' })))

                $casList = @(Get-SafeProp $cob 'Adjustments' @())
                if ($casList.Count -gt 0) {
                    $casParts = [System.Collections.Generic.List[string]]::new()
                    foreach ($cas in $casList) {
                        $casParts.Add(("{0}-{1}: {2:C2}" -f $cas.GroupCode, $cas.ReasonCode, [decimal]$cas.Amount))
                    }
                    [void]$cobSb.AppendLine("    Claim CAS: $($casParts -join ',  ')")
                }
                $moa = Get-SafeProp $cob 'MOA' $null
                if ($null -ne $moa) {
                    $rcs = @(Get-SafeProp $moa 'RemarkCodes' @())
                    if ($rcs.Count -gt 0) {
                        [void]$cobSb.AppendLine("    MOA Remarks: $($rcs -join ', ')")
                    }
                }
            }
            $refs.CobPayersLabel.Text = $cobSb.ToString().TrimEnd()

            # Line-level 2430 COB adjudications mini-grid
            $dgvCob = $Ctx.DetailCobGrid837
            $dgvCob.Rows.Clear()
            foreach ($sl in $svcLines) {
                $adjs = @(Get-SafeProp $sl 'Adjudications' @())
                foreach ($a in $adjs) {
                    $casParts = [System.Collections.Generic.List[string]]::new()
                    foreach ($ac in @(Get-SafeProp $a 'Adjustments' @())) {
                        $casParts.Add(("{0}-{1}: {2:C2}" -f (Get-SafeProp $ac 'GroupCode'), (Get-SafeProp $ac 'ReasonCode'), [decimal](Get-SafeProp $ac 'Amount' 0)))
                    }
                    [void]$dgvCob.Rows.Add(
                        [string](Get-SafeProp $sl 'LineNumber' ''),
                        [string](Get-SafeProp $sl 'ProcedureCode' ''),
                        [string](Get-SafeProp $a 'OtherPayerId' ''),
                        ("{0:C2}" -f [decimal](Get-SafeProp $a 'PaidAmount' 0)),
                        [string](Get-SafeProp $a 'AdjudicationDate' ''),
                        ($casParts -join ', ')
                    )
                }
            }
            if ($dgvCob.Rows.Count -gt 0) {
                $refs.CobLinesTitleLabel.Visible = $true
                $dgvCob.Visible = $true
                $dgvCob.Height = [Math]::Min(180, [Math]::Max(68, 26 + ($dgvCob.Rows.Count * 24) + 16))
                $dgvCob.ClearSelection()
            } else {
                $refs.CobLinesTitleLabel.Visible = $false
                $dgvCob.Visible = $false
            }
        }
        Invoke-X12ViewerUpdateCobVisual -Ctx $Ctx -SkipWidthSync
    } finally {
        $Ctx.DetailStack837.ResumeLayout($true)
        $Ctx.DetailPanel837.ResumeLayout($true)
    }

    # 4. Populate ANSI X12 RichTextBox (clean raw claim segments)
    $rawSegs = @(Get-SafeProp $detail 'RawClaimSegments' @())
    $x12Sb = [System.Text.StringBuilder]::new(1024)
    [void]$x12Sb.AppendLine(("ANSI X12 837P RAW CLAIM SEGMENTS {0} Invoice: {1} ({2} segments)" -f $script:SymEmDash, $summary.Invoice, $rawSegs.Count))
    [void]$x12Sb.AppendLine(("-" * 96))
    foreach ($rs in $rawSegs) {
        [void]$x12Sb.AppendLine("$rs~")
    }
    $Ctx.PreviewBox.Text = $x12Sb.ToString()
    $Ctx.PreviewBox.SelectionStart = 0
    $Ctx.PreviewBox.ScrollToCaret()

    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel837 -Stack $Ctx.DetailStack837
}

function Invoke-X12ViewerLoadSelectedClaim {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $dgv   = $Ctx.Grid

    if ($dgv.SelectedRows.Count -eq 0) {
        $state.SelectedClaim  = $null
        $state.SelectedDetail = $null
        Invoke-X12ViewerRenderPreview -Ctx $Ctx
        return
    }

    $idx = $dgv.SelectedRows[0].Index
    if ($idx -lt 0 -or $idx -ge $state.FilteredClaims.Count) { return }

    $claimSum = $state.FilteredClaims[$idx]
    if ($null -ne $state.SelectedClaim -and
        $state.SelectedClaim.FileId -eq $claimSum.FileId -and
        $state.SelectedClaim.ClaimIndex -eq $claimSum.ClaimIndex) {
        return
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $segs    = Get-X12SessionSegments -Session $state.Session -FileId $claimSum.FileId
        $fileIdx = $state.Session.LoadedFiles[$claimSum.FileId]
        $detail  = ConvertFrom-X12837PClaimDetail -ClaimSummary $claimSum -Segments $segs -Delimiters $fileIdx.Delimiters
        $sw.Stop()

        $state.SelectedClaim  = $claimSum
        $state.SelectedDetail = $detail
        $state.CobExpanded    = $false # Always collapsed until clicked
        Invoke-X12ViewerRenderPreview -Ctx $Ctx
        $Ctx.StatusLabel.Text = ("Loaded Tier 2 detail for Invoice {0} in {1:N1} ms." -f $claimSum.Invoice, $sw.Elapsed.TotalMilliseconds)
    } catch {
        $Ctx.StatusLabel.Text = "Error loading claim detail: $($_.Exception.Message)"
    }
}

function Invoke-X12ViewerApplySort {
    param([Parameter(Mandatory)]$Ctx)

    $state   = $Ctx.State
    $dgv     = $Ctx.Grid
    $colName = $state.SortColumn
    $asc     = [bool]$state.SortAscending

    if ($state.FilteredClaims.Count -gt 1) {
        $propName = switch ($colName) {
            'EarliestDos'     { 'EarliestDosIso' }
            'FilingOrderCode' { 'FilingOrderCode' }
            default           { $colName }
        }
        Sort-X12ObjectListFast -List $state.FilteredClaims -PropertyName $propName -Ascending $asc
    }

    Update-X12ViewerSortHeaders -Grid $dgv -SortColumn $colName -Ascending $asc
}

function Invoke-X12ViewerApplyFilters {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $dgv   = $Ctx.Grid
    if ($null -eq $state.Session) { return }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $q = $Ctx.SearchBox.Text.Trim()
    $selectedFileText = if ($Ctx.FileFilter.SelectedIndex -gt 0) { [string]$Ctx.FileFilter.SelectedItem } else { '' }
    $fileNameFilter = if ($selectedFileText) { ($selectedFileText -replace '\s+\(\d+\s+claims\)$', '') } else { '' }

    $selectedPayerText = if ($Ctx.PayerFilter.SelectedIndex -gt 0) { [string]$Ctx.PayerFilter.SelectedItem } else { '' }
    $payerFilter = if ($selectedPayerText) { ($selectedPayerText -replace '\s+\(\d+\)$', '') } else { '' }

    $comp   = [System.StringComparison]::OrdinalIgnoreCase
    $claims = $state.Session.Claims837P
    $blobs  = $state.Session.SearchBlobs837P
    $useBlobs = ($null -ne $blobs -and $blobs.Count -eq $claims.Count)
    $hasQ   = (-not [string]::IsNullOrEmpty($q))
    $hasF   = (-not [string]::IsNullOrEmpty($fileNameFilter))
    $hasP   = (-not [string]::IsNullOrEmpty($payerFilter))

    $state.FilteredClaims.Clear()
    $shownCharges = [decimal]0
    $uniquePayers = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $cnt = $claims.Count
    for ($i = 0; $i -lt $cnt; $i++) {
        $c = $claims[$i]
        if ($hasF -and -not [string]::Equals($c.FileName, $fileNameFilter, $comp)) { continue }
        if ($hasP -and -not [string]::Equals($c.PayerName, $payerFilter, $comp)) { continue }
        if ($hasQ) {
            if ($useBlobs) {
                if ($blobs[$i].IndexOf($q, $comp) -lt 0) { continue }
            } else {
                $hit = ($c.Invoice.IndexOf($q, $comp) -ge 0) -or
                       ($c.PatientName.IndexOf($q, $comp) -ge 0) -or
                       ($c.MemberName.IndexOf($q, $comp) -ge 0) -or
                       ($c.MemberId.IndexOf($q, $comp) -ge 0)
                if (-not $hit) { continue }
            }
        }
        $state.FilteredClaims.Add($c)
        $shownCharges += [decimal]$c.TotalCharge
        if ($c.PayerName) { [void]$uniquePayers.Add($c.PayerName) }
    }

    Invoke-X12ViewerApplySort -Ctx $Ctx

    $prevSuppress = $state.SuppressEvents
    $state.SuppressEvents = $true
    try {
        $dgv.RowCount = 0
        $dgv.RowCount = $state.FilteredClaims.Count
        $dgv.Invalidate()
    } finally {
        $state.SuppressEvents = $prevSuppress
    }

    Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx
    Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx

    # Update Payer / Summary Banner (in-memory cache size — zero disk I/O!)
    $totalLoaded = $claims.Count
    $fileCnt = 0
    foreach ($lf in $state.Session.LoadedFiles.Values) {
        if ($null -ne $lf -and (Get-SafeProp $lf 'FileType' '837P') -ne '835') { $fileCnt++ }
    }
    $cacheKb = Get-X12ViewerCacheKb -CacheRoot $state.CacheRoot -FileType '837P' -Session $state.Session

    if ($fileCnt -eq 0) {
        $Ctx.SummaryBanner.Text = 'No files loaded. Drag and drop 837P or 835 files onto this window or click "+ Add Files..."'
    } else {
        $payerSummary = if ($uniquePayers.Count -eq 1) {
            $onlyPayer = @($uniquePayers)[0]
            "Payer: $onlyPayer"
        } elseif ($uniquePayers.Count -eq 0) {
            'Payer: (none matching)'
        } else {
            "Payers: $($uniquePayers.Count) distinct"
        }
        $Ctx.SummaryBanner.Text = ("Showing {0:N0} of {1:N0} claims  |  Total Charges: {2:C2}  |  {3}  |  {4} file(s) in local cache ({5:N1} KB)" -f `
            $state.FilteredClaims.Count, $totalLoaded, $shownCharges, $payerSummary, $fileCnt, $cacheKb)
    }

    $sw.Stop()
    $Ctx.StatusLabel.Text = ("Filter updated in {0:N1} ms ({1:N0} claims shown)." -f $sw.Elapsed.TotalMilliseconds, $state.FilteredClaims.Count)

    if ($state.FilteredClaims.Count -gt 0) {
        $row0 = $state.FilteredClaims[0]
        $sameSelection = ($null -ne $state.SelectedClaim -and $null -ne $state.SelectedDetail -and
            $state.SelectedClaim.FileId -eq $row0.FileId -and $state.SelectedClaim.ClaimIndex -eq $row0.ClaimIndex)
        $prevSuppress2 = $state.SuppressEvents
        $state.SuppressEvents = $true
        try {
            $dgv.ClearSelection()
            $dgv.Rows[0].Selected = $true
        } finally {
            $state.SuppressEvents = $prevSuppress2
        }
        if (-not $sameSelection) {
            $state.SelectedClaim = $null
            Invoke-X12ViewerLoadSelectedClaim -Ctx $Ctx
        }
    } else {
        $state.SelectedClaim = $null
        $state.SelectedDetail = $null
        Invoke-X12ViewerRenderPreview -Ctx $Ctx
    }
}

function Invoke-X12ViewerRefreshDropdowns {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.Session) { return }

    $state.SuppressEvents = $true
    try {
        $prevFile  = if ($Ctx.FileFilter.SelectedItem)  { [string]$Ctx.FileFilter.SelectedItem } else { '' }
        $prevPayer = if ($Ctx.PayerFilter.SelectedItem) { [string]$Ctx.PayerFilter.SelectedItem } else { '' }

        $files837 = @($state.Session.LoadedFiles.Values | Where-Object { (Get-SafeProp $_ 'FileType' '837P') -eq '837P' } | Sort-Object FileName)

        $Ctx.FileFilter.Items.Clear()
        [void]$Ctx.FileFilter.Items.Add("All Loaded Files ($($files837.Count))")
        foreach ($kv in $files837) {
            [void]$Ctx.FileFilter.Items.Add("$($kv.FileName) ($($kv.ClaimCount) claims)")
        }
        $fileIdx = $Ctx.FileFilter.Items.IndexOf($prevFile)
        $Ctx.FileFilter.SelectedIndex = if ($fileIdx -ge 0) { $fileIdx } else { 0 }

        $Ctx.PayerFilter.Items.Clear()
        [void]$Ctx.PayerFilter.Items.Add('All Payers')
        if ($state.Session.Claims837P.Count -gt 0) {
            $payerGroups = @($state.Session.Claims837P | Group-Object PayerName | Sort-Object Count -Descending)
            foreach ($pg in $payerGroups) {
                if ($pg.Name) {
                    [void]$Ctx.PayerFilter.Items.Add("$($pg.Name) ($($pg.Count))")
                }
            }
        }
        $payerIdx = $Ctx.PayerFilter.Items.IndexOf($prevPayer)
        $Ctx.PayerFilter.SelectedIndex = if ($payerIdx -ge 0) { $payerIdx } else { 0 }
    } finally {
        $state.SuppressEvents = $false
    }
}

function Invoke-X12ViewerOpenCms1500 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.SelectedClaim -or $null -eq $state.SelectedDetail) {
        Invoke-X12ViewerLoadSelectedClaim -Ctx $Ctx
    }
    if ($null -eq $state.SelectedClaim -or $null -eq $state.SelectedDetail) {
        $Ctx.StatusLabel.Text = 'Select an 837P claim to open in CMS-1500 View.'
        return
    }
    if (-not (Get-Command -Name 'Show-X12Cms1500Form' -ErrorAction SilentlyContinue)) {
        $Ctx.StatusLabel.Text = 'CMS-1500 View module (UI.Cms1500Form.ps1) is not loaded.'
        return
    }
    try {
        Show-X12Cms1500Form -ClaimSummary $state.SelectedClaim -ClaimDetail $state.SelectedDetail -Owner $Ctx.Form | Out-Null
        $Ctx.StatusLabel.Text = "Opened CMS-1500 View for Invoice $($state.SelectedClaim.Invoice)."
    } catch {
        $Ctx.StatusLabel.Text = "Error opening CMS-1500 View: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show(
            "Unable to open CMS-1500 View:`r`n$($_.Exception.Message)",
            'CMS-1500 View Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
}

#endregion

#region 835 Remittance Controllers (Preview Modes, PLB Toggle, Pop-Out/Pop-In, Filters, Sort, EOB)

function Invoke-X12ViewerSetPreviewMode835 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Details', 'X12')][string]$Mode
    )

    $Ctx.State.PreviewMode835 = $Mode
    Update-X12ViewerModeButtons `
        -BtnDetails  $Ctx.BtnModeDetails835 `
        -BtnX12      $Ctx.BtnModeX12835 `
        -Mode        $Mode `
        -FontRegular $Ctx.FontRegular `
        -FontBold    $Ctx.FontBold

    if ($Mode -eq 'Details') {
        $Ctx.PreviewBox835.Visible  = $false
        $Ctx.DetailPanel835.Visible = $true
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
    } else {
        $Ctx.DetailPanel835.Visible = $false
        $Ctx.PreviewBox835.Visible  = $true
    }
}

function Invoke-X12ViewerTogglePlb835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.SelectedDetail835) { return }
    $linkedPlb = @(Get-SafeProp $state.SelectedDetail835 'LinkedPlbAdjustments' @())
    if ($linkedPlb.Count -eq 0) { return }

    $state.PlbExpanded835 = -not $state.PlbExpanded835
    Invoke-X12ViewerUpdatePlbVisual835 -Ctx $Ctx
}

function Invoke-X12ViewerUpdatePlbVisual835 {
    param(
        [Parameter(Mandatory)]$Ctx,
        [switch]$SkipWidthSync
    )

    $state   = $Ctx.State
    $detail  = $state.SelectedDetail835
    $summary = $state.SelectedClaim835

    if ($null -eq $detail -or $null -eq $summary) {
        $Ctx.DetailPlbCard835.Visible = $false
        return
    }

    $linkedPlb = @(Get-SafeProp $detail 'LinkedPlbAdjustments' @())
    if ($linkedPlb.Count -eq 0) {
        $Ctx.DetailPlbCard835.Visible = $false
        return
    }

    $Ctx.DetailPlbCard835.Visible = $true
    $plbSum = [decimal]0
    foreach ($pi in $linkedPlb) {
        $plbSum += [decimal](Get-SafeProp $pi 'Amount' 0)
    }

    $tri  = if ($state.PlbExpanded835) { $script:SymDownArrow } else { $script:SymRightTri }
    $hint = if ($state.PlbExpanded835) { '[Click to Collapse]' } else { '[Click to Expand]' }

    $Ctx.DetailPlbHeader835.Text = ("  {0}  Claim-Linked Provider Adjustments / PLB ({1} item(s) {2} Net: {3:C2})   {4}" -f `
        $tri, $linkedPlb.Count, $script:SymEmDash, $plbSum, $hint)

    $Ctx.DetailPlbBody835.Visible = [bool]$state.PlbExpanded835
    if (-not $SkipWidthSync) {
        Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
    }
}

function Invoke-X12ViewerDockBackPopOut835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if (-not $state.IsPoppedOut835) { return }

    $state.IsPoppedOut835 = $false
    $pf = $state.PopOutForm835
    $state.PopOutForm835 = $null

    $hostPanel = $Ctx.PreviewHost835
    $split     = $Ctx.SplitMain835

    if ($null -ne $pf -and -not $pf.IsDisposed -and $pf.Controls.Contains($hostPanel)) {
        $pf.Controls.Remove($hostPanel)
    }
    if (-not $split.IsDisposed -and -not $split.Panel2.Controls.Contains($hostPanel)) {
        $hostPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
        $split.Panel2.Controls.Add($hostPanel)
    }
    if (-not $split.IsDisposed) {
        $split.Panel2Collapsed = $false
    }

    $Ctx.BtnPopOut835.Text = $script:SymPopOut
    if ($null -ne $Ctx.ToolTip) {
        $Ctx.ToolTip.SetToolTip($Ctx.BtnPopOut835, 'Pop out pane into floating window')
    }
    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
}

function Invoke-X12ViewerTogglePopOut835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($state.IsPoppedOut835) {
        $oldForm = $state.PopOutForm835
        Invoke-X12ViewerDockBackPopOut835 -Ctx $Ctx
        if ($null -ne $oldForm -and -not $oldForm.IsDisposed) {
            try { $oldForm.Close() } catch { }
            try { $oldForm.Dispose() } catch { }
        }
        return
    }

    $split     = $Ctx.SplitMain835
    $hostPanel = $Ctx.PreviewHost835

    $popForm = [System.Windows.Forms.Form]::new()
    $invSuffix = if ($null -ne $state.SelectedClaim835 -and $state.SelectedClaim835.Invoice) { " ($($state.SelectedClaim835.Invoice))" } else { '' }
    $popForm.Text = "Remittance Details $($script:SymEmDash) 835$invSuffix"
    $popForm.Size = [System.Drawing.Size]::new(1120, 520)
    $popForm.MinimumSize = [System.Drawing.Size]::new(760, 360)
    $popForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $popForm.Font = $Ctx.FontRegular
    $popForm.BackColor = [System.Drawing.Color]::White
    if ($null -ne $Ctx.Form -and $null -ne $Ctx.Form.Icon) {
        try { $popForm.Icon = $Ctx.Form.Icon } catch { }
    }
    $popForm.Tag = $Ctx

    $split.Panel2.Controls.Remove($hostPanel)
    $hostPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
    $popForm.Controls.Add($hostPanel)
    $split.Panel2Collapsed = $true

    $state.IsPoppedOut835 = $true
    $state.PopOutForm835  = $popForm

    $Ctx.BtnPopOut835.Text = $script:SymPopIn
    if ($null -ne $Ctx.ToolTip) {
        $Ctx.ToolTip.SetToolTip($Ctx.BtnPopOut835, 'Dock pane back into main window')
    }

    $popForm.add_FormClosing({
        param($sender, $e)
        Invoke-X12ViewerDockBackPopOut835 -Ctx $sender.Tag
    })

    if ($Ctx.Form.Visible) {
        $popForm.Show($Ctx.Form)
    } else {
        try { $popForm.Owner = $Ctx.Form } catch { }
    }
    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
}

function Invoke-X12ViewerRefreshCheckDropdown835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.Session -or $null -eq $Ctx.CheckFilter835) { return }

    $prevSuppress = $state.SuppressEvents
    $state.SuppressEvents = $true
    try {
        $prevCheck = $null
        if ($Ctx.CheckFilter835.SelectedIndex -gt 0 -and $Ctx.CheckFilter835.SelectedIndex -lt $state.CheckDropdownMap835.Count) {
            $prevCheck = $state.CheckDropdownMap835[$Ctx.CheckFilter835.SelectedIndex]
        }

        $selFileName = ''
        if ($Ctx.FileFilter835.SelectedIndex -gt 0 -and $Ctx.FileFilter835.SelectedIndex -lt $state.FileDropdownMap835.Count) {
            $selFileName = [string]$state.FileDropdownMap835[$Ctx.FileFilter835.SelectedIndex].FileName
        }

        $selPayer = ''
        if ($Ctx.PayerFilter835.SelectedIndex -gt 0) {
            $selPayer = ([string]$Ctx.PayerFilter835.SelectedItem) -replace '\s+\(\d+\)$', ''
        }

        $comp = [System.StringComparison]::OrdinalIgnoreCase
        $checks = [System.Collections.Generic.List[object]]::new()
        foreach ($chk in @($state.Session.Checks835)) {
            if ($null -eq $chk) { continue }
            if ($selFileName -and -not [string]::Equals([string](Get-SafeProp $chk 'FileName' ''), $selFileName, $comp)) { continue }
            if ($selPayer -and -not [string]::Equals([string](Get-SafeProp $chk 'PayerName' ''), $selPayer, $comp)) { continue }
            $checks.Add($chk)
        }

        $sortedChecks = @($checks | Sort-Object -Property @{ Expression = { Get-SafeProp $_ 'PaymentDateIso' '' }; Descending = $true }, @{ Expression = { Get-SafeProp $_ 'TraceNumber' '' } })

        $Ctx.CheckFilter835.Items.Clear()
        $state.CheckDropdownMap835.Clear()
        [void]$Ctx.CheckFilter835.Items.Add("All Checks ($($sortedChecks.Count))")
        $state.CheckDropdownMap835.Add($null)

        $restoreIdx = 0
        $i = 0
        foreach ($chk in $sortedChecks) {
            $i++
            $tr  = [string](Get-SafeProp $chk 'TraceNumber' '(no trace)')
            $dt  = [string](Get-SafeProp $chk 'PaymentDate' '')
            $amt = [decimal](Get-SafeProp $chk 'CheckAmount' 0)
            $lbl = "$tr $($script:SymMidDot) $dt ($("{0:C2}" -f $amt))"
            [void]$Ctx.CheckFilter835.Items.Add($lbl)
            $state.CheckDropdownMap835.Add($chk)

            if ($null -ne $prevCheck -and
                (Get-SafeProp $chk 'FileId' '') -eq (Get-SafeProp $prevCheck 'FileId' '') -and
                [int](Get-SafeProp $chk 'CheckIndex' -1) -eq [int](Get-SafeProp $prevCheck 'CheckIndex' -2)) {
                $restoreIdx = $i
            }
        }
        $Ctx.CheckFilter835.SelectedIndex = $restoreIdx
    } finally {
        $state.SuppressEvents = $prevSuppress
    }
}

function Invoke-X12ViewerRefreshDropdowns835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.Session) { return }

    $state.SuppressEvents = $true
    try {
        $prevFileId = ''
        if ($Ctx.FileFilter835.SelectedIndex -gt 0 -and $Ctx.FileFilter835.SelectedIndex -lt $state.FileDropdownMap835.Count) {
            $prevFileId = [string]$state.FileDropdownMap835[$Ctx.FileFilter835.SelectedIndex].FileId
        }
        $prevPayer  = if ($Ctx.PayerFilter835.SelectedItem)  { [string]$Ctx.PayerFilter835.SelectedItem } else { '' }
        $prevStatus = ''
        if ($Ctx.StatusFilter835.SelectedIndex -gt 0 -and $Ctx.StatusFilter835.SelectedIndex -lt $state.StatusDropdownMap835.Count) {
            $prevStatus = [string]$state.StatusDropdownMap835[$Ctx.StatusFilter835.SelectedIndex]
        }

        # 835 Files dropdown
        $files835 = @($state.Session.LoadedFiles.Values | Where-Object { (Get-SafeProp $_ 'FileType' '837P') -eq '835' } | Sort-Object FileName)
        $Ctx.FileFilter835.Items.Clear()
        $state.FileDropdownMap835.Clear()
        [void]$Ctx.FileFilter835.Items.Add("All 835 Files ($($files835.Count))")
        $state.FileDropdownMap835.Add($null)

        $fileRestoreIdx = 0
        $fi = 0
        foreach ($kv in $files835) {
            $fi++
            $chkCnt = [int](Get-SafeProp $kv 'CheckCount' 0)
            $clmCnt = [int](Get-SafeProp $kv 'ClaimCount' 0)
            [void]$Ctx.FileFilter835.Items.Add("$($kv.FileName) ($chkCnt chk, $clmCnt claims)")
            $state.FileDropdownMap835.Add($kv)
            if ($prevFileId -and $kv.FileId -eq $prevFileId) {
                $fileRestoreIdx = $fi
            }
        }
        $Ctx.FileFilter835.SelectedIndex = $fileRestoreIdx

        # 835 Payers dropdown
        $Ctx.PayerFilter835.Items.Clear()
        [void]$Ctx.PayerFilter835.Items.Add('All Payers')
        if ($state.Session.Claims835.Count -gt 0) {
            $payerGroups = @($state.Session.Claims835 | Group-Object PayerName | Sort-Object Count -Descending)
            foreach ($pg in $payerGroups) {
                if ($pg.Name) {
                    [void]$Ctx.PayerFilter835.Items.Add("$($pg.Name) ($($pg.Count))")
                }
            }
        }
        $payerIdx = $Ctx.PayerFilter835.Items.IndexOf($prevPayer)
        $Ctx.PayerFilter835.SelectedIndex = if ($payerIdx -ge 0) { $payerIdx } else { 0 }

        # 835 Status dropdown
        $Ctx.StatusFilter835.Items.Clear()
        $state.StatusDropdownMap835.Clear()
        [void]$Ctx.StatusFilter835.Items.Add('All Statuses')
        $state.StatusDropdownMap835.Add('')
        $statusRestoreIdx = 0
        if ($state.Session.Claims835.Count -gt 0) {
            $stGroups = @($state.Session.Claims835 | Group-Object ClaimStatusCode | Sort-Object Count -Descending)
            $si = 0
            foreach ($sg in $stGroups) {
                if (-not $sg.Name) { continue }
                $si++
                $firstObj = @($sg.Group)[0]
                $lbl = [string](Get-SafeProp $firstObj 'ClaimStatusLabel' '')
                $disp = if ($lbl) { "$($sg.Name) - $lbl ($($sg.Count))" } else { "$($sg.Name) ($($sg.Count))" }
                [void]$Ctx.StatusFilter835.Items.Add($disp)
                $state.StatusDropdownMap835.Add([string]$sg.Name)
                if ($prevStatus -and $sg.Name -eq $prevStatus) {
                    $statusRestoreIdx = $si
                }
            }
        }
        $Ctx.StatusFilter835.SelectedIndex = $statusRestoreIdx

        Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $Ctx
    } finally {
        $state.SuppressEvents = $false
    }
}

function Invoke-X12ViewerApplySort835 {
    param([Parameter(Mandatory)]$Ctx)

    $state   = $Ctx.State
    $dgv     = $Ctx.Grid835
    $colName = $state.SortColumn835
    $asc     = [bool]$state.SortAscending835

    if ($state.FilteredClaims835.Count -gt 1) {
        $propName = switch ($colName) {
            'ClaimStatusDisplay' { 'ClaimStatusCode' }
            'EarliestDos'        { 'EarliestDosIso' }
            'PaymentDate'        { 'PaymentDateIso' }
            'Flags'              { 'HasLinkedPlb' }
            default              { $colName }
        }
        Sort-X12ObjectListFast -List $state.FilteredClaims835 -PropertyName $propName -Ascending $asc
    }

    Update-X12ViewerSortHeaders -Grid $dgv -SortColumn $colName -Ascending $asc
}

function Invoke-X12ViewerApplyFilters835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $dgv   = $Ctx.Grid835
    if ($null -eq $state.Session) { return }

    $sw   = [System.Diagnostics.Stopwatch]::StartNew()
    $comp = [System.StringComparison]::OrdinalIgnoreCase
    $q    = $Ctx.SearchBox835.Text.Trim()

    $fileNameFilter = ''
    if ($Ctx.FileFilter835.SelectedIndex -gt 0 -and $Ctx.FileFilter835.SelectedIndex -lt $state.FileDropdownMap835.Count) {
        $fileNameFilter = [string]$state.FileDropdownMap835[$Ctx.FileFilter835.SelectedIndex].FileName
    }

    $selectedCheckObj = $null
    $selChkFileId = ''
    $selChkIdx    = -1
    if ($Ctx.CheckFilter835.SelectedIndex -gt 0 -and $Ctx.CheckFilter835.SelectedIndex -lt $state.CheckDropdownMap835.Count) {
        $selectedCheckObj = $state.CheckDropdownMap835[$Ctx.CheckFilter835.SelectedIndex]
        if ($null -ne $selectedCheckObj) {
            $selChkFileId = [string]$selectedCheckObj.FileId
            $selChkIdx    = [int]$selectedCheckObj.CheckIndex
        }
    }

    $selectedPayerText = if ($Ctx.PayerFilter835.SelectedIndex -gt 0) { [string]$Ctx.PayerFilter835.SelectedItem } else { '' }
    $payerFilter = if ($selectedPayerText) { ($selectedPayerText -replace '\s+\(\d+\)$', '') } else { '' }

    $statusFilter = ''
    if ($Ctx.StatusFilter835.SelectedIndex -gt 0 -and $Ctx.StatusFilter835.SelectedIndex -lt $state.StatusDropdownMap835.Count) {
        $statusFilter = [string]$state.StatusDropdownMap835[$Ctx.StatusFilter835.SelectedIndex]
    }

    # Build O(1) Check lookup map once
    $allCheckMap = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ck in $state.Session.Checks835) {
        if ($null -ne $ck) {
            $allCheckMap["$($ck.FileId)|$($ck.CheckIndex)"] = $ck
        }
    }

    $claims   = $state.Session.Claims835
    $blobs    = $state.Session.SearchBlobs835
    $useBlobs = ($null -ne $blobs -and $blobs.Count -eq $claims.Count)
    $hasQ     = (-not [string]::IsNullOrEmpty($q))
    $hasF     = (-not [string]::IsNullOrEmpty($fileNameFilter))
    $hasP     = (-not [string]::IsNullOrEmpty($payerFilter))
    $hasS     = (-not [string]::IsNullOrEmpty($statusFilter))
    $hasChk   = ($null -ne $selectedCheckObj)

    $state.FilteredClaims835.Clear()
    $shownBilled  = [decimal]0
    $shownPaid    = [decimal]0
    $shownPatResp = [decimal]0
    $checkObjMap  = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $cnt = $claims.Count
    for ($i = 0; $i -lt $cnt; $i++) {
        $c = $claims[$i]
        if ($hasChk -and ($c.FileId -ne $selChkFileId -or [int]$c.CheckIndex -ne $selChkIdx)) { continue }
        if ($hasF -and -not [string]::Equals($c.FileName, $fileNameFilter, $comp)) { continue }
        if ($hasP -and -not [string]::Equals($c.PayerName, $payerFilter, $comp)) { continue }
        if ($hasS -and -not [string]::Equals($c.ClaimStatusCode, $statusFilter, $comp)) { continue }

        if ($hasQ) {
            if ($useBlobs) {
                if ($blobs[$i].IndexOf($q, $comp) -lt 0) { continue }
            } else {
                $hit = ($c.Invoice.IndexOf($q, $comp) -ge 0) -or
                       ($c.PatientName.IndexOf($q, $comp) -ge 0) -or
                       ($c.MemberName.IndexOf($q, $comp) -ge 0) -or
                       ($c.MemberId.IndexOf($q, $comp) -ge 0) -or
                       ($c.ICN -and $c.ICN.IndexOf($q, $comp) -ge 0)
                if (-not $hit) { continue }
            }
        }

        $state.FilteredClaims835.Add($c)
        $shownBilled  += [decimal]$c.TotalCharge
        $shownPaid    += [decimal]$c.TotalPaid
        $shownPatResp += [decimal]$c.PatientResponsibility

        $ckKey = "$($c.FileId)|$($c.CheckIndex)"
        if (-not $checkObjMap.ContainsKey($ckKey)) {
            if ($allCheckMap.ContainsKey($ckKey)) {
                $checkObjMap[$ckKey] = $allCheckMap[$ckKey]
            } else {
                $checkObjMap[$ckKey] = $null
            }
        }
    }

    Invoke-X12ViewerApplySort835 -Ctx $Ctx

    $prevSuppress = $state.SuppressEvents
    $state.SuppressEvents = $true
    try {
        $dgv.RowCount = 0
        $dgv.RowCount = $state.FilteredClaims835.Count
        $dgv.Invalidate()
    } finally {
        $state.SuppressEvents = $prevSuppress
    }

    Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx
    Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx

    $fileCnt835 = 0
    foreach ($lf in $state.Session.LoadedFiles.Values) {
        if ($null -ne $lf -and (Get-SafeProp $lf 'FileType' '837P') -eq '835') { $fileCnt835++ }
    }
    $total835   = $claims.Count
    $cacheKb835 = Get-X12ViewerCacheKb -CacheRoot $state.CacheRoot -FileType '835' -Session $state.Session

    if ($fileCnt835 -eq 0) {
        $Ctx.SummaryBanner835.Text = 'No 835 remittance files loaded. Drag and drop 835 ERA files onto this window or click "+ Add Files..."'
    } else {
        $singleCheck = $null
        if ($null -ne $selectedCheckObj) {
            $singleCheck = $selectedCheckObj
        } elseif ($checkObjMap.Count -eq 1) {
            foreach ($v in $checkObjMap.Values) { $singleCheck = $v; break }
        }

        if ($null -ne $singleCheck) {
            $chkTr    = [string](Get-SafeProp $singleCheck 'TraceNumber' '')
            $chkMeth  = [string](Get-SafeProp $singleCheck 'PaymentMethod' '')
            $chkDt    = [string](Get-SafeProp $singleCheck 'PaymentDate' '')
            $chkPayer = [string](Get-SafeProp $singleCheck 'PayerName' '')
            $chkTot   = [decimal](Get-SafeProp $singleCheck 'CheckAmount' 0)
            $chkClms  = [int](Get-SafeProp $singleCheck 'ClaimCount' 0)
            $chkPaid  = [decimal](Get-SafeProp $singleCheck 'SumClaimPaid' 0)
            $chkPlb   = [decimal](Get-SafeProp $singleCheck 'SumPlb' 0)
            $chkBal   = [bool](Get-SafeProp $singleCheck 'IsBalanced' $true)
            $chkDiff  = [decimal](Get-SafeProp $singleCheck 'CheckBalanceDiff' 0)
            $balStr   = if ($chkBal) { '[Balanced]' } else { ("[Diff: {0:C2}]" -f $chkDiff) }
            $clmDisp  = if ($state.FilteredClaims835.Count -ne $chkClms) { "$($state.FilteredClaims835.Count)/$chkClms" } else { "$chkClms" }

            $Ctx.SummaryBanner835.Text = ("Check #{0} ({1} {2})  |  Payer: {3}  |  Check Total (BPR02): {4:C2}  |  Claims: {5}  |  Paid: {6:C2}  |  PLB: {7:C2}  |  {8}" -f `
                $chkTr, $chkMeth, $chkDt, $chkPayer, $chkTot, $clmDisp, $chkPaid, $chkPlb, $balStr)
        } else {
            $plbNet = [decimal]0
            foreach ($chkVal in $checkObjMap.Values) {
                if ($null -ne $chkVal) { $plbNet += [decimal](Get-SafeProp $chkVal 'SumPlb' 0) }
            }
            $Ctx.SummaryBanner835.Text = ("Showing {0:N0} of {1:N0} claims across {2} check(s)  |  Billed: {3:C2}  |  Paid: {4:C2}  |  Pat Resp: {5:C2}  |  PLB Net: {6:C2}  |  {7} 835 file(s) ({8:N1} KB)" -f `
                $state.FilteredClaims835.Count, $total835, $checkObjMap.Count, $shownBilled, $shownPaid, $shownPatResp, $plbNet, $fileCnt835, $cacheKb835)
        }
    }

    $sw.Stop()
    if ($null -ne $Ctx.TabControl -and $Ctx.TabControl.SelectedTab -eq $Ctx.Tab835) {
        $Ctx.StatusLabel.Text = ("835 filter updated in {0:N1} ms ({1:N0} remittance claim(s) shown)." -f $sw.Elapsed.TotalMilliseconds, $state.FilteredClaims835.Count)
    }

    if ($state.FilteredClaims835.Count -gt 0) {
        $row0 = $state.FilteredClaims835[0]
        $sameSel835 = ($null -ne $state.SelectedClaim835 -and $null -ne $state.SelectedDetail835 -and
            $state.SelectedClaim835.FileId -eq $row0.FileId -and $state.SelectedClaim835.ClaimIndex -eq $row0.ClaimIndex)
        $prevSuppress2 = $state.SuppressEvents
        $state.SuppressEvents = $true
        try {
            $dgv.ClearSelection()
            $dgv.Rows[0].Selected = $true
        } finally {
            $state.SuppressEvents = $prevSuppress2
        }
        if (-not $sameSel835) {
            $state.SelectedClaim835 = $null
            Invoke-X12ViewerLoadSelectedClaim835 -Ctx $Ctx
        }
    } else {
        $state.SelectedClaim835  = $null
        $state.SelectedDetail835 = $null
        $state.SelectedCheck835  = $null
        Invoke-X12ViewerRenderPreview835 -Ctx $Ctx
    }
}

function Invoke-X12ViewerLoadSelectedClaim835 {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $dgv   = $Ctx.Grid835

    if ($dgv.SelectedRows.Count -eq 0) {
        $state.SelectedClaim835  = $null
        $state.SelectedDetail835 = $null
        $state.SelectedCheck835  = $null
        Invoke-X12ViewerRenderPreview835 -Ctx $Ctx
        return
    }

    $idx = $dgv.SelectedRows[0].Index
    if ($idx -lt 0 -or $idx -ge $state.FilteredClaims835.Count) { return }

    $claimSum = $state.FilteredClaims835[$idx]
    if ($null -ne $state.SelectedClaim835 -and
        $state.SelectedClaim835.FileId -eq $claimSum.FileId -and
        $state.SelectedClaim835.ClaimIndex -eq $claimSum.ClaimIndex) {
        return
    }

    if (-not (Get-Command -Name 'ConvertFrom-X12835ClaimDetail' -ErrorAction SilentlyContinue)) {
        $Ctx.StatusLabel.Text = '835 parser module (X12.835.ps1) is not loaded.'
        return
    }

    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $segs     = Get-X12SessionSegments -Session $state.Session -FileId $claimSum.FileId
        $fileIdx  = $state.Session.LoadedFiles[$claimSum.FileId]
        $skipPlbs = (-not [bool](Get-SafeProp $claimSum 'HasLinkedPlb' $false))
        $detail   = ConvertFrom-X12835ClaimDetail -ClaimSummary $claimSum -Segments $segs -Delimiters $fileIdx.Delimiters -SkipCheckPlbs:$skipPlbs
        $checkSum = Get-X12ViewerCheckSummaryForClaim -Session $state.Session -ClaimSummary $claimSum
        $sw.Stop()

        $state.SelectedClaim835  = $claimSum
        $state.SelectedDetail835 = $detail
        $state.SelectedCheck835  = $checkSum
        $state.PlbExpanded835    = $false # Check PLB always collapsed by default
        Invoke-X12ViewerRenderPreview835 -Ctx $Ctx
        if ($null -ne $Ctx.TabControl -and $Ctx.TabControl.SelectedTab -eq $Ctx.Tab835) {
            $Ctx.StatusLabel.Text = ("Loaded Tier 2 EOB detail for Invoice {0} in {1:N1} ms." -f $claimSum.Invoice, $sw.Elapsed.TotalMilliseconds)
        }
    } catch {
        $Ctx.StatusLabel.Text = "Error loading 835 claim detail: $($_.Exception.Message)"
    }
}

function Invoke-X12ViewerRenderPreview835 {
    param([Parameter(Mandatory)]$Ctx)

    $state    = $Ctx.State
    $detail   = $state.SelectedDetail835
    $summary  = $state.SelectedClaim835
    $checkSum = $state.SelectedCheck835
    $refs     = $Ctx.DetailRefs835
    $clrs     = $Ctx.Colors835

    if ($null -eq $detail -or $null -eq $summary) {
        $Ctx.PreviewTitle835.Text     = 'Select a remittance claim above to inspect EOB details'
        $Ctx.BtnOpenEob.Enabled       = $false
        if ($null -ne $Ctx.BtnJumpTo837) { $Ctx.BtnJumpTo837.Visible = $false }
        $Ctx.PreviewBox835.Text       = ''
        $refs.EmptyLabel.Visible      = $true
        $Ctx.DetailStack835.Visible   = $false
        if ($state.IsPoppedOut835 -and $null -ne $state.PopOutForm835 -and -not $state.PopOutForm835.IsDisposed) {
            $state.PopOutForm835.Text = "Remittance Details $($script:SymEmDash) 835"
        }
        return
    }

    $Ctx.BtnOpenEob.Enabled     = $true
    if ($null -ne $Ctx.BtnJumpTo837) {
        $m837 = @(Get-X12ViewerMatchingCounterparts -Session $state.Session -Invoice $summary.Invoice -TargetFileType '837P')
        if ($m837.Count -gt 0) {
            $Ctx.BtnJumpTo837.Text    = "Jump to 837P ($($m837.Count))"
            $Ctx.BtnJumpTo837.Visible = $true
        } else {
            $Ctx.BtnJumpTo837.Visible = $false
        }
    }
    $refs.EmptyLabel.Visible    = $false
    $Ctx.DetailStack835.Visible = $true

    $stCode = [string](Get-SafeProp $summary 'ClaimStatusCode' '')
    $stLbl  = [string](Get-SafeProp $summary 'ClaimStatusLabel' '')
    $stDisp = if ($stLbl) { "$stCode - $stLbl" } else { $stCode }

    $Ctx.PreviewTitle835.Text = ("Invoice: {0}  |  {1}  |  {2}  |  Billed: {3:C2}  |  Paid: {4:C2}" -f `
        $summary.Invoice, $summary.PatientName, $stDisp, [decimal]$summary.TotalCharge, [decimal]$summary.TotalPaid)

    if ($state.IsPoppedOut835 -and $null -ne $state.PopOutForm835 -and -not $state.PopOutForm835.IsDisposed) {
        $state.PopOutForm835.Text = "Remittance Details $($script:SymEmDash) 835 ($($summary.Invoice))"
    }

    $payHdr = Get-SafeProp $detail 'PaymentHeader' $null
    $bpr    = Get-SafeProp $payHdr 'BPR' $null
    $trn    = Get-SafeProp $payHdr 'TRN' $null
    $payer  = Get-SafeProp $detail 'Payer' $null
    $payee  = Get-SafeProp $detail 'Payee' $null
    $claim  = Get-SafeProp $detail 'Claim' $null

    $trNum   = [string](Get-SafeProp $trn 'TraceNumber' (Get-SafeProp $summary 'TraceNumber' ''))
    $pMeth   = [string](Get-SafeProp $bpr 'PaymentMethod' (Get-SafeProp $summary 'PaymentMethod' ''))
    $pDate   = [string](Get-SafeProp $bpr 'PaymentDate' (Get-SafeProp $summary 'PaymentDate' ''))
    $chkAmt  = [decimal](Get-SafeProp $bpr 'CheckAmount' (Get-SafeProp $summary 'CheckAmount' 0))
    $payerName = [string](Get-SafeProp $payer 'Name' (Get-SafeProp $summary 'PayerName' ''))
    $payerId   = [string](Get-SafeProp $payer 'Id' (Get-SafeProp $summary 'PayerId' ''))
    $payeeName = [string](Get-SafeProp $payee 'Name' (Get-SafeProp $summary 'BillingProviderName' ''))
    $payeeNpi  = [string](Get-SafeProp $summary 'BillingProviderNpi' (Get-SafeProp $payee 'Id' ''))
    $payeeTax  = [string](Get-SafeProp $summary 'BillingProviderTaxId' '')

    $Ctx.DetailPanel835.SuspendLayout()
    $Ctx.DetailStack835.SuspendLayout()
    try {
        # 1. Primary Remittance Summary Card
        $refs.PayerStripLabel.Text = ("Payer: {0}{1}  |  Check/Trace #{2} ({3} {4})  |  Check Total: {5:C2}" -f `
            $payerName, $(if ($payerId) { " [ID: $payerId]" } else { '' }), $trNum, $pMeth, $pDate, $chkAmt)

        $payeeParts = [System.Collections.Generic.List[string]]::new()
        $payeeParts.Add("Payee: $payeeName")
        if ($payeeNpi) { $payeeParts.Add("[NPI: $payeeNpi]") }
        if ($payeeTax) { $payeeParts.Add("[Tax ID: $payeeTax]") }
        $refs.PayeeSubLabel.Text = $payeeParts -join '  '

        # Col 1: Patient & Member
        $entities = Get-SafeProp $claim 'Entities' $null
        $qcEnt    = Get-SafeProp $entities 'QC' $null
        $ilEnt    = Get-SafeProp $entities 'IL' $null
        $rendEnt  = Get-SafeProp $entities '82' $null
        $xoverEnt = Get-SafeProp $entities 'TT' $null

        $patDisp  = [string](Get-SafeProp $qcEnt 'FormattedName' $summary.PatientName)
        $patId    = [string](Get-SafeProp $qcEnt 'Id' $summary.MemberId)
        $subDisp  = [string](Get-SafeProp $ilEnt 'FormattedName' $summary.MemberName)
        $xoverDisp = if ($null -ne $xoverEnt) {
            $xn = [string](Get-SafeProp $xoverEnt 'FormattedName' '')
            $xi = [string](Get-SafeProp $xoverEnt 'Id' '')
            if ($xi) { "$xn [$xi]" } else { $xn }
        } else { '' }

        Set-X12ViewerKvRow -RowRef $refs.KvPatient   -Value $patDisp
        Set-X12ViewerKvRow -RowRef $refs.KvMemberId  -Value $patId -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvMember    -Value $subDisp -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvCrossover -Value $xoverDisp -HideWhenEmpty

        # Col 2: Adjudication & Claim
        $billed  = [decimal](Get-SafeProp $summary 'TotalCharge' 0)
        $paid    = [decimal](Get-SafeProp $summary 'TotalPaid' 0)
        $patResp = [decimal](Get-SafeProp $summary 'PatientResponsibility' 0)
        $isRev   = ($stCode -eq '22' -or $paid -lt [decimal]0)
        $isDen   = (-not $isRev) -and ($stCode -eq '4' -or ($paid -eq [decimal]0 -and $billed -gt [decimal]0 -and $patResp -eq [decimal]0))

        $refs.StatusBadgeLabel.Text = " $stDisp "
        if ($isRev) {
            $refs.StatusBadgeLabel.BackColor = $clrs.ReversalCellBg
            $refs.StatusBadgeLabel.ForeColor = $clrs.ReversalCellFg
        } elseif ($isDen) {
            $refs.StatusBadgeLabel.BackColor = $clrs.DeniedCellBg
            $refs.StatusBadgeLabel.ForeColor = $clrs.DeniedCellFg
        } elseif ($stCode -in @('19', '20', '21', '23')) {
            $refs.StatusBadgeLabel.BackColor = $clrs.ForwardedCellBg
            $refs.StatusBadgeLabel.ForeColor = $clrs.ForwardedCellFg
        } elseif ($stCode -in @('1', '2', '3') -and $paid -gt [decimal]0) {
            $refs.StatusBadgeLabel.BackColor = $clrs.PaidCellBg
            $refs.StatusBadgeLabel.ForeColor = $clrs.PaidCellFg
        } else {
            $refs.StatusBadgeLabel.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
            $refs.StatusBadgeLabel.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        }

        $rendDisp = [string](Get-SafeProp $rendEnt 'FormattedName' $summary.RenderingProviderName)
        $rendId   = [string](Get-SafeProp $rendEnt 'Id' '')
        $rendFull = if ($rendDisp -and $rendId) { "$rendDisp [$rendId]" } else { $rendDisp }

        $clmDates = @(Get-SafeProp $claim 'Dates' @())
        $dateParts = [System.Collections.Generic.List[string]]::new()
        foreach ($dt in $clmDates) {
            $dl = [string](Get-SafeProp $dt 'Label' (Get-SafeProp $dt 'Qualifier' ''))
            $df = [string](Get-SafeProp $dt 'Formatted' '')
            if ($df) { $dateParts.Add("$dl`: $df") }
        }
        $cfiCode = [string](Get-SafeProp $claim 'ClaimFilingCode' $summary.ClaimFilingIndicator)
        $posCfi  = @($(if ($summary.PlaceOfService) { "POS $($summary.PlaceOfService)" }), $(if ($cfiCode) { "Filing $cfiCode" }) | Where-Object { $_ }) -join '  |  '

        Set-X12ViewerKvRow -RowRef $refs.KvIcn       -Value ([string](Get-SafeProp $summary 'ICN' '')) -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvPosFiling -Value $posCfi -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvRendering -Value $rendFull -HideWhenEmpty
        Set-X12ViewerKvRow -RowRef $refs.KvDates     -Value ($dateParts -join '  |  ') -HideWhenEmpty

        # Col 3: Financials
        $adjCO    = [decimal](Get-SafeProp $summary 'AdjCO' 0)
        $adjPR    = [decimal](Get-SafeProp $summary 'AdjPR' 0)
        $adjOA    = [decimal](Get-SafeProp $summary 'AdjOA' 0)
        $adjPI    = [decimal](Get-SafeProp $summary 'AdjPI' 0)
        $interest = [decimal](Get-SafeProp $summary 'InterestAmount' 0)
        $hasAllow = [bool](Get-SafeProp $summary 'HasExplicitAllowed' $false)
        $allowVal = Get-SafeProp $summary 'AllowedAmount' $null
        $allowStr = if ($hasAllow -and $null -ne $allowVal) { "{0:C2}" -f [decimal]$allowVal } else { 'N/A' }
        $isBal    = [bool](Get-SafeProp $summary 'IsBalanced' $true)
        $balDiff  = [decimal](Get-SafeProp $summary 'ClaimBalanceDiff' 0)
        $balStr   = if ($isBal) { 'Balanced' } else { ("Diff: {0:C2}" -f $balDiff) }

        Set-X12ViewerKvRow -RowRef $refs.KvBilled   -Value ("{0:C2}" -f $billed)
        Set-X12ViewerKvRow -RowRef $refs.KvAllowed  -Value $allowStr
        Set-X12ViewerKvRow -RowRef $refs.KvAdjBreak -Value ("CO {0:C2} | PR {1:C2} | OA {2:C2} | PI {3:C2}" -f $adjCO, $adjPR, $adjOA, $adjPI)
        Set-X12ViewerKvRow -RowRef $refs.KvPatResp  -Value ("{0:C2}" -f $patResp)
        Set-X12ViewerKvRow -RowRef $refs.KvPaid     -Value ("{0:C2}   [{1}]" -f $paid, $balStr)
        $refs.KvPaid.ValueLabel.ForeColor = if ($paid -gt [decimal]0 -and $isBal) {
            [System.Drawing.Color]::FromArgb(22, 101, 52)
        } elseif ($paid -lt [decimal]0) {
            [System.Drawing.Color]::FromArgb(154, 52, 18)
        } elseif (-not $isBal -or $isDen) {
            [System.Drawing.Color]::FromArgb(153, 27, 27)
        } else {
            [System.Drawing.Color]::FromArgb(15, 23, 42)
        }
        $intStr = if ($interest -ne [decimal]0) { "{0:C2}" -f $interest } else { '' }
        Set-X12ViewerKvRow -RowRef $refs.KvInterest -Value $intStr -HideWhenEmpty

        # Claim-Level CAS / MOA / MIA strip
        $clmExtra = [System.Collections.Generic.List[string]]::new()
        $claimCas = @(Get-SafeProp $claim 'Adjustments' @())
        if ($claimCas.Count -gt 0) {
            $cCasParts = [System.Collections.Generic.List[string]]::new()
            foreach ($ca in $claimCas) {
                $d = [string](Get-SafeProp $ca 'Description' '')
                $cCasParts.Add(("{0}-{1}: {2:C2}{3}" -f (Get-SafeProp $ca 'GroupCode'), (Get-SafeProp $ca 'ReasonCode'), [decimal](Get-SafeProp $ca 'Amount' 0), $(if ($d) { " ($d)" } else { '' })))
            }
            $clmExtra.Add("Claim CAS: $($cCasParts -join ';  ')")
        }
        $moa = Get-SafeProp $claim 'MOA' $null
        if ($null -ne $moa) {
            $mParts = [System.Collections.Generic.List[string]]::new()
            $rr = [string](Get-SafeProp $moa 'ReimbursementRate' '')
            $hp = [string](Get-SafeProp $moa 'HcpcsPayableAmount' '')
            if ($rr) { $mParts.Add("Reimb Rate: $rr%") }
            if ($hp) { $mParts.Add("HCPCS Payable: $hp") }
            foreach ($mr in @(Get-SafeProp $moa 'RemarkCodes' @())) {
                $mc = [string](Get-SafeProp $mr 'Code' '')
                $md = [string](Get-SafeProp $mr 'Description' '')
                $mParts.Add("$mc$(if ($md) { ": $md" })")
            }
            if ($mParts.Count -gt 0) { $clmExtra.Add("MOA: $($mParts -join ' | ')") }
        }
        $mia = Get-SafeProp $claim 'MIA' $null
        if ($null -ne $mia) {
            $iParts = [System.Collections.Generic.List[string]]::new()
            $cd = [string](Get-SafeProp $mia 'CoveredDaysOrVisits' '')
            $dr = [string](Get-SafeProp $mia 'ClaimDrgAmount' '')
            if ($cd) { $iParts.Add("Covered Days: $cd") }
            if ($dr) { $iParts.Add("DRG Amt: $dr") }
            foreach ($ir in @(Get-SafeProp $mia 'RemarkCodes' @())) {
                $ic = [string](Get-SafeProp $ir 'Code' '')
                $id = [string](Get-SafeProp $ir 'Description' '')
                $iParts.Add("$ic$(if ($id) { ": $id" })")
            }
            if ($iParts.Count -gt 0) { $clmExtra.Add("MIA: $($iParts -join ' | ')") }
        }

        if ($clmExtra.Count -gt 0) {
            $refs.ClaimAdjLabel.Text    = $clmExtra -join "`r`n"
            $refs.ClaimAdjPanel.Visible = $true
        } else {
            $refs.ClaimAdjLabel.Text    = ''
            $refs.ClaimAdjPanel.Visible = $false
        }

        # Parser warnings
        $pWarns = @(Get-SafeProp $detail 'ParseWarnings' @())
        if ($pWarns.Count -gt 0) {
            $refs.ParserWarnLabel.Text    = "Parser Notes: $($pWarns -join ' | ')"
            $refs.ParserWarnPanel.Visible = $true
        } else {
            $refs.ParserWarnLabel.Text    = ''
            $refs.ParserWarnPanel.Visible = $false
        }

        # 2. Service Line Adjudication Grid
        $svcLines = @(Get-SafeProp $detail 'ServiceLines' @())
        $refs.LinesHeaderLabel.Text = ("Service Line Adjudication ({0} line(s) {1} Billed: {2:C2} | Paid: {3:C2})" -f `
            $svcLines.Count, $script:SymEmDash, $billed, $paid)

        $dgvLines = $Ctx.DetailLinesGrid835
        $dgvLines.Rows.Clear()
        foreach ($sl in $svcLines) {
            $ln   = [string](Get-SafeProp $sl 'LineNumber' '')
            $dos  = [string](Get-SafeProp $sl 'ServiceDate' (Get-SafeProp $sl 'ServiceDateStart' ''))
            $proc = [string](Get-SafeProp $sl 'ProcedureCode' '')
            $mods = @(Get-SafeProp $sl 'Modifiers' @())
            $procDisp = if ($mods.Count -gt 0) { "$proc : $($mods -join ', ')" } else { $proc }

            $uPaid = Get-SafeProp $sl 'PaidUnits' $null
            $uOrig = Get-SafeProp $sl 'OriginalUnits' $null
            $uVal  = if ($null -ne $uPaid) { Format-X12CompactDecimal $uPaid } elseif ($null -ne $uOrig) { Format-X12CompactDecimal $uOrig } else { '1' }

            $lBilled   = [decimal](Get-SafeProp $sl 'BilledAmount' 0)
            $lPaid     = [decimal](Get-SafeProp $sl 'PaidAmount' 0)
            $lPatResp  = [decimal](Get-SafeProp $sl 'PatRespAmount' 0)
            $lOtherAdj = [decimal](Get-SafeProp $sl 'OtherAdjAmount' 0)
            $lAllow    = Get-SafeProp $sl 'AllowedAmount' $null
            $lAllowS   = if ($null -ne $lAllow) { "{0:C2}" -f [decimal]$lAllow } else { 'N/A' }

            $carcParts = [System.Collections.Generic.List[string]]::new()
            foreach ($la in @(Get-SafeProp $sl 'Adjustments' @())) {
                $carcParts.Add(("{0}-{1}: {2:C2}" -f (Get-SafeProp $la 'GroupCode'), (Get-SafeProp $la 'ReasonCode'), [decimal](Get-SafeProp $la 'Amount' 0)))
            }
            $rarcParts = [System.Collections.Generic.List[string]]::new()
            foreach ($lr in @(Get-SafeProp $sl 'Remarks' @())) {
                $rc = [string](Get-SafeProp $lr 'Code' '')
                if ($rc) { $rarcParts.Add($rc) }
            }

            [void]$dgvLines.Rows.Add(
                $ln, $dos, $procDisp, $uVal,
                ("{0:C2}" -f $lBilled), $lAllowS, ("{0:C2}" -f $lPaid),
                ("{0:C2}" -f $lPatResp), ("{0:C2}" -f $lOtherAdj),
                ($carcParts -join ', '), ($rarcParts -join ', ')
            )
        }
        $calcH = 26 + ($dgvLines.Rows.Count * 24) + 18
        $dgvLines.Height = [Math]::Min(240, [Math]::Max(78, $calcH))
        $dgvLines.ClearSelection()

        # 3. Expandable Claim-Linked PLB Section BELOW Service Lines (ONLY PLBs tied to this invoice/ICN/REF; hidden when 0!)
        $linkedPlb = @(Get-SafeProp $detail 'LinkedPlbAdjustments' @())
        $refs.PlbMathLabel.Text      = ''
        $refs.PlbMathLabel.Visible   = $false
        $refs.PlbLinkedLabel.Text    = ''
        $refs.PlbLinkedPanel.Visible = $false
        $dgvPlb = $Ctx.DetailPlbGrid835
        $dgvPlb.Rows.Clear()
        if ($linkedPlb.Count -gt 0) {
            foreach ($pi in $linkedPlb) {
                $rCode  = [string](Get-SafeProp $pi 'ReasonCode' '')
                $rLabel = [string](Get-SafeProp $pi 'ReasonLabel' '')
                $refId  = [string](Get-SafeProp $pi 'ReferenceId' '')
                $fisc   = [string](Get-SafeProp $pi 'FiscalPeriodDate' '')
                $pAmt   = [decimal](Get-SafeProp $pi 'Amount' 0)
                $mBy    = [string](Get-SafeProp $pi 'MatchedBy' 'Invoice')
                $rIdx   = $dgvPlb.Rows.Add($rCode, $rLabel, $refId, $fisc, ("{0:C2}" -f $pAmt), $mBy)
                $dgvPlb.Rows[$rIdx].DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
                $dgvPlb.Rows[$rIdx].DefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
                $dgvPlb.Rows[$rIdx].DefaultCellStyle.Font      = $Ctx.FontBold
            }
            $dgvPlb.Height = [Math]::Min(180, [Math]::Max(68, 26 + ($dgvPlb.Rows.Count * 24) + 16))
            $dgvPlb.ClearSelection()
        }
        Invoke-X12ViewerUpdatePlbVisual835 -Ctx $Ctx -SkipWidthSync
    } finally {
        $Ctx.DetailStack835.ResumeLayout($true)
        $Ctx.DetailPanel835.ResumeLayout($true)
    }

    # 4. Populate ANSI X12 RichTextBox (clean raw 835 claim segments)
    $rawSegs = @(Get-SafeProp $detail 'RawClaimSegments' @())
    $x12Sb = [System.Text.StringBuilder]::new(1024)
    [void]$x12Sb.AppendLine(("ANSI X12 835 RAW CLAIM SEGMENTS {0} Invoice: {1}  |  Check #{2} ({3} segments)" -f $script:SymEmDash, $summary.Invoice, $trNum, $rawSegs.Count))
    [void]$x12Sb.AppendLine(("-" * 96))
    foreach ($rs in $rawSegs) {
        [void]$x12Sb.AppendLine("$rs~")
    }
    $Ctx.PreviewBox835.Text = $x12Sb.ToString()
    $Ctx.PreviewBox835.SelectionStart = 0
    $Ctx.PreviewBox835.ScrollToCaret()

    Sync-X12ViewerDetailWidth -ScrollHost $Ctx.DetailPanel835 -Stack $Ctx.DetailStack835
}

function Invoke-X12ViewerOpenEob {
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($null -eq $state.SelectedClaim835 -or $null -eq $state.SelectedDetail835) {
        Invoke-X12ViewerLoadSelectedClaim835 -Ctx $Ctx
    }
    if ($null -eq $state.SelectedClaim835 -or $null -eq $state.SelectedDetail835) {
        $Ctx.StatusLabel.Text = 'Select an 835 remittance claim to open in EOB View.'
        return
    }
    if (-not (Get-Command -Name 'Show-X12EobForm' -ErrorAction SilentlyContinue)) {
        $Ctx.StatusLabel.Text = 'EOB View module (UI.EobForm.ps1) is not loaded.'
        return
    }
    try {
        Show-X12EobForm -ClaimSummary $state.SelectedClaim835 -ClaimDetail $state.SelectedDetail835 -CheckSummary $state.SelectedCheck835 -Owner $Ctx.Form | Out-Null
        $Ctx.StatusLabel.Text = "Opened EOB View for Invoice $($state.SelectedClaim835.Invoice) (Check #$($state.SelectedClaim835.TraceNumber))."
    } catch {
        $Ctx.StatusLabel.Text = "Error opening EOB View: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show(
            "Unable to open EOB View:`r`n$($_.Exception.Message)",
            'EOB View Error',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    }
}

#endregion

#region Mixed 837P + 835 File Import Router

function Invoke-X12ViewerRemoveFileById {
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][string]$FileId,
        [string]$FileName = ''
    )

    if ([string]::IsNullOrWhiteSpace($FileId)) { return }
    Remove-X12CachedFile -FileId $FileId -CacheRoot $Ctx.State.CacheRoot
    $Ctx.State.Session = Restore-X12SessionFromCache -CacheRoot $Ctx.State.CacheRoot
    Invoke-X12ViewerRefreshDropdowns -Ctx $Ctx
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $Ctx
    if ($Ctx.FileFilter.Items.Count -gt 0)    { $Ctx.FileFilter.SelectedIndex = 0 }
    if ($Ctx.FileFilter835.Items.Count -gt 0) { $Ctx.FileFilter835.SelectedIndex = 0 }
    Invoke-X12ViewerApplyFilters -Ctx $Ctx
    Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
    Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
    Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
    Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
    Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx
    Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx
    $disp = if ($FileName) { $FileName } else { $FileId }
    $Ctx.StatusLabel.Text = "Removed '$disp' from local cache."
}

function Invoke-X12ViewerImportFiles {
    param(
        [Parameter(Mandatory)]$Ctx,
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$InputPaths,
        [switch]$QuietDialogs,
        [switch]$Synchronous,
        [switch]$ForceAsync
    )

    if ($null -eq $InputPaths -or $InputPaths.Length -eq 0) { return }

    $state = $Ctx.State
    $allowedFolderExts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ext in @('.837', '.clm', '.835', '.txt', '.edi', '.x12', '.era')) { [void]$allowedFolderExts.Add($ext) }

    $filesToLoad = [System.Collections.Generic.List[string]]::new()
    foreach ($p in $InputPaths) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        if (-not (Test-Path -LiteralPath $p)) { continue }
        $item = Get-Item -LiteralPath $p
        if ($item.PSIsContainer) {
            Get-ChildItem -LiteralPath $item.FullName -File | ForEach-Object {
                if ($allowedFolderExts.Contains($_.Extension)) {
                    $filesToLoad.Add($_.FullName)
                }
            }
        } else {
            $filesToLoad.Add($item.FullName)
        }
    }
    if ($filesToLoad.Count -eq 0) { return }

    # Fast O(1) duplicate pre-check: skip files already loaded in cache before spawning workers!
    $alreadyCached = 0
    if ($null -ne $state.Session -and $state.Session.LoadedFiles.Count -gt 0 -and (Get-Command -Name 'Get-X12UncachedFilePaths' -ErrorAction SilentlyContinue)) {
        $dedup = Get-X12UncachedFilePaths -Session $state.Session -FilePaths $filesToLoad.ToArray() -CacheRoot $state.CacheRoot
        $alreadyCached = [int]$dedup.SkippedCount
        $filesToLoad.Clear()
        foreach ($nf in @($dedup.NewFiles)) { $filesToLoad.Add($nf) }
        if ($filesToLoad.Count -eq 0) {
            $Ctx.StatusLabel.Text = "All $alreadyCached file(s) are already loaded in local cache (0 new files to parse)."
            return
        }
    }

    # Use multi-core background RunspacePool for interactive UI imports (zero "Not Responding" freezes!)
    $useAsync = $ForceAsync -or ((-not $Synchronous) -and $Ctx.Form.Visible -and $Ctx.Form.Opacity -gt 0)
    if ($useAsync) {
        Start-X12BackgroundImport -Ctx $Ctx -FilesToLoad $filesToLoad.ToArray() -QuietDialogs:$QuietDialogs
        return
    }

    $Ctx.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $addedCount      = 0
    $added837Count   = 0
    $added835Count   = 0
    $manifestEntries = [System.Collections.Generic.List[object]]::new()
    $skippedMsgs     = [System.Collections.Generic.List[string]]::new()
    $swBatch         = [System.Diagnostics.Stopwatch]::StartNew()

    try {
        $n = 0
        foreach ($fp in $filesToLoad) {
            $n++
            $fn = [System.IO.Path]::GetFileName($fp)
            $Ctx.StatusLabel.Text = "Indexing file $n of $($filesToLoad.Count): $fn ..."
            [System.Windows.Forms.Application]::DoEvents()

            try {
                $x12 = Read-X12File -Path $fp
                $typeInfo = Get-X12FileTypeInfo -Segments $x12.Segments -Delimiters $x12.Delimiters

                if ($typeInfo.FileType -eq '837P') {
                    $indexed = ConvertFrom-X12837PIndex -X12File $x12
                    $entry   = Save-X12ParsedFilePayloads -IndexedResult $indexed -Segments $x12.Segments -CacheRoot $state.CacheRoot
                    $manifestEntries.Add($entry)
                    $added   = Add-X12IndexedResultToSession -Session $state.Session -IndexedResult $indexed -Segments $x12.Segments -CompressedBytes ([int64]$entry.CompressedBytes)
                    if ($added) {
                        $addedCount++
                        $added837Count++
                    }
                } elseif ($typeInfo.FileType -eq '835') {
                    if (-not (Get-Command -Name 'ConvertFrom-X12835Index' -ErrorAction SilentlyContinue)) {
                        $skippedMsgs.Add("$fn : detected 835 (X12.835.ps1 module not loaded)")
                        continue
                    }
                    $indexed = ConvertFrom-X12835Index -X12File $x12
                    $entry   = Save-X12ParsedFilePayloads -IndexedResult $indexed -Segments $x12.Segments -CacheRoot $state.CacheRoot
                    $manifestEntries.Add($entry)
                    $added   = Add-X12IndexedResultToSession -Session $state.Session -IndexedResult $indexed -Segments $x12.Segments -CompressedBytes ([int64]$entry.CompressedBytes)
                    if ($added) {
                        $addedCount++
                        $added835Count++
                    }
                } else {
                    $skippedMsgs.Add("$fn : detected $($typeInfo.FileType) (only 837P and 835 files are supported)")
                    continue
                }
            } catch {
                $skippedMsgs.Add("$fn : $($_.Exception.Message)")
            }
        }

        if ($manifestEntries.Count -gt 0) {
            Register-X12ManifestEntries -Entries $manifestEntries.ToArray() -CacheRoot $state.CacheRoot
        }

        $swBatch.Stop()
        Invoke-X12ViewerRefreshDropdowns -Ctx $Ctx
        Invoke-X12ViewerRefreshDropdowns835 -Ctx $Ctx
        Invoke-X12ViewerApplyFilters -Ctx $Ctx
        Invoke-X12ViewerApplyFilters835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles837 -Ctx $Ctx
        Invoke-X12ViewerRefreshChecks835 -Ctx $Ctx
        Invoke-X12ViewerRefreshFiles835 -Ctx $Ctx
        Invoke-X12ViewerUpdateTabTitles -Ctx $Ctx

        if ($null -ne $Ctx.TabControl) {
            if ($added835Count -gt 0 -and $added837Count -eq 0) {
                $Ctx.TabControl.SelectedTab = $Ctx.Tab835
            } elseif ($added837Count -gt 0 -and $added835Count -eq 0) {
                $Ctx.TabControl.SelectedTab = $Ctx.Tab837P
            }
        }
        Invoke-X12ViewerUpdateRemoveFileButton -Ctx $Ctx

        $msg = ("Loaded {0} new file(s) in {1:N1} sec. Session: {2} file(s) ({3:N0} 837P claims, {4:N0} 835 claims / {5} checks)." -f `
            $addedCount, $swBatch.Elapsed.TotalSeconds, $state.Session.LoadedFiles.Count, `
            $state.Session.Claims837P.Count, $state.Session.Claims835.Count, $state.Session.Checks835.Count)
        if ($skippedMsgs.Count -gt 0) {
            $msg += " ($($skippedMsgs.Count) skipped)"
            if (-not $QuietDialogs) {
                [System.Windows.Forms.MessageBox]::Show(
                    "Some files were skipped:`r`n`r`n" + ($skippedMsgs -join "`r`n"),
                    'Files Skipped',
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                ) | Out-Null
            }
        }
        $Ctx.StatusLabel.Text = $msg
    } finally {
        $Ctx.Form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

#endregion

#endregion

#region Graphical Detail Panel Builders

function New-X12ViewerDetailPanel837 {
    param(
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSection,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSmall,
        [Parameter(Mandatory)][System.Drawing.Font]$FontMonoBold
    )

    $clrPageBg   = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrBorder   = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
    $clrPayerBg  = [System.Drawing.Color]::FromArgb(239, 246, 255) # #EFF6FF
    $clrPayerFg  = [System.Drawing.Color]::FromArgb(30, 58, 138)   # #1E3A8A
    $clrSecFg    = [System.Drawing.Color]::FromArgb(100, 116, 139) # #64748B
    $clrCardHdr  = [System.Drawing.Color]::FromArgb(241, 245, 249) # #F1F5F9
    $clrSlate800 = [System.Drawing.Color]::FromArgb(30, 41, 59)    # #1E293B
    $clrCobHdrBg = [System.Drawing.Color]::FromArgb(254, 243, 199) # #FEF3C7
    $clrCobHdrFg = [System.Drawing.Color]::FromArgb(146, 64, 14)   # #92400E
    $clrCobBody  = [System.Drawing.Color]::FromArgb(255, 251, 235) # #FFFBEB

    $pnlScroll = [System.Windows.Forms.Panel]::new()
    $pnlScroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScroll.AutoScroll = $true
    $pnlScroll.BackColor = $clrPageBg
    $pnlScroll.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $pnlScroll.AllowDrop = $true
    Enable-DoubleBuffer -Control $pnlScroll

    $lblEmpty = [System.Windows.Forms.Label]::new()
    $lblEmpty.Text = 'Select an 837P claim from the table above to view full claim details.'
    $lblEmpty.Font = $FontRegular
    $lblEmpty.ForeColor = $clrSecFg
    $lblEmpty.AutoSize = $true
    $lblEmpty.Location = [System.Drawing.Point]::new(14, 14)

    $tlpStack = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpStack.ColumnCount = 1
    [void]$tlpStack.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpStack.RowCount = 3
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpStack.AutoSize = $true
    $tlpStack.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpStack.Location = [System.Drawing.Point]::new(10, 8)
    $tlpStack.BackColor = $clrPageBg
    $tlpStack.Visible = $false
    Enable-DoubleBuffer -Control $tlpStack

    # --- CARD 1: Primary Claim Summary Card ---
    $cardSumWrap = [System.Windows.Forms.Panel]::new()
    $cardSumWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardSumWrap.AutoSize = $true
    $cardSumWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardSumWrap.BackColor = $clrBorder
    $cardSumWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardSumWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

    $tlpCardSum = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCardSum.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpCardSum.ColumnCount = 1
    [void]$tlpCardSum.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpCardSum.RowCount = 4
    for ($ri = 0; $ri -lt 4; $ri++) {
        [void]$tlpCardSum.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    }
    $tlpCardSum.AutoSize = $true
    $tlpCardSum.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCardSum.BackColor = [System.Drawing.Color]::White

    # Row 0: Payer Strip
    $pnlPayerStrip = [System.Windows.Forms.TableLayoutPanel]::new()
    $pnlPayerStrip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPayerStrip.ColumnCount = 1
    [void]$pnlPayerStrip.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $pnlPayerStrip.RowCount = 2
    [void]$pnlPayerStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlPayerStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $pnlPayerStrip.AutoSize = $true
    $pnlPayerStrip.BackColor = $clrPayerBg
    $pnlPayerStrip.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlPayerStrip.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblPayerStrip = [System.Windows.Forms.Label]::new()
    $lblPayerStrip.Font = $FontBold
    $lblPayerStrip.ForeColor = $clrPayerFg
    $lblPayerStrip.AutoSize = $true
    $lblPayerStrip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPayerStrip.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblPayerAddr = [System.Windows.Forms.Label]::new()
    $lblPayerAddr.Font = $FontSmall
    $lblPayerAddr.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblPayerAddr.AutoSize = $true
    $lblPayerAddr.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPayerAddr.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)
    $lblPayerAddr.Visible = $false

    $pnlPayerStrip.Controls.Add($lblPayerStrip, 0, 0)
    $pnlPayerStrip.Controls.Add($lblPayerAddr, 0, 1)
    $tlpCardSum.Controls.Add($pnlPayerStrip, 0, 0)

    # Row 1: 3-Column Primary Info Grid
    $tlp3Col = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp3Col.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlp3Col.ColumnCount = 3
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.33))
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.33))
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.34))
    $tlp3Col.RowCount = 1
    [void]$tlp3Col.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlp3Col.AutoSize = $true
    $tlp3Col.BackColor = [System.Drawing.Color]::White
    $tlp3Col.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 8)
    $tlp3Col.Margin = [System.Windows.Forms.Padding]::new(0)

    $colTables = @()
    $colTitles = @('PATIENT & MEMBER', 'PROVIDERS', 'CLAIM & CLINICAL')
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

        $lblSec = [System.Windows.Forms.Label]::new()
        $lblSec.Text = $colTitles[$ci]
        $lblSec.Font = $FontSection
        $lblSec.ForeColor = $clrSecFg
        $lblSec.AutoSize = $true
        $lblSec.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
        $ct.Controls.Add($lblSec, 0, 0)
        $ct.SetColumnSpan($lblSec, 2)

        $tlp3Col.Controls.Add($ct, $ci, 0)
        $colTables += $ct
    }

    $kvPatient   = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Patient:'          -KeyFont $FontBold -ValFont $FontRegular
    $kvDobSex    = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'DOB / Sex:'        -KeyFont $FontBold -ValFont $FontRegular
    $kvRel       = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Relationship:'     -KeyFont $FontBold -ValFont $FontRegular
    $kvMember    = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Member:'           -KeyFont $FontBold -ValFont $FontRegular
    $kvMemberId  = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Member ID:'        -KeyFont $FontBold -ValFont $FontRegular
    $kvGroup     = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Group #:'          -KeyFont $FontBold -ValFont $FontRegular

    $kvBilling   = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Billing:'          -KeyFont $FontBold -ValFont $FontRegular
    $kvTaxId     = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Tax ID:'           -KeyFont $FontBold -ValFont $FontRegular
    $kvRendering = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Rendering:'        -KeyFont $FontBold -ValFont $FontRegular
    $kvFacility  = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Facility:'         -KeyFont $FontBold -ValFont $FontRegular
    $kvReferring = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Referring:'        -KeyFont $FontBold -ValFont $FontRegular

    $kvPos       = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Place of Service:' -KeyFont $FontBold -ValFont $FontRegular
    $kvFreq      = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Frequency:'        -KeyFont $FontBold -ValFont $FontRegular
    $kvIcn       = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'ICN:'              -KeyFont $FontBold -ValFont $FontBold
    $kvPatPaid   = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Patient Paid:'     -KeyFont $FontBold -ValFont $FontRegular
    $kvMrnAuth   = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'MRN / Auth:'       -KeyFont $FontBold -ValFont $FontRegular
    $kvDx        = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Diagnoses:'        -KeyFont $FontBold -ValFont $FontRegular

    $tlpCardSum.Controls.Add($tlp3Col, 0, 1)

    # Row 2: Remarks Callout (NTE)
    $pnlRemarks = [System.Windows.Forms.Panel]::new()
    $pnlRemarks.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlRemarks.AutoSize = $true
    $pnlRemarks.BackColor = [System.Drawing.Color]::FromArgb(254, 252, 232) # #FEFCE8
    $pnlRemarks.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlRemarks.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlRemarks.Visible = $false

    $lblRemarks = [System.Windows.Forms.Label]::new()
    $lblRemarks.Font = $FontRegular
    $lblRemarks.ForeColor = [System.Drawing.Color]::FromArgb(133, 77, 14)
    $lblRemarks.AutoSize = $true
    $lblRemarks.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlRemarks.Controls.Add($lblRemarks)
    $tlpCardSum.Controls.Add($pnlRemarks, 0, 2)

    # Row 3: Parser Notes (Blank NM101)
    $pnlWarn = [System.Windows.Forms.Panel]::new()
    $pnlWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.AutoSize = $true
    $pnlWarn.BackColor = [System.Drawing.Color]::FromArgb(255, 247, 237) # #FFF7ED
    $pnlWarn.Padding = [System.Windows.Forms.Padding]::new(10, 5, 10, 5)
    $pnlWarn.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlWarn.Visible = $false

    $lblWarn = [System.Windows.Forms.Label]::new()
    $lblWarn.Font = $FontSmall
    $lblWarn.ForeColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
    $lblWarn.AutoSize = $true
    $lblWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.Controls.Add($lblWarn)
    $tlpCardSum.Controls.Add($pnlWarn, 0, 3)

    $cardSumWrap.Controls.Add($tlpCardSum)
    $tlpStack.Controls.Add($cardSumWrap, 0, 0)

    # --- CARD 2: Claim Line Details Card ---
    $cardLinesWrap = [System.Windows.Forms.Panel]::new()
    $cardLinesWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardLinesWrap.AutoSize = $true
    $cardLinesWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardLinesWrap.BackColor = $clrBorder
    $cardLinesWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardLinesWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

    $pnlLinesInner = [System.Windows.Forms.Panel]::new()
    $pnlLinesInner.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesInner.AutoSize = $true
    $pnlLinesInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlLinesInner.BackColor = [System.Drawing.Color]::White

    $pnlLinesHdr = [System.Windows.Forms.Panel]::new()
    $pnlLinesHdr.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesHdr.Height = 28
    $pnlLinesHdr.BackColor = $clrCardHdr
    $pnlLinesHdr.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblLinesHdr = [System.Windows.Forms.Label]::new()
    $lblLinesHdr.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblLinesHdr.Font = $FontBold
    $lblLinesHdr.ForeColor = $clrSlate800
    $lblLinesHdr.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblLinesHdr.Text = 'Claim Line Details'
    $pnlLinesHdr.Controls.Add($lblLinesHdr)

    $dgvLines = New-X12ViewerDetailGrid -FontRegular $FontRegular -FontBold $FontBold
    $dgvLines.Height = 96

    $lineCols = @(
        @{ Name = 'Ln';                Header = 'Ln';                    Width = 38;  Align = 'Center'; Fill = $false; Mono = $false },
        @{ Name = 'DOS';               Header = 'DOS';                   Width = 92;  Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'POS';               Header = 'POS';                   Width = 46;  Align = 'Center'; Fill = $false; Mono = $false },
        @{ Name = 'Procedure';         Header = 'Procedure / Modifiers'; Width = 145; Align = 'Left';   Fill = $false; Mono = $true  },
        @{ Name = 'Units';             Header = 'Units';                 Width = 52;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Charge';            Header = 'Charge';                Width = 88;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Diagnoses';         Header = 'Diagnoses';             Width = 165; Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'RenderingProvider'; Header = 'Rendering Provider';    Width = 190; Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'NdcDrug';           Header = 'NDC / Drug';            Width = 155; Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'LineNotesCob';      Header = 'Line Notes / COB';      Width = 120; Align = 'Left';   Fill = $true;  Mono = $false }
    )
    foreach ($lc in $lineCols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $lc.Name
        $col.HeaderText = $lc.Header
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
        if ($lc.Fill) {
            $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
            $col.MinimumWidth = $lc.Width
        } else {
            $col.Width = $lc.Width
        }
        if ($lc.Mono) { $col.DefaultCellStyle.Font = $FontMonoBold }
        switch ($lc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgvLines.Columns.Add($col)
    }

    $pnlLinesInner.Controls.Add($dgvLines)
    $pnlLinesInner.Controls.Add($pnlLinesHdr)
    $cardLinesWrap.Controls.Add($pnlLinesInner)
    $tlpStack.Controls.Add($cardLinesWrap, 0, 1)

    # --- CARD 3: Expandable COB / Prior Payer Section BELOW Claim Line Details (collapsed by default) ---
    $cardCobWrap = [System.Windows.Forms.Panel]::new()
    $cardCobWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardCobWrap.AutoSize = $true
    $cardCobWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardCobWrap.BackColor = [System.Drawing.Color]::FromArgb(245, 158, 11) # Amber 500 border
    $cardCobWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardCobWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
    $cardCobWrap.Visible = $false

    $tlpCobCard = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCobCard.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpCobCard.ColumnCount = 1
    [void]$tlpCobCard.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpCobCard.RowCount = 2
    [void]$tlpCobCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpCobCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpCobCard.AutoSize = $true
    $tlpCobCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCobCard.BackColor = $clrCobBody

    $btnCobHeader = [System.Windows.Forms.Button]::new()
    $btnCobHeader.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnCobHeader.Height = 32
    $btnCobHeader.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCobHeader.FlatAppearance.BorderSize = 0
    $btnCobHeader.BackColor = $clrCobHdrBg
    $btnCobHeader.ForeColor = $clrCobHdrFg
    $btnCobHeader.Font = $FontBold
    $btnCobHeader.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $btnCobHeader.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnCobHeader.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnCobHeader.Text = "  $($script:SymRightTri)  Prior Payer / COB Details   [Click to Expand]"

    $pnlCobBody = [System.Windows.Forms.TableLayoutPanel]::new()
    $pnlCobBody.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlCobBody.ColumnCount = 1
    [void]$pnlCobBody.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $pnlCobBody.RowCount = 3
    [void]$pnlCobBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlCobBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlCobBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $pnlCobBody.AutoSize = $true
    $pnlCobBody.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlCobBody.BackColor = $clrCobBody
    $pnlCobBody.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $pnlCobBody.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlCobBody.Visible = $false # Always collapsed by default

    $lblCobPayers = [System.Windows.Forms.Label]::new()
    $lblCobPayers.Font = $FontRegular
    $lblCobPayers.ForeColor = $clrSlate800
    $lblCobPayers.AutoSize = $true
    $lblCobPayers.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblCobPayers.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 6)

    $lblCobLinesTitle = [System.Windows.Forms.Label]::new()
    $lblCobLinesTitle.Text = 'Line-Level COB Adjudications (Loop 2430):'
    $lblCobLinesTitle.Font = $FontBold
    $lblCobLinesTitle.ForeColor = $clrCobHdrFg
    $lblCobLinesTitle.AutoSize = $true
    $lblCobLinesTitle.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 4)
    $lblCobLinesTitle.Visible = $false

    $dgvCobLines = New-X12ViewerDetailGrid -FontRegular $FontRegular -FontBold $FontBold
    $dgvCobLines.Height = 80
    $dgvCobLines.Visible = $false
    $cobCols = @(
        @{ Name = 'Ln';           Header = 'Ln';              Width = 42;  Align = 'Center'; Fill = $false },
        @{ Name = 'Proc';         Header = 'Proc';            Width = 88;  Align = 'Left';   Fill = $false },
        @{ Name = 'OtherPayerId'; Header = 'Other Payer ID';  Width = 120; Align = 'Left';   Fill = $false },
        @{ Name = 'Paid';         Header = 'Paid';            Width = 86;  Align = 'Right';  Fill = $false },
        @{ Name = 'AdjDate';      Header = 'Adj Date';        Width = 92;  Align = 'Left';   Fill = $false },
        @{ Name = 'CasAdj';       Header = 'CAS Adjustments'; Width = 180; Align = 'Left';   Fill = $true  }
    )
    foreach ($cc in $cobCols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $cc.Name
        $col.HeaderText = $cc.Header
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
        if ($cc.Fill) {
            $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
            $col.MinimumWidth = $cc.Width
        } else {
            $col.Width = $cc.Width
        }
        switch ($cc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgvCobLines.Columns.Add($col)
    }

    $pnlCobBody.Controls.Add($lblCobPayers, 0, 0)
    $pnlCobBody.Controls.Add($lblCobLinesTitle, 0, 1)
    $pnlCobBody.Controls.Add($dgvCobLines, 0, 2)

    $tlpCobCard.Controls.Add($btnCobHeader, 0, 0)
    $tlpCobCard.Controls.Add($pnlCobBody, 0, 1)
    $cardCobWrap.Controls.Add($tlpCobCard)
    $tlpStack.Controls.Add($cardCobWrap, 0, 2)

    $pnlScroll.Controls.Add($tlpStack)
    $pnlScroll.Controls.Add($lblEmpty)

    return [PSCustomObject]@{
        ScrollPanel        = $pnlScroll
        Stack              = $tlpStack
        EmptyLabel         = $lblEmpty
        PayerStripLabel    = $lblPayerStrip
        PayerAddrLabel     = $lblPayerAddr
        KvPatient          = $kvPatient
        KvDobSex           = $kvDobSex
        KvRel              = $kvRel
        KvMember           = $kvMember
        KvMemberId         = $kvMemberId
        KvGroup            = $kvGroup
        KvBilling          = $kvBilling
        KvTaxId            = $kvTaxId
        KvRendering        = $kvRendering
        KvFacility         = $kvFacility
        KvReferring        = $kvReferring
        KvPos              = $kvPos
        KvFreq             = $kvFreq
        KvIcn              = $kvIcn
        KvPatPaid          = $kvPatPaid
        KvMrnAuth          = $kvMrnAuth
        KvDx               = $kvDx
        RemarksPanel       = $pnlRemarks
        RemarksLabel       = $lblRemarks
        ParserWarnPanel    = $pnlWarn
        ParserWarnLabel    = $lblWarn
        LinesHeaderLabel   = $lblLinesHdr
        LinesGrid          = $dgvLines
        CobCard            = $cardCobWrap
        CobHeaderButton    = $btnCobHeader
        CobBody            = $pnlCobBody
        CobPayersLabel     = $lblCobPayers
        CobLinesTitleLabel = $lblCobLinesTitle
        CobLinesGrid       = $dgvCobLines
    }
}

function New-X12ViewerDetailPanel835 {
    param(
        [Parameter(Mandatory)][System.Drawing.Font]$FontRegular,
        [Parameter(Mandatory)][System.Drawing.Font]$FontBold,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSection,
        [Parameter(Mandatory)][System.Drawing.Font]$FontSmall,
        [Parameter(Mandatory)][System.Drawing.Font]$FontMonoBold
    )

    $clrPageBg   = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrBorder   = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
    $clrPayerBg  = [System.Drawing.Color]::FromArgb(239, 246, 255) # #EFF6FF
    $clrPayerFg  = [System.Drawing.Color]::FromArgb(30, 58, 138)   # #1E3A8A
    $clrSecFg    = [System.Drawing.Color]::FromArgb(100, 116, 139) # #64748B
    $clrCardHdr  = [System.Drawing.Color]::FromArgb(241, 245, 249) # #F1F5F9
    $clrSlate800 = [System.Drawing.Color]::FromArgb(30, 41, 59)    # #1E293B
    $clrPlbHdrBg = [System.Drawing.Color]::FromArgb(254, 243, 199) # #FEF3C7
    $clrPlbHdrFg = [System.Drawing.Color]::FromArgb(146, 64, 14)   # #92400E
    $clrPlbBody  = [System.Drawing.Color]::FromArgb(255, 251, 235) # #FFFBEB

    $pnlScroll = [System.Windows.Forms.Panel]::new()
    $pnlScroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScroll.AutoScroll = $true
    $pnlScroll.BackColor = $clrPageBg
    $pnlScroll.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $pnlScroll.AllowDrop = $true
    Enable-DoubleBuffer -Control $pnlScroll

    $lblEmpty = [System.Windows.Forms.Label]::new()
    $lblEmpty.Text = 'Select an 835 remittance claim from the table above to view EOB adjudication details.'
    $lblEmpty.Font = $FontRegular
    $lblEmpty.ForeColor = $clrSecFg
    $lblEmpty.AutoSize = $true
    $lblEmpty.Location = [System.Drawing.Point]::new(14, 14)

    $tlpStack = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpStack.ColumnCount = 1
    [void]$tlpStack.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpStack.RowCount = 3
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpStack.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpStack.AutoSize = $true
    $tlpStack.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpStack.Location = [System.Drawing.Point]::new(10, 8)
    $tlpStack.BackColor = $clrPageBg
    $tlpStack.Visible = $false
    Enable-DoubleBuffer -Control $tlpStack

    # --- CARD 1: Primary Remittance Summary Card ---
    $cardSumWrap = [System.Windows.Forms.Panel]::new()
    $cardSumWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardSumWrap.AutoSize = $true
    $cardSumWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardSumWrap.BackColor = $clrBorder
    $cardSumWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardSumWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

    $tlpCardSum = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCardSum.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpCardSum.ColumnCount = 1
    [void]$tlpCardSum.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpCardSum.RowCount = 4
    for ($ri = 0; $ri -lt 4; $ri++) {
        [void]$tlpCardSum.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    }
    $tlpCardSum.AutoSize = $true
    $tlpCardSum.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCardSum.BackColor = [System.Drawing.Color]::White

    # Row 0: Payer / Check Strip
    $pnlPayerStrip = [System.Windows.Forms.TableLayoutPanel]::new()
    $pnlPayerStrip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPayerStrip.ColumnCount = 1
    [void]$pnlPayerStrip.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $pnlPayerStrip.RowCount = 2
    [void]$pnlPayerStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlPayerStrip.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $pnlPayerStrip.AutoSize = $true
    $pnlPayerStrip.BackColor = $clrPayerBg
    $pnlPayerStrip.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlPayerStrip.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblPayerStrip = [System.Windows.Forms.Label]::new()
    $lblPayerStrip.Font = $FontBold
    $lblPayerStrip.ForeColor = $clrPayerFg
    $lblPayerStrip.AutoSize = $true
    $lblPayerStrip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPayerStrip.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblPayeeSub = [System.Windows.Forms.Label]::new()
    $lblPayeeSub.Font = $FontSmall
    $lblPayeeSub.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblPayeeSub.AutoSize = $true
    $lblPayeeSub.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPayeeSub.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $pnlPayerStrip.Controls.Add($lblPayerStrip, 0, 0)
    $pnlPayerStrip.Controls.Add($lblPayeeSub, 0, 1)
    $tlpCardSum.Controls.Add($pnlPayerStrip, 0, 0)

    # Row 1: 3-Column Remittance Summary Grid
    $tlp3Col = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp3Col.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlp3Col.ColumnCount = 3
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 30.0))
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 35.0))
    [void]$tlp3Col.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 35.0))
    $tlp3Col.RowCount = 1
    [void]$tlp3Col.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlp3Col.AutoSize = $true
    $tlp3Col.BackColor = [System.Drawing.Color]::White
    $tlp3Col.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 8)
    $tlp3Col.Margin = [System.Windows.Forms.Padding]::new(0)

    $colTables = @()
    $colTitles = @('PATIENT & SUBSCRIBER', 'CLAIM & ADJUDICATION', 'FINANCIAL RECONCILIATION')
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

        $lblSec = [System.Windows.Forms.Label]::new()
        $lblSec.Text = $colTitles[$ci]
        $lblSec.Font = $FontSection
        $lblSec.ForeColor = $clrSecFg
        $lblSec.AutoSize = $true
        $lblSec.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
        $ct.Controls.Add($lblSec, 0, 0)
        $ct.SetColumnSpan($lblSec, 2)

        $tlp3Col.Controls.Add($ct, $ci, 0)
        $colTables += $ct
    }

    $kvPatient   = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Patient:'    -KeyFont $FontBold -ValFont $FontRegular
    $kvMemberId  = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Member ID:'  -KeyFont $FontBold -ValFont $FontRegular
    $kvMember    = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Subscriber:' -KeyFont $FontBold -ValFont $FontRegular
    $kvCrossover = New-X12ViewerKvRow -Table $colTables[0] -KeyText 'Crossover:'  -KeyFont $FontBold -ValFont $FontRegular

    # Status badge row inside Col 2
    $stRowIdx = $colTables[1].RowCount
    $colTables[1].RowCount = $stRowIdx + 1
    [void]$colTables[1].RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $lblStKey = [System.Windows.Forms.Label]::new()
    $lblStKey.Text = 'Status:'
    $lblStKey.Font = $FontBold
    $lblStKey.ForeColor = $clrSecFg
    $lblStKey.AutoSize = $true
    $lblStKey.Margin = [System.Windows.Forms.Padding]::new(0, 3, 8, 3)

    $lblStatusBadge = [System.Windows.Forms.Label]::new()
    $lblStatusBadge.Font = $FontBold
    $lblStatusBadge.AutoSize = $true
    $lblStatusBadge.Padding = [System.Windows.Forms.Padding]::new(4, 1, 4, 1)
    $lblStatusBadge.Margin = [System.Windows.Forms.Padding]::new(0, 2, 4, 2)
    $colTables[1].Controls.Add($lblStKey, 0, $stRowIdx)
    $colTables[1].Controls.Add($lblStatusBadge, 1, $stRowIdx)

    $kvIcn       = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Payer ICN:'  -KeyFont $FontBold -ValFont $FontRegular
    $kvPosFiling = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'POS/Filing:' -KeyFont $FontBold -ValFont $FontRegular
    $kvRendering = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Rendering:'  -KeyFont $FontBold -ValFont $FontRegular
    $kvDates     = New-X12ViewerKvRow -Table $colTables[1] -KeyText 'Dates:'      -KeyFont $FontBold -ValFont $FontRegular

    $kvBilled    = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Billed:'      -KeyFont $FontBold -ValFont $FontRegular
    $kvAllowed   = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Allowed:'     -KeyFont $FontBold -ValFont $FontRegular
    $kvAdjBreak  = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Adjustments:' -KeyFont $FontBold -ValFont $FontSmall
    $kvPatResp   = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Pat Resp:'    -KeyFont $FontBold -ValFont $FontRegular
    $kvPaid      = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Plan Paid:'   -KeyFont $FontBold -ValFont $FontBold
    $kvInterest  = New-X12ViewerKvRow -Table $colTables[2] -KeyText 'Interest:'    -KeyFont $FontBold -ValFont $FontRegular

    $tlpCardSum.Controls.Add($tlp3Col, 0, 1)

    # Row 2: Claim CAS / MOA / MIA strip
    $pnlClaimAdj = [System.Windows.Forms.Panel]::new()
    $pnlClaimAdj.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlClaimAdj.AutoSize = $true
    $pnlClaimAdj.BackColor = [System.Drawing.Color]::FromArgb(254, 252, 232) # #FEFCE8
    $pnlClaimAdj.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlClaimAdj.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlClaimAdj.Visible = $false

    $lblClaimAdj = [System.Windows.Forms.Label]::new()
    $lblClaimAdj.Font = $FontRegular
    $lblClaimAdj.ForeColor = [System.Drawing.Color]::FromArgb(133, 77, 14)
    $lblClaimAdj.AutoSize = $true
    $lblClaimAdj.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlClaimAdj.Controls.Add($lblClaimAdj)
    $tlpCardSum.Controls.Add($pnlClaimAdj, 0, 2)

    # Row 3: Parser Notes
    $pnlWarn = [System.Windows.Forms.Panel]::new()
    $pnlWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.AutoSize = $true
    $pnlWarn.BackColor = [System.Drawing.Color]::FromArgb(255, 247, 237)
    $pnlWarn.Padding = [System.Windows.Forms.Padding]::new(10, 5, 10, 5)
    $pnlWarn.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlWarn.Visible = $false

    $lblWarn = [System.Windows.Forms.Label]::new()
    $lblWarn.Font = $FontSmall
    $lblWarn.ForeColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
    $lblWarn.AutoSize = $true
    $lblWarn.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlWarn.Controls.Add($lblWarn)
    $tlpCardSum.Controls.Add($pnlWarn, 0, 3)

    $cardSumWrap.Controls.Add($tlpCardSum)
    $tlpStack.Controls.Add($cardSumWrap, 0, 0)

    # --- CARD 2: Service Line Adjudication Card ---
    $cardLinesWrap = [System.Windows.Forms.Panel]::new()
    $cardLinesWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardLinesWrap.AutoSize = $true
    $cardLinesWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardLinesWrap.BackColor = $clrBorder
    $cardLinesWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardLinesWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

    $pnlLinesInner = [System.Windows.Forms.Panel]::new()
    $pnlLinesInner.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesInner.AutoSize = $true
    $pnlLinesInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlLinesInner.BackColor = [System.Drawing.Color]::White

    $pnlLinesHdr = [System.Windows.Forms.Panel]::new()
    $pnlLinesHdr.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesHdr.Height = 28
    $pnlLinesHdr.BackColor = $clrCardHdr
    $pnlLinesHdr.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblLinesHdr = [System.Windows.Forms.Label]::new()
    $lblLinesHdr.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblLinesHdr.Font = $FontBold
    $lblLinesHdr.ForeColor = $clrSlate800
    $lblLinesHdr.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblLinesHdr.Text = 'Service Line Adjudication'
    $pnlLinesHdr.Controls.Add($lblLinesHdr)

    $dgvLines = New-X12ViewerDetailGrid -FontRegular $FontRegular -FontBold $FontBold
    $dgvLines.Height = 96

    $lineCols = @(
        @{ Name = 'Ln';        Header = 'Ln';               Width = 38;  Align = 'Center'; Fill = $false; Mono = $false },
        @{ Name = 'DOS';       Header = 'DOS';              Width = 92;  Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'Procedure'; Header = 'Proc / Mod';       Width = 125; Align = 'Left';   Fill = $false; Mono = $true  },
        @{ Name = 'Units';     Header = 'Units';            Width = 48;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Billed';    Header = 'Billed';           Width = 80;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Allowed';   Header = 'Allowed';          Width = 80;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Paid';      Header = 'Paid';             Width = 80;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'PatResp';   Header = 'Pat Resp';         Width = 78;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'OtherAdj';  Header = 'CO/OA/PI';         Width = 80;  Align = 'Right';  Fill = $false; Mono = $false },
        @{ Name = 'Carc';      Header = 'CARC Adjustments'; Width = 210; Align = 'Left';   Fill = $false; Mono = $false },
        @{ Name = 'Rarc';      Header = 'RARC Remarks';     Width = 110; Align = 'Left';   Fill = $true;  Mono = $false }
    )
    foreach ($lc in $lineCols) {
        $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = $lc.Name
        $col.HeaderText = $lc.Header
        $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
        if ($lc.Fill) {
            $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
            $col.MinimumWidth = $lc.Width
        } else {
            $col.Width = $lc.Width
        }
        if ($lc.Mono) { $col.DefaultCellStyle.Font = $FontMonoBold }
        switch ($lc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        [void]$dgvLines.Columns.Add($col)
    }

    $pnlLinesInner.Controls.Add($dgvLines)
    $pnlLinesInner.Controls.Add($pnlLinesHdr)
    $cardLinesWrap.Controls.Add($pnlLinesInner)
    $tlpStack.Controls.Add($cardLinesWrap, 0, 1)

    # --- CARD 3: Expandable Check-Level PLB Section BELOW Service Lines (collapsed by default) ---
    $cardPlbWrap = [System.Windows.Forms.Panel]::new()
    $cardPlbWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cardPlbWrap.AutoSize = $true
    $cardPlbWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cardPlbWrap.BackColor = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $cardPlbWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $cardPlbWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 4)
    $cardPlbWrap.Visible = $false

    $tlpPlbCard = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpPlbCard.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpPlbCard.ColumnCount = 1
    [void]$tlpPlbCard.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $tlpPlbCard.RowCount = 2
    [void]$tlpPlbCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$tlpPlbCard.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $tlpPlbCard.AutoSize = $true
    $tlpPlbCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpPlbCard.BackColor = $clrPlbBody

    $btnPlbHeader = [System.Windows.Forms.Button]::new()
    $btnPlbHeader.Dock = [System.Windows.Forms.DockStyle]::Fill
    $btnPlbHeader.Height = 32
    $btnPlbHeader.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPlbHeader.FlatAppearance.BorderSize = 0
    $btnPlbHeader.BackColor = $clrPlbHdrBg
    $btnPlbHeader.ForeColor = $clrPlbHdrFg
    $btnPlbHeader.Font = $FontBold
    $btnPlbHeader.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $btnPlbHeader.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnPlbHeader.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnPlbHeader.Text = "  $($script:SymRightTri)  Claim-Linked Provider Adjustments / PLB   [Click to Expand]"

    $pnlPlbBody = [System.Windows.Forms.TableLayoutPanel]::new()
    $pnlPlbBody.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPlbBody.ColumnCount = 1
    [void]$pnlPlbBody.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100.0))
    $pnlPlbBody.RowCount = 3
    [void]$pnlPlbBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlPlbBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    [void]$pnlPlbBody.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    $pnlPlbBody.AutoSize = $true
    $pnlPlbBody.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlPlbBody.BackColor = $clrPlbBody
    $pnlPlbBody.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $pnlPlbBody.Margin = [System.Windows.Forms.Padding]::new(0)
    $pnlPlbBody.Visible = $false # Always collapsed by default

    $lblPlbMath = [System.Windows.Forms.Label]::new()
    $lblPlbMath.Font = $FontBold
    $lblPlbMath.ForeColor = $clrSlate800
    $lblPlbMath.AutoSize = $true
    $lblPlbMath.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPlbMath.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 6)

    $pnlPlbLinked = [System.Windows.Forms.Panel]::new()
    $pnlPlbLinked.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPlbLinked.AutoSize = $true
    $pnlPlbLinked.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226) # #FEE2E2
    $pnlPlbLinked.Padding = [System.Windows.Forms.Padding]::new(8, 5, 8, 5)
    $pnlPlbLinked.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 6)
    $pnlPlbLinked.Visible = $false

    $lblPlbLinked = [System.Windows.Forms.Label]::new()
    $lblPlbLinked.Font = $FontBold
    $lblPlbLinked.ForeColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $lblPlbLinked.AutoSize = $true
    $lblPlbLinked.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPlbLinked.Controls.Add($lblPlbLinked)

    $dgvPlb = New-X12ViewerDetailGrid -FontRegular $FontRegular -FontBold $FontBold
    $dgvPlb.Height = 100
    $plbCols = @(
        @{ Name = 'Reason';      Header = 'Reason';       Width = 64;  Align = 'Center'; Fill = $false },
        @{ Name = 'Description'; Header = 'Description';  Width = 220; Align = 'Left';   Fill = $true  },
        @{ Name = 'ReferenceId'; Header = 'Reference ID'; Width = 155; Align = 'Left';   Fill = $false },
        @{ Name = 'FiscalDate';  Header = 'Fiscal Date';  Width = 94;  Align = 'Left';   Fill = $false },
        @{ Name = 'Amount';      Header = 'Amount';       Width = 96;  Align = 'Right';  Fill = $false },
        @{ Name = 'Link';        Header = 'Matched By';   Width = 96;  Align = 'Center'; Fill = $false }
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

    $pnlPlbBody.Controls.Add($lblPlbMath, 0, 0)
    $pnlPlbBody.Controls.Add($pnlPlbLinked, 0, 1)
    $pnlPlbBody.Controls.Add($dgvPlb, 0, 2)

    $tlpPlbCard.Controls.Add($btnPlbHeader, 0, 0)
    $tlpPlbCard.Controls.Add($pnlPlbBody, 0, 1)
    $cardPlbWrap.Controls.Add($tlpPlbCard)
    $tlpStack.Controls.Add($cardPlbWrap, 0, 2)

    $pnlScroll.Controls.Add($tlpStack)
    $pnlScroll.Controls.Add($lblEmpty)

    return [PSCustomObject]@{
        ScrollPanel      = $pnlScroll
        Stack            = $tlpStack
        EmptyLabel       = $lblEmpty
        PayerStripLabel  = $lblPayerStrip
        PayeeSubLabel    = $lblPayeeSub
        KvPatient        = $kvPatient
        KvMemberId       = $kvMemberId
        KvMember         = $kvMember
        KvCrossover      = $kvCrossover
        StatusBadgeLabel = $lblStatusBadge
        KvIcn            = $kvIcn
        KvPosFiling      = $kvPosFiling
        KvRendering      = $kvRendering
        KvDates          = $kvDates
        KvBilled         = $kvBilled
        KvAllowed        = $kvAllowed
        KvAdjBreak       = $kvAdjBreak
        KvPatResp        = $kvPatResp
        KvPaid           = $kvPaid
        KvInterest       = $kvInterest
        ClaimAdjPanel    = $pnlClaimAdj
        ClaimAdjLabel    = $lblClaimAdj
        ParserWarnPanel  = $pnlWarn
        ParserWarnLabel  = $lblWarn
        LinesHeaderLabel = $lblLinesHdr
        LinesGrid        = $dgvLines
        PlbCard          = $cardPlbWrap
        PlbHeaderButton  = $btnPlbHeader
        PlbBody          = $pnlPlbBody
        PlbMathLabel     = $lblPlbMath
        PlbLinkedPanel   = $pnlPlbLinked
        PlbLinkedLabel   = $lblPlbLinked
        PlbGrid          = $dgvPlb
    }
}

#endregion

function New-X12ViewerForm {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )

    [System.Windows.Forms.Application]::EnableVisualStyles()

    $state = @{
        CacheRoot            = $CacheRoot
        Session              = $null
        FilteredClaims       = [System.Collections.Generic.List[object]]::new()
        SortColumn           = 'Invoice'
        SortAscending        = $true
        SelectedClaim        = $null
        SelectedDetail       = $null
        CobExpanded          = $false
        PreviewMode          = 'Details'
        IsPoppedOut          = $false
        PopOutForm           = $null
        SuppressEvents       = $false
        # 835 state
        FilteredClaims835      = [System.Collections.Generic.List[object]]::new()
        SortColumn835          = 'Invoice'
        SortAscending835       = $true
        SelectedClaim835       = $null
        SelectedDetail835      = $null
        SelectedCheck835       = $null
        PlbExpanded835         = $false
        PreviewMode835         = 'Details'
        IsPoppedOut835         = $false
        PopOutForm835          = $null
        FileDropdownMap835     = [System.Collections.Generic.List[object]]::new()
        CheckDropdownMap835    = [System.Collections.Generic.List[object]]::new()
        StatusDropdownMap835   = [System.Collections.Generic.List[string]]::new()
        # Multi-view & async background worker state
        View837                = 'Claim'
        View835                = 'Invoice'
        FilteredChecks835      = [System.Collections.Generic.List[object]]::new()
        SortColumnChecks835    = 'PaymentDate'
        SortAscendingChecks835 = $false
        SelectedCheckViewObj   = $null
        CheckDetailMode835     = 'Details'
        AsyncImportJob         = $null
        AsyncRestoreJob        = $null
    }

    # Fonts & Colors
    $fontRegular   = [System.Drawing.Font]::new('Segoe UI', 9.0)
    $fontBold      = [System.Drawing.Font]::new('Segoe UI', 9.0, [System.Drawing.FontStyle]::Bold)
    $fontSection   = [System.Drawing.Font]::new('Segoe UI', 8.0, [System.Drawing.FontStyle]::Bold)
    $fontTitle     = [System.Drawing.Font]::new('Segoe UI', 12.0, [System.Drawing.FontStyle]::Bold)
    $fontSubTitle  = [System.Drawing.Font]::new('Segoe UI', 8.5)
    $fontMono      = [System.Drawing.Font]::new('Consolas', 8.75)
    $fontMonoBold  = [System.Drawing.Font]::new('Consolas', 8.75, [System.Drawing.FontStyle]::Bold)
    $fontPopArrow  = [System.Drawing.Font]::new('Segoe UI', 10.0, [System.Drawing.FontStyle]::Bold)

    $clrHeaderBg   = [System.Drawing.Color]::FromArgb(30, 41, 59)    # Slate 800
    $clrHeaderFg   = [System.Drawing.Color]::White
    $clrSubHeader  = [System.Drawing.Color]::FromArgb(241, 245, 249) # Slate 100
    $clrPayerBg    = [System.Drawing.Color]::FromArgb(239, 246, 255) # Soft Blue 50
    $clrPayerFg    = [System.Drawing.Color]::FromArgb(30, 58, 138)   # Blue 900
    $clrAccent     = [System.Drawing.Color]::FromArgb(37, 99, 235)   # Blue 600
    $clrGridAlt    = [System.Drawing.Color]::FromArgb(248, 250, 252)

    $grid835Colors = [PSCustomObject]@{
        DeniedRowBg     = [System.Drawing.Color]::FromArgb(254, 242, 242) # #FEF2F2
        DeniedCellBg    = [System.Drawing.Color]::FromArgb(254, 226, 226) # #FEE2E2
        DeniedCellFg    = [System.Drawing.Color]::FromArgb(153, 27, 27)   # #991B1B
        ReversalRowBg   = [System.Drawing.Color]::FromArgb(255, 247, 237) # #FFF7ED
        ReversalCellBg  = [System.Drawing.Color]::FromArgb(255, 237, 213) # #FFEDD5
        ReversalCellFg  = [System.Drawing.Color]::FromArgb(154, 52, 18)   # #9A3412
        PaidCellBg      = [System.Drawing.Color]::FromArgb(220, 252, 231) # #DCFCE7
        PaidCellFg      = [System.Drawing.Color]::FromArgb(22, 101, 52)   # #166534
        ForwardedCellBg = [System.Drawing.Color]::FromArgb(239, 246, 255) # #EFF6FF
        ForwardedCellFg = [System.Drawing.Color]::FromArgb(30, 58, 138)   # #1E3A8A
    }

    $toolTip = [System.Windows.Forms.ToolTip]::new()
    $toolTip.AutoPopDelay = 5000
    $toolTip.InitialDelay = 300

    # Main Form
    $form = [System.Windows.Forms.Form]::new()
    $form.Text = 'ANSI X12 837P / 835 Viewer'
    $form.Size = [System.Drawing.Size]::new(1380, 880)
    $form.MinimumSize = [System.Drawing.Size]::new(1024, 640)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.Font = $fontRegular
    $form.AllowDrop = $true
    $form.BackColor = [System.Drawing.Color]::White
    $assetsDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'assets'
    try {
        $appIconPath = Join-Path $assetsDir 'app.ico'
        if (Test-Path -LiteralPath $appIconPath) {
            $icoBytes = [System.IO.File]::ReadAllBytes($appIconPath)
            $icoMs    = [System.IO.MemoryStream]::new($icoBytes)
            try {
                $form.Icon = [System.Drawing.Icon]::new($icoMs)
            } finally {
                $icoMs.Dispose()
            }
        }
    } catch {
        # Best-effort icon load
    }

    #region Top Header Bar (with Right-Docked FlowLayoutPanel for DPI-safe buttons)
    $pnlHeader = [System.Windows.Forms.Panel]::new()
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 56
    $pnlHeader.BackColor = $clrHeaderBg
    $pnlHeader.Padding = [System.Windows.Forms.Padding]::new(14, 8, 14, 8)

    $pnlTitleBlock = [System.Windows.Forms.Panel]::new()
    $pnlTitleBlock.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlTitleBlock.BackColor = $clrHeaderBg

    $picHeaderLogo = $null
    $titleOffsetX  = 0
    try {
        $logoPngPath = Join-Path $assetsDir 'app-icon.png'
        if (Test-Path -LiteralPath $logoPngPath) {
            $pngBytes = [System.IO.File]::ReadAllBytes($logoPngPath)
            $pngMs    = [System.IO.MemoryStream]::new($pngBytes)
            try {
                $rawBmp = [System.Drawing.Bitmap]::new($pngMs)
                try {
                    $logoBmp = [System.Drawing.Bitmap]::new($rawBmp)
                } finally {
                    $rawBmp.Dispose()
                }
            } finally {
                $pngMs.Dispose()
            }
            $picHeaderLogo = [System.Windows.Forms.PictureBox]::new()
            $picHeaderLogo.Image     = $logoBmp
            $picHeaderLogo.SizeMode  = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
            $picHeaderLogo.BackColor = [System.Drawing.Color]::Transparent
            $picHeaderLogo.Size      = [System.Drawing.Size]::new(38, 38)
            $picHeaderLogo.Location  = [System.Drawing.Point]::new(0, 1)
            $titleOffsetX = 46
        }
    } catch {
        $picHeaderLogo = $null
        $titleOffsetX  = 0
    }

    $lblTitle = [System.Windows.Forms.Label]::new()
    $lblTitle.Text = 'ANSI X12 837P / 835 Claim & Remittance Viewer'
    $lblTitle.Font = $fontTitle
    $lblTitle.ForeColor = $clrHeaderFg
    $lblTitle.AutoSize = $true
    $lblTitle.Location = [System.Drawing.Point]::new($titleOffsetX, 0)

    $lblHint = [System.Windows.Forms.Label]::new()
    $lblHint.Text = 'Drag & drop one or more 837P / 835 files anywhere on this window (read-only; cached locally for instant reload)'
    $lblHint.Font = $fontSubTitle
    $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $lblHint.AutoSize = $true
    $lblHint.Location = [System.Drawing.Point]::new(($titleOffsetX + 1), 22)

    if ($null -ne $picHeaderLogo) {
        $pnlTitleBlock.Controls.AddRange(@($picHeaderLogo, $lblTitle, $lblHint))
    } else {
        $pnlTitleBlock.Controls.AddRange(@($lblTitle, $lblHint))
    }

    $flpHeaderBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpHeaderBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpHeaderBtns.AutoSize = $true
    $flpHeaderBtns.WrapContents = $false
    $flpHeaderBtns.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpHeaderBtns.Padding = [System.Windows.Forms.Padding]::new(0, 4, 0, 0)
    $flpHeaderBtns.BackColor = $clrHeaderBg

    $btnAddFiles = [System.Windows.Forms.Button]::new()
    $btnAddFiles.Text = '+ Add Files...'
    $btnAddFiles.Size = [System.Drawing.Size]::new(108, 30)
    $btnAddFiles.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnAddFiles.BackColor = $clrAccent
    $btnAddFiles.ForeColor = [System.Drawing.Color]::White
    $btnAddFiles.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAddFiles.FlatAppearance.BorderSize = 0
    $btnAddFiles.Font = $fontBold

    $btnExportCsv = [System.Windows.Forms.Button]::new()
    $btnExportCsv.Text = 'Export CSV...'
    $btnExportCsv.Size = [System.Drawing.Size]::new(105, 30)
    $btnExportCsv.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnExportCsv.BackColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $btnExportCsv.ForeColor = [System.Drawing.Color]::White
    $btnExportCsv.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExportCsv.FlatAppearance.BorderSize = 0

    $btnRemoveFile = [System.Windows.Forms.Button]::new()
    $btnRemoveFile.Text = 'Remove File'
    $btnRemoveFile.Size = [System.Drawing.Size]::new(102, 30)
    $btnRemoveFile.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnRemoveFile.BackColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnRemoveFile.ForeColor = [System.Drawing.Color]::White
    $btnRemoveFile.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRemoveFile.FlatAppearance.BorderSize = 0
    $btnRemoveFile.Enabled = $false

    $btnClearCache = [System.Windows.Forms.Button]::new()
    $btnClearCache.Text = 'Clear Cache'
    $btnClearCache.Size = [System.Drawing.Size]::new(100, 30)
    $btnClearCache.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnClearCache.BackColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $btnClearCache.ForeColor = [System.Drawing.Color]::White
    $btnClearCache.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClearCache.FlatAppearance.BorderSize = 0

    $flpHeaderBtns.Controls.AddRange(@($btnAddFiles, $btnExportCsv, $btnRemoveFile, $btnClearCache))
    $pnlHeader.Controls.Add($pnlTitleBlock)
    $pnlHeader.Controls.Add($flpHeaderBtns)
    #endregion

    #region TabControl Workspace
    $tabMain = [System.Windows.Forms.TabControl]::new()
    $tabMain.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tabMain.Font = $fontBold
    $tabMain.AllowDrop = $true
    $tabMain.Padding = [System.Drawing.Point]::new(12, 4)

    $tab837P = [System.Windows.Forms.TabPage]::new()
    $tab837P.Text = '837P Claims (0)'
    $tab837P.Font = $fontRegular
    $tab837P.BackColor = [System.Drawing.Color]::White
    $tab837P.Padding = [System.Windows.Forms.Padding]::new(0)

    $tab835 = [System.Windows.Forms.TabPage]::new()
    $tab835.Text = '835 ERAs (0)'
    $tab835.Font = $fontRegular
    $tab835.BackColor = [System.Drawing.Color]::White
    $tab835.Padding = [System.Windows.Forms.Padding]::new(0)

    $tabMain.TabPages.Add($tab837P)
    $tabMain.TabPages.Add($tab835)
    #endregion

    #region TAB 1: 837P Claims Workspace
    $pnlFilter = [System.Windows.Forms.Panel]::new()
    $pnlFilter.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlFilter.Height = 58
    $pnlFilter.BackColor = $clrSubHeader
    $pnlFilter.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle

    $lblView837 = [System.Windows.Forms.Label]::new()
    $lblView837.Text = 'View:'
    $lblView837.Font = $fontBold
    $lblView837.AutoSize = $true
    $lblView837.Location = [System.Drawing.Point]::new(12, 13)

    $btnView837Claim = [System.Windows.Forms.Button]::new()
    $btnView837Claim.Text = 'Claim'
    $btnView837Claim.Location = [System.Drawing.Point]::new(52, 9)
    $btnView837Claim.Size = [System.Drawing.Size]::new(60, 26)
    $btnView837Claim.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnView837Claim.FlatAppearance.BorderSize = 1

    $btnView837File = [System.Windows.Forms.Button]::new()
    $btnView837File.Text = 'File'
    $btnView837File.Location = [System.Drawing.Point]::new(112, 9)
    $btnView837File.Size = [System.Drawing.Size]::new(52, 26)
    $btnView837File.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnView837File.FlatAppearance.BorderSize = 1
    Update-X12ViewSwitcherButtons -ButtonMap @{ Claim = $btnView837Claim; File = $btnView837File } -ActiveKey 'Claim' -FontRegular $fontRegular -FontBold $fontBold

    $lblSearch = [System.Windows.Forms.Label]::new()
    $lblSearch.Text = 'Search:'
    $lblSearch.Font = $fontBold
    $lblSearch.AutoSize = $true
    $lblSearch.Location = [System.Drawing.Point]::new(180, 13)

    $txtSearch = [System.Windows.Forms.TextBox]::new()
    $txtSearch.Location = [System.Drawing.Point]::new(232, 10)
    $txtSearch.Size = [System.Drawing.Size]::new(238, 24)
    $txtSearch.Font = $fontRegular

    $btnSearch837 = [System.Windows.Forms.Button]::new()
    $btnSearch837.Text = $script:SymSearchArrow
    $btnSearch837.Location = [System.Drawing.Point]::new(472, 9)
    $btnSearch837.Size = [System.Drawing.Size]::new(32, 26)
    $btnSearch837.BackColor = $clrAccent
    $btnSearch837.ForeColor = [System.Drawing.Color]::White
    $btnSearch837.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSearch837.FlatAppearance.BorderSize = 0
    $btnSearch837.Font = $fontPopArrow
    $toolTip.SetToolTip($btnSearch837, 'Search (or press Enter)')

    $lblSearchTip = [System.Windows.Forms.Label]::new()
    $lblSearchTip.Text = "(Invoice, Patient, Member, Member ID $($script:SymEmDash) press Enter or click $($script:SymSearchArrow))"
    $lblSearchTip.Font = $fontSubTitle
    $lblSearchTip.ForeColor = [System.Drawing.Color]::DimGray
    $lblSearchTip.AutoSize = $true
    $lblSearchTip.Location = [System.Drawing.Point]::new(232, 37)

    $lblFileFilter = [System.Windows.Forms.Label]::new()
    $lblFileFilter.Text = 'File:'
    $lblFileFilter.Font = $fontBold
    $lblFileFilter.AutoSize = $true
    $lblFileFilter.Location = [System.Drawing.Point]::new(520, 13)

    $cboFileFilter = [System.Windows.Forms.ComboBox]::new()
    $cboFileFilter.Location = [System.Drawing.Point]::new(552, 10)
    $cboFileFilter.Size = [System.Drawing.Size]::new(210, 24)
    $cboFileFilter.DropDownWidth = 300
    $cboFileFilter.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $lblPayerFilter = [System.Windows.Forms.Label]::new()
    $lblPayerFilter.Text = 'Payer:'
    $lblPayerFilter.Font = $fontBold
    $lblPayerFilter.AutoSize = $true
    $lblPayerFilter.Location = [System.Drawing.Point]::new(776, 13)

    $cboPayerFilter = [System.Windows.Forms.ComboBox]::new()
    $cboPayerFilter.Location = [System.Drawing.Point]::new(822, 10)
    $cboPayerFilter.Size = [System.Drawing.Size]::new(230, 24)
    $cboPayerFilter.DropDownWidth = 300
    $cboPayerFilter.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $btnResetFilters = [System.Windows.Forms.Button]::new()
    $btnResetFilters.Text = 'Reset'
    $btnResetFilters.Location = [System.Drawing.Point]::new(1064, 9)
    $btnResetFilters.Size = [System.Drawing.Size]::new(66, 26)
    $btnResetFilters.FlatStyle = [System.Windows.Forms.FlatStyle]::System

    $pnlFilter.Controls.AddRange(@(
        $lblView837, $btnView837Claim, $btnView837File,
        $lblSearch, $txtSearch, $btnSearch837, $lblSearchTip,
        $lblFileFilter, $cboFileFilter,
        $lblPayerFilter, $cboPayerFilter,
        $btnResetFilters
    ))

    # Payer / Batch Summary Banner (837P)
    $pnlSummaryBanner = [System.Windows.Forms.Panel]::new()
    $pnlSummaryBanner.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlSummaryBanner.Height = 30
    $pnlSummaryBanner.BackColor = $clrPayerBg
    $pnlSummaryBanner.Padding = [System.Windows.Forms.Padding]::new(14, 5, 14, 4)

    $lblSummaryBanner = [System.Windows.Forms.Label]::new()
    $lblSummaryBanner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummaryBanner.Font = $fontBold
    $lblSummaryBanner.ForeColor = $clrPayerFg
    $lblSummaryBanner.Text = 'No files loaded. Drag and drop 837P or 835 files onto this window or click "+ Add Files..."'
    $lblSummaryBanner.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $pnlSummaryBanner.Controls.Add($lblSummaryBanner)

    # Main SplitContainer (837P): explicit Size BEFORE MinSize/SplitterDistance/Dock
    $splitMain = [System.Windows.Forms.SplitContainer]::new()
    $splitMain.Size = [System.Drawing.Size]::new(1360, 640)
    $splitMain.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $splitMain.SplitterWidth = 6
    $splitMain.Panel1MinSize = 150
    $splitMain.Panel2MinSize = 160
    $splitMain.SplitterDistance = 320
    $splitMain.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitMain.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)

    # Top Panel: VirtualMode DataGridView (837P) — Exact 14 columns
    $dgv = [System.Windows.Forms.DataGridView]::new()
    $dgv.Dock = [System.Windows.Forms.DockStyle]::Fill
    $dgv.VirtualMode = $true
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
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = $clrGridAlt
    $dgv.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgv.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $dgv.ColumnHeadersHeight = 30
    $dgv.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgv.EnableHeadersVisualStyles = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $dgv.ColumnHeadersDefaultCellStyle.Font = $fontBold
    $dgv.RowTemplate.Height = 24
    Enable-DoubleBuffer -Control $dgv

    $colDefs = @(
        @{ Name = 'Invoice';             Header = 'Invoice (CLM01)'; Width = 120; Align = 'Left'   },
        @{ Name = 'PatientName';         Header = 'Patient';         Width = 170; Align = 'Left'   },
        @{ Name = 'MemberName';          Header = 'Member';          Width = 170; Align = 'Left'   },
        @{ Name = 'MemberId';            Header = 'Member ID';       Width = 115; Align = 'Left'   },
        @{ Name = 'PatientRelationship'; Header = 'Rel';             Width = 65;  Align = 'Left'   },
        @{ Name = 'FilingOrderCode';     Header = 'Filing';          Width = 52;  Align = 'Center' },
        @{ Name = 'EarliestDos';         Header = 'DOS';             Width = 92;  Align = 'Left'   },
        @{ Name = 'ServiceLineCount';    Header = 'Lines';           Width = 50;  Align = 'Right'  },
        @{ Name = 'TotalCharge';         Header = 'Charges';         Width = 90;  Align = 'Right'  },
        @{ Name = 'FrequencyCode';       Header = 'Freq';            Width = 46;  Align = 'Center' },
        @{ Name = 'DisplayICN';          Header = 'ICN';             Width = 105; Align = 'Left'   },
        @{ Name = 'PayerName';           Header = 'Payer';           Width = 200; Align = 'Left'   },
        @{ Name = 'PayerId';             Header = 'Payer ID';        Width = 96;  Align = 'Left'   },
        @{ Name = 'RemarksPreview';      Header = 'Remarks';         Width = 155; Align = 'Left'   },
        @{ Name = 'FileName';            Header = 'Source File';     Width = 165; Align = 'Left'   }
    )

    foreach ($cd in $colDefs) {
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
        $dgv.Columns.Add($col) | Out-Null
    }
    Update-X12ViewerSortHeaders -Grid $dgv -SortColumn $state.SortColumn -Ascending $state.SortAscending
    $splitMain.Panel1.Controls.Add($dgv)

    # Bottom Panel: Tier 2 Selected Claim Preview (837P) with 2-mode toggle + Pop-Out arrow
    $pnlPreviewHost = [System.Windows.Forms.Panel]::new()
    $pnlPreviewHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPreviewHost.BackColor = [System.Drawing.Color]::White

    $pnlPreviewBar = [System.Windows.Forms.Panel]::new()
    $pnlPreviewBar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPreviewBar.Height = 36
    $pnlPreviewBar.BackColor = $clrSubHeader
    $pnlPreviewBar.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlPreviewBar.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblPreviewTitle = [System.Windows.Forms.Label]::new()
    $lblPreviewTitle.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPreviewTitle.Text = 'Select a claim above to inspect details'
    $lblPreviewTitle.Font = $fontBold
    $lblPreviewTitle.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $lblPreviewTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblPreviewTitle.AutoEllipsis = $true

    $flpPreviewBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpPreviewBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpPreviewBtns.AutoSize = $true
    $flpPreviewBtns.WrapContents = $false
    $flpPreviewBtns.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpPreviewBtns.BackColor = $clrSubHeader

    $btnJumpTo835 = [System.Windows.Forms.Button]::new()
    $btnJumpTo835.Text = 'Jump to 835'
    $btnJumpTo835.Size = [System.Drawing.Size]::new(116, 25)
    $btnJumpTo835.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnJumpTo835.BackColor = [System.Drawing.Color]::FromArgb(15, 118, 110) # Teal 700
    $btnJumpTo835.ForeColor = [System.Drawing.Color]::White
    $btnJumpTo835.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnJumpTo835.FlatAppearance.BorderSize = 0
    $btnJumpTo835.Font = $fontBold
    $btnJumpTo835.Visible = $false
    $toolTip.SetToolTip($btnJumpTo835, 'Jump to matching 835 remittance payment for this invoice')

    $btnOpenCms1500 = [System.Windows.Forms.Button]::new()
    $btnOpenCms1500.Text = 'Open CMS-1500 View'
    $btnOpenCms1500.Size = [System.Drawing.Size]::new(150, 25)
    $btnOpenCms1500.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnOpenCms1500.BackColor = $clrAccent
    $btnOpenCms1500.ForeColor = [System.Drawing.Color]::White
    $btnOpenCms1500.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenCms1500.FlatAppearance.BorderSize = 0
    $btnOpenCms1500.Font = $fontBold
    $btnOpenCms1500.Enabled = $false

    $btnModeDetails = [System.Windows.Forms.Button]::new()
    $btnModeDetails.Text = 'Claim Details'
    $btnModeDetails.Size = [System.Drawing.Size]::new(96, 25)
    $btnModeDetails.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 0)
    $btnModeDetails.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnModeDetails.FlatAppearance.BorderSize = 1

    $btnModeX12 = [System.Windows.Forms.Button]::new()
    $btnModeX12.Text = 'ANSI X12'
    $btnModeX12.Size = [System.Drawing.Size]::new(82, 25)
    $btnModeX12.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnModeX12.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnModeX12.FlatAppearance.BorderSize = 1

    Update-X12ViewerModeButtons -BtnDetails $btnModeDetails -BtnX12 $btnModeX12 -Mode 'Details' -FontRegular $fontRegular -FontBold $fontBold

    $btnPopOut = [System.Windows.Forms.Button]::new()
    $btnPopOut.Text = $script:SymPopOut
    $btnPopOut.Size = [System.Drawing.Size]::new(34, 25)
    $btnPopOut.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnPopOut.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPopOut.FlatAppearance.BorderSize = 1
    $btnPopOut.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnPopOut.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $btnPopOut.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnPopOut.Font = $fontPopArrow
    $toolTip.SetToolTip($btnPopOut, 'Pop out pane into floating window')

    $flpPreviewBtns.Controls.AddRange(@($btnJumpTo835, $btnOpenCms1500, $btnModeDetails, $btnModeX12, $btnPopOut))
    $pnlPreviewBar.Controls.Add($lblPreviewTitle)
    $pnlPreviewBar.Controls.Add($flpPreviewBtns)

    # Graphical Claim Details Panel (default visible) + ANSI X12 RichTextBox (hidden until toggled)
    $detailRefs837 = New-X12ViewerDetailPanel837 -FontRegular $fontRegular -FontBold $fontBold -FontSection $fontSection -FontSmall $fontSubTitle -FontMonoBold $fontMonoBold
    $pnlDetails837 = $detailRefs837.ScrollPanel
    $pnlDetails837.Visible = $true

    $rtbPreview = [System.Windows.Forms.RichTextBox]::new()
    $rtbPreview.Dock = [System.Windows.Forms.DockStyle]::Fill
    $rtbPreview.ReadOnly = $true
    $rtbPreview.AllowDrop = $true
    $rtbPreview.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $rtbPreview.BackColor = [System.Drawing.Color]::White
    $rtbPreview.Font = $fontMono
    $rtbPreview.WordWrap = $false
    $rtbPreview.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
    $rtbPreview.Visible = $false

    $pnlPreviewHost.Controls.Add($pnlDetails837)
    $pnlPreviewHost.Controls.Add($rtbPreview)
    $pnlPreviewHost.Controls.Add($pnlPreviewBar)
    $splitMain.Panel2.Controls.Add($pnlPreviewHost)

    # 837P File View (hidden until user clicks View -> File)
    $fileView837 = New-X12ViewerFileView -FileType '837P' -FontRegular $fontRegular -FontBold $fontBold -FontSection $fontSection -FontSmall $fontSubTitle

    # Assemble Tab 1 in Dock order (Fill views first, then Tops in reverse visual order)
    $tab837P.Controls.Add($splitMain)
    $tab837P.Controls.Add($fileView837.Split)
    $tab837P.Controls.Add($pnlSummaryBanner)
    $tab837P.Controls.Add($pnlFilter)
    #endregion

    #region TAB 2: 835 Remittances Workspace
    $pnlFilter835 = [System.Windows.Forms.Panel]::new()
    $pnlFilter835.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlFilter835.Height = 58
    $pnlFilter835.BackColor = $clrSubHeader
    $pnlFilter835.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle

    $lblView835 = [System.Windows.Forms.Label]::new()
    $lblView835.Text = 'View:'
    $lblView835.Font = $fontBold
    $lblView835.AutoSize = $true
    $lblView835.Location = [System.Drawing.Point]::new(12, 13)

    $btnView835Invoice = [System.Windows.Forms.Button]::new()
    $btnView835Invoice.Text = 'Invoice'
    $btnView835Invoice.Location = [System.Drawing.Point]::new(52, 9)
    $btnView835Invoice.Size = [System.Drawing.Size]::new(64, 26)
    $btnView835Invoice.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnView835Invoice.FlatAppearance.BorderSize = 1

    $btnView835Check = [System.Windows.Forms.Button]::new()
    $btnView835Check.Text = 'Check'
    $btnView835Check.Location = [System.Drawing.Point]::new(116, 9)
    $btnView835Check.Size = [System.Drawing.Size]::new(58, 26)
    $btnView835Check.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnView835Check.FlatAppearance.BorderSize = 1

    $btnView835File = [System.Windows.Forms.Button]::new()
    $btnView835File.Text = 'File'
    $btnView835File.Location = [System.Drawing.Point]::new(174, 9)
    $btnView835File.Size = [System.Drawing.Size]::new(48, 26)
    $btnView835File.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnView835File.FlatAppearance.BorderSize = 1
    Update-X12ViewSwitcherButtons -ButtonMap @{ Invoice = $btnView835Invoice; Check = $btnView835Check; File = $btnView835File } -ActiveKey 'Invoice' -FontRegular $fontRegular -FontBold $fontBold

    $lblSearch835 = [System.Windows.Forms.Label]::new()
    $lblSearch835.Text = 'Search:'
    $lblSearch835.Font = $fontBold
    $lblSearch835.AutoSize = $true
    $lblSearch835.Location = [System.Drawing.Point]::new(234, 13)

    $txtSearch835 = [System.Windows.Forms.TextBox]::new()
    $txtSearch835.Location = [System.Drawing.Point]::new(286, 10)
    $txtSearch835.Size = [System.Drawing.Size]::new(176, 24)
    $txtSearch835.Font = $fontRegular

    $btnSearch835 = [System.Windows.Forms.Button]::new()
    $btnSearch835.Text = $script:SymSearchArrow
    $btnSearch835.Location = [System.Drawing.Point]::new(464, 9)
    $btnSearch835.Size = [System.Drawing.Size]::new(30, 26)
    $btnSearch835.BackColor = $clrAccent
    $btnSearch835.ForeColor = [System.Drawing.Color]::White
    $btnSearch835.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSearch835.FlatAppearance.BorderSize = 0
    $btnSearch835.Font = $fontPopArrow
    $toolTip.SetToolTip($btnSearch835, 'Search (or press Enter)')

    $lblFile835 = [System.Windows.Forms.Label]::new()
    $lblFile835.Text = 'File:'
    $lblFile835.Font = $fontBold
    $lblFile835.AutoSize = $true
    $lblFile835.Location = [System.Drawing.Point]::new(506, 13)

    $cboFile835 = [System.Windows.Forms.ComboBox]::new()
    $cboFile835.Location = [System.Drawing.Point]::new(536, 10)
    $cboFile835.Size = [System.Drawing.Size]::new(156, 24)
    $cboFile835.DropDownWidth = 300
    $cboFile835.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $lblCheck835 = [System.Windows.Forms.Label]::new()
    $lblCheck835.Text = 'Check:'
    $lblCheck835.Font = $fontBold
    $lblCheck835.AutoSize = $true
    $lblCheck835.Location = [System.Drawing.Point]::new(702, 13)

    $cboCheck835 = [System.Windows.Forms.ComboBox]::new()
    $cboCheck835.Location = [System.Drawing.Point]::new(748, 10)
    $cboCheck835.Size = [System.Drawing.Size]::new(192, 24)
    $cboCheck835.DropDownWidth = 340
    $cboCheck835.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $lblPayer835 = [System.Windows.Forms.Label]::new()
    $lblPayer835.Text = 'Payer:'
    $lblPayer835.Font = $fontBold
    $lblPayer835.AutoSize = $true
    $lblPayer835.Location = [System.Drawing.Point]::new(950, 13)

    $cboPayer835 = [System.Windows.Forms.ComboBox]::new()
    $cboPayer835.Location = [System.Drawing.Point]::new(992, 10)
    $cboPayer835.Size = [System.Drawing.Size]::new(148, 24)
    $cboPayer835.DropDownWidth = 280
    $cboPayer835.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $lblStatus835 = [System.Windows.Forms.Label]::new()
    $lblStatus835.Text = 'Status:'
    $lblStatus835.Font = $fontBold
    $lblStatus835.AutoSize = $true
    $lblStatus835.Location = [System.Drawing.Point]::new(1150, 13)

    $cboStatus835 = [System.Windows.Forms.ComboBox]::new()
    $cboStatus835.Location = [System.Drawing.Point]::new(1196, 10)
    $cboStatus835.Size = [System.Drawing.Size]::new(94, 24)
    $cboStatus835.DropDownWidth = 240
    $cboStatus835.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList

    $btnReset835 = [System.Windows.Forms.Button]::new()
    $btnReset835.Text = 'Reset'
    $btnReset835.Location = [System.Drawing.Point]::new(1296, 9)
    $btnReset835.Size = [System.Drawing.Size]::new(54, 26)
    $btnReset835.FlatStyle = [System.Windows.Forms.FlatStyle]::System

    $lblSearchTip835 = [System.Windows.Forms.Label]::new()
    $lblSearchTip835.Text = "(Invoice, Patient, Member, Member ID, ICN $($script:SymEmDash) press Enter or click $($script:SymSearchArrow))"
    $lblSearchTip835.Font = $fontSubTitle
    $lblSearchTip835.ForeColor = [System.Drawing.Color]::DimGray
    $lblSearchTip835.AutoSize = $true
    $lblSearchTip835.Location = [System.Drawing.Point]::new(286, 37)

    $pnlFilter835.Controls.AddRange(@(
        $lblView835, $btnView835Invoice, $btnView835Check, $btnView835File,
        $lblSearch835, $txtSearch835, $btnSearch835,
        $lblFile835, $cboFile835,
        $lblCheck835, $cboCheck835,
        $lblPayer835, $cboPayer835,
        $lblStatus835, $cboStatus835,
        $btnReset835,
        $lblSearchTip835
    ))

    # Payer / Check / PLB Summary Banner (835)
    $pnlSummary835 = [System.Windows.Forms.Panel]::new()
    $pnlSummary835.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlSummary835.Height = 32
    $pnlSummary835.BackColor = $clrPayerBg
    $pnlSummary835.Padding = [System.Windows.Forms.Padding]::new(14, 5, 14, 4)

    $lblSummary835 = [System.Windows.Forms.Label]::new()
    $lblSummary835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummary835.Font = $fontBold
    $lblSummary835.ForeColor = $clrPayerFg
    $lblSummary835.Text = 'No 835 remittance files loaded. Drag and drop 835 ERA files onto this window or click "+ Add Files..."'
    $lblSummary835.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblSummary835.AutoEllipsis = $true
    $pnlSummary835.Controls.Add($lblSummary835)

    # SplitContainer (835): explicit Size BEFORE MinSize/SplitterDistance/Dock
    $splitMain835 = [System.Windows.Forms.SplitContainer]::new()
    $splitMain835.Size = [System.Drawing.Size]::new(1360, 640)
    $splitMain835.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $splitMain835.SplitterWidth = 6
    $splitMain835.Panel1MinSize = 150
    $splitMain835.Panel2MinSize = 160
    $splitMain835.SplitterDistance = 320
    $splitMain835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitMain835.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)

    # Top: Double-buffered VirtualMode DataGridView (835)
    $dgv835 = [System.Windows.Forms.DataGridView]::new()
    $dgv835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $dgv835.VirtualMode = $true
    $dgv835.ReadOnly = $true
    $dgv835.AllowUserToAddRows = $false
    $dgv835.AllowUserToDeleteRows = $false
    $dgv835.AllowUserToResizeRows = $false
    $dgv835.AllowDrop = $true
    $dgv835.MultiSelect = $false
    $dgv835.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgv835.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::Disable
    $dgv835.RowHeadersVisible = $false
    $dgv835.BackgroundColor = [System.Drawing.Color]::White
    $dgv835.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $dgv835.GridColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $dgv835.AlternatingRowsDefaultCellStyle.BackColor = $clrGridAlt
    $dgv835.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgv835.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $dgv835.ColumnHeadersHeight = 30
    $dgv835.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgv835.EnableHeadersVisualStyles = $false
    $dgv835.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $dgv835.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $dgv835.ColumnHeadersDefaultCellStyle.Font = $fontBold
    $dgv835.RowTemplate.Height = 24
    Enable-DoubleBuffer -Control $dgv835

    $colDefs835 = @(
        @{ Name = 'Invoice';               Header = 'Invoice';       Width = 115; Align = 'Left'   },
        @{ Name = 'PatientName';           Header = 'Patient';       Width = 160; Align = 'Left'   },
        @{ Name = 'EarliestDos';           Header = 'DOS';           Width = 88;  Align = 'Left'   },
        @{ Name = 'ServiceLineCount';      Header = 'Lines';         Width = 48;  Align = 'Right'  },
        @{ Name = 'TotalCharge';           Header = 'Billed';        Width = 86;  Align = 'Right'  },
        @{ Name = 'TotalPaid';             Header = 'Plan Paid';     Width = 88;  Align = 'Right'  },
        @{ Name = 'PatientResponsibility'; Header = 'Pat Resp';      Width = 82;  Align = 'Right'  },
        @{ Name = 'TotalAdjustments';      Header = 'Adjustments';   Width = 88;  Align = 'Right'  },
        @{ Name = 'ICN';                   Header = 'Payer ICN';     Width = 122; Align = 'Left'   },
        @{ Name = 'TraceNumber';           Header = 'Check #';       Width = 118; Align = 'Left'   },
        @{ Name = 'PaymentDate';           Header = 'Paid Date';     Width = 86;  Align = 'Left'   },
        @{ Name = 'PayerName';             Header = 'Payer';         Width = 175; Align = 'Left'   },
        @{ Name = 'PayerId';               Header = 'Payer ID';      Width = 96;  Align = 'Left'   },
        @{ Name = 'ClaimStatusDisplay';    Header = 'Status';        Width = 148; Align = 'Left'   },
        @{ Name = 'Flags';                 Header = 'Flags';         Width = 96;  Align = 'Center' },
        @{ Name = 'FileName';              Header = 'Source File';   Width = 160; Align = 'Left'   }
    )

    foreach ($cd in $colDefs835) {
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
        $dgv835.Columns.Add($col) | Out-Null
    }
    Update-X12ViewerSortHeaders -Grid $dgv835 -SortColumn $state.SortColumn835 -Ascending $state.SortAscending835
    $splitMain835.Panel1.Controls.Add($dgv835)

    # Bottom: Tier 2 835 Preview Pane with 2-mode toggle + Pop-Out arrow
    $pnlPreviewHost835 = [System.Windows.Forms.Panel]::new()
    $pnlPreviewHost835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPreviewHost835.BackColor = [System.Drawing.Color]::White

    $pnlPreviewBar835 = [System.Windows.Forms.Panel]::new()
    $pnlPreviewBar835.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPreviewBar835.Height = 36
    $pnlPreviewBar835.BackColor = $clrSubHeader
    $pnlPreviewBar835.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlPreviewBar835.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblPreviewTitle835 = [System.Windows.Forms.Label]::new()
    $lblPreviewTitle835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblPreviewTitle835.Text = 'Select a remittance claim above to inspect EOB details'
    $lblPreviewTitle835.Font = $fontBold
    $lblPreviewTitle835.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $lblPreviewTitle835.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblPreviewTitle835.AutoEllipsis = $true

    $flpPreviewBtns835 = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpPreviewBtns835.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpPreviewBtns835.AutoSize = $true
    $flpPreviewBtns835.WrapContents = $false
    $flpPreviewBtns835.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpPreviewBtns835.BackColor = $clrSubHeader

    $btnJumpTo837 = [System.Windows.Forms.Button]::new()
    $btnJumpTo837.Text = 'Jump to 837P'
    $btnJumpTo837.Size = [System.Drawing.Size]::new(122, 25)
    $btnJumpTo837.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnJumpTo837.BackColor = [System.Drawing.Color]::FromArgb(15, 118, 110) # Teal 700
    $btnJumpTo837.ForeColor = [System.Drawing.Color]::White
    $btnJumpTo837.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnJumpTo837.FlatAppearance.BorderSize = 0
    $btnJumpTo837.Font = $fontBold
    $btnJumpTo837.Visible = $false
    $toolTip.SetToolTip($btnJumpTo837, 'Jump to matching 837P claim for this invoice')

    $btnOpenEob = [System.Windows.Forms.Button]::new()
    $btnOpenEob.Text = 'Open EOB View'
    $btnOpenEob.Size = [System.Drawing.Size]::new(124, 25)
    $btnOpenEob.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnOpenEob.BackColor = $clrAccent
    $btnOpenEob.ForeColor = [System.Drawing.Color]::White
    $btnOpenEob.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenEob.FlatAppearance.BorderSize = 0
    $btnOpenEob.Font = $fontBold
    $btnOpenEob.Enabled = $false

    $btnModeDetails835 = [System.Windows.Forms.Button]::new()
    $btnModeDetails835.Text = 'Claim Details'
    $btnModeDetails835.Size = [System.Drawing.Size]::new(96, 25)
    $btnModeDetails835.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 0)
    $btnModeDetails835.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnModeDetails835.FlatAppearance.BorderSize = 1

    $btnModeX12835 = [System.Windows.Forms.Button]::new()
    $btnModeX12835.Text = 'ANSI X12'
    $btnModeX12835.Size = [System.Drawing.Size]::new(82, 25)
    $btnModeX12835.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnModeX12835.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnModeX12835.FlatAppearance.BorderSize = 1

    Update-X12ViewerModeButtons -BtnDetails $btnModeDetails835 -BtnX12 $btnModeX12835 -Mode 'Details' -FontRegular $fontRegular -FontBold $fontBold

    $btnPopOut835 = [System.Windows.Forms.Button]::new()
    $btnPopOut835.Text = $script:SymPopOut
    $btnPopOut835.Size = [System.Drawing.Size]::new(34, 25)
    $btnPopOut835.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnPopOut835.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPopOut835.FlatAppearance.BorderSize = 1
    $btnPopOut835.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnPopOut835.BackColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $btnPopOut835.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnPopOut835.Font = $fontPopArrow
    $toolTip.SetToolTip($btnPopOut835, 'Pop out pane into floating window')

    $flpPreviewBtns835.Controls.AddRange(@($btnJumpTo837, $btnOpenEob, $btnModeDetails835, $btnModeX12835, $btnPopOut835))
    $pnlPreviewBar835.Controls.Add($lblPreviewTitle835)
    $pnlPreviewBar835.Controls.Add($flpPreviewBtns835)

    # Graphical 835 Details Panel (default visible) + ANSI X12 RichTextBox (hidden until toggled)
    $detailRefs835 = New-X12ViewerDetailPanel835 -FontRegular $fontRegular -FontBold $fontBold -FontSection $fontSection -FontSmall $fontSubTitle -FontMonoBold $fontMonoBold
    $pnlDetails835 = $detailRefs835.ScrollPanel
    $pnlDetails835.Visible = $true

    $rtbPreview835 = [System.Windows.Forms.RichTextBox]::new()
    $rtbPreview835.Dock = [System.Windows.Forms.DockStyle]::Fill
    $rtbPreview835.ReadOnly = $true
    $rtbPreview835.AllowDrop = $true
    $rtbPreview835.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $rtbPreview835.BackColor = [System.Drawing.Color]::White
    $rtbPreview835.Font = $fontMono
    $rtbPreview835.WordWrap = $false
    $rtbPreview835.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
    $rtbPreview835.Visible = $false

    $pnlPreviewHost835.Controls.Add($pnlDetails835)
    $pnlPreviewHost835.Controls.Add($rtbPreview835)
    $pnlPreviewHost835.Controls.Add($pnlPreviewBar835)
    $splitMain835.Panel2.Controls.Add($pnlPreviewHost835)

    # 835 Check View & File View (hidden until user clicks View -> Check / File)
    $checkView835 = New-X12ViewerCheckView835 -FontRegular $fontRegular -FontBold $fontBold -FontSection $fontSection -FontSmall $fontSubTitle -FontMono $fontMono
    $fileView835  = New-X12ViewerFileView -FileType '835' -FontRegular $fontRegular -FontBold $fontBold -FontSection $fontSection -FontSmall $fontSubTitle

    # Assemble Tab 2 in Dock order (Fill views first, then Tops in reverse visual order)
    $tab835.Controls.Add($splitMain835)
    $tab835.Controls.Add($checkView835.Split)
    $tab835.Controls.Add($fileView835.Split)
    $tab835.Controls.Add($pnlSummary835)
    $tab835.Controls.Add($pnlFilter835)
    #endregion

    #region Non-Blocking Background Import/Restore Progress Bar Strip
    $pnlImportProgress = [System.Windows.Forms.Panel]::new()
    $pnlImportProgress.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlImportProgress.Height = 30
    $pnlImportProgress.BackColor = $clrPayerBg
    $pnlImportProgress.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlImportProgress.Padding = [System.Windows.Forms.Padding]::new(10, 3, 10, 3)
    $pnlImportProgress.Visible = $false

    $pbImport = [System.Windows.Forms.ProgressBar]::new()
    $pbImport.Dock = [System.Windows.Forms.DockStyle]::Left
    $pbImport.Width = 220
    $pbImport.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous

    $btnCancelWork = [System.Windows.Forms.Button]::new()
    $btnCancelWork.Dock = [System.Windows.Forms.DockStyle]::Right
    $btnCancelWork.Width = 76
    $btnCancelWork.Text = 'Cancel'
    $btnCancelWork.BackColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnCancelWork.ForeColor = [System.Drawing.Color]::White
    $btnCancelWork.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCancelWork.FlatAppearance.BorderSize = 0
    $btnCancelWork.Font = $fontBold

    $lblProgress = [System.Windows.Forms.Label]::new()
    $lblProgress.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblProgress.Font = $fontBold
    $lblProgress.ForeColor = $clrPayerFg
    $lblProgress.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblProgress.Padding = [System.Windows.Forms.Padding]::new(10, 0, 10, 0)
    $lblProgress.AutoEllipsis = $true
    $lblProgress.Text = ''

    $pnlImportProgress.Controls.Add($lblProgress)
    $pnlImportProgress.Controls.Add($pbImport)
    $pnlImportProgress.Controls.Add($btnCancelWork)
    #endregion

    #region Bottom Status Bar
    $statusStrip = [System.Windows.Forms.StatusStrip]::new()
    $statusStrip.SizingGrip = $true
    $lblStatus = [System.Windows.Forms.ToolStripStatusLabel]::new()
    $lblStatus.Spring = $true
    $lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblStatus.Text = 'Ready.'

    $lblCacheInfo = [System.Windows.Forms.ToolStripStatusLabel]::new()
    $lblCacheInfo.Text = "Cache: $($state.CacheRoot)"
    $lblCacheInfo.ForeColor = [System.Drawing.Color]::DimGray

    $statusStrip.Items.AddRange(@($lblStatus, $lblCacheInfo))
    #endregion

    # Assemble Form in correct Dock order (Fill first, then Top, then Bottom inner-to-outer)
    $form.Controls.Add($tabMain)
    $form.Controls.Add($pnlHeader)
    $form.Controls.Add($pnlImportProgress)
    $form.Controls.Add($statusStrip)

    # Background worker polling timers (60ms — keeps UI responsive during multi-file imports & cache restore)
    $importPollTimer = [System.Windows.Forms.Timer]::new()
    $importPollTimer.Interval = 60

    $restorePollTimer = [System.Windows.Forms.Timer]::new()
    $restorePollTimer.Interval = 60

    # Shared ContextMenuStrip for right-click copy on grids
    $gridContextMenu = [System.Windows.Forms.ContextMenuStrip]::new()

    # Central UI Context object attached to $form.Tag and every event-emitting control's .Tag
    $ctx = [PSCustomObject]@{
        Form                  = $form
        State                 = $state
        FontRegular           = $fontRegular
        FontBold              = $fontBold
        ToolTip               = $toolTip
        GridContextMenu       = $gridContextMenu
        # Progress & Async Timers
        ProgressPanel         = $pnlImportProgress
        ProgressBar           = $pbImport
        ProgressLabel         = $lblProgress
        BtnCancelWork         = $btnCancelWork
        ImportPollTimer       = $importPollTimer
        RestorePollTimer      = $restorePollTimer
        # 837P controls
        Grid                  = $dgv
        SearchBox             = $txtSearch
        BtnSearch837          = $btnSearch837
        BtnView837Claim       = $btnView837Claim
        BtnView837File        = $btnView837File
        FileView837           = $fileView837
        FileFilter            = $cboFileFilter
        PayerFilter           = $cboPayerFilter
        SummaryBanner         = $lblSummaryBanner
        PreviewTitle          = $lblPreviewTitle
        PreviewBox            = $rtbPreview
        PreviewHost           = $pnlPreviewHost
        SplitMain             = $splitMain
        BtnRemoveFile         = $btnRemoveFile
        BtnJumpTo835          = $btnJumpTo835
        BtnOpenCms1500        = $btnOpenCms1500
        BtnModeDetails        = $btnModeDetails
        BtnModeX12            = $btnModeX12
        BtnPopOut             = $btnPopOut
        DetailPanel837        = $pnlDetails837
        DetailStack837        = $detailRefs837.Stack
        DetailLinesGrid837    = $detailRefs837.LinesGrid
        DetailCobCard837      = $detailRefs837.CobCard
        DetailCobHeader837    = $detailRefs837.CobHeaderButton
        DetailCobBody837      = $detailRefs837.CobBody
        DetailCobGrid837      = $detailRefs837.CobLinesGrid
        DetailSummaryLabel837 = $detailRefs837.PayerStripLabel
        DetailRefs837         = $detailRefs837
        StatusLabel           = $lblStatus
        PendingInitialFiles   = @()
        # Tabs & 835 controls
        TabControl            = $tabMain
        Tab837P               = $tab837P
        Tab835                = $tab835
        Grid835               = $dgv835
        SearchBox835          = $txtSearch835
        BtnSearch835          = $btnSearch835
        BtnView835Invoice     = $btnView835Invoice
        BtnView835Check       = $btnView835Check
        BtnView835File        = $btnView835File
        CheckView835          = $checkView835
        FileView835           = $fileView835
        FileFilter835         = $cboFile835
        CheckFilter835        = $cboCheck835
        PayerFilter835        = $cboPayer835
        StatusFilter835       = $cboStatus835
        SummaryBanner835      = $lblSummary835
        PreviewTitle835       = $lblPreviewTitle835
        PreviewBox835         = $rtbPreview835
        PreviewHost835        = $pnlPreviewHost835
        SplitMain835          = $splitMain835
        BtnJumpTo837          = $btnJumpTo837
        BtnOpenEob            = $btnOpenEob
        BtnModeDetails835     = $btnModeDetails835
        BtnModeX12835         = $btnModeX12835
        BtnPopOut835          = $btnPopOut835
        DetailPanel835        = $pnlDetails835
        DetailStack835        = $detailRefs835.Stack
        DetailLinesGrid835    = $detailRefs835.LinesGrid
        DetailPlbCard835      = $detailRefs835.PlbCard
        DetailPlbHeader835    = $detailRefs835.PlbHeaderButton
        DetailPlbBody835      = $detailRefs835.PlbBody
        DetailPlbGrid835      = $detailRefs835.PlbGrid
        DetailSummaryLabel835 = $detailRefs835.PayerStripLabel
        DetailRefs835         = $detailRefs835
        Colors835             = $grid835Colors
    }

    foreach ($ctrl in @(
        $form, $tabMain, $dgv, $rtbPreview, $pnlDetails837, $detailRefs837.LinesGrid,
        $detailRefs837.CobHeaderButton, $detailRefs837.CobLinesGrid,
        $txtSearch, $btnSearch837, $btnView837Claim, $btnView837File,
        $cboFileFilter, $cboPayerFilter, $btnResetFilters,
        $btnAddFiles, $btnRemoveFile, $btnClearCache, $btnExportCsv,
        $btnJumpTo835, $btnOpenCms1500, $btnModeDetails, $btnModeX12, $btnPopOut,
        $dgv835, $rtbPreview835, $pnlDetails835, $detailRefs835.LinesGrid,
        $detailRefs835.PlbHeaderButton, $detailRefs835.PlbGrid,
        $txtSearch835, $btnSearch835, $btnView835Invoice, $btnView835Check, $btnView835File,
        $cboFile835, $cboCheck835, $cboPayer835, $cboStatus835,
        $btnReset835, $btnJumpTo837, $btnOpenEob, $btnModeDetails835, $btnModeX12835, $btnPopOut835,
        $btnCancelWork, $importPollTimer, $restorePollTimer,
        $checkView835.Grid, $checkView835.ScrollPanel, $checkView835.PlbGrid,
        $checkView835.BtnViewInvoices, $checkView835.BtnModeDetails, $checkView835.BtnModeX12,
        $fileView837.Grid, $fileView837.ScrollPanel, $fileView837.BtnDrillPrimary, $fileView837.BtnRemoveFile,
        $fileView835.Grid, $fileView835.ScrollPanel, $fileView835.BtnDrillPrimary, $fileView835.BtnDrillChecks, $fileView835.BtnRemoveFile
    )) {
        if ($null -ne $ctrl) { $ctrl.Tag = $ctx }
    }

    #region Event Wiring (all handlers resolve context from $sender.Tag — zero closure bugs!)

    # Drag-and-drop across Form, TabControl, Grids, Preview RichTextBoxes, and Graphical Detail Panels
    $onDragEnter = {
        param($sender, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        } else {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::None
        }
    }
    $onDragDrop = {
        param($sender, $e)
        if ($e.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $dropped = [string[]]$e.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
            Invoke-X12ViewerImportFiles -Ctx $sender.Tag -InputPaths $dropped
        }
    }
    foreach ($dropCtrl in @(
        $form, $tabMain, $dgv, $dgv835, $rtbPreview, $rtbPreview835,
        $pnlDetails837, $pnlDetails835, $detailRefs837.LinesGrid, $detailRefs835.LinesGrid,
        $checkView835.Grid, $fileView837.Grid, $fileView835.Grid
    )) {
        $dropCtrl.add_DragEnter($onDragEnter)
        $dropCtrl.add_DragDrop($onDragDrop)
    }

    # Background polling timers & Cancel button
    $importPollTimer.add_Tick({
        param($sender, $e)
        Step-X12BackgroundImport -Ctx $sender.Tag
    })
    $restorePollTimer.add_Tick({
        param($sender, $e)
        Step-X12BackgroundRestore -Ctx $sender.Tag
    })
    $btnCancelWork.add_Click({
        param($sender, $e)
        Stop-X12BackgroundImport -Ctx $sender.Tag
    })

    # Width sync when graphical detail panels resize
    $pnlDetails837.add_Resize({
        param($sender, $e)
        $cObj = $sender.Tag
        Sync-X12ViewerDetailWidth -ScrollHost $cObj.DetailPanel837 -Stack $cObj.DetailStack837
    })
    $pnlDetails835.add_Resize({
        param($sender, $e)
        $cObj = $sender.Tag
        Sync-X12ViewerDetailWidth -ScrollHost $cObj.DetailPanel835 -Stack $cObj.DetailStack835
    })
    $checkView835.ScrollPanel.add_Resize({
        param($sender, $e)
        $cObj = $sender.Tag
        Sync-X12ViewerDetailWidth -ScrollHost $cObj.CheckView835.ScrollPanel -Stack $cObj.CheckView835.Stack
    })
    $fileView837.ScrollPanel.add_Resize({
        param($sender, $e)
        $cObj = $sender.Tag
        Sync-X12ViewerDetailWidth -ScrollHost $cObj.FileView837.ScrollPanel -Stack $cObj.FileView837.Stack
    })
    $fileView835.ScrollPanel.add_Resize({
        param($sender, $e)
        $cObj = $sender.Tag
        Sync-X12ViewerDetailWidth -ScrollHost $cObj.FileView835.ScrollPanel -Stack $cObj.FileView835.Stack
    })

    # Right-click & Ctrl+C copy on detail, check, and file grids
    $onDetailGridMouseDown = {
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
            $hit = $sender.HitTest($e.X, $e.Y)
            if ($hit.RowIndex -ge 0 -and $hit.ColumnIndex -ge 0) {
                Show-X12ViewerGridContextMenu -Grid $sender -Ctx $sender.Tag -RowIndex $hit.RowIndex -ColIndex $hit.ColumnIndex -GridKind 'Detail' -ClientPoint ([System.Drawing.Point]::new($e.X, $e.Y))
            }
        }
    }
    $onDetailGridKeyDown = {
        param($sender, $e)
        if ($e.Control -and $e.KeyCode -eq [System.Windows.Forms.Keys]::C) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            Invoke-X12ViewerCopyGridCell -Grid $sender -Ctx $sender.Tag | Out-Null
        }
    }
    foreach ($dg in @(
        $detailRefs837.LinesGrid, $detailRefs837.CobLinesGrid,
        $detailRefs835.LinesGrid, $detailRefs835.PlbGrid,
        $checkView835.Grid, $checkView835.PlbGrid,
        $fileView837.Grid, $fileView835.Grid
    )) {
        $dg.add_MouseDown($onDetailGridMouseDown)
        $dg.add_KeyDown($onDetailGridKeyDown)
    }

    # Tab switch handler
    $tabMain.add_SelectedIndexChanged({
        param($sender, $e)
        $cObj = $sender.Tag
        Invoke-X12ViewerUpdateRemoveFileButton -Ctx $cObj
        if ($cObj.TabControl.SelectedTab -eq $cObj.Tab835) {
            Sync-X12ViewerDetailWidth -ScrollHost $cObj.DetailPanel835 -Stack $cObj.DetailStack835
        } else {
            Sync-X12ViewerDetailWidth -ScrollHost $cObj.DetailPanel837 -Stack $cObj.DetailStack837
        }
    })

    #region 837P Grid & Filter Events
    $dgv.add_CellValueNeeded({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $cObj.State.FilteredClaims.Count) { return }
        $c = $cObj.State.FilteredClaims[$e.RowIndex]
        $colName = $sender.Columns[$e.ColumnIndex].Name
        switch ($colName) {
            'Invoice'             { $e.Value = $c.Invoice }
            'PatientName'         { $e.Value = $c.PatientName }
            'MemberName'          { $e.Value = $c.MemberName }
            'MemberId'            { $e.Value = $c.MemberId }
            'PatientRelationship' { $e.Value = $c.PatientRelationship }
            'FilingOrderCode'     { $e.Value = Get-X12FilingShortCode -ClaimSummary $c }
            'EarliestDos'         {
                if ($c.LatestDos -and $c.LatestDos -ne $c.EarliestDos) {
                    $e.Value = "$($c.EarliestDos)+"
                } else {
                    $e.Value = $c.EarliestDos
                }
            }
            'ServiceLineCount'    { $e.Value = $c.ServiceLineCount }
            'TotalCharge'         { $e.Value = "{0:C2}" -f ([decimal]$c.TotalCharge) }
            'FrequencyCode'       { $e.Value = $c.FrequencyCode }
            'DisplayICN'          { $e.Value = $c.DisplayICN }
            'PayerName'           { $e.Value = $c.PayerName }
            'PayerId'             { $e.Value = $c.PayerId }
            'RemarksPreview'      { $e.Value = $c.RemarksPreview }
            'FileName'            { $e.Value = $c.FileName }
        }
    })

    $dgv.add_ColumnHeaderMouseClick({
        param($sender, $e)
        $cObj = $sender.Tag
        $clickedCol = $sender.Columns[$e.ColumnIndex].Name
        if ($cObj.State.SortColumn -eq $clickedCol) {
            $cObj.State.SortAscending = -not $cObj.State.SortAscending
        } else {
            $cObj.State.SortColumn = $clickedCol
            $cObj.State.SortAscending = $true
        }
        Invoke-X12ViewerApplySort -Ctx $cObj
        $sender.Invalidate()
        if ($cObj.State.FilteredClaims.Count -gt 0) {
            Invoke-X12ViewerLoadSelectedClaim -Ctx $cObj
        }
    })

    $dgv.add_SelectionChanged({
        param($sender, $e)
        if ($sender.Tag.State.SuppressEvents) { return }
        Invoke-X12ViewerLoadSelectedClaim -Ctx $sender.Tag
    })

    $dgv.add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        Invoke-X12ViewerOpenCms1500 -Ctx $sender.Tag
    })

    $dgv.add_MouseDown({
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
            $hit = $sender.HitTest($e.X, $e.Y)
            if ($hit.RowIndex -ge 0 -and $hit.ColumnIndex -ge 0) {
                Show-X12ViewerGridContextMenu -Grid $sender -Ctx $sender.Tag -RowIndex $hit.RowIndex -ColIndex $hit.ColumnIndex -GridKind '837P' -ClientPoint ([System.Drawing.Point]::new($e.X, $e.Y))
            }
        }
    })

    $dgv.add_KeyDown({
        param($sender, $e)
        if ($e.Control -and $e.KeyCode -eq [System.Windows.Forms.Keys]::C) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            Invoke-X12ViewerCopyGridCell -Grid $sender -Ctx $sender.Tag | Out-Null
        } elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            Invoke-X12ViewerOpenCms1500 -Ctx $sender.Tag
        }
    })

    # 837P View switcher buttons (Claim | File)
    $btnView837Claim.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetView837 -Ctx $sender.Tag -View 'Claim'
    })
    $btnView837File.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetView837 -Ctx $sender.Tag -View 'File'
    })

    # 837P Search triggers ONLY on Enter, Escape (clear), or clicking the arrow button
    $txtSearch.add_KeyDown({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            if ($cObj.State.View837 -ne 'Claim') { Invoke-X12ViewerSetView837 -Ctx $cObj -View 'Claim' }
            Invoke-X12ViewerApplyFilters -Ctx $cObj
        } elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            if ($sender.Text -ne '') {
                $sender.Text = ''
                Invoke-X12ViewerApplyFilters -Ctx $cObj
            }
        }
    })
    $btnSearch837.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.View837 -ne 'Claim') { Invoke-X12ViewerSetView837 -Ctx $cObj -View 'Claim' }
        Invoke-X12ViewerApplyFilters -Ctx $cObj
    })

    $onFilterControlChanged = {
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.SuppressEvents) { return }
        Invoke-X12ViewerApplyFilters -Ctx $cObj
    }
    $cboFileFilter.add_SelectedIndexChanged($onFilterControlChanged)
    $cboPayerFilter.add_SelectedIndexChanged($onFilterControlChanged)

    $btnResetFilters.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $cObj.State.SuppressEvents = $true
        try {
            $cObj.SearchBox.Text = ''
            if ($cObj.FileFilter.Items.Count -gt 0)  { $cObj.FileFilter.SelectedIndex = 0 }
            if ($cObj.PayerFilter.Items.Count -gt 0) { $cObj.PayerFilter.SelectedIndex = 0 }
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerApplyFilters -Ctx $cObj
    })

    # 837P File View events (Selection, Drill-down to Claims, Remove File)
    $fileView837.Grid.add_SelectionChanged({
        param($sender, $e)
        $cObj = $sender.Tag
        Invoke-X12ViewerLoadSelectedFileCore -Ctx $cObj -FileView $cObj.FileView837
    })
    $onDrillFile837 = {
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.FileView837.Grid.SelectedRows.Count -eq 0) { return }
        $fObj = $cObj.FileView837.Grid.SelectedRows[0].Tag
        if ($null -eq $fObj) { return }
        $cObj.State.SuppressEvents = $true
        try {
            for ($fi = 1; $fi -lt $cObj.FileFilter.Items.Count; $fi++) {
                $it = [string]$cObj.FileFilter.Items[$fi]
                if ($it.StartsWith("$($fObj.FileName) (", [System.StringComparison]::OrdinalIgnoreCase)) {
                    $cObj.FileFilter.SelectedIndex = $fi
                    break
                }
            }
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerApplyFilters -Ctx $cObj
        Invoke-X12ViewerSetView837 -Ctx $cObj -View 'Claim'
    }
    $fileView837.BtnDrillPrimary.add_Click($onDrillFile837)
    $fileView837.Grid.add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        $cObj = $sender.Tag
        $cObj.FileView837.BtnDrillPrimary.PerformClick()
    })
    $fileView837.BtnRemoveFile.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.FileView837.Grid.SelectedRows.Count -eq 0) { return }
        $fObj = $cObj.FileView837.Grid.SelectedRows[0].Tag
        if ($null -ne $fObj) {
            Invoke-X12ViewerRemoveFileById -Ctx $cObj -FileId $fObj.FileId -FileName $fObj.FileName
        }
    })

    $btnJumpTo835.add_Click({
        param($sender, $e)
        [void](Invoke-X12ViewerJumpToMatching835 -Ctx $sender.Tag)
    })
    $btnOpenCms1500.add_Click({
        param($sender, $e)
        Invoke-X12ViewerOpenCms1500 -Ctx $sender.Tag
    })
    $btnModeDetails.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetPreviewMode -Ctx $sender.Tag -Mode 'Details'
    })
    $btnModeX12.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetPreviewMode -Ctx $sender.Tag -Mode 'X12'
    })
    $btnPopOut.add_Click({
        param($sender, $e)
        Invoke-X12ViewerTogglePopOut -Ctx $sender.Tag
    })
    $detailRefs837.CobHeaderButton.add_Click({
        param($sender, $e)
        Invoke-X12ViewerToggleCob -Ctx $sender.Tag
    })
    #endregion

    #region 835 Grid & Filter Events
    $dgv835.add_CellValueNeeded({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $cObj.State.FilteredClaims835.Count) { return }
        $c = $cObj.State.FilteredClaims835[$e.RowIndex]
        $colName = $sender.Columns[$e.ColumnIndex].Name
        switch ($colName) {
            'Invoice'               { $e.Value = $c.Invoice }
            'PatientName'           { $e.Value = $c.PatientName }
            'ClaimStatusDisplay'    {
                $lbl = [string](Get-SafeProp $c 'ClaimStatusLabel' '')
                $e.Value = if ($lbl) { "$($c.ClaimStatusCode) - $lbl" } else { $c.ClaimStatusCode }
            }
            'EarliestDos'           {
                if ($c.LatestDos -and $c.LatestDos -ne $c.EarliestDos) {
                    $e.Value = "$($c.EarliestDos)+"
                } else {
                    $e.Value = $c.EarliestDos
                }
            }
            'ServiceLineCount'      { $e.Value = $c.ServiceLineCount }
            'TotalCharge'           { $e.Value = "{0:C2}" -f ([decimal]$c.TotalCharge) }
            'TotalPaid'             { $e.Value = "{0:C2}" -f ([decimal]$c.TotalPaid) }
            'PatientResponsibility' { $e.Value = "{0:C2}" -f ([decimal]$c.PatientResponsibility) }
            'TotalAdjustments'      { $e.Value = "{0:C2}" -f ([decimal]$c.TotalAdjustments) }
            'ICN'                   { $e.Value = $c.ICN }
            'TraceNumber'           { $e.Value = $c.TraceNumber }
            'PaymentDate'           { $e.Value = $c.PaymentDate }
            'PayerName'             { $e.Value = $c.PayerName }
            'PayerId'               { $e.Value = $c.PayerId }
            'Flags'                 { $e.Value = Format-X12835ClaimFlags -ClaimSummary $c }
            'FileName'              { $e.Value = $c.FileName }
        }
    })

    $dgv835.add_CellFormatting({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $cObj.State.FilteredClaims835.Count) { return }
        $c      = $cObj.State.FilteredClaims835[$e.RowIndex]
        $clrs   = $cObj.Colors835
        $stCode = [string](Get-SafeProp $c 'ClaimStatusCode' '')
        $paid   = [decimal](Get-SafeProp $c 'TotalPaid' 0)
        $chg    = [decimal](Get-SafeProp $c 'TotalCharge' 0)
        $patR   = [decimal](Get-SafeProp $c 'PatientResponsibility' 0)
        $colNm  = $sender.Columns[$e.ColumnIndex].Name

        $isRev = ($stCode -eq '22' -or $paid -lt [decimal]0)
        $isDen = (-not $isRev) -and ($stCode -eq '4' -or ($paid -eq [decimal]0 -and $chg -gt [decimal]0 -and $patR -eq [decimal]0))

        if ($isRev) {
            if ($colNm -eq 'ClaimStatusDisplay') {
                $e.CellStyle.BackColor = $clrs.ReversalCellBg
                $e.CellStyle.ForeColor = $clrs.ReversalCellFg
            } else {
                $e.CellStyle.BackColor = $clrs.ReversalRowBg
            }
        } elseif ($isDen) {
            if ($colNm -eq 'ClaimStatusDisplay') {
                $e.CellStyle.BackColor = $clrs.DeniedCellBg
                $e.CellStyle.ForeColor = $clrs.DeniedCellFg
            } else {
                $e.CellStyle.BackColor = $clrs.DeniedRowBg
            }
        } elseif ($colNm -eq 'ClaimStatusDisplay') {
            if (($stCode -eq '1' -or $stCode -eq '2' -or $stCode -eq '3') -and $paid -gt [decimal]0) {
                $e.CellStyle.BackColor = $clrs.PaidCellBg
                $e.CellStyle.ForeColor = $clrs.PaidCellFg
            } elseif ($stCode -eq '19' -or $stCode -eq '20' -or $stCode -eq '21') {
                $e.CellStyle.BackColor = $clrs.ForwardedCellBg
                $e.CellStyle.ForeColor = $clrs.ForwardedCellFg
            }
        }
    })

    $dgv835.add_ColumnHeaderMouseClick({
        param($sender, $e)
        $cObj = $sender.Tag
        $clickedCol = $sender.Columns[$e.ColumnIndex].Name
        if ($cObj.State.SortColumn835 -eq $clickedCol) {
            $cObj.State.SortAscending835 = -not $cObj.State.SortAscending835
        } else {
            $cObj.State.SortColumn835 = $clickedCol
            $cObj.State.SortAscending835 = $true
        }
        Invoke-X12ViewerApplySort835 -Ctx $cObj
        $sender.Invalidate()
        if ($cObj.State.FilteredClaims835.Count -gt 0) {
            Invoke-X12ViewerLoadSelectedClaim835 -Ctx $cObj
        }
    })

    $dgv835.add_SelectionChanged({
        param($sender, $e)
        if ($sender.Tag.State.SuppressEvents) { return }
        Invoke-X12ViewerLoadSelectedClaim835 -Ctx $sender.Tag
    })

    $dgv835.add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        Invoke-X12ViewerOpenEob -Ctx $sender.Tag
    })

    $dgv835.add_MouseDown({
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right) {
            $hit = $sender.HitTest($e.X, $e.Y)
            if ($hit.RowIndex -ge 0 -and $hit.ColumnIndex -ge 0) {
                Show-X12ViewerGridContextMenu -Grid $sender -Ctx $sender.Tag -RowIndex $hit.RowIndex -ColIndex $hit.ColumnIndex -GridKind '835' -ClientPoint ([System.Drawing.Point]::new($e.X, $e.Y))
            }
        }
    })

    $dgv835.add_KeyDown({
        param($sender, $e)
        if ($e.Control -and $e.KeyCode -eq [System.Windows.Forms.Keys]::C) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            Invoke-X12ViewerCopyGridCell -Grid $sender -Ctx $sender.Tag | Out-Null
        } elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            Invoke-X12ViewerOpenEob -Ctx $sender.Tag
        }
    })

    # 835 View switcher buttons (Invoice | Check | File)
    $btnView835Invoice.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetView835 -Ctx $sender.Tag -View 'Invoice'
    })
    $btnView835Check.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetView835 -Ctx $sender.Tag -View 'Check'
    })
    $btnView835File.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetView835 -Ctx $sender.Tag -View 'File'
    })

    # 835 Search triggers ONLY on Enter, Escape (clear), or clicking the arrow button
    $txtSearch835.add_KeyDown({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            if ($cObj.State.View835 -eq 'Check') {
                Invoke-X12ViewerRefreshChecks835 -Ctx $cObj
            } else {
                if ($cObj.State.View835 -ne 'Invoice') { Invoke-X12ViewerSetView835 -Ctx $cObj -View 'Invoice' }
                Invoke-X12ViewerApplyFilters835 -Ctx $cObj
            }
        } elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $e.Handled = $true
            $e.SuppressKeyPress = $true
            if ($sender.Text -ne '') {
                $sender.Text = ''
                Invoke-X12ViewerApplyFilters835 -Ctx $cObj
                if ($cObj.State.View835 -eq 'Check') { Invoke-X12ViewerRefreshChecks835 -Ctx $cObj }
            }
        }
    })
    $btnSearch835.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.View835 -eq 'Check') {
            Invoke-X12ViewerRefreshChecks835 -Ctx $cObj
        } else {
            if ($cObj.State.View835 -ne 'Invoice') { Invoke-X12ViewerSetView835 -Ctx $cObj -View 'Invoice' }
            Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        }
    })

    $onFileOrPayer835Changed = {
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.SuppressEvents) { return }
        Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $cObj
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        if ($cObj.State.View835 -eq 'Check') { Invoke-X12ViewerRefreshChecks835 -Ctx $cObj }
    }
    $onFilter835Changed = {
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.SuppressEvents) { return }
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
    }
    $cboFile835.add_SelectedIndexChanged($onFileOrPayer835Changed)
    $cboPayer835.add_SelectedIndexChanged($onFileOrPayer835Changed)
    $cboCheck835.add_SelectedIndexChanged($onFilter835Changed)
    $cboStatus835.add_SelectedIndexChanged($onFilter835Changed)

    $btnReset835.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $cObj.State.SuppressEvents = $true
        try {
            $cObj.SearchBox835.Text = ''
            if ($cObj.FileFilter835.Items.Count -gt 0)   { $cObj.FileFilter835.SelectedIndex = 0 }
            if ($cObj.PayerFilter835.Items.Count -gt 0)  { $cObj.PayerFilter835.SelectedIndex = 0 }
            if ($cObj.StatusFilter835.Items.Count -gt 0) { $cObj.StatusFilter835.SelectedIndex = 0 }
            Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $cObj
            if ($cObj.CheckFilter835.Items.Count -gt 0)  { $cObj.CheckFilter835.SelectedIndex = 0 }
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        if ($cObj.State.View835 -eq 'Check') { Invoke-X12ViewerRefreshChecks835 -Ctx $cObj }
    })

    # 835 Check View events (Selection, VirtualMode PLB Grid, Column Sort, Mode Toggle, Drill-down)
    $checkView835.PlbGrid.add_CellValueNeeded({
        param($sender, $e)
        $cObj = $sender.Tag
        $items = @($cObj.CheckView835.PlbItems)
        if ($e.RowIndex -lt 0 -or $e.RowIndex -ge $items.Count) { return }
        $pi = $items[$e.RowIndex]
        switch ($sender.Columns[$e.ColumnIndex].Name) {
            'ProviderId'  { $e.Value = [string](Get-SafeProp $pi 'ProviderId' '') }
            'FiscalDate'  { $e.Value = [string](Get-SafeProp $pi 'FiscalPeriodDate' '') }
            'Reason'      { $e.Value = [string](Get-SafeProp $pi 'ReasonCode' '') }
            'Description' {
                $rc = [string](Get-SafeProp $pi 'ReasonCode' '')
                $rl = [string](Get-SafeProp $pi 'ReasonLabel' '')
                if ([string]::IsNullOrEmpty($rl) -and $rc -and (Get-Command -Name 'Get-X12PlbReasonLabel' -ErrorAction SilentlyContinue)) {
                    $rl = Get-X12PlbReasonLabel $rc
                }
                $e.Value = $rl
            }
            'ReferenceId' { $e.Value = [string](Get-SafeProp $pi 'ReferenceId' '') }
            'Amount'      { $e.Value = ("{0:C2}" -f [decimal](Get-SafeProp $pi 'Amount' 0)) }
        }
    })
    $checkView835.Grid.add_SelectionChanged({
        param($sender, $e)
        Invoke-X12ViewerLoadSelectedCheck835 -Ctx $sender.Tag
    })
    $checkView835.Grid.add_ColumnHeaderMouseClick({
        param($sender, $e)
        $cObj = $sender.Tag
        $clickedCol = $sender.Columns[$e.ColumnIndex].Name
        if ($cObj.State.SortColumnChecks835 -eq $clickedCol) {
            $cObj.State.SortAscendingChecks835 = -not $cObj.State.SortAscendingChecks835
        } else {
            $cObj.State.SortColumnChecks835 = $clickedCol
            $cObj.State.SortAscendingChecks835 = $true
        }
        Invoke-X12ViewerRefreshChecks835 -Ctx $cObj
    })
    $checkView835.BtnModeDetails.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetCheckMode835 -Ctx $sender.Tag -Mode 'Details'
    })
    $checkView835.BtnModeX12.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetCheckMode835 -Ctx $sender.Tag -Mode 'X12'
    })
    $checkView835.BtnViewInvoices.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $chk = $cObj.State.SelectedCheckViewObj
        if ($null -eq $chk) { return }
        $cObj.State.SuppressEvents = $true
        try {
            $cObj.SearchBox835.Text = ''
            if ($cObj.FileFilter835.Items.Count -gt 0)   { $cObj.FileFilter835.SelectedIndex = 0 }
            if ($cObj.PayerFilter835.Items.Count -gt 0)  { $cObj.PayerFilter835.SelectedIndex = 0 }
            if ($cObj.StatusFilter835.Items.Count -gt 0) { $cObj.StatusFilter835.SelectedIndex = 0 }
            Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $cObj
            for ($ci = 1; $ci -lt $cObj.State.CheckDropdownMap835.Count; $ci++) {
                $mChk = $cObj.State.CheckDropdownMap835[$ci]
                if ($null -ne $mChk -and $mChk.FileId -eq $chk.FileId -and [int]$mChk.CheckIndex -eq [int]$chk.CheckIndex) {
                    $cObj.CheckFilter835.SelectedIndex = $ci
                    break
                }
            }
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        Invoke-X12ViewerSetView835 -Ctx $cObj -View 'Invoice'
    })
    $checkView835.Grid.add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        $sender.Tag.CheckView835.BtnViewInvoices.PerformClick()
    })

    # 835 File View events (Selection, Drill-down to Invoices / Checks, Remove File)
    $fileView835.Grid.add_SelectionChanged({
        param($sender, $e)
        $cObj = $sender.Tag
        Invoke-X12ViewerLoadSelectedFileCore -Ctx $cObj -FileView $cObj.FileView835
    })
    $fileView835.BtnDrillPrimary.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.FileView835.Grid.SelectedRows.Count -eq 0) { return }
        $fObj = $cObj.FileView835.Grid.SelectedRows[0].Tag
        if ($null -eq $fObj) { return }
        $cObj.State.SuppressEvents = $true
        try {
            for ($fi = 1; $fi -lt $cObj.State.FileDropdownMap835.Count; $fi++) {
                $mFile = $cObj.State.FileDropdownMap835[$fi]
                if ($null -ne $mFile -and $mFile.FileId -eq $fObj.FileId) {
                    $cObj.FileFilter835.SelectedIndex = $fi
                    break
                }
            }
            Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $cObj
            if ($cObj.CheckFilter835.Items.Count -gt 0) { $cObj.CheckFilter835.SelectedIndex = 0 }
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        Invoke-X12ViewerSetView835 -Ctx $cObj -View 'Invoice'
    })
    $fileView835.BtnDrillChecks.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.FileView835.Grid.SelectedRows.Count -eq 0) { return }
        $fObj = $cObj.FileView835.Grid.SelectedRows[0].Tag
        if ($null -eq $fObj) { return }
        $cObj.State.SuppressEvents = $true
        try {
            for ($fi = 1; $fi -lt $cObj.State.FileDropdownMap835.Count; $fi++) {
                $mFile = $cObj.State.FileDropdownMap835[$fi]
                if ($null -ne $mFile -and $mFile.FileId -eq $fObj.FileId) {
                    $cObj.FileFilter835.SelectedIndex = $fi
                    break
                }
            }
            Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $cObj
        } finally {
            $cObj.State.SuppressEvents = $false
        }
        Invoke-X12ViewerSetView835 -Ctx $cObj -View 'Check'
    })
    $fileView835.Grid.add_CellDoubleClick({
        param($sender, $e)
        if ($e.RowIndex -lt 0) { return }
        $sender.Tag.FileView835.BtnDrillPrimary.PerformClick()
    })
    $fileView835.BtnRemoveFile.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.FileView835.Grid.SelectedRows.Count -eq 0) { return }
        $fObj = $cObj.FileView835.Grid.SelectedRows[0].Tag
        if ($null -ne $fObj) {
            Invoke-X12ViewerRemoveFileById -Ctx $cObj -FileId $fObj.FileId -FileName $fObj.FileName
        }
    })

    $btnJumpTo837.add_Click({
        param($sender, $e)
        [void](Invoke-X12ViewerJumpToMatching837 -Ctx $sender.Tag)
    })
    $btnOpenEob.add_Click({
        param($sender, $e)
        Invoke-X12ViewerOpenEob -Ctx $sender.Tag
    })
    $btnModeDetails835.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetPreviewMode835 -Ctx $sender.Tag -Mode 'Details'
    })
    $btnModeX12835.add_Click({
        param($sender, $e)
        Invoke-X12ViewerSetPreviewMode835 -Ctx $sender.Tag -Mode 'X12'
    })
    $btnPopOut835.add_Click({
        param($sender, $e)
        Invoke-X12ViewerTogglePopOut835 -Ctx $sender.Tag
    })
    $detailRefs835.PlbHeaderButton.add_Click({
        param($sender, $e)
        Invoke-X12ViewerTogglePlb835 -Ctx $sender.Tag
    })
    #endregion

    #region Global Header Action Buttons
    $btnAddFiles.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $ofd = [System.Windows.Forms.OpenFileDialog]::new()
        $ofd.Title = 'Select ANSI X12 837P / 835 Files (Read-Only)'
        $ofd.Filter = 'All Supported EDI Files (*.837;*.835;*.clm;*.txt)|*.837;*.835;*.clm;*.txt|837P Claim Files (*.837;*.clm;*.txt)|*.837;*.clm;*.txt|835 ERA Files (*.835;*.txt)|*.835;*.txt|All Files (*.*)|*.*'
        $ofd.Multiselect = $true
        if ($ofd.ShowDialog($cObj.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
            Invoke-X12ViewerImportFiles -Ctx $cObj -InputPaths $ofd.FileNames
        }
        $ofd.Dispose()
    })

    $btnRemoveFile.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $is835Tab = ($cObj.TabControl.SelectedTab -eq $cObj.Tab835)
        $matchEntry = $null
        $fn = ''

        if ($is835Tab) {
            $selIdx = $cObj.FileFilter835.SelectedIndex
            if ($selIdx -le 0 -or $selIdx -ge $cObj.State.FileDropdownMap835.Count) { return }
            $matchEntry = $cObj.State.FileDropdownMap835[$selIdx]
            if ($null -eq $matchEntry) { return }
            $fn = $matchEntry.FileName
        } else {
            if ($cObj.FileFilter.SelectedIndex -le 0) { return }
            $selectedFileText = [string]$cObj.FileFilter.SelectedItem
            $fn = $selectedFileText -replace '\s+\(\d+\s+claims\)$', ''
            $matchEntry = @($cObj.State.Session.LoadedFiles.Values | Where-Object {
                (Get-SafeProp $_ 'FileType' '837P') -eq '837P' -and $_.FileName -eq $fn
            }) | Select-Object -First 1
            if ($null -eq $matchEntry) { return }
        }

        Invoke-X12ViewerRemoveFileById -Ctx $cObj -FileId $matchEntry.FileId -FileName $fn
    })

    $btnClearCache.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($null -eq $cObj.State.Session -or $cObj.State.Session.LoadedFiles.Count -eq 0) { return }
        $ans = [System.Windows.Forms.MessageBox]::Show(
            "Remove all $($cObj.State.Session.LoadedFiles.Count) cached file(s) from the local viewer cache?`r`n(Your original source files are never modified.)",
            'Clear Local Cache',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question
        )
        if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
            Clear-X12Cache -CacheRoot $cObj.State.CacheRoot
            $cObj.State.Session = New-X12SessionStore -CacheRoot $cObj.State.CacheRoot
            Invoke-X12ViewerRefreshDropdowns -Ctx $cObj
            Invoke-X12ViewerRefreshDropdowns835 -Ctx $cObj
            Invoke-X12ViewerApplyFilters -Ctx $cObj
            Invoke-X12ViewerApplyFilters835 -Ctx $cObj
            Invoke-X12ViewerRefreshFiles837 -Ctx $cObj
            Invoke-X12ViewerRefreshChecks835 -Ctx $cObj
            Invoke-X12ViewerRefreshFiles835 -Ctx $cObj
            Invoke-X12ViewerUpdateTabTitles -Ctx $cObj
            Invoke-X12ViewerUpdateRemoveFileButton -Ctx $cObj
            $cObj.StatusLabel.Text = 'Local cache cleared.'
        }
    })

    $btnExportCsv.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $is835Tab = ($cObj.TabControl.SelectedTab -eq $cObj.Tab835)

        if ($is835Tab) {
            if ($cObj.State.FilteredClaims835.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show('No 835 remittance claims to export.', 'Export CSV', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
                return
            }
            $sfd = [System.Windows.Forms.SaveFileDialog]::new()
            $sfd.Title = 'Export Filtered 835 Remittances to CSV'
            $sfd.Filter = 'CSV Files (*.csv)|*.csv'
            $sfd.FileName = "835_Remittances_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
            if ($sfd.ShowDialog($cObj.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $cObj.State.FilteredClaims835 | Select-Object `
                    FileName, TraceNumber, PaymentDate, PaymentMethod, CheckAmount, PayerName, PayerId, `
                    Invoice, PatientName, MemberName, MemberId, ClaimStatusCode, ClaimStatusLabel, `
                    EarliestDos, LatestDos, ServiceLineCount, TotalCharge, AllowedAmount, TotalPaid, `
                    PatientResponsibility, TotalAdjustments, AdjCO, AdjPR, AdjOA, AdjPI, ICN, `
                    CheckHasPlb, HasLinkedPlb, IsDenied, IsReversal, IsCrossover, HasRemarks, RemarksPreview |
                    Export-Csv -LiteralPath $sfd.FileName -NoTypeInformation -Encoding UTF8
                $cObj.StatusLabel.Text = "Exported $($cObj.State.FilteredClaims835.Count) 835 remittance claim(s) to $($sfd.FileName)"
            }
            $sfd.Dispose()
        } else {
            if ($cObj.State.FilteredClaims.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show('No claims to export.', 'Export CSV', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
                return
            }
            $sfd = [System.Windows.Forms.SaveFileDialog]::new()
            $sfd.Title = 'Export Filtered 837P Claims to CSV'
            $sfd.Filter = 'CSV Files (*.csv)|*.csv'
            $sfd.FileName = "837P_Claims_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
            if ($sfd.ShowDialog($cObj.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $cObj.State.FilteredClaims | Select-Object `
                    FileName, Invoice, PatientName, MemberName, MemberId, PatientRelationship, `
                    FilingOrderCode, FilingOrder, PayerName, PayerId, BillingProviderName, BillingProviderNpi, `
                    RenderingProviderName, EarliestDos, LatestDos, ServiceLineCount, TotalCharge, `
                    FrequencyCode, DisplayICN, HasCob, CobPayerCount, HasRemarks, RemarksPreview |
                    Export-Csv -LiteralPath $sfd.FileName -NoTypeInformation -Encoding UTF8
                $cObj.StatusLabel.Text = "Exported $($cObj.State.FilteredClaims.Count) claim(s) to $($sfd.FileName)"
            }
            $sfd.Dispose()
        }
    })
    #endregion

    # Restore previous session from local cache on startup (+ import any CLI/dropped initial files)
    $form.add_Shown({
        param($sender, $e)
        $cObj = $sender.Tag
        # Use non-blocking background restore for interactive sessions (Opacity > 0)
        if ($cObj.Form.Opacity -gt 0) {
            $cObj.State.Session = New-X12SessionStore -CacheRoot $cObj.State.CacheRoot
            Start-X12BackgroundRestore -Ctx $cObj
            return
        }

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $cObj.State.Session = Restore-X12SessionFromCache -CacheRoot $cObj.State.CacheRoot
        $sw.Stop()

        Invoke-X12ViewerRefreshDropdowns -Ctx $cObj
        Invoke-X12ViewerRefreshDropdowns835 -Ctx $cObj
        Invoke-X12ViewerApplyFilters -Ctx $cObj
        Invoke-X12ViewerApplyFilters835 -Ctx $cObj
        Invoke-X12ViewerRefreshFiles837 -Ctx $cObj
        Invoke-X12ViewerRefreshChecks835 -Ctx $cObj
        Invoke-X12ViewerRefreshFiles835 -Ctx $cObj
        Invoke-X12ViewerUpdateTabTitles -Ctx $cObj

        if ($cObj.PendingInitialFiles -and @($cObj.PendingInitialFiles).Count -gt 0) {
            Invoke-X12ViewerImportFiles -Ctx $cObj -InputPaths @($cObj.PendingInitialFiles)
            $cObj.PendingInitialFiles = @()
        } elseif ($cObj.State.Session.LoadedFiles.Count -gt 0) {
            if ($cObj.State.Session.Claims835.Count -gt 0 -and $cObj.State.Session.Claims837P.Count -eq 0) {
                $cObj.TabControl.SelectedTab = $cObj.Tab835
            }
            Invoke-X12ViewerUpdateRemoveFileButton -Ctx $cObj
            $cObj.StatusLabel.Text = ("Restored {0} file(s) ({1:N0} 837P claims, {2:N0} 835 claims / {3} checks) from local cache in {4} ms." -f `
                $cObj.State.Session.LoadedFiles.Count, $cObj.State.Session.Claims837P.Count, `
                $cObj.State.Session.Claims835.Count, $cObj.State.Session.Checks835.Count, $sw.ElapsedMilliseconds)
        } else {
            $cObj.StatusLabel.Text = 'Ready. Drag & drop 837P or 835 files anywhere on this window to begin.'
        }
    })

    $form.add_FormClosed({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($null -eq $cObj) { return }
        try { Dispose-X12BackgroundJobs -Ctx $cObj } catch { }
        try {
            if ($cObj.State.IsPoppedOut) {
                $pf1 = $cObj.State.PopOutForm
                Invoke-X12ViewerDockBackPopOut -Ctx $cObj
                if ($null -ne $pf1 -and -not $pf1.IsDisposed) { $pf1.Close(); $pf1.Dispose() }
            }
        } catch { }
        try {
            if ($cObj.State.IsPoppedOut835) {
                $pf2 = $cObj.State.PopOutForm835
                Invoke-X12ViewerDockBackPopOut835 -Ctx $cObj
                if ($null -ne $pf2 -and -not $pf2.IsDisposed) { $pf2.Close(); $pf2.Dispose() }
            }
        } catch { }
        try { if ($null -ne $cObj.ImportPollTimer)  { $cObj.ImportPollTimer.Stop();  $cObj.ImportPollTimer.Dispose() } } catch { }
        try { if ($null -ne $cObj.RestorePollTimer) { $cObj.RestorePollTimer.Stop(); $cObj.RestorePollTimer.Dispose() } } catch { }
        try { if ($null -ne $cObj.GridContextMenu)  { $cObj.GridContextMenu.Dispose() } } catch { }
        try { if ($null -ne $cObj.ToolTip)          { $cObj.ToolTip.Dispose() } } catch { }
    })

    #endregion

    return $form
}
