#Requires -Version 5.1
<#
.SYNOPSIS
    Automated headless WinForms verification suite for MainForm UI & Feedback Upgrades.
.DESCRIPTION
    Must run in STA mode (re-launches in -STA if needed).
    Tests syntax, empty-cache startup, multi-file import, exact 14-column 837P grid layout,
    high-visibility sorting arrows, right-click copy helpers, graphical Claim Details + ANSI X12
    2-mode toggle on both 837P & 835 tabs, inline collapsible COB & PLB cards, Pop-Out/Pop-In
    floating pane docking/redocking on both tabs, search/filters, exhaustive 448-claim graphical
    bottom-pane sweep, and cache persistence across reopen — using an isolated temporary cache.
#>

if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne [System.Threading.ApartmentState]::STA) {
    & powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath
    exit $LASTEXITCODE
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$passed   = 0
$failed   = 0
$failures = [System.Collections.Generic.List[string]]::new()

function Assert-Check {
    param(
        [string]$Name,
        [bool]$Condition,
        [string]$Detail = ''
    )
    if ($Condition) {
        $script:passed++
        Write-Host ("[PASS] {0}{1}" -f $Name, $(if ($Detail) { " -- $Detail" } else { '' })) -ForegroundColor Green
    } else {
        $script:failed++
        $msg = "{0}{1}" -f $Name, $(if ($Detail) { " -- $Detail" } else { '' })
        $script:failures.Add($msg)
        Write-Host ("[FAIL] {0}" -f $msg) -ForegroundColor Red
    }
}

function Show-FormOffscreen {
    param([Parameter(Mandatory)][System.Windows.Forms.Form]$Form)
    $Form.ShowInTaskbar = $false
    $Form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $Form.Location      = [System.Drawing.Point]::new(-32000, -32000)
    $Form.Opacity       = 0
    $Form.Show()
}

function Get-AllButtonsInControl {
    param([System.Windows.Forms.Control]$Root)
    $list = [System.Collections.Generic.List[System.Windows.Forms.Button]]::new()
    if ($null -eq $Root) { return $list }
    $stack = [System.Collections.Generic.Stack[System.Windows.Forms.Control]]::new()
    $stack.Push($Root)
    while ($stack.Count -gt 0) {
        $ctrl = $stack.Pop()
        if ($ctrl -is [System.Windows.Forms.Button]) { $list.Add($ctrl) }
        foreach ($child in $ctrl.Controls) { $stack.Push($child) }
    }
    return $list
}

function Get-GridColumnText {
    param(
        [Parameter(Mandatory)][System.Windows.Forms.DataGridView]$Grid,
        [Parameter(Mandatory)][string]$ColumnName
    )
    $vals = [System.Collections.Generic.List[string]]::new()
    foreach ($row in $Grid.Rows) {
        $v = $row.Cells[$ColumnName].Value
        if ($null -ne $v) { $vals.Add([string]$v) }
    }
    return ($vals -join ' | ')
}

function Get-ClipboardTextSafe {
    try {
        return [PSCustomObject]@{ Available = $true; Text = [System.Windows.Forms.Clipboard]::GetText() }
    } catch {
        return [PSCustomObject]@{ Available = $false; Text = '' }
    }
}

$symUp     = [string][char]0x25B2
$symDown   = [string][char]0x25BC
$symPopOut = [string][char]0x2197
$symPopIn  = [string][char]0x2199

$repoRoot = Split-Path -Parent $PSScriptRoot

# 1. Syntax check all PS1 scripts
Write-Host "`n=== 1. PowerShell 5.1 Syntax Parse Check ===" -ForegroundColor Cyan
$scriptsToCheck = @(
    (Join-Path $repoRoot 'src\X12.Core.ps1'),
    (Join-Path $repoRoot 'src\X12.Cache.ps1'),
    (Join-Path $repoRoot 'src\X12.837P.ps1'),
    (Join-Path $repoRoot 'src\X12.835.ps1'),
    (Join-Path $repoRoot 'src\UI.Cms1500Form.ps1'),
    (Join-Path $repoRoot 'src\UI.EobForm.ps1'),
    (Join-Path $repoRoot 'src\UI.ViewsAndAsync.ps1'),
    (Join-Path $repoRoot 'src\UI.MainForm.ps1'),
    (Join-Path $repoRoot 'src\Start-Viewer.ps1'),
    (Join-Path $repoRoot 'src\Install-Shortcut.ps1')
)
foreach ($sc in $scriptsToCheck) {
    $tokens = $null
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($sc, [ref]$tokens, [ref]$parseErrors)
    $errDetail = if ($parseErrors.Count -gt 0) { ($parseErrors | ForEach-Object { $_.Message }) -join '; ' } else { '0 parse errors' }
    Assert-Check ("Syntax: " + [System.IO.Path]::GetFileName($sc)) ($parseErrors.Count -eq 0) $errDetail
}

# Load modules in exact Start-Viewer.ps1 order
. (Join-Path $repoRoot 'src\X12.Core.ps1')
. (Join-Path $repoRoot 'src\X12.Cache.ps1')
. (Join-Path $repoRoot 'src\X12.837P.ps1')
. (Join-Path $repoRoot 'src\X12.835.ps1')
. (Join-Path $repoRoot 'src\UI.Cms1500Form.ps1')
. (Join-Path $repoRoot 'src\UI.EobForm.ps1')
. (Join-Path $repoRoot 'src\UI.ViewsAndAsync.ps1')
. (Join-Path $repoRoot 'src\UI.MainForm.ps1')

$tempCache = Join-Path ([System.IO.Path]::GetTempPath()) ("837_835_ui_test_" + [Guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tempCache -Force | Out-Null

$form1 = $null
$form2 = $null

try {
    # 2. Empty-cache startup
    Write-Host "`n=== 2. Empty-Cache Form Initialization ===" -ForegroundColor Cyan
    $form1 = New-X12ViewerForm -CacheRoot $tempCache
    $ctx1 = $form1.Tag
    $ctx1.State.Session = Restore-X12SessionFromCache -CacheRoot $tempCache
    Invoke-X12ViewerRefreshDropdowns -Ctx $ctx1
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $ctx1
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    Assert-Check 'Empty cache loads with 0 rows on both grids' ($ctx1.Grid.RowCount -eq 0 -and $ctx1.Grid835.RowCount -eq 0) "Grid=$($ctx1.Grid.RowCount), Grid835=$($ctx1.Grid835.RowCount)"
    Assert-Check 'Empty cache banner prompts drag & drop' ($ctx1.SummaryBanner.Text -match 'No files loaded') $ctx1.SummaryBanner.Text

    # Show form offscreen so WinForms .Visible properties & FormClosing behave authentically
    Show-FormOffscreen -Form $form1

    # 3. Multi-file import into isolated cache (3x 837P + 1x 835 with PLB for Tab 2 verification)
    Write-Host "`n=== 3. Multi-File Import & 837P 14-Column Grid Verification ===" -ForegroundColor Cyan
    $deidDir = Join-Path $repoRoot 'test-files\deid'
    $testImportFiles = @(
        (Join-Path $deidDir '837P_G_test_DEID.clm'),
        (Join-Path $deidDir '837P_G_test2_DEID.837'),
        (Join-Path $deidDir '837P_G_test3_DEID.txt'),
        (Join-Path $deidDir '835_test2_DEID.835')
    )
    Invoke-X12ViewerImportFiles -Ctx $ctx1 -InputPaths $testImportFiles -QuietDialogs

    Assert-Check '4 files loaded into session (3x 837P + 1x 835)' ($ctx1.State.Session.LoadedFiles.Count -eq 4) "Files=$($ctx1.State.Session.LoadedFiles.Count)"
    Assert-Check '448 837P claims indexed in session & grid' ($ctx1.State.Session.Claims837P.Count -eq 448 -and $ctx1.Grid.RowCount -eq 448) "Claims837P=$($ctx1.State.Session.Claims837P.Count), Grid=$($ctx1.Grid.RowCount)"
    Assert-Check '518 835 claims indexed in session & grid835' ($ctx1.State.Session.Claims835.Count -eq 518 -and $ctx1.Grid835.RowCount -eq 518) "Claims835=$($ctx1.State.Session.Claims835.Count), Grid835=$($ctx1.Grid835.RowCount)"
    Assert-Check 'Summary banner shows 448 claims & $176,979.51' ($ctx1.SummaryBanner.Text -match '448' -and $ctx1.SummaryBanner.Text -match '176,979\.51') $ctx1.SummaryBanner.Text
    Assert-Check '837P File dropdown has All + 3 files' ($ctx1.FileFilter.Items.Count -eq 4) "Items=$($ctx1.FileFilter.Items.Count)"

    # Exact 15-column header sequence check (stripping any ▲ / ▼ suffix)
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    Assert-Check 'Tab titles show file counts (837P Claims (3) & 835 ERAs (1))' ($ctx1.Tab837P.Text -eq '837P Claims (3)' -and $ctx1.Tab835.Text -eq '835 ERAs (1)') "Tab837P='$($ctx1.Tab837P.Text)', Tab835='$($ctx1.Tab835.Text)'"
    $expectedHeaders = @(
        'Invoice (CLM01)', 'Patient', 'Member', 'Member ID', 'Rel', 'Filing',
        'DOS', 'Lines', 'Charges', 'Freq', 'ICN', 'Payer', 'Payer ID', 'Remarks', 'Source File'
    )
    $actualHeaders = @($ctx1.Grid.Columns | ForEach-Object { ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() })
    $exact15Match = ($actualHeaders.Count -eq 15) -and (($actualHeaders -join '|') -eq ($expectedHeaders -join '|'))
    Assert-Check '837P Grid has exact 15 columns in exact order (incl. Payer ID after Payer)' $exact15Match ("Count=$($actualHeaders.Count) -> " + ($actualHeaders -join ', '))

    $expected835Headers = @(
        'Invoice', 'Patient', 'DOS', 'Lines', 'Billed', 'Plan Paid', 'Pat Resp',
        'Adjustments', 'Payer ICN', 'Check #', 'Paid Date', 'Payer', 'Payer ID', 'Status', 'Flags', 'Source File'
    )
    $actual835Headers = @($ctx1.Grid835.Columns | ForEach-Object { ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() })
    $exact835Match = ($actual835Headers.Count -eq 16) -and (($actual835Headers -join '|') -eq ($expected835Headers -join '|'))
    Assert-Check '835 Grid has exact 16 columns in exact order (Payer ID after Payer, Status before Flags)' $exact835Match ("Count=$($actual835Headers.Count) -> " + ($actual835Headers -join ', '))

    $hasCobCol = (@($ctx1.Grid.Columns | Where-Object { $_.Name -eq 'COB' -or $_.Name -eq 'HasCob' -or ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() -eq 'COB' }).Count -gt 0)
    Assert-Check '837P Grid has NO COB column' (-not $hasCobCol) "HasCobCol=$hasCobCol"

    # Verify VirtualMode cell retrieval: Invoice, MemberId, Filing (P/S/T), Freq=1 ICN suppression
    $row0Invoice  = [string]$ctx1.Grid.Rows[0].Cells['Invoice'].Value
    $row0MemberId = [string]$ctx1.Grid.Rows[0].Cells['MemberId'].Value
    $row0Filing   = [string]$ctx1.Grid.Rows[0].Cells['FilingOrderCode'].Value
    $row0Charge   = [string]$ctx1.Grid.Rows[0].Cells['TotalCharge'].Value
    $row0Freq     = [string]$ctx1.Grid.Rows[0].Cells['FrequencyCode'].Value
    $row0Icn      = [string]$ctx1.Grid.Rows[0].Cells['DisplayICN'].Value
    Assert-Check 'VirtualMode Row 0 Invoice & MemberId populated' (-not [string]::IsNullOrWhiteSpace($row0Invoice) -and -not [string]::IsNullOrWhiteSpace($row0MemberId)) "Invoice=$row0Invoice, MemberId=$row0MemberId, Charge=$row0Charge"
    Assert-Check 'VirtualMode Row 0 Filing displays single letter P/S/T' ($row0Filing -cmatch '^[PST]$') "Filing='$row0Filing'"

    # Check primary filing = P and secondary PCN00002674 filing = S
    $badFilingCount = 0
    for ($ri = 0; $ri -lt [Math]::Min(50, $ctx1.Grid.RowCount); $ri++) {
        $fv = [string]$ctx1.Grid.Rows[$ri].Cells['FilingOrderCode'].Value
        if ($fv -notmatch '^[PST]$') { $badFilingCount++ }
    }
    Assert-Check 'Filing column displays single-letter P/S/T across sampled rows' ($badFilingCount -eq 0) "Violations=$badFilingCount"

    if ($row0Freq -eq '1') {
        Assert-Check 'DisplayICN blank when FrequencyCode = 1' ([string]::IsNullOrEmpty($row0Icn)) "Freq=$row0Freq, DisplayICN='$row0Icn'"
    }
    $badIcnCount = @($ctx1.State.Session.Claims837P | Where-Object { $_.FrequencyCode -eq '1' -and -not [string]::IsNullOrEmpty($_.DisplayICN) }).Count
    Assert-Check 'No freq=1 claims display ICN' ($badIcnCount -eq 0) "Violations=$badIcnCount"

    # 4. High-Visibility Sorting Arrows on BOTH dgv and dgv835
    Write-Host "`n=== 4. High-Visibility Sorting Arrows (dgv & dgv835) ===" -ForegroundColor Cyan
    $activeSortBg = [System.Drawing.Color]::FromArgb(219, 234, 254)

    # 837P default sort: Invoice ASC -> ends with ▲ + tinted HeaderCell.Style.BackColor
    $colInv837 = $ctx1.Grid.Columns['Invoice']
    $colChg837 = $ctx1.Grid.Columns['TotalCharge']
    Assert-Check '837P active sorted column (Invoice ASC) ends with ▲ & tinted header' ($colInv837.HeaderText.EndsWith(" $symUp") -and $colInv837.HeaderCell.Style.BackColor -eq $activeSortBg -and $colChg837.HeaderCell.Style.BackColor -eq [System.Drawing.Color]::Empty) "Header='$($colInv837.HeaderText)', Bg=$($colInv837.HeaderCell.Style.BackColor)"

    # Sort 837P by TotalCharge DESC -> ends with ▼ + tinted (verify genuine max/min across all 448 claims!)
    $expectedMaxCharge = ($ctx1.State.Session.Claims837P | Measure-Object -Property TotalCharge -Maximum).Maximum
    $expectedMinCharge = ($ctx1.State.Session.Claims837P | Measure-Object -Property TotalCharge -Minimum).Minimum
    $ctx1.State.SortColumn = 'TotalCharge'
    $ctx1.State.SortAscending = $false
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $firstCharge = [decimal]$ctx1.State.FilteredClaims[0].TotalCharge
    $lastCharge  = [decimal]$ctx1.State.FilteredClaims[$ctx1.State.FilteredClaims.Count - 1].TotalCharge
    Assert-Check '837P sort TotalCharge DESC orders exact max first & min last & shows ▼ + tint' ($firstCharge -eq [decimal]$expectedMaxCharge -and $lastCharge -eq [decimal]$expectedMinCharge -and $colChg837.HeaderText.EndsWith(" $symDown") -and $colChg837.HeaderCell.Style.BackColor -eq $activeSortBg -and (-not $colInv837.HeaderText.EndsWith(" $symUp")) -and $colInv837.HeaderCell.Style.BackColor -eq [System.Drawing.Color]::Empty) ("Header='$($colChg837.HeaderText)', First={0:C2} (Max={1:C2}), Last={2:C2} (Min={3:C2})" -f $firstCharge, $expectedMaxCharge, $lastCharge, $expectedMinCharge)

    # Restore 837P sort to Invoice ASC
    $ctx1.State.SortColumn = 'Invoice'
    $ctx1.State.SortAscending = $true
    Invoke-X12ViewerApplyFilters -Ctx $ctx1

    # 835 active sort: Invoice ASC -> ▲, then TotalPaid DESC -> ▼
    $colInv835  = $ctx1.Grid835.Columns['Invoice']
    $colPaid835 = $ctx1.Grid835.Columns['TotalPaid']
    Assert-Check '835 active sorted column (Invoice ASC) ends with ▲ & tinted header' ($colInv835.HeaderText.EndsWith(" $symUp") -and $colInv835.HeaderCell.Style.BackColor -eq $activeSortBg -and $colPaid835.HeaderCell.Style.BackColor -eq [System.Drawing.Color]::Empty) "Header='$($colInv835.HeaderText)'"

    $ctx1.State.SortColumn835 = 'TotalPaid'
    $ctx1.State.SortAscending835 = $false
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    Assert-Check '835 sort TotalPaid DESC shows ▼ + tint and clears old column' ($colPaid835.HeaderText.EndsWith(" $symDown") -and $colPaid835.HeaderCell.Style.BackColor -eq $activeSortBg -and $colInv835.HeaderCell.Style.BackColor -eq [System.Drawing.Color]::Empty) "Header='$($colPaid835.HeaderText)'"

    # 5. Right-Click Copy Helper on BOTH dgv and dgv835
    Write-Host "`n=== 5. Right-Click Copy Helper (Cell & Row on dgv & dgv835) ===" -ForegroundColor Cyan
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    $expectedCell837 = [string]$ctx1.Grid.Rows[0].Cells['Invoice'].Value
    $copiedCell837   = Invoke-X12ViewerCopyGridCell -Grid $ctx1.Grid -RowIndex 0 -ColIndex 0 -Ctx $ctx1
    $clipCell837     = Get-ClipboardTextSafe
    $clipCell837Ok   = (-not $clipCell837.Available) -or ($clipCell837.Text -eq $expectedCell837)
    Assert-Check 'CopyGridCell on 837P dgv returns exact cell text & copies to clipboard when available' ($copiedCell837 -eq $expectedCell837 -and $clipCell837Ok -and -not [string]::IsNullOrEmpty($expectedCell837)) "Expected='$expectedCell837', Returned='$copiedCell837', ClipAvail=$($clipCell837.Available)"

    $copiedRow837 = Invoke-X12ViewerCopyGridRow -Grid $ctx1.Grid -RowIndex 0 -Ctx $ctx1
    $clipRow837   = Get-ClipboardTextSafe
    $clipRow837Ok = (-not $clipRow837.Available) -or ($clipRow837.Text -eq $copiedRow837)
    $row837Parts  = $copiedRow837 -split "`t"
    Assert-Check 'CopyGridRow on 837P dgv produces 15 tab-separated values & copies to clipboard when available' ($row837Parts.Count -eq 15 -and $row837Parts[0] -eq $expectedCell837 -and $clipRow837Ok) "Cols=$($row837Parts.Count), First='$($row837Parts[0])', ClipAvail=$($clipRow837.Available)"

    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    $expectedCell835 = [string]$ctx1.Grid835.Rows[0].Cells['Invoice'].Value
    $copiedCell835   = Invoke-X12ViewerCopyGridCell -Grid $ctx1.Grid835 -RowIndex 0 -ColIndex 0 -Ctx $ctx1
    $clipCell835     = Get-ClipboardTextSafe
    $clipCell835Ok   = (-not $clipCell835.Available) -or ($clipCell835.Text -eq $expectedCell835)
    Assert-Check 'CopyGridCell on 835 dgv835 returns exact cell text & copies to clipboard when available' ($copiedCell835 -eq $expectedCell835 -and $clipCell835Ok -and -not [string]::IsNullOrEmpty($expectedCell835)) "Expected='$expectedCell835', Returned='$copiedCell835', ClipAvail=$($clipCell835.Available)"

    $copiedRow835 = Invoke-X12ViewerCopyGridRow -Grid $ctx1.Grid835 -RowIndex 0 -Ctx $ctx1
    $clipRow835   = Get-ClipboardTextSafe
    $clipRow835Ok = (-not $clipRow835.Available) -or ($clipRow835.Text -eq $copiedRow835)
    $row835Parts  = $copiedRow835 -split "`t"
    Assert-Check 'CopyGridRow on 835 dgv835 produces 16 tab-separated values & copies to clipboard when available' ($row835Parts.Count -eq 16 -and $row835Parts[0] -eq $expectedCell835 -and $clipRow835Ok) "Cols=$($row835Parts.Count), First='$($row835Parts[0])', ClipAvail=$($clipRow835.Available)"

    # 6. Polished Graphical Claim Details Bottom Pane + 2-Mode Toggle (Tab 1: 837P)
    Write-Host "`n=== 6. Graphical Claim Details Bottom Pane & 2-Mode Toggle (837P) ===" -ForegroundColor Cyan
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P

    # Verify default preview mode & zero legacy "Hide Raw X12" button
    $previewBtns837 = Get-AllButtonsInControl -Root $ctx1.PreviewHost
    $legacyRawBtns837 = @($previewBtns837 | Where-Object { $_.Text -match 'Hide Raw X12|Show Raw X12' })
    Assert-Check '837P default preview mode is Details (DetailPanel837 visible, PreviewBox hidden)' ($ctx1.State.PreviewMode -eq 'Details' -and $ctx1.DetailPanel837.Visible -eq $true -and $ctx1.PreviewBox.Visible -eq $false) "Mode=$($ctx1.State.PreviewMode), DetailVis=$($ctx1.DetailPanel837.Visible), X12Vis=$($ctx1.PreviewBox.Visible)"
    Assert-Check '837P has Claim Details | ANSI X12 buttons and NO legacy Hide/Show Raw X12 button' ($ctx1.BtnModeDetails.Text -eq 'Claim Details' -and $ctx1.BtnModeX12.Text -eq 'ANSI X12' -and $legacyRawBtns837.Count -eq 0) "LegacyBtns=$($legacyRawBtns837.Count)"

    # Verify DetailLinesGrid837 has Rendering Provider & NDC / Drug columns
    $lineHeaders837 = @($ctx1.DetailLinesGrid837.Columns | ForEach-Object { $_.HeaderText })
    Assert-Check 'DetailLinesGrid837 includes Rendering Provider and NDC / Drug columns' (($lineHeaders837 -contains 'Rendering Provider') -and ($lineHeaders837 -contains 'NDC / Drug')) ($lineHeaders837 -join ', ')

    # Check NDC 50242009606 on PCN00002374
    $ctx1.SearchBox.Text = 'PCN00002374'
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $ndcCol2374 = Get-GridColumnText -Grid $ctx1.DetailLinesGrid837 -ColumnName 'NdcDrug'
    $detTxt2374 = Get-X12ViewerDetailText837 -Ctx $ctx1
    Assert-Check 'PCN00002374 displays NDC 50242009606 in DetailLinesGrid837' ($ndcCol2374 -match '50242009606') "NdcDrug='$ndcCol2374'"
    Assert-Check 'PCN00002374 Claim Details contains ZERO CMS-1500 box numbers' (-not [string]::IsNullOrWhiteSpace($detTxt2374) -and $detTxt2374 -notmatch '(?i)(?<!PO\s)(?<!P\.O\.\s)(?<!P\sO\s)\bBox\s+\d|\(Box') "Len=$($detTxt2374.Length)"

    # Verify Enter / arrow search button (typing alone does NOT filter) and zero checkboxes in both filter bars
    $chkBoxes837 = @($ctx1.SearchBox.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.CheckBox] })
    $chkBoxes835 = @($ctx1.SearchBox835.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.CheckBox] })
    Assert-Check 'All checkbox filters removed from both 837P and 835 filter bars' ($chkBoxes837.Count -eq 0 -and $chkBoxes835.Count -eq 0) "837CheckBoxes=$($chkBoxes837.Count), 835CheckBoxes=$($chkBoxes835.Count)"

    $ctx1.SearchBox.Text = ''
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $ctx1.SearchBox.Text = 'PCN00002674'
    [System.Windows.Forms.Application]::DoEvents()
    $rowsBeforeSearchBtn = $ctx1.Grid.RowCount
    $ctx1.BtnSearch837.PerformClick()
    $rowsAfterSearchBtn  = $ctx1.Grid.RowCount
    Assert-Check '837P typing does NOT auto-filter; clicking arrow Search button runs search' ($rowsBeforeSearchBtn -eq 448 -and $rowsAfterSearchBtn -eq 1) "BeforeClick=$rowsBeforeSearchBtn, AfterClick=$rowsAfterSearchBtn"
    $ctx1.SearchBox.Text = ''
    $ctx1.BtnSearch837.PerformClick()

    # Check secondary COB claim PCN00002674: Filing='S', NDC 70461002504, COB below lines & collapsed by default -> expand -> X12 toggle
    $ctx1.SearchBox.Text = 'PCN00002674'
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    Assert-Check 'Search PCN00002674 finds 1 claim with Filing=S' ($ctx1.Grid.RowCount -eq 1 -and ([string]$ctx1.Grid.Rows[0].Cells['FilingOrderCode'].Value) -eq 'S') "RowCount=$($ctx1.Grid.RowCount), Filing='$([string]$ctx1.Grid.Rows[0].Cells['FilingOrderCode'].Value)'"

    $ndcCol2674 = Get-GridColumnText -Grid $ctx1.DetailLinesGrid837 -ColumnName 'NdcDrug'
    Assert-Check 'PCN00002674 displays NDC 70461002504 in DetailLinesGrid837' ($ndcCol2674 -match '70461002504') "NdcDrug='$ndcCol2674'"

    $detTxt2674Collapsed = Get-X12ViewerDetailText837 -Ctx $ctx1
    Assert-Check 'PCN00002674 Claim Details contains ZERO CMS-1500 box numbers' (-not [string]::IsNullOrWhiteSpace($detTxt2674Collapsed) -and $detTxt2674Collapsed -notmatch '(?i)(?<!PO\s)(?<!P\.O\.\s)(?<!P\sO\s)\bBox\s+\d|\(Box') "Len=$($detTxt2674Collapsed.Length)"

    $linesCardRow = $ctx1.DetailStack837.GetRow($ctx1.DetailLinesGrid837.Parent.Parent)
    $cobCardRow   = $ctx1.DetailStack837.GetRow($ctx1.DetailCobCard837)
    Assert-Check 'DetailCobCard837 sits below Claim Line Details and starts collapsed' ($cobCardRow -gt $linesCardRow -and $ctx1.DetailCobCard837.Visible -eq $true -and $ctx1.State.CobExpanded -eq $false -and $ctx1.DetailCobBody837.Visible -eq $false) "LinesRow=$linesCardRow, CobRow=$cobCardRow, CobExpanded=$($ctx1.State.CobExpanded), BodyVis=$($ctx1.DetailCobBody837.Visible)"

    # Expand COB via controller
    Invoke-X12ViewerToggleCob -Ctx $ctx1
    $detTxt2674Expanded = Get-X12ViewerDetailText837 -Ctx $ctx1
    Assert-Check 'Invoke-X12ViewerToggleCob expands DetailCobBody837 showing $187.79 & MOA' ($ctx1.State.CobExpanded -eq $true -and $ctx1.DetailCobBody837.Visible -eq $true -and $detTxt2674Expanded -match '187\.79' -and $detTxt2674Expanded -match 'MOA') "BodyVis=$($ctx1.DetailCobBody837.Visible), Has187.79=$($detTxt2674Expanded -match '187\.79'), HasMOA=$($detTxt2674Expanded -match 'MOA')"

    # Toggle to ANSI X12 mode and back to Details mode
    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'X12'
    Assert-Check 'Invoke-X12ViewerSetPreviewMode X12 shows CLM*PCN00002674 and hides graphical pane' ($ctx1.State.PreviewMode -eq 'X12' -and $ctx1.PreviewBox.Visible -eq $true -and $ctx1.DetailPanel837.Visible -eq $false -and $ctx1.PreviewBox.Text -match 'CLM\*PCN00002674') "Mode=$($ctx1.State.PreviewMode), X12Len=$($ctx1.PreviewBox.Text.Length)"

    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'Details'
    Assert-Check 'Invoke-X12ViewerSetPreviewMode Details switches cleanly back' ($ctx1.State.PreviewMode -eq 'Details' -and $ctx1.DetailPanel837.Visible -eq $true -and $ctx1.PreviewBox.Visible -eq $false) "Mode=$($ctx1.State.PreviewMode), DetailVis=$($ctx1.DetailPanel837.Visible)"

    # 7. Polished Graphical Remittance Details Bottom Pane + 2-Mode Toggle (Tab 2: 835)
    Write-Host "`n=== 7. Graphical Remittance Details Bottom Pane & 2-Mode Toggle (835) ===" -ForegroundColor Cyan
    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    $trc2UiIdx = -1
    for ($ci = 1; $ci -lt $ctx1.State.CheckDropdownMap835.Count; $ci++) {
        if ($ctx1.State.CheckDropdownMap835[$ci].TraceNumber -eq 'TRC00000002') { $trc2UiIdx = $ci; break }
    }
    if ($trc2UiIdx -gt 0) { $ctx1.CheckFilter835.SelectedIndex = $trc2UiIdx }
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    $previewBtns835 = Get-AllButtonsInControl -Root $ctx1.PreviewHost835
    $legacyRawBtns835 = @($previewBtns835 | Where-Object { $_.Text -match 'Hide Raw X12|Show Raw X12' })
    Assert-Check '835 default preview mode is Details (DetailPanel835 visible, PreviewBox835 hidden)' ($ctx1.State.PreviewMode835 -eq 'Details' -and $ctx1.DetailPanel835.Visible -eq $true -and $ctx1.PreviewBox835.Visible -eq $false -and $legacyRawBtns835.Count -eq 0) "Mode=$($ctx1.State.PreviewMode835), DetailVis=$($ctx1.DetailPanel835.Visible), LegacyBtns=$($legacyRawBtns835.Count)"
    Assert-Check '835 DetailLinesGrid835 populated with service lines' ($ctx1.DetailLinesGrid835.Rows.Count -gt 0) "Rows=$($ctx1.DetailLinesGrid835.Rows.Count)"

    $linesCardRow835 = $ctx1.DetailStack835.GetRow($ctx1.DetailLinesGrid835.Parent.Parent)
    $plbCardRow835   = $ctx1.DetailStack835.GetRow($ctx1.DetailPlbCard835)
    # Find a claim on TRC00000002 that HAS a claim-linked PLB
    $linkedInv = ($ctx1.State.FilteredClaims835 | Where-Object { $_.HasLinkedPlb } | Select-Object -First 1).Invoice
    $ctx1.SearchBox835.Text = $linkedInv
    $ctx1.BtnSearch835.PerformClick()
    Assert-Check 'DetailPlbCard835 sits below service lines, starts collapsed, and shows ONLY claim-linked PLBs' ($plbCardRow835 -gt $linesCardRow835 -and $ctx1.DetailPlbCard835.Visible -eq $true -and $ctx1.State.PlbExpanded835 -eq $false -and $ctx1.DetailPlbBody835.Visible -eq $false) "Inv=$linkedInv, LinesRow=$linesCardRow835, PlbRow=$plbCardRow835, PlbExpanded=$($ctx1.State.PlbExpanded835)"

    Invoke-X12ViewerTogglePlb835 -Ctx $ctx1
    $plbReasons835  = Get-GridColumnText -Grid $ctx1.DetailPlbGrid835 -ColumnName 'Reason'
    $plbMatched835  = Get-GridColumnText -Grid $ctx1.DetailPlbGrid835 -ColumnName 'Link'
    $linkedExpected = @(Get-SafeProp $ctx1.State.SelectedDetail835 'LinkedPlbAdjustments' @()).Count
    Assert-Check 'Invoke-X12ViewerTogglePlb835 expands DetailPlbBody835 showing ONLY claim-linked WO rows (NOT all 346)' ($ctx1.State.PlbExpanded835 -eq $true -and $ctx1.DetailPlbBody835.Visible -eq $true -and $ctx1.DetailPlbGrid835.Rows.Count -eq $linkedExpected -and $ctx1.DetailPlbGrid835.Rows.Count -lt 10 -and $plbReasons835 -match '\bWO\b' -and $plbMatched835 -match 'Invoice') "PlbRows=$($ctx1.DetailPlbGrid835.Rows.Count) (Linked=$linkedExpected), MatchedBy='$plbMatched835'"

    # Verify a claim with NO claim-linked PLB (ST#2 only has check-wide L6) hides DetailPlbCard835 completely
    $unlinkedClaim835 = $ctx1.State.Session.Claims835 | Where-Object { $_.CheckIndex -eq 2 -and (-not $_.HasLinkedPlb) } | Select-Object -First 1
    $ctx1.CheckFilter835.SelectedIndex = 0
    $ctx1.SearchBox835.Text = $unlinkedClaim835.Invoice
    $ctx1.BtnSearch835.PerformClick()
    Assert-Check 'Unlinked check-wide PLB (ST#2 L6) is HIDDEN in single-invoice Claim Details pane' ($ctx1.DetailPlbCard835.Visible -eq $false) "Inv=$($unlinkedClaim835.Invoice), PlbCardVisible=$($ctx1.DetailPlbCard835.Visible)"

    Invoke-X12ViewerSetPreviewMode835 -Ctx $ctx1 -Mode 'X12'
    Assert-Check 'Invoke-X12ViewerSetPreviewMode835 X12 shows CLP* and hides graphical pane' ($ctx1.State.PreviewMode835 -eq 'X12' -and $ctx1.PreviewBox835.Visible -eq $true -and $ctx1.DetailPanel835.Visible -eq $false -and $ctx1.PreviewBox835.Text -match 'CLP\*') "Mode=$($ctx1.State.PreviewMode835), X12Len=$($ctx1.PreviewBox835.Text.Length)"

    Invoke-X12ViewerSetPreviewMode835 -Ctx $ctx1 -Mode 'Details'
    Assert-Check 'Invoke-X12ViewerSetPreviewMode835 Details switches cleanly back' ($ctx1.State.PreviewMode835 -eq 'Details' -and $ctx1.DetailPanel835.Visible -eq $true -and $ctx1.PreviewBox835.Visible -eq $false) "Mode=$($ctx1.State.PreviewMode835)"

    $ctx1.CheckFilter835.SelectedIndex = 0
    $ctx1.SearchBox835.Text = ''
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    # 8. Pop-Out / Pop-In Arrow (↗ / ↙) on BOTH Tabs
    Write-Host "`n=== 8. Pop-Out / Pop-In Floating Window Verification (Both Tabs) ===" -ForegroundColor Cyan
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P

    Assert-Check '837P BtnPopOut starts with ↗' ($ctx1.BtnPopOut.Text -eq $symPopOut -and $ctx1.State.IsPoppedOut -eq $false -and (-not $ctx1.SplitMain.Panel2Collapsed)) "Text='$($ctx1.BtnPopOut.Text)'"

    # Pop-Out Tab 1
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    $pop1 = $ctx1.State.PopOutForm
    if ($null -ne $pop1 -and -not $pop1.IsDisposed) { $pop1.Opacity = 0; $pop1.Location = [System.Drawing.Point]::new(-32000, -32000) }
    Assert-Check '837P TogglePopOut pops out into floating form & collapses Panel2 & shows ↙' ($ctx1.State.IsPoppedOut -eq $true -and $ctx1.SplitMain.Panel2Collapsed -eq $true -and $null -ne $pop1 -and $pop1.Controls.Contains($ctx1.PreviewHost) -and $ctx1.BtnPopOut.Text -eq $symPopIn) "IsPoppedOut=$($ctx1.State.IsPoppedOut), Collapsed=$($ctx1.SplitMain.Panel2Collapsed), Btn='$($ctx1.BtnPopOut.Text)'"

    # Pop-In Tab 1 via TogglePopOut
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    Assert-Check '837P second TogglePopOut re-docks PreviewHost into SplitMain.Panel2 & shows ↗' ($ctx1.State.IsPoppedOut -eq $false -and $ctx1.SplitMain.Panel2Collapsed -eq $false -and $ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost) -and (-not $ctx1.PreviewHost.IsDisposed) -and $ctx1.BtnPopOut.Text -eq $symPopOut) "IsPoppedOut=$($ctx1.State.IsPoppedOut), InPanel2=$($ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost)), Btn='$($ctx1.BtnPopOut.Text)'"

    # Pop-Out Tab 1 -> Close floating window directly -> verify PreviewHost NOT disposed & cleanly re-docks
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    $pop1b = $ctx1.State.PopOutForm
    if ($null -ne $pop1b -and -not $pop1b.IsDisposed) {
        $pop1b.Opacity = 0
        $pop1b.Location = [System.Drawing.Point]::new(-32000, -32000)
        $pop1b.Close()
    }
    Assert-Check '837P closing PopOutForm directly re-docks PreviewHost without disposing it' ($ctx1.State.IsPoppedOut -eq $false -and $ctx1.SplitMain.Panel2Collapsed -eq $false -and (-not $ctx1.PreviewHost.IsDisposed) -and $ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost) -and $ctx1.BtnPopOut.Text -eq $symPopOut) "IsDisposed=$($ctx1.PreviewHost.IsDisposed), InPanel2=$($ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost)), Btn='$($ctx1.BtnPopOut.Text)'"

    # Tab 2 (835) Pop-Out -> Pop-In -> Close floating window
    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    $pop2 = $ctx1.State.PopOutForm835
    if ($null -ne $pop2 -and -not $pop2.IsDisposed) { $pop2.Opacity = 0; $pop2.Location = [System.Drawing.Point]::new(-32000, -32000) }
    Assert-Check '835 TogglePopOut835 pops out & collapses Panel2 & shows ↙' ($ctx1.State.IsPoppedOut835 -eq $true -and $ctx1.SplitMain835.Panel2Collapsed -eq $true -and $null -ne $pop2 -and $pop2.Controls.Contains($ctx1.PreviewHost835) -and $ctx1.BtnPopOut835.Text -eq $symPopIn) "IsPoppedOut835=$($ctx1.State.IsPoppedOut835), Btn='$($ctx1.BtnPopOut835.Text)'"

    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    Assert-Check '835 second TogglePopOut835 re-docks PreviewHost835 into SplitMain835.Panel2 & shows ↗' ($ctx1.State.IsPoppedOut835 -eq $false -and $ctx1.SplitMain835.Panel2Collapsed -eq $false -and $ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835) -and (-not $ctx1.PreviewHost835.IsDisposed) -and $ctx1.BtnPopOut835.Text -eq $symPopOut) "InPanel2=$($ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835)), Btn='$($ctx1.BtnPopOut835.Text)'"

    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    $pop2b = $ctx1.State.PopOutForm835
    if ($null -ne $pop2b -and -not $pop2b.IsDisposed) {
        $pop2b.Opacity = 0
        $pop2b.Location = [System.Drawing.Point]::new(-32000, -32000)
        $pop2b.Close()
    }
    Assert-Check '835 closing PopOutForm835 directly re-docks PreviewHost835 without disposing it' ($ctx1.State.IsPoppedOut835 -eq $false -and $ctx1.SplitMain835.Panel2Collapsed -eq $false -and (-not $ctx1.PreviewHost835.IsDisposed) -and $ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835) -and $ctx1.BtnPopOut835.Text -eq $symPopOut) "IsDisposed=$($ctx1.PreviewHost835.IsDisposed), InPanel2=$($ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835))"

    # 9. Dependent Patient Search, File Dropdown & Multi-View Switchers (Claim|File and Invoice|Check|File)
    Write-Host "`n=== 9. Dependent Search, File Filter & Multi-View Switchers ===" -ForegroundColor Cyan
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    $ctx1.SearchBox.Text = 'TESTLAST1268'
    $ctx1.BtnSearch837.PerformClick()
    Assert-Check 'Search TESTLAST1268 finds dependent claim PCN00002592' ($ctx1.Grid.RowCount -eq 1 -and $ctx1.State.FilteredClaims[0].Invoice -eq 'PCN00002592') "Rel=$($ctx1.State.FilteredClaims[0].PatientRelationship)"
    Assert-Check 'Dependent relationship is Spouse' ($ctx1.State.FilteredClaims[0].PatientRelationship -eq 'Spouse') "Rel=$($ctx1.State.FilteredClaims[0].PatientRelationship)"

    $ctx1.SearchBox.Text = ''
    $ctx1.FileFilter.SelectedIndex = 1
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $singleFileCount = $ctx1.Grid.RowCount
    Assert-Check 'Single file filter narrows claim count' ($singleFileCount -gt 0 -and $singleFileCount -lt 448) "SelectedFile='$($ctx1.FileFilter.SelectedItem)', Count=$singleFileCount"
    $ctx1.FileFilter.SelectedIndex = 0
    Invoke-X12ViewerApplyFilters -Ctx $ctx1

    # 837P View Switcher: Claim <-> File
    Invoke-X12ViewerSetView837 -Ctx $ctx1 -View 'File'
    Assert-Check '837P File View shows all 3 loaded 837P files and hides Claim split' ($ctx1.State.View837 -eq 'File' -and $ctx1.FileView837.Split.Visible -eq $true -and $ctx1.SplitMain.Visible -eq $false -and $ctx1.FileView837.Grid.Rows.Count -eq 3) "FileRows=$($ctx1.FileView837.Grid.Rows.Count)"
    $ctx1.FileView837.BtnDrillPrimary.PerformClick()
    Assert-Check '837P File View drill-down filters to selected file and returns to Claim view' ($ctx1.State.View837 -eq 'Claim' -and $ctx1.SplitMain.Visible -eq $true -and $ctx1.FileFilter.SelectedIndex -gt 0 -and $ctx1.Grid.RowCount -gt 0 -and $ctx1.Grid.RowCount -lt 448) "View=$($ctx1.State.View837), Rows=$($ctx1.Grid.RowCount)"
    $ctx1.FileFilter.SelectedIndex = 0
    Invoke-X12ViewerApplyFilters -Ctx $ctx1

    # 835 View Switcher: Invoice -> Check -> File -> Invoice
    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'Check'
    Assert-Check '835 Check View shows all 8 checks from test2 and hides Invoice split' ($ctx1.State.View835 -eq 'Check' -and $ctx1.CheckView835.Split.Visible -eq $true -and $ctx1.SplitMain835.Visible -eq $false -and $ctx1.CheckView835.Grid.Rows.Count -eq 8) "CheckRows=$($ctx1.CheckView835.Grid.Rows.Count)"
    # Select TRC00000002 in Check View and confirm all 346 check-level PLBs appear there!
    foreach ($cr in $ctx1.CheckView835.Grid.Rows) {
        if ([string]$cr.Cells['TraceNumber'].Value -eq 'TRC00000002') {
            $ctx1.CheckView835.Grid.ClearSelection()
            $cr.Selected = $true
            Invoke-X12ViewerLoadSelectedCheck835 -Ctx $ctx1
            break
        }
    }
    Assert-Check '835 Check View TRC00000002 displays BALANCED math & all 346 check-level PLB rows' ($ctx1.CheckView835.MathLabel.Text -match 'BALANCED' -and $ctx1.CheckView835.PlbGrid.Rows.Count -eq 346) "Math='$($ctx1.CheckView835.MathLabel.Text)', PlbRows=$($ctx1.CheckView835.PlbGrid.Rows.Count)"

    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'File'
    Assert-Check '835 File View shows loaded 835 file(s) with ISA metadata' ($ctx1.State.View835 -eq 'File' -and $ctx1.FileView835.Split.Visible -eq $true -and $ctx1.FileView835.Grid.Rows.Count -eq 1) "FileRows=$($ctx1.FileView835.Grid.Rows.Count)"
    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'Invoice'
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P

    # 10. Exhaustive 448-Claim Graphical Bottom-Pane Sweep (Details + COB Expanded + X12)
    Write-Host "`n=== 10. Exhaustive 448-Claim Graphical Bottom-Pane Sweep ===" -ForegroundColor Cyan
    $renderErrors = [System.Collections.Generic.List[string]]::new()
    $boxNumLeaks  = [System.Collections.Generic.List[string]]::new()
    $swSweep = [System.Diagnostics.Stopwatch]::StartNew()
    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'Details'

    foreach ($clm in $ctx1.State.Session.Claims837P) {
        try {
            $segs    = Get-X12SessionSegments -Session $ctx1.State.Session -FileId $clm.FileId
            $fileIdx = $ctx1.State.Session.LoadedFiles[$clm.FileId]
            $det     = ConvertFrom-X12837PClaimDetail -ClaimSummary $clm -Segments $segs -Delimiters $fileIdx.Delimiters
            $ctx1.State.SelectedClaim  = $clm
            $ctx1.State.SelectedDetail = $det
            $ctx1.State.CobExpanded    = $false
            Invoke-X12ViewerRenderPreview -Ctx $ctx1

            if ($ctx1.DetailLinesGrid837.Rows.Count -ne @($det.ServiceLines).Count) {
                $renderErrors.Add("$($clm.Invoice): line row mismatch ($($ctx1.DetailLinesGrid837.Rows.Count) vs $(@($det.ServiceLines).Count))")
            }

            if ($null -ne $det.PSObject.Properties['COB'] -and @($det.COB).Count -gt 0) {
                Invoke-X12ViewerToggleCob -Ctx $ctx1
                if (-not $ctx1.DetailCobBody837.Visible) {
                    $renderErrors.Add("$($clm.Invoice): COB body failed to expand")
                }
            }

            $detTxt = Get-X12ViewerDetailText837 -Ctx $ctx1
            if ([string]::IsNullOrWhiteSpace($detTxt)) {
                $renderErrors.Add("$($clm.Invoice): empty graphical details text")
            }
            if ($detTxt -match '(?i)(?<!PO\s)(?<!P\.O\.\s)(?<!P\sO\s)\bBox\s+\d|\(Box') {
                $boxNumLeaks.Add($clm.Invoice)
            }

            if ([string]::IsNullOrWhiteSpace($ctx1.PreviewBox.Text) -or $ctx1.PreviewBox.Text -notmatch 'CLM\*') {
                $renderErrors.Add("$($clm.Invoice): missing ANSI X12 CLM* preview")
            }
        } catch {
            $renderErrors.Add("$($clm.Invoice): $($_.Exception.Message)")
        }
    }
    $swSweep.Stop()
    $avgMs = [Math]::Round($swSweep.Elapsed.TotalMilliseconds / [Math]::Max(1, $ctx1.State.Session.Claims837P.Count), 2)
    Assert-Check 'All 448 claims render graphical Claim Details + COB expanded + ANSI X12 with 0 errors' ($renderErrors.Count -eq 0) ("Errors=$($renderErrors.Count), Total={0:N0} ms ({1} ms/claim)" -f $swSweep.Elapsed.TotalMilliseconds, $avgMs)
    Assert-Check 'ZERO CMS-1500 box numbers appear across all 448 graphical Claim Details panes' ($boxNumLeaks.Count -eq 0) "Leaks=$($boxNumLeaks.Count)"
    if ($renderErrors.Count -gt 0) {
        $renderErrors | Select-Object -First 5 | ForEach-Object { Write-Host "  ERROR: $_" -ForegroundColor Yellow }
    }

    # 11. Persistence across reopen
    Write-Host "`n=== 11. Cache Persistence Across App Close & Reopen ===" -ForegroundColor Cyan
    $form1.Close()
    if (-not $form1.IsDisposed) { $form1.Dispose() }
    $form1 = $null

    $swRestore = [System.Diagnostics.Stopwatch]::StartNew()
    $form2 = New-X12ViewerForm -CacheRoot $tempCache
    $ctx2 = $form2.Tag
    $ctx2.State.Session = Restore-X12SessionFromCache -CacheRoot $tempCache
    Invoke-X12ViewerRefreshDropdowns -Ctx $ctx2
    Invoke-X12ViewerApplyFilters -Ctx $ctx2
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $ctx2
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx2
    $swRestore.Stop()

    Assert-Check 'Reopened form restores all 4 files, 448 837P claims & 518 835 claims from cache' ($ctx2.State.Session.LoadedFiles.Count -eq 4 -and $ctx2.Grid.RowCount -eq 448 -and $ctx2.Grid835.RowCount -eq 518) ("Restored in {0} ms" -f $swRestore.ElapsedMilliseconds)

} finally {
    if ($null -ne $form1 -and -not $form1.IsDisposed) { $form1.Dispose() }
    if ($null -ne $form2 -and -not $form2.IsDisposed) { $form2.Dispose() }
    if (Test-Path -LiteralPath $tempCache) {
        Remove-Item -LiteralPath $tempCache -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "`n=========================================" -ForegroundColor Cyan
Write-Host ("UI Verification Summary: {0} passed, {1} failed" -f $passed, $failed) -ForegroundColor $(if ($failed -eq 0) { 'Green' } else { 'Red' })
if ($failed -gt 0) {
    Write-Host "`nFailed Assertions:" -ForegroundColor Red
    foreach ($f in $failures) { Write-Host "  - $f" -ForegroundColor Red }
    exit 1
}
