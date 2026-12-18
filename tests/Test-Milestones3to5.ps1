#Requires -Version 5.1
<#
.SYNOPSIS
    Comprehensive QA & Verification audit suite across Milestones 1-5 of the ANSI X12 837P / 835 Viewer.
.DESCRIPTION
    Pure Windows PowerShell 5.1, auto-STA, Set-StrictMode -Version Latest, isolated temporary cache cleaned up in finally.
    Validates:
      1. Static compliance & integration checks (syntax, zero Add-Type -TypeDefinition, zero job-search-app refs, load order).
      2. Mixed 8-file end-to-end MainForm test (3x 837P + 5x 835), VirtualMode grids, filters, sorting, Tier 2 preview,
         live CMS-1500 & EOB owned-form launchers, and cache persistence across close/reopen.
      3. Milestone 3 (CMS-1500 View) deep corpus verification across all 448 real 837P claims + stratified WinForms tests
         + synthetic 9-line pagination & Freq=7 vs Freq=1 ICN enforcement.
      4. Milestone 5 (EOB View) deep corpus verification across all 13 ST/SE checks, all key edge-case claims,
         346-PLB grid height cap, math reconciliation badges, and 130+ sampled Tier 2 + plain-text EOB sweeps.
.EXAMPLE
    .\Test-Milestones3to5.ps1
#>

if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne [System.Threading.ApartmentState]::STA) {
    & powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath
    exit $LASTEXITCODE
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).ProviderPath }
$srcDir     = Join-Path $scriptRoot 'src'
$deidDir    = Join-Path $scriptRoot 'test-files\deid'

$script:Passed   = 0
$script:Failed   = 0
$script:Failures = [System.Collections.Generic.List[string]]::new()
$swTotal         = [System.Diagnostics.Stopwatch]::StartNew()

function Assert-Check {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][bool]$Condition,
        [string]$Detail = ''
    )
    if ($Condition) {
        $script:Passed++
        Write-Host ("[PASS] {0}{1}" -f $Name, $(if ($Detail) { " -- $Detail" } else { '' })) -ForegroundColor Green
    } else {
        $script:Failed++
        $msg = "{0}{1}" -f $Name, $(if ($Detail) { " -- $Detail" } else { '' })
        $script:Failures.Add($msg)
        Write-Host ("[FAIL] {0}" -f $msg) -ForegroundColor Red
    }
}

function Get-AllControlText {
    param([System.Windows.Forms.Control]$Control)
    $sb = [System.Text.StringBuilder]::new()
    if ($null -eq $Control) { return '' }
    if (-not [string]::IsNullOrEmpty($Control.Text)) {
        [void]$sb.AppendLine($Control.Text)
    }
    if ($Control -is [System.Windows.Forms.DataGridView]) {
        foreach ($row in $Control.Rows) {
            foreach ($cell in $row.Cells) {
                if ($null -ne $cell.Value) {
                    [void]$sb.Append([string]$cell.Value)
                    [void]$sb.Append(' ')
                }
            }
            [void]$sb.AppendLine('')
        }
    }
    foreach ($child in $Control.Controls) {
        [void]$sb.Append((Get-AllControlText -Control $child))
    }
    return $sb.ToString()
}

function Show-FormOffscreen {
    param([Parameter(Mandatory)][System.Windows.Forms.Form]$Form)
    $Form.ShowInTaskbar = $false
    $Form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $Form.Location      = [System.Drawing.Point]::new(-32000, -32000)
    $Form.Opacity       = 0
    $Form.Show()
}

function Get-ClipboardTextSafe {
    try {
        return [PSCustomObject]@{ Available = $true; Text = [System.Windows.Forms.Clipboard]::GetText() }
    } catch {
        return [PSCustomObject]@{ Available = $false; Text = '' }
    }
}

function Close-OwnedFormsSafely {
    param([System.Windows.Forms.Form]$OwnerForm)
    if ($null -eq $OwnerForm -or $OwnerForm.IsDisposed) { return }
    foreach ($owned in @($OwnerForm.OwnedForms)) {
        try {
            if ($null -ne $owned -and -not $owned.IsDisposed) {
                $owned.Close()
                if (-not $owned.IsDisposed) { $owned.Dispose() }
            }
        } catch { }
    }
}

Write-Host '========================================================================' -ForegroundColor Cyan
Write-Host ' ANSI X12 837P / 835 Viewer -- Milestones 1-5 QA & Verification Audit' -ForegroundColor Cyan
Write-Host (" PowerShell {0} | ApartmentState={1} | StrictMode=Latest" -f $PSVersionTable.PSVersion, [System.Threading.Thread]::CurrentThread.ApartmentState) -ForegroundColor Cyan
Write-Host '========================================================================' -ForegroundColor Cyan

# ========================================================================
# SECTION 1: STATIC COMPLIANCE & INTEGRATION CHECKS
# ========================================================================
Write-Host "`n=== SECTION 1: Static Compliance & Integration Checks ===" -ForegroundColor Cyan
$swSec1 = [System.Diagnostics.Stopwatch]::StartNew()

$orderedModules = @(
    (Join-Path $srcDir 'X12.Core.ps1'),
    (Join-Path $srcDir 'X12.Cache.ps1'),
    (Join-Path $srcDir 'X12.837P.ps1'),
    (Join-Path $srcDir 'X12.835.ps1'),
    (Join-Path $srcDir 'UI.Cms1500Form.ps1'),
    (Join-Path $srcDir 'UI.EobForm.ps1'),
    (Join-Path $srcDir 'UI.ViewsAndAsync.ps1'),
    (Join-Path $srcDir 'UI.MainForm.ps1')
)
$allScriptsToScan = @($orderedModules) + @((Join-Path $srcDir 'Start-Viewer.ps1'), (Join-Path $srcDir 'Install-Shortcut.ps1'))

# 1.1 Syntax-check all 7 modules + Start-Viewer.ps1
foreach ($sc in $allScriptsToScan) {
    $leaf = [System.IO.Path]::GetFileName($sc)
    $exists = Test-Path -LiteralPath $sc
    Assert-Check ("File exists: $leaf") $exists $sc
    if (-not $exists) { continue }

    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($sc, [ref]$tokens, [ref]$parseErrors)
    $errCnt = if ($null -eq $parseErrors) { 0 } else { @($parseErrors).Count }
    $errMsg = if ($errCnt -gt 0) {
        (@($parseErrors) | ForEach-Object { "L$($_.Extent.StartLineNumber): $($_.Message)" }) -join ' | '
    } else {
        '0 parse errors'
    }
    Assert-Check ("Syntax check: $leaf") ($errCnt -eq 0) $errMsg
}

# 1.2 Static scan: ZERO Add-Type -TypeDefinition & ZERO job-search-app references
$typeDefHits = [System.Collections.Generic.List[string]]::new()
$jobAppHits  = [System.Collections.Generic.List[string]]::new()

foreach ($sc in $allScriptsToScan) {
    if (-not (Test-Path -LiteralPath $sc)) { continue }
    $leaf = [System.IO.Path]::GetFileName($sc)
    $rawContent = [System.IO.File]::ReadAllText($sc)

    if ($rawContent -match '(?i)Add-Type\b[^\r\n]*-TypeDefinition' -or $rawContent -match '(?i)-TypeDefinition\b') {
        $typeDefHits.Add($leaf)
    }
    if ($rawContent -match '(?i)job-search-app') {
        $jobAppHits.Add($leaf)
    }

    # Also verify via AST that no CommandAst calls Add-Type with -TypeDefinition parameter
    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($sc, [ref]$tokens, [ref]$parseErrors)
    if ($null -ne $ast) {
        $cmdAsts = $ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.CommandAst] }, $true)
        foreach ($cmd in $cmdAsts) {
            $cmdName = $cmd.GetCommandName()
            if ($cmdName -eq 'Add-Type') {
                foreach ($el in $cmd.CommandElements) {
                    if ($el -is [System.Management.Automation.Language.CommandParameterAst] -and $el.ParameterName -match '^TypeDefinition') {
                        $typeDefHits.Add("$leaf (AST L$($cmd.Extent.StartLineNumber))")
                    }
                }
            }
        }
    }
}

Assert-Check 'Static scan: ZERO Add-Type -TypeDefinition occurrences' ($typeDefHits.Count -eq 0) $(if ($typeDefHits.Count -eq 0) { 'Clean across all 8 scripts' } else { "Hits: $($typeDefHits -join ', ')" })
Assert-Check 'Static scan: ZERO job-search-app references' ($jobAppHits.Count -eq 0) $(if ($jobAppHits.Count -eq 0) { 'Clean across all 8 scripts' } else { "Hits: $($jobAppHits -join ', ')" })

# 1.3 Dot-source all 7 modules in EXACT Start-Viewer.ps1 load order under StrictMode Latest
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$dotSourceOk = $true
$dotSourceErr = ''
try {
    foreach ($modPath in $orderedModules) {
        . $modPath
    }
} catch {
    $dotSourceOk = $false
    $dotSourceErr = "$($_.Exception.Message) at $($_.InvocationInfo.PositionMessage)"
}
Assert-Check 'Dot-source all 7 modules in Start-Viewer.ps1 order under StrictMode Latest' $dotSourceOk $(if ($dotSourceOk) { "Loaded 7 modules cleanly ($($swSec1.ElapsedMilliseconds) ms)" } else { $dotSourceErr })
$swSec1.Stop()

if (-not $dotSourceOk) {
    Write-Host 'ABORTING: Module load failed.' -ForegroundColor Red
    exit 1
}

# ========================================================================
# ISOLATED TEMP CACHE SETUP
# ========================================================================
$tempCache = Join-Path ([System.IO.Path]::GetTempPath()) ("x12_qa_m3to5_" + [Guid]::NewGuid().ToString('N').Substring(0, 10))
New-Item -ItemType Directory -Path $tempCache -Force | Out-Null

$form1 = $null
$form2 = $null

try {
    # ====================================================================
    # SECTION 2: MIXED 8-FILE END-TO-END MAINFORM TEST
    # ====================================================================
    Write-Host "`n=== SECTION 2: Mixed 8-File End-to-End MainForm Test ===" -ForegroundColor Cyan
    $swSec2 = [System.Diagnostics.Stopwatch]::StartNew()

    $allDeidFiles = @(Get-ChildItem -LiteralPath $deidDir -File | Sort-Object Name)
    Assert-Check 'Found all 8 de-identified corpus files in test-files\deid' ($allDeidFiles.Count -eq 8) "Count=$($allDeidFiles.Count)"

    # 2.1 Empty-cache instantiation
    $form1 = New-X12ViewerForm -CacheRoot $tempCache
    $ctx1 = $form1.Tag
    $ctx1.State.Session = Restore-X12SessionFromCache -CacheRoot $tempCache
    Invoke-X12ViewerRefreshDropdowns -Ctx $ctx1
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $ctx1
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    Assert-Check 'Empty cache startup: 837P Grid = 0 rows, 835 Grid = 0 rows' ($ctx1.Grid.RowCount -eq 0 -and $ctx1.Grid835.RowCount -eq 0) "Grid=$($ctx1.Grid.RowCount), Grid835=$($ctx1.Grid835.RowCount)"
    Show-FormOffscreen -Form $form1

    # 2.2 Import all 8 mixed files (3 x 837P + 5 x 835) via multi-core RunspacePool Async Background Worker!
    $swImport = [System.Diagnostics.Stopwatch]::StartNew()
    Invoke-X12ViewerImportFiles -Ctx $ctx1 -InputPaths @($allDeidFiles.FullName) -QuietDialogs -ForceAsync
    $sawProgressVisible = [bool]$ctx1.ProgressPanel.Visible
    $deadline = [DateTime]::UtcNow.AddSeconds(60)
    while ($null -ne $ctx1.State.AsyncImportJob -and [DateTime]::UtcNow -lt $deadline) {
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 30
    }
    $swImport.Stop()
    Assert-Check 'Async RunspacePool import showed progress bar, finished cleanly, and hid progress bar' ($sawProgressVisible -and $null -eq $ctx1.State.AsyncImportJob -and (-not $ctx1.ProgressPanel.Visible)) ("Elapsed={0:N0} ms ({1:N2} sec), ProgressShown=$sawProgressVisible, ProgressHidden=$(-not $ctx1.ProgressPanel.Visible)" -f $swImport.ElapsedMilliseconds, $swImport.Elapsed.TotalSeconds)

    $loaded837Files = @($ctx1.State.Session.LoadedFiles.Values | Where-Object { $_.FileType -eq '837P' })
    $loaded835Files = @($ctx1.State.Session.LoadedFiles.Values | Where-Object { $_.FileType -eq '835' })

    Assert-Check 'Mixed import: 8 files loaded (3x 837P + 5x 835)' ($ctx1.State.Session.LoadedFiles.Count -eq 8 -and $loaded837Files.Count -eq 3 -and $loaded835Files.Count -eq 5) ("Total=$($ctx1.State.Session.LoadedFiles.Count), 837P=$($loaded837Files.Count), 835=$($loaded835Files.Count) in {0} ms" -f $swImport.ElapsedMilliseconds)
    Assert-Check 'Mixed import: Claims837P=448, Grid.RowCount=448, Tab837P = 837P Claims (3)' ($ctx1.State.Session.Claims837P.Count -eq 448 -and $ctx1.Grid.RowCount -eq 448 -and $ctx1.Tab837P.Text -eq '837P Claims (3)') "Claims837P=$($ctx1.State.Session.Claims837P.Count), Grid=$($ctx1.Grid.RowCount), Tab='$($ctx1.Tab837P.Text)'"
    Assert-Check 'Mixed import: Checks835=13, Claims835=2739, Grid835.RowCount=2739' ($ctx1.State.Session.Checks835.Count -eq 13 -and $ctx1.State.Session.Claims835.Count -eq 2739 -and $ctx1.Grid835.RowCount -eq 2739) "Checks=$($ctx1.State.Session.Checks835.Count), Claims835=$($ctx1.State.Session.Claims835.Count), Grid835=$($ctx1.Grid835.RowCount)"
    Assert-Check 'Mixed import: Tab835.Text = 835 ERAs (5)' ($ctx1.Tab835.Text -eq '835 ERAs (5)') "Tab835='$($ctx1.Tab835.Text)'"

    # 2.3 Dropdown isolation
    $f837Items = @($ctx1.FileFilter.Items | ForEach-Object { [string]$_ })
    $f835Items = @($ctx1.FileFilter835.Items | ForEach-Object { [string]$_ })
    $f837Leak  = @($f837Items | Where-Object { $_ -match '835' }).Count
    $f835Leak  = @($f835Items | Where-Object { $_ -match '837P' }).Count

    Assert-Check 'Dropdown isolation: FileFilter has 1+3=4 items (837P only)' ($ctx1.FileFilter.Items.Count -eq 4 -and $f837Leak -eq 0) "Items=$($ctx1.FileFilter.Items.Count), Leaks=$f837Leak"
    Assert-Check 'Dropdown isolation: FileFilter835 has 1+5=6 items (835 only)' ($ctx1.FileFilter835.Items.Count -eq 6 -and $f835Leak -eq 0) "Items=$($ctx1.FileFilter835.Items.Count), Leaks=$f835Leak"
    Assert-Check 'Dropdown isolation: CheckFilter835 has 1+13=14 items' ($ctx1.CheckFilter835.Items.Count -eq 14) "Items=$($ctx1.CheckFilter835.Items.Count)"

    # 2.4 Force control creation & verify VirtualMode cells, 14-column layout, sorting arrows, copy helpers & 837P graphical bottom pane
    $symUp     = [string][char]0x25B2
    $symDown   = [string][char]0x25BC
    $symPopOut = [string][char]0x2197
    $symPopIn  = [string][char]0x2199
    $activeSortBg = [System.Drawing.Color]::FromArgb(219, 234, 254)

    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    $expected837Headers = @(
        'Invoice (CLM01)', 'Patient', 'Member', 'Member ID', 'Rel', 'Filing',
        'DOS', 'Lines', 'Charges', 'Freq', 'ICN', 'Payer', 'Payer ID', 'Remarks', 'Source File'
    )
    $actual837Headers = @($ctx1.Grid.Columns | ForEach-Object { ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() })
    $has837CobCol = (@($ctx1.Grid.Columns | Where-Object { $_.Name -eq 'COB' -or $_.Name -eq 'HasCob' -or ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() -eq 'COB' }).Count -gt 0)
    Assert-Check '837P Grid exact 15 columns & order (Payer ID after Payer, NO COB column)' ($actual837Headers.Count -eq 15 -and ($actual837Headers -join '|') -eq ($expected837Headers -join '|') -and (-not $has837CobCol)) ("Cols=$($actual837Headers.Count), HasCobCol=$has837CobCol")

    $g1Inv = [string]$ctx1.Grid.Rows[0].Cells['Invoice'].Value
    $g1Pat = [string]$ctx1.Grid.Rows[0].Cells['PatientName'].Value
    $g1Mid = [string]$ctx1.Grid.Rows[0].Cells['MemberId'].Value
    $g1Fil = [string]$ctx1.Grid.Rows[0].Cells['FilingOrderCode'].Value
    $g1Chg = [string]$ctx1.Grid.Rows[0].Cells['TotalCharge'].Value
    Assert-Check 'VirtualMode Grid (837P) Row 0 Invoice, Patient, MemberId, Filing (P/S/T), Charge populated' (-not [string]::IsNullOrWhiteSpace($g1Inv) -and -not [string]::IsNullOrWhiteSpace($g1Pat) -and -not [string]::IsNullOrWhiteSpace($g1Mid) -and $g1Fil -cmatch '^[PST]$' -and $g1Chg -match '\$') "Invoice=$g1Inv, Pat=$g1Pat, MemberId=$g1Mid, Filing=$g1Fil, Chg=$g1Chg"

    # High-visibility sorting arrow on 837P Grid (default Invoice ASC -> ▲ + tint)
    $colInv837 = $ctx1.Grid.Columns['Invoice']
    Assert-Check '837P Grid active sort header shows ▲ & tinted BackColor' ($colInv837.HeaderText.EndsWith(" $symUp") -and $colInv837.HeaderCell.Style.BackColor -eq $activeSortBg) "Header='$($colInv837.HeaderText)'"

    # Right-click Copy Helpers on 837P Grid
    $cpCell837   = Invoke-X12ViewerCopyGridCell -Grid $ctx1.Grid -RowIndex 0 -ColIndex 0 -Ctx $ctx1
    $cpClip837   = Get-ClipboardTextSafe
    $cpClip837Ok = (-not $cpClip837.Available) -or ($cpClip837.Text -eq $g1Inv)
    $cpRow837    = Invoke-X12ViewerCopyGridRow -Grid $ctx1.Grid -RowIndex 0 -Ctx $ctx1
    $cpRowClip837 = Get-ClipboardTextSafe
    $cpRowClip837Ok = (-not $cpRowClip837.Available) -or ($cpRowClip837.Text -eq $cpRow837)
    Assert-Check 'Right-click copy helpers on 837P Grid (Cell & 15-col TSV Row)' ($cpCell837 -eq $g1Inv -and $cpClip837Ok -and ($cpRow837 -split "`t").Count -eq 15 -and $cpRowClip837Ok) "Cell='$cpCell837', RowCols=$(($cpRow837 -split "`t").Count), ClipCellOk=$cpClip837Ok, ClipRowOk=$cpRowClip837Ok"

    # Graphical Claim Details bottom pane + 2-mode toggle + NDC + COB on Tab 1 (837P)
    $legacyBtns837 = @($ctx1.PreviewHost.Controls | ForEach-Object { $_ } | Where-Object { $_ -is [System.Windows.Forms.Button] -and $_.Text -match 'Hide Raw X12|Show Raw X12' })
    $allBarBtns837 = @($ctx1.BtnModeDetails.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.Button] -and $_.Text -match 'Hide Raw X12|Show Raw X12' })
    Assert-Check '837P bottom pane defaults to Details mode (DetailPanel837 visible, PreviewBox hidden, no legacy Raw toggle)' ($ctx1.State.PreviewMode -eq 'Details' -and $ctx1.DetailPanel837.Visible -eq $true -and $ctx1.PreviewBox.Visible -eq $false -and $legacyBtns837.Count -eq 0 -and $allBarBtns837.Count -eq 0) "Mode=$($ctx1.State.PreviewMode), DetailVis=$($ctx1.DetailPanel837.Visible)"

    $lineHdrs837 = @($ctx1.DetailLinesGrid837.Columns | ForEach-Object { $_.HeaderText })
    Assert-Check '837P DetailLinesGrid837 includes Rendering Provider & NDC / Drug columns' (($lineHdrs837 -contains 'Rendering Provider') -and ($lineHdrs837 -contains 'NDC / Drug')) ($lineHdrs837 -join ', ')

    # Verify NDC 50242009606 on PCN00002374
    $ctx1.SearchBox.Text = 'PCN00002374'
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $ndc2374 = (@($ctx1.DetailLinesGrid837.Rows | ForEach-Object { [string]$_.Cells['NdcDrug'].Value }) -join ' | ')
    Assert-Check '837P DetailLinesGrid837 displays NDC 50242009606 on PCN00002374' ($ndc2374 -match '50242009606') "NdcDrug='$ndc2374'"

    # Verify PCN00002674: Filing='S', NDC 70461002504, zero box numbers, COB collapsed below lines -> expanded ($187.79 & MOA) -> X12 -> Details
    $ctx1.SearchBox.Text = 'PCN00002674'
    Invoke-X12ViewerApplyFilters -Ctx $ctx1
    $fil2674 = [string]$ctx1.Grid.Rows[0].Cells['FilingOrderCode'].Value
    $ndc2674 = (@($ctx1.DetailLinesGrid837.Rows | ForEach-Object { [string]$_.Cells['NdcDrug'].Value }) -join ' | ')
    $detTxt2674 = Get-X12ViewerDetailText837 -Ctx $ctx1
    $cobRowIdx837 = $ctx1.DetailStack837.GetRow($ctx1.DetailCobCard837)
    $linRowIdx837 = $ctx1.DetailStack837.GetRow($ctx1.DetailLinesGrid837.Parent.Parent)
    Assert-Check '837P PCN00002674: Filing=S, NDC=70461002504, zero CMS-1500 box numbers, COB below lines & collapsed' ($fil2674 -eq 'S' -and $ndc2674 -match '70461002504' -and $detTxt2674 -notmatch '(?i)(?<!PO\s)(?<!P\.O\.\s)(?<!P\sO\s)\bBox\s+\d|\(Box' -and $cobRowIdx837 -gt $linRowIdx837 -and $ctx1.State.CobExpanded -eq $false -and $ctx1.DetailCobBody837.Visible -eq $false) "Filing=$fil2674, Ndc='$ndc2674', CobRow=$cobRowIdx837>$linRowIdx837"

    Invoke-X12ViewerToggleCob -Ctx $ctx1
    $detTxt2674Exp = Get-X12ViewerDetailText837 -Ctx $ctx1
    Assert-Check '837P PCN00002674: Invoke-X12ViewerToggleCob expands COB showing $187.79 & MOA' ($ctx1.State.CobExpanded -eq $true -and $ctx1.DetailCobBody837.Visible -eq $true -and $detTxt2674Exp -match '187\.79' -and $detTxt2674Exp -match 'MOA') "BodyVis=$($ctx1.DetailCobBody837.Visible)"

    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'X12'
    $x12ModeOk837 = ($ctx1.State.PreviewMode -eq 'X12' -and $ctx1.PreviewBox.Visible -eq $true -and $ctx1.DetailPanel837.Visible -eq $false -and $ctx1.PreviewBox.Text -match 'CLM\*PCN00002674')
    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'Details'
    $detModeBack837 = ($ctx1.State.PreviewMode -eq 'Details' -and $ctx1.DetailPanel837.Visible -eq $true -and $ctx1.PreviewBox.Visible -eq $false)
    Assert-Check '837P 2-mode toggle X12 (CLM*PCN00002674) <-> Details switches cleanly' ($x12ModeOk837 -and $detModeBack837) "X12Ok=$x12ModeOk837, BackToDetailsOk=$detModeBack837"

    $ctx1.SearchBox.Text = ''
    Invoke-X12ViewerApplyFilters -Ctx $ctx1

    # Switch to Tab 2 (835) and verify exact 16-col layout, VirtualMode cells, sorting arrow, right-click copy
    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    $expected835Headers = @(
        'Invoice', 'Patient', 'DOS', 'Lines', 'Billed', 'Plan Paid', 'Pat Resp',
        'Adjustments', 'Payer ICN', 'Check #', 'Paid Date', 'Payer', 'Payer ID', 'Status', 'Flags', 'Source File'
    )
    $actual835Headers = @($ctx1.Grid835.Columns | ForEach-Object { ($_.HeaderText -replace '\s+[\u25B2\u25BC]$', '').Trim() })
    Assert-Check '835 Grid835 exact 16 columns & order (Invoice, Payer ICN, Check #, Paid Date, Payer ID, Status before Flags)' ($actual835Headers.Count -eq 16 -and ($actual835Headers -join '|') -eq ($expected835Headers -join '|')) ("Cols=$($actual835Headers.Count) -> " + ($actual835Headers -join ', '))

    $g2Inv   = [string]$ctx1.Grid835.Rows[0].Cells['Invoice'].Value
    $g2Pat   = [string]$ctx1.Grid835.Rows[0].Cells['PatientName'].Value
    $g2Stat  = [string]$ctx1.Grid835.Rows[0].Cells['ClaimStatusDisplay'].Value
    $g2Paid  = [string]$ctx1.Grid835.Rows[0].Cells['TotalPaid'].Value
    $g2Trace = [string]$ctx1.Grid835.Rows[0].Cells['TraceNumber'].Value
    Assert-Check 'VirtualMode Grid835 (835) Row 0 cell values populated' (-not [string]::IsNullOrWhiteSpace($g2Inv) -and -not [string]::IsNullOrWhiteSpace($g2Stat) -and -not [string]::IsNullOrWhiteSpace($g2Trace) -and $g2Paid -match '\$') "Invoice=$g2Inv, Status='$g2Stat', Paid=$g2Paid, Check=$g2Trace, Pat=$g2Pat"

    $colInv835 = $ctx1.Grid835.Columns['Invoice']
    Assert-Check '835 Grid835 active sort header shows ▲ & tinted BackColor' ($colInv835.HeaderText.EndsWith(" $symUp") -and $colInv835.HeaderCell.Style.BackColor -eq $activeSortBg) "Header='$($colInv835.HeaderText)'"

    $cpCell835   = Invoke-X12ViewerCopyGridCell -Grid $ctx1.Grid835 -RowIndex 0 -ColIndex 0 -Ctx $ctx1
    $cpClip835   = Get-ClipboardTextSafe
    $cpClip835Ok = (-not $cpClip835.Available) -or ($cpClip835.Text -eq $g2Inv)
    $cpRow835    = Invoke-X12ViewerCopyGridRow -Grid $ctx1.Grid835 -RowIndex 0 -Ctx $ctx1
    $cpRowClip835 = Get-ClipboardTextSafe
    $cpRowClip835Ok = (-not $cpRowClip835.Available) -or ($cpRowClip835.Text -eq $cpRow835)
    Assert-Check 'Right-click copy helpers on 835 Grid835 (Cell & 16-col TSV Row)' ($cpCell835 -eq $g2Inv -and $cpClip835Ok -and ($cpRow835 -split "`t").Count -eq 16 -and $cpRowClip835Ok) "Cell='$cpCell835', RowCols=$(($cpRow835 -split "`t").Count), ClipCellOk=$cpClip835Ok, ClipRowOk=$cpRowClip835Ok"

    # 2.5 Tab 2 (835) Search tests: Invoice, Patient Name, Member ID, Payer ICN (Check # has dedicated Check filter)
    $sample835 = $ctx1.State.Session.Claims835 | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Invoice) -and -not [string]::IsNullOrWhiteSpace($_.PatientName) -and -not [string]::IsNullOrWhiteSpace($_.MemberId) -and -not [string]::IsNullOrWhiteSpace($_.ICN) } | Select-Object -First 1

    # Search by Invoice
    $ctx1.SearchBox835.Text = $sample835.Invoice
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $invMatched = @($ctx1.State.FilteredClaims835 | Where-Object { $_.Invoice -eq $sample835.Invoice }).Count
    Assert-Check 'Tab 2 search by Invoice' ($ctx1.Grid835.RowCount -ge 1 -and $invMatched -ge 1) "Query=$($sample835.Invoice), Rows=$($ctx1.Grid835.RowCount)"

    # Search by Patient Name
    $patQuery = ($sample835.PatientName -split ',')[0].Trim()
    $ctx1.SearchBox835.Text = $patQuery
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $patAllMatch = (@($ctx1.State.FilteredClaims835 | Where-Object { $_.PatientName -like "*$patQuery*" }).Count -gt 0)
    Assert-Check 'Tab 2 search by Patient Name' ($ctx1.Grid835.RowCount -ge 1 -and $patAllMatch) "Query='$patQuery', Rows=$($ctx1.Grid835.RowCount)"

    # Search by Member ID
    $ctx1.SearchBox835.Text = $sample835.MemberId
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $midMatch = @($ctx1.State.FilteredClaims835 | Where-Object { $_.MemberId -eq $sample835.MemberId }).Count
    Assert-Check 'Tab 2 search by Member ID' ($ctx1.Grid835.RowCount -ge 1 -and $midMatch -ge 1) "Query=$($sample835.MemberId), Rows=$($ctx1.Grid835.RowCount)"

    # Search by Payer ICN
    $ctx1.SearchBox835.Text = $sample835.ICN
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $icnMatch = @($ctx1.State.FilteredClaims835 | Where-Object { $_.ICN -eq $sample835.ICN }).Count
    Assert-Check 'Tab 2 search by Payer ICN' ($ctx1.Grid835.RowCount -ge 1 -and $icnMatch -ge 1) "Query=$($sample835.ICN), Rows=$($ctx1.Grid835.RowCount)"

    # Clear search
    $ctx1.SearchBox835.Text = ''
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    # 2.6 Single File filter -> dynamic CheckFilter835 narrowing (835_test2_DEID.835 -> 1+8=9)
    $test2Idx = -1
    for ($i = 1; $i -lt $ctx1.State.FileDropdownMap835.Count; $i++) {
        if ($ctx1.State.FileDropdownMap835[$i].FileName -eq '835_test2_DEID.835') {
            $test2Idx = $i
            break
        }
    }
    Assert-Check 'Located 835_test2_DEID.835 in FileFilter835 dropdown' ($test2Idx -gt 0) "Index=$test2Idx"
    $ctx1.FileFilter835.SelectedIndex = $test2Idx
    Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $ctx1
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    Assert-Check 'Selecting 835_test2_DEID.835 narrows CheckFilter835 to 1+8=9 items' ($ctx1.CheckFilter835.Items.Count -eq 9 -and $ctx1.Grid835.RowCount -eq 518) "CheckItems=$($ctx1.CheckFilter835.Items.Count), Rows=$($ctx1.Grid835.RowCount)"

    # 2.7 Select single Check TRC00000002 -> verify SummaryBanner835
    $trc2Idx = -1
    for ($i = 1; $i -lt $ctx1.State.CheckDropdownMap835.Count; $i++) {
        if ($ctx1.State.CheckDropdownMap835[$i].TraceNumber -eq 'TRC00000002') {
            $trc2Idx = $i
            break
        }
    }
    Assert-Check 'Located TRC00000002 in CheckFilter835 dropdown' ($trc2Idx -gt 0) "Index=$trc2Idx"
    $ctx1.CheckFilter835.SelectedIndex = $trc2Idx
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $bannerTrc2 = $ctx1.SummaryBanner835.Text
    Assert-Check 'Single Check TRC00000002 SummaryBanner835 shows Trace#, BPR02 $0.00, PLB, Balanced' ($bannerTrc2 -match 'TRC00000002' -and $bannerTrc2 -match '\$0\.00' -and $bannerTrc2 -match 'PLB:' -and $bannerTrc2 -match 'Balanced') $bannerTrc2

    # 2.8 Tier 2 835 Graphical Bottom Pane: Claim-Linked PLBs ONLY (NOT all 346 check-wide PLBs!)
    $allBarBtns835 = @($ctx1.BtnModeDetails835.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.Button] -and $_.Text -match 'Hide Raw X12|Show Raw X12' })
    Assert-Check '835 Tier 2 Preview defaults to Details mode (DetailPanel835 visible, PreviewBox835 hidden, no legacy Raw button)' ($ctx1.State.PreviewMode835 -eq 'Details' -and $ctx1.DetailPanel835.Visible -eq $true -and $ctx1.PreviewBox835.Visible -eq $false -and $allBarBtns835.Count -eq 0 -and $ctx1.DetailLinesGrid835.Rows.Count -gt 0) "Mode=$($ctx1.State.PreviewMode835), Lines=$($ctx1.DetailLinesGrid835.Rows.Count)"

    $linkedInv835 = ($ctx1.State.FilteredClaims835 | Where-Object { $_.HasLinkedPlb } | Select-Object -First 1).Invoice
    $ctx1.SearchBox835.Text = $linkedInv835
    $ctx1.BtnSearch835.PerformClick()

    $plbRowIdx835 = $ctx1.DetailStack835.GetRow($ctx1.DetailPlbCard835)
    $linRowIdx835 = $ctx1.DetailStack835.GetRow($ctx1.DetailLinesGrid835.Parent.Parent)
    Assert-Check '835 Tier 2 Preview: DetailPlbCard835 sits below service lines & starts collapsed on claim with linked PLB' ($plbRowIdx835 -gt $linRowIdx835 -and $ctx1.DetailPlbCard835.Visible -eq $true -and $ctx1.State.PlbExpanded835 -eq $false -and $ctx1.DetailPlbBody835.Visible -eq $false) "Inv=$linkedInv835, PlbRow=$plbRowIdx835>$linRowIdx835, PlbExpanded835=$($ctx1.State.PlbExpanded835)"

    Invoke-X12ViewerTogglePlb835 -Ctx $ctx1
    $plbReasonCol = (@($ctx1.DetailPlbGrid835.Rows | ForEach-Object { [string]$_.Cells['Reason'].Value }) -join ' ')
    $plbMatchCol  = (@($ctx1.DetailPlbGrid835.Rows | ForEach-Object { [string]$_.Cells['Link'].Value }) -join ' ')
    $expLinkedCnt = @(Get-SafeProp $ctx1.State.SelectedDetail835 'LinkedPlbAdjustments' @()).Count
    Assert-Check '835 Tier 2 Preview: Invoke-X12ViewerTogglePlb835 shows ONLY claim-linked WO rows (NOT 346 check-wide rows)' ($ctx1.State.PlbExpanded835 -eq $true -and $ctx1.DetailPlbBody835.Visible -eq $true -and $ctx1.DetailPlbGrid835.Rows.Count -eq $expLinkedCnt -and $ctx1.DetailPlbGrid835.Rows.Count -lt 10 -and $plbReasonCol -match '\bWO\b' -and $plbMatchCol -match 'Invoice') "PlbRows=$($ctx1.DetailPlbGrid835.Rows.Count) (Expected=$expLinkedCnt), MatchedBy='$plbMatchCol'"

    Invoke-X12ViewerSetPreviewMode835 -Ctx $ctx1 -Mode 'X12'
    $x12ModeOk835 = ($ctx1.State.PreviewMode835 -eq 'X12' -and $ctx1.PreviewBox835.Visible -eq $true -and $ctx1.DetailPanel835.Visible -eq $false -and $ctx1.PreviewBox835.Text -match 'CLP\*')
    Invoke-X12ViewerSetPreviewMode835 -Ctx $ctx1 -Mode 'Details'
    $detModeBack835 = ($ctx1.State.PreviewMode835 -eq 'Details' -and $ctx1.DetailPanel835.Visible -eq $true -and $ctx1.PreviewBox835.Visible -eq $false)
    Assert-Check '835 2-mode toggle X12 (CLP*) <-> Details switches cleanly' ($x12ModeOk835 -and $detModeBack835) "X12Ok=$x12ModeOk835, BackToDetailsOk=$detModeBack835"

    $ctx1.State.PlbExpanded835 = $false

    # Reset File, Search & Check filters to All
    $ctx1.SearchBox835.Text = ''
    $ctx1.FileFilter835.SelectedIndex = 0
    Invoke-X12ViewerRefreshCheckDropdown835 -Ctx $ctx1
    $ctx1.CheckFilter835.SelectedIndex = 0
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    # 2.9 Multi-View Switcher (837P: Claim | File  and  835: Invoice | Check | File) + Fast Search/Sort Benchmark
    $chkBoxesTotal = @($ctx1.SearchBox.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.CheckBox] }).Count + @($ctx1.SearchBox835.Parent.Controls | Where-Object { $_ -is [System.Windows.Forms.CheckBox] }).Count
    Assert-Check 'All checkbox filters removed from both 837P and 835 tabs' ($chkBoxesTotal -eq 0) "CheckBoxesFound=$chkBoxesTotal"

    # 835 Check View across all 13 checks + sweep EVERY check (incl. missing 1000B / empty addresses) + 346 PLB inspection
    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'Check'
    Assert-Check '835 Check View lists all 13 checks across 5 loaded 835 files' ($ctx1.State.View835 -eq 'Check' -and $ctx1.CheckView835.Grid.Rows.Count -eq 13) "CheckRows=$($ctx1.CheckView835.Grid.Rows.Count)"
    $chkSweepErrs = [System.Collections.Generic.List[string]]::new()
    foreach ($cr in $ctx1.CheckView835.Grid.Rows) {
        try {
            $ctx1.CheckView835.Grid.ClearSelection()
            $cr.Selected = $true
            Invoke-X12ViewerLoadSelectedCheck835 -Ctx $ctx1
        } catch {
            $chkSweepErrs.Add("$($cr.Cells['TraceNumber'].Value): $($_.Exception.Message)")
        }
    }
    Assert-Check '835 Check View loads ALL 13/13 checks (incl. missing 1000B / empty addresses) with 0 errors' ($chkSweepErrs.Count -eq 0) "Errors=$($chkSweepErrs.Count)$(if ($chkSweepErrs.Count -gt 0) { ' -> ' + ($chkSweepErrs -join '; ') })"
    foreach ($cr in $ctx1.CheckView835.Grid.Rows) {
        if ([string]$cr.Cells['TraceNumber'].Value -eq 'TRC00000002') {
            $ctx1.CheckView835.Grid.ClearSelection()
            $cr.Selected = $true
            Invoke-X12ViewerLoadSelectedCheck835 -Ctx $ctx1
            break
        }
    }
    Assert-Check '835 Check View TRC00000002 shows all 346 check-level PLBs & BALANCED math' ($ctx1.CheckView835.PlbGrid.VirtualMode -eq $true -and $ctx1.CheckView835.PlbGrid.RowCount -eq 346 -and (-not [string]::IsNullOrWhiteSpace([string]$ctx1.CheckView835.PlbGrid.Rows[0].Cells['Reason'].Value)) -and $ctx1.CheckView835.MathLabel.Text -match 'BALANCED') "VirtualMode=$($ctx1.CheckView835.PlbGrid.VirtualMode), PlbRows=$($ctx1.CheckView835.PlbGrid.RowCount), Row0Reason=$($ctx1.CheckView835.PlbGrid.Rows[0].Cells['Reason'].Value)"

    # Verify GZip TSV cache files, fast duplicate-file skip (<100 ms), LRU SegmentCache cap (<=6), and 837P <-> 835 cross-jump
    $tsvCacheFiles = @(Get-ChildItem -LiteralPath $tempCache -Filter '*.index.tsv.gz')
    Assert-Check 'GZip TSV fast index format (.index.tsv.gz) written for all 8 files' ($tsvCacheFiles.Count -eq 8) "TsvFiles=$($tsvCacheFiles.Count)"

    $swDupSkip = [System.Diagnostics.Stopwatch]::StartNew()
    Invoke-X12ViewerImportFiles -Ctx $ctx1 -InputPaths @($allDeidFiles.FullName) -QuietDialogs -ForceAsync
    $swDupSkip.Stop()
    Assert-Check 'Fast duplicate-file pre-check skips all 8 already-cached files without spawning workers (<100 ms)' ($null -eq $ctx1.State.AsyncImportJob -and $swDupSkip.ElapsedMilliseconds -lt 100 -and $ctx1.StatusLabel.Text -match 'already loaded') ("Elapsed={0:N1} ms, Status='$($ctx1.StatusLabel.Text)'" -f $swDupSkip.Elapsed.TotalMilliseconds)

    # Touch segments of all 8 loaded files to verify LRU SegmentCache cap stays <= MaxSegmentCacheFiles (6)
    foreach ($fid in @($ctx1.State.Session.LoadedFiles.Keys)) {
        [void](Get-X12SessionSegments -Session $ctx1.State.Session -FileId $fid)
    }
    $lruCapOk = ($ctx1.State.Session.SegmentCache.Count -le $ctx1.State.Session.MaxSegmentCacheFiles -and $ctx1.State.Session.SegmentCache.Count -eq 6)
    # Re-access an evicted file to prove seamless on-demand reload from .segments.gz
    $firstFid = @($ctx1.State.Session.LoadedFiles.Keys)[0]
    $reloadedSegs = Get-X12SessionSegments -Session $ctx1.State.Session -FileId $firstFid
    Assert-Check 'LRU SegmentCache caps RAM at 6 files and seamlessly reloads evicted files' ($lruCapOk -and $reloadedSegs.Length -gt 0 -and $ctx1.State.Session.SegmentCache.Count -eq 6) "CachedSegFiles=$($ctx1.State.Session.SegmentCache.Count)/$($ctx1.State.Session.MaxSegmentCacheFiles), ReloadedSegs=$($reloadedSegs.Length)"

    # Test 837P <-> 835 Cross-Jump (using a synthetic InvoiceIndex link or any shared invoice)
    $sample837ForJump = $ctx1.State.Session.Claims837P[0]
    $sample835ForJump = $ctx1.State.Session.Claims835[0]
    $origInv835 = $sample835ForJump.Invoice
    $ctx1.State.Session.InvoiceIndex[$sample837ForJump.Invoice].Add($sample835ForJump)
    try {
        $xFound835 = @(Get-X12ViewerMatchingCounterparts -Session $ctx1.State.Session -Invoice $sample837ForJump.Invoice -TargetFileType '835')
        $jumpOk = ($xFound835.Count -ge 1)
        Assert-Check 'O(1) 837P <-> 835 counterpart lookup finds matching 835 payment via InvoiceIndex' $jumpOk "Invoice=$($sample837ForJump.Invoice), Matches=$($xFound835.Count)"
    } finally {
        [void]$ctx1.State.Session.InvoiceIndex[$sample837ForJump.Invoice].Remove($sample835ForJump)
    }
    Invoke-X12ViewerSetCheckMode835 -Ctx $ctx1 -Mode 'X12'
    $chkX12Ok = ($ctx1.CheckView835.RawBox.Visible -eq $true -and $ctx1.CheckView835.RawBox.Text -match 'BPR\*' -and $ctx1.CheckView835.RawBox.Text -match 'PLB\*')
    Invoke-X12ViewerSetCheckMode835 -Ctx $ctx1 -Mode 'Details'
    Assert-Check '835 Check View ANSI X12 toggle shows BPR* and PLB* segments' $chkX12Ok "X12Len=$($ctx1.CheckView835.RawBox.Text.Length)"

    $expectedTrc2Claims = ($ctx1.State.Session.Checks835 | Where-Object { $_.TraceNumber -eq 'TRC00000002' } | Select-Object -First 1).ClaimCount
    $ctx1.CheckView835.BtnViewInvoices.PerformClick()
    Assert-Check '835 Check View drill-down filters to TRC00000002 and switches to Invoice view' ($ctx1.State.View835 -eq 'Invoice' -and $ctx1.CheckFilter835.SelectedIndex -gt 0 -and $ctx1.Grid835.RowCount -eq $expectedTrc2Claims) "View=$($ctx1.State.View835), Rows=$($ctx1.Grid835.RowCount) (Expected=$expectedTrc2Claims)"

    # Reset back to all checks
    $ctx1.CheckFilter835.SelectedIndex = 0
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1

    # 835 File View (5 files) & 837P File View (3 files)
    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'File'
    Assert-Check '835 File View lists all 5 loaded 835 files with ISA metadata' ($ctx1.FileView835.Grid.Rows.Count -eq 5 -and (-not [string]::IsNullOrWhiteSpace([string]$ctx1.FileView835.Grid.Rows[0].Cells['IsaControlNo'].Value))) "Files=$($ctx1.FileView835.Grid.Rows.Count), Isa0=$($ctx1.FileView835.Grid.Rows[0].Cells['IsaControlNo'].Value)"
    Invoke-X12ViewerSetView835 -Ctx $ctx1 -View 'Invoice'

    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    Invoke-X12ViewerSetView837 -Ctx $ctx1 -View 'File'
    Assert-Check '837P File View lists all 3 loaded 837P files with ISA metadata' ($ctx1.FileView837.Grid.Rows.Count -eq 3 -and (-not [string]::IsNullOrWhiteSpace([string]$ctx1.FileView837.Grid.Rows[0].Cells['IsaControlNo'].Value))) "Files=$($ctx1.FileView837.Grid.Rows.Count), Isa0=$($ctx1.FileView837.Grid.Rows[0].Cells['IsaControlNo'].Value)"
    Invoke-X12ViewerSetView837 -Ctx $ctx1 -View 'Claim'
    $ctx1.TabControl.SelectedTab = $ctx1.Tab835

    # Fast search & sort benchmark across all 2,739 835 invoices
    $swPureSort = [System.Diagnostics.Stopwatch]::StartNew()
    Sort-X12ObjectListFast -List $ctx1.State.FilteredClaims835 -PropertyName 'TotalPaid' -Ascending $false
    $swPureSort.Stop()
    Assert-Check 'Fast .NET Array::Sort across all 2,739 835 invoices completes in <100 ms' ($ctx1.State.FilteredClaims835.Count -eq 2739 -and $swPureSort.ElapsedMilliseconds -lt 100) ("PureSort2739={0:N1} ms" -f $swPureSort.Elapsed.TotalMilliseconds)

    $swFast = [System.Diagnostics.Stopwatch]::StartNew()
    $ctx1.SearchBox835.Text = 'PCN00001975'
    $ctx1.BtnSearch835.PerformClick()
    $swFast.Stop()
    Assert-Check 'Enter/arrow search across 2,739 835 invoices + Tier 2 detail render completes cleanly (<1000 ms)' ($ctx1.Grid835.RowCount -ge 1 -and $swFast.ElapsedMilliseconds -lt 1000) ("Rows=$($ctx1.Grid835.RowCount), TotalWithDetailRender={0:N1} ms" -f $swFast.Elapsed.TotalMilliseconds)
    $ctx1.SearchBox835.Text = ''
    $swSort2739 = [System.Diagnostics.Stopwatch]::StartNew()
    $ctx1.State.SortColumn835    = 'TotalPaid'
    $ctx1.State.SortAscending835 = $false
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $swSort2739.Stop()
    Assert-Check 'Full 2,739-invoice filter + .NET sort + Tier 2 row-0 render completes cleanly (<1000 ms)' ($ctx1.Grid835.RowCount -eq 2739 -and $swSort2739.ElapsedMilliseconds -lt 1000) ("2739 rows filtered, sorted & row-0 rendered in {0:N1} ms" -f $swSort2739.Elapsed.TotalMilliseconds)

    # 2.10 Sorting by TotalPaid DESC & ASC (+ high-visibility arrow & header tint verification)
    $ctx1.State.SortColumn835    = 'TotalPaid'
    $ctx1.State.SortAscending835 = $false
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $descFirst = [decimal]$ctx1.State.FilteredClaims835[0].TotalPaid
    $descLast  = [decimal]$ctx1.State.FilteredClaims835[$ctx1.State.FilteredClaims835.Count - 1].TotalPaid
    $colPaid835 = $ctx1.Grid835.Columns['TotalPaid']
    Assert-Check 'Tab 2 sort TotalPaid DESC (highest first, negative last, ▼ + tint)' ($descFirst -gt 0 -and $descLast -lt 0 -and $descFirst -ge $descLast -and $colPaid835.HeaderText.EndsWith(" $symDown") -and $colPaid835.HeaderCell.Style.BackColor -eq $activeSortBg) ("Header='$($colPaid835.HeaderText)', First={0:C2}, Last={1:C2}" -f $descFirst, $descLast)

    $ctx1.State.SortAscending835 = $true
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx1
    $ascFirst = [decimal]$ctx1.State.FilteredClaims835[0].TotalPaid
    $ascLast  = [decimal]$ctx1.State.FilteredClaims835[$ctx1.State.FilteredClaims835.Count - 1].TotalPaid
    Assert-Check 'Tab 2 sort TotalPaid ASC (most negative first, highest last, ▲ + tint)' ($ascFirst -lt 0 -and $ascLast -gt 0 -and $ascFirst -le $ascLast -and $ascFirst -eq $descLast -and $ascLast -eq $descFirst -and $colPaid835.HeaderText.EndsWith(" $symUp") -and $colPaid835.HeaderCell.Style.BackColor -eq $activeSortBg) ("Header='$($colPaid835.HeaderText)', First={0:C2}, Last={1:C2}" -f $ascFirst, $ascLast)

    # 2.10b Pop-Out / Pop-In Arrow (↗ / ↙) on BOTH Tabs (including Close re-dock without dispose)
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    $pf837a = $ctx1.State.PopOutForm
    if ($null -ne $pf837a -and -not $pf837a.IsDisposed) { $pf837a.Opacity = 0; $pf837a.Location = [System.Drawing.Point]::new(-32000, -32000) }
    $pop837OutOk = ($ctx1.State.IsPoppedOut -eq $true -and $ctx1.SplitMain.Panel2Collapsed -eq $true -and $null -ne $pf837a -and $ctx1.BtnPopOut.Text -eq $symPopIn)
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    $pop837InOk = ($ctx1.State.IsPoppedOut -eq $false -and $ctx1.SplitMain.Panel2Collapsed -eq $false -and $ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost) -and $ctx1.BtnPopOut.Text -eq $symPopOut)
    Invoke-X12ViewerTogglePopOut -Ctx $ctx1
    $pf837b = $ctx1.State.PopOutForm
    if ($null -ne $pf837b -and -not $pf837b.IsDisposed) { $pf837b.Opacity = 0; $pf837b.Location = [System.Drawing.Point]::new(-32000, -32000); $pf837b.Close() }
    $pop837CloseOk = ($ctx1.State.IsPoppedOut -eq $false -and $ctx1.SplitMain.Panel2Collapsed -eq $false -and (-not $ctx1.PreviewHost.IsDisposed) -and $ctx1.SplitMain.Panel2.Controls.Contains($ctx1.PreviewHost) -and $ctx1.BtnPopOut.Text -eq $symPopOut)
    Assert-Check 'Tab 1 (837P) Pop-Out (↙) -> Pop-In (↗) -> PopOutForm.Close() re-dock without dispose' ($pop837OutOk -and $pop837InOk -and $pop837CloseOk) "Out=$pop837OutOk, In=$pop837InOk, CloseRedock=$pop837CloseOk"

    $ctx1.TabControl.SelectedTab = $ctx1.Tab835
    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    $pf835a = $ctx1.State.PopOutForm835
    if ($null -ne $pf835a -and -not $pf835a.IsDisposed) { $pf835a.Opacity = 0; $pf835a.Location = [System.Drawing.Point]::new(-32000, -32000) }
    $pop835OutOk = ($ctx1.State.IsPoppedOut835 -eq $true -and $ctx1.SplitMain835.Panel2Collapsed -eq $true -and $null -ne $pf835a -and $ctx1.BtnPopOut835.Text -eq $symPopIn)
    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    $pop835InOk = ($ctx1.State.IsPoppedOut835 -eq $false -and $ctx1.SplitMain835.Panel2Collapsed -eq $false -and $ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835) -and $ctx1.BtnPopOut835.Text -eq $symPopOut)
    Invoke-X12ViewerTogglePopOut835 -Ctx $ctx1
    $pf835b = $ctx1.State.PopOutForm835
    if ($null -ne $pf835b -and -not $pf835b.IsDisposed) { $pf835b.Opacity = 0; $pf835b.Location = [System.Drawing.Point]::new(-32000, -32000); $pf835b.Close() }
    $pop835CloseOk = ($ctx1.State.IsPoppedOut835 -eq $false -and $ctx1.SplitMain835.Panel2Collapsed -eq $false -and (-not $ctx1.PreviewHost835.IsDisposed) -and $ctx1.SplitMain835.Panel2.Controls.Contains($ctx1.PreviewHost835) -and $ctx1.BtnPopOut835.Text -eq $symPopOut)
    Assert-Check 'Tab 2 (835) Pop-Out (↙) -> Pop-In (↗) -> PopOutForm835.Close() re-dock without dispose' ($pop835OutOk -and $pop835InOk -and $pop835CloseOk) "Out=$pop835OutOk, In=$pop835InOk, CloseRedock=$pop835CloseOk"

    # 2.10c Exhaustive 448-Claim Graphical Bottom-Pane Sweep (Details + COB expanded + ANSI X12)
    $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
    Invoke-X12ViewerSetPreviewMode -Ctx $ctx1 -Mode 'Details'
    $swPaneSweep = [System.Diagnostics.Stopwatch]::StartNew()
    $paneErrs    = [System.Collections.Generic.List[string]]::new()
    $paneBoxLeak = [System.Collections.Generic.List[string]]::new()
    foreach ($c837 in $ctx1.State.Session.Claims837P) {
        try {
            $s837 = Get-X12SessionSegments -Session $ctx1.State.Session -FileId $c837.FileId
            $f837 = $ctx1.State.Session.LoadedFiles[$c837.FileId]
            $d837 = ConvertFrom-X12837PClaimDetail -ClaimSummary $c837 -Segments $s837 -Delimiters $f837.Delimiters
            $ctx1.State.SelectedClaim  = $c837
            $ctx1.State.SelectedDetail = $d837
            $ctx1.State.CobExpanded    = $false
            Invoke-X12ViewerRenderPreview -Ctx $ctx1
            if ($null -ne $d837.PSObject.Properties['COB'] -and @($d837.COB).Count -gt 0) {
                Invoke-X12ViewerToggleCob -Ctx $ctx1
            }
            $visTxt = Get-X12ViewerDetailText837 -Ctx $ctx1
            if ([string]::IsNullOrWhiteSpace($visTxt)) { $paneErrs.Add("$($c837.Invoice): empty Details text") }
            if ($visTxt -match '(?i)(?<!PO\s)(?<!P\.O\.\s)(?<!P\sO\s)\bBox\s+\d|\(Box') { $paneBoxLeak.Add($c837.Invoice) }
            if ($ctx1.PreviewBox.Text -notmatch 'CLM\*') { $paneErrs.Add("$($c837.Invoice): missing CLM* in X12") }
        } catch {
            $paneErrs.Add("$($c837.Invoice): $($_.Exception.Message)")
        }
    }
    $swPaneSweep.Stop()
    Assert-Check 'Exhaustive 448-claim graphical bottom-pane sweep (Details + COB expanded + X12): 0 errors & 0 box-number leaks' ($paneErrs.Count -eq 0 -and $paneBoxLeak.Count -eq 0) ("Errors=$($paneErrs.Count), BoxLeaks=$($paneBoxLeak.Count), Total={0:N0} ms" -f $swPaneSweep.Elapsed.TotalMilliseconds)

    # 2.11 Live Launcher Integration (CMS-1500 & EOB via OwnedForms)
    $cmsLaunchOk = $false
    $cmsLaunchDetail = ''
    try {
        $ctx1.TabControl.SelectedTab = $ctx1.Tab837P
        $ctx1.Grid.ClearSelection()
        $ctx1.Grid.Rows[0].Selected = $true
        $ctx1.State.SelectedClaim = $null
        Invoke-X12ViewerLoadSelectedClaim -Ctx $ctx1
        $beforeOwned = @($form1.OwnedForms).Count
        Invoke-X12ViewerOpenCms1500 -Ctx $ctx1
        $ownedAfter = @($form1.OwnedForms)
        $cmsForms = @($ownedAfter | Where-Object { $_.Text -match 'CMS-1500' })
        $cmsLaunchOk = ($ownedAfter.Count -gt $beforeOwned -and $cmsForms.Count -ge 1)
        $cmsLaunchDetail = "OwnedForms=$($ownedAfter.Count), Title='$(if ($cmsForms.Count -gt 0) { $cmsForms[0].Text } else { 'NONE' })'"
    } catch {
        $cmsLaunchOk = $false
        $cmsLaunchDetail = "Exception: $($_.Exception.Message)"
    } finally {
        Close-OwnedFormsSafely -OwnerForm $form1
    }
    Assert-Check 'Live launcher: Invoke-X12ViewerOpenCms1500 opens owned CMS-1500 form' $cmsLaunchOk $cmsLaunchDetail

    $eobLaunchOk = $false
    $eobLaunchDetail = ''
    try {
        $ctx1.TabControl.SelectedTab = $ctx1.Tab835
        $ctx1.Grid835.ClearSelection()
        $ctx1.Grid835.Rows[0].Selected = $true
        $ctx1.State.SelectedClaim835 = $null
        Invoke-X12ViewerLoadSelectedClaim835 -Ctx $ctx1
        $beforeOwned = @($form1.OwnedForms).Count
        Invoke-X12ViewerOpenEob -Ctx $ctx1
        $ownedAfter = @($form1.OwnedForms)
        $eobForms = @($ownedAfter | Where-Object { $_.Text -match 'EOB|Remittance' })
        $eobLaunchOk = ($ownedAfter.Count -gt $beforeOwned -and $eobForms.Count -ge 1)
        $eobLaunchDetail = "OwnedForms=$($ownedAfter.Count), Title='$(if ($eobForms.Count -gt 0) { $eobForms[0].Text } else { 'NONE' })'"
    } catch {
        $eobLaunchOk = $false
        $eobLaunchDetail = "Exception: $($_.Exception.Message)"
    } finally {
        Close-OwnedFormsSafely -OwnerForm $form1
    }
    Assert-Check 'Live launcher: Invoke-X12ViewerOpenEob opens owned EOB form' $eobLaunchOk $eobLaunchDetail

    # 2.12 Cache Persistence across Close & Reopen
    $form1.Close()
    if (-not $form1.IsDisposed) { $form1.Dispose() }
    $form1 = $null

    $swReopen = [System.Diagnostics.Stopwatch]::StartNew()
    $form2 = New-X12ViewerForm -CacheRoot $tempCache
    $ctx2 = $form2.Tag
    $ctx2.State.Session = Restore-X12SessionFromCache -CacheRoot $tempCache
    Invoke-X12ViewerRefreshDropdowns -Ctx $ctx2
    Invoke-X12ViewerApplyFilters -Ctx $ctx2
    Invoke-X12ViewerRefreshDropdowns835 -Ctx $ctx2
    Invoke-X12ViewerApplyFilters835 -Ctx $ctx2
    $swReopen.Stop()

    $reopenOk = (
        $ctx2.State.Session.LoadedFiles.Count -eq 8 -and
        $ctx2.State.Session.Claims837P.Count -eq 448 -and
        $ctx2.Grid.RowCount -eq 448 -and
        $ctx2.State.Session.Checks835.Count -eq 13 -and
        $ctx2.State.Session.Claims835.Count -eq 2739 -and
        $ctx2.Grid835.RowCount -eq 2739
    )
    Assert-Check 'Cache persistence across Close & Reopen restores all 8 files, 448 837P, 13 checks, 2,739 835 claims' $reopenOk ("Files=$($ctx2.State.Session.LoadedFiles.Count), 837P=$($ctx2.Grid.RowCount), Checks=$($ctx2.State.Session.Checks835.Count), 835=$($ctx2.Grid835.RowCount) in {0} ms" -f $swReopen.ElapsedMilliseconds)
    $swSec2.Stop()

    $session = $ctx2.State.Session

    # ====================================================================
    # SECTION 3: MILESTONE 3 (CMS-1500 VIEW) DEEP CORPUS VERIFICATION
    # ====================================================================
    Write-Host "`n=== SECTION 3: Milestone 3 (CMS-1500 View) Deep Corpus Verification ===" -ForegroundColor Cyan
    $swSec3 = [System.Diagnostics.Stopwatch]::StartNew()

    # 3.1 Sweep Get-X12Cms1500PlainTextSummary across ALL 448 real 837P claims
    $swCmsSweep = [System.Diagnostics.Stopwatch]::StartNew()
    $cmsSummaryErrs    = [System.Collections.Generic.List[string]]::new()
    $freq1IcnLeaks     = [System.Collections.Generic.List[string]]::new()
    $blankNm101Claims  = [System.Collections.Generic.List[object]]::new()
    $nonOrigClaims     = [System.Collections.Generic.List[object]]::new()
    $maxLineClaim      = $null
    $maxLineDetail     = $null
    $maxLineCount      = 0
    $detailCache837    = @{}

    foreach ($clm in $session.Claims837P) {
        try {
            $segs    = Get-X12SessionSegments -Session $session -FileId $clm.FileId
            $fileIdx = $session.LoadedFiles[$clm.FileId]
            $det     = ConvertFrom-X12837PClaimDetail -ClaimSummary $clm -Segments $segs -Delimiters $fileIdx.Delimiters
            $txt     = Get-X12Cms1500PlainTextSummary -ClaimSummary $clm -ClaimDetail $det

            if ([string]::IsNullOrWhiteSpace($txt)) {
                $cmsSummaryErrs.Add("$($clm.Invoice): empty summary")
            }

            if ($clm.FrequencyCode -eq '1') {
                if ($txt -match 'Original Ref # \(ICN\)') {
                    $freq1IcnLeaks.Add("$($clm.Invoice): leaked ICN label in Box 22")
                }
                $rawIcnVal = [string](Get-SafeProp $det.Claim 'ICN' '')
                if (-not [string]::IsNullOrWhiteSpace($rawIcnVal) -and $txt -match [regex]::Escape($rawIcnVal)) {
                    $freq1IcnLeaks.Add("$($clm.Invoice): leaked raw ICN '$rawIcnVal'")
                }
            } else {
                $nonOrigClaims.Add([PSCustomObject]@{ Summary = $clm; Detail = $det })
            }

            $bw = @(Get-SafeProp $det 'BlankEntityWarnings' @())
            if ($bw.Count -gt 0) {
                $blankNm101Claims.Add([PSCustomObject]@{ Summary = $clm; Detail = $det; WarningCount = $bw.Count })
            }

            $lCnt = @(Get-SafeProp $det 'ServiceLines' @()).Count
            if ($lCnt -gt $maxLineCount) {
                $maxLineCount  = $lCnt
                $maxLineClaim  = $clm
                $maxLineDetail = $det
            }

            if ($clm.Invoice -in @('PCN00002674', 'PCN00002592', 'PCN00002374', 'PCN00002615')) {
                $detailCache837[$clm.Invoice] = [PSCustomObject]@{ Summary = $clm; Detail = $det }
            }
        } catch {
            $cmsSummaryErrs.Add("$($clm.Invoice): $($_.Exception.Message)")
        }
    }
    $swCmsSweep.Stop()

    Assert-Check 'CMS-1500 PlainTextSummary sweep across ALL 448 real 837P claims: 0 exceptions' ($cmsSummaryErrs.Count -eq 0) ("Errors=$($cmsSummaryErrs.Count), Total={0:N0} ms, MaxLines=$maxLineCount ($($maxLineClaim.Invoice)), BlankNM101Claims=$($blankNm101Claims.Count), NonOrigClaims=$($nonOrigClaims.Count)" -f $swCmsSweep.Elapsed.TotalMilliseconds)
    if ($cmsSummaryErrs.Count -gt 0) {
        $cmsSummaryErrs | Select-Object -First 5 | ForEach-Object { Write-Host "  ERROR: $_" -ForegroundColor Yellow }
    }
    Assert-Check 'CMS-1500 PlainTextSummary: ZERO Freq=1 claims output any ICN line/value' ($freq1IcnLeaks.Count -eq 0) "Leaks=$($freq1IcnLeaks.Count)"

    # 3.2 Paper-layout verification + real 7-line pagination (PCN00002615) + highest line count + synthetic 9-line pagination
    $p7Entry = $detailCache837['PCN00002615']
    Assert-Check 'Located real 7-line claim PCN00002615 in corpus' ($null -ne $p7Entry -and @($p7Entry.Detail.ServiceLines).Count -eq 7) $(if ($null -ne $p7Entry) { "Lines=$(@($p7Entry.Detail.ServiceLines).Count)" } else { 'NOT FOUND' })
    if ($null -ne $p7Entry) {
        $p7Form = $null
        try {
            $p7Form = New-X12Cms1500Form -ClaimSummary $p7Entry.Summary -ClaimDetail $p7Entry.Detail
            $p7Ctx  = $p7Form.Tag
            $p7Txt  = Get-AllControlText -Control $p7Form

            # Verify authentic paper-layout chrome: title, carrier block, Box 1 [X], 12-col 24A-24J table, Boxes 25-33 footer
            $hasTitle   = ($p7Txt -match 'HEALTH INSURANCE CLAIM FORM' -and $p7Txt -match 'NUCC.*02/12')
            $hasCarrier = ($p7Txt -match 'CARRIER / PAYER \(LOOP 2010BB\)' -and $p7Txt -match [regex]::Escape($p7Entry.Summary.PayerName))
            $hasBox1Chk = ($p7Txt -match '\[X\]\s+(MEDICARE|MEDICAID|TRICARE|CHAMPVA|GROUP HEALTH PLAN|FECA|OTHER)')
            $colHdrs24  = @($p7Ctx.LinesGrid.Columns | ForEach-Object { $_.HeaderText })
            $has12Cols  = ($colHdrs24.Count -eq 12) -and ($colHdrs24 -join ' ' -match '24A.*24B.*24C.*24D.*24E.*24F.*24G.*24H.*24I.*24J')
            $hasFooter  = ($p7Txt -match '25\. FEDERAL TAX' -and $p7Txt -match "26\. PATIENT'S ACCOUNT" -and $p7Txt -match '27\. ACCEPT ASSIGNMENT' -and $p7Txt -match '28\. TOTAL CHARGE' -and $p7Txt -match '29\. AMOUNT PAID' -and $p7Txt -match '31\. SIGNATURE' -and $p7Txt -match '32\. SERVICE FACILITY' -and $p7Txt -match '33\. BILLING PROVIDER')
            Assert-Check 'CMS-1500 Paper Layout: Title, Carrier Block, Box 1 [X], 12-col Box 24A-24J, Boxes 25-33 Footer' ($hasTitle -and $hasCarrier -and $hasBox1Chk -and $has12Cols -and $hasFooter) "Title=$hasTitle, Carrier=$hasCarrier, Box1[X]=$hasBox1Chk, 12Cols=$has12Cols($($colHdrs24.Count)), Footer25-33=$hasFooter"

            # Verify real 7-line 6-line overflow pagination (Page 1=6 -> Page 2=1 -> ShowAll=7)
            $r7P1 = $p7Ctx.LinesGrid.Rows.Count
            $r7L1 = $p7Ctx.PageInfoLabel.Text
            $p7Ctx.State.PageIndex = 1
            Invoke-X12Cms1500RenderLines -Ctx $p7Ctx
            $r7P2 = $p7Ctx.LinesGrid.Rows.Count
            $r7L2 = $p7Ctx.PageInfoLabel.Text
            $p7Ctx.State.ShowAllLines = $true
            Invoke-X12Cms1500RenderLines -Ctx $p7Ctx
            $r7All = $p7Ctx.LinesGrid.Rows.Count
            Assert-Check 'CMS-1500 Real 7-Line Overflow Pagination on PCN00002615 (P1=6 -> P2=1 -> ShowAll=7)' ($r7P1 -eq 6 -and $r7L1 -match 'Page 1 of 2' -and $r7P2 -eq 1 -and $r7L2 -match 'Page 2 of 2' -and $r7All -eq 7) "P1=$r7P1 ('$r7L1'), P2=$r7P2 ('$r7L2'), All=$r7All"
        } finally {
            if ($null -ne $p7Form -and -not $p7Form.IsDisposed) { $p7Form.Dispose() }
        }
    }

    $cmsMaxForm = $null
    try {
        $cmsMaxForm = New-X12Cms1500Form -ClaimSummary $maxLineClaim -ClaimDetail $maxLineDetail
        $mCtx = $cmsMaxForm.Tag
        $maxRealOk = ($mCtx.LinesGrid.Rows.Count -gt 0)
        $maxRealDetail = "Invoice=$($maxLineClaim.Invoice), ServiceLines=$maxLineCount, GridRows=$($mCtx.LinesGrid.Rows.Count)"
        if ($maxLineCount -gt 6) {
            $p1Rows = $mCtx.LinesGrid.Rows.Count
            $mCtx.State.PageIndex = 1
            Invoke-X12Cms1500RenderLines -Ctx $mCtx
            $p2Rows = $mCtx.LinesGrid.Rows.Count
            $mCtx.State.ShowAllLines = $true
            Invoke-X12Cms1500RenderLines -Ctx $mCtx
            $allRows = $mCtx.LinesGrid.Rows.Count
            $maxRealOk = ($p1Rows -eq 6 -and $p2Rows -eq [Math]::Min(6, $maxLineCount - 6) -and $allRows -eq $maxLineCount)
            $maxRealDetail += " | RealPagination: P1=$p1Rows, P2=$p2Rows, ShowAll=$allRows"
        }
        Assert-Check "CMS-1500 Form: Highest service-line real claim ($($maxLineClaim.Invoice), $maxLineCount lines)" $maxRealOk $maxRealDetail
    } finally {
        if ($null -ne $cmsMaxForm -and -not $cmsMaxForm.IsDisposed) { $cmsMaxForm.Dispose() }
    }

    # Synthetic 9-line claim pagination test (Page 1 = 6 rows -> Page 2 = 3 rows -> Show All = 9 rows)
    $syn9Form = $null
    try {
        $baseSum = $maxLineClaim
        $baseDet = $maxLineDetail
        $synLines = [System.Collections.Generic.List[object]]::new()
        $synTotal = [decimal]0
        for ($li = 1; $li -le 9; $li++) {
            $chgAmt = [decimal](100 + ($li * 10))
            $synTotal += $chgAmt
            $synLines.Add([ordered]@{
                LineNumber              = "$li"
                ServiceDate             = '01/15/2023'
                PlaceOfService          = '11'
                EmergencyIndicator      = ''
                ProcedureCode           = "9921$((($li - 1) % 5) + 1)"
                Modifiers               = @('25')
                ProcedureDescription    = "Synthetic Office Visit #$li"
                DiagnosisPointers       = @('1')
                ResolvedDiagnoses       = @('I10')
                ChargeAmount            = $chgAmt
                Units                   = [decimal]1
                UnitBasis               = 'UN'
                EpsdtIndicator          = ''
                FamilyPlanningIndicator = ''
                Notes                   = @()
                Adjudications           = @()
                LineControlNumber       = "LN-SYN-$li"
            })
        }
        $synClaimHash = [ordered]@{}
        foreach ($k in $baseDet.Claim.Keys) { $synClaimHash[$k] = $baseDet.Claim[$k] }
        $synClaimHash['Invoice']       = 'SYN-9LINE-001'
        $synClaimHash['TotalCharge']   = $synTotal
        $synClaimHash['FrequencyCode'] = '1'
        $synClaimHash['FrequencyLabel'] = 'Original'

        $synDet = [PSCustomObject]@{
            Claim               = $synClaimHash
            Subscriber          = (Get-SafeProp $baseDet 'Subscriber' $null)
            Payer               = (Get-SafeProp $baseDet 'Payer' $null)
            Patient             = (Get-SafeProp $baseDet 'Patient' $null)
            BillingProvider     = (Get-SafeProp $baseDet 'BillingProvider' $null)
            PayToProvider       = (Get-SafeProp $baseDet 'PayToProvider' $null)
            ClaimProviders      = (Get-SafeProp $baseDet 'ClaimProviders' $null)
            ServiceLines        = $synLines.ToArray()
            COB                 = @()
            BlankEntityWarnings = @()
            RawClaimSegments    = @(Get-SafeProp $baseDet 'RawClaimSegments' @())
            RawContextSegments  = @(Get-SafeProp $baseDet 'RawContextSegments' @())
        }
        $synSum = [PSCustomObject]@{
            Invoice                 = 'SYN-9LINE-001'
            FileName                = 'synthetic_9line.837'
            FilingOrder             = 'Primary'
            FrequencyCode           = '1'
            FrequencyLabel          = 'Original'
            ICN                     = ''
            DisplayICN              = ''
            TotalCharge             = $synTotal
            EarliestDos             = '01/15/2023'
            LatestDos               = '01/15/2023'
            PatientName             = $baseSum.PatientName
            MemberName              = $baseSum.MemberName
            MemberId                = $baseSum.MemberId
            PatientRelationshipCode = '18'
            PatientRelationship     = 'Self'
            PayerName               = $baseSum.PayerName
            PayerId                 = $baseSum.PayerId
            PlaceOfService          = '11'
            ClaimFilingIndicator    = 'CI'
        }

        $syn9Form = New-X12Cms1500Form -ClaimSummary $synSum -ClaimDetail $synDet
        $sCtx = $syn9Form.Tag
        $p1Count  = $sCtx.LinesGrid.Rows.Count
        $p1PrevEn = $sCtx.BtnPrevPage.Enabled
        $p1NextEn = $sCtx.BtnNextPage.Enabled
        $p1Lbl    = $sCtx.PageInfoLabel.Text

        $sCtx.State.PageIndex = 1
        Invoke-X12Cms1500RenderLines -Ctx $sCtx
        $p2Count  = $sCtx.LinesGrid.Rows.Count
        $p2PrevEn = $sCtx.BtnPrevPage.Enabled
        $p2NextEn = $sCtx.BtnNextPage.Enabled
        $p2Lbl    = $sCtx.PageInfoLabel.Text

        $sCtx.State.ShowAllLines = $true
        Invoke-X12Cms1500RenderLines -Ctx $sCtx
        $allCount = $sCtx.LinesGrid.Rows.Count
        $allLbl   = $sCtx.PageInfoLabel.Text

        $pagOk = (
            $p1Count -eq 6 -and (-not $p1PrevEn) -and $p1NextEn -and $p1Lbl -match 'Page 1 of 2' -and
            $p2Count -eq 3 -and $p2PrevEn -and (-not $p2NextEn) -and $p2Lbl -match 'Page 2 of 2' -and
            $allCount -eq 9 -and $allLbl -match 'Showing All 9 Lines'
        )
        Assert-Check 'CMS-1500 Synthetic 9-Line Overflow Pagination (P1=6 -> P2=3 -> ShowAll=9)' $pagOk "P1=$p1Count ('$p1Lbl'), P2=$p2Count ('$p2Lbl'), All=$allCount ('$allLbl')"
    } finally {
        if ($null -ne $syn9Form -and -not $syn9Form.IsDisposed) { $syn9Form.Dispose() }
    }

    # 3.3 Secondary COB claim PCN00002674
    $cobEntry = $detailCache837['PCN00002674']
    Assert-Check 'Located secondary COB claim PCN00002674' ($null -ne $cobEntry) $(if ($null -ne $cobEntry) { "COB=$($cobEntry.Detail.COB.Count)" } else { 'NOT FOUND' })
    if ($null -ne $cobEntry) {
        $cobForm = $null
        try {
            $cobForm = New-X12Cms1500Form -ClaimSummary $cobEntry.Summary -ClaimDetail $cobEntry.Detail
            Show-FormOffscreen -Form $cobForm
            $cCtx = $cobForm.Tag
            $cobPaperTxt = Get-AllControlText -Control $cobForm
            Assert-Check 'CMS-1500 PCN00002674: Box 11d checks [X] YES for COB plan' ($cobPaperTxt -match '11d\. IS THERE ANOTHER HEALTH BENEFIT PLAN' -and $cobPaperTxt -match '\[X\] YES\s+\[ \] NO') "HasBox11dYes=$($cobPaperTxt -match '\[X\] YES\s+\[ \] NO')"
            Assert-Check 'CMS-1500 PCN00002674: CobCard visible, CobExpanded=$false, CobBody hidden initially' ($cCtx.CobCard.Visible -eq $true -and $cCtx.State.CobExpanded -eq $false -and $cCtx.CobBody.Visible -eq $false) "CobCard.Visible=$($cCtx.CobCard.Visible), CobExpanded=$($cCtx.State.CobExpanded), CobBody.Visible=$($cCtx.CobBody.Visible)"

            Invoke-X12Cms1500ToggleCob -Ctx $cCtx
            $cobBodyText = Get-AllControlText -Control $cCtx.CobBody
            Assert-Check 'CMS-1500 PCN00002674: ToggleCob expands CobBody and displays $187.79' ($cCtx.State.CobExpanded -eq $true -and $cCtx.CobBody.Visible -eq $true -and $cobBodyText -match '187\.79') "CobBody.Visible=$($cCtx.CobBody.Visible), Has187.79=$($cobBodyText -match '187\.79')"

            Invoke-X12Cms1500ToggleRaw -Ctx $cCtx
            $rawClaimTxt = $cCtx.RawTextBox.Text
            $cCtx.State.RawMode = 'FullContext'
            Invoke-X12Cms1500RenderRawText -Ctx $cCtx
            $rawFullTxt = $cCtx.RawTextBox.Text
            Assert-Check 'CMS-1500 PCN00002674: ToggleRaw reveals CLM*PCN00002674 (ClaimOnly & FullContext)' ($cCtx.State.RawVisible -eq $true -and (-not $cCtx.SplitContent.Panel2Collapsed) -and $rawClaimTxt -match 'CLM\*PCN00002674' -and $rawFullTxt.Length -ge $rawClaimTxt.Length) "ClaimOnlyLen=$($rawClaimTxt.Length), FullContextLen=$($rawFullTxt.Length)"
        } finally {
            if ($null -ne $cobForm -and -not $cobForm.IsDisposed) { $cobForm.Dispose() }
        }
    }

    # 3.4 Non-COB claim -> CobCard.Visible -eq $false
    $nonCobClaim = $session.Claims837P | Where-Object { -not $_.HasCob } | Select-Object -First 1
    $nonCobForm = $null
    try {
        $segsNC = Get-X12SessionSegments -Session $session -FileId $nonCobClaim.FileId
        $detNC  = ConvertFrom-X12837PClaimDetail -ClaimSummary $nonCobClaim -Segments $segsNC -Delimiters $session.LoadedFiles[$nonCobClaim.FileId].Delimiters
        $nonCobForm = New-X12Cms1500Form -ClaimSummary $nonCobClaim -ClaimDetail $detNC
        Show-FormOffscreen -Form $nonCobForm
        $ncCtx = $nonCobForm.Tag
        Assert-Check "CMS-1500 Non-COB claim ($($nonCobClaim.Invoice)): CobCard.Visible = false" ($ncCtx.CobCard.Visible -eq $false) "CobCard.Visible=$($ncCtx.CobCard.Visible)"
    } finally {
        if ($null -ne $nonCobForm -and -not $nonCobForm.IsDisposed) { $nonCobForm.Dispose() }
    }

    # 3.5 Dependent Spouse claim PCN00002592
    $depEntry = $detailCache837['PCN00002592']
    if ($null -ne $depEntry) {
        $depForm = $null
        try {
            $depForm = New-X12Cms1500Form -ClaimSummary $depEntry.Summary -ClaimDetail $depEntry.Detail
            $depAllText = Get-AllControlText -Control $depForm
            Assert-Check 'CMS-1500 Dependent Spouse claim PCN00002592 renders Box 6 [X] Spouse cleanly' ($depAllText -match '\[X\] Spouse' -and $depAllText -match 'TESTLAST1268') "Patient=$($depEntry.Summary.PatientName), Rel=$($depEntry.Summary.PatientRelationship)"
        } finally {
            if ($null -ne $depForm -and -not $depForm.IsDisposed) { $depForm.Dispose() }
        }
    } else {
        Assert-Check 'Located Dependent Spouse claim PCN00002592' $false 'NOT FOUND'
    }

    # 3.6 Remarks + NDC claim PCN00002374
    $remEntry = $detailCache837['PCN00002374']
    if ($null -ne $remEntry) {
        $remForm = $null
        try {
            $remForm = New-X12Cms1500Form -ClaimSummary $remEntry.Summary -ClaimDetail $remEntry.Detail
            $rCtx = $remForm.Tag
            $remAllText = Get-AllControlText -Control $remForm
            $hasNdc = ($remAllText -match 'NDC')
            $remNotes = @(Get-SafeProp $remEntry.Detail.Claim 'Notes' @())
            $hasRem = ($remNotes.Count -gt 0 -and $remAllText -match [regex]::Escape(([string](Get-SafeProp $remNotes[0] 'Text' '')).Substring(0, [Math]::Min(12, ([string](Get-SafeProp $remNotes[0] 'Text' '')).Length))))
            Assert-Check 'CMS-1500 Remarks + NDC claim PCN00002374 renders remarks and NDC cleanly' ($hasNdc -and $hasRem) "HasNDC=$hasNdc, HasRemarks=$hasRem, Lines=$($rCtx.LinesGrid.Rows.Count)"
        } finally {
            if ($null -ne $remForm -and -not $remForm.IsDisposed) { $remForm.Dispose() }
        }
    } else {
        Assert-Check 'Located Remarks + NDC claim PCN00002374' $false 'NOT FOUND'
    }

    # 3.7 ALL Blank NM101 warning claims across the 3 files (expected 7)
    Assert-Check 'Found all 7 blank-NM101 warning claims across the 3 837P files' ($blankNm101Claims.Count -eq 7) "Found=$($blankNm101Claims.Count) ($((@($blankNm101Claims | ForEach-Object { $_.Summary.Invoice })) -join ', '))"
    $blankFormErrs = [System.Collections.Generic.List[string]]::new()
    foreach ($bc in $blankNm101Claims) {
        $bf = $null
        try {
            $bf = New-X12Cms1500Form -ClaimSummary $bc.Summary -ClaimDetail $bc.Detail
            $bCtx = $bf.Tag
            Invoke-X12Cms1500ToggleRaw -Ctx $bCtx
        } catch {
            $blankFormErrs.Add("$($bc.Summary.Invoice): $($_.Exception.Message)")
        } finally {
            if ($null -ne $bf -and -not $bf.IsDisposed) { $bf.Dispose() }
        }
    }
    Assert-Check "CMS-1500 Form instantiates cleanly on all $($blankNm101Claims.Count) blank-NM101 claims" ($blankFormErrs.Count -eq 0) "Errors=$($blankFormErrs.Count)"

    # 3.8 FrequencyCode != 1 corpus claims + Synthetic Freq=7 with ICN vs Freq=1 with ICN suppression
    $nonOrigErrs = 0
    foreach ($noc in $nonOrigClaims) {
        $nf = $null
        try {
            $nf = New-X12Cms1500Form -ClaimSummary $noc.Summary -ClaimDetail $noc.Detail
        } catch {
            $nonOrigErrs++
        } finally {
            if ($null -ne $nf -and -not $nf.IsDisposed) { $nf.Dispose() }
        }
    }
    Assert-Check "CMS-1500 Real Freq!=1 claims handled (corpus count=$($nonOrigClaims.Count))" ($nonOrigErrs -eq 0) "CorpusNonOrig=$($nonOrigClaims.Count), Errors=$nonOrigErrs"

    # Synthetic Freq=7 with ICN vs Freq=1 with ICN (adversarial suppression check)
    $f7Form = $null
    $f1Form = $null
    try {
        $testIcn = 'ICN9876543210'
        $f7ClaimHash = [ordered]@{}
        foreach ($k in $maxLineDetail.Claim.Keys) { $f7ClaimHash[$k] = $maxLineDetail.Claim[$k] }
        $f7ClaimHash['Invoice']        = 'SYN-FREQ7-001'
        $f7ClaimHash['FrequencyCode']  = '7'
        $f7ClaimHash['FrequencyLabel'] = 'Replacement of Prior Claim'
        $f7ClaimHash['ICN']            = $testIcn

        $f7Det = [PSCustomObject]@{
            Claim = $f7ClaimHash; Subscriber = (Get-SafeProp $maxLineDetail 'Subscriber' $null); Payer = (Get-SafeProp $maxLineDetail 'Payer' $null)
            Patient = (Get-SafeProp $maxLineDetail 'Patient' $null); BillingProvider = (Get-SafeProp $maxLineDetail 'BillingProvider' $null)
            PayToProvider = (Get-SafeProp $maxLineDetail 'PayToProvider' $null); ClaimProviders = (Get-SafeProp $maxLineDetail 'ClaimProviders' $null)
            ServiceLines = @(Get-SafeProp $maxLineDetail 'ServiceLines' @()); COB = @(); BlankEntityWarnings = @()
            RawClaimSegments = @(Get-SafeProp $maxLineDetail 'RawClaimSegments' @()); RawContextSegments = @(Get-SafeProp $maxLineDetail 'RawContextSegments' @())
        }
        $f7Sum = [PSCustomObject]@{
            Invoice = 'SYN-FREQ7-001'; FileName = 'synthetic_f7.837'; FilingOrder = 'Primary'
            FrequencyCode = '7'; FrequencyLabel = 'Replacement of Prior Claim'; ICN = $testIcn; DisplayICN = $testIcn
            TotalCharge = $maxLineClaim.TotalCharge; EarliestDos = $maxLineClaim.EarliestDos; LatestDos = $maxLineClaim.LatestDos
            PatientName = $maxLineClaim.PatientName; MemberName = $maxLineClaim.MemberName; MemberId = $maxLineClaim.MemberId
            PatientRelationshipCode = '18'; PatientRelationship = 'Self'; PayerName = $maxLineClaim.PayerName
            PayerId = $maxLineClaim.PayerId; PlaceOfService = '11'; ClaimFilingIndicator = 'CI'
        }

        $f7Form = New-X12Cms1500Form -ClaimSummary $f7Sum -ClaimDetail $f7Det
        $f7Box22 = $f7Form.Tag.Box22Label.Text
        $f7Txt   = Get-X12Cms1500PlainTextSummary -Ctx $f7Form.Tag
        Assert-Check 'CMS-1500 Synthetic Freq=7 displays ICN in Box 22 and PlainTextSummary' ($f7Box22 -match $testIcn -and $f7Txt -match $testIcn) "Box22='$f7Box22'"

        # Now clone exact same claim with FrequencyCode='1' while keeping ICN populated in raw claim object
        $f1ClaimHash = [ordered]@{}
        foreach ($k in $f7ClaimHash.Keys) { $f1ClaimHash[$k] = $f7ClaimHash[$k] }
        $f1ClaimHash['Invoice']        = 'SYN-FREQ1-001'
        $f1ClaimHash['FrequencyCode']  = '1'
        $f1ClaimHash['FrequencyLabel'] = 'Original'
        $f1ClaimHash['ICN']            = $testIcn

        $f1Det = [PSCustomObject]@{
            Claim = $f1ClaimHash; Subscriber = (Get-SafeProp $maxLineDetail 'Subscriber' $null); Payer = (Get-SafeProp $maxLineDetail 'Payer' $null)
            Patient = (Get-SafeProp $maxLineDetail 'Patient' $null); BillingProvider = (Get-SafeProp $maxLineDetail 'BillingProvider' $null)
            PayToProvider = (Get-SafeProp $maxLineDetail 'PayToProvider' $null); ClaimProviders = (Get-SafeProp $maxLineDetail 'ClaimProviders' $null)
            ServiceLines = @(Get-SafeProp $maxLineDetail 'ServiceLines' @()); COB = @(); BlankEntityWarnings = @()
            RawClaimSegments = @(Get-SafeProp $maxLineDetail 'RawClaimSegments' @()); RawContextSegments = @(Get-SafeProp $maxLineDetail 'RawContextSegments' @())
        }
        $f1Sum = [PSCustomObject]@{
            Invoice = 'SYN-FREQ1-001'; FileName = 'synthetic_f1.837'; FilingOrder = 'Primary'
            FrequencyCode = '1'; FrequencyLabel = 'Original'; ICN = $testIcn; DisplayICN = ''
            TotalCharge = $maxLineClaim.TotalCharge; EarliestDos = $maxLineClaim.EarliestDos; LatestDos = $maxLineClaim.LatestDos
            PatientName = $maxLineClaim.PatientName; MemberName = $maxLineClaim.MemberName; MemberId = $maxLineClaim.MemberId
            PatientRelationshipCode = '18'; PatientRelationship = 'Self'; PayerName = $maxLineClaim.PayerName
            PayerId = $maxLineClaim.PayerId; PlaceOfService = '11'; ClaimFilingIndicator = 'CI'
        }

        $f1Form = New-X12Cms1500Form -ClaimSummary $f1Sum -ClaimDetail $f1Det
        $f1Box22 = $f1Form.Tag.Box22Label.Text
        $f1Txt   = Get-X12Cms1500PlainTextSummary -Ctx $f1Form.Tag
        Assert-Check 'CMS-1500 Synthetic Freq=1 strictly suppresses ICN even when present in raw claim' ($f1Box22 -notmatch $testIcn -and $f1Txt -notmatch $testIcn) "Box22='$f1Box22'"
    } finally {
        if ($null -ne $f7Form -and -not $f7Form.IsDisposed) { $f7Form.Dispose() }
        if ($null -ne $f1Form -and -not $f1Form.IsDisposed) { $f1Form.Dispose() }
    }
    $swSec3.Stop()

    # ====================================================================
    # SECTION 4: MILESTONE 5 (EOB VIEW) DEEP CORPUS VERIFICATION
    # ====================================================================
    Write-Host "`n=== SECTION 4: Milestone 5 (EOB View) Deep Corpus Verification ===" -ForegroundColor Cyan
    $swSec4 = [System.Diagnostics.Stopwatch]::StartNew()

    # Build Check lookup map by FileId|CheckIndex
    $checkByKey = @{}
    foreach ($chk in $session.Checks835) {
        $checkByKey["$($chk.FileId)|$($chk.CheckIndex)"] = $chk
    }

    # Helper to test an EOB form thoroughly on a given claim
    function Test-EobFormClaim {
        param(
            [Parameter(Mandatory)]$ClaimSummary,
            [Parameter(Mandatory)][string]$Label,
            [switch]$AssertPlbHeightCap,
            [switch]$AssertHasLinkedWo,
            [switch]$AssertHasL6Interest,
            [switch]$AssertMissing1000B,
            [switch]$AssertNegativeCas
        )
        $eobForm = $null
        try {
            $segs    = Get-X12SessionSegments -Session $session -FileId $ClaimSummary.FileId
            $fileIdx = $session.LoadedFiles[$ClaimSummary.FileId]
            $chkSum  = $checkByKey["$($ClaimSummary.FileId)|$($ClaimSummary.CheckIndex)"]
            $det     = ConvertFrom-X12835ClaimDetail -ClaimSummary $ClaimSummary -Segments $segs -Delimiters $fileIdx.Delimiters
            $eobForm = New-X12EobForm -ClaimSummary $ClaimSummary -ClaimDetail $det -CheckSummary $chkSum
            Show-FormOffscreen -Form $eobForm
            $eCtx    = $eobForm.Tag

            $mathOk     = ($eCtx.MathBadge.Text -match 'BALANCED')
            $chkMathOk  = ($eCtx.CheckMathBadge.Text -match 'BALANCED')
            $linkedCnt  = @(Get-SafeProp $det 'LinkedPlbAdjustments' @()).Count
            $plbCardOk  = ($eCtx.PlbCard.Visible -eq ($linkedCnt -gt 0))
            $plbInitOk  = ($eCtx.State.PlbExpanded -eq $false -and $eCtx.PlbBody.Visible -eq $false)

            if ($linkedCnt -gt 0) {
                Invoke-X12EobTogglePlb -Ctx $eCtx
                $plbExpOk = ($eCtx.State.PlbExpanded -eq $true -and $eCtx.PlbBody.Visible -eq $true -and $eCtx.PlbGrid.Rows.Count -eq $linkedCnt)
            } else {
                $plbExpOk = ($eCtx.PlbGrid.Rows.Count -eq 0)
            }
            $plbGridH   = $eCtx.PlbGrid.Height

            Invoke-X12EobToggleRaw -Ctx $eCtx
            $rawOk      = ($eCtx.State.RawVisible -eq $true -and (-not $eCtx.SplitContent.Panel2Collapsed) -and $eCtx.RawTextBox.Text -match 'CLP\*')
            $eCtx.State.RawMode = 'FullContext'
            Invoke-X12EobRenderRawText -Ctx $eCtx
            $rawFullOk  = ($eCtx.RawTextBox.Text -match 'BPR\*')

            $plainTxt   = Get-X12EobPlainTextSummary -Ctx $eCtx
            $plainOk    = (-not [string]::IsNullOrWhiteSpace($plainTxt) -and $plainTxt -match [regex]::Escape($ClaimSummary.Invoice))

            $extraOk = $true
            $extraNotes = [System.Collections.Generic.List[string]]::new()
            if ($AssertPlbHeightCap) {
                $capOk = ($plbGridH -le 280 -and $eCtx.PlbGrid.Rows.Count -eq $linkedCnt -and $eCtx.PlbGrid.Rows.Count -lt 10)
                $extraOk = $extraOk -and $capOk
                $extraNotes.Add("LinkedPlbRows=$($eCtx.PlbGrid.Rows.Count) (NOT 346), PlbGridH=${plbGridH}px(<=280)")
            }
            if ($AssertHasLinkedWo) {
                $hasWo = (@($det.LinkedPlbAdjustments | Where-Object { $_['ReasonCode'] -eq 'WO' }).Count -ge 1)
                $extraOk = $extraOk -and $hasWo
                $extraNotes.Add("LinkedWO=$hasWo")
            }
            if ($AssertHasL6Interest) {
                $hasL6InCheck = (@($det.CheckPlbAdjustments | Where-Object { $_['ReasonCode'] -eq 'L6' }).Count -ge 1)
                $hiddenInEob  = (-not $eCtx.PlbCard.Visible)
                $extraOk = $extraOk -and $hasL6InCheck -and $hiddenInEob
                $extraNotes.Add("HasL6OnCheck=$hasL6InCheck, HiddenInSingleClaimEob=$hiddenInEob")
            }
            if ($AssertMissing1000B) {
                $allTxt = Get-AllControlText -Control $eobForm
                $missOk = ($allTxt -match 'Not specified in remittance header')
                $extraOk = $extraOk -and $missOk
                $extraNotes.Add("Missing1000BHandled=$missOk")
            }
            if ($AssertNegativeCas) {
                $hasNegCas = $false
                foreach ($sl in @($det.ServiceLines)) {
                    foreach ($ca in @(Get-SafeProp $sl 'Adjustments' @())) {
                        if ([decimal](Get-SafeProp $ca 'Amount' 0) -lt [decimal]0) { $hasNegCas = $true }
                    }
                }
                foreach ($ca in @(Get-SafeProp $det.Claim 'Adjustments' @())) {
                    if ([decimal](Get-SafeProp $ca 'Amount' 0) -lt [decimal]0) { $hasNegCas = $true }
                }
                $extraOk = $extraOk -and $hasNegCas
                $extraNotes.Add("NegCAS=$hasNegCas")
            }

            $allOk = ($mathOk -and $chkMathOk -and $plbCardOk -and $plbInitOk -and $plbExpOk -and $rawOk -and $rawFullOk -and $plainOk -and $extraOk)
            $detailMsg = "Inv=$($ClaimSummary.Invoice), Math='$($eCtx.MathBadge.Text)', ChkMath='$($eCtx.CheckMathBadge.Text)', LinkedPLB=$linkedCnt, PlbCardVis=$($eCtx.PlbCard.Visible), Raw=$rawOk/$rawFullOk$(if ($extraNotes.Count -gt 0) { ', ' + ($extraNotes -join ', ') })"
            Assert-Check $Label $allOk $detailMsg
        } catch {
            Assert-Check $Label $false ("EXCEPTION on $($ClaimSummary.Invoice): $($_.Exception.Message) | $($_.InvocationInfo.PositionMessage)")
        } finally {
            if ($null -ne $eobForm -and -not $eobForm.IsDisposed) { $eobForm.Dispose() }
        }
    }

    # 4.1 Test at least 2 representative claims from EVERY ONE of the 13 ST/SE checks (or 1 if check only has 1 claim)
    $swRepEob = [System.Diagnostics.Stopwatch]::StartNew()
    $repTestedCount = 0
    $repCheckCount  = 0
    $sortedChecks   = @($session.Checks835 | Sort-Object FileName, CheckIndex)
    foreach ($chk in $sortedChecks) {
        $repCheckCount++
        $chkClaims = @($session.Claims835 | Where-Object { $_.FileId -eq $chk.FileId -and $_.CheckIndex -eq $chk.CheckIndex })
        $picks = [System.Collections.Generic.List[object]]::new()
        if ($chkClaims.Count -ge 1) { $picks.Add($chkClaims[0]) }
        if ($chkClaims.Count -ge 2) { $picks.Add($chkClaims[$chkClaims.Count - 1]) }

        $pickIdx = 0
        foreach ($pk in $picks) {
            $pickIdx++
            $repTestedCount++
            $lbl = "EOB Check #$repCheckCount/13 ($($chk.FileName) ST#$($chk.CheckIndex) $($chk.TraceNumber)) Rep $pickIdx/$($picks.Count)"
            Test-EobFormClaim -ClaimSummary $pk -Label $lbl
        }
    }
    $swRepEob.Stop()
    Assert-Check "EOB Representative Check Coverage: all 13/13 checks tested ($repTestedCount claims: 10 multi-claim x2 + 3 single-claim x1)" ($repCheckCount -eq 13 -and $repTestedCount -eq 23) ("Elapsed={0:N0} ms" -f $swRepEob.Elapsed.TotalMilliseconds)

    # 4.2 Specific named edge-case EOB claims
    # 4.2a test1 missing 1000B + '>' sep
    $ecTest1 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test_DEID.txt' } | Select-Object -First 1
    Test-EobFormClaim -ClaimSummary $ecTest1 -Label 'EOB Edge Case: test1 missing 1000B Payee + > separator' -AssertMissing1000B

    # 4.2b test2 ST#1 reversal with claim-linked WO ONLY (NOT all 346 check-wide PLBs!)
    $ecTest2St1 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test2_DEID.835' -and $_.CheckIndex -eq 1 -and $_.HasLinkedPlb -and $_.ClaimStatusCode -eq '22' } | Select-Object -First 1
    Test-EobFormClaim -ClaimSummary $ecTest2St1 -Label 'EOB Edge Case: test2 ST#1 reversal shows ONLY claim-linked WO (NOT 346)' -AssertPlbHeightCap -AssertHasLinkedWo

    # 4.2c test2 ST#2 ACH with unlinked L6 interest (hidden in single-claim EOB, visible in Check View!)
    $ecTest2St2 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test2_DEID.835' -and $_.CheckIndex -eq 2 } | Select-Object -First 1
    Test-EobFormClaim -ClaimSummary $ecTest2St2 -Label 'EOB Edge Case: test2 ST#2 ACH unlinked L6 PLB hidden in EOB' -AssertHasL6Interest

    # 4.2c2 Synthetic claim-level REF-linked PLB matching verification (Tier 1 & Tier 2)
    $synRefPath = Join-Path $tempCache 'syn_ref_plb.835'
    $syn835Raw = @(
        'ISA*00*          *00*          *ZZ*SENDER         *ZZ*RECEIVER       *250115*1200*^*00501*000000999*0*P*:~'
        'GS*HP*SENDER*RECEIVER*20250115*1200*999*X*005010X221A1~'
        'ST*835*0001*005010X221A1~'
        'BPR*I*75.00*C*ACH*CCP*01*999999999*DA*123456*1999999999**01*888888888*DA*654321*20250115~'
        'TRN*1*CHKREF999*1999999999~'
        'N1*PR*TEST PAYER~'
        'N1*PE*TEST CLINIC*XX*1234567890~'
        'LX*1~'
        'CLP*INV-REF-100*1*100.00*100.00*0.00*CI*ICN-REF-777*11*1~'
        'NM1*QC*1*DOE*JANE****MI*MEM12345~'
        'REF*1L*EXTREF-554433~'
        'SVC*HC:99213*100.00*100.00**1~'
        'DTM*472*20250110~'
        'PLB*1234567890*20251231*WO:EXTREF-554433*25.00*L6:UNRELATED-999*0.00~'
        'SE*13*0001~'
        'GE*1*999~'
        'IEA*1*000000999~'
    ) -join "`r`n"
    [System.IO.File]::WriteAllText($synRefPath, $syn835Raw)
    $synX12 = Read-X12File -Path $synRefPath
    $synIdx = ConvertFrom-X12835Index -X12File $synX12
    $synClm = $synIdx.Claims[0]
    $synDet = ConvertFrom-X12835ClaimDetail -ClaimSummary $synClm -Segments $synX12.Segments -Delimiters $synX12.Delimiters
    $synLinked = @(Get-SafeProp $synDet 'LinkedPlbAdjustments' @())
    $synRefOk = ($synClm.HasLinkedPlb -eq $true -and $synLinked.Count -eq 1 -and $synLinked[0]['ReferenceId'] -eq 'EXTREF-554433' -and $synLinked[0]['MatchedBy'] -eq 'REF*1L')
    Assert-Check 'Synthetic claim-level REF-linked PLB matches via REF*1L and excludes unrelated PLB' $synRefOk ("HasLinkedPlb=$($synClm.HasLinkedPlb), LinkedCount=$($synLinked.Count), MatchedBy=$(if ($synLinked.Count -gt 0) { $synLinked[0]['MatchedBy'] } else { 'NONE' })")

    # 4.2d test3 AMT*B6 + NM1*74 + zero-pay denial
    $ecTest3B6 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test3_DEID.835' -and $_.HasExplicitAllowed } | Select-Object -First 1
    Test-EobFormClaim -ClaimSummary $ecTest3B6 -Label 'EOB Edge Case: test3 AMT*B6 + NM1*74'
    $ecTest3Zero = $session.Claims835 | Where-Object { $_.FileName -eq '835_test3_DEID.835' -and [decimal]$_.TotalPaid -eq [decimal]0 } | Select-Object -First 1
    if ($null -ne $ecTest3Zero) {
        Test-EobFormClaim -ClaimSummary $ecTest3Zero -Label 'EOB Edge Case: test3 zero-pay denial'
    } else {
        # Fallback: find any zero-pay claim in test3 or corpus
        $ecAnyZero = $session.Claims835 | Where-Object { $_.ClaimStatusCode -eq '4' -or ([decimal]$_.TotalPaid -eq [decimal]0 -and [decimal]$_.TotalCharge -gt [decimal]0) } | Select-Object -First 1
        Test-EobFormClaim -ClaimSummary $ecAnyZero -Label 'EOB Edge Case: zero-pay denial claim'
    }

    # 4.2e test4 shifted NM1
    $ecTest4 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test4_DEID.835' } | Select-Object -First 1
    Test-EobFormClaim -ClaimSummary $ecTest4 -Label 'EOB Edge Case: test4 shifted NM1*QC/NM1*82 + CARC 8000'

    # 4.2f test5 NM110 + overpayment negative CAS PCN00001975 (Paid $250.28 > Billed $240.00, CAS*OA*23*-10.28)
    $ecTest5 = $session.Claims835 | Where-Object { $_.FileName -eq '835_test5_DEID.835' -and $_.Invoice -eq 'PCN00001975' -and [decimal]$_.TotalPaid -gt [decimal]$_.TotalCharge } | Select-Object -First 1
    Assert-Check 'Located test5 overpayment negative CAS claim PCN00001975' ($null -ne $ecTest5) $(if ($null -ne $ecTest5) { "Paid=$($ecTest5.TotalPaid), Billed=$($ecTest5.TotalCharge)" } else { 'NOT FOUND' })
    if ($null -ne $ecTest5) {
        Test-EobFormClaim -ClaimSummary $ecTest5 -Label 'EOB Edge Case: test5 NM110 + overpayment negative CAS PCN00001975' -AssertNegativeCas
    }

    # 4.3 Sweep ConvertFrom-X12835ClaimDetail + Get-X12EobPlainTextSummary across 130+ sampled real 835 claims spanning all 5 files
    $swEobSweep = [System.Diagnostics.Stopwatch]::StartNew()
    $sampled835 = [System.Collections.Generic.List[object]]::new()
    $byFile835  = $session.Claims835 | Group-Object FileName
    foreach ($grp in $byFile835) {
        $items = @($grp.Group)
        $targetTake = [Math]::Min($items.Count, 30)
        $step = if ($targetTake -gt 0) { [Math]::Max(1, [int][Math]::Floor($items.Count / $targetTake)) } else { 1 }
        $taken = 0
        for ($idx = 0; $idx -lt $items.Count -and $taken -lt $targetTake; $idx += $step) {
            $sampled835.Add($items[$idx])
            $taken++
        }
    }

    $eobSweepErrs = [System.Collections.Generic.List[string]]::new()
    foreach ($clm835 in $sampled835) {
        try {
            $segs    = Get-X12SessionSegments -Session $session -FileId $clm835.FileId
            $fileIdx = $session.LoadedFiles[$clm835.FileId]
            $chkSum  = $checkByKey["$($clm835.FileId)|$($clm835.CheckIndex)"]
            $det     = ConvertFrom-X12835ClaimDetail -ClaimSummary $clm835 -Segments $segs -Delimiters $fileIdx.Delimiters
            $txt     = Get-X12EobPlainTextSummary -ClaimSummary $clm835 -ClaimDetail $det -CheckSummary $chkSum
            if ([string]::IsNullOrWhiteSpace($txt)) {
                $eobSweepErrs.Add("$($clm835.FileName)/$($clm835.Invoice): empty EOB plain-text summary")
            }
        } catch {
            $eobSweepErrs.Add("$($clm835.FileName)/$($clm835.Invoice): $($_.Exception.Message)")
        }
    }
    $swEobSweep.Stop()
    $avgEobMs = [Math]::Round($swEobSweep.Elapsed.TotalMilliseconds / [Math]::Max(1, $sampled835.Count), 2)
    Assert-Check "EOB Tier 2 + PlainTextSummary sweep across $($sampled835.Count) sampled claims spanning all 5 files" ($sampled835.Count -ge 100 -and $eobSweepErrs.Count -eq 0) ("Sampled=$($sampled835.Count), Errors=$($eobSweepErrs.Count), Total={0:N0} ms ({1} ms/claim)" -f $swEobSweep.Elapsed.TotalMilliseconds, $avgEobMs)
    if ($eobSweepErrs.Count -gt 0) {
        $eobSweepErrs | Select-Object -First 5 | ForEach-Object { Write-Host "  ERROR: $_" -ForegroundColor Yellow }
    }
    $swSec4.Stop()

} finally {
    Close-OwnedFormsSafely -OwnerForm $form1
    Close-OwnedFormsSafely -OwnerForm $form2
    if ($null -ne $form1 -and -not $form1.IsDisposed) { $form1.Dispose() }
    if ($null -ne $form2 -and -not $form2.IsDisposed) { $form2.Dispose() }
    if (Test-Path -LiteralPath $tempCache) {
        Remove-Item -LiteralPath $tempCache -Recurse -Force -ErrorAction SilentlyContinue
    }
}

$swTotal.Stop()
Write-Host "`n========================================================================" -ForegroundColor Cyan
Write-Host (" MILESTONES 1-5 QA AUDIT SUMMARY: {0} PASSED, {1} FAILED ({2:N2} s)" -f $script:Passed, $script:Failed, $swTotal.Elapsed.TotalSeconds) -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
Write-Host '========================================================================' -ForegroundColor Cyan

if ($script:Failed -gt 0) {
    Write-Host "`nFailed Assertions:" -ForegroundColor Red
    foreach ($f in $script:Failures) {
        Write-Host "  - $f" -ForegroundColor Red
    }
    exit 1
}
