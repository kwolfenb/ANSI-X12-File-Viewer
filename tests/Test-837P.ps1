#Requires -Version 5.1
<#
.SYNOPSIS
    Console smoke-test and benchmark runner for the two-tier 837P parser and local compressed cache.
.EXAMPLE
    .\Test-837P.ps1 -Path ".\test-files\deid\837P_G_test3_DEID.txt"
.EXAMPLE
    .\Test-837P.ps1 -Path ".\test-files\deid\837P*" -SearchInvoice "PCN00002299" -InspectFirstMatch
.EXAMPLE
    .\Test-837P.ps1 -Path ".\test-files\deid\837P_G_test_DEID.clm" -ExportCsv ".\test-output.csv"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string[]]$Path,

    [string]$CacheRoot = '',

    [switch]$ClearCacheFirst,

    [string]$SearchQuery = '',
    [string]$SearchInvoice = '',
    [string]$SearchName = '',
    [switch]$InspectFirstMatch,

    [int]$SampleRows = 10,

    [string]$ExportCsv = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Resolve repo root directory safely (script lives in tests\)
$scriptRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).ProviderPath }
. (Join-Path $scriptRoot 'src\X12.Core.ps1')
. (Join-Path $scriptRoot 'src\X12.Cache.ps1')
. (Join-Path $scriptRoot 'src\X12.837P.ps1')

if ([string]::IsNullOrWhiteSpace($CacheRoot)) {
    $CacheRoot = Get-X12DefaultCacheRoot
}
if ($ClearCacheFirst) {
    Clear-X12Cache -CacheRoot $CacheRoot
}

# Expand file paths (supports wildcards or folders)
$targetFiles = [System.Collections.Generic.List[string]]::new()
foreach ($p in $Path) {
    $resolvedItems = Get-Item -Path $p -ErrorAction Stop
    foreach ($item in $resolvedItems) {
        if ($item.PSIsContainer) {
            Get-ChildItem -LiteralPath $item.FullName -File | ForEach-Object { $targetFiles.Add($_.FullName) }
        } else {
            $targetFiles.Add($item.FullName)
        }
    }
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " 837P Two-Tier Parser & Local Cache Smoke Test" -ForegroundColor Cyan
Write-Host " Files queued : $($targetFiles.Count)" -ForegroundColor Cyan
Write-Host " Cache root   : $CacheRoot" -ForegroundColor DarkCyan
Write-Host "============================================================" -ForegroundColor Cyan

$totalOrigBytes = 0L
$totalCompBytes = 0L
$allClaims = [System.Collections.Generic.List[object]]::new()

foreach ($filePath in $targetFiles) {
    Write-Host ""
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray
    $swRead = [System.Diagnostics.Stopwatch]::StartNew()
    $x12 = Read-X12File -Path $filePath
    $swRead.Stop()

    $swParse = [System.Diagnostics.Stopwatch]::StartNew()
    $indexed = ConvertFrom-X12837PIndex -X12File $x12
    $swParse.Stop()

    $swCache = [System.Diagnostics.Stopwatch]::StartNew()
    $cacheEntry = Save-X12ParsedFileToCache -IndexedResult $indexed -Segments $x12.Segments -CacheRoot $CacheRoot
    $swCache.Stop()

    $totalOrigBytes += $x12.FileSize
    $totalCompBytes += $cacheEntry.CompressedBytes
    $pctSaved = if ($x12.FileSize -gt 0) { [Math]::Round((1.0 - ($cacheEntry.CompressedBytes / [double]$x12.FileSize)) * 100, 1) } else { 0 }

    $envCheck = $indexed.EnvelopeCheck
    Write-Host ("File            : {0} ({1:N0} bytes)" -f $indexed.FileName, $x12.FileSize) -ForegroundColor White
    Write-Host ("Type / Guide    : {0} ({1}) | Delims: elem='{2}' comp='{3}' rep='{4}' term='{5}'" -f `
        $indexed.FileType, $indexed.FileTypeInfo.ImplementationGuide, `
        $indexed.Delimiters.ElementSeparator, $indexed.Delimiters.ComponentSeparator, `
        $indexed.Delimiters.RepetitionSeparator, $indexed.Delimiters.SegmentTerminator)
    Write-Host ("Envelope check  : Valid={0} | ISA={1}, GS={2}, ST={3}, Segments={4:N0}" -f `
        $envCheck.IsValid, $envCheck.InterchangeCount, $envCheck.GroupCount, $envCheck.TransactionCount, $envCheck.SegmentCount)
    Write-Host ("Counts          : Claims={0:N0} | Service Lines={1:N0} | Total Charges={2:C2}" -f `
        $indexed.ClaimCount, $indexed.LineCount, $indexed.TotalCharges) -ForegroundColor Green
    Write-Host ("Timing          : Read={0} ms | Tier1 Index={1} ms | GZip Cache={2} ms" -f `
        $swRead.ElapsedMilliseconds, $swParse.ElapsedMilliseconds, $swCache.ElapsedMilliseconds)
    Write-Host ("Cache size      : {0:N0} bytes (index={1:N0}, segs={2:N0}) -> {3}% smaller than raw EDI" -f `
        $cacheEntry.CompressedBytes, $cacheEntry.CompressedIndexBytes, $cacheEntry.CompressedSegBytes, $pctSaved) -ForegroundColor Yellow

    # Breakdowns
    $payerGroups = $indexed.Claims | Group-Object PayerName | Sort-Object Count -Descending | Select-Object -First 5
    Write-Host "Top Payers      : $(($payerGroups | ForEach-Object { "$($_.Name) ($($_.Count))" }) -join '; ')"

    $freqGroups = $indexed.Claims | Group-Object { "$($_.FrequencyCode) ($($_.FrequencyLabel))" } | Sort-Object Name
    Write-Host "Frequency Codes : $(($freqGroups | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ', ')"

    $relGroups = $indexed.Claims | Group-Object { "$($_.PatientRelationshipCode) ($($_.PatientRelationship))" } | Sort-Object Count -Descending
    Write-Host "Relationships   : $(($relGroups | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ', ')"

    $filingGroups = $indexed.Claims | Group-Object { "$($_.FilingOrderCode) ($($_.FilingOrder))" } | Sort-Object Count -Descending
    Write-Host "Filing Order    : $(($filingGroups | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ', ')"

    $cobCount = @($indexed.Claims | Where-Object { $_.HasCob }).Count
    $secCount = @($indexed.Claims | Where-Object { $_.IsSecondaryOrHigher }).Count
    $remCount = @($indexed.Claims | Where-Object { $_.HasRemarks }).Count
    $icnDisp  = @($indexed.Claims | Where-Object { -not [string]::IsNullOrWhiteSpace($_.DisplayICN) }).Count
    Write-Host ("Flags           : HasCOB={0} | Secondary+={1} | HasRemarks={2} | DisplayICN(freq!=1)={3}" -f $cobCount, $secCount, $remCount, $icnDisp)

    if ($indexed.Warnings.Count -gt 0) {
        Write-Host "Warnings ($($indexed.Warnings.Count)):" -ForegroundColor Yellow
        foreach ($w in $indexed.Warnings) {
            Write-Host "  ! $w" -ForegroundColor Yellow
        }
    }

    foreach ($c in $indexed.Claims) { $allClaims.Add($c) }
}

# Verify full session restore from local compressed cache (simulates closing & reopening the app)
Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " Session Restore From Local Cache (Close/Reopen Simulation)" -ForegroundColor Cyan
$swRestore = [System.Diagnostics.Stopwatch]::StartNew()
$session = Restore-X12SessionFromCache -CacheRoot $CacheRoot
$swRestore.Stop()

$overallPct = if ($totalOrigBytes -gt 0) { [Math]::Round((1.0 - ($totalCompBytes / [double]$totalOrigBytes)) * 100, 1) } else { 0 }
Write-Host ("Restored        : {0} file(s), {1:N0} total claims in {2} ms" -f `
    $session.LoadedFiles.Count, $session.Claims.Count, $swRestore.ElapsedMilliseconds) -ForegroundColor Green
Write-Host ("Batch Footprint : Raw={0:N0} bytes -> Cached={1:N0} bytes ({2}% reduction)" -f `
    $totalOrigBytes, $totalCompBytes, $overallPct) -ForegroundColor Yellow

# Search test
if ($SearchQuery -or $SearchInvoice -or $SearchName) {
    $swSearch = [System.Diagnostics.Stopwatch]::StartNew()
    $matches = @(Search-X12SessionClaims -Session $session -Query $SearchQuery -Invoice $SearchInvoice -PatientOrMember $SearchName)
    $swSearch.Stop()
    Write-Host ""
    Write-Host ("Search Results  : {0} match(es) in {1:N2} ms" -f $matches.Count, $swSearch.Elapsed.TotalMilliseconds) -ForegroundColor Cyan
    $matches | Select-Object -First $SampleRows `
        FileName, Invoice, PatientName, MemberName, PatientRelationship, FilingOrder, EarliestDos, ServiceLineCount, TotalCharge, DisplayICN, HasCob, HasRemarks |
        Format-Table -AutoSize

    if ($InspectFirstMatch -and $matches.Count -gt 0) {
        $target = $matches[0]
        $swDetail = [System.Diagnostics.Stopwatch]::StartNew()
        $segs = Get-X12SessionSegments -Session $session -FileId $target.FileId
        $fileIdx = $session.LoadedFiles[$target.FileId]
        $detail = ConvertFrom-X12837PClaimDetail -ClaimSummary $target -Segments $segs -Delimiters $fileIdx.Delimiters
        $swDetail.Stop()

        Write-Host ("Tier 2 On-Demand Extraction for Invoice '{0}' completed in {1:N2} ms:" -f $target.Invoice, $swDetail.Elapsed.TotalMilliseconds) -ForegroundColor Green
        Write-Host "  Payer           : $($detail.Payer.FormattedName) (ID: $($detail.Payer.Id))"
        Write-Host "  Billing Prov    : $($detail.BillingProvider.FormattedName) (NPI: $($detail.BillingProvider.Id))"
        Write-Host "  Subscriber      : $($detail.Subscriber.FormattedName) (Member ID: $($detail.Subscriber.Id))"
        if ($detail.PSObject.Properties['Patient']) {
            Write-Host "  Patient         : $($detail.Patient.FormattedName) (Rel: $($detail.Patient.PAT.RelationshipLabel))"
        }
        $dxStr = if ($detail.Claim.Contains('Diagnoses')) { ($detail.Claim['Diagnoses'] | ForEach-Object { "$($_.Pointer):$($_.FormattedCode)" }) -join ', ' } else { '(none)' }
        Write-Host "  Diagnoses       : $dxStr"
        if ($detail.Claim.Contains('Notes')) {
            Write-Host "  Claim Remarks   : $(($detail.Claim['Notes'] | ForEach-Object { $_.Text }) -join ' | ')"
        }
        if ($detail.PSObject.Properties['COB']) {
            Write-Host "  COB Payers ($($detail.COB.Count)):"
            foreach ($cob in $detail.COB) {
                $opName = if ($cob.Contains('OtherPayer')) { $cob['OtherPayer']['FormattedName'] } else { '(unknown)' }
                $opPaid = if ($cob.Contains('PayerPaidAmount')) { "{0:C2}" -f $cob['PayerPaidAmount'] } else { 'N/A' }
                Write-Host "    - [$($cob['SBR']['PayerSequenceLabel'])] $opName | Paid=$opPaid"
            }
        }
        Write-Host "  Service Lines ($($detail.ServiceLines.Count)):"
        foreach ($sl in $detail.ServiceLines) {
            $mods = if ($sl.Contains('Modifiers')) { ':' + ($sl['Modifiers'] -join ':') } else { '' }
            $ndc  = if ($sl.Contains('Drug') -and $sl['Drug'].Contains('NdcCode')) { " | NDC=$($sl['Drug']['NdcCode'])" } else { '' }
            $dxP  = if ($sl.Contains('ResolvedDiagnoses')) { $sl['ResolvedDiagnoses'] -join ',' } else { '' }
            Write-Host ("    #{0} | DOS={1} | {2}{3} | Chg={4:C2} | Units={5} | Dx=[{6}]{7}" -f `
                $sl['LineNumber'], $sl['ServiceDate'], $sl['ProcedureCode'], $mods, $sl['ChargeAmount'], $sl['Units'], $dxP, $ndc)
        }
        Write-Host "  Raw Claim Segs  : $($detail.RawClaimSegments.Count) segments (Context total: $($detail.RawContextSegments.Count))"
    }
} else {
    Write-Host ""
    Write-Host "Sample Claims (first $SampleRows):" -ForegroundColor Cyan
    $allClaims | Select-Object -First $SampleRows `
        FileName, Invoice, PatientName, MemberName, PatientRelationship, EarliestDos, ServiceLineCount, TotalCharge, FrequencyCode, DisplayICN, HasCob, HasRemarks |
        Format-Table -AutoSize
}

if ($ExportCsv) {
    $allClaims | Select-Object `
        FileName, Invoice, PatientName, MemberName, MemberId, PatientRelationship, `
        PayerName, FilingOrder, BillingProviderName, RenderingProviderName, `
        EarliestDos, LatestDos, ServiceLineCount, TotalCharge, FrequencyCode, DisplayICN, HasCob, HasRemarks, RemarksPreview |
        Export-Csv -LiteralPath $ExportCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Exported CSV to $ExportCsv" -ForegroundColor Green
}
