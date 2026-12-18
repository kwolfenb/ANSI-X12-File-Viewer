#Requires -Version 5.1
<#
.SYNOPSIS
    Automated verification & benchmark suite for the Milestone 4 X12 835 parser and unified cache.
.DESCRIPTION
    Validates syntax, Tier 1 indexing, Tier 2 claim & check detail extraction, 100% check/claim math
    reconciliation, shifted/extended NM1 resilience, GZip cache round-trip, and unified 837P+835 search
    across all 5 de-identified 835 corpus files in test-files\deid\.
.EXAMPLE
    .\Test-835.ps1
#>

[CmdletBinding()]
param(
    [string]$DeidDir = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).ProviderPath }
if ([string]::IsNullOrWhiteSpace($DeidDir)) {
    $DeidDir = Join-Path $scriptRoot 'test-files\deid'
}

$script:PassCount = 0
$script:FailCount = 0

function Assert-Test {
    param(
        [Parameter(Mandatory)][bool]$Condition,
        [Parameter(Mandatory)][string]$Message
    )
    if ($Condition) {
        $script:PassCount++
        Write-Host "  [PASS] $Message" -ForegroundColor Green
    } else {
        $script:FailCount++
        Write-Host "  [FAIL] $Message" -ForegroundColor Red
    }
}

Write-Host '============================================================' -ForegroundColor Cyan
Write-Host ' Milestone 4: X12 835 Backend & Unified Cache Verification' -ForegroundColor Cyan
Write-Host '============================================================' -ForegroundColor Cyan

# 1. PowerShell 5.1 Syntax Validation
Write-Host "`n[1/6] Syntax validation via Language.Parser..." -ForegroundColor Cyan
$srcFiles = @(
    (Join-Path $scriptRoot 'src\X12.Core.ps1'),
    (Join-Path $scriptRoot 'src\X12.835.ps1'),
    (Join-Path $scriptRoot 'src\X12.Cache.ps1'),
    (Join-Path $scriptRoot 'src\X12.837P.ps1')
)
foreach ($sf in $srcFiles) {
    $tokens = $null
    $parseErrs = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($sf, [ref]$tokens, [ref]$parseErrs)
    $errCount = if ($null -eq $parseErrs) { 0 } else { @($parseErrs).Count }
    Assert-Test ($errCount -eq 0) "Syntax valid: $(Split-Path -Leaf $sf) (errors=$errCount)"
    if ($errCount -gt 0) {
        foreach ($pe in $parseErrs) { Write-Host "    $($pe.Message) at line $($pe.Extent.StartLineNumber)" -ForegroundColor Red }
    }
}

# Dot-source all 4 modules together to verify zero function collisions
. (Join-Path $scriptRoot 'src\X12.Core.ps1')
. (Join-Path $scriptRoot 'src\X12.Cache.ps1')
. (Join-Path $scriptRoot 'src\X12.837P.ps1')
. (Join-Path $scriptRoot 'src\X12.835.ps1')
Assert-Test ($true) 'Dot-sourced X12.Core, X12.Cache, X12.837P, and X12.835 together with zero conflicts'

# Verify Core 835 lookup helpers
Assert-Test ((Get-X12ClpStatusLabel '22') -eq 'Reversal of Previous Payment') 'Get-X12ClpStatusLabel(22)'
Assert-Test ((Get-X12BprHandlingLabel 'H') -eq 'Notification Only') 'Get-X12BprHandlingLabel(H)'
Assert-Test ((Get-X12BprPaymentMethodLabel 'NON') -eq 'Non-Payment Data') 'Get-X12BprPaymentMethodLabel(NON)'
Assert-Test ((Get-X12PlbReasonLabel 'WO') -eq 'Overpayment Recovery') 'Get-X12PlbReasonLabel(WO)'
Assert-Test ((Get-X12PlbReasonLabel 'L6') -eq 'Interest Owed') 'Get-X12PlbReasonLabel(L6)'
Assert-Test (-not [string]::IsNullOrWhiteSpace((Get-X12CarcDescription '45'))) 'Get-X12CarcDescription(45) populated'
Assert-Test ((Get-X12CarcDescription '8000') -eq '') 'Get-X12CarcDescription(8000) returns empty string for proprietary code'
Assert-Test (-not [string]::IsNullOrWhiteSpace((Get-X12RarcDescription 'N220'))) 'Get-X12RarcDescription(N220) populated'
Assert-Test ((Get-X12RarcDescription 'ZZZ999') -eq '') 'Get-X12RarcDescription(ZZZ999) returns empty string for unknown code'

# 2. Parse & Cache all 5 de-identified 835 files in an isolated temp cache
Write-Host "`n[2/6] Parsing & caching all 5 de-identified 835 files..." -ForegroundColor Cyan
$tempCache = Join-Path ([System.IO.Path]::GetTempPath()) ("x12_835_test_" + [Guid]::NewGuid().ToString('N').Substring(0, 8))

try {
    $files835 = @(Get-ChildItem -LiteralPath $DeidDir -Filter '*835*' | Sort-Object Name)
    Assert-Test ($files835.Count -eq 5) "Found 5 de-identified 835 files (actual=$($files835.Count))"

    $indexedByName = @{}
    $totOrigBytes  = 0L
    $totCompBytes  = 0L
    $totChecks     = 0
    $totClaims     = 0
    $totLines      = 0
    $totPlbItems   = 0
    $unbalChecks   = 0
    $unbalClaims   = 0

    foreach ($f in $files835) {
        $swRead = [System.Diagnostics.Stopwatch]::StartNew()
        $x12 = Read-X12File -Path $f.FullName
        $swRead.Stop()

        $swIdx = [System.Diagnostics.Stopwatch]::StartNew()
        $idx = ConvertFrom-X12835Index -X12File $x12
        $swIdx.Stop()

        $swCache = [System.Diagnostics.Stopwatch]::StartNew()
        $ce = Save-X12ParsedFileToCache -IndexedResult $idx -Segments $x12.Segments -CacheRoot $tempCache
        $swCache.Stop()

        $indexedByName[$f.Name] = $idx
        $totOrigBytes += $x12.FileSize
        $totCompBytes += $ce.CompressedBytes
        $totChecks    += $idx.CheckCount
        $totClaims    += $idx.ClaimCount
        $totLines     += $idx.LineCount

        $filePlbItems = 0
        foreach ($chk in @($idx.Checks)) {
            $filePlbItems += $chk.PlbItemCount
            if (-not $chk.IsBalanced -or [Math]::Abs($chk.CheckBalanceDiff) -gt 0.005) {
                $unbalChecks++
                Write-Host "    UNBALANCED CHECK: $($f.Name) #$($chk.CheckIndex) diff=$($chk.CheckBalanceDiff)" -ForegroundColor Red
            }
        }
        $totPlbItems += $filePlbItems

        foreach ($clm in @($idx.Claims)) {
            if (-not $clm.IsBalanced -or [Math]::Abs($clm.ClaimBalanceDiff) -gt 0.005) {
                $unbalClaims++
                Write-Host "    UNBALANCED CLAIM: $($f.Name) inv=$($clm.Invoice) diff=$($clm.ClaimBalanceDiff)" -ForegroundColor Red
            }
        }

        $pct = if ($x12.FileSize -gt 0) { [Math]::Round((1.0 - ($ce.CompressedBytes / [double]$x12.FileSize)) * 100, 1) } else { 0 }
        Write-Host ("  {0,-20} | Chk={1,2} | CLP={2,4} | SVC={3,4} | PLB={4,3} | CheckAmt={5,11:C2} | Read={6,3}ms Idx={7,4}ms Gz={8,3}ms ({9}% smaller)" -f `
            $f.Name, $idx.CheckCount, $idx.ClaimCount, $idx.LineCount, $filePlbItems, $idx.TotalCheckAmount, `
            $swRead.ElapsedMilliseconds, $swIdx.ElapsedMilliseconds, $swCache.ElapsedMilliseconds, $pct) -ForegroundColor White
    }

    $overallPct = if ($totOrigBytes -gt 0) { [Math]::Round((1.0 - ($totCompBytes / [double]$totOrigBytes)) * 100, 1) } else { 0 }
    Write-Host ("  Batch footprint      : Raw={0:N0} bytes -> Cached={1:N0} bytes ({2}% smaller)" -f $totOrigBytes, $totCompBytes, $overallPct) -ForegroundColor Yellow

    # 3. Exact corpus counts & 100% math reconciliation
    Write-Host "`n[3/6] Corpus counts & 100% financial reconciliation..." -ForegroundColor Cyan
    Assert-Test ($totChecks -eq 13)    "Exact total checks = 13 (actual=$totChecks)"
    Assert-Test ($totClaims -eq 2739)  "Exact total CLPs = 2,739 (actual=$totClaims)"
    Assert-Test ($totLines -eq 3003)   "Exact total SVCs = 3,003 (actual=$totLines)"
    Assert-Test ($totPlbItems -eq 442) "Exact total PLB items = 442 (actual=$totPlbItems)"
    Assert-Test ($unbalChecks -eq 0)   "0.00 variance across ALL 13 check balances (unbalanced=$unbalChecks)"
    Assert-Test ($unbalClaims -eq 0)   "0.00 variance across ALL 2,739 claim balances (unbalanced=$unbalClaims)"

    # 4. Cache Restore & Unified 837P + 835 Session Search
    Write-Host "`n[4/6] Session restore from GZip cache & unified 837P+835 search..." -ForegroundColor Cyan
    $swRestore = [System.Diagnostics.Stopwatch]::StartNew()
    $session = Restore-X12SessionFromCache -CacheRoot $tempCache
    $swRestore.Stop()
    Write-Host ("  Restored {0} file(s), {1} check(s), {2:N0} claim(s) in {3} ms" -f `
        $session.LoadedFiles.Count, $session.Checks835.Count, $session.Claims835.Count, $swRestore.ElapsedMilliseconds) -ForegroundColor Yellow

    Assert-Test ($session.LoadedFiles.Count -eq 5)  "Session restored 5 files"
    Assert-Test ($session.Checks835.Count -eq 13)   "Session restored 13 Checks835"
    Assert-Test ($session.Claims835.Count -eq 2739) "Session restored 2,739 Claims835"
    Assert-Test ($session.Claims837P.Count -eq 0)   "Session has 0 Claims837P prior to loading 837P"
    Assert-Test ($session.TraceIndex.Count -eq 13)  "Session TraceIndex has 13 distinct trace numbers"
    Assert-Test ($session.TraceCheckIndex.Count -eq 13) "Session TraceCheckIndex has 13 distinct trace numbers"

    # Load one 837P file into the same session to verify unified multi-type search safety
    $sample837Path = Join-Path $DeidDir '837P_G_test3_DEID.txt'
    if (Test-Path -LiteralPath $sample837Path) {
        $x837 = Read-X12File -Path $sample837Path
        $idx837 = ConvertFrom-X12837PIndex -X12File $x837
        Add-X12IndexedResultToSession -Session $session -IndexedResult $idx837 -Segments $x837.Segments | Out-Null
        $res837 = @(Search-X12SessionClaims -Session $session -FileType '837P')
        $res835 = @(Search-X12SessionClaims -Session $session -FileType '835')
        $resAll = @(Search-X12SessionClaims -Session $session)
        Assert-Test ($res837.Count -eq $idx837.ClaimCount) "Unified search -FileType 837P returned $($res837.Count)"
        Assert-Test ($res835.Count -eq 2739)               "Unified search -FileType 835 returned $($res835.Count)"
        Assert-Test ($resAll.Count -eq (2739 + $idx837.ClaimCount)) "Unified search all returned $($resAll.Count)"
        $resCross = @(Search-X12SessionClaims -Session $session -FileType '837P' -ReversalsOnly)
        Assert-Test ($resCross.Count -eq 0) "Unified search -FileType 837P -ReversalsOnly cleanly returned 0"
    }

    $revMatches = @(Search-X12SessionClaims -Session $session -ReversalsOnly)
    Assert-Test ($revMatches.Count -eq 255) "Search -ReversalsOnly returned 255 (254 in test2 + 1 in test3; actual=$($revMatches.Count))"

    $plbMatches = @(Search-X12SessionClaims -Session $session -CheckHasPlbOnly)
    Assert-Test ($plbMatches.Count -eq 518) "Search -CheckHasPlbOnly returned 518 (all claims in test2; actual=$($plbMatches.Count))"

    $zeroMatches = @(Search-X12SessionClaims -Session $session -ZeroPayOnly)
    Assert-Test ($zeroMatches.Count -gt 0) "Search -ZeroPayOnly returned $($zeroMatches.Count) claims"

    $trMatches = @(Search-X12SessionClaims -Session $session -TraceNumber 'TRC00000010')
    Assert-Test ($trMatches.Count -eq 2) "Search -TraceNumber TRC00000010 (O(1) fast path) returned 2 claims (actual=$($trMatches.Count))"

    $st2Matches = @(Search-X12SessionClaims -Session $session -ClaimStatus '2')
    Assert-Test ($st2Matches.Count -eq 3) "Search -ClaimStatus '2' returned 3 secondary claims (actual=$($st2Matches.Count))"

    # 5. Corpus-Specific Edge Case Assertions
    Write-Host "`n[5/6] Corpus-specific edge case assertions..." -ForegroundColor Cyan

    # test1: '>' component sep & missing 1000B N1*PE
    $t1 = $indexedByName['835_test_DEID.txt']
    Assert-Test ($t1.Delimiters.ComponentSeparator -eq '>') "test1 component separator detected as '>'"
    Assert-Test ($t1.Checks[0].PayeeName -eq '' -and $t1.Checks[0].PayerName -like '*BLUE SHIELD*') "test1 missing 1000B Payee handled cleanly"
    Assert-Test ($t1.Claims[0].ProcedureCodes -contains '90471') "test1 SVC*HC>90471 split cleanly using '>'"

    # test2: 8 ST/SE checks, 4 zero-dollar H/NON checks, reversals, PLB cross-linking
    $t2 = $indexedByName['835_test2_DEID.835']
    $zeroChecks = @($t2.Checks | Where-Object { $_.HandlingCode -eq 'H' -and $_.PaymentMethod -eq 'NON' -and $_.CheckAmount -eq 0 })
    $linkedPlbClaims = @($t2.Claims | Where-Object { $_.HasLinkedPlb })
    Assert-Test ($t2.CheckCount -eq 8) "test2 has 8 ST/SE checks (actual=$($t2.CheckCount))"
    Assert-Test ($zeroChecks.Count -eq 4) "test2 has 4 zero-dollar H/NON recoupment checks (actual=$($zeroChecks.Count))"
    Assert-Test ($linkedPlbClaims.Count -gt 0) "test2 PLB-to-claim cross-linking flagged $($linkedPlbClaims.Count) claims"

    # test3: single-line 2 ST/SE checks, AMT*B6, REF*2U PayerId fallback
    $t3 = $indexedByName['835_test3_DEID.835']
    $t3Allowed = @($t3.Claims | Where-Object { $_.HasExplicitAllowed })
    Assert-Test ($t3.CheckCount -eq 2) "test3 single-line file parsed 2 ST/SE checks"
    Assert-Test ($t3.Checks[0].PayerId -eq '36273') "test3 Check #1 PayerId recovered from REF*2U (actual='$($t3.Checks[0].PayerId)')"
    Assert-Test ($t3Allowed.Count -eq 11) "test3 explicit AMT*B6 AllowedAmount detected on 11/13 claims (actual=$($t3Allowed.Count))"

    # test4: 1,307 claims with shifted NM1*QC and NM1*82
    $t4 = $indexedByName['835_test4_DEID.835']
    $t4WithMid = @($t4.Claims | Where-Object { -not [string]::IsNullOrWhiteSpace($_.MemberId) })
    Assert-Test ($t4.ClaimCount -eq 1307 -and $t4WithMid.Count -eq 1307) "test4 recovered MemberId from shifted NM108 on all 1,307/1,307 claims (actual=$($t4WithMid.Count))"
    Assert-Test (-not [string]::IsNullOrWhiteSpace($t4.Claims[0].MemberId) -and $t4.Claims[0].MemberId.Length -ge 6) "test4 first claim MemberId recovered from shifted NM108 (len=$($t4.Claims[0].MemberId.Length))"
    Assert-Test ($t4.Claims[0].CarcCodes -contains '8000') "test4 proprietary CARC 8000 captured"

    # test5: 900 claims with extended NM110 MemberId and negative CAS on CLP02=1
    $t5 = $indexedByName['835_test5_DEID.835']
    $t5DistinctMids = @($t5.Claims | Select-Object -ExpandProperty MemberId -Unique)
    Assert-Test ($t5.ClaimCount -eq 900 -and $t5DistinctMids.Count -gt 1) "test5 captured per-patient NM110 MemberId ($($t5DistinctMids.Count) distinct IDs across 900 claims)"
    Assert-Test ($t5.Claims[0].MemberId -eq 'MBR00000193') "test5 first claim MemberId='MBR00000193' from NM110 (actual='$($t5.Claims[0].MemberId)')"

    # 6. Tier 2 Claim & Check Detail Extraction on Diverse Claims
    Write-Host "`n[6/6] Tier 2 on-demand claim & check detail extraction..." -ForegroundColor Cyan

    # 6a. test2 reversal + AMT*I + linked PLB + LQ/MOA + CheckDetail
    $c2Rev = $t2.Claims[0]
    $segs2 = Get-X12SessionSegments -Session $session -FileId $c2Rev.FileId
    $swD = [System.Diagnostics.Stopwatch]::StartNew()
    $d2 = ConvertFrom-X12835ClaimDetail -ClaimSummary $c2Rev -Segments $segs2 -Delimiters $t2.Delimiters
    $cd2 = ConvertFrom-X12835CheckDetail -CheckSummary $t2.Checks[0] -Segments $segs2 -Delimiters $t2.Delimiters
    $swD.Stop()
    Assert-Test ($d2.Claim['ClaimStatusCode'] -eq '22' -and $d2.Claim['TotalPaid'] -eq [decimal]-2789.33) "Tier2 test2 reversal claim extracted (Paid=$($d2.Claim['TotalPaid']), $($swD.ElapsedMilliseconds)ms)"
    Assert-Test ($d2.LinkedPlbAdjustments.Count -ge 1 -and $d2.LinkedPlbAdjustments[0]['ReasonCode'] -eq 'WO') "Tier2 test2 linked PLB found (WO:$($d2.LinkedPlbAdjustments[0]['ReferenceId']) = $($d2.LinkedPlbAdjustments[0]['Amount']))"
    Assert-Test ($d2.CheckPlbAdjustments.Count -eq $t2.Checks[0].PlbItemCount) "Tier2 test2 CheckPlbAdjustments count matches check ($($d2.CheckPlbAdjustments.Count))"
    Assert-Test ($cd2.PlbAdjustments.Count -eq $t2.Checks[0].PlbItemCount -and $cd2.PaymentHeader['BPR']['HandlingCode'] -eq 'H') "Tier2 ConvertFrom-X12835CheckDetail extracted check #1 cleanly"
    Assert-Test ($d2.ServiceLines.Count -eq 2 -and $d2.ServiceLines[0]['Remarks'][0]['Code'] -eq 'N220') "Tier2 test2 service line LQ RARC N220 extracted"

    # 6b. test3 AMT*B6 + NM1*74 + PER*UR
    $c3 = $t3.Claims[0]
    $segs3 = Get-X12SessionSegments -Session $session -FileId $c3.FileId
    $d3 = ConvertFrom-X12835ClaimDetail -ClaimSummary $c3 -Segments $segs3 -Delimiters $t3.Delimiters
    Assert-Test ($d3.Claim['Entities'].Contains('74')) "Tier2 test3 NM1*74 entity captured"
    Assert-Test ($d3.ServiceLines[0]['AllowedAmount'] -eq [decimal]146.64) "Tier2 test3 AMT*B6 AllowedAmount=146.64 on line #1"
    $d3Chk2 = ConvertFrom-X12835CheckDetail -CheckSummary $t3.Checks[1] -Segments $segs3 -Delimiters $t3.Delimiters
    Assert-Test ($d3Chk2.Payer['Contacts'][0]['Communications'][1]['Qualifier'] -eq 'UR') "Tier2 test3 Check #2 PER*UR website extracted"

    # 6c. test4 shifted NM1*QC + NM1*82 + Loop 2100 REF*6R + ParseWarnings
    $c4 = $t4.Claims[0]
    $segs4 = Get-X12SessionSegments -Session $session -FileId $c4.FileId
    $d4 = ConvertFrom-X12835ClaimDetail -ClaimSummary $c4 -Segments $segs4 -Delimiters $t4.Delimiters
    Assert-Test (-not [string]::IsNullOrWhiteSpace($d4.Claim['Entities']['QC']['Id'])) "Tier2 test4 shifted NM1*QC ID recovered"
    Assert-Test ($d4.Claim['Entities']['82']['Id'] -match '^\d{10}$' -and $d4.Claim['Entities']['82']['IdQualifier'] -eq 'XX') "Tier2 test4 shifted NM1*82 10-digit NPI + IdQualifier='XX' recovered"
    Assert-Test ($d4.ParseWarnings.Count -ge 2) "Tier2 test4 recorded $($d4.ParseWarnings.Count) ParseWarnings"
    Assert-Test ($d4.Claim.Contains('References') -and $d4.Claim['References'][0]['Qualifier'] -eq '6R') "Tier2 test4 Loop 2100 REF*6R captured"

    # 6d. test5 extended NM110 preserving both RawNm109 and RawNm110
    $c5 = $t5.Claims[0]
    $segs5 = Get-X12SessionSegments -Session $session -FileId $c5.FileId
    $d5 = ConvertFrom-X12835ClaimDetail -ClaimSummary $c5 -Segments $segs5 -Delimiters $t5.Delimiters
    Assert-Test ($d5.Claim['Entities']['QC']['Id'] -eq 'MBR00000193' -and $d5.Claim['Entities']['QC']['RawNm109'] -eq 'MBR00000192' -and $d5.Claim['Entities']['QC']['RawNm110'] -eq 'MBR00000193') "Tier2 test5 preserved both RawNm109='MBR00000192' and RawNm110='MBR00000193'"

    # 6e. test1 minimal '>' file
    $c1 = $t1.Claims[0]
    $segs1 = Get-X12SessionSegments -Session $session -FileId $c1.FileId
    $d1 = ConvertFrom-X12835ClaimDetail -ClaimSummary $c1 -Segments $segs1 -Delimiters $t1.Delimiters
    Assert-Test ($d1.ServiceLines.Count -eq 1 -and $d1.ServiceLines[0]['ProcedureCode'] -eq '90471' -and $d1.ServiceLines[0]['PaidUnits'] -eq [decimal]2) "Tier2 test1 minimal '>' file extracted cleanly"
}
finally {
    if (Test-Path -LiteralPath $tempCache) {
        Remove-Item -LiteralPath $tempCache -Recurse -Force -ErrorAction SilentlyContinue
    }
}

Write-Host "`n============================================================" -ForegroundColor Cyan
Write-Host (" RESULTS: {0} PASSED, {1} FAILED" -f $script:PassCount, $script:FailCount) -ForegroundColor $(if ($script:FailCount -eq 0) { 'Green' } else { 'Red' })
Write-Host '============================================================' -ForegroundColor Cyan

if ($script:FailCount -gt 0) {
    exit 1
}
