#Requires -Version 5.1
<#
.SYNOPSIS
    835 EOB Remittance View (Milestone 5) for ANSI X12 837P/835 Viewer.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + WinForms + built-in .NET Framework 4.x.
    No external modules, no Add-Type C# compilation.
    Uses top-level context-driven controller functions (-Ctx) and Control.Tag bindings
    to avoid PowerShell 5.1 scriptblock closure scoping pitfalls.

    Exports:
      - New-X12EobForm -ClaimSummary $sum835 -ClaimDetail $detail835 [-CheckSummary $checkSummary]
      - Show-X12EobForm -ClaimSummary $sum835 -ClaimDetail $detail835 [-CheckSummary $checkSummary] [-Owner $ownerForm]
      - Invoke-X12EobTogglePlb -Ctx $ctx
      - Invoke-X12EobToggleRaw -Ctx $ctx
      - Get-X12EobPlainTextSummary (-Ctx $ctx | -ClaimSummary $sum835 -ClaimDetail $detail835 [-CheckSummary $checkSummary])
#>

Set-StrictMode -Version Latest

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

#region Standalone-Safe Shared Helpers

if (-not (Get-Command -Name 'Get-SafeProp' -ErrorAction SilentlyContinue)) {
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
}

if (-not (Get-Command -Name 'Enable-DoubleBuffer' -ErrorAction SilentlyContinue)) {
    function Enable-DoubleBuffer {
        param([System.Windows.Forms.Control]$Control)
        try {
            $prop = $Control.GetType().GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic')
            if ($null -ne $prop) { $prop.SetValue($Control, $true, $null) }
        } catch { }
    }
}

function Test-EobHasKey {
    param(
        $Obj,
        [string]$Key
    )
    if ($null -eq $Obj) { return $false }
    if ($Obj -is [System.Collections.IDictionary]) {
        return ($Obj.Contains($Key) -and $null -ne $Obj[$Key])
    }
    $prop = $Obj.PSObject.Properties[$Key]
    return ($null -ne $prop -and $null -ne $prop.Value)
}

function Format-EobDecimalCompact {
    param([decimal]$Value)
    if ($Value -eq [Math]::Truncate($Value)) {
        return ([string]([int64]$Value))
    }
    return $Value.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture)
}

function Format-EobCurrencyShort {
    param([decimal]$Value)
    return ("{0:C2}" -f $Value)
}

function Get-EobClpShortStatus {
    param([AllowNull()][AllowEmptyString()][string]$StatusCode)
    switch ($StatusCode) {
        '1'  { return 'Primary Paid' }
        '2'  { return 'Secondary Paid' }
        '3'  { return 'Tertiary Paid' }
        '4'  { return 'Denied' }
        '19' { return 'Primary Forwarded' }
        '20' { return 'Secondary Forwarded' }
        '21' { return 'Tertiary Forwarded' }
        '22' { return 'Reversal' }
        '23' { return 'Not Our Claim' }
        '25' { return 'Predetermination' }
        default {
            if ($StatusCode) { return "Status $StatusCode" }
            return 'Unknown'
        }
    }
}

function Get-EobStatusVisual {
    param(
        [AllowNull()][AllowEmptyString()][string]$StatusCode,
        [AllowNull()][AllowEmptyString()][string]$StatusLabel,
        [decimal]$TotalPaid,
        [decimal]$TotalCharge,
        [decimal]$PatientResp
    )
    $lbl = if (-not [string]::IsNullOrWhiteSpace($StatusLabel)) { $StatusLabel } else { Get-EobClpShortStatus $StatusCode }
    $badgeText = if ($StatusCode) { " $StatusCode - $lbl " } else { " $lbl " }

    # Orange (#FFEDD5 / #9A3412) for 22 Reversal or negative paid
    if ($StatusCode -eq '22' -or $TotalPaid -lt [decimal]0) {
        return [PSCustomObject]@{
            Text      = $badgeText
            BackColor = [System.Drawing.Color]::FromArgb(255, 237, 213)
            ForeColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
            PaidColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
            Category  = 'Reversal'
        }
    }
    # Red (#FEE2E2 / #991B1B) for 4 Denied or zero-pay denial
    $isZeroPayDenial = ($StatusCode -eq '4') -or ($TotalPaid -eq [decimal]0 -and $PatientResp -eq [decimal]0 -and $TotalCharge -gt [decimal]0 -and $StatusCode -notin @('19', '20', '21', '23'))
    if ($isZeroPayDenial) {
        return [PSCustomObject]@{
            Text      = $badgeText
            BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
            ForeColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
            PaidColor = [System.Drawing.Color]::FromArgb(153, 27, 27)
            Category  = 'Denied'
        }
    }
    # Blue (#EFF6FF / #1E3A8A) for 19/20/21/23 Forwarded
    if ($StatusCode -in @('19', '20', '21', '23')) {
        return [PSCustomObject]@{
            Text      = $badgeText
            BackColor = [System.Drawing.Color]::FromArgb(239, 246, 255)
            ForeColor = [System.Drawing.Color]::FromArgb(30, 58, 138)
            PaidColor = if ($TotalPaid -gt [decimal]0) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(30, 58, 138) }
            Category  = 'Forwarded'
        }
    }
    # Emerald (#DCFCE7 / #166534) for 1/2/3 Paid
    if ($StatusCode -in @('1', '2', '3')) {
        return [PSCustomObject]@{
            Text      = $badgeText
            BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
            ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            PaidColor = if ($TotalPaid -gt [decimal]0) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(153, 27, 27) }
            Category  = 'Paid'
        }
    }
    # Fallback neutral slate
    return [PSCustomObject]@{
        Text      = $badgeText
        BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
        ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        PaidColor = if ($TotalPaid -gt [decimal]0) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(51, 65, 85) }
        Category  = 'Other'
    }
}

function Format-EobEntityBlock {
    param(
        $Entity,
        [string]$FallbackName = '',
        [string]$FallbackId = ''
    )
    $name = [string](Get-SafeProp $Entity 'FormattedName' $FallbackName)
    $id   = [string](Get-SafeProp $Entity 'Id' $FallbackId)
    $idQ  = [string](Get-SafeProp $Entity 'IdQualifier' '')
    $anom = [string](Get-SafeProp $Entity 'ParseAnomaly' '')

    $lines = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($name)) {
        $lines.Add($name)
    }
    if (-not [string]::IsNullOrWhiteSpace($id)) {
        $qLbl = switch ($idQ) {
            'XX' { 'NPI' }
            'MI' { 'Member ID' }
            'HN' { 'HICN' }
            'FI' { 'Tax ID' }
            'PI' { 'Payer ID' }
            'XV' { 'Plan ID' }
            default { if ($idQ) { "ID ($idQ)" } else { 'ID' } }
        }
        $lines.Add("${qLbl}: $id")
    }
    if ($anom -eq 'ShiftedLeft') {
        $lines.Add('[Recovered ID from shifted NM108]')
    } elseif ($anom -eq 'ExtendedNm110') {
        $lines.Add('[Recovered ID from extended NM110]')
    }
    return ($lines -join "`r`n")
}

function Format-EobCasLine {
    param($Adj)
    $grp  = [string](Get-SafeProp $Adj 'GroupCode' '')
    $rc   = [string](Get-SafeProp $Adj 'ReasonCode' '')
    $amt  = [decimal](Get-SafeProp $Adj 'Amount' 0)
    $qty  = [string](Get-SafeProp $Adj 'Quantity' '')
    $desc = [string](Get-SafeProp $Adj 'Description' '')
    if ([string]::IsNullOrWhiteSpace($desc) -and $rc -and (Get-Command -Name 'Get-X12CarcDescription' -ErrorAction SilentlyContinue)) {
        $desc = Get-X12CarcDescription $rc
    }
    $head = ("{0}-{1}: {2:C2}" -f $grp, $rc, $amt)
    if (-not [string]::IsNullOrWhiteSpace($qty)) {
        $head += " [Qty:$qty]"
    }
    if (-not [string]::IsNullOrWhiteSpace($desc)) {
        $shortDesc = if ($desc.Length -gt 78) { $desc.Substring(0, 75) + '...' } else { $desc }
        return "$head ($shortDesc)"
    }
    return $head
}

function Format-EobRarcLine {
    param($Rem)
    $code = [string](Get-SafeProp $Rem 'Code' '')
    $desc = [string](Get-SafeProp $Rem 'Description' '')
    if ([string]::IsNullOrWhiteSpace($desc) -and $code -and (Get-Command -Name 'Get-X12RarcDescription' -ErrorAction SilentlyContinue)) {
        $desc = Get-X12RarcDescription $code
    }
    if (-not [string]::IsNullOrWhiteSpace($desc)) {
        $shortDesc = if ($desc.Length -gt 70) { $desc.Substring(0, 67) + '...' } else { $desc }
        return "${code}: $shortDesc"
    }
    return $code
}

function Get-EobFinancialMetrics {
    param(
        $ClaimSummary,
        $ClaimDetail
    )
    $claim = Get-SafeProp $ClaimDetail 'Claim' $null
    $lines = @(Get-SafeProp $ClaimDetail 'ServiceLines' @())

    $billed   = [decimal](Get-SafeProp $claim 'TotalCharge' (Get-SafeProp $ClaimSummary 'TotalCharge' 0))
    $paid     = [decimal](Get-SafeProp $claim 'TotalPaid' (Get-SafeProp $ClaimSummary 'TotalPaid' 0))
    $patResp  = [decimal](Get-SafeProp $claim 'PatientResponsibility' (Get-SafeProp $ClaimSummary 'PatientResponsibility' 0))
    $stCode   = [string](Get-SafeProp $claim 'ClaimStatusCode' (Get-SafeProp $ClaimSummary 'ClaimStatusCode' ''))

    $claimCas = @(Get-SafeProp $claim 'Adjustments' @())
    $claimCasSum = [decimal]0
    $lineCasSum  = [decimal]0
    $adjCO = [decimal]0; $adjPR = [decimal]0; $adjOA = [decimal]0; $adjPI = [decimal]0; $adjCR = [decimal]0
    $prDed = [decimal]0; $prCoins = [decimal]0; $prCopay = [decimal]0
    $casItemCount = 0

    foreach ($a in $claimCas) {
        if ($null -eq $a) { continue }
        $casItemCount++
        $amt = [decimal](Get-SafeProp $a 'Amount' 0)
        $grp = [string](Get-SafeProp $a 'GroupCode' '')
        $rc  = [string](Get-SafeProp $a 'ReasonCode' '')
        $claimCasSum += $amt
        switch ($grp) {
            'CO' { $adjCO += $amt }
            'PR' {
                $adjPR += $amt
                if ($rc -eq '1')     { $prDed   += $amt }
                elseif ($rc -eq '2') { $prCoins += $amt }
                elseif ($rc -eq '3') { $prCopay += $amt }
            }
            'OA' { $adjOA += $amt }
            'PI' { $adjPI += $amt }
            'CR' { $adjCR += $amt }
        }
    }

    $sumLineBilled   = [decimal]0
    $sumLinePaid     = [decimal]0
    $sumLinePatResp  = [decimal]0
    $sumLineOtherAdj = [decimal]0
    $sumLineAllowed  = [decimal]0
    $hasLineAllowed  = $false

    foreach ($sl in $lines) {
        if ($null -eq $sl) { continue }
        $sumLineBilled   += [decimal](Get-SafeProp $sl 'BilledAmount' 0)
        $sumLinePaid     += [decimal](Get-SafeProp $sl 'PaidAmount' 0)
        $sumLinePatResp  += [decimal](Get-SafeProp $sl 'PatRespAmount' 0)
        $sumLineOtherAdj += [decimal](Get-SafeProp $sl 'OtherAdjAmount' 0)
        if (Test-EobHasKey -Obj $sl -Key 'AllowedAmount') {
            $sumLineAllowed += [decimal](Get-SafeProp $sl 'AllowedAmount' 0)
            $hasLineAllowed = $true
        }
        foreach ($a in @(Get-SafeProp $sl 'Adjustments' @())) {
            if ($null -eq $a) { continue }
            $casItemCount++
            $amt = [decimal](Get-SafeProp $a 'Amount' 0)
            $grp = [string](Get-SafeProp $a 'GroupCode' '')
            $rc  = [string](Get-SafeProp $a 'ReasonCode' '')
            $lineCasSum += $amt
            switch ($grp) {
                'CO' { $adjCO += $amt }
                'PR' {
                    $adjPR += $amt
                    if ($rc -eq '1')     { $prDed   += $amt }
                    elseif ($rc -eq '2') { $prCoins += $amt }
                    elseif ($rc -eq '3') { $prCopay += $amt }
                }
                'OA' { $adjOA += $amt }
                'PI' { $adjPI += $amt }
                'CR' { $adjCR += $amt }
            }
        }
    }

    $totalCas = $claimCasSum + $lineCasSum
    if ($casItemCount -eq 0) {
        $sumAdjFallback = [decimal](Get-SafeProp $ClaimSummary 'TotalAdjustments' 0)
        if ($sumAdjFallback -ne [decimal]0) {
            $totalCas = $sumAdjFallback
            $adjCO = [decimal](Get-SafeProp $ClaimSummary 'AdjCO' 0)
            $adjPR = [decimal](Get-SafeProp $ClaimSummary 'AdjPR' 0)
            $adjOA = [decimal](Get-SafeProp $ClaimSummary 'AdjOA' 0)
            $adjPI = [decimal](Get-SafeProp $ClaimSummary 'AdjPI' 0)
            $adjCR = [decimal](Get-SafeProp $ClaimSummary 'AdjCR' 0)
        }
    }

    # Explicit AMT*B6 vs Estimated Allowed
    $hasExplicitAllowed = $hasLineAllowed -or [bool](Get-SafeProp $ClaimSummary 'HasExplicitAllowed' $false)
    $explicitAllowedAmt = if ($hasLineAllowed) {
        $sumLineAllowed
    } elseif ($hasExplicitAllowed) {
        $sumA = Get-SafeProp $ClaimSummary 'AllowedAmount' $null
        if ($null -ne $sumA) { [decimal]$sumA } else { [decimal]0 }
    } else {
        $null
    }

    $isReversalOrNeg = ($stCode -eq '22' -or $paid -lt [decimal]0)
    $allowedDisplayVal = ''
    $allowedSubtext    = ''
    if ($hasExplicitAllowed -and $null -ne $explicitAllowedAmt) {
        $allowedDisplayVal = "{0:C2}" -f [decimal]$explicitAllowedAmt
        $allowedSubtext    = 'From AMT*B6'
    } elseif ($isReversalOrNeg) {
        $allowedDisplayVal = '—'
        $allowedSubtext    = 'Reversal / N/A'
    } else {
        $estAllowed        = $paid + $patResp
        $allowedDisplayVal = "{0:C2}" -f $estAllowed
        $allowedSubtext    = 'Est. (Paid + PR)'
    }

    $casParts = [System.Collections.Generic.List[string]]::new()
    if ($adjCO -ne [decimal]0) { $casParts.Add(("CO:{0:C2}" -f $adjCO)) }
    if ($adjPR -ne [decimal]0) { $casParts.Add(("PR:{0:C2}" -f $adjPR)) }
    if ($adjOA -ne [decimal]0) { $casParts.Add(("OA:{0:C2}" -f $adjOA)) }
    if ($adjPI -ne [decimal]0) { $casParts.Add(("PI:{0:C2}" -f $adjPI)) }
    if ($adjCR -ne [decimal]0) { $casParts.Add(("CR:{0:C2}" -f $adjCR)) }
    $casBreakdown = if ($casParts.Count -gt 0) { $casParts -join ' · ' } else { 'No CAS adjustments' }

    $prParts = [System.Collections.Generic.List[string]]::new()
    if ($prDed -ne [decimal]0)   { $prParts.Add(("Ded:{0:C2}" -f $prDed)) }
    if ($prCoins -ne [decimal]0) { $prParts.Add(("Coins:{0:C2}" -f $prCoins)) }
    if ($prCopay -ne [decimal]0) { $prParts.Add(("Copay:{0:C2}" -f $prCopay)) }
    $prBreakdown = if ($prParts.Count -gt 0) {
        $prParts -join ' · '
    } elseif ($patResp -eq [decimal]0) {
        'No patient balance'
    } else {
        'Per CLP05'
    }

    $delta      = [Math]::Round(($billed - ($paid + $totalCas)), 2)
    $isBalanced = ([Math]::Abs($delta) -le [decimal]0.005)

    return [PSCustomObject]@{
        Billed             = $billed
        Paid               = $paid
        PatResp            = $patResp
        ClaimCasSum        = $claimCasSum
        LineCasSum         = $lineCasSum
        TotalCas           = $totalCas
        AdjCO              = $adjCO
        AdjPR              = $adjPR
        AdjOA              = $adjOA
        AdjPI              = $adjPI
        AdjCR              = $adjCR
        CasBreakdown       = $casBreakdown
        PrDed              = $prDed
        PrCoins            = $prCoins
        PrCopay            = $prCopay
        PrBreakdown        = $prBreakdown
        HasExplicitAllowed = $hasExplicitAllowed
        ExplicitAllowedAmt = $explicitAllowedAmt
        AllowedDisplayVal  = $allowedDisplayVal
        AllowedSubtext     = $allowedSubtext
        ClaimMathDelta     = $delta
        IsClaimBalanced    = $isBalanced
        LineCount          = $lines.Count
        SumLineBilled      = $sumLineBilled
        SumLinePaid        = $sumLinePaid
        SumLinePatResp     = $sumLinePatResp
        SumLineOtherAdj    = $sumLineOtherAdj
        SumLineAllowed     = $sumLineAllowed
        HasLineAllowed     = $hasLineAllowed
    }
}

function Get-EobPayeeInfo {
    param(
        $ClaimSummary,
        $ClaimDetail,
        $CheckSummary = $null
    )
    $payee = Get-SafeProp $ClaimDetail 'Payee' $null
    $name  = [string](Get-SafeProp $payee 'Name' '')
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string](Get-SafeProp $CheckSummary 'PayeeName' '') }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string](Get-SafeProp $ClaimSummary 'BillingProviderName' '') }

    $idQual = [string](Get-SafeProp $payee 'IdQualifier' '')
    $idVal  = [string](Get-SafeProp $payee 'Id' '')
    $npi    = ''
    $taxId  = ''
    if ($idQual -eq 'XX' -and $idVal)     { $npi   = $idVal }
    elseif ($idQual -eq 'FI' -and $idVal) { $taxId = $idVal }

    foreach ($rf in @(Get-SafeProp $payee 'References' @())) {
        $rq = [string](Get-SafeProp $rf 'Qualifier' '')
        $rv = [string](Get-SafeProp $rf 'Value' '')
        if ($rq -eq 'TJ' -and $rv -and [string]::IsNullOrWhiteSpace($taxId)) { $taxId = $rv }
        elseif ($rq -eq 'HPI' -and $rv -and [string]::IsNullOrWhiteSpace($npi)) { $npi = $rv }
    }

    if ([string]::IsNullOrWhiteSpace($npi))   { $npi   = [string](Get-SafeProp $CheckSummary 'PayeeNpi' (Get-SafeProp $ClaimSummary 'BillingProviderNpi' '')) }
    if ([string]::IsNullOrWhiteSpace($taxId)) { $taxId = [string](Get-SafeProp $CheckSummary 'PayeeTaxId' (Get-SafeProp $ClaimSummary 'BillingProviderTaxId' '')) }
    $effId = if ($npi) { $npi } else { $idVal }

    return [PSCustomObject]@{
        Name    = $name
        Id      = $effId
        TaxId   = $taxId
        HasAny  = (-not [string]::IsNullOrWhiteSpace($name) -or -not [string]::IsNullOrWhiteSpace($effId) -or -not [string]::IsNullOrWhiteSpace($taxId))
    }
}

function Get-EobRawText {
    param(
        $ClaimDetail,
        [string]$Mode = 'ClaimOnly'
    )
    $segs = if ($Mode -eq 'FullContext') {
        @(Get-SafeProp $ClaimDetail 'RawContextSegments' @())
    } else {
        @(Get-SafeProp $ClaimDetail 'RawClaimSegments' @())
    }
    $sb = [System.Text.StringBuilder]::new(2048)
    foreach ($s in $segs) {
        if ($null -eq $s) { continue }
        [void]$sb.AppendLine("$s~")
    }
    return $sb.ToString()
}

#endregion

#region Plain-Text Summary Builder (Exported)

function Get-X12EobPlainTextSummary {
    [CmdletBinding(DefaultParameterSetName = 'ByData')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByData')]
        $ClaimSummary,
        [Parameter(Mandatory, ParameterSetName = 'ByData')]
        $ClaimDetail,
        [Parameter(ParameterSetName = 'ByData')]
        $CheckSummary = $null,
        [Parameter(Mandatory, ParameterSetName = 'ByCtx')]
        $Ctx
    )

    if ($PSCmdlet.ParameterSetName -eq 'ByCtx') {
        $ClaimSummary = $Ctx.State.ClaimSummary
        $ClaimDetail  = $Ctx.State.ClaimDetail
        $CheckSummary = $Ctx.State.CheckSummary
    }

    $claim    = Get-SafeProp $ClaimDetail 'Claim' $null
    $payHdr   = Get-SafeProp $ClaimDetail 'PaymentHeader' $null
    $bpr      = Get-SafeProp $payHdr 'BPR' $null
    $trn      = Get-SafeProp $payHdr 'TRN' $null
    $payer    = Get-SafeProp $ClaimDetail 'Payer' $null
    $entities = Get-SafeProp $claim 'Entities' $null
    $lines    = @(Get-SafeProp $ClaimDetail 'ServiceLines' @())
    $plbs     = @(Get-SafeProp $ClaimDetail 'CheckPlbAdjustments' @())
    $linked   = @(Get-SafeProp $ClaimDetail 'LinkedPlbAdjustments' @())
    $warns    = @(Get-SafeProp $ClaimDetail 'ParseWarnings' @())

    $fin = Get-EobFinancialMetrics -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail
    $payeeInfo = Get-EobPayeeInfo -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail -CheckSummary $CheckSummary

    $invoice    = [string](Get-SafeProp $claim 'Invoice' (Get-SafeProp $ClaimSummary 'Invoice' ''))
    $stCode     = [string](Get-SafeProp $claim 'ClaimStatusCode' (Get-SafeProp $ClaimSummary 'ClaimStatusCode' ''))
    $stLabel    = [string](Get-SafeProp $claim 'ClaimStatusLabel' (Get-SafeProp $ClaimSummary 'ClaimStatusLabel' ''))
    $icn        = [string](Get-SafeProp $claim 'ICN' (Get-SafeProp $ClaimSummary 'ICN' ''))
    $traceNo    = [string](Get-SafeProp $trn 'TraceNumber' (Get-SafeProp $CheckSummary 'TraceNumber' (Get-SafeProp $ClaimSummary 'TraceNumber' '')))
    $fileName   = [string](Get-SafeProp $ClaimSummary 'FileName' '')

    $payerName  = [string](Get-SafeProp $payer 'Name' (Get-SafeProp $CheckSummary 'PayerName' (Get-SafeProp $ClaimSummary 'PayerName' '')))
    $payerId    = [string](Get-SafeProp $payer 'Id' (Get-SafeProp $CheckSummary 'PayerId' (Get-SafeProp $ClaimSummary 'PayerId' '')))
    $payMethod  = [string](Get-SafeProp $bpr 'PaymentMethodLabel' (Get-SafeProp $CheckSummary 'PaymentMethodLabel' (Get-SafeProp $ClaimSummary 'PaymentMethod' '')))
    $credDeb    = [string](Get-SafeProp $bpr 'CreditDebit' (Get-SafeProp $CheckSummary 'CreditDebit' ''))
    $chkTotal   = [decimal](Get-SafeProp $bpr 'CheckAmount' (Get-SafeProp $CheckSummary 'CheckAmount' (Get-SafeProp $ClaimSummary 'CheckAmount' 0)))
    $payDate    = [string](Get-SafeProp $bpr 'PaymentDate' (Get-SafeProp $CheckSummary 'PaymentDate' (Get-SafeProp $ClaimSummary 'PaymentDate' '')))
    $prodDate   = [string](Get-SafeProp $payHdr 'ProductionDate' (Get-SafeProp $CheckSummary 'ProductionDate' ''))

    $qc = Get-SafeProp $entities 'QC' $null
    $il = Get-SafeProp $entities 'IL' $null
    $e74 = Get-SafeProp $entities '74' $null
    $e82 = Get-SafeProp $entities '82' $null
    $eTT = Get-SafeProp $entities 'TT' $null
    $ePR = Get-SafeProp $entities 'PR' $null
    $patName = [string](Get-SafeProp $qc 'FormattedName' (Get-SafeProp $ClaimSummary 'PatientName' ''))

    $sb = [System.Text.StringBuilder]::new(4096)
    [void]$sb.AppendLine("================================================================================")
    [void]$sb.AppendLine("EOB REMITTANCE SUMMARY (835) — INVOICE: $invoice")
    [void]$sb.AppendLine(("Status: CLP {0} ({1})  |  Plan Paid: {2:C2}  |  File: {3}" -f $stCode, $stLabel, $fin.Paid, $fileName))
    [void]$sb.AppendLine("Patient: $patName  |  Payer ICN: $(if ($icn) { $icn } else { '—' })  |  Trace #: $(if ($traceNo) { $traceNo } else { '—' })")
    [void]$sb.AppendLine("================================================================================")

    # Check / EFT Header
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- CHECK / EFT REMITTANCE HEADER ---")
    [void]$sb.AppendLine("  Payer (1000A) : $payerName$(if ($payerId) { " [ID: $payerId]" })")
    if ($payeeInfo.HasAny) {
        [void]$sb.AppendLine("  Payee (1000B) : $(if ($payeeInfo.Name) { $payeeInfo.Name } else { '—' })  |  NPI/ID: $(if ($payeeInfo.Id) { $payeeInfo.Id } else { '—' })  |  Tax ID: $(if ($payeeInfo.TaxId) { $payeeInfo.TaxId } else { '—' })")
    } else {
        [void]$sb.AppendLine("  Payee (1000B) : (Not specified in remittance header)")
    }
    [void]$sb.AppendLine(("  Payment       : {0}{1}  |  Trace #: {2}  |  Check Total: {3:C2}" -f `
        $(if ($payMethod) { $payMethod } else { '—' }), $(if ($credDeb) { " ($credDeb)" } else { '' }), `
        $(if ($traceNo) { $traceNo } else { '—' }), $chkTotal))
    [void]$sb.AppendLine("  Payment Date  : $(if ($payDate) { $payDate } else { '—' })  |  Production Date: $(if ($prodDate) { $prodDate } else { '—' })")

    # Financial Reconciliation
    $mathStatus = if ($fin.IsClaimBalanced) { 'BALANCED' } else { ("OFF BY {0:C2}" -f [Math]::Abs($fin.ClaimMathDelta)) }
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- FINANCIAL RECONCILIATION ---")
    [void]$sb.AppendLine(("  Billed (CLP03)      : {0:C2} ({1} service line(s))" -f $fin.Billed, $fin.LineCount))
    [void]$sb.AppendLine("  Allowed             : $($fin.AllowedDisplayVal) ($($fin.AllowedSubtext))")
    [void]$sb.AppendLine(("  Adjustments (CAS)   : {0:C2} [{1}]" -f $fin.TotalCas, $fin.CasBreakdown))
    [void]$sb.AppendLine(("  Patient Resp (CLP05): {0:C2} [{1}]" -f $fin.PatResp, $fin.PrBreakdown))
    [void]$sb.AppendLine(("  Plan Paid (CLP04)   : {0:C2} ({1})" -f $fin.Paid, $stLabel))
    [void]$sb.AppendLine(("  Claim Math Check    : {0} (Delta: {1:C2})" -f $mathStatus, $fin.ClaimMathDelta))

    # Claim Details & Entities
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- CLAIM DETAILS & ENTITIES (LOOP 2100) ---")
    [void]$sb.AppendLine("  Patient (NM1*QC)    : $patName$(if (Get-SafeProp $qc 'Id' (Get-SafeProp $ClaimSummary 'MemberId')) { " [ID: $(Get-SafeProp $qc 'Id' (Get-SafeProp $ClaimSummary 'MemberId'))]" })")
    if ($null -ne $il) {
        [void]$sb.AppendLine("  Insured (NM1*IL)    : $(Get-SafeProp $il 'FormattedName')$(if (Get-SafeProp $il 'Id') { " [ID: $(Get-SafeProp $il 'Id')]" })")
    } else {
        [void]$sb.AppendLine("  Insured (NM1*IL)    : (Same as Patient)")
    }
    if ($null -ne $e74) {
        [void]$sb.AppendLine("  Corrected Pat (74)  : $(Get-SafeProp $e74 'FormattedName')$(if (Get-SafeProp $e74 'Id') { " [ID: $(Get-SafeProp $e74 'Id')]" })")
    }
    if ($null -ne $e82) {
        [void]$sb.AppendLine("  Service Prov (82)   : $(Get-SafeProp $e82 'FormattedName')$(if (Get-SafeProp $e82 'Id') { " [ID: $(Get-SafeProp $e82 'Id')]" })")
    }
    if ($null -ne $eTT) {
        [void]$sb.AppendLine("  Crossover (NM1*TT)  : $(Get-SafeProp $eTT 'FormattedName')$(if (Get-SafeProp $eTT 'Id') { " [ID: $(Get-SafeProp $eTT 'Id')]" })")
    }
    if ($null -ne $ePR) {
        [void]$sb.AppendLine("  Corr Payer (NM1*PR) : $(Get-SafeProp $ePR 'FormattedName')$(if (Get-SafeProp $ePR 'Id') { " [ID: $(Get-SafeProp $ePR 'Id')]" })")
    }
    $cfiCode = [string](Get-SafeProp $claim 'ClaimFilingCode' (Get-SafeProp $ClaimSummary 'ClaimFilingIndicator' ''))
    $cfiLbl  = [string](Get-SafeProp $claim 'ClaimFilingLabel' '')
    $pos     = [string](Get-SafeProp $claim 'PlaceOfService' (Get-SafeProp $ClaimSummary 'PlaceOfService' ''))
    $freqC   = [string](Get-SafeProp $claim 'FrequencyCode' (Get-SafeProp $ClaimSummary 'FrequencyCode' ''))
    $freqL   = [string](Get-SafeProp $claim 'FrequencyLabel' (Get-SafeProp $ClaimSummary 'FrequencyLabel' ''))
    [void]$sb.AppendLine("  Payer ICN (CLP07)   : $(if ($icn) { $icn } else { '—' })")
    [void]$sb.AppendLine("  Filing Ind (CLP06)  : $(if ($cfiCode) { "$cfiCode$(if ($cfiLbl) { " ($cfiLbl)" })" } else { '—' })  |  Facility/Freq: POS=$(if ($pos) { $pos } else { '—' }) Freq=$(if ($freqC) { "$freqC ($freqL)" } else { '—' })")

    $cDates = @(Get-SafeProp $claim 'Dates' @())
    if ($cDates.Count -gt 0) {
        $dStrs = @($cDates | ForEach-Object { "$(Get-SafeProp $_ 'Label' (Get-SafeProp $_ 'Qualifier')) ($(Get-SafeProp $_ 'Qualifier')): $(Get-SafeProp $_ 'Formatted')" })
        [void]$sb.AppendLine("  Claim Dates (DTM)   : $($dStrs -join '  |  ')")
    }
    $cRefs = @(Get-SafeProp $claim 'References' @())
    if ($cRefs.Count -gt 0) {
        $rStrs = @($cRefs | ForEach-Object { "$(Get-SafeProp $_ 'Label' (Get-SafeProp $_ 'Qualifier')) ($(Get-SafeProp $_ 'Qualifier')): $(Get-SafeProp $_ 'Value')" })
        [void]$sb.AppendLine("  Claim Refs (REF)    : $($rStrs -join '  |  ')")
    }
    $cAmts = @(Get-SafeProp $claim 'Amounts' @())
    if ($cAmts.Count -gt 0) {
        $aStrs = @($cAmts | ForEach-Object { ("{0} ({1}): {2:C2}" -f (Get-SafeProp $_ 'Label' (Get-SafeProp $_ 'Qualifier')), (Get-SafeProp $_ 'Qualifier'), [decimal](Get-SafeProp $_ 'Amount' 0)) })
        [void]$sb.AppendLine("  Claim Amounts (AMT) : $($aStrs -join '  |  ')")
    }
    $cCas = @(Get-SafeProp $claim 'Adjustments' @())
    if ($cCas.Count -gt 0) {
        $ccStrs = @($cCas | ForEach-Object { Format-EobCasLine -Adj $_ })
        [void]$sb.AppendLine("  Claim CAS (2100)    : $($ccStrs -join '  ;  ')")
    }
    $moa = Get-SafeProp $claim 'MOA' $null
    if ($null -ne $moa) {
        $mBits = [System.Collections.Generic.List[string]]::new()
        $rr = [string](Get-SafeProp $moa 'ReimbursementRate' '')
        $hp = [string](Get-SafeProp $moa 'HcpcsPayableAmount' '')
        if ($rr) { $mBits.Add("ReimbRate:$rr%") }
        if ($hp) { $mBits.Add("HCPCSPayable:$hp") }
        foreach ($mr in @(Get-SafeProp $moa 'RemarkCodes' @())) { $mBits.Add((Format-EobRarcLine -Rem $mr)) }
        if ($mBits.Count -gt 0) { [void]$sb.AppendLine("  MOA Outpatient Adj  : $($mBits -join '  |  ')") }
    }
    $mia = Get-SafeProp $claim 'MIA' $null
    if ($null -ne $mia) {
        $miBits = [System.Collections.Generic.List[string]]::new()
        foreach ($mr in @(Get-SafeProp $mia 'RemarkCodes' @())) { $miBits.Add((Format-EobRarcLine -Rem $mr)) }
        $covDays = [string](Get-SafeProp $mia 'CoveredDaysOrVisits' '')
        if ($covDays) { $miBits.Add("CoveredDays:$covDays") }
        if ($miBits.Count -gt 0) { [void]$sb.AppendLine("  MIA Inpatient Adj   : $($miBits -join '  |  ')") }
    }
    if ($warns.Count -gt 0) {
        [void]$sb.AppendLine("  Parse Warnings      : $($warns -join ' ; ')")
    }

    # Service Lines
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- SERVICE LINE ADJUDICATION (LOOP 2110) [$($lines.Count) line(s)] ---")
    if ($lines.Count -eq 0) {
        [void]$sb.AppendLine("  (No service lines reported on this claim.)")
    } else {
        foreach ($sl in $lines) {
            $ln   = Get-SafeProp $sl 'LineNumber' ''
            $dos  = [string](Get-SafeProp $sl 'ServiceDate' '')
            $proc = [string](Get-SafeProp $sl 'ProcedureCode' '')
            $mods = @(Get-SafeProp $sl 'Modifiers' @())
            $procStr = if ($mods.Count -gt 0) { "$proc ($($mods -join ','))" } else { $proc }
            $subProc = [string](Get-SafeProp $sl 'SubmittedProcedureCode' '')
            if ($subProc -and $subProc -ne $proc) { $procStr += " [Sub:$subProc]" }

            $pU = if (Test-EobHasKey -Obj $sl -Key 'PaidUnits') { Format-EobDecimalCompact ([decimal](Get-SafeProp $sl 'PaidUnits' 0)) } else { '' }
            $oU = if (Test-EobHasKey -Obj $sl -Key 'OriginalUnits') { Format-EobDecimalCompact ([decimal](Get-SafeProp $sl 'OriginalUnits' 0)) } else { '' }
            $uStr = if ($pU -and $oU -and $pU -ne $oU) { "$pU/$oU" } elseif ($pU) { $pU } elseif ($oU) { $oU } else { '—' }

            $lb   = [decimal](Get-SafeProp $sl 'BilledAmount' 0)
            $la   = if (Test-EobHasKey -Obj $sl -Key 'AllowedAmount') { "{0:C2}" -f [decimal](Get-SafeProp $sl 'AllowedAmount' 0) } else { '—' }
            $lp   = [decimal](Get-SafeProp $sl 'PaidAmount' 0)
            $lpr  = [decimal](Get-SafeProp $sl 'PatRespAmount' 0)
            $loth = [decimal](Get-SafeProp $sl 'OtherAdjAmount' 0)
            $lCas = @(@(Get-SafeProp $sl 'Adjustments' @()) | ForEach-Object { Format-EobCasLine -Adj $_ }) -join ' ; '
            $lRem = @(@(Get-SafeProp $sl 'Remarks' @()) | ForEach-Object { Format-EobRarcLine -Rem $_ }) -join ' ; '

            [void]$sb.AppendLine(("  #{0,-2} | {1,-10} | {2,-18} | Qty:{3,-5} | Billed:{4,9:C2} | Allow:{5,9} | Paid:{6,9:C2} | PR:{7,8:C2} | Oth:{8,9:C2}" -f `
                $ln, $dos, $procStr, $uStr, $lb, $la, $lp, $lpr, $loth))
            if ($lCas) { [void]$sb.AppendLine("        CAS : $lCas") }
            if ($lRem) { [void]$sb.AppendLine("        RARC: $lRem") }
        }
        $sumAllowStr = if ($fin.HasLineAllowed) { "{0:C2}" -f $fin.SumLineAllowed } else { '—' }
        [void]$sb.AppendLine(("  Line Totals -> Billed: {0:C2} | Allowed: {1} | Paid: {2:C2} | PatResp: {3:C2} | CO/OA/PI: {4:C2}" -f `
            $fin.SumLineBilled, $sumAllowStr, $fin.SumLinePaid, $fin.SumLinePatResp, $fin.SumLineOtherAdj))
    }

    # Check-Level PLB & Reconciliation
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- CHECK-LEVEL PLB ADJUSTMENTS & RECONCILIATION ---")
    $sumPlbLocal = [decimal]0
    foreach ($pi in $plbs) { $sumPlbLocal += [decimal](Get-SafeProp $pi 'Amount' 0) }
    if ($null -ne $CheckSummary) {
        $chkSumPaid = [decimal](Get-SafeProp $CheckSummary 'SumClaimPaid' 0)
        $chkSumPlb  = [decimal](Get-SafeProp $CheckSummary 'SumPlb' $sumPlbLocal)
        $chkBpr     = [decimal](Get-SafeProp $CheckSummary 'CheckAmount' $chkTotal)
        $expChk     = $chkSumPaid - $chkSumPlb
        $chkDiff    = [Math]::Round(($expChk - $chkBpr), 2)
        $chkStatus  = if ([Math]::Abs($chkDiff) -le [decimal]0.005) { 'CHECK BALANCED' } else { ("CHECK VARIANCE {0:C2}" -f $chkDiff) }
        [void]$sb.AppendLine(("  Check Math  : Sum(CLP04) {0:C2} - Sum(PLB) {1:C2} = {2:C2} vs BPR02 {3:C2} [{4}]" -f `
            $chkSumPaid, $chkSumPlb, $expChk, $chkBpr, $chkStatus))
    }
    [void]$sb.AppendLine(("  Check PLBs  : {0} item(s), Total PLB: {1:C2}, Linked to Invoice {2}: {3}" -f `
        $plbs.Count, $sumPlbLocal, $invoice, $linked.Count))
    foreach ($lp in $linked) {
        [void]$sb.AppendLine(("    * [THIS CLAIM] {0} ({1}) | Ref: {2} | Amt: {3:C2} | Fiscal: {4}" -f `
            (Get-SafeProp $lp 'ReasonCode'), (Get-SafeProp $lp 'ReasonLabel'), (Get-SafeProp $lp 'ReferenceId'), `
            [decimal](Get-SafeProp $lp 'Amount' 0), (Get-SafeProp $lp 'FiscalPeriodDate')))
    }

    return $sb.ToString()
}

#endregion

#region WinForms Layout Helpers (Pure PS 5.1, Zero Closure Dependencies)

function New-EobCard {
    param(
        [string]$Title,
        [System.Drawing.Font]$HeaderFont,
        [System.Drawing.Color]$HeaderBg,
        [System.Drawing.Color]$HeaderFg,
        [System.Drawing.Color]$BorderColor,
        [System.Windows.Forms.Control]$RightHeaderControl = $null
    )

    $outer = [System.Windows.Forms.Panel]::new()
    $outer.BackColor = $BorderColor
    $outer.Padding = [System.Windows.Forms.Padding]::new(1)
    $outer.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)
    $outer.Dock = [System.Windows.Forms.DockStyle]::Fill
    $outer.AutoSize = $true
    $outer.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    $inner = [System.Windows.Forms.Panel]::new()
    $inner.BackColor = [System.Drawing.Color]::White
    $inner.Dock = [System.Windows.Forms.DockStyle]::Top
    $inner.AutoSize = $true
    $inner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    $header = [System.Windows.Forms.Panel]::new()
    $header.Dock = [System.Windows.Forms.DockStyle]::Top
    $header.Height = 32
    $header.BackColor = $HeaderBg
    $header.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblTitle = [System.Windows.Forms.Label]::new()
    $lblTitle.Text = $Title
    $lblTitle.Font = $HeaderFont
    $lblTitle.ForeColor = $HeaderFg
    $lblTitle.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblTitle.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblTitle.AutoEllipsis = $true

    $header.Controls.Add($lblTitle)
    if ($null -ne $RightHeaderControl) {
        $header.Controls.Add($RightHeaderControl)
    }

    $divider = [System.Windows.Forms.Panel]::new()
    $divider.Dock = [System.Windows.Forms.DockStyle]::Top
    $divider.Height = 1
    $divider.BackColor = $BorderColor

    $body = [System.Windows.Forms.Panel]::new()
    $body.Dock = [System.Windows.Forms.DockStyle]::Top
    $body.AutoSize = $true
    $body.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $body.BackColor = [System.Drawing.Color]::White
    $body.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 8)

    # Reverse Dock=Top order
    $inner.Controls.Add($body)
    $inner.Controls.Add($divider)
    $inner.Controls.Add($header)
    $outer.Controls.Add($inner)

    return [PSCustomObject]@{
        Card       = $outer
        Inner      = $inner
        Header     = $header
        TitleLabel = $lblTitle
        Body       = $body
    }
}

function New-EobFieldBox {
    param(
        [string]$BoxLabel,
        [AllowNull()][AllowEmptyString()][string]$ValueText,
        [System.Drawing.Font]$LabelFont,
        [System.Drawing.Font]$ValueFont,
        [System.Drawing.Color]$LabelFg,
        [System.Drawing.Color]$ValueFg,
        [System.Drawing.Color]$EmptyFg,
        [System.Drawing.Color]$BackColor = [System.Drawing.Color]::White,
        [switch]$HighlightBorder
    )

    $pnl = [System.Windows.Forms.Panel]::new()
    $pnl.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnl.AutoSize = $true
    $pnl.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnl.BackColor = $BackColor
    $pnl.Padding = [System.Windows.Forms.Padding]::new(6, 4, 6, 5)
    $pnl.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 3)
    if ($HighlightBorder) {
        $pnl.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    }

    $isEmpty = [string]::IsNullOrWhiteSpace($ValueText)
    $displayVal = if ($isEmpty) { '—' } else { $ValueText }

    $lblVal = [System.Windows.Forms.Label]::new()
    $lblVal.Text = $displayVal
    $lblVal.Font = $ValueFont
    $lblVal.ForeColor = if ($isEmpty) { $EmptyFg } else { $ValueFg }
    $lblVal.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblVal.AutoSize = $true
    $lblVal.Padding = [System.Windows.Forms.Padding]::new(0, 1, 0, 0)

    $lblKey = [System.Windows.Forms.Label]::new()
    $lblKey.Text = $BoxLabel
    $lblKey.Font = $LabelFont
    $lblKey.ForeColor = $LabelFg
    $lblKey.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblKey.AutoSize = $true

    $pnl.Controls.Add($lblVal)
    $pnl.Controls.Add($lblKey)

    return [PSCustomObject]@{
        Panel      = $pnl
        KeyLabel   = $lblKey
        ValueLabel = $lblVal
    }
}

function New-EobKpiTile {
    param(
        [string]$Title,
        [string]$ValueText,
        [string]$SubText,
        [System.Drawing.Font]$TitleFont,
        [System.Drawing.Font]$ValueFont,
        [System.Drawing.Font]$SubFont,
        [System.Drawing.Color]$BackColor,
        [System.Drawing.Color]$BorderColor,
        [System.Drawing.Color]$TitleColor,
        [System.Drawing.Color]$ValueColor,
        [System.Drawing.Color]$SubColor
    )

    $outer = [System.Windows.Forms.Panel]::new()
    $outer.BackColor = $BorderColor
    $outer.Padding = [System.Windows.Forms.Padding]::new(1)
    $outer.Margin = [System.Windows.Forms.Padding]::new(4, 2, 4, 2)
    $outer.Dock = [System.Windows.Forms.DockStyle]::Fill
    $outer.MinimumSize = [System.Drawing.Size]::new(0, 74)

    $inner = [System.Windows.Forms.Panel]::new()
    $inner.BackColor = $BackColor
    $inner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $inner.Padding = [System.Windows.Forms.Padding]::new(8, 6, 8, 6)

    $lblSub = [System.Windows.Forms.Label]::new()
    $lblSub.Text = $SubText
    $lblSub.Font = $SubFont
    $lblSub.ForeColor = $SubColor
    $lblSub.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblSub.AutoSize = $true
    $lblSub.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $lblVal = [System.Windows.Forms.Label]::new()
    $lblVal.Text = $ValueText
    $lblVal.Font = $ValueFont
    $lblVal.ForeColor = $ValueColor
    $lblVal.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblVal.AutoSize = $true
    $lblVal.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $lblTitle = [System.Windows.Forms.Label]::new()
    $lblTitle.Text = $Title
    $lblTitle.Font = $TitleFont
    $lblTitle.ForeColor = $TitleColor
    $lblTitle.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblTitle.AutoSize = $true

    $inner.Controls.Add($lblSub)
    $inner.Controls.Add($lblVal)
    $inner.Controls.Add($lblTitle)
    $outer.Controls.Add($inner)

    return [PSCustomObject]@{
        Tile       = $outer
        TitleLabel = $lblTitle
        ValueLabel = $lblVal
        SubLabel   = $lblSub
    }
}

function Add-EobColumnStack {
    param(
        [System.Windows.Forms.Panel]$TargetColumn,
        [System.Windows.Forms.Control[]]$FieldPanels
    )
    for ($i = $FieldPanels.Length - 1; $i -ge 0; $i--) {
        if ($null -ne $FieldPanels[$i]) {
            $TargetColumn.Controls.Add($FieldPanels[$i])
        }
    }
}

#endregion

#region Context-Driven Controller Functions (Exported & Internal)

function Invoke-X12EobResizeLinesGrid {
    param([Parameter(Mandatory)]$Ctx)

    $dgv = $Ctx.LinesGrid
    if ($null -eq $dgv -or -not $dgv.Visible) { return }

    $rowCount = $dgv.Rows.Count
    if ($rowCount -eq 0) {
        $dgv.Height = 100
        return
    }

    $totalRowsH = 0
    for ($i = 0; $i -lt $rowCount; $i++) {
        $rh = $dgv.Rows[$i].Height
        if ($rh -lt 24) { $rh = 24 }
        $totalRowsH += $rh
    }
    $desiredH = $dgv.ColumnHeadersHeight + $totalRowsH + 20
    $clampedH = [Math]::Max(100, [Math]::Min(380, $desiredH))
    if ($dgv.Height -ne $clampedH) {
        $dgv.Height = $clampedH
    }
}

function Invoke-X12EobSyncCardWidths {
    param([Parameter(Mandatory)]$Ctx)

    $scrollHost = $Ctx.ScrollHost
    $tlp        = $Ctx.CardsTable
    if ($null -eq $scrollHost -or $null -eq $tlp) { return }

    $sbW     = [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $targetW = [Math]::Max(880, $scrollHost.ClientSize.Width - 28 - $sbW)

    $tlp.SuspendLayout()
    try {
        if ($tlp.ColumnStyles.Count -gt 0) {
            $tlp.ColumnStyles[0].SizeType = [System.Windows.Forms.SizeType]::Absolute
            $tlp.ColumnStyles[0].Width    = [single]$targetW
        }
        $tlp.Width = $targetW
    } finally {
        $tlp.ResumeLayout($true)
    }

    Invoke-X12EobResizeLinesGrid -Ctx $Ctx
}

function Invoke-X12EobRenderLineExtras {
    param([Parameter(Mandatory)]$Ctx)

    $dgv = $Ctx.LinesGrid
    $pnl = $Ctx.LineExtrasPanel
    $lbl = $Ctx.LineExtrasLabel
    if ($null -eq $dgv -or $null -eq $pnl -or $null -eq $lbl) { return }

    if (-not $dgv.Visible -or $dgv.SelectedRows.Count -eq 0) {
        $pnl.Visible = $false
        $lbl.Text = ''
        return
    }

    $sl = $dgv.SelectedRows[0].Tag
    if ($null -eq $sl) {
        $pnl.Visible = $false
        $lbl.Text = ''
        return
    }

    $parts = [System.Collections.Generic.List[string]]::new()
    $lnNum = [string](Get-SafeProp $sl 'LineNumber' '')

    $procDesc = [string](Get-SafeProp $sl 'ProcedureDescription' '')
    if ($procDesc) { $parts.Add("Procedure Description: $procDesc") }

    $revCd = [string](Get-SafeProp $sl 'RevenueCode' '')
    if ($revCd) { $parts.Add("Revenue Code (SVC04): $revCd") }

    # Line References (REF*6R Line Control #, REF*HPI, etc.)
    $lRefs = @(Get-SafeProp $sl 'References' @())
    if ($lRefs.Count -gt 0) {
        $refBits = [System.Collections.Generic.List[string]]::new()
        foreach ($rf in $lRefs) {
            $rq = [string](Get-SafeProp $rf 'Qualifier' '')
            $rl = [string](Get-SafeProp $rf 'Label' $rq)
            $rv = [string](Get-SafeProp $rf 'Value' '')
            if ($rv) { $refBits.Add("$rl ($rq): $rv") }
        }
        if ($refBits.Count -gt 0) {
            $parts.Add("Line References (REF): $($refBits -join '  |  ')")
        }
    }

    # Extra Line Amounts (all AMT, especially non-B6)
    $lAmts = @(Get-SafeProp $sl 'Amounts' @())
    if ($lAmts.Count -gt 0) {
        $extraAmtBits = [System.Collections.Generic.List[string]]::new()
        foreach ($am in $lAmts) {
            $aq = [string](Get-SafeProp $am 'Qualifier' '')
            if ($aq -eq 'B6') { continue }
            $al = [string](Get-SafeProp $am 'Label' $aq)
            $av = [decimal](Get-SafeProp $am 'Amount' 0)
            $extraAmtBits.Add(("{0} ({1}): {2:C2}" -f $al, $aq, $av))
        }
        if ($extraAmtBits.Count -gt 0) {
            $parts.Add("Supplemental Amounts (AMT): $($extraAmtBits -join '  |  ')")
        }
    }

    # Line Quantities (QTY)
    $lQtys = @(Get-SafeProp $sl 'Quantities' @())
    if ($lQtys.Count -gt 0) {
        $qBits = [System.Collections.Generic.List[string]]::new()
        foreach ($qt in $lQtys) {
            $qq = [string](Get-SafeProp $qt 'Qualifier' '')
            $ql = [string](Get-SafeProp $qt 'Label' $qq)
            $qv = Format-EobDecimalCompact ([decimal](Get-SafeProp $qt 'Quantity' 0))
            $qBits.Add("$ql ($qq): $qv")
        }
        if ($qBits.Count -gt 0) {
            $parts.Add("Supplemental Quantities (QTY): $($qBits -join '  |  ')")
        }
    }

    # Extra Line Dates beyond standard 472
    $lDates = @(Get-SafeProp $sl 'Dates' @())
    if ($lDates.Count -gt 1) {
        $dtBits = [System.Collections.Generic.List[string]]::new()
        foreach ($dt in $lDates) {
            $dq = [string](Get-SafeProp $dt 'Qualifier' '')
            $dl = [string](Get-SafeProp $dt 'Label' $dq)
            $df = [string](Get-SafeProp $dt 'Formatted' '')
            if ($df) { $dtBits.Add("$dl ($dq): $df") }
        }
        if ($dtBits.Count -gt 0) {
            $parts.Add("Line Dates (DTM): $($dtBits -join '  |  ')")
        }
    }

    # Line Math discrepancy notice
    $lineDiff = [decimal](Get-SafeProp $sl 'LineBalanceDiff' 0)
    if ([Math]::Abs($lineDiff) -gt [decimal]0.005) {
        $parts.Add(("Line Balance Diff (Billed - Paid - CAS): {0:C2}" -f $lineDiff))
    }

    if ($parts.Count -gt 0) {
        $lbl.Text = "Line #$lnNum Supplemental Details:`r`n  • " + ($parts -join "`r`n  • ")
        $pnl.Visible = $true
    } else {
        $lbl.Text = ''
        $pnl.Visible = $false
    }
}

function Invoke-X12EobTogglePlb {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if ($state.LinkedPlbCount -le 0) { return }
    $state.PlbExpanded = -not $state.PlbExpanded
    $Ctx.PlbBody.Visible = $state.PlbExpanded

    $arrow  = if ($state.PlbExpanded) { '▼' } else { '▶' }
    $action = if ($state.PlbExpanded) { 'Click to Collapse' } else { 'Click to Expand' }
    $Ctx.PlbHeaderBtn.Text = ("  {0}  Claim-Linked Provider Adjustments / PLB ({1} item(s) · Total: {2:C2})   [{3}]" -f `
        $arrow, $state.LinkedPlbCount, $state.LinkedPlbTotal, $action)

    Invoke-X12EobSyncCardWidths -Ctx $Ctx
}

function Invoke-X12EobRenderRawText {
    param([Parameter(Mandatory)]$Ctx)

    $mode = $Ctx.State.RawMode
    $Ctx.RawTextBox.Text = Get-EobRawText -ClaimDetail $Ctx.State.ClaimDetail -Mode $mode
    $Ctx.RawTextBox.SelectionStart = 0
    $Ctx.RawTextBox.ScrollToCaret()
}

function Invoke-X12EobSetViewMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Ctx,
        [Parameter(Mandatory)][ValidateSet('Details', 'X12')][string]$Mode
    )

    $state = $Ctx.State
    $isX12 = ($Mode -eq 'X12')
    $state.ViewMode   = $Mode
    $state.RawVisible = $isX12

    $Ctx.SplitContent.Panel1Collapsed = $isX12
    $Ctx.SplitContent.Panel2Collapsed = (-not $isX12)

    $actBg = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $actFg = [System.Drawing.Color]::White
    $inBg  = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $inFg  = [System.Drawing.Color]::FromArgb(203, 213, 225)

    if ($null -ne $Ctx.BtnModeDetails -and $null -ne $Ctx.BtnModeX12) {
        if (-not $isX12) {
            $Ctx.BtnModeDetails.BackColor = $actBg
            $Ctx.BtnModeDetails.ForeColor = $actFg
            $Ctx.BtnModeX12.BackColor     = $inBg
            $Ctx.BtnModeX12.ForeColor     = $inFg
        } else {
            $Ctx.BtnModeDetails.BackColor = $inBg
            $Ctx.BtnModeDetails.ForeColor = $inFg
            $Ctx.BtnModeX12.BackColor     = $actBg
            $Ctx.BtnModeX12.ForeColor     = $actFg
        }
    }

    if ($isX12) {
        if ([string]::IsNullOrEmpty($Ctx.RawTextBox.Text)) {
            Invoke-X12EobRenderRawText -Ctx $Ctx
        }
    } else {
        Invoke-X12EobSyncCardWidths -Ctx $Ctx
    }
}

function Invoke-X12EobToggleRaw {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ctx)

    $nextMode = if ($Ctx.State.RawVisible) { 'Details' } else { 'X12' }
    Invoke-X12EobSetViewMode -Ctx $Ctx -Mode $nextMode
}

#endregion

#region Form Builder & Launcher (Exported)

function New-X12EobForm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ClaimSummary,
        [Parameter(Mandatory)]
        $ClaimDetail,
        $CheckSummary = $null
    )

    [System.Windows.Forms.Application]::EnableVisualStyles()

    # Core extracted structures
    $claim      = Get-SafeProp $ClaimDetail 'Claim' $null
    $payHdr     = Get-SafeProp $ClaimDetail 'PaymentHeader' $null
    $bpr        = Get-SafeProp $payHdr 'BPR' $null
    $trn        = Get-SafeProp $payHdr 'TRN' $null
    $payer      = Get-SafeProp $ClaimDetail 'Payer' $null
    $provSum    = Get-SafeProp $ClaimDetail 'ProviderSummary' $null
    $entities   = Get-SafeProp $claim 'Entities' $null
    $lines      = @(Get-SafeProp $ClaimDetail 'ServiceLines' @())
    $checkPlbs  = @(Get-SafeProp $ClaimDetail 'CheckPlbAdjustments' @())
    $linkedPlbs = @(Get-SafeProp $ClaimDetail 'LinkedPlbAdjustments' @())
    $parseWarns = @(Get-SafeProp $ClaimDetail 'ParseWarnings' @())

    $fin       = Get-EobFinancialMetrics -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail
    $payeeInfo = Get-EobPayeeInfo -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail -CheckSummary $CheckSummary

    $invoice   = [string](Get-SafeProp $claim 'Invoice' (Get-SafeProp $ClaimSummary 'Invoice' ''))
    $stCode    = [string](Get-SafeProp $claim 'ClaimStatusCode' (Get-SafeProp $ClaimSummary 'ClaimStatusCode' ''))
    $stLabel   = [string](Get-SafeProp $claim 'ClaimStatusLabel' (Get-SafeProp $ClaimSummary 'ClaimStatusLabel' ''))
    if ([string]::IsNullOrWhiteSpace($stLabel) -and $stCode -and (Get-Command -Name 'Get-X12ClpStatusLabel' -ErrorAction SilentlyContinue)) {
        $stLabel = Get-X12ClpStatusLabel $stCode
    }
    $icn       = [string](Get-SafeProp $claim 'ICN' (Get-SafeProp $ClaimSummary 'ICN' ''))
    $traceNo   = [string](Get-SafeProp $trn 'TraceNumber' (Get-SafeProp $CheckSummary 'TraceNumber' (Get-SafeProp $ClaimSummary 'TraceNumber' '')))
    $fileName  = [string](Get-SafeProp $ClaimSummary 'FileName' '')

    $qcEnt     = Get-SafeProp $entities 'QC' $null
    $patName   = [string](Get-SafeProp $qcEnt 'FormattedName' (Get-SafeProp $ClaimSummary 'PatientName' ''))

    $plbTotal = [decimal]0
    foreach ($pi in $checkPlbs) {
        if ($null -ne $pi) { $plbTotal += [decimal](Get-SafeProp $pi 'Amount' 0) }
    }
    $linkedPlbTotal = [decimal]0
    foreach ($lp in $linkedPlbs) {
        if ($null -ne $lp) { $linkedPlbTotal += [decimal](Get-SafeProp $lp 'Amount' 0) }
    }

    $statusVis = Get-EobStatusVisual `
        -StatusCode  $stCode `
        -StatusLabel $stLabel `
        -TotalPaid   $fin.Paid `
        -TotalCharge $fin.Billed `
        -PatientResp $fin.PatResp

    # Palette & Disposable Resources
    $disposables = [System.Collections.Generic.List[System.IDisposable]]::new()

    $fontRegular   = [System.Drawing.Font]::new('Segoe UI', 9.0)
    $fontBold      = [System.Drawing.Font]::new('Segoe UI', 9.0, [System.Drawing.FontStyle]::Bold)
    $fontTitle     = [System.Drawing.Font]::new('Segoe UI', 12.0, [System.Drawing.FontStyle]::Bold)
    $fontPaidCall  = [System.Drawing.Font]::new('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $fontSubTitle  = [System.Drawing.Font]::new('Segoe UI', 8.5)
    $fontBadge     = [System.Drawing.Font]::new('Segoe UI', 8.25, [System.Drawing.FontStyle]::Bold)
    $fontCardHdr   = [System.Drawing.Font]::new('Segoe UI', 9.25, [System.Drawing.FontStyle]::Bold)
    $fontBoxLbl    = [System.Drawing.Font]::new('Segoe UI', 7.5, [System.Drawing.FontStyle]::Bold)
    $fontBoxVal    = [System.Drawing.Font]::new('Segoe UI', 9.0)
    $fontBoxValBld = [System.Drawing.Font]::new('Segoe UI', 9.0, [System.Drawing.FontStyle]::Bold)
    $fontKpiVal    = [System.Drawing.Font]::new('Segoe UI', 12.0, [System.Drawing.FontStyle]::Bold)
    $fontKpiSub    = [System.Drawing.Font]::new('Segoe UI', 7.75)
    $fontMono      = [System.Drawing.Font]::new('Consolas', 8.75)

    foreach ($f in @(
        $fontRegular, $fontBold, $fontTitle, $fontPaidCall, $fontSubTitle, $fontBadge,
        $fontCardHdr, $fontBoxLbl, $fontBoxVal, $fontBoxValBld, $fontKpiVal, $fontKpiSub, $fontMono
    )) { $disposables.Add($f) }

    $clrSlate900   = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $clrSlate800   = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $clrSlate700   = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $clrSlate500   = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $clrSlate400   = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $clrSlate300   = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $clrSlate200   = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $clrSlate100   = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $clrSlate50    = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $clrBlue50     = [System.Drawing.Color]::FromArgb(239, 246, 255)
    $clrBlue200    = [System.Drawing.Color]::FromArgb(191, 219, 254)
    $clrBlue600    = [System.Drawing.Color]::FromArgb(37, 99, 235)
    $clrBlue900    = [System.Drawing.Color]::FromArgb(30, 58, 138)
    $clrEmerald100 = [System.Drawing.Color]::FromArgb(220, 252, 231)
    $clrEmerald300 = [System.Drawing.Color]::FromArgb(134, 239, 172)
    $clrEmerald800 = [System.Drawing.Color]::FromArgb(22, 101, 52)
    $clrRed100     = [System.Drawing.Color]::FromArgb(254, 226, 226)
    $clrRed300     = [System.Drawing.Color]::FromArgb(252, 165, 165)
    $clrRed800     = [System.Drawing.Color]::FromArgb(153, 27, 27)
    $clrAmber100   = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $clrAmber500   = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $clrAmber800   = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $clrYellow50   = [System.Drawing.Color]::FromArgb(254, 252, 232)

    $state = @{
        ClaimSummary          = $ClaimSummary
        ClaimDetail           = $ClaimDetail
        CheckSummary          = $CheckSummary
        Financials            = $fin
        PlbExpanded           = $false   # STRICT: collapsed by default!
        PlbCount              = $checkPlbs.Count
        LinkedPlbCount        = $linkedPlbs.Count
        PlbTotal              = $plbTotal
        LinkedPlbTotal        = $linkedPlbTotal
        ViewMode              = 'Details'
        RawVisible            = $false   # STRICT: Panel2 collapsed by default!
        RawMode               = 'ClaimOnly'
        SuppressLineSelection = $false
        Disposables           = $disposables
    }

    #region 1. Window Shell
    $form = [System.Windows.Forms.Form]::new()
    $form.Text = "EOB Remittance View — Invoice $invoice"
    $form.Size = [System.Drawing.Size]::new(1220, 860)
    $form.MinimumSize = [System.Drawing.Size]::new(960, 640)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.Font = $fontRegular
    $form.BackColor = $clrSlate50
    $form.KeyPreview = $true
    try {
        $appIconPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'assets\app.ico'
        if (Test-Path -LiteralPath $appIconPath) {
            $icoBytes = [System.IO.File]::ReadAllBytes($appIconPath)
            $icoMs    = [System.IO.MemoryStream]::new($icoBytes)
            try {
                $form.Icon = [System.Drawing.Icon]::new($icoMs)
            } finally {
                $icoMs.Dispose()
            }
        }
    } catch { }
    #endregion

    #region 2. Top Header Bar (pnlEobHeader, Height 56, Slate 800 #1E293B)
    $pnlEobHeader = [System.Windows.Forms.Panel]::new()
    $pnlEobHeader.Name = 'pnlEobHeader'
    $pnlEobHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlEobHeader.Height = 56
    $pnlEobHeader.BackColor = $clrSlate800
    $pnlEobHeader.Padding = [System.Windows.Forms.Padding]::new(14, 6, 14, 6)

    $pnlHeaderLeft = [System.Windows.Forms.Panel]::new()
    $pnlHeaderLeft.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlHeaderLeft.BackColor = $clrSlate800

    $flpTitleRow = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpTitleRow.Location = [System.Drawing.Point]::new(0, 0)
    $flpTitleRow.AutoSize = $true
    $flpTitleRow.WrapContents = $false
    $flpTitleRow.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpTitleRow.BackColor = $clrSlate800
    $flpTitleRow.Margin = [System.Windows.Forms.Padding]::new(0)
    $flpTitleRow.Padding = [System.Windows.Forms.Padding]::new(0)

    $lblInvoice = [System.Windows.Forms.Label]::new()
    $lblInvoice.Text = "Invoice: $invoice"
    $lblInvoice.Font = $fontTitle
    $lblInvoice.ForeColor = [System.Drawing.Color]::White
    $lblInvoice.AutoSize = $true
    $lblInvoice.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)

    $lblStatusBadge = [System.Windows.Forms.Label]::new()
    $lblStatusBadge.Text = $statusVis.Text
    $lblStatusBadge.Font = $fontBadge
    $lblStatusBadge.BackColor = $statusVis.BackColor
    $lblStatusBadge.ForeColor = $statusVis.ForeColor
    $lblStatusBadge.AutoSize = $true
    $lblStatusBadge.Padding = [System.Windows.Forms.Padding]::new(6, 2, 6, 2)
    $lblStatusBadge.Margin = [System.Windows.Forms.Padding]::new(0, 2, 12, 0)

    $lblPaidCallout = [System.Windows.Forms.Label]::new()
    $lblPaidCallout.Text = ("Plan Paid: {0:C2}" -f $fin.Paid)
    $lblPaidCallout.Font = $fontPaidCall
    $lblPaidCallout.ForeColor = if ($fin.Paid -gt [decimal]0) { $clrEmerald300 } else { $clrRed300 }
    $lblPaidCallout.AutoSize = $true
    $lblPaidCallout.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $flpTitleRow.Controls.AddRange(@($lblInvoice, $lblStatusBadge, $lblPaidCallout))

    $lblSubLine = [System.Windows.Forms.Label]::new()
    $lblSubLine.Text = ("{0}  |  Payer ICN: {1}  |  Check #: {2}  |  File: {3}" -f `
        $(if ($patName) { $patName } else { '(Unknown Patient)' }),
        $(if ($icn) { $icn } else { '—' }),
        $(if ($traceNo) { $traceNo } else { '—' }),
        $fileName)
    $lblSubLine.Font = $fontSubTitle
    $lblSubLine.ForeColor = $clrSlate300
    $lblSubLine.AutoSize = $true
    $lblSubLine.Location = [System.Drawing.Point]::new(1, 26)

    $pnlHeaderLeft.Controls.AddRange(@($flpTitleRow, $lblSubLine))

    # Right-docked FlowLayoutPanel for action buttons
    $flpHeaderBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpHeaderBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpHeaderBtns.AutoSize = $true
    $flpHeaderBtns.WrapContents = $false
    $flpHeaderBtns.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpHeaderBtns.Padding = [System.Windows.Forms.Padding]::new(8, 6, 0, 0)
    $flpHeaderBtns.BackColor = $clrSlate800

    $btnModeDetails = [System.Windows.Forms.Button]::new()
    $btnModeDetails.Text = 'Claim Details'
    $btnModeDetails.Size = [System.Drawing.Size]::new(98, 30)
    $btnModeDetails.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 0)
    $btnModeDetails.BackColor = $clrBlue600
    $btnModeDetails.ForeColor = [System.Drawing.Color]::White
    $btnModeDetails.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnModeDetails.FlatAppearance.BorderSize = 1
    $btnModeDetails.FlatAppearance.BorderColor = $clrBlue600
    $btnModeDetails.Font = $fontBold

    $btnRawToggle = [System.Windows.Forms.Button]::new()
    $btnRawToggle.Text = 'ANSI X12'
    $btnRawToggle.Size = [System.Drawing.Size]::new(86, 30)
    $btnRawToggle.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnRawToggle.BackColor = $clrSlate700
    $btnRawToggle.ForeColor = $clrSlate300
    $btnRawToggle.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRawToggle.FlatAppearance.BorderSize = 1
    $btnRawToggle.FlatAppearance.BorderColor = $clrSlate500
    $btnRawToggle.Font = $fontBold

    $btnCopySummary = [System.Windows.Forms.Button]::new()
    $btnCopySummary.Text = 'Copy Summary'
    $btnCopySummary.Size = [System.Drawing.Size]::new(112, 30)
    $btnCopySummary.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnCopySummary.BackColor = $clrSlate700
    $btnCopySummary.ForeColor = [System.Drawing.Color]::White
    $btnCopySummary.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopySummary.FlatAppearance.BorderSize = 0
    $btnCopySummary.Font = $fontBold

    $btnPrint = [System.Windows.Forms.Button]::new()
    $btnPrint.Text = 'Print...'
    $btnPrint.Size = [System.Drawing.Size]::new(76, 30)
    $btnPrint.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnPrint.BackColor = $clrSlate700
    $btnPrint.ForeColor = [System.Drawing.Color]::White
    $btnPrint.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPrint.FlatAppearance.BorderSize = 0

    $btnClose = [System.Windows.Forms.Button]::new()
    $btnClose.Text = 'Close'
    $btnClose.Size = [System.Drawing.Size]::new(72, 30)
    $btnClose.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnClose.BackColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnClose.ForeColor = [System.Drawing.Color]::White
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClose.FlatAppearance.BorderSize = 0

    $flpHeaderBtns.Controls.AddRange(@($btnModeDetails, $btnRawToggle, $btnCopySummary, $btnPrint, $btnClose))
    $pnlEobHeader.Controls.Add($pnlHeaderLeft)
    $pnlEobHeader.Controls.Add($flpHeaderBtns)
    #endregion

    #region 3. Check / EFT Remittance Banner (pnlCheckBanner, Height 52, Blue 50 #EFF6FF)
    $pnlCheckBannerWrap = [System.Windows.Forms.Panel]::new()
    $pnlCheckBannerWrap.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlCheckBannerWrap.Height = 53
    $pnlCheckBannerWrap.BackColor = $clrBlue200
    $pnlCheckBannerWrap.Padding = [System.Windows.Forms.Padding]::new(0, 0, 0, 1)

    $pnlCheckBanner = [System.Windows.Forms.Panel]::new()
    $pnlCheckBanner.Name = 'pnlCheckBanner'
    $pnlCheckBanner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlCheckBanner.BackColor = $clrBlue50
    $pnlCheckBanner.Padding = [System.Windows.Forms.Padding]::new(14, 5, 14, 5)

    $tlpBanner = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpBanner.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpBanner.ColumnCount = 2
    $tlpBanner.RowCount = 1
    $tlpBanner.BackColor = $clrBlue50
    $tlpBanner.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlpBanner.Padding = [System.Windows.Forms.Padding]::new(0)
    [void]$tlpBanner.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 55))
    [void]$tlpBanner.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 45))
    [void]$tlpBanner.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Percent, 100))

    $payerName = [string](Get-SafeProp $payer 'Name' (Get-SafeProp $CheckSummary 'PayerName' (Get-SafeProp $ClaimSummary 'PayerName' '(Unknown Payer)')))
    $payerId   = [string](Get-SafeProp $payer 'Id' (Get-SafeProp $CheckSummary 'PayerId' (Get-SafeProp $ClaimSummary 'PayerId' '')))
    if ([string]::IsNullOrWhiteSpace($payerId)) {
        foreach ($pr in @(Get-SafeProp $payer 'References' @())) {
            if ([string](Get-SafeProp $pr 'Qualifier' '') -eq '2U') {
                $payerId = [string](Get-SafeProp $pr 'Value' '')
                break
            }
        }
    }

    $payMethodCode  = [string](Get-SafeProp $bpr 'PaymentMethod' (Get-SafeProp $CheckSummary 'PaymentMethod' (Get-SafeProp $ClaimSummary 'PaymentMethod' '')))
    $payMethodLabel = [string](Get-SafeProp $bpr 'PaymentMethodLabel' (Get-SafeProp $CheckSummary 'PaymentMethodLabel' ''))
    if ([string]::IsNullOrWhiteSpace($payMethodLabel) -and $payMethodCode) {
        if (Get-Command -Name 'Get-X12BprPaymentMethodLabel' -ErrorAction SilentlyContinue) {
            $payMethodLabel = Get-X12BprPaymentMethodLabel $payMethodCode
        } else {
            $payMethodLabel = $payMethodCode
        }
    }
    $credDeb    = [string](Get-SafeProp $bpr 'CreditDebit' (Get-SafeProp $CheckSummary 'CreditDebit' ''))
    $bprCheck   = [decimal](Get-SafeProp $bpr 'CheckAmount' (Get-SafeProp $CheckSummary 'CheckAmount' (Get-SafeProp $ClaimSummary 'CheckAmount' 0)))
    $payDate    = [string](Get-SafeProp $bpr 'PaymentDate' (Get-SafeProp $CheckSummary 'PaymentDate' (Get-SafeProp $ClaimSummary 'PaymentDate' '')))
    $prodDate   = [string](Get-SafeProp $payHdr 'ProductionDate' (Get-SafeProp $CheckSummary 'ProductionDate' ''))

    # Left side: 1000A Payer + 1000B Payee
    $pnlBannerLeft = [System.Windows.Forms.Panel]::new()
    $pnlBannerLeft.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBannerLeft.BackColor = $clrBlue50

    $lblBannerPayer = [System.Windows.Forms.Label]::new()
    $lblBannerPayer.Text = "Payer: $payerName$(if ($payerId) { "  [ID: $payerId]" })"
    $lblBannerPayer.Font = $fontBold
    $lblBannerPayer.ForeColor = $clrBlue900
    $lblBannerPayer.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblBannerPayer.Height = 20
    $lblBannerPayer.AutoEllipsis = $true

    $payeeLineText = if ($payeeInfo.HasAny) {
        $pParts = [System.Collections.Generic.List[string]]::new()
        $pParts.Add($(if ($payeeInfo.Name) { $payeeInfo.Name } else { '(Unnamed Payee)' }))
        if ($payeeInfo.Id)    { $pParts.Add("NPI/ID: $($payeeInfo.Id)") }
        if ($payeeInfo.TaxId) { $pParts.Add("Tax ID: $($payeeInfo.TaxId)") }
        "Payee: $($pParts -join '  |  ')"
    } else {
        'Payee: (Not specified in remittance header)'
    }

    $lblBannerPayee = [System.Windows.Forms.Label]::new()
    $lblBannerPayee.Text = $payeeLineText
    $lblBannerPayee.Font = $fontSubTitle
    $lblBannerPayee.ForeColor = $clrSlate700
    $lblBannerPayee.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblBannerPayee.AutoEllipsis = $true

    $pnlBannerLeft.Controls.Add($lblBannerPayee)
    $pnlBannerLeft.Controls.Add($lblBannerPayer)

    # Right side: Method/Check #/CheckTotal + Paid/Production Dates
    $pnlBannerRight = [System.Windows.Forms.Panel]::new()
    $pnlBannerRight.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBannerRight.BackColor = $clrBlue50

    $methodStr = if ($payMethodLabel) { $payMethodLabel } elseif ($payMethodCode) { $payMethodCode } else { 'Remittance' }
    if ($credDeb) { $methodStr = "$methodStr ($credDeb)" }

    $lblBannerCheck = [System.Windows.Forms.Label]::new()
    $lblBannerCheck.Text = ("{0} · Check #: {1} · Check Total: {2:C2}" -f `
        $methodStr, $(if ($traceNo) { $traceNo } else { '—' }), $bprCheck)
    $lblBannerCheck.Font = $fontBold
    $lblBannerCheck.ForeColor = $clrBlue900
    $lblBannerCheck.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblBannerCheck.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblBannerCheck.Height = 20
    $lblBannerCheck.AutoEllipsis = $true

    $lblBannerDates = [System.Windows.Forms.Label]::new()
    $lblBannerDates.Text = "Paid Date: $(if ($payDate) { $payDate } else { '—' })  |  Production Date: $(if ($prodDate) { $prodDate } else { '—' })"
    $lblBannerDates.Font = $fontSubTitle
    $lblBannerDates.ForeColor = $clrSlate700
    $lblBannerDates.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblBannerDates.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblBannerDates.AutoEllipsis = $true

    $pnlBannerRight.Controls.Add($lblBannerDates)
    $pnlBannerRight.Controls.Add($lblBannerCheck)

    $tlpBanner.Controls.Add($pnlBannerLeft, 0, 0)
    $tlpBanner.Controls.Add($pnlBannerRight, 1, 0)
    $pnlCheckBanner.Controls.Add($tlpBanner)
    $pnlCheckBannerWrap.Controls.Add($pnlCheckBanner)
    #endregion

    #region 4. Main SplitContainer (Explicit Size BEFORE MinSize/SplitterDistance/Dock!)
    $splitEobContent = [System.Windows.Forms.SplitContainer]::new()
    $splitEobContent.Name = 'splitEobContent'
    $splitEobContent.Size = [System.Drawing.Size]::new(1200, 720)
    $splitEobContent.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $splitEobContent.SplitterWidth = 6
    $splitEobContent.Panel1MinSize = 220
    $splitEobContent.Panel2MinSize = 150
    $splitEobContent.SplitterDistance = 520
    $splitEobContent.Panel2Collapsed = $true
    $splitEobContent.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitEobContent.BackColor = $clrSlate200

    # Panel1: Double-buffered scrollable card host
    $pnlScrollHost = [System.Windows.Forms.Panel]::new()
    $pnlScrollHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScrollHost.AutoScroll = $true
    $pnlScrollHost.BackColor = $clrSlate50
    $pnlScrollHost.Padding = [System.Windows.Forms.Padding]::new(14, 12, 14, 16)
    Enable-DoubleBuffer -Control $pnlScrollHost

    $tlpEobCards = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpEobCards.Name = 'tlpEobCards'
    $tlpEobCards.Location = [System.Drawing.Point]::new(14, 12)
    $tlpEobCards.ColumnCount = 1
    $tlpEobCards.RowCount = 4
    $tlpEobCards.AutoSize = $true
    $tlpEobCards.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpEobCards.BackColor = $clrSlate50
    $tlpEobCards.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlpEobCards.Padding = [System.Windows.Forms.Padding]::new(0)
    [void]$tlpEobCards.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Absolute, 1140))
    for ($r = 0; $r -lt 4; $r++) {
        [void]$tlpEobCards.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    }

    #region CARD 1 — Financial Reconciliation Summary (6 KPI Tiles)
    $card1 = New-EobCard `
        -Title 'Financial Reconciliation Summary' `
        -HeaderFont $fontCardHdr -HeaderBg $clrSlate100 -HeaderFg $clrSlate800 -BorderColor $clrSlate300

    $tlpKpi = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpKpi.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpKpi.AutoSize = $true
    $tlpKpi.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpKpi.ColumnCount = 6
    $tlpKpi.RowCount = 1
    foreach ($pct in @(15.5, 15.5, 20.0, 16.5, 16.5, 16.0)) {
        [void]$tlpKpi.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, $pct))
    }
    [void]$tlpKpi.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))

    # Tile 1: Billed
    $billedSub = if ($fin.LineCount -eq 0) { '0 service lines (claim-level)' } elseif ($fin.LineCount -eq 1) { '1 service line' } else { "$($fin.LineCount) service lines" }
    $kpiBilled = New-EobKpiTile `
        -Title 'BILLED' -ValueText ("{0:C2}" -f $fin.Billed) -SubText $billedSub `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $clrSlate50 -BorderColor $clrSlate200 -TitleColor $clrSlate500 -ValueColor $clrSlate900 -SubColor $clrSlate500

    # Tile 2: Allowed
    $kpiAllowed = New-EobKpiTile `
        -Title 'ALLOWED' -ValueText $fin.AllowedDisplayVal -SubText $fin.AllowedSubtext `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $(if ($fin.HasExplicitAllowed) { $clrBlue50 } else { $clrSlate50 }) `
        -BorderColor $(if ($fin.HasExplicitAllowed) { $clrBlue200 } else { $clrSlate200 }) `
        -TitleColor $clrSlate500 `
        -ValueColor $(if ($fin.HasExplicitAllowed) { $clrBlue900 } else { $clrSlate800 }) `
        -SubColor $(if ($fin.HasExplicitAllowed) { $clrBlue600 } else { $clrSlate500 })

    # Tile 3: Adjustments
    $kpiAdj = New-EobKpiTile `
        -Title 'ADJUSTMENTS' -ValueText ("{0:C2}" -f $fin.TotalCas) -SubText $fin.CasBreakdown `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $clrSlate50 -BorderColor $clrSlate200 -TitleColor $clrSlate500 -ValueColor $clrSlate900 -SubColor $clrSlate700

    # Tile 4: Patient Resp
    $kpiPatResp = New-EobKpiTile `
        -Title 'PATIENT RESP' -ValueText ("{0:C2}" -f $fin.PatResp) -SubText $fin.PrBreakdown `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $(if ($fin.PatResp -gt [decimal]0) { $clrYellow50 } else { $clrSlate50 }) `
        -BorderColor $(if ($fin.PatResp -gt [decimal]0) { $clrAmber500 } else { $clrSlate200 }) `
        -TitleColor $clrSlate500 `
        -ValueColor $(if ($fin.PatResp -gt [decimal]0) { $clrAmber800 } else { $clrSlate800 }) `
        -SubColor $clrSlate700

    # Tile 5: Plan Paid
    $paidTileBg = if ($statusVis.Category -eq 'Reversal') {
        [System.Drawing.Color]::FromArgb(255, 247, 237)
    } elseif ($fin.Paid -gt [decimal]0) {
        [System.Drawing.Color]::FromArgb(240, 253, 244)
    } else {
        [System.Drawing.Color]::FromArgb(254, 242, 242)
    }
    $kpiPaid = New-EobKpiTile `
        -Title 'PLAN PAID' -ValueText ("{0:C2}" -f $fin.Paid) -SubText (Get-EobClpShortStatus $stCode) `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $paidTileBg -BorderColor $clrSlate200 -TitleColor $clrSlate500 -ValueColor $statusVis.PaidColor -SubColor $statusVis.PaidColor

    # Tile 6: Claim Math Badge
    $mathText = if ($fin.IsClaimBalanced) { 'BALANCED ✓' } else { ("OFF BY {0:C2}" -f [Math]::Abs($fin.ClaimMathDelta)) }
    $mathSub  = if ($fin.IsClaimBalanced) { 'Billed = Paid + Adj' } else { ("Delta: {0:C2}" -f $fin.ClaimMathDelta) }
    $mathBg   = if ($fin.IsClaimBalanced) { $clrEmerald100 } else { $clrRed100 }
    $mathFg   = if ($fin.IsClaimBalanced) { $clrEmerald800 } else { $clrRed800 }
    $mathBdr  = if ($fin.IsClaimBalanced) { $clrEmerald300 } else { $clrRed300 }
    $kpiMath  = New-EobKpiTile `
        -Title 'CLAIM MATH' -ValueText $mathText -SubText $mathSub `
        -TitleFont $fontBoxLbl -ValueFont $fontKpiVal -SubFont $fontKpiSub `
        -BackColor $mathBg -BorderColor $mathBdr -TitleColor $mathFg -ValueColor $mathFg -SubColor $mathFg

    $tlpKpi.Controls.Add($kpiBilled.Tile,  0, 0)
    $tlpKpi.Controls.Add($kpiAllowed.Tile, 1, 0)
    $tlpKpi.Controls.Add($kpiAdj.Tile,     2, 0)
    $tlpKpi.Controls.Add($kpiPatResp.Tile, 3, 0)
    $tlpKpi.Controls.Add($kpiPaid.Tile,    4, 0)
    $tlpKpi.Controls.Add($kpiMath.Tile,    5, 0)
    $card1.Body.Controls.Add($tlpKpi)
    #endregion

    #region CARD 2 — Claim & Adjudication Details
    $card2 = New-EobCard `
        -Title 'Claim & Adjudication Details' `
        -HeaderFont $fontCardHdr -HeaderBg $clrSlate100 -HeaderFg $clrSlate800 -BorderColor $clrSlate300

    $tlpC2 = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpC2.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpC2.AutoSize = $true
    $tlpC2.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpC2.ColumnCount = 3
    $tlpC2.RowCount = 1
    [void]$tlpC2.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.34))
    [void]$tlpC2.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.33))
    [void]$tlpC2.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 33.33))
    [void]$tlpC2.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))

    $col2A = [System.Windows.Forms.Panel]::new(); $col2A.Dock = [System.Windows.Forms.DockStyle]::Fill; $col2A.AutoSize = $true; $col2A.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink; $col2A.Padding = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $col2B = [System.Windows.Forms.Panel]::new(); $col2B.Dock = [System.Windows.Forms.DockStyle]::Fill; $col2B.AutoSize = $true; $col2B.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink; $col2B.Padding = [System.Windows.Forms.Padding]::new(4, 0, 4, 0)
    $col2C = [System.Windows.Forms.Panel]::new(); $col2C.Dock = [System.Windows.Forms.DockStyle]::Fill; $col2C.AutoSize = $true; $col2C.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink; $col2C.Padding = [System.Windows.Forms.Padding]::new(8, 0, 0, 0)

    # Col 1: Patient (QC), Insured (IL), Corrected Patient (74)
    $c2AFields = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()
    $qcText = Format-EobEntityBlock -Entity $qcEnt -FallbackName $patName -FallbackId ([string](Get-SafeProp $ClaimSummary 'MemberId' ''))
    $qcHasAnom = -not [string]::IsNullOrWhiteSpace([string](Get-SafeProp $qcEnt 'ParseAnomaly' ''))
    $c2AFields.Add((New-EobFieldBox `
        -BoxLabel 'PATIENT' -ValueText $qcText `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxValBld -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400 `
        -BackColor $(if ($qcHasAnom) { $clrYellow50 } else { [System.Drawing.Color]::White })).Panel)

    $ilEnt = Get-SafeProp $entities 'IL' $null
    $ilText = if ($null -ne $ilEnt) { Format-EobEntityBlock -Entity $ilEnt } else { '(Same as Patient)' }
    $ilHasAnom = -not [string]::IsNullOrWhiteSpace([string](Get-SafeProp $ilEnt 'ParseAnomaly' ''))
    $c2AFields.Add((New-EobFieldBox `
        -BoxLabel 'SUBSCRIBER / INSURED' -ValueText $ilText `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $(if ($null -ne $ilEnt) { $clrSlate900 } else { $clrSlate500 }) -EmptyFg $clrSlate400 `
        -BackColor $(if ($ilHasAnom) { $clrYellow50 } else { [System.Drawing.Color]::White })).Panel)

    $e74 = Get-SafeProp $entities '74' $null
    if ($null -ne $e74) {
        $c2AFields.Add((New-EobFieldBox `
            -BoxLabel 'CORRECTED PATIENT / INSURED' -ValueText (Format-EobEntityBlock -Entity $e74) `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxValBld -LabelFg $clrAmber800 -ValueFg $clrAmber800 -EmptyFg $clrSlate400 `
            -BackColor $clrAmber100 -HighlightBorder).Panel)
    }

    $eGB = Get-SafeProp $entities 'GB' $null
    if ($null -ne $eGB) {
        $c2AFields.Add((New-EobFieldBox `
            -BoxLabel 'OTHER SUBSCRIBER' -ValueText (Format-EobEntityBlock -Entity $eGB) `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)
    }
    Add-EobColumnStack -TargetColumn $col2A -FieldPanels $c2AFields.ToArray()

    # Col 2: Payer ICN (always shown on 835!), Filing Indicator, Facility/Freq, Dates, Refs, Contacts, Amounts, Quantities
    $c2BFields = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()
    $c2BFields.Add((New-EobFieldBox `
        -BoxLabel 'PAYER ICN' -ValueText $icn `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxValBld -LabelFg $clrSlate500 -ValueFg $clrBlue900 -EmptyFg $clrSlate400 `
        -BackColor $clrBlue50).Panel)

    $cfiCode = [string](Get-SafeProp $claim 'ClaimFilingCode' (Get-SafeProp $ClaimSummary 'ClaimFilingIndicator' ''))
    $cfiLbl  = [string](Get-SafeProp $claim 'ClaimFilingLabel' '')
    if ([string]::IsNullOrWhiteSpace($cfiLbl) -and $cfiCode -and (Get-Command -Name 'Get-X12ClaimFilingLabel' -ErrorAction SilentlyContinue)) {
        $cfiLbl = Get-X12ClaimFilingLabel $cfiCode
    }
    $cfiText = if ($cfiCode -and $cfiLbl -and $cfiLbl -ne $cfiCode) { "$cfiCode · $cfiLbl" } elseif ($cfiCode) { $cfiCode } else { '' }
    $c2BFields.Add((New-EobFieldBox `
        -BoxLabel 'CLAIM FILING' -ValueText $cfiText `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)

    $posCode  = [string](Get-SafeProp $claim 'PlaceOfService' (Get-SafeProp $ClaimSummary 'PlaceOfService' ''))
    $freqCode = [string](Get-SafeProp $claim 'FrequencyCode' (Get-SafeProp $ClaimSummary 'FrequencyCode' ''))
    $freqLbl  = [string](Get-SafeProp $claim 'FrequencyLabel' (Get-SafeProp $ClaimSummary 'FrequencyLabel' ''))
    $drgCode  = [string](Get-SafeProp $claim 'DrgCode' '')
    $facBits  = [System.Collections.Generic.List[string]]::new()
    if ($posCode)  { $facBits.Add("POS: $posCode") }
    if ($freqCode) { $facBits.Add("Freq: $freqCode$(if ($freqLbl -and $freqLbl -ne $freqCode) { " ($freqLbl)" })") }
    if ($drgCode)  { $facBits.Add("DRG: $drgCode") }
    $c2BFields.Add((New-EobFieldBox `
        -BoxLabel 'POS / FREQUENCY' -ValueText ($facBits -join '  |  ') `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)

    # Claim Dates
    $cDateLines = [System.Collections.Generic.List[string]]::new()
    foreach ($dt in @(Get-SafeProp $claim 'Dates' @())) {
        $dq = [string](Get-SafeProp $dt 'Qualifier' '')
        $dl = [string](Get-SafeProp $dt 'Label' $dq)
        $df = [string](Get-SafeProp $dt 'Formatted' '')
        if ($df) { $cDateLines.Add("${dl}: $df") }
    }
    $c2BFields.Add((New-EobFieldBox `
        -BoxLabel 'CLAIM DATES' -ValueText ($cDateLines -join "`r`n") `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)

    # Claim References
    $cRefLines = [System.Collections.Generic.List[string]]::new()
    foreach ($rf in @(Get-SafeProp $claim 'References' @())) {
        $rq = [string](Get-SafeProp $rf 'Qualifier' '')
        $rl = [string](Get-SafeProp $rf 'Label' $rq)
        $rv = [string](Get-SafeProp $rf 'Value' '')
        if ($rv) { $cRefLines.Add("${rl}: $rv") }
    }
    if ($cRefLines.Count -gt 0) {
        $c2BFields.Add((New-EobFieldBox `
            -BoxLabel 'CLAIM REFERENCES' -ValueText ($cRefLines -join "`r`n") `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)
    }

    # Claim Contacts (PER)
    $cPerLines = [System.Collections.Generic.List[string]]::new()
    foreach ($pe in @(Get-SafeProp $claim 'Contacts' @())) {
        $fnLbl = [string](Get-SafeProp $pe 'ContactFunctionLabel' (Get-SafeProp $pe 'ContactFunction' ''))
        $cname = [string](Get-SafeProp $pe 'ContactName' '')
        $commParts = [System.Collections.Generic.List[string]]::new()
        foreach ($cm in @(Get-SafeProp $pe 'Communications' @())) {
            $cq = [string](Get-SafeProp $cm 'Qualifier' '')
            $cn = [string](Get-SafeProp $cm 'Number' '')
            if ($cn) { $commParts.Add("${cq}: $cn") }
        }
        $pStr = (@($fnLbl, $cname, ($commParts -join ', ')) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join ' · '
        if ($pStr) { $cPerLines.Add($pStr) }
    }
    if ($cPerLines.Count -gt 0) {
        $c2BFields.Add((New-EobFieldBox `
            -BoxLabel 'CLAIM CONTACTS (PER)' -ValueText ($cPerLines -join "`r`n") `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)
    }

    # Claim Amounts (AMT*I Interest, AU, F5, etc.)
    $cAmtLines = [System.Collections.Generic.List[string]]::new()
    $hasInterest = $false
    foreach ($am in @(Get-SafeProp $claim 'Amounts' @())) {
        $aq = [string](Get-SafeProp $am 'Qualifier' '')
        $al = [string](Get-SafeProp $am 'Label' $aq)
        $av = [decimal](Get-SafeProp $am 'Amount' 0)
        if ($aq -eq 'I' -and $av -ne [decimal]0) { $hasInterest = $true }
        $cAmtLines.Add(("{0} ({1}): {2:C2}" -f $al, $aq, $av))
    }
    if ($cAmtLines.Count -gt 0) {
        $c2BFields.Add((New-EobFieldBox `
            -BoxLabel 'CLAIM SUPPLEMENTAL AMOUNTS (AMT)' -ValueText ($cAmtLines -join "`r`n") `
            -LabelFont $fontBoxLbl -ValueFont $(if ($hasInterest) { $fontBoxValBld } else { $fontBoxVal }) `
            -LabelFg $clrSlate500 -ValueFg $(if ($hasInterest) { $clrEmerald800 } else { $clrSlate900 }) -EmptyFg $clrSlate400 `
            -BackColor $(if ($hasInterest) { $clrEmerald100 } else { [System.Drawing.Color]::White })).Panel)
    }

    # Claim Quantities (QTY)
    $cQtyLines = [System.Collections.Generic.List[string]]::new()
    foreach ($qt in @(Get-SafeProp $claim 'Quantities' @())) {
        $qq = [string](Get-SafeProp $qt 'Qualifier' '')
        $ql = [string](Get-SafeProp $qt 'Label' $qq)
        $qv = Format-EobDecimalCompact ([decimal](Get-SafeProp $qt 'Quantity' 0))
        $cQtyLines.Add("$ql ($qq): $qv")
    }
    if ($cQtyLines.Count -gt 0) {
        $c2BFields.Add((New-EobFieldBox `
            -BoxLabel 'CLAIM QUANTITIES (QTY)' -ValueText ($cQtyLines -join "`r`n") `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)
    }
    Add-EobColumnStack -TargetColumn $col2B -FieldPanels $c2BFields.ToArray()

    # Col 3: Service Provider (82), Crossover Carrier (TT), Corrected Priority Payer (PR), TS3, Parse Warnings
    $c2CFields = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()
    $e82 = Get-SafeProp $entities '82' $null
    $e82Text = Format-EobEntityBlock -Entity $e82 -FallbackName ([string](Get-SafeProp $ClaimSummary 'RenderingProviderName' ''))
    $c2CFields.Add((New-EobFieldBox `
        -BoxLabel 'RENDERING PROVIDER' -ValueText $e82Text `
        -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate900 -EmptyFg $clrSlate400).Panel)

    $eTT = Get-SafeProp $entities 'TT' $null
    if ($null -ne $eTT) {
        $c2CFields.Add((New-EobFieldBox `
            -BoxLabel 'CROSSOVER CARRIER (FORWARDED)' -ValueText (Format-EobEntityBlock -Entity $eTT) `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxValBld -LabelFg $clrBlue900 -ValueFg $clrBlue900 -EmptyFg $clrSlate400 `
            -BackColor $clrBlue50 -HighlightBorder).Panel)
    }

    $ePR = Get-SafeProp $entities 'PR' $null
    if ($null -ne $ePR) {
        $c2CFields.Add((New-EobFieldBox `
            -BoxLabel 'CORRECTED PRIORITY PAYER' -ValueText (Format-EobEntityBlock -Entity $ePR) `
            -LabelFont $fontBoxLbl -ValueFont $fontBoxValBld -LabelFg $clrAmber800 -ValueFg $clrAmber800 -EmptyFg $clrSlate400 `
            -BackColor $clrAmber100 -HighlightBorder).Panel)
    }

    $ts3 = Get-SafeProp $provSum 'TS3' $null
    if ($null -ne $ts3) {
        $ts3Bits = [System.Collections.Generic.List[string]]::new()
        $ts3Prov = [string](Get-SafeProp $ts3 'ProviderId' '')
        $ts3Cnt  = [string](Get-SafeProp $ts3 'TotalClaimCount' '')
        $ts3Chg  = Get-SafeProp $ts3 'TotalClaimCharges' $null
        if ($ts3Prov) { $ts3Bits.Add("Prov: $ts3Prov") }
        if ($ts3Cnt)  { $ts3Bits.Add("Claims: $ts3Cnt") }
        if ($null -ne $ts3Chg) { $ts3Bits.Add(("Charges: {0:C2}" -f [decimal]$ts3Chg)) }
        if ($ts3Bits.Count -gt 0) {
            $c2CFields.Add((New-EobFieldBox `
                -BoxLabel 'PROVIDER SUMMARY (LOOP 2000 TS3)' -ValueText ($ts3Bits -join '  |  ') `
                -LabelFont $fontBoxLbl -ValueFont $fontBoxVal -LabelFg $clrSlate500 -ValueFg $clrSlate700 -EmptyFg $clrSlate400).Panel)
        }
    }

    if ($parseWarns.Count -gt 0) {
        $c2CFields.Add((New-EobFieldBox `
            -BoxLabel 'PARSE RESILIENCE NOTICES' -ValueText ($parseWarns -join "`r`n") `
            -LabelFont $fontBoxLbl -ValueFont $fontSubTitle -LabelFg $clrAmber800 -ValueFg $clrAmber800 -EmptyFg $clrSlate400 `
            -BackColor $clrAmber100 -HighlightBorder).Panel)
    }
    Add-EobColumnStack -TargetColumn $col2C -FieldPanels $c2CFields.ToArray()

    $tlpC2.Controls.Add($col2A, 0, 0)
    $tlpC2.Controls.Add($col2B, 1, 0)
    $tlpC2.Controls.Add($col2C, 2, 0)

    # Conditional Claim-Level 2100 CAS strip
    $claimCasList = @(Get-SafeProp $claim 'Adjustments' @())
    $pnlClaimCas = $null
    if ($claimCasList.Count -gt 0) {
        $pnlClaimCas = [System.Windows.Forms.Panel]::new()
        $pnlClaimCas.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlClaimCas.AutoSize = $true
        $pnlClaimCas.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $pnlClaimCas.BackColor = $clrYellow50
        $pnlClaimCas.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
        $pnlClaimCas.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 7)
        $pnlClaimCas.Margin = [System.Windows.Forms.Padding]::new(0, 6, 0, 0)

        $casLines = @($claimCasList | ForEach-Object { "• " + (Format-EobCasLine -Adj $_) })
        $lblCasVal = [System.Windows.Forms.Label]::new()
        $lblCasVal.Text = $casLines -join "`r`n"
        $lblCasVal.Font = $fontRegular
        $lblCasVal.ForeColor = $clrSlate900
        $lblCasVal.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblCasVal.AutoSize = $true
        $lblCasVal.Padding = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)

        $lblCasHdr = [System.Windows.Forms.Label]::new()
        $lblCasHdr.Text = ("CLAIM-LEVEL ADJUSTMENTS (LOOP 2100 CAS · {0} item(s) · Total: {1:C2})" -f $claimCasList.Count, $fin.ClaimCasSum)
        $lblCasHdr.Font = $fontBoxLbl
        $lblCasHdr.ForeColor = $clrAmber800
        $lblCasHdr.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblCasHdr.AutoSize = $true

        $pnlClaimCas.Controls.Add($lblCasVal)
        $pnlClaimCas.Controls.Add($lblCasHdr)
    }

    # Conditional MOA / MIA strip (with Blue "Crossover Confirmed" pill when MA18/MA07 present!)
    $moaObj = Get-SafeProp $claim 'MOA' $null
    $miaObj = Get-SafeProp $claim 'MIA' $null
    $pnlMoaMia = $null
    if ($null -ne $moaObj -or $null -ne $miaObj) {
        $pnlMoaMia = [System.Windows.Forms.Panel]::new()
        $pnlMoaMia.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlMoaMia.AutoSize = $true
        $pnlMoaMia.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $pnlMoaMia.BackColor = $clrSlate50
        $pnlMoaMia.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
        $pnlMoaMia.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 7)
        $pnlMoaMia.Margin = [System.Windows.Forms.Padding]::new(0, 6, 0, 0)

        $xoverCodes = [System.Collections.Generic.List[string]]::new()
        $moaMiaLines = [System.Collections.Generic.List[string]]::new()

        if ($null -ne $moaObj) {
            $mHdrBits = [System.Collections.Generic.List[string]]::new()
            $rr = [string](Get-SafeProp $moaObj 'ReimbursementRate' '')
            $hp = [string](Get-SafeProp $moaObj 'HcpcsPayableAmount' '')
            $esrd = [string](Get-SafeProp $moaObj 'EsrdPaymentAmount' '')
            $np   = [string](Get-SafeProp $moaObj 'NonPayableProfCompAmount' '')
            if ($rr)   { $mHdrBits.Add("Reimbursement Rate: $rr%") }
            if ($hp)   { $mHdrBits.Add("HCPCS Payable: $hp") }
            if ($esrd) { $mHdrBits.Add("ESRD Payment: $esrd") }
            if ($np)   { $mHdrBits.Add("Non-Payable Prof Comp: $np") }
            if ($mHdrBits.Count -gt 0) { $moaMiaLines.Add("MOA: $($mHdrBits -join '  |  ')") }

            foreach ($mr in @(Get-SafeProp $moaObj 'RemarkCodes' @())) {
                $rc = [string](Get-SafeProp $mr 'Code' '').ToUpperInvariant()
                if ($rc -eq 'MA18' -or $rc -eq 'MA07') { $xoverCodes.Add($rc) }
                $moaMiaLines.Add("• " + (Format-EobRarcLine -Rem $mr))
            }
        }

        if ($null -ne $miaObj) {
            $iHdrBits = [System.Collections.Generic.List[string]]::new()
            foreach ($mk in @('CoveredDaysOrVisits', 'ClaimDrgAmount', 'PpsOperatingOutlierAmount', 'ClaimDisproportionateShareAmount', 'ClaimPpsCapitalAmount')) {
                $mv = [string](Get-SafeProp $miaObj $mk '')
                if ($mv) { $iHdrBits.Add("${mk}: $mv") }
            }
            if ($iHdrBits.Count -gt 0) { $moaMiaLines.Add("MIA: $($iHdrBits -join '  |  ')") }
            foreach ($mr in @(Get-SafeProp $miaObj 'RemarkCodes' @())) {
                $rc = [string](Get-SafeProp $mr 'Code' '').ToUpperInvariant()
                if ($rc -eq 'MA18' -or $rc -eq 'MA07') { $xoverCodes.Add($rc) }
                $moaMiaLines.Add("• " + (Format-EobRarcLine -Rem $mr))
            }
        }

        $flpMoaHdr = [System.Windows.Forms.FlowLayoutPanel]::new()
        $flpMoaHdr.Dock = [System.Windows.Forms.DockStyle]::Top
        $flpMoaHdr.AutoSize = $true
        $flpMoaHdr.WrapContents = $false
        $flpMoaHdr.BackColor = $clrSlate50
        $flpMoaHdr.Margin = [System.Windows.Forms.Padding]::new(0)
        $flpMoaHdr.Padding = [System.Windows.Forms.Padding]::new(0)

        $segTagLbl = if ($null -ne $moaObj -and $null -ne $miaObj) { 'MOA / MIA' } elseif ($null -ne $moaObj) { 'OUTPATIENT ADJUDICATION (MOA)' } else { 'INPATIENT ADJUDICATION (MIA)' }
        $lblMoaTitle = [System.Windows.Forms.Label]::new()
        $lblMoaTitle.Text = $segTagLbl
        $lblMoaTitle.Font = $fontBoxLbl
        $lblMoaTitle.ForeColor = $clrSlate700
        $lblMoaTitle.AutoSize = $true
        $lblMoaTitle.Padding = [System.Windows.Forms.Padding]::new(0, 3, 8, 0)
        $flpMoaHdr.Controls.Add($lblMoaTitle)

        if ($xoverCodes.Count -gt 0) {
            $lblXoverPill = [System.Windows.Forms.Label]::new()
            $lblXoverPill.Text = " Crossover Confirmed ($($xoverCodes -join '/')) "
            $lblXoverPill.Font = $fontBadge
            $lblXoverPill.BackColor = $clrBlue600
            $lblXoverPill.ForeColor = [System.Drawing.Color]::White
            $lblXoverPill.AutoSize = $true
            $lblXoverPill.Padding = [System.Windows.Forms.Padding]::new(5, 1, 5, 1)
            $flpMoaHdr.Controls.Add($lblXoverPill)
        }

        $lblMoaBody = [System.Windows.Forms.Label]::new()
        $lblMoaBody.Text = $moaMiaLines -join "`r`n"
        $lblMoaBody.Font = $fontRegular
        $lblMoaBody.ForeColor = $clrSlate900
        $lblMoaBody.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblMoaBody.AutoSize = $true
        $lblMoaBody.Padding = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)

        $pnlMoaMia.Controls.Add($lblMoaBody)
        $pnlMoaMia.Controls.Add($flpMoaHdr)
    }

    # Add Card 2 children in reverse Dock=Top order
    if ($null -ne $pnlMoaMia)   { $card2.Body.Controls.Add($pnlMoaMia) }
    if ($null -ne $pnlClaimCas) { $card2.Body.Controls.Add($pnlClaimCas) }
    $card2.Body.Controls.Add($tlpC2)
    #endregion

    #region CARD 3 — Service Line Adjudication
    $card3 = New-EobCard `
        -Title "Service Line Adjudication — $($lines.Count) Line(s)" `
        -HeaderFont $fontCardHdr -HeaderBg $clrSlate100 -HeaderFg $clrSlate800 -BorderColor $clrSlate300
    $card3.Body.Padding = [System.Windows.Forms.Padding]::new(0)

    $dgvEobLines = [System.Windows.Forms.DataGridView]::new()
    $dgvEobLines.Name = 'dgvEobLines'
    $dgvEobLines.Dock = [System.Windows.Forms.DockStyle]::Top
    $dgvEobLines.Height = 140
    $dgvEobLines.ReadOnly = $true
    $dgvEobLines.AllowUserToAddRows = $false
    $dgvEobLines.AllowUserToDeleteRows = $false
    $dgvEobLines.AllowUserToResizeRows = $false
    $dgvEobLines.MultiSelect = $false
    $dgvEobLines.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgvEobLines.RowHeadersVisible = $false
    $dgvEobLines.BackgroundColor = [System.Drawing.Color]::White
    $dgvEobLines.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $dgvEobLines.GridColor = $clrSlate200
    $dgvEobLines.AlternatingRowsDefaultCellStyle.BackColor = $clrSlate50
    $dgvEobLines.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgvEobLines.DefaultCellStyle.SelectionForeColor = $clrSlate900
    $dgvEobLines.DefaultCellStyle.Font = $fontRegular
    $dgvEobLines.DefaultCellStyle.WrapMode = [System.Windows.Forms.DataGridViewTriState]::True
    $dgvEobLines.AutoSizeRowsMode = [System.Windows.Forms.DataGridViewAutoSizeRowsMode]::AllCells
    $dgvEobLines.ColumnHeadersHeight = 30
    $dgvEobLines.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgvEobLines.EnableHeadersVisualStyles = $false
    $dgvEobLines.ColumnHeadersDefaultCellStyle.BackColor = $clrSlate100
    $dgvEobLines.ColumnHeadersDefaultCellStyle.ForeColor = $clrSlate800
    $dgvEobLines.ColumnHeadersDefaultCellStyle.Font = $fontBold
    $dgvEobLines.RowTemplate.Height = 26
    Enable-DoubleBuffer -Control $dgvEobLines

    $eobLineCols = @(
        @{ Name = 'Ln';       Header = 'Ln';               Width = 36;  Align = 'Center'; Fill = $false },
        @{ Name = 'Dos';      Header = 'DOS';              Width = 86;  Align = 'Left';   Fill = $false },
        @{ Name = 'Proc';     Header = 'Proc / Mod';       Width = 104; Align = 'Left';   Fill = $false },
        @{ Name = 'Units';    Header = 'Units';            Width = 54;  Align = 'Right';  Fill = $false },
        @{ Name = 'Billed';   Header = 'Billed';           Width = 76;  Align = 'Right';  Fill = $false },
        @{ Name = 'Allowed';  Header = 'Allowed';          Width = 76;  Align = 'Right';  Fill = $false },
        @{ Name = 'Paid';     Header = 'Paid';             Width = 76;  Align = 'Right';  Fill = $false },
        @{ Name = 'PatResp';  Header = 'Pat Resp';         Width = 76;  Align = 'Right';  Fill = $false },
        @{ Name = 'OtherAdj'; Header = 'CO/OA/PI';         Width = 76;  Align = 'Right';  Fill = $false },
        @{ Name = 'Carc';     Header = 'CARC Adjustments'; Width = 240; Align = 'Left';   Fill = $true  },
        @{ Name = 'Rarc';     Header = 'RARC Remarks';     Width = 180; Align = 'Left';   Fill = $false }
    )
    foreach ($lc in $eobLineCols) {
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
        switch ($lc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::TopRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::TopCenter }
            default  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::TopLeft }
        }
        [void]$dgvEobLines.Columns.Add($col)
    }

    # 0-line empty state label
    $lblNoLines = [System.Windows.Forms.Label]::new()
    $lblNoLines.Text = 'No service lines (SVC) reported on this claim — adjudication occurred at the claim level.'
    $lblNoLines.Font = $fontRegular
    $lblNoLines.ForeColor = $clrSlate500
    $lblNoLines.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblNoLines.Height = 44
    $lblNoLines.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    $lblNoLines.Visible = ($lines.Count -eq 0)

    if ($lines.Count -eq 0) {
        $dgvEobLines.Visible = $false
    } else {
        $state.SuppressLineSelection = $true
        $dgvEobLines.SuspendLayout()
        try {
            foreach ($sl in $lines) {
                $lnNum = [string](Get-SafeProp $sl 'LineNumber' '')
                $dos   = [string](Get-SafeProp $sl 'ServiceDate' '')
                $proc  = [string](Get-SafeProp $sl 'ProcedureCode' '')
                $mods  = @(Get-SafeProp $sl 'Modifiers' @())
                $procTxt = if ($mods.Count -gt 0) { "$proc  $($mods -join ', ')" } else { $proc }
                $subProc = [string](Get-SafeProp $sl 'SubmittedProcedureCode' '')
                if (-not [string]::IsNullOrWhiteSpace($subProc) -and $subProc -ne $proc) {
                    $subMods = @(Get-SafeProp $sl 'SubmittedModifiers' @())
                    $subFull = if ($subMods.Count -gt 0) { "$subProc $($subMods -join ',')" } else { $subProc }
                    $procTxt = "$procTxt`r`nSub: $subFull"
                }

                $hasPaidU = Test-EobHasKey -Obj $sl -Key 'PaidUnits'
                $hasOrigU = Test-EobHasKey -Obj $sl -Key 'OriginalUnits'
                $pU = if ($hasPaidU) { Format-EobDecimalCompact ([decimal](Get-SafeProp $sl 'PaidUnits' 0)) } else { '' }
                $oU = if ($hasOrigU) { Format-EobDecimalCompact ([decimal](Get-SafeProp $sl 'OriginalUnits' 0)) } else { '' }
                $unitsTxt = if ($hasPaidU -and $hasOrigU -and $pU -ne $oU) {
                    "$pU/$oU"
                } elseif ($hasPaidU) {
                    $pU
                } elseif ($hasOrigU) {
                    $oU
                } else {
                    '—'
                }

                $billedVal  = [decimal](Get-SafeProp $sl 'BilledAmount' 0)
                $paidVal    = [decimal](Get-SafeProp $sl 'PaidAmount' 0)
                $patRespVal = [decimal](Get-SafeProp $sl 'PatRespAmount' 0)
                $othAdjVal  = [decimal](Get-SafeProp $sl 'OtherAdjAmount' 0)
                $allowTxt   = if (Test-EobHasKey -Obj $sl -Key 'AllowedAmount') {
                    "{0:C2}" -f [decimal](Get-SafeProp $sl 'AllowedAmount' 0)
                } else { '—' }

                $casList = @(Get-SafeProp $sl 'Adjustments' @())
                $carcTxt = if ($casList.Count -gt 0) {
                    (@($casList | ForEach-Object { Format-EobCasLine -Adj $_ })) -join "`r`n"
                } else { '' }

                $remList = @(Get-SafeProp $sl 'Remarks' @())
                $rarcTxt = if ($remList.Count -gt 0) {
                    (@($remList | ForEach-Object { Format-EobRarcLine -Rem $_ })) -join "`r`n"
                } else { '' }

                $rIdx = $dgvEobLines.Rows.Add(
                    $lnNum,
                    $dos,
                    $procTxt,
                    $unitsTxt,
                    ("{0:C2}" -f $billedVal),
                    $allowTxt,
                    ("{0:C2}" -f $paidVal),
                    ("{0:C2}" -f $patRespVal),
                    ("{0:C2}" -f $othAdjVal),
                    $carcTxt,
                    $rarcTxt
                )
                $rowObj = $dgvEobLines.Rows[$rIdx]
                $rowObj.Tag = $sl
                if ($paidVal -gt [decimal]0) {
                    $rowObj.Cells['Paid'].Style.ForeColor = $clrEmerald800
                    $rowObj.Cells['Paid'].Style.Font = $fontBold
                } elseif ($paidVal -lt [decimal]0) {
                    $rowObj.Cells['Paid'].Style.ForeColor = [System.Drawing.Color]::FromArgb(154, 52, 18)
                    $rowObj.Cells['Paid'].Style.Font = $fontBold
                } else {
                    $rowObj.Cells['Paid'].Style.ForeColor = $clrRed800
                }
            }
        } finally {
            $dgvEobLines.ResumeLayout($true)
            $state.SuppressLineSelection = $false
        }
    }

    # Line totals footer strip with CLP03 / CLP04 mismatch warning
    $pnlLinesFooter = [System.Windows.Forms.Panel]::new()
    $pnlLinesFooter.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesFooter.Height = 30
    $pnlLinesFooter.BackColor = $clrSlate50
    $pnlLinesFooter.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $sumAllowDisplay = if ($fin.HasLineAllowed) { "{0:C2}" -f $fin.SumLineAllowed } else { '—' }
    $footerText = ("Line Totals ->  Billed: {0:C2}  |  Allowed: {1}  |  Paid: {2:C2}  |  Pat Resp: {3:C2}  |  CO/OA/PI: {4:C2}" -f `
        $fin.SumLineBilled, $sumAllowDisplay, $fin.SumLinePaid, $fin.SumLinePatResp, $fin.SumLineOtherAdj)

    $billedMismatch = ($lines.Count -gt 0) -and ([Math]::Abs($fin.SumLineBilled - $fin.Billed) -ge [decimal]0.005)
    $paidMismatch   = ($lines.Count -gt 0) -and ([Math]::Abs($fin.SumLinePaid - $fin.Paid) -ge [decimal]0.005)
    $warnParts = [System.Collections.Generic.List[string]]::new()
    if ($billedMismatch) { $warnParts.Add(("Sum(SVC02) {0:C2} != CLP03 {1:C2}" -f $fin.SumLineBilled, $fin.Billed)) }
    if ($paidMismatch)   { $warnParts.Add(("Sum(SVC03) {0:C2} != CLP04 {1:C2}" -f $fin.SumLinePaid, $fin.Paid)) }

    $lblLinesFooter = [System.Windows.Forms.Label]::new()
    $lblLinesFooter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblLinesFooter.Font = $fontBold
    $lblLinesFooter.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    if ($warnParts.Count -gt 0) {
        $footerText += "    [!] $($warnParts -join '; ')"
        $pnlLinesFooter.BackColor = $clrAmber100
        $lblLinesFooter.ForeColor = $clrAmber800
    } else {
        $lblLinesFooter.ForeColor = $clrSlate800
    }
    $lblLinesFooter.Text = $footerText
    $pnlLinesFooter.Controls.Add($lblLinesFooter)

    # Conditional selected-line extras strip (REF*6R, REF*HPI, extra AMT/QTY)
    $pnlLineExtras = [System.Windows.Forms.Panel]::new()
    $pnlLineExtras.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLineExtras.AutoSize = $true
    $pnlLineExtras.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlLineExtras.BackColor = $clrYellow50
    $pnlLineExtras.Padding = [System.Windows.Forms.Padding]::new(12, 7, 12, 8)
    $pnlLineExtras.Visible = $false

    $lblLineExtras = [System.Windows.Forms.Label]::new()
    $lblLineExtras.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblLineExtras.AutoSize = $true
    $lblLineExtras.Font = $fontSubTitle
    $lblLineExtras.ForeColor = $clrSlate900
    $pnlLineExtras.Controls.Add($lblLineExtras)

    # Reverse Dock=Top order
    $card3.Body.Controls.Add($pnlLineExtras)
    $card3.Body.Controls.Add($pnlLinesFooter)
    $card3.Body.Controls.Add($lblNoLines)
    $card3.Body.Controls.Add($dgvEobLines)
    #endregion

    #region CARD 4 — Collapsible Claim-Linked PLB Provider Adjustments (ONLY shown when PLB references this claim!)
    $hasLinkedPlbs = ($linkedPlbs.Count -gt 0)
    $plbCard = [System.Windows.Forms.Panel]::new()
    $plbCard.BackColor = $clrAmber500
    $plbCard.Padding = [System.Windows.Forms.Padding]::new(1)
    $plbCard.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)
    $plbCard.Dock = [System.Windows.Forms.DockStyle]::Fill
    $plbCard.AutoSize = $true
    $plbCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $plbCard.Visible = $hasLinkedPlbs

    $plbInner = [System.Windows.Forms.Panel]::new()
    $plbInner.BackColor = [System.Drawing.Color]::White
    $plbInner.Dock = [System.Windows.Forms.DockStyle]::Top
    $plbInner.AutoSize = $true
    $plbInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    $plbHeaderBtn = [System.Windows.Forms.Button]::new()
    $plbHeaderBtn.Dock = [System.Windows.Forms.DockStyle]::Top
    $plbHeaderBtn.Height = 36
    $plbHeaderBtn.BackColor = $clrAmber100
    $plbHeaderBtn.ForeColor = $clrAmber800
    $plbHeaderBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $plbHeaderBtn.FlatAppearance.BorderSize = 0
    $plbHeaderBtn.Font = $fontCardHdr
    $plbHeaderBtn.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $plbHeaderBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $plbHeaderBtn.Text = ("  ▶  Claim-Linked Provider Adjustments / PLB ({0} item(s) · Total: {1:C2})   [Click to Expand]" -f `
        $linkedPlbs.Count, $linkedPlbTotal)

    $plbBody = [System.Windows.Forms.Panel]::new()
    $plbBody.Dock = [System.Windows.Forms.DockStyle]::Top
    $plbBody.AutoSize = $true
    $plbBody.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $plbBody.BackColor = [System.Drawing.Color]::White
    $plbBody.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $plbBody.Visible = $false  # STRICT: collapsed by default!

    # Check Math Reconciliation bar
    $pnlChkMath = [System.Windows.Forms.Panel]::new()
    $pnlChkMath.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlChkMath.Height = 34
    $pnlChkMath.BackColor = $clrSlate50
    $pnlChkMath.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlChkMath.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblChkMathBadge = [System.Windows.Forms.Label]::new()
    $lblChkMathBadge.Dock = [System.Windows.Forms.DockStyle]::Right
    $lblChkMathBadge.AutoSize = $true
    $lblChkMathBadge.Font = $fontBadge
    $lblChkMathBadge.Padding = [System.Windows.Forms.Padding]::new(8, 4, 8, 4)
    $lblChkMathBadge.TextAlign = [System.Drawing.ContentAlignment]::MiddleCenter

    $lblChkMathInfo = [System.Windows.Forms.Label]::new()
    $lblChkMathInfo.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblChkMathInfo.Font = $fontBold
    $lblChkMathInfo.ForeColor = $clrSlate800
    $lblChkMathInfo.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblChkMathInfo.AutoEllipsis = $true

    if ($null -ne $CheckSummary) {
        $chkSumPaid = [decimal](Get-SafeProp $CheckSummary 'SumClaimPaid' 0)
        $chkSumPlb  = [decimal](Get-SafeProp $CheckSummary 'SumPlb' $plbTotal)
        $chkBprAmt  = [decimal](Get-SafeProp $CheckSummary 'CheckAmount' $bprCheck)
        $expCheck   = $chkSumPaid - $chkSumPlb
        $chkDiff    = [Math]::Round(($expCheck - $chkBprAmt), 2)
        $chkIsBal   = ([Math]::Abs($chkDiff) -le [decimal]0.005)

        $lblChkMathInfo.Text = ("Check Math:  Sum(CLP04) {0:C2}  −  Sum(PLB) {1:C2}  =  Expected {2:C2}   vs   Actual BPR02 {3:C2}" -f `
            $chkSumPaid, $chkSumPlb, $expCheck, $chkBprAmt)
        if ($chkIsBal) {
            $lblChkMathBadge.Text = 'CHECK BALANCED ✓'
            $lblChkMathBadge.BackColor = $clrEmerald100
            $lblChkMathBadge.ForeColor = $clrEmerald800
        } else {
            $lblChkMathBadge.Text = ("CHECK VARIANCE ({0:C2})" -f $chkDiff)
            $lblChkMathBadge.BackColor = $clrRed100
            $lblChkMathBadge.ForeColor = $clrRed800
        }
    } else {
        $lblChkMathInfo.Text = ("Check Total (BPR02): {0:C2}   |   Check PLB Total ({1} item(s)): {2:C2}   (Open via Check context for full Sum(CLP04) reconciliation)" -f `
            $bprCheck, $checkPlbs.Count, $plbTotal)
        $lblChkMathBadge.Text = 'Check Summary N/A'
        $lblChkMathBadge.BackColor = $clrSlate200
        $lblChkMathBadge.ForeColor = $clrSlate700
    }

    $pnlChkMath.Controls.Add($lblChkMathInfo)
    $pnlChkMath.Controls.Add($lblChkMathBadge)

    # Highlighted "Linked to This Invoice" sub-note (when LinkedPlbAdjustments.Count > 0)
    $pnlLinkedPlb = $null
    if ($linkedPlbs.Count -gt 0) {
        $pnlLinkedPlb = [System.Windows.Forms.Panel]::new()
        $pnlLinkedPlb.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlLinkedPlb.AutoSize = $true
        $pnlLinkedPlb.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $pnlLinkedPlb.BackColor = $clrAmber100
        $pnlLinkedPlb.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
        $pnlLinkedPlb.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 7)
        $pnlLinkedPlb.Margin = [System.Windows.Forms.Padding]::new(0, 8, 0, 0)

        $lPlbLines = [System.Collections.Generic.List[string]]::new()
        foreach ($lp in $linkedPlbs) {
            $rc  = [string](Get-SafeProp $lp 'ReasonCode' '')
            $rl  = [string](Get-SafeProp $lp 'ReasonLabel' '')
            if ([string]::IsNullOrWhiteSpace($rl) -and $rc -and (Get-Command -Name 'Get-X12PlbReasonLabel' -ErrorAction SilentlyContinue)) {
                $rl = Get-X12PlbReasonLabel $rc
            }
            $ref = [string](Get-SafeProp $lp 'ReferenceId' '')
            $amt = [decimal](Get-SafeProp $lp 'Amount' 0)
            $fd  = [string](Get-SafeProp $lp 'FiscalPeriodDate' '')
            $dirNote = if ($amt -gt [decimal]0) { 'deducts from check' } elseif ($amt -lt [decimal]0) { 'adds to check' } else { 'zero' }
            $lPlbLines.Add(("• {0} ({1})  |  Ref: {2}  |  Amt: {3:C2} ({4})  |  Fiscal: {5}" -f $rc, $rl, $ref, $amt, $dirNote, $fd))
        }

        $lblLinkedVal = [System.Windows.Forms.Label]::new()
        $lblLinkedVal.Text = $lPlbLines -join "`r`n"
        $lblLinkedVal.Font = $fontRegular
        $lblLinkedVal.ForeColor = $clrAmber800
        $lblLinkedVal.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblLinkedVal.AutoSize = $true
        $lblLinkedVal.Padding = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)

        $lblLinkedHdr = [System.Windows.Forms.Label]::new()
        $lblLinkedHdr.Text = "★ LINKED TO THIS INVOICE ($invoice) — $($linkedPlbs.Count) PLB Adjustment(s)"
        $lblLinkedHdr.Font = $fontBold
        $lblLinkedHdr.ForeColor = $clrAmber800
        $lblLinkedHdr.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblLinkedHdr.AutoSize = $true

        $pnlLinkedPlb.Controls.Add($lblLinkedVal)
        $pnlLinkedPlb.Controls.Add($lblLinkedHdr)
    }

    # PLB DataGridView (capped at 280px with vertical scroll for large 346-PLB checks)
    $dgvPlb = [System.Windows.Forms.DataGridView]::new()
    $dgvPlb.Name = 'dgvEobPlb'
    $dgvPlb.Dock = [System.Windows.Forms.DockStyle]::Top
    $dgvPlb.ReadOnly = $true
    $dgvPlb.AllowUserToAddRows = $false
    $dgvPlb.AllowUserToDeleteRows = $false
    $dgvPlb.AllowUserToResizeRows = $false
    $dgvPlb.MultiSelect = $false
    $dgvPlb.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgvPlb.RowHeadersVisible = $false
    $dgvPlb.BackgroundColor = [System.Drawing.Color]::White
    $dgvPlb.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $dgvPlb.GridColor = $clrSlate200
    $dgvPlb.AlternatingRowsDefaultCellStyle.BackColor = $clrSlate50
    $dgvPlb.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $dgvPlb.DefaultCellStyle.SelectionForeColor = $clrSlate900
    $dgvPlb.DefaultCellStyle.Font = $fontRegular
    $dgvPlb.ColumnHeadersHeight = 28
    $dgvPlb.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgvPlb.EnableHeadersVisualStyles = $false
    $dgvPlb.ColumnHeadersDefaultCellStyle.BackColor = $clrAmber100
    $dgvPlb.ColumnHeadersDefaultCellStyle.ForeColor = $clrAmber800
    $dgvPlb.ColumnHeadersDefaultCellStyle.Font = $fontBold
    $dgvPlb.RowTemplate.Height = 23
    $dgvPlb.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    Enable-DoubleBuffer -Control $dgvPlb

    $plbColDefs = @(
        @{ Name = 'ProvId'; Header = 'Provider ID';         Width = 125; Align = 'Left';   Fill = $false },
        @{ Name = 'Fiscal'; Header = 'Fiscal Period';       Width = 110; Align = 'Left';   Fill = $false },
        @{ Name = 'Reason'; Header = 'Reason';              Width = 240; Align = 'Left';   Fill = $false },
        @{ Name = 'RefId';  Header = 'Reference ID';        Width = 160; Align = 'Left';   Fill = $true  },
        @{ Name = 'Amount'; Header = 'PLB Amt (+ Deducts)'; Width = 135; Align = 'Right';  Fill = $false },
        @{ Name = 'Linked'; Header = 'Matched By';          Width = 110; Align = 'Center'; Fill = $false }
    )
    foreach ($pc in $plbColDefs) {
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

    $lblNoPlb = [System.Windows.Forms.Label]::new()
    $lblNoPlb.Text = 'No claim-linked Provider Adjustments (PLB) matched this invoice.'
    $lblNoPlb.Font = $fontRegular
    $lblNoPlb.ForeColor = $clrSlate500
    $lblNoPlb.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblNoPlb.Height = 32
    $lblNoPlb.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblNoPlb.Padding = [System.Windows.Forms.Padding]::new(4, 6, 0, 0)
    $lblNoPlb.Visible = (-not $hasLinkedPlbs)

    if ($hasLinkedPlbs) {
        $dgvPlb.SuspendLayout()
        try {
            foreach ($pi in $linkedPlbs) {
                if ($null -eq $pi) { continue }
                $plbProvId = [string](Get-SafeProp $pi 'ProviderId' '')
                $fDate     = [string](Get-SafeProp $pi 'FiscalPeriodDate' '')
                $rCode     = [string](Get-SafeProp $pi 'ReasonCode' '')
                $rLbl      = [string](Get-SafeProp $pi 'ReasonLabel' '')
                if ([string]::IsNullOrWhiteSpace($rLbl) -and $rCode -and (Get-Command -Name 'Get-X12PlbReasonLabel' -ErrorAction SilentlyContinue)) {
                    $rLbl = Get-X12PlbReasonLabel $rCode
                }
                $reasonDisp = if ($rCode -and $rLbl -and $rLbl -ne $rCode) { "$rCode · $rLbl" } elseif ($rCode) { $rCode } else { '' }
                $refId     = [string](Get-SafeProp $pi 'ReferenceId' '')
                $amt       = [decimal](Get-SafeProp $pi 'Amount' 0)
                $matchedBy = [string](Get-SafeProp $pi 'MatchedBy' 'Invoice')

                $rIdx = $dgvPlb.Rows.Add(
                    $plbProvId,
                    $fDate,
                    $reasonDisp,
                    $refId,
                    ("{0:C2}" -f $amt),
                    $matchedBy
                )
                $rowObj = $dgvPlb.Rows[$rIdx]
                $rowObj.DefaultCellStyle.BackColor = $clrAmber100
                $rowObj.DefaultCellStyle.ForeColor = $clrAmber800
                $rowObj.DefaultCellStyle.Font      = $fontBold
            }
            $plbH = $dgvPlb.ColumnHeadersHeight + ($dgvPlb.Rows.Count * $dgvPlb.RowTemplate.Height) + 18
            $dgvPlb.Height = [Math]::Max(76, [Math]::Min(240, $plbH))
        } finally {
            $dgvPlb.ResumeLayout($true)
        }
    } else {
        $dgvPlb.Visible = $false
        $dgvPlb.Height = 0
    }

    # Add spacer panel between check math / linked callout and PLB grid
    $pnlPlbGridWrap = [System.Windows.Forms.Panel]::new()
    $pnlPlbGridWrap.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPlbGridWrap.AutoSize = $true
    $pnlPlbGridWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlPlbGridWrap.Padding = [System.Windows.Forms.Padding]::new(0, 8, 0, 0)
    $pnlPlbGridWrap.Controls.Add($lblNoPlb)
    $pnlPlbGridWrap.Controls.Add($dgvPlb)

    # Add PLB body children in reverse Dock=Top order
    $plbBody.Controls.Add($pnlPlbGridWrap)
    if ($null -ne $pnlLinkedPlb) { $plbBody.Controls.Add($pnlLinkedPlb) }
    $plbBody.Controls.Add($pnlChkMath)

    $plbInner.Controls.Add($plbBody)
    $plbInner.Controls.Add($plbHeaderBtn)
    $plbCard.Controls.Add($plbInner)
    #endregion

    # Add 4 cards into tlpEobCards
    $tlpEobCards.Controls.Add($card1.Card, 0, 0)
    $tlpEobCards.Controls.Add($card2.Card, 0, 1)
    $tlpEobCards.Controls.Add($card3.Card, 0, 2)
    $tlpEobCards.Controls.Add($plbCard,    0, 3)

    $pnlScrollHost.Controls.Add($tlpEobCards)
    $splitEobContent.Panel1.Controls.Add($pnlScrollHost)

    #region Panel2: Raw X12 Drawer
    $pnlRawHost = [System.Windows.Forms.Panel]::new()
    $pnlRawHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlRawHost.BackColor = [System.Drawing.Color]::White

    $pnlRawBar = [System.Windows.Forms.Panel]::new()
    $pnlRawBar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlRawBar.Height = 34
    $pnlRawBar.BackColor = $clrSlate100
    $pnlRawBar.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $pnlRawBar.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $flpRawLeft = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpRawLeft.Dock = [System.Windows.Forms.DockStyle]::Fill
    $flpRawLeft.WrapContents = $false
    $flpRawLeft.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpRawLeft.BackColor = $clrSlate100

    $lblRawTitle = [System.Windows.Forms.Label]::new()
    $lblRawTitle.Text = 'Raw X12 Segments'
    $lblRawTitle.Font = $fontBold
    $lblRawTitle.ForeColor = $clrSlate800
    $lblRawTitle.AutoSize = $true
    $lblRawTitle.Padding = [System.Windows.Forms.Padding]::new(0, 3, 14, 0)

    $claimSegCnt = @(Get-SafeProp $ClaimDetail 'RawClaimSegments' @()).Count
    $fullSegCnt  = @(Get-SafeProp $ClaimDetail 'RawContextSegments' @()).Count

    $radRawClaim = [System.Windows.Forms.RadioButton]::new()
    $radRawClaim.Text = "Claim Only ($claimSegCnt)"
    $radRawClaim.AutoSize = $true
    $radRawClaim.Checked = $true
    $radRawClaim.Margin = [System.Windows.Forms.Padding]::new(0, 2, 12, 0)

    $radRawFull = [System.Windows.Forms.RadioButton]::new()
    $radRawFull.Text = "Check Header + Claim + PLB ($fullSegCnt)"
    $radRawFull.AutoSize = $true
    $radRawFull.Checked = $false
    $radRawFull.Margin = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $flpRawLeft.Controls.AddRange(@($lblRawTitle, $radRawClaim, $radRawFull))

    $flpRawRight = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpRawRight.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpRawRight.AutoSize = $true
    $flpRawRight.WrapContents = $false
    $flpRawRight.BackColor = $clrSlate100

    $btnCopyRaw = [System.Windows.Forms.Button]::new()
    $btnCopyRaw.Text = 'Copy Raw'
    $btnCopyRaw.Size = [System.Drawing.Size]::new(86, 24)
    $btnCopyRaw.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnCopyRaw.FlatStyle = [System.Windows.Forms.FlatStyle]::System

    $flpRawRight.Controls.Add($btnCopyRaw)
    $pnlRawBar.Controls.Add($flpRawLeft)
    $pnlRawBar.Controls.Add($flpRawRight)

    $rtbRaw = [System.Windows.Forms.RichTextBox]::new()
    $rtbRaw.Dock = [System.Windows.Forms.DockStyle]::Fill
    $rtbRaw.ReadOnly = $true
    $rtbRaw.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $rtbRaw.BackColor = [System.Drawing.Color]::White
    $rtbRaw.ForeColor = $clrSlate900
    $rtbRaw.Font = $fontMono
    $rtbRaw.WordWrap = $false
    $rtbRaw.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both

    $pnlRawHost.Controls.Add($rtbRaw)
    $pnlRawHost.Controls.Add($pnlRawBar)
    $splitEobContent.Panel2.Controls.Add($pnlRawHost)
    #endregion

    # Assemble Form in correct Dock order (Fill first, then Tops in reverse visual order)
    $form.Controls.Add($splitEobContent)
    $form.Controls.Add($pnlCheckBannerWrap)
    $form.Controls.Add($pnlEobHeader)

    # Copy-feedback timer (disposed in FormClosed)
    $copyFeedbackTimer = [System.Windows.Forms.Timer]::new()
    $copyFeedbackTimer.Interval = 1500
    $disposables.Add($copyFeedbackTimer)

    # Central UI Context object attached to $form.Tag and every event-emitting control's .Tag
    $ctx = [PSCustomObject]@{
        Form              = $form
        State             = $state
        ScrollHost        = $pnlScrollHost
        CardsTable        = $tlpEobCards
        LinesGrid         = $dgvEobLines
        LineExtrasPanel   = $pnlLineExtras
        LineExtrasLabel   = $lblLineExtras
        LinesFooterPanel  = $pnlLinesFooter
        LinesFooterLabel  = $lblLinesFooter
        PlbCard           = $plbCard
        PlbBody           = $plbBody
        PlbHeaderBtn      = $plbHeaderBtn
        PlbGrid           = $dgvPlb
        SplitContent      = $splitEobContent
        RawTextBox        = $rtbRaw
        RadRawClaim       = $radRawClaim
        RadRawFull        = $radRawFull
        StatusBadge       = $lblStatusBadge
        MathBadge         = $kpiMath.ValueLabel
        CheckMathBadge    = $lblChkMathBadge
        BtnModeDetails    = $btnModeDetails
        BtnModeX12        = $btnRawToggle
        BtnCopySummary    = $btnCopySummary
        BtnRawToggle      = $btnRawToggle
        BtnPrint          = $btnPrint
        BtnClose          = $btnClose
        BtnCopyRaw        = $btnCopyRaw
        CopyFeedbackTimer = $copyFeedbackTimer
    }

    foreach ($ctrl in @(
        $form, $pnlScrollHost, $dgvEobLines, $plbHeaderBtn,
        $btnModeDetails, $btnCopySummary, $btnRawToggle, $btnPrint, $btnClose,
        $radRawClaim, $radRawFull, $btnCopyRaw, $copyFeedbackTimer
    )) {
        $ctrl.Tag = $ctx
    }

    #region Event Wiring (Zero Closure Dependencies — Always Resolve $sender.Tag!)

    $form.add_KeyDown({
        param($sender, $e)
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
            $e.Handled = $true
            $sender.Close()
        }
    })

    $form.add_Shown({
        param($sender, $e)
        Invoke-X12EobSyncCardWidths -Ctx $sender.Tag
    })

    $pnlScrollHost.add_SizeChanged({
        param($sender, $e)
        Invoke-X12EobSyncCardWidths -Ctx $sender.Tag
    })

    $btnCopySummary.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $txt = Get-X12EobPlainTextSummary -Ctx $cObj
        try {
            [System.Windows.Forms.Clipboard]::SetText($txt)
            $cObj.BtnCopySummary.Text = 'Copied!'
            $cObj.CopyFeedbackTimer.Stop()
            $cObj.CopyFeedbackTimer.Start()
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Unable to access clipboard: $($_.Exception.Message)",
                'Copy Summary',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    })

    $copyFeedbackTimer.add_Tick({
        param($sender, $e)
        $sender.Stop()
        $cObj = $sender.Tag
        if ($null -ne $cObj -and $null -ne $cObj.BtnCopySummary -and -not $cObj.BtnCopySummary.IsDisposed) {
            $cObj.BtnCopySummary.Text = 'Copy Summary'
        }
        if ($null -ne $cObj -and $null -ne $cObj.BtnCopyRaw -and -not $cObj.BtnCopyRaw.IsDisposed) {
            $cObj.BtnCopyRaw.Text = 'Copy Raw'
        }
    })

    $btnModeDetails.add_Click({
        param($sender, $e)
        Invoke-X12EobSetViewMode -Ctx $sender.Tag -Mode 'Details'
    })

    $btnRawToggle.add_Click({
        param($sender, $e)
        Invoke-X12EobSetViewMode -Ctx $sender.Tag -Mode 'X12'
    })

    $btnPrint.add_Click({
        param($sender, $e)
        [System.Windows.Forms.MessageBox]::Show(
            "EOB Remittance Print / PDF export is scheduled for Milestone 7.`r`nIn the meantime, you can click 'Copy Summary' to copy a structured plain-text EOB remittance summary.",
            'Print EOB Remittance (Milestone 7)',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
    })

    $btnClose.add_Click({
        param($sender, $e)
        $sender.Tag.Form.Close()
    })

    $dgvEobLines.add_SelectionChanged({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.SuppressLineSelection) { return }
        Invoke-X12EobRenderLineExtras -Ctx $cObj
    })

    $plbHeaderBtn.add_Click({
        param($sender, $e)
        Invoke-X12EobTogglePlb -Ctx $sender.Tag
    })

    $radRawClaim.add_CheckedChanged({
        param($sender, $e)
        if (-not $sender.Checked) { return }
        $cObj = $sender.Tag
        $cObj.State.RawMode = 'ClaimOnly'
        Invoke-X12EobRenderRawText -Ctx $cObj
    })

    $radRawFull.add_CheckedChanged({
        param($sender, $e)
        if (-not $sender.Checked) { return }
        $cObj = $sender.Tag
        $cObj.State.RawMode = 'FullContext'
        Invoke-X12EobRenderRawText -Ctx $cObj
    })

    $btnCopyRaw.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $rawTxt = $cObj.RawTextBox.Text
        if ([string]::IsNullOrEmpty($rawTxt)) {
            $rawTxt = Get-EobRawText -ClaimDetail $cObj.State.ClaimDetail -Mode $cObj.State.RawMode
        }
        try {
            [System.Windows.Forms.Clipboard]::SetText($rawTxt)
            $cObj.BtnCopyRaw.Text = 'Copied!'
            $cObj.CopyFeedbackTimer.Stop()
            $cObj.CopyFeedbackTimer.Start()
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Unable to access clipboard: $($_.Exception.Message)",
                'Copy Raw X12',
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
        }
    })

    $form.add_FormClosed({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($null -eq $cObj) { return }
        try {
            if ($null -ne $cObj.CopyFeedbackTimer) {
                $cObj.CopyFeedbackTimer.Stop()
            }
        } catch { }
        if ($null -ne $cObj.State -and $null -ne $cObj.State.Disposables) {
            foreach ($disp in @($cObj.State.Disposables)) {
                try {
                    if ($null -ne $disp) { $disp.Dispose() }
                } catch { }
            }
            $cObj.State.Disposables.Clear()
        }
    })

    #endregion

    # Initial selection, line extras & card width sync
    if ($dgvEobLines.Visible -and $dgvEobLines.Rows.Count -gt 0) {
        $dgvEobLines.ClearSelection()
        $dgvEobLines.Rows[0].Selected = $true
        Invoke-X12EobRenderLineExtras -Ctx $ctx
    }
    Invoke-X12EobSyncCardWidths -Ctx $ctx

    return $form
}

function Show-X12EobForm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ClaimSummary,
        [Parameter(Mandatory)]
        $ClaimDetail,
        $CheckSummary = $null,
        [System.Windows.Forms.IWin32Window]$Owner = $null
    )

    $form = New-X12EobForm -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail -CheckSummary $CheckSummary
    if ($null -ne $Owner) {
        $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $form.Show($Owner)
    } else {
        $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
        $form.Show()
    }
    return $form
}

#endregion
