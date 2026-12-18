#Requires -Version 5.1
<#
.SYNOPSIS
    Authentic NUCC 02/12 CMS-1500 Paper Claim Form View for ANSI X12 837P/835 Viewer.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + WinForms + built-in .NET Framework 4.x.
    No external modules, no Add-Type C# compilation.
    Closely follows the authentic spatial layout of the NUCC 02/12 CMS-1500 paper claim form
    with a modern, high-contrast Navy/Slate palette on a crisp white paper canvas.

    Uses top-level context-driven controller functions (-Ctx) and Control.Tag bindings
    to avoid PowerShell 5.1 scriptblock closure scoping pitfalls.

    Exports:
      - New-X12Cms1500Form -ClaimSummary $sum -ClaimDetail $detail
      - Show-X12Cms1500Form -ClaimSummary $sum -ClaimDetail $detail [-Owner $ownerForm]
      - Invoke-X12Cms1500RenderLines -Ctx $ctx
      - Invoke-X12Cms1500ToggleCob -Ctx $ctx
      - Invoke-X12Cms1500ToggleRaw -Ctx $ctx
      - Invoke-X12Cms1500RenderRawText -Ctx $ctx
      - Get-X12Cms1500PlainTextSummary -ClaimSummary $sum -ClaimDetail $detail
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

function Format-Cms1500Address {
    param($Entity)
    if ($null -eq $Entity) { return '' }
    $a1 = [string](Get-SafeProp $Entity 'Address1' '')
    $a2 = [string](Get-SafeProp $Entity 'Address2' '')
    $city = [string](Get-SafeProp $Entity 'City' '')
    $st = [string](Get-SafeProp $Entity 'State' '')
    $zip = [string](Get-SafeProp $Entity 'Zip' '')
    $cc = [string](Get-SafeProp $Entity 'CountryCode' '')

    $lines = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($a1)) { $lines.Add($a1.Trim()) }
    if (-not [string]::IsNullOrWhiteSpace($a2)) { $lines.Add($a2.Trim()) }

    $csz = ''
    if ($city -and $st) { $csz = "$city, $st" }
    elseif ($city)      { $csz = $city }
    elseif ($st)        { $csz = $st }
    if ($zip) {
        $csz = if ($csz) { "$csz $zip" } else { $zip }
    }
    if ($cc) {
        $csz = if ($csz) { "$csz ($cc)" } else { $cc }
    }
    if (-not [string]::IsNullOrWhiteSpace($csz)) { $lines.Add($csz.Trim()) }
    return ($lines -join "`r`n")
}

function Format-Cms1500AddressSingleLine {
    param($Entity)
    $multi = Format-Cms1500Address -Entity $Entity
    if ([string]::IsNullOrWhiteSpace($multi)) { return '' }
    return ($multi -replace "`r`n", ', ')
}

function ConvertTo-Cms1500DxLetter {
    param([AllowNull()][AllowEmptyString()][string]$PointerText)
    if ([string]::IsNullOrWhiteSpace($PointerText)) { return '' }
    [int]$num = 0
    if ([int]::TryParse($PointerText.Trim(), [ref]$num) -and $num -ge 1 -and $num -le 12) {
        return [string][char](64 + $num)
    }
    return $PointerText.Trim()
}

function Format-Cms1500Units {
    param(
        $UnitsValue,
        [AllowNull()][AllowEmptyString()][string]$UnitBasis = ''
    )
    $dec = [decimal]0
    if ($null -ne $UnitsValue) {
        try { $dec = [decimal]$UnitsValue } catch { $dec = [decimal]0 }
    }
    $txt = if ($dec -eq [Math]::Truncate($dec)) {
        [string]([int64]$dec)
    } else {
        $dec.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    if (-not [string]::IsNullOrWhiteSpace($UnitBasis) -and $UnitBasis -ne 'UN') {
        return "$txt $UnitBasis"
    }
    return $txt
}

function Get-Cms1500DosRangeText {
    param($ClaimSummary)
    $e = [string](Get-SafeProp $ClaimSummary 'EarliestDos' '')
    $l = [string](Get-SafeProp $ClaimSummary 'LatestDos' '')
    if ($e -and $l -and $e -ne $l) { return "$e - $l" }
    if ($e) { return $e }
    if ($l) { return $l }
    return '—'
}

function Get-Cms1500SafeIcn {
    <#
    STRICT RULE: NEVER return or display an ICN when FrequencyCode is '1' (Original) or blank.
    #>
    param(
        $ClaimSummary,
        $ClaimDetail
    )
    $claim = Get-SafeProp $ClaimDetail 'Claim' $null
    $freq = [string](Get-SafeProp $claim 'FrequencyCode' (Get-SafeProp $ClaimSummary 'FrequencyCode' ''))
    $freq = $freq.Trim()
    if ([string]::IsNullOrEmpty($freq) -or $freq -eq '1') {
        return ''
    }
    $icn = [string](Get-SafeProp $claim 'ICN' (Get-SafeProp $ClaimSummary 'ICN' ''))
    return $icn.Trim()
}

function Get-Cms1500AcceptAssignmentText {
    param([AllowNull()][AllowEmptyString()][string]$Code)
    switch ($Code) {
        'A' { return 'Yes (A · Assigned)' }
        'B' { return 'Lab Only (B · Clinical Lab)' }
        'C' { return 'No (C · Not Assigned)' }
        default { if ($Code) { return $Code } else { return '—' } }
    }
}

function Format-Cms1500AcceptAssignmentChecks {
    param([AllowNull()][AllowEmptyString()][string]$Code)
    $c = if ($null -ne $Code) { $Code.Trim().ToUpperInvariant() } else { '' }
    switch ($c) {
        'A' { return '[X] YES   [ ] NO' }
        'B' { return '[X] YES (Lab)  [ ] NO' }
        'C' { return '[ ] YES   [X] NO' }
        default {
            if ($c) { return "[ ] YES   [ ] NO  ($c)" }
            return '[ ] YES   [ ] NO'
        }
    }
}

function Get-Cms1500BenefitsAssignmentText {
    param([AllowNull()][AllowEmptyString()][string]$Code)
    switch ($Code) {
        'Y' { return 'Yes (Y · Assigned)' }
        'N' { return 'No (N · Not Assigned)' }
        'W' { return 'Not Applicable (W)' }
        default { if ($Code) { return $Code } else { return '—' } }
    }
}

function Get-Cms1500ReleaseOfInfoText {
    param(
        [AllowNull()][AllowEmptyString()][string]$RoiCode,
        [AllowNull()][AllowEmptyString()][string]$SigSource = ''
    )
    $parts = [System.Collections.Generic.List[string]]::new()
    switch ($RoiCode) {
        'Y' { $parts.Add('Yes (Y · Signed Release)') }
        'I' { $parts.Add('Informed Consent (I)') }
        default { if ($RoiCode) { $parts.Add($RoiCode) } }
    }
    if ($SigSource -eq 'P') {
        $parts.Add('Signature on File (P)')
    } elseif (-not [string]::IsNullOrWhiteSpace($SigSource)) {
        $parts.Add("SigSrc: $SigSource")
    }
    if ($parts.Count -eq 0) { return '—' }
    return ($parts -join ' · ')
}

function Format-Cms1500Box1Checkboxes {
    param(
        [AllowNull()][AllowEmptyString()][string]$ClaimFilingCode,
        [AllowNull()][AllowEmptyString()][string]$ClaimFilingLabel = ''
    )
    $code = if ($null -ne $ClaimFilingCode) { $ClaimFilingCode.Trim().ToUpperInvariant() } else { '' }
    $slot = switch ($code) {
        { $_ -in @('MB', 'MA') } { 'MEDICARE' }
        'MC'                     { 'MEDICAID' }
        'CH'                     { 'TRICARE' }
        'VA'                     { 'CHAMPVA' }
        { $_ -in @('BL', 'CI', 'HM', '12', '13', '14', '15', '16', 'AM', 'DS', 'EP', 'LM', 'PO', 'FI', 'TV') } { 'GROUP' }
        'FL'                     { 'FECA' }
        default                  { if ($code) { 'OTHER' } else { '' } }
    }

    $cMed = if ($slot -eq 'MEDICARE') { '[X]' } else { '[ ]' }
    $cMcd = if ($slot -eq 'MEDICAID') { '[X]' } else { '[ ]' }
    $cTri = if ($slot -eq 'TRICARE')  { '[X]' } else { '[ ]' }
    $cChm = if ($slot -eq 'CHAMPVA')  { '[X]' } else { '[ ]' }
    $cGrp = if ($slot -eq 'GROUP')    { '[X]' } else { '[ ]' }
    $cFec = if ($slot -eq 'FECA')     { '[X]' } else { '[ ]' }
    $cOth = if ($slot -eq 'OTHER')    { '[X]' } else { '[ ]' }

    $row1 = "$cMed MEDICARE   $cMcd MEDICAID   $cTri TRICARE   $cChm CHAMPVA   $cGrp GROUP HEALTH PLAN   $cFec FECA   $cOth OTHER"
    $rawSub = if ($code -and $ClaimFilingLabel) {
        "SBR09: $code · $ClaimFilingLabel"
    } elseif ($code) {
        "SBR09: $code"
    } else {
        ''
    }

    return [PSCustomObject]@{
        CheckboxLine = $row1
        CodeSubLine  = $rawSub
    }
}

function Format-Cms1500DobSex {
    param(
        [AllowNull()][AllowEmptyString()][string]$BirthDate,
        [AllowNull()][AllowEmptyString()][string]$Gender
    )
    $dob = if ([string]::IsNullOrWhiteSpace($BirthDate)) { '—' } else { $BirthDate.Trim() }
    $g   = if ($null -ne $Gender) { $Gender.Trim().ToUpperInvariant() } else { '' }
    $mCk = if ($g -eq 'M') { '[X] M' } else { '[ ] M' }
    $fCk = if ($g -eq 'F') { '[X] F' } else { '[ ] F' }
    $extra = if ($g -and $g -ne 'M' -and $g -ne 'F') { " ($g)" } else { '' }
    return "$dob     $mCk   $fCk$extra"
}

function Format-Cms1500RelationshipChecks {
    param(
        [AllowNull()][AllowEmptyString()][string]$RelCode,
        [AllowNull()][AllowEmptyString()][string]$RelLabel = ''
    )
    $rc = if ($null -ne $RelCode) { $RelCode.Trim() } else { '' }
    $isSelf   = ($rc -eq '18')
    $isSpouse = ($rc -eq '01')
    $isChild  = ($rc -eq '19')
    $isOther  = (-not [string]::IsNullOrWhiteSpace($rc) -and -not $isSelf -and -not $isSpouse -and -not $isChild)

    $s1 = if ($isSelf)   { '[X] Self' }   else { '[ ] Self' }
    $s2 = if ($isSpouse) { '[X] Spouse' } else { '[ ] Spouse' }
    $s3 = if ($isChild)  { '[X] Child' }  else { '[ ] Child' }
    $s4 = if ($isOther)  { '[X] Other' }  else { '[ ] Other' }

    $txt = "$s1   $s2`r`n$s3   $s4"
    if ($isOther -and $RelLabel) {
        $txt += " ($RelLabel · $rc)"
    }
    return $txt
}

function Get-Cms1500LineSum {
    param($ServiceLines)
    $sum = [decimal]0
    foreach ($sl in @($ServiceLines)) {
        if ($null -eq $sl) { continue }
        $sum += [decimal](Get-SafeProp $sl 'ChargeAmount' 0)
    }
    return $sum
}

function Get-Cms1500PriorPayerPaidSum {
    param($CobList)
    $sum = [decimal]0
    $hasAny = $false
    foreach ($cob in @($CobList)) {
        if ($null -eq $cob) { continue }
        $paid = Get-SafeProp $cob 'PayerPaidAmount' $null
        if ($null -ne $paid) {
            $sum += [decimal]$paid
            $hasAny = $true
        }
    }
    return [PSCustomObject]@{
        HasAny = $hasAny
        Total  = $sum
    }
}

function Get-Cms1500OutsideLabInfo {
    param($ServiceLines)
    $sum = [decimal]0
    $count = 0
    foreach ($sl in @($ServiceLines)) {
        if ($null -eq $sl) { continue }
        $ps = Get-SafeProp $sl 'PurchasedService' $null
        if ($null -ne $ps) {
            $count++
            $sum += [decimal](Get-SafeProp $ps 'Charge' 0)
        }
    }
    return [PSCustomObject]@{
        HasOutsideLab = ($count -gt 0)
        Count         = $count
        TotalCharge   = $sum
    }
}

function Get-Cms1500ProviderContactPhone {
    param($Entity)
    if ($null -eq $Entity) { return '' }
    $contacts = @(Get-SafeProp $Entity 'Contacts' @())
    foreach ($c in $contacts) {
        $comms = @(Get-SafeProp $c 'Communications' @())
        foreach ($cm in $comms) {
            $q = [string](Get-SafeProp $cm 'Qualifier' '')
            $n = [string](Get-SafeProp $cm 'Number' '')
            if ($n -and ($q -eq 'TE' -or $q -eq 'FX' -or $q -eq 'EM')) {
                $prefix = switch ($q) { 'TE' { 'Tel' } 'FX' { 'Fax' } 'EM' { 'Email' } default { $q } }
                return "${prefix}: $n"
            }
        }
    }
    return ''
}

function Get-Cms1500RawText {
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

function Get-X12Cms1500PlainTextSummary {
    [CmdletBinding(DefaultParameterSetName = 'ByData')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByData')]
        $ClaimSummary,
        [Parameter(Mandatory, ParameterSetName = 'ByData')]
        $ClaimDetail,
        [Parameter(Mandatory, ParameterSetName = 'ByCtx')]
        $Ctx
    )

    if ($PSCmdlet.ParameterSetName -eq 'ByCtx') {
        $ClaimSummary = $Ctx.State.ClaimSummary
        $ClaimDetail  = $Ctx.State.ClaimDetail
    }

    $claim   = Get-SafeProp $ClaimDetail 'Claim' $null
    $sub     = Get-SafeProp $ClaimDetail 'Subscriber' $null
    $sbr     = Get-SafeProp $sub 'SBR' $null
    $payer   = Get-SafeProp $ClaimDetail 'Payer' $null
    $patRaw  = Get-SafeProp $ClaimDetail 'Patient' $null
    $hasDistinctPat = ($null -ne $patRaw)
    $patObj  = if ($hasDistinctPat) { $patRaw } else { $sub }
    $bp      = Get-SafeProp $ClaimDetail 'BillingProvider' $null
    $payTo   = Get-SafeProp $ClaimDetail 'PayToProvider' $null
    $cProvs  = Get-SafeProp $ClaimDetail 'ClaimProviders' $null
    $lines   = @(Get-SafeProp $ClaimDetail 'ServiceLines' @())
    $cobList = @(Get-SafeProp $ClaimDetail 'COB' @())
    $dxList  = @(Get-SafeProp $claim 'Diagnoses' @())

    $invoice    = [string](Get-SafeProp $claim 'Invoice' (Get-SafeProp $ClaimSummary 'Invoice' ''))
    $freqCode   = [string](Get-SafeProp $claim 'FrequencyCode' (Get-SafeProp $ClaimSummary 'FrequencyCode' ''))
    $freqLabel  = [string](Get-SafeProp $claim 'FrequencyLabel' (Get-SafeProp $ClaimSummary 'FrequencyLabel' ''))
    $safeIcn    = Get-Cms1500SafeIcn -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail
    $claimTotal = [decimal](Get-SafeProp $claim 'TotalCharge' (Get-SafeProp $ClaimSummary 'TotalCharge' 0))
    $lineSum    = Get-Cms1500LineSum -ServiceLines $lines

    $sb = [System.Text.StringBuilder]::new(4096)
    [void]$sb.AppendLine("================================================================================")
    [void]$sb.AppendLine("CMS-1500 CLAIM SUMMARY — INVOICE: $invoice")
    [void]$sb.AppendLine("File: $(Get-SafeProp $ClaimSummary 'FileName')  |  Filing: $(Get-SafeProp $ClaimSummary 'FilingOrder')  |  Freq: $freqCode ($freqLabel)")
    [void]$sb.AppendLine("DOS: $(Get-Cms1500DosRangeText $ClaimSummary)  |  Total Charge (Box 28): $("{0:C2}" -f $claimTotal)")
    [void]$sb.AppendLine("================================================================================")

    # Payer Banner (2010BB)
    $payName = [string](Get-SafeProp $payer 'FormattedName' (Get-SafeProp $ClaimSummary 'PayerName' ''))
    $payId   = [string](Get-SafeProp $payer 'Id' (Get-SafeProp $ClaimSummary 'PayerId' ''))
    $payAddr = Format-Cms1500AddressSingleLine -Entity $payer
    $cfiCode = [string](Get-SafeProp $sbr 'ClaimFilingCode' (Get-SafeProp $ClaimSummary 'ClaimFilingIndicator' ''))
    $cfiLbl  = [string](Get-SafeProp $sbr 'ClaimFilingLabel' '')
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("PAYER (2010BB): $payName [ID: $payId]")
    if ($payAddr) { [void]$sb.AppendLine("  Address : $payAddr") }
    [void]$sb.AppendLine("  Box 1   : $cfiCode $(if ($cfiLbl) { "($cfiLbl)" })")

    # Section A: Patient & Insured
    $patDmg = Get-SafeProp $patObj 'Demographics' $null
    $subDmg = Get-SafeProp $sub 'Demographics' $null
    $patName = [string](Get-SafeProp $patObj 'FormattedName' (Get-SafeProp $ClaimSummary 'PatientName' ''))
    $subName = [string](Get-SafeProp $sub 'FormattedName' (Get-SafeProp $ClaimSummary 'MemberName' ''))
    $relCode = [string](Get-SafeProp $ClaimSummary 'PatientRelationshipCode' '')
    $relLbl  = [string](Get-SafeProp $ClaimSummary 'PatientRelationship' '')

    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- SECTION A: PATIENT & INSURED (BOXES 1-13) ---")
    [void]$sb.AppendLine("  Box 1a Insured ID     : $(Get-SafeProp $sub 'Id' (Get-SafeProp $ClaimSummary 'MemberId'))")
    [void]$sb.AppendLine("  Box 2  Patient Name   : $patName")
    [void]$sb.AppendLine("  Box 3  Patient DOB/Sex: $(Get-SafeProp $patDmg 'BirthDate' '—') / $(Get-SafeProp $patDmg 'Gender' '—')")
    [void]$sb.AppendLine("  Box 4  Insured Name   : $(if ($relCode -eq '18' -and -not $hasDistinctPat) { "$subName (Same as Patient)" } else { $subName })")
    [void]$sb.AppendLine("  Box 5  Patient Addr   : $(Format-Cms1500AddressSingleLine -Entity $patObj)")
    [void]$sb.AppendLine("  Box 6  Relationship   : $relLbl ($relCode)")
    [void]$sb.AppendLine("  Box 7  Insured Addr   : $(Format-Cms1500AddressSingleLine -Entity $sub)")
    [void]$sb.AppendLine("  Box 11 Group/Policy # : $(Get-SafeProp $sbr 'GroupOrPolicyNumber' '—')")
    [void]$sb.AppendLine("  Box 11a Insured DOB   : $(Get-SafeProp $subDmg 'BirthDate' '—') / $(Get-SafeProp $subDmg 'Gender' '—')")
    [void]$sb.AppendLine("  Box 11c Plan Name     : $(Get-SafeProp $sbr 'GroupOrPlanName' '—')")
    [void]$sb.AppendLine("  Box 11d Other Plan?   : $(if ($cobList.Count -gt 0) { "YES ($($cobList.Count) COB payer(s))" } else { 'NO' })")
    if ($cobList.Count -gt 0) {
        $c0 = $cobList[0]
        $c0Sub = Get-SafeProp $c0 'OtherSubscriber' $null
        $c0Pay = Get-SafeProp $c0 'OtherPayer' $null
        $c0Sbr = Get-SafeProp $c0 'SBR' $null
        [void]$sb.AppendLine("  Box 9  Other Insured  : $(Get-SafeProp $c0Sub 'FormattedName' '—')  |  9a Group: $(Get-SafeProp $c0Sbr 'GroupOrPolicyNumber' '—')  |  9d Payer: $(Get-SafeProp $c0Pay 'FormattedName' '—')")
    }
    [void]$sb.AppendLine("  Box 12 Release / Sig  : $(Get-Cms1500ReleaseOfInfoText -RoiCode (Get-SafeProp $claim 'ReleaseOfInfo') -SigSource (Get-SafeProp $claim 'PatientSignatureSource'))")
    [void]$sb.AppendLine("  Box 13 Assignment     : $(Get-Cms1500BenefitsAssignmentText -Code (Get-SafeProp $claim 'BenefitsAssignment'))")

    # Section B: Clinical, Dates, Diagnoses & References
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- SECTION B: CLINICAL, DATES, DIAGNOSES & REFERENCES (BOXES 14-23) ---")
    $refProv = Get-SafeProp $cProvs 'ReferringProvider' $null
    if ($null -ne $refProv) {
        [void]$sb.AppendLine("  Box 17 Referring Prov : $(Get-SafeProp $refProv 'FormattedName') [NPI: $(Get-SafeProp $refProv 'Id')]")
    }
    $labInfo = Get-Cms1500OutsideLabInfo -ServiceLines $lines
    [void]$sb.AppendLine("  Box 20 Outside Lab    : $(if ($labInfo.HasOutsideLab) { "YES — $("{0:C2}" -f $labInfo.TotalCharge)" } else { 'NO' })")
    if ($dxList.Count -gt 0) {
        $dxParts = [System.Collections.Generic.List[string]]::new()
        foreach ($d in $dxList) {
            $ltr = ConvertTo-Cms1500DxLetter ([string](Get-SafeProp $d 'Pointer'))
            $dxParts.Add("$ltr. $(Get-SafeProp $d 'FormattedCode')")
        }
        [void]$sb.AppendLine("  Box 21 Diagnoses      : $($dxParts -join '  |  ')")
    }
    $notes = @(Get-SafeProp $claim 'Notes' @())
    if ($notes.Count -gt 0) {
        $nTxt = (@($notes | ForEach-Object { "[$(Get-SafeProp $_ 'Code')] $(Get-SafeProp $_ 'Text')" })) -join ' ; '
        [void]$sb.AppendLine("  Box 19 Remarks        : $nTxt")
    }
    # STRICT RULE: NEVER include ICN when FrequencyCode == '1'
    if ($safeIcn) {
        [void]$sb.AppendLine("  Box 22 Resubmission   : Code $freqCode ($freqLabel)  |  Original Ref # (ICN): $safeIcn")
    } else {
        [void]$sb.AppendLine("  Box 22 Resubmission   : Code $freqCode ($freqLabel)")
    }
    $b23Parts = [System.Collections.Generic.List[string]]::new()
    $pa  = [string](Get-SafeProp $claim 'PriorAuthorization' '')
    $ref = [string](Get-SafeProp $claim 'ReferralNumber' '')
    $cl  = [string](Get-SafeProp $claim 'CliaNumber' '')
    $mam = [string](Get-SafeProp $claim 'MammographyCertNumber' '')
    $mrn = [string](Get-SafeProp $claim 'MedicalRecordNumber' '')
    if ($pa)  { $b23Parts.Add("PriorAuth:$pa") }
    if ($ref) { $b23Parts.Add("Referral:$ref") }
    if ($cl)  { $b23Parts.Add("CLIA:$cl") }
    if ($mam) { $b23Parts.Add("Mammo:$mam") }
    if ($mrn) { $b23Parts.Add("MRN:$mrn") }
    if ($b23Parts.Count -gt 0) {
        [void]$sb.AppendLine("  Box 23 References     : $($b23Parts -join '  |  ')")
    }

    # Section C: Service Lines
    $claimRendNpi = [string](Get-SafeProp (Get-SafeProp $cProvs 'RenderingProvider' $null) 'Id' '')
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- SECTION C: SERVICE LINES (BOXES 24A-24J) [$($lines.Count) line(s)] ---")
    foreach ($sl in $lines) {
        $ln   = Get-SafeProp $sl 'LineNumber' ''
        $dos  = Get-SafeProp $sl 'ServiceDate' ''
        $pos  = Get-SafeProp $sl 'PlaceOfService' (Get-SafeProp $claim 'PlaceOfService' '')
        $proc = Get-SafeProp $sl 'ProcedureCode' ''
        $mods = @(Get-SafeProp $sl 'Modifiers' @())
        $procStr = if ($mods.Count -gt 0) { "$proc ($($mods -join ','))" } else { $proc }
        $ptrs = @(Get-SafeProp $sl 'DiagnosisPointers' @())
        $ltrs = @($ptrs | ForEach-Object { ConvertTo-Cms1500DxLetter ([string]$_) })
        $resDx = @(Get-SafeProp $sl 'ResolvedDiagnoses' @())
        $dxTxt = if ($resDx.Count -gt 0) { "$($ltrs -join ',') [$($resDx -join ', ')]" } else { $ltrs -join ',' }
        $chg   = [decimal](Get-SafeProp $sl 'ChargeAmount' 0)
        $units = Format-Cms1500Units -UnitsValue (Get-SafeProp $sl 'Units' 0) -UnitBasis (Get-SafeProp $sl 'UnitBasis' '')
        $lProvs = Get-SafeProp $sl 'Providers' $null
        $lRend  = Get-SafeProp $lProvs 'RenderingProvider' $null
        $npi    = [string](Get-SafeProp $lRend 'Id' $claimRendNpi)

        [void]$sb.AppendLine(("  #{0,-2} | {1,-10} | POS:{2,-2} | {3,-18} | Dx:{4,-22} | {5,10:C2} | Qty:{6,-4} | NPI:{7}" -f `
            $ln, $dos, $pos, $procStr, $dxTxt, $chg, $units, $npi))
    }
    [void]$sb.AppendLine(("  Line Total: {0:C2}  |  Claim Total (Box 28): {1:C2}" -f $lineSum, $claimTotal))

    # Section D: Billing, Totals & Providers
    $rendProv = Get-SafeProp $cProvs 'RenderingProvider' $null
    $facProv  = Get-SafeProp $cProvs 'ServiceFacility' $null
    $patPaid  = Get-SafeProp $claim 'PatientAmountPaid' $null
    $priorInfo = Get-Cms1500PriorPayerPaidSum -CobList $cobList
    $patPaidAmt   = if ($null -ne $patPaid) { [decimal]$patPaid } else { [decimal]0 }
    $amtPaidTotal = $patPaidAmt + $priorInfo.Total

    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("--- SECTION D: BILLING, TOTALS & PROVIDERS (BOXES 25-33) ---")
    [void]$sb.AppendLine("  Box 25 Tax ID         : $(Get-SafeProp $ClaimSummary 'BillingProviderTaxId' '—')")
    [void]$sb.AppendLine("  Box 26 Account/Invoice: $invoice")
    [void]$sb.AppendLine("  Box 27 Accept Assign  : $(Get-Cms1500AcceptAssignmentText -Code (Get-SafeProp $claim 'AcceptAssignment'))")
    [void]$sb.AppendLine(("  Box 28 Total Charge   : {0:C2}" -f $claimTotal))
    [void]$sb.AppendLine(("  Box 29 Amount Paid    : {0:C2}" -f $amtPaidTotal))
    [void]$sb.AppendLine("  Box 31 Rendering Prov : $(if ($null -ne $rendProv) { "$(Get-SafeProp $rendProv 'FormattedName') [NPI: $(Get-SafeProp $rendProv 'Id')]" } else { '—' })")
    [void]$sb.AppendLine("  Box 32 Facility       : $(if ($null -ne $facProv) { "$(Get-SafeProp $facProv 'FormattedName') — $(Format-Cms1500AddressSingleLine -Entity $facProv)" } else { '—' })")
    [void]$sb.AppendLine("  Box 33 Billing Prov   : $(Get-SafeProp $bp 'FormattedName') [NPI: $(Get-SafeProp $bp 'Id')] — $(Format-Cms1500AddressSingleLine -Entity $bp)")
    if ($null -ne $payTo) {
        [void]$sb.AppendLine("  Pay-To (2010AB)       : $(Get-SafeProp $payTo 'FormattedName') — $(Format-Cms1500AddressSingleLine -Entity $payTo)")
    }

    # Section E: COB
    if ($cobList.Count -gt 0) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("--- SECTION E: PRIOR PAYER / COB / EOB ($($cobList.Count) payer(s)) ---")
        foreach ($cob in $cobList) {
            $csbr = Get-SafeProp $cob 'SBR' $null
            $op   = Get-SafeProp $cob 'OtherPayer' $null
            $paid = Get-SafeProp $cob 'PayerPaidAmount' $null
            $rem  = Get-SafeProp $cob 'RemainingPatientLiability' $null
            $ncov = Get-SafeProp $cob 'NonCoveredAmount' $null
            $adt  = [string](Get-SafeProp $cob 'AdjudicationDate' '')
            [void]$sb.AppendLine("  * [$(Get-SafeProp $csbr 'PayerSequenceLabel')] $(Get-SafeProp $op 'FormattedName') [ID: $(Get-SafeProp $op 'Id')]")
            $mParts = [System.Collections.Generic.List[string]]::new()
            if ($null -ne $paid) { $mParts.Add("Paid: $("{0:C2}" -f [decimal]$paid)") }
            if ($null -ne $rem)  { $mParts.Add("Rem Pat Liab: $("{0:C2}" -f [decimal]$rem)") }
            if ($null -ne $ncov) { $mParts.Add("Non-Cov: $("{0:C2}" -f [decimal]$ncov)") }
            if ($adt)            { $mParts.Add("Adj Date: $adt") }
            if ($mParts.Count -gt 0) { [void]$sb.AppendLine("      $($mParts -join ' | ')") }
        }
    }

    return $sb.ToString()
}

#endregion

#region Paper Form Grid Layout Helpers (Pure PS 5.1, Zero Closure Dependencies)

function New-Cms1500PaperBand {
    <#
    Creates a horizontal row band inside the CMS-1500 paper sheet using a TableLayoutPanel
    with crisp 1px #94A3B8 internal column dividers and bottom border (zero custom GDI paint).
    #>
    param(
        [single[]]$ColumnPercents,
        [System.Drawing.Color]$GridLineColor,
        [int]$BottomBorderHeight = 1
    )

    $tlp = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlp.AutoSize = $true
    $tlp.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlp.BackColor = $GridLineColor
    $tlp.CellBorderStyle = [System.Windows.Forms.TableLayoutPanelCellBorderStyle]::None
    $tlp.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlp.Padding = [System.Windows.Forms.Padding]::new(0, 0, 0, $BottomBorderHeight)
    $tlp.ColumnCount = $ColumnPercents.Length
    $tlp.RowCount = 1

    foreach ($pct in $ColumnPercents) {
        [void]$tlp.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, $pct))
    }
    [void]$tlp.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))

    return $tlp
}

function Add-Cms1500BandCells {
    <#
    Adds child controls across columns of a New-Cms1500PaperBand with exact 1px right dividers
    between columns (0px on the final right-most column).
    #>
    param(
        [Parameter(Mandatory)][System.Windows.Forms.TableLayoutPanel]$Band,
        [Parameter(Mandatory)][System.Windows.Forms.Control[]]$Cells
    )
    $count = $Cells.Length
    for ($i = 0; $i -lt $count; $i++) {
        $ctrl = $Cells[$i]
        if ($null -eq $ctrl) { continue }
        $ctrl.Dock = [System.Windows.Forms.DockStyle]::Fill
        $rightGap = if ($i -lt ($count - 1)) { 1 } else { 0 }
        $ctrl.Margin = [System.Windows.Forms.Padding]::new(0, 0, $rightGap, 0)
        $Band.Controls.Add($ctrl, $i, 0)
    }
}

function New-Cms1500StackedColumn {
    <#
    Creates a vertical stack of paper boxes inside a single band column with crisp 1px
    horizontal dividers between stacked boxes.
    #>
    param(
        [Parameter(Mandatory)][System.Windows.Forms.Control[]]$Rows,
        [System.Drawing.Color]$GridLineColor,
        [int]$LastRowStretchIndex = -1
    )

    $tlp = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlp.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlp.AutoSize = $true
    $tlp.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlp.BackColor = $GridLineColor
    $tlp.CellBorderStyle = [System.Windows.Forms.TableLayoutPanelCellBorderStyle]::None
    $tlp.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlp.Padding = [System.Windows.Forms.Padding]::new(0)
    $tlp.ColumnCount = 1
    $tlp.RowCount = $Rows.Length
    [void]$tlp.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 100))

    $count = $Rows.Length
    for ($r = 0; $r -lt $count; $r++) {
        if ($r -eq $LastRowStretchIndex) {
            [void]$tlp.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::Percent, 100))
        } else {
            [void]$tlp.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
        }
        $ctrl = $Rows[$r]
        $ctrl.Dock = [System.Windows.Forms.DockStyle]::Fill
        $botGap = if ($r -lt ($count - 1)) { 1 } else { 0 }
        $ctrl.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, $botGap)
        $tlp.Controls.Add($ctrl, 0, $r)
    }

    return $tlp
}

function New-Cms1500PaperCell {
    <#
    Creates a single authentic CMS-1500 numbered form box with tiny uppercase top-left
    box caption, optional top-right caption/badge, and crisp dark value below.
    #>
    param(
        [Parameter(Mandatory)][string]$Caption,
        [AllowNull()][AllowEmptyString()][string]$ValueText = '',
        [AllowNull()][AllowEmptyString()][string]$RightCaption = '',
        [AllowNull()][AllowEmptyString()][string]$SubText = '',
        [System.Drawing.Font]$CaptionFont,
        [System.Drawing.Font]$ValueFont,
        [System.Drawing.Font]$SubFont = $null,
        [System.Drawing.Color]$CaptionFg,
        [System.Drawing.Color]$ValueFg,
        [System.Drawing.Color]$EmptyFg,
        [System.Drawing.Color]$RightCaptionFg = [System.Drawing.Color]::Empty,
        [System.Drawing.Color]$BackColor = [System.Drawing.Color]::White,
        [string]$EmptyDisplay = '—',
        [int]$MinHeight = 40
    )

    $pnl = [System.Windows.Forms.Panel]::new()
    $pnl.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnl.AutoSize = $true
    $pnl.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnl.MinimumSize = [System.Drawing.Size]::new(0, $MinHeight)
    $pnl.BackColor = $BackColor
    $pnl.Padding = [System.Windows.Forms.Padding]::new(6, 3, 6, 5)
    $pnl.Margin = [System.Windows.Forms.Padding]::new(0)

    # Caption header row (supports optional right-aligned micro-caption like Phone or ICD Ind)
    $pnlCap = [System.Windows.Forms.Panel]::new()
    $pnlCap.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlCap.AutoSize = $true
    $pnlCap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlCap.BackColor = $BackColor
    $pnlCap.Margin = [System.Windows.Forms.Padding]::new(0)

    $lblCap = [System.Windows.Forms.Label]::new()
    $lblCap.Text = $Caption
    $lblCap.Font = $CaptionFont
    $lblCap.ForeColor = $CaptionFg
    $lblCap.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblCap.AutoSize = $true
    $lblCap.Margin = [System.Windows.Forms.Padding]::new(0)

    if (-not [string]::IsNullOrWhiteSpace($RightCaption)) {
        $lblCap.Dock = [System.Windows.Forms.DockStyle]::Left
        $lblRight = [System.Windows.Forms.Label]::new()
        $lblRight.Text = $RightCaption
        $lblRight.Font = $CaptionFont
        $lblRight.ForeColor = if ($RightCaptionFg -eq [System.Drawing.Color]::Empty) { $CaptionFg } else { $RightCaptionFg }
        $lblRight.Dock = [System.Windows.Forms.DockStyle]::Right
        $lblRight.AutoSize = $true
        $lblRight.TextAlign = [System.Drawing.ContentAlignment]::TopRight
        $pnlCap.Controls.Add($lblRight)
        $pnlCap.Controls.Add($lblCap)
    } else {
        $pnlCap.Controls.Add($lblCap)
    }

    $isEmpty = [string]::IsNullOrWhiteSpace($ValueText)
    $lblVal = [System.Windows.Forms.Label]::new()
    $lblVal.Text = if ($isEmpty) { $EmptyDisplay } else { $ValueText }
    $lblVal.Font = $ValueFont
    $lblVal.ForeColor = if ($isEmpty) { $EmptyFg } else { $ValueFg }
    $lblVal.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblVal.AutoSize = $true
    $lblVal.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)

    $lblSub = $null
    if (-not [string]::IsNullOrWhiteSpace($SubText)) {
        $lblSub = [System.Windows.Forms.Label]::new()
        $lblSub.Text = $SubText
        $lblSub.Font = if ($null -ne $SubFont) { $SubFont } else { $CaptionFont }
        $lblSub.ForeColor = $EmptyFg
        $lblSub.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblSub.AutoSize = $true
        $lblSub.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)
    }

    # Add Dock=Top in reverse visual order (bottom-most first)
    if ($null -ne $lblSub) { $pnl.Controls.Add($lblSub) }
    $pnl.Controls.Add($lblVal)
    $pnl.Controls.Add($pnlCap)

    return [PSCustomObject]@{
        Panel        = $pnl
        CaptionLabel = $lblCap
        ValueLabel   = $lblVal
        SubLabel     = $lblSub
    }
}

function New-Cms1500SectionRule {
    param(
        [System.Drawing.Color]$RuleColor,
        [int]$Height = 2
    )
    $p = [System.Windows.Forms.Panel]::new()
    $p.Dock = [System.Windows.Forms.DockStyle]::Top
    $p.Height = $Height
    $p.BackColor = $RuleColor
    $p.Margin = [System.Windows.Forms.Padding]::new(0)
    return $p
}

#endregion

#region Context-Driven Controller Functions (Exported)

function Invoke-X12Cms1500SyncCardWidths {
    param([Parameter(Mandatory)]$Ctx)

    $scrollHost = $Ctx.ScrollHost
    $tlp        = $Ctx.CardsTable
    if ($null -eq $scrollHost -or $null -eq $tlp) { return }

    $sbW = [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $targetW = [Math]::Max(920, $scrollHost.ClientSize.Width - 32 - $sbW)

    $tlp.SuspendLayout()
    try {
        if ($tlp.ColumnStyles.Count -gt 0) {
            $tlp.ColumnStyles[0].SizeType = [System.Windows.Forms.SizeType]::Absolute
            $tlp.ColumnStyles[0].Width = [single]$targetW
        }
        $tlp.Width = $targetW
    } finally {
        $tlp.ResumeLayout($true)
    }
}

function Invoke-X12Cms1500RenderLineExtras {
    param([Parameter(Mandatory)]$Ctx)

    $dgv = $Ctx.LinesGrid
    $pnl = $Ctx.LineExtrasPanel
    $lbl = $Ctx.LineExtrasLabel
    if ($null -eq $dgv -or $null -eq $pnl -or $null -eq $lbl) { return }

    if ($dgv.SelectedRows.Count -eq 0) {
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

    # 2410 Drug / NDC
    $drug = Get-SafeProp $sl 'Drug' $null
    if ($null -ne $drug) {
        $ndc  = [string](Get-SafeProp $drug 'NdcCode' '')
        $qty  = [string](Get-SafeProp $drug 'Quantity' '')
        $uom  = [string](Get-SafeProp $drug 'UnitOfMeasure' '')
        $upr  = [string](Get-SafeProp $drug 'UnitPrice' '')
        $dRefs = @(Get-SafeProp $drug 'References' @())
        $dTxt = [System.Collections.Generic.List[string]]::new()
        if ($ndc) { $dTxt.Add("N4$ndc (NDC: $ndc)") }
        if ($qty) { $dTxt.Add("Qty: $qty $uom".Trim()) }
        if ($upr) { $dTxt.Add("Unit Price: $upr") }
        foreach ($dr in $dRefs) {
            $dTxt.Add("$(Get-SafeProp $dr 'Qualifier'): $(Get-SafeProp $dr 'Value')")
        }
        if ($dTxt.Count -gt 0) {
            $parts.Add("Drug / NDC (2410): $($dTxt -join '  |  ')")
        }
    }

    # 2400 Line Notes
    $notes = @(Get-SafeProp $sl 'Notes' @())
    if ($notes.Count -gt 0) {
        $nItems = @($notes | ForEach-Object { "[$(Get-SafeProp $_ 'Code')] $(Get-SafeProp $_ 'Text')" })
        $parts.Add("Line Notes (2400 NTE): $($nItems -join '  ;  ')")
    }

    # REF*6R Line Control # and other line References
    $lcn = [string](Get-SafeProp $sl 'LineControlNumber' '')
    $lRefs = @(Get-SafeProp $sl 'References' @())
    $refBits = [System.Collections.Generic.List[string]]::new()
    if ($lcn) { $refBits.Add("Line Control # (6R): $lcn") }
    foreach ($lr in $lRefs) {
        $q = [string](Get-SafeProp $lr 'Qualifier' '')
        if ($q -eq '6R') { continue }
        $refBits.Add("$(Get-SafeProp $lr 'Label' $q): $(Get-SafeProp $lr 'Value')")
    }
    if ($refBits.Count -gt 0) {
        $parts.Add("Line References: $($refBits -join '  |  ')")
    }

    # 2420 Line-Level Providers
    $lProvs = Get-SafeProp $sl 'Providers' $null
    if ($null -ne $lProvs -and $lProvs -is [System.Collections.IDictionary] -and $lProvs.Count -gt 0) {
        $pBits = [System.Collections.Generic.List[string]]::new()
        foreach ($pk in $lProvs.Keys) {
            $pv = $lProvs[$pk]
            $pName = [string](Get-SafeProp $pv 'FormattedName' '')
            $pId   = [string](Get-SafeProp $pv 'Id' '')
            $pBits.Add("${pk}: $pName$(if ($pId) { " [ID: $pId]" })")
        }
        $parts.Add("Line Providers (2420): $($pBits -join '  |  ')")
    }

    # PS1 Purchased Service / Outside Lab
    $ps = Get-SafeProp $sl 'PurchasedService' $null
    if ($null -ne $ps) {
        $psId  = [string](Get-SafeProp $ps 'ProviderId' '')
        $psChg = [decimal](Get-SafeProp $ps 'Charge' 0)
        $parts.Add(("Outside Lab / Purchased Service (PS1): Provider={0}  Charge={1:C2}" -f $psId, $psChg))
    }

    # MEA Test Results
    $meas = @(Get-SafeProp $sl 'TestResults' @())
    if ($meas.Count -gt 0) {
        $mItems = @($meas | ForEach-Object { "$(Get-SafeProp $_ 'Qualifier')=$(Get-SafeProp $_ 'Value')" })
        $parts.Add("Test Results (MEA): $($mItems -join ', ')")
    }

    # PWK Line Attachments
    $atts = @(Get-SafeProp $sl 'Attachments' @())
    if ($atts.Count -gt 0) {
        $aItems = @($atts | ForEach-Object { "Type:$(Get-SafeProp $_ 'ReportType') Trans:$(Get-SafeProp $_ 'TransmissionCode') Ctrl:$(Get-SafeProp $_ 'AttachmentControlNo')" })
        $parts.Add("Attachments (PWK): $($aItems -join ' ; ')")
    }

    # 2430 Line Adjudications brief
    $adjs = @(Get-SafeProp $sl 'Adjudications' @())
    if ($adjs.Count -gt 0) {
        $aBits = [System.Collections.Generic.List[string]]::new()
        foreach ($a in $adjs) {
            $casItems = @(Get-SafeProp $a 'Adjustments' @())
            $casStr = if ($casItems.Count -gt 0) {
                (@($casItems | ForEach-Object { "$(Get-SafeProp $_ 'GroupCode')-$(Get-SafeProp $_ 'ReasonCode'):$("{0:C2}" -f [decimal](Get-SafeProp $_ 'Amount' 0))" })) -join ', '
            } else { 'none' }
            $aBits.Add(("Payer {0} Paid {1:C2} ({2}) CAS:[{3}]" -f `
                (Get-SafeProp $a 'OtherPayerId'), [decimal](Get-SafeProp $a 'PaidAmount' 0), `
                (Get-SafeProp $a 'AdjudicationDate'), $casStr))
        }
        $parts.Add("Line COB Adjudication (2430): $($aBits -join '  |  ')")
    }

    if ($parts.Count -gt 0) {
        $lbl.Text = "Line #$lnNum Supplemental Details (24 Shaded):`r`n  • " + ($parts -join "`r`n  • ")
        $pnl.Visible = $true
    } else {
        $lbl.Text = ''
        $pnl.Visible = $false
    }
}

function Invoke-X12Cms1500RenderLines {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ctx)

    $state  = $Ctx.State
    $detail = $state.ClaimDetail
    $claim  = Get-SafeProp $detail 'Claim' $null
    $cProvs = Get-SafeProp $detail 'ClaimProviders' $null
    $dgv    = $Ctx.LinesGrid

    $allLines   = @(Get-SafeProp $detail 'ServiceLines' @())
    $totalLines = $allLines.Count
    $pageSize   = [int]$state.PageSize
    if ($pageSize -lt 1) { $pageSize = 6 }

    $totalPages = if ($totalLines -gt 0) { [int][Math]::Ceiling($totalLines / [double]$pageSize) } else { 1 }
    if ($state.PageIndex -lt 0) { $state.PageIndex = 0 }
    if ($state.PageIndex -ge $totalPages) { $state.PageIndex = $totalPages - 1 }

    $startIdx = 0
    $endIdx   = $totalLines - 1
    $isPaginated = ($totalLines -gt $pageSize -and -not $state.ShowAllLines)

    if ($isPaginated) {
        $startIdx = $state.PageIndex * $pageSize
        $endIdx   = [Math]::Min($totalLines - 1, $startIdx + $pageSize - 1)
    }

    # Update pagination bar controls
    if ($totalLines -le $pageSize) {
        $Ctx.BtnPrevPage.Visible = $false
        $Ctx.BtnNextPage.Visible = $false
        $Ctx.BtnAllLines.Visible = $false
        $Ctx.PageInfoLabel.Text = if ($totalLines -eq 0) { 'No service lines' } else { "Lines 1–$totalLines of $totalLines" }
    } elseif ($state.ShowAllLines) {
        $Ctx.BtnPrevPage.Visible = $false
        $Ctx.BtnNextPage.Visible = $false
        $Ctx.BtnAllLines.Visible = $true
        $Ctx.BtnAllLines.Text = 'Paginate (6/Page)'
        $Ctx.PageInfoLabel.Text = "Showing All $totalLines Lines"
    } else {
        $Ctx.BtnPrevPage.Visible = $true
        $Ctx.BtnNextPage.Visible = $true
        $Ctx.BtnPrevPage.Enabled = ($state.PageIndex -gt 0)
        $Ctx.BtnNextPage.Enabled = ($state.PageIndex -lt ($totalPages - 1))
        $Ctx.BtnAllLines.Visible = $true
        $Ctx.BtnAllLines.Text = "Show All Lines ($totalLines)"
        $Ctx.PageInfoLabel.Text = "Page $($state.PageIndex + 1) of $totalPages (Lines $($startIdx + 1)–$($endIdx + 1))"
    }

    # Claim-level fallback POS & Rendering NPI
    $claimPos     = [string](Get-SafeProp $claim 'PlaceOfService' (Get-SafeProp $state.ClaimSummary 'PlaceOfService' ''))
    $claimRend    = Get-SafeProp $cProvs 'RenderingProvider' $null
    $claimRendNpi = [string](Get-SafeProp $claimRend 'Id' '')

    $state.SuppressLineSelection = $true
    $pageSubtotal = [decimal]0

    $dgv.SuspendLayout()
    try {
        $dgv.Rows.Clear()
        if ($totalLines -gt 0) {
            for ($i = $startIdx; $i -le $endIdx; $i++) {
                $sl = $allLines[$i]
                $lnNum = [string](Get-SafeProp $sl 'LineNumber' ($i + 1))
                $dos   = [string](Get-SafeProp $sl 'ServiceDate' '')
                $lPos  = [string](Get-SafeProp $sl 'PlaceOfService' '')
                if ([string]::IsNullOrWhiteSpace($lPos)) { $lPos = $claimPos }
                $emg   = [string](Get-SafeProp $sl 'EmergencyIndicator' '')

                $proc  = [string](Get-SafeProp $sl 'ProcedureCode' '')
                $mods  = @(Get-SafeProp $sl 'Modifiers' @())
                $procDisplay = if ($mods.Count -gt 0) { "$proc  $($mods -join ' ')" } else { $proc }
                $procDesc = [string](Get-SafeProp $sl 'ProcedureDescription' '')
                if ($procDesc) { $procDisplay = "$procDisplay — $procDesc" }

                # Box 24E: Map numeric pointers 1-12 to A-L + resolved ICD codes
                $ptrs  = @(Get-SafeProp $sl 'DiagnosisPointers' @())
                $ltrs  = @($ptrs | ForEach-Object { ConvertTo-Cms1500DxLetter ([string]$_) })
                $resDx = @(Get-SafeProp $sl 'ResolvedDiagnoses' @())
                $dxDisplay = if ($ltrs.Count -gt 0 -and $resDx.Count -gt 0) {
                    "$($ltrs -join '') ($($resDx -join ', '))"
                } elseif ($ltrs.Count -gt 0) {
                    $ltrs -join ''
                } else {
                    ''
                }

                $chg = [decimal](Get-SafeProp $sl 'ChargeAmount' 0)
                $pageSubtotal += $chg
                $chgDisplay   = "{0:C2}" -f $chg
                $unitsDisplay = Format-Cms1500Units -UnitsValue (Get-SafeProp $sl 'Units' 0) -UnitBasis (Get-SafeProp $sl 'UnitBasis' '')

                $epsdt = [string](Get-SafeProp $sl 'EpsdtIndicator' '')
                $fp    = [string](Get-SafeProp $sl 'FamilyPlanningIndicator' '')
                if ($fp -and $epsdt) { $epsdt = "$epsdt/FP" }
                elseif ($fp)         { $epsdt = "FP:$fp" }

                $lProvs  = Get-SafeProp $sl 'Providers' $null
                $lRend   = Get-SafeProp $lProvs 'RenderingProvider' $null
                $rendNpi = [string](Get-SafeProp $lRend 'Id' '')
                if ([string]::IsNullOrWhiteSpace($rendNpi)) { $rendNpi = $claimRendNpi }
                $idQual  = if (-not [string]::IsNullOrWhiteSpace($rendNpi)) { 'NPI' } else { '' }

                # Box 24 Shaded / Supplemental info (N4<NDC>, Line Notes, COB Paid, PS1, 6R)
                $supp = [System.Collections.Generic.List[string]]::new()
                $drug = Get-SafeProp $sl 'Drug' $null
                if ($null -ne $drug -and (Get-SafeProp $drug 'NdcCode')) {
                    $ndcVal = [string](Get-SafeProp $drug 'NdcCode' '')
                    $ndcQty = [string](Get-SafeProp $drug 'Quantity' '')
                    $ndcUom = [string](Get-SafeProp $drug 'UnitOfMeasure' '')
                    $ndcTag = if ($ndcQty) { "N4$ndcVal $ndcUom$ndcQty [NDC]" } else { "N4$ndcVal [NDC]" }
                    $supp.Add($ndcTag)
                }
                $lineNotes = @(Get-SafeProp $sl 'Notes' @())
                if ($lineNotes.Count -gt 0) {
                    $firstNt = [string](Get-SafeProp $lineNotes[0] 'Text' '')
                    if ($firstNt.Length -gt 28) { $firstNt = $firstNt.Substring(0, 28) + '...' }
                    $supp.Add("[Note: $firstNt]")
                }
                $adjs = @(Get-SafeProp $sl 'Adjudications' @())
                if ($adjs.Count -gt 0) {
                    $adjPaid = [decimal]0
                    foreach ($a in $adjs) {
                        $adjPaid += [decimal](Get-SafeProp $a 'PaidAmount' 0)
                    }
                    $supp.Add(("[COB:{0:C2}]" -f $adjPaid))
                }
                $ps = Get-SafeProp $sl 'PurchasedService' $null
                if ($null -ne $ps) {
                    $supp.Add(("[PS1:{0:C2}]" -f [decimal](Get-SafeProp $ps 'Charge' 0)))
                }
                if ([string](Get-SafeProp $sl 'LineControlNumber' '')) {
                    $supp.Add('[6R]')
                }

                $rIdx = $dgv.Rows.Add(
                    $lnNum, $dos, $lPos, $emg, $procDisplay, $dxDisplay,
                    $chgDisplay, $unitsDisplay, $epsdt, $idQual, $rendNpi, ($supp -join ' ')
                )
                $dgv.Rows[$rIdx].Tag = $sl
            }
        }

        # Auto-size grid height to fit visible rows, clamped [84, 360]
        $rowCount = $dgv.Rows.Count
        $desiredH = $dgv.ColumnHeadersHeight + ($rowCount * $dgv.RowTemplate.Height) + 22
        $clampedH = [Math]::Max(84, [Math]::Min(360, $desiredH))
        $dgv.Height = $clampedH
    } finally {
        $dgv.ResumeLayout($true)
        $state.SuppressLineSelection = $false
    }

    # Update Subtotal / Claim Total footer with mismatch warning
    $allSum      = [decimal]$state.LineTotalSum
    $claimTotal  = [decimal]$state.ClaimTotal
    $hasMismatch = ([Math]::Abs($allSum - $claimTotal) -ge [decimal]0.005)

    $footerText = if ($isPaginated) {
        ("Page Subtotal (Lines {0}–{1}): {2:C2}    |    All Lines ({3}): {4:C2}    |    Claim Total (Box 28): {5:C2}" -f `
            ($startIdx + 1), ($endIdx + 1), $pageSubtotal, $totalLines, $allSum, $claimTotal)
    } else {
        ("Service Lines Total ({0}): {1:C2}    |    Claim Total (Box 28): {2:C2}" -f `
            $totalLines, $allSum, $claimTotal)
    }

    if ($hasMismatch) {
        $footerText += ("    [!] WARNING: Sum of lines ({0:C2}) != CLM02 ({1:C2})" -f $allSum, $claimTotal)
        $Ctx.SummaryFooterPanel.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199) # Amber 100
        $Ctx.SummaryTotalLabel.ForeColor  = [System.Drawing.Color]::FromArgb(146, 64, 14)   # Amber 800
    } else {
        $Ctx.SummaryFooterPanel.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249) # Slate 100
        $Ctx.SummaryTotalLabel.ForeColor  = [System.Drawing.Color]::FromArgb(30, 58, 95)    # Navy
    }
    $Ctx.SummaryTotalLabel.Text = $footerText

    # Select first visible row so any line extras display immediately
    if ($dgv.Rows.Count -gt 0) {
        $dgv.ClearSelection()
        $dgv.Rows[0].Selected = $true
    }
    Invoke-X12Cms1500RenderLineExtras -Ctx $Ctx
}

function Invoke-X12Cms1500ToggleCob {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    if (-not $state.HasCob) { return }

    $state.CobExpanded = -not $state.CobExpanded
    $Ctx.CobBody.Visible = $state.CobExpanded

    $arrow  = if ($state.CobExpanded) { '▼' } else { '▶' }
    $action = if ($state.CobExpanded) { 'Click to Collapse' } else { 'Click to Expand' }
    $Ctx.CobHeaderBtn.Text = ("  {0}  PRIOR PAYER / COB / EOB DETAILS ({1} Payer(s) · Prior Paid: {2:C2})  —  {3}" -f `
        $arrow, $state.CobCount, $state.PriorPayerPaidTotal, $action)

    Invoke-X12Cms1500SyncCardWidths -Ctx $Ctx
}

function Invoke-X12Cms1500RenderRawText {
    param([Parameter(Mandatory)]$Ctx)

    $mode = $Ctx.State.RawMode
    $Ctx.RawTextBox.Text = Get-Cms1500RawText -ClaimDetail $Ctx.State.ClaimDetail -Mode $mode
    $Ctx.RawTextBox.SelectionStart = 0
    $Ctx.RawTextBox.ScrollToCaret()
}

function Invoke-X12Cms1500ToggleRaw {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Ctx)

    $state = $Ctx.State
    $state.RawVisible = -not $state.RawVisible
    $Ctx.SplitContent.Panel2Collapsed = (-not $state.RawVisible)

    if ($state.RawVisible) {
        $Ctx.BtnRawToggle.BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
        $Ctx.BtnRawToggle.Text = 'Hide Raw X12'
        if ([string]::IsNullOrEmpty($Ctx.RawTextBox.Text)) {
            Invoke-X12Cms1500RenderRawText -Ctx $Ctx
        }
    } else {
        $Ctx.BtnRawToggle.BackColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
        $Ctx.BtnRawToggle.Text = 'Raw X12'
    }

    Invoke-X12Cms1500SyncCardWidths -Ctx $Ctx
}

function Invoke-X12Cms1500CopyGridCell {
    param(
        [Parameter(Mandatory)]$Ctx,
        [switch]$WholeRow
    )
    $dgv = $Ctx.LinesGrid
    if ($null -eq $dgv) { return }

    $copyText = ''
    if ($WholeRow) {
        $row = if ($dgv.SelectedRows.Count -gt 0) { $dgv.SelectedRows[0] } elseif ($null -ne $dgv.CurrentRow) { $dgv.CurrentRow } else { $null }
        if ($null -ne $row) {
            $vals = [System.Collections.Generic.List[string]]::new()
            for ($c = 0; $c -lt $dgv.Columns.Count; $c++) {
                $hdr = $dgv.Columns[$c].HeaderText
                $val = [string]$row.Cells[$c].Value
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $vals.Add("${hdr}: $val")
                }
            }
            $copyText = $vals -join '  |  '
        }
    } else {
        $cell = $dgv.CurrentCell
        if ($null -ne $cell -and $null -ne $cell.Value) {
            $copyText = [string]$cell.Value
        }
    }

    if (-not [string]::IsNullOrEmpty($copyText)) {
        try {
            [System.Windows.Forms.Clipboard]::SetText($copyText)
        } catch { }
    }
}

#endregion

#region Form Builder & Launcher (Exported)

function New-X12Cms1500Form {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ClaimSummary,
        [Parameter(Mandatory)]
        $ClaimDetail
    )

    [System.Windows.Forms.Application]::EnableVisualStyles()

    # Extract core data structures safely
    $claim      = Get-SafeProp $ClaimDetail 'Claim' $null
    $sub        = Get-SafeProp $ClaimDetail 'Subscriber' $null
    $sbr        = Get-SafeProp $sub 'SBR' $null
    $payer      = Get-SafeProp $ClaimDetail 'Payer' $null
    $patRaw     = Get-SafeProp $ClaimDetail 'Patient' $null
    $hasDistinctPatient = ($null -ne $patRaw)
    $patObj     = if ($hasDistinctPatient) { $patRaw } else { $sub }
    $bp         = Get-SafeProp $ClaimDetail 'BillingProvider' $null
    $payTo      = Get-SafeProp $ClaimDetail 'PayToProvider' $null
    $cProvs     = Get-SafeProp $ClaimDetail 'ClaimProviders' $null
    $lines      = @(Get-SafeProp $ClaimDetail 'ServiceLines' @())
    $cobList    = @(Get-SafeProp $ClaimDetail 'COB' @())
    $hasCob     = ($cobList.Count -gt 0)
    $dxList     = @(Get-SafeProp $claim 'Diagnoses' @())
    $blankWarns = @(Get-SafeProp $ClaimDetail 'BlankEntityWarnings' @())

    $invoice    = [string](Get-SafeProp $claim 'Invoice' (Get-SafeProp $ClaimSummary 'Invoice' ''))
    $claimTotal = [decimal](Get-SafeProp $claim 'TotalCharge' (Get-SafeProp $ClaimSummary 'TotalCharge' 0))
    $lineSum    = Get-Cms1500LineSum -ServiceLines $lines
    $priorInfo  = Get-Cms1500PriorPayerPaidSum -CobList $cobList
    $freqCode   = [string](Get-SafeProp $claim 'FrequencyCode' (Get-SafeProp $ClaimSummary 'FrequencyCode' ''))
    $freqLabel  = [string](Get-SafeProp $claim 'FrequencyLabel' (Get-SafeProp $ClaimSummary 'FrequencyLabel' ''))
    $safeIcn    = Get-Cms1500SafeIcn -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail

    # Palette & Fonts (all custom Fonts / Disposables tracked for clean disposal in FormClosed)
    $disposables = [System.Collections.Generic.List[System.IDisposable]]::new()

    $fontRegular    = [System.Drawing.Font]::new('Segoe UI', 8.75)
    $fontBold       = [System.Drawing.Font]::new('Segoe UI', 8.75, [System.Drawing.FontStyle]::Bold)
    $fontToolbarTtl = [System.Drawing.Font]::new('Segoe UI', 11.5, [System.Drawing.FontStyle]::Bold)
    $fontSubTitle   = [System.Drawing.Font]::new('Segoe UI', 8.25)
    $fontBadge      = [System.Drawing.Font]::new('Segoe UI', 7.75, [System.Drawing.FontStyle]::Bold)
    $fontPaperTitle = [System.Drawing.Font]::new('Segoe UI', 13.5, [System.Drawing.FontStyle]::Bold)
    $fontPaperSub   = [System.Drawing.Font]::new('Segoe UI', 7.5, [System.Drawing.FontStyle]::Bold)
    $fontPayerName  = [System.Drawing.Font]::new('Segoe UI', 9.75, [System.Drawing.FontStyle]::Bold)
    $fontBoxCap     = [System.Drawing.Font]::new('Segoe UI', 6.75, [System.Drawing.FontStyle]::Bold)
    $fontBoxVal     = [System.Drawing.Font]::new('Segoe UI', 8.75)
    $fontBoxValBld  = [System.Drawing.Font]::new('Segoe UI', 8.75, [System.Drawing.FontStyle]::Bold)
    $fontMono       = [System.Drawing.Font]::new('Consolas', 8.75)
    $fontMonoBold   = [System.Drawing.Font]::new('Consolas', 9.25, [System.Drawing.FontStyle]::Bold)
    $fontMonoDx     = [System.Drawing.Font]::new('Consolas', 8.75, [System.Drawing.FontStyle]::Bold)
    $fontTotalBig   = [System.Drawing.Font]::new('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $fontCardHdr    = [System.Drawing.Font]::new('Segoe UI', 9.0, [System.Drawing.FontStyle]::Bold)
    $fontMicro      = [System.Drawing.Font]::new('Segoe UI', 7.0)
    $fontGridHdr    = [System.Drawing.Font]::new('Segoe UI', 7.75, [System.Drawing.FontStyle]::Bold)

    foreach ($f in @(
        $fontRegular, $fontBold, $fontToolbarTtl, $fontSubTitle, $fontBadge,
        $fontPaperTitle, $fontPaperSub, $fontPayerName, $fontBoxCap, $fontBoxVal,
        $fontBoxValBld, $fontMono, $fontMonoBold, $fontMonoDx, $fontTotalBig,
        $fontCardHdr, $fontMicro, $fontGridHdr
    )) { $disposables.Add($f) }

    # Clean Navy/Slate Paper Form Palette
    $clrNavy      = [System.Drawing.Color]::FromArgb(30, 58, 95)    # #1E3A5F
    $clrSlate900  = [System.Drawing.Color]::FromArgb(15, 23, 42)    # #0F172A
    $clrSlate800  = [System.Drawing.Color]::FromArgb(30, 41, 59)    # #1E293B
    $clrSlate700  = [System.Drawing.Color]::FromArgb(51, 65, 85)    # #334155
    $clrSlate600  = [System.Drawing.Color]::FromArgb(71, 85, 105)   # #475569
    $clrSlate500  = [System.Drawing.Color]::FromArgb(100, 116, 139) # #64748B
    $clrSlate400  = [System.Drawing.Color]::FromArgb(148, 163, 184) # #94A3B8 (crisp paper gridlines)
    $clrSlate300  = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
    $clrSlate200  = [System.Drawing.Color]::FromArgb(226, 232, 240) # #E2E8F0 (desk backdrop)
    $clrSlate100  = [System.Drawing.Color]::FromArgb(241, 245, 249) # #F1F5F9
    $clrSlate50   = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
    $clrBlue50    = [System.Drawing.Color]::FromArgb(239, 246, 255) # #EFF6FF (carrier block / accents)
    $clrBlue100   = [System.Drawing.Color]::FromArgb(219, 234, 254) # #DBEAFE
    $clrBlue600   = [System.Drawing.Color]::FromArgb(37, 99, 235)   # #2563EB
    $clrAmber100  = [System.Drawing.Color]::FromArgb(254, 243, 199) # #FEF3C7
    $clrAmber500  = [System.Drawing.Color]::FromArgb(245, 158, 11)  # #F59E0B
    $clrAmber600  = [System.Drawing.Color]::FromArgb(217, 119, 6)   # #D97706
    $clrAmber800  = [System.Drawing.Color]::FromArgb(146, 64, 14)   # #92400E
    $clrOrange600 = [System.Drawing.Color]::FromArgb(234, 88, 12)   # #EA580C
    $clrYellow50  = [System.Drawing.Color]::FromArgb(254, 252, 232) # #FEFCE8

    $state = @{
        ClaimSummary          = $ClaimSummary
        ClaimDetail           = $ClaimDetail
        PageIndex             = 0
        PageSize              = 6
        ShowAllLines          = $false
        CobExpanded           = $false   # Always collapsed by default!
        HasCob                = $hasCob
        CobCount              = $cobList.Count
        PriorPayerPaidTotal   = $priorInfo.Total
        RawVisible            = $false   # Panel2 collapsed by default!
        RawMode               = 'ClaimOnly'
        LineTotalSum          = $lineSum
        ClaimTotal            = $claimTotal
        SuppressLineSelection = $false
        Disposables           = $disposables
    }

    #region Form Shell
    $form = [System.Windows.Forms.Form]::new()
    $form.Text = "CMS-1500 Claim View — Invoice $invoice"
    $form.Size = [System.Drawing.Size]::new(1220, 880)
    $form.MinimumSize = [System.Drawing.Size]::new(980, 640)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.Font = $fontRegular
    $form.BackColor = $clrSlate200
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

    #region Top Action Toolbar (Navy/Slate 800, Height 54)
    $pnlHeader = [System.Windows.Forms.Panel]::new()
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 54
    $pnlHeader.BackColor = $clrSlate800
    $pnlHeader.Padding = [System.Windows.Forms.Padding]::new(14, 6, 14, 6)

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
    $lblInvoice.Text = "CMS-1500 · Invoice $invoice"
    $lblInvoice.Font = $fontToolbarTtl
    $lblInvoice.ForeColor = [System.Drawing.Color]::White
    $lblInvoice.AutoSize = $true
    $lblInvoice.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)

    $filingOrder = [string](Get-SafeProp $ClaimSummary 'FilingOrder' 'Primary')
    $isSecondary = [bool](Get-SafeProp $ClaimSummary 'IsSecondaryOrHigher' ($filingOrder -ne 'Primary'))
    $lblFilingBadge = [System.Windows.Forms.Label]::new()
    $lblFilingBadge.Text = " $filingOrder "
    $lblFilingBadge.Font = $fontBadge
    $lblFilingBadge.ForeColor = [System.Drawing.Color]::White
    $lblFilingBadge.BackColor = if ($isSecondary) { $clrAmber600 } else { $clrBlue600 }
    $lblFilingBadge.AutoSize = $true
    $lblFilingBadge.Padding = [System.Windows.Forms.Padding]::new(5, 2, 5, 2)
    $lblFilingBadge.Margin = [System.Windows.Forms.Padding]::new(0, 3, 8, 0)

    $lblFreqBadge = [System.Windows.Forms.Label]::new()
    $showFreqPill = (-not [string]::IsNullOrWhiteSpace($freqCode) -and $freqCode -ne '1')
    $lblFreqBadge.Text = if ($showFreqPill) { " Freq $freqCode · $freqLabel " } else { '' }
    $lblFreqBadge.Font = $fontBadge
    $lblFreqBadge.ForeColor = [System.Drawing.Color]::White
    $lblFreqBadge.BackColor = $clrOrange600
    $lblFreqBadge.AutoSize = $true
    $lblFreqBadge.Padding = [System.Windows.Forms.Padding]::new(5, 2, 5, 2)
    $lblFreqBadge.Margin = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)
    $lblFreqBadge.Visible = $showFreqPill

    $flpTitleRow.Controls.AddRange(@($lblInvoice, $lblFilingBadge, $lblFreqBadge))

    $patDisplayName = [string](Get-SafeProp $patObj 'FormattedName' (Get-SafeProp $ClaimSummary 'PatientName' ''))
    $relDisplay     = [string](Get-SafeProp $ClaimSummary 'PatientRelationship' '')
    $dosDisplay     = Get-Cms1500DosRangeText -ClaimSummary $ClaimSummary
    $fileDisplay    = [string](Get-SafeProp $ClaimSummary 'FileName' '')

    $lblSubLine = [System.Windows.Forms.Label]::new()
    $lblSubLine.Text = ("{0} ({1})  |  DOS: {2}  |  Total Charge: {3:C2}  |  File: {4}" -f `
        $patDisplayName, $relDisplay, $dosDisplay, $claimTotal, $fileDisplay)
    $lblSubLine.Font = $fontSubTitle
    $lblSubLine.ForeColor = $clrSlate300
    $lblSubLine.AutoSize = $true
    $lblSubLine.Location = [System.Drawing.Point]::new(1, 24)

    $pnlHeaderLeft.Controls.AddRange(@($flpTitleRow, $lblSubLine))

    # Right-docked action buttons FlowLayoutPanel
    $flpHeaderBtns = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpHeaderBtns.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpHeaderBtns.AutoSize = $true
    $flpHeaderBtns.WrapContents = $false
    $flpHeaderBtns.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpHeaderBtns.Padding = [System.Windows.Forms.Padding]::new(8, 5, 0, 0)
    $flpHeaderBtns.BackColor = $clrSlate800

    $btnCopySummary = [System.Windows.Forms.Button]::new()
    $btnCopySummary.Text = 'Copy Summary'
    $btnCopySummary.Size = [System.Drawing.Size]::new(112, 30)
    $btnCopySummary.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnCopySummary.BackColor = $clrBlue600
    $btnCopySummary.ForeColor = [System.Drawing.Color]::White
    $btnCopySummary.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopySummary.FlatAppearance.BorderSize = 0
    $btnCopySummary.Font = $fontBold

    $btnRawToggle = [System.Windows.Forms.Button]::new()
    $btnRawToggle.Text = 'Raw X12'
    $btnRawToggle.Size = [System.Drawing.Size]::new(96, 30)
    $btnRawToggle.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)
    $btnRawToggle.BackColor = $clrSlate700
    $btnRawToggle.ForeColor = [System.Drawing.Color]::White
    $btnRawToggle.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRawToggle.FlatAppearance.BorderSize = 0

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
    $btnClose.BackColor = $clrSlate600
    $btnClose.ForeColor = [System.Drawing.Color]::White
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClose.FlatAppearance.BorderSize = 0

    $flpHeaderBtns.Controls.AddRange(@($btnCopySummary, $btnRawToggle, $btnPrint, $btnClose))
    $pnlHeader.Controls.Add($pnlHeaderLeft)
    $pnlHeader.Controls.Add($flpHeaderBtns)
    #endregion

    #region Main SplitContainer (Explicit Size BEFORE MinSize/SplitterDistance/Dock!)
    $splitContent = [System.Windows.Forms.SplitContainer]::new()
    $splitContent.Size = [System.Drawing.Size]::new(1200, 760)
    $splitContent.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    $splitContent.SplitterWidth = 6
    $splitContent.Panel1MinSize = 220
    $splitContent.Panel2MinSize = 140
    $splitContent.SplitterDistance = 540
    $splitContent.Panel2Collapsed = $true
    $splitContent.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitContent.BackColor = $clrSlate300

    # Panel1: Double-buffered scrollable paper canvas host
    $pnlScrollHost = [System.Windows.Forms.Panel]::new()
    $pnlScrollHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScrollHost.AutoScroll = $true
    $pnlScrollHost.BackColor = $clrSlate200
    $pnlScrollHost.Padding = [System.Windows.Forms.Padding]::new(16, 14, 16, 20)
    Enable-DoubleBuffer -Control $pnlScrollHost

    $tlpCards = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpCards.Location = [System.Drawing.Point]::new(16, 14)
    $tlpCards.ColumnCount = 1
    $tlpCards.RowCount = 3
    $tlpCards.AutoSize = $true
    $tlpCards.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpCards.BackColor = $clrSlate200
    $tlpCards.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlpCards.Padding = [System.Windows.Forms.Padding]::new(0)
    [void]$tlpCards.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Absolute, 1140))
    for ($r = 0; $r -lt 3; $r++) {
        [void]$tlpCards.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    }

    #region AUTHENTIC NUCC 02/12 CMS-1500 PAPER SHEET
    $paperOuter = [System.Windows.Forms.Panel]::new()
    $paperOuter.BackColor = $clrSlate700   # Crisp dark 2px paper sheet outer border
    $paperOuter.Padding = [System.Windows.Forms.Padding]::new(2)
    $paperOuter.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 14)
    $paperOuter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $paperOuter.AutoSize = $true
    $paperOuter.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    $paperCanvas = [System.Windows.Forms.Panel]::new()
    $paperCanvas.BackColor = [System.Drawing.Color]::White
    $paperCanvas.Dock = [System.Windows.Forms.DockStyle]::Top
    $paperCanvas.AutoSize = $true
    $paperCanvas.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $paperCanvas.Padding = [System.Windows.Forms.Padding]::new(0)

    # Collect top-to-bottom bands of the paper form; we will add in reverse Dock=Top order at the end!
    $paperBands = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()

    #---------------------------------------------------------------------------
    # 1. TOP PAPER HEADER (Carrier Block — 55% Title Left | 45% Payer 2010BB Right)
    #---------------------------------------------------------------------------
    $bandHeader = New-Cms1500PaperBand -ColumnPercents @(55, 45) -GridLineColor $clrSlate400 -BottomBorderHeight 0

    # Left 55%: Form Title + NUCC 02/12 subtitle + Filing Order pill
    $pnlTitleBlock = [System.Windows.Forms.Panel]::new()
    $pnlTitleBlock.BackColor = [System.Drawing.Color]::White
    $pnlTitleBlock.AutoSize = $true
    $pnlTitleBlock.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlTitleBlock.Padding = [System.Windows.Forms.Padding]::new(12, 10, 12, 10)
    $pnlTitleBlock.MinimumSize = [System.Drawing.Size]::new(0, 82)

    $lblFormTitle = [System.Windows.Forms.Label]::new()
    $lblFormTitle.Text = 'HEALTH INSURANCE CLAIM FORM'
    $lblFormTitle.Font = $fontPaperTitle
    $lblFormTitle.ForeColor = $clrNavy
    $lblFormTitle.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblFormTitle.AutoSize = $true

    $lblFormSub = [System.Windows.Forms.Label]::new()
    $lblFormSub.Text = 'APPROVED BY NATIONAL UNIFORM CLAIM COMMITTEE (NUCC) 02/12  ·  ANSI X12 837P'
    $lblFormSub.Font = $fontPaperSub
    $lblFormSub.ForeColor = $clrSlate600
    $lblFormSub.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblFormSub.AutoSize = $true
    $lblFormSub.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 6)

    $flpPaperPills = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpPaperPills.Dock = [System.Windows.Forms.DockStyle]::Top
    $flpPaperPills.AutoSize = $true
    $flpPaperPills.WrapContents = $false
    $flpPaperPills.BackColor = [System.Drawing.Color]::White
    $flpPaperPills.Margin = [System.Windows.Forms.Padding]::new(0)
    $flpPaperPills.Padding = [System.Windows.Forms.Padding]::new(0)

    $lblPaperFiling = [System.Windows.Forms.Label]::new()
    $lblPaperFiling.Text = "  $($filingOrder.ToUpperInvariant()) CLAIM  "
    $lblPaperFiling.Font = $fontBadge
    $lblPaperFiling.BackColor = if ($isSecondary) { $clrAmber100 } else { $clrBlue100 }
    $lblPaperFiling.ForeColor = if ($isSecondary) { $clrAmber800 } else { $clrNavy }
    $lblPaperFiling.AutoSize = $true
    $lblPaperFiling.Padding = [System.Windows.Forms.Padding]::new(4, 2, 4, 2)
    $lblPaperFiling.Margin = [System.Windows.Forms.Padding]::new(0, 0, 8, 0)

    $lblPaperPica = [System.Windows.Forms.Label]::new()
    $lblPaperPica.Text = "PICA  ·  Acct: $invoice  ·  DOS: $dosDisplay"
    $lblPaperPica.Font = $fontMicro
    $lblPaperPica.ForeColor = $clrSlate500
    $lblPaperPica.AutoSize = $true
    $lblPaperPica.Padding = [System.Windows.Forms.Padding]::new(0, 4, 0, 0)

    $flpPaperPills.Controls.AddRange(@($lblPaperFiling, $lblPaperPica))

    $pnlTitleBlock.Controls.Add($flpPaperPills)
    $pnlTitleBlock.Controls.Add($lblFormSub)
    $pnlTitleBlock.Controls.Add($lblFormTitle)

    # Right 45%: Upper-Right Carrier Block (2010BB) tinted #EFF6FF
    $payName = [string](Get-SafeProp $payer 'FormattedName' (Get-SafeProp $ClaimSummary 'PayerName' '(Unknown Payer)'))
    $payId   = [string](Get-SafeProp $payer 'Id' (Get-SafeProp $ClaimSummary 'PayerId' ''))
    $payAddr = Format-Cms1500Address -Entity $payer

    $pnlCarrierBlock = [System.Windows.Forms.Panel]::new()
    $pnlCarrierBlock.BackColor = $clrBlue50
    $pnlCarrierBlock.AutoSize = $true
    $pnlCarrierBlock.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlCarrierBlock.Padding = [System.Windows.Forms.Padding]::new(12, 8, 12, 8)
    $pnlCarrierBlock.MinimumSize = [System.Drawing.Size]::new(0, 82)

    $lblCarCap = [System.Windows.Forms.Label]::new()
    $lblCarCap.Text = 'CARRIER / PAYER (LOOP 2010BB)'
    $lblCarCap.Font = $fontBoxCap
    $lblCarCap.ForeColor = $clrNavy
    $lblCarCap.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblCarCap.AutoSize = $true

    $lblCarName = [System.Windows.Forms.Label]::new()
    $lblCarName.Text = $payName
    $lblCarName.Font = $fontPayerName
    $lblCarName.ForeColor = $clrSlate900
    $lblCarName.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblCarName.AutoSize = $true
    $lblCarName.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 1)

    $carDetails = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($payAddr)) { $carDetails.Add($payAddr) }
    $lblCarAddr = [System.Windows.Forms.Label]::new()
    $lblCarAddr.Text = if ($carDetails.Count -gt 0) { $carDetails -join "`r`n" } else { '' }
    $lblCarAddr.Font = $fontBoxVal
    $lblCarAddr.ForeColor = $clrSlate700
    $lblCarAddr.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblCarAddr.AutoSize = $true
    $lblCarAddr.Visible = ($carDetails.Count -gt 0)

    $lblCarId = [System.Windows.Forms.Label]::new()
    $lblCarId.Text = if ($payId) { "[Payer ID: $payId]" } else { '' }
    $lblCarId.Font = $fontMonoBold
    $lblCarId.ForeColor = $clrNavy
    $lblCarId.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblCarId.AutoSize = $true
    $lblCarId.Padding = [System.Windows.Forms.Padding]::new(0, 2, 0, 0)
    $lblCarId.Visible = (-not [string]::IsNullOrWhiteSpace($payId))

    $pnlCarrierBlock.Controls.Add($lblCarId)
    $pnlCarrierBlock.Controls.Add($lblCarAddr)
    $pnlCarrierBlock.Controls.Add($lblCarName)
    $pnlCarrierBlock.Controls.Add($lblCarCap)

    Add-Cms1500BandCells -Band $bandHeader -Cells @($pnlTitleBlock, $pnlCarrierBlock)
    $paperBands.Add($bandHeader)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrNavy -Height 2))

    #---------------------------------------------------------------------------
    # 2. UPPER FORM GRID — PATIENT & INSURED INFORMATION (BOXES 1 THROUGH 13)
    #---------------------------------------------------------------------------

    # --- ROW 1 (2 cols: 62% | 38%): Box 1 & Box 1a ---
    $cfiCode = [string](Get-SafeProp $sbr 'ClaimFilingCode' (Get-SafeProp $ClaimSummary 'ClaimFilingIndicator' ''))
    $cfiLbl  = [string](Get-SafeProp $sbr 'ClaimFilingLabel' '')
    $box1Obj = Format-Cms1500Box1Checkboxes -ClaimFilingCode $cfiCode -ClaimFilingLabel $cfiLbl
    $subId   = [string](Get-SafeProp $sub 'Id' (Get-SafeProp $ClaimSummary 'MemberId' ''))

    $bandRow1 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400
    $cellBox1 = New-Cms1500PaperCell `
        -Caption '1. MEDICARE     MEDICAID     TRICARE     CHAMPVA     GROUP HEALTH PLAN     FECA BLK LUNG     OTHER' `
        -ValueText $box1Obj.CheckboxLine `
        -SubText $box1Obj.CodeSubLine `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld -SubFont $fontMicro `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate500 -MinHeight 48
    $cellBox1a = New-Cms1500PaperCell `
        -Caption "1a. INSURED'S I.D. NUMBER  (For Program in Item 1)" `
        -ValueText $subId `
        -CaptionFont $fontBoxCap -ValueFont $fontMonoBold `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 48
    Add-Cms1500BandCells -Band $bandRow1 -Cells @($cellBox1.Panel, $cellBox1a.Panel)
    $paperBands.Add($bandRow1)

    # --- ROW 2 (3 cols: 38% | 24% | 38%): Box 2, Box 3, Box 4 ---
    $patDmg  = Get-SafeProp $patObj 'Demographics' $null
    $subDmg  = Get-SafeProp $sub 'Demographics' $null
    $relCode = [string](Get-SafeProp $ClaimSummary 'PatientRelationshipCode' '')
    $relLbl  = [string](Get-SafeProp $ClaimSummary 'PatientRelationship' '')
    $subName = [string](Get-SafeProp $sub 'FormattedName' (Get-SafeProp $ClaimSummary 'MemberName' ''))
    $box4Val = if ($relCode -eq '18' -and -not $hasDistinctPatient) { "$subName (Same as Patient)" } else { $subName }

    $bandRow2 = New-Cms1500PaperBand -ColumnPercents @(38, 24, 38) -GridLineColor $clrSlate400
    $cellBox2 = New-Cms1500PaperCell `
        -Caption "2. PATIENT'S NAME (Last Name, First Name, Middle Initial)" `
        -ValueText $patDisplayName `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $cellBox3 = New-Cms1500PaperCell `
        -Caption "3. PATIENT'S BIRTH DATE" -RightCaption 'SEX' `
        -ValueText (Format-Cms1500DobSex -BirthDate ([string](Get-SafeProp $patDmg 'BirthDate' '')) -Gender ([string](Get-SafeProp $patDmg 'Gender' ''))) `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $cellBox4 = New-Cms1500PaperCell `
        -Caption "4. INSURED'S NAME (Last Name, First Name, Middle Initial)" `
        -ValueText $box4Val `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    Add-Cms1500BandCells -Band $bandRow2 -Cells @($cellBox2.Panel, $cellBox3.Panel, $cellBox4.Panel)
    $paperBands.Add($bandRow2)

    # --- ROW 3 (3 cols: 38% | 24% | 38%): Box 5, Box 6 (+Box 8), Box 7 ---
    $patAddr  = Format-Cms1500Address -Entity $patObj
    $patPhone = Get-Cms1500ProviderContactPhone -Entity $patObj
    $box5Val  = if ($patAddr -and $patPhone) { "$patAddr`r`n$patPhone" } elseif ($patAddr) { $patAddr } else { $patPhone }

    $subAddr  = Format-Cms1500Address -Entity $sub
    $subPhone = Get-Cms1500ProviderContactPhone -Entity $sub
    $box7Val  = if ($subAddr -and $subPhone) { "$subAddr`r`n$subPhone" } elseif ($subAddr) { $subAddr } else { $subPhone }

    $bandRow3 = New-Cms1500PaperBand -ColumnPercents @(38, 24, 38) -GridLineColor $clrSlate400
    $cellBox5 = New-Cms1500PaperCell `
        -Caption "5. PATIENT'S ADDRESS (No., Street, City, State, ZIP, Telephone)" `
        -ValueText $box5Val `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 66

    $cellBox6 = New-Cms1500PaperCell `
        -Caption '6. PATIENT RELATIONSHIP TO INSURED' `
        -ValueText (Format-Cms1500RelationshipChecks -RelCode $relCode -RelLabel $relLbl) `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 46
    $cellBox8 = New-Cms1500PaperCell `
        -Caption '8. RESERVED FOR NUCC USE' `
        -ValueText '' -EmptyDisplay '' `
        -CaptionFont $fontBoxCap -ValueFont $fontMicro `
        -CaptionFg $clrSlate500 -ValueFg $clrSlate400 -EmptyFg $clrSlate400 `
        -BackColor $clrSlate50 -MinHeight 24
    $colBox6And8 = New-Cms1500StackedColumn -Rows @($cellBox6.Panel, $cellBox8.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 1

    $cellBox7 = New-Cms1500PaperCell `
        -Caption "7. INSURED'S ADDRESS (No., Street, City, State, ZIP, Telephone)" `
        -ValueText $box7Val `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 66

    Add-Cms1500BandCells -Band $bandRow3 -Cells @($cellBox5.Panel, $colBox6And8, $cellBox7.Panel)
    $paperBands.Add($bandRow3)

    # --- ROW 4 (3 cols: 38% | 24% | 38%): Classic CMS-1500 Middle Band ---
    # Left Col: Boxes 9, 9a, 9b/9c, 9d
    $box9Name = ''; $box9aGrp = ''; $box9dPlan = ''
    if ($hasCob) {
        $cob0    = $cobList[0]
        $c0Sub   = Get-SafeProp $cob0 'OtherSubscriber' $null
        $c0Pay   = Get-SafeProp $cob0 'OtherPayer' $null
        $c0Sbr   = Get-SafeProp $cob0 'SBR' $null
        $box9Name = [string](Get-SafeProp $c0Sub 'FormattedName' '')
        $c0SubId  = [string](Get-SafeProp $c0Sub 'Id' '')
        if ($box9Name -and $c0SubId) { $box9Name = "$box9Name [ID: $c0SubId]" }
        $box9aGrp = [string](Get-SafeProp $c0Sbr 'GroupOrPolicyNumber' '')
        $planNm   = [string](Get-SafeProp $c0Sbr 'GroupOrPlanName' '')
        $opName   = [string](Get-SafeProp $c0Pay 'FormattedName' '')
        $opId     = [string](Get-SafeProp $c0Pay 'Id' '')
        if ($planNm -and $opName) {
            $box9dPlan = "$planNm — $opName$(if ($opId) { " [$opId]" })"
        } elseif ($planNm) {
            $box9dPlan = $planNm
        } elseif ($opName) {
            $box9dPlan = "$opName$(if ($opId) { " [ID: $opId]" })"
        }
    }

    $cellBox9  = New-Cms1500PaperCell -Caption "9. OTHER INSURED'S NAME (Last Name, First Name, Middle Initial)" -ValueText $box9Name `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 40
    $cellBox9a = New-Cms1500PaperCell -Caption "9a. OTHER INSURED'S POLICY OR GROUP NUMBER" -ValueText $box9aGrp `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 38
    $cellBox9bc = New-Cms1500PaperCell -Caption '9b / 9c. RESERVED FOR NUCC USE' -ValueText '' -EmptyDisplay '' `
        -CaptionFont $fontBoxCap -ValueFont $fontMicro -CaptionFg $clrSlate500 -ValueFg $clrSlate400 -EmptyFg $clrSlate400 -BackColor $clrSlate50 -MinHeight 26
    $cellBox9d = New-Cms1500PaperCell -Caption '9d. INSURANCE PLAN NAME OR PROGRAM NAME' -ValueText $box9dPlan `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $colMidLeft = New-Cms1500StackedColumn -Rows @($cellBox9.Panel, $cellBox9a.Panel, $cellBox9bc.Panel, $cellBox9d.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 3

    # Center Col: Box 10a-c & Box 10d
    $causes      = @(Get-SafeProp $claim 'RelatedCauses' @())
    $hasEmp      = ($causes -contains 'EM')
    $hasAA       = ($causes -contains 'AA')
    $hasOA       = ($causes -contains 'OA')
    $aaState     = [string](Get-SafeProp $claim 'AutoAccidentState' '')
    $hasAnyCause = ($hasEmp -or $hasAA -or $hasOA)

    $b10Emp = if ($hasEmp) { 'a. EMPLOYMENT?   [X] YES  [ ] NO' } else { 'a. EMPLOYMENT?   [ ] YES  [X] NO' }
    $b10AA  = if ($hasAA)  {
        "b. AUTO ACCIDENT? [X] YES  [ ] NO`r`n    PLACE (State): $(if ($aaState) { $aaState } else { '__' })"
    } else {
        "b. AUTO ACCIDENT? [ ] YES  [X] NO`r`n    PLACE (State): __"
    }
    $b10OA  = if ($hasOA)  { 'c. OTHER ACCIDENT? [X] YES  [ ] NO' } else { 'c. OTHER ACCIDENT? [ ] YES  [X] NO' }
    $box10FullText = "$b10Emp`r`n$b10AA`r`n$b10OA"

    $condCodes = @(Get-SafeProp $claim 'ConditionCodes' @())
    $cellBox10abc = New-Cms1500PaperCell `
        -Caption "10. IS PATIENT'S CONDITION RELATED TO:" `
        -ValueText $box10FullText `
        -CaptionFont $fontBoxCap -ValueFont $(if ($hasAnyCause) { $fontBoxValBld } else { $fontBoxVal }) `
        -CaptionFg $clrNavy -ValueFg $(if ($hasAnyCause) { $clrAmber800 } else { $clrSlate900 }) -EmptyFg $clrSlate400 `
        -BackColor $(if ($hasAnyCause) { $clrAmber100 } else { [System.Drawing.Color]::White }) -MinHeight 106
    $cellBox10d = New-Cms1500PaperCell `
        -Caption '10d. CLAIM CODES (Designated by NUCC)' `
        -ValueText ($condCodes -join ', ') `
        -CaptionFont $fontBoxCap -ValueFont $fontMono `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $colMidCenter = New-Cms1500StackedColumn -Rows @($cellBox10abc.Panel, $cellBox10d.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 1

    # Right Col: Boxes 11, 11a, 11b, 11c, 11d
    $box11Grp  = [string](Get-SafeProp $sbr 'GroupOrPolicyNumber' '')
    $box11aVal = Format-Cms1500DobSex -BirthDate ([string](Get-SafeProp $subDmg 'BirthDate' '')) -Gender ([string](Get-SafeProp $subDmg 'Gender' ''))
    $box11bVal = ''
    foreach ($rf in @(Get-SafeProp $claim 'References' @())) {
        $rq = [string](Get-SafeProp $rf 'Qualifier' '')
        if ($rq -eq 'Y4') {
            $box11bVal = "Y4: $(Get-SafeProp $rf 'Value')"
            break
        }
    }
    if (-not $box11bVal) {
        foreach ($srf in @(Get-SafeProp $sub 'References' @())) {
            $srq = [string](Get-SafeProp $srf 'Qualifier' '')
            if ($srq -eq 'Y4') {
                $box11bVal = "Y4: $(Get-SafeProp $srf 'Value')"
                break
            }
        }
    }
    $box11cPlan = [string](Get-SafeProp $sbr 'GroupOrPlanName' '')
    $box11dVal  = if ($hasCob) { "[X] YES   [ ] NO   ($($cobList.Count) COB payer(s) — see below)" } else { '[ ] YES   [X] NO' }

    $cellBox11  = New-Cms1500PaperCell -Caption "11. INSURED'S POLICY GROUP OR FECA NUMBER" -ValueText $box11Grp `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 36
    $cellBox11a = New-Cms1500PaperCell -Caption "11a. INSURED'S DATE OF BIRTH" -RightCaption 'SEX' -ValueText $box11aVal `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 36
    $cellBox11b = New-Cms1500PaperCell -Caption '11b. OTHER CLAIM ID (Designated by NUCC)' -ValueText $box11bVal `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 34
    $cellBox11c = New-Cms1500PaperCell -Caption '11c. INSURANCE PLAN NAME OR PROGRAM NAME' -ValueText $box11cPlan `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 36
    $cellBox11d = New-Cms1500PaperCell -Caption '11d. IS THERE ANOTHER HEALTH BENEFIT PLAN?' -ValueText $box11dVal `
        -CaptionFont $fontBoxCap -ValueFont $(if ($hasCob) { $fontBoxValBld } else { $fontBoxVal }) `
        -CaptionFg $clrNavy -ValueFg $(if ($hasCob) { $clrAmber800 } else { $clrSlate900 }) -EmptyFg $clrSlate400 `
        -BackColor $(if ($hasCob) { $clrAmber100 } else { [System.Drawing.Color]::White }) -MinHeight 38
    $colMidRight = New-Cms1500StackedColumn -Rows @($cellBox11.Panel, $cellBox11a.Panel, $cellBox11b.Panel, $cellBox11c.Panel, $cellBox11d.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 4

    $bandRow4 = New-Cms1500PaperBand -ColumnPercents @(38, 24, 38) -GridLineColor $clrSlate400
    Add-Cms1500BandCells -Band $bandRow4 -Cells @($colMidLeft, $colMidCenter, $colMidRight)
    $paperBands.Add($bandRow4)

    # --- ROW 5 (2 cols: 62% | 38%): Signatures Band (Box 12 & Box 13) ---
    $box12Txt = Get-Cms1500ReleaseOfInfoText -RoiCode ([string](Get-SafeProp $claim 'ReleaseOfInfo' '')) -SigSource ([string](Get-SafeProp $claim 'PatientSignatureSource' ''))
    $box13Txt = Get-Cms1500BenefitsAssignmentText -Code ([string](Get-SafeProp $claim 'BenefitsAssignment' ''))
    $sigDate  = [string](Get-SafeProp $ClaimSummary 'EarliestDos' '')

    $bandRow5 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    $cellBox12 = New-Cms1500PaperCell `
        -Caption "12. PATIENT'S OR AUTHORIZED PERSON'S SIGNATURE  (Release of Medical Information)" `
        -ValueText "SIGNED: $box12Txt$(if ($sigDate) { "     |     DATE: $sigDate" })" `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 42
    $cellBox13 = New-Cms1500PaperCell `
        -Caption "13. INSURED'S OR AUTHORIZED PERSON'S SIGNATURE  (Assignment of Benefits)" `
        -ValueText "SIGNED: $box13Txt" `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 42
    Add-Cms1500BandCells -Band $bandRow5 -Cells @($cellBox12.Panel, $cellBox13.Panel)
    $paperBands.Add($bandRow5)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrNavy -Height 2))

    #---------------------------------------------------------------------------
    # 3. CLINICAL & PHYSICIAN BLOCK (BOXES 14 THROUGH 23)
    #---------------------------------------------------------------------------
    $dtp14 = [System.Collections.Generic.List[string]]::new()
    $dtp15 = [System.Collections.Generic.List[string]]::new()
    $dtp16 = [System.Collections.Generic.List[string]]::new()
    $dtp18 = [System.Collections.Generic.List[string]]::new()
    foreach ($dt in @(Get-SafeProp $claim 'Dates' @())) {
        $dq = [string](Get-SafeProp $dt 'Qualifier' '')
        $dl = [string](Get-SafeProp $dt 'Label' $dq)
        $df = [string](Get-SafeProp $dt 'Formatted' '')
        $entry = "QUAL $dq ($dl): $df"
        switch ($dq) {
            { $_ -in @('431', '484', '439') } { $dtp14.Add($entry) }
            { $_ -in @('314', '360', '361', '296', '297') } { $dtp16.Add($entry) }
            { $_ -in @('435', '096') } { $dtp18.Add($entry) }
            default { $dtp15.Add($entry) }
        }
    }

    # --- ROW 6 (3 cols: 34% | 28% | 38%): Box 14, Box 15, Box 16 ---
    $bandRow6 = New-Cms1500PaperBand -ColumnPercents @(34, 28, 38) -GridLineColor $clrSlate400
    $cellBox14 = New-Cms1500PaperCell -Caption '14. DATE OF CURRENT ILLNESS, INJURY, or PREGNANCY (LMP)' -ValueText ($dtp14 -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $cellBox15 = New-Cms1500PaperCell -Caption '15. OTHER DATE' -ValueText ($dtp15 -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    $cellBox16 = New-Cms1500PaperCell -Caption '16. DATES PATIENT UNABLE TO WORK IN CURRENT OCCUPATION (FROM / TO)' -ValueText ($dtp16 -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 44
    Add-Cms1500BandCells -Band $bandRow6 -Cells @($cellBox14.Panel, $cellBox15.Panel, $cellBox16.Panel)
    $paperBands.Add($bandRow6)

    # --- ROW 7 (2 cols: 62% | 38%): Box 17 / 17a / 17b (split internally) & Box 18 ---
    $b17NameLines = [System.Collections.Generic.List[string]]::new()
    $b17aIds      = [System.Collections.Generic.List[string]]::new()
    $b17bNpis     = [System.Collections.Generic.List[string]]::new()

    $refP = Get-SafeProp $cProvs 'ReferringProvider' $null
    if ($null -ne $refP) {
        $b17NameLines.Add("DN · $(Get-SafeProp $refP 'FormattedName')")
        $npi17 = [string](Get-SafeProp $refP 'Id' '')
        if ($npi17) { $b17bNpis.Add($npi17) }
        foreach ($rr in @(Get-SafeProp $refP 'References' @())) {
            $b17aIds.Add("$(Get-SafeProp $rr 'Qualifier'): $(Get-SafeProp $rr 'Value')")
        }
    }
    $supP = Get-SafeProp $cProvs 'SupervisingProvider' $null
    if ($null -ne $supP) {
        $b17NameLines.Add("DQ · $(Get-SafeProp $supP 'FormattedName')")
        $npiSup = [string](Get-SafeProp $supP 'Id' '')
        if ($npiSup) { $b17bNpis.Add("DQ: $npiSup") }
        foreach ($sr in @(Get-SafeProp $supP 'References' @())) {
            $b17aIds.Add("$(Get-SafeProp $sr 'Qualifier'): $(Get-SafeProp $sr 'Value')")
        }
    }
    if ($b17NameLines.Count -eq 0) {
        foreach ($sl in $lines) {
            $lp = Get-SafeProp $sl 'Providers' $null
            $ordP = Get-SafeProp $lp 'OrderingProvider' $null
            if ($null -ne $ordP) {
                $b17NameLines.Add("DK · $(Get-SafeProp $ordP 'FormattedName') (Line)")
                $npiOrd = [string](Get-SafeProp $ordP 'Id' '')
                if ($npiOrd) { $b17bNpis.Add($npiOrd) }
                foreach ($or in @(Get-SafeProp $ordP 'References' @())) {
                    $b17aIds.Add("$(Get-SafeProp $or 'Qualifier'): $(Get-SafeProp $or 'Value')")
                }
                break
            }
        }
    }

    $bandBox17 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    $cellBox17Name = New-Cms1500PaperCell -Caption '17. NAME OF REFERRING PROVIDER OR OTHER SOURCE' -ValueText ($b17NameLines -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 56
    $cellBox17a = New-Cms1500PaperCell -Caption '17a. (Other ID)' -ValueText ($b17aIds -join ', ') `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrSlate600 -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -BackColor $clrSlate50 -MinHeight 27
    $cellBox17b = New-Cms1500PaperCell -Caption '17b. NPI' -ValueText ($b17bNpis -join ' / ') `
        -CaptionFont $fontBoxCap -ValueFont $fontMonoBold -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 28
    $colBox17ab = New-Cms1500StackedColumn -Rows @($cellBox17a.Panel, $cellBox17b.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 1
    Add-Cms1500BandCells -Band $bandBox17 -Cells @($cellBox17Name.Panel, $colBox17ab)

    $cellBox18 = New-Cms1500PaperCell -Caption '18. HOSPITALIZATION DATES RELATED TO CURRENT SERVICES (FROM / TO)' -ValueText ($dtp18 -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 56

    $bandRow7 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400
    Add-Cms1500BandCells -Band $bandRow7 -Cells @($bandBox17, $cellBox18.Panel)
    $paperBands.Add($bandRow7)

    # --- ROW 8 (2 cols: 62% | 38%): Box 19 & Box 20 ---
    $remItems = [System.Collections.Generic.List[string]]::new()
    foreach ($nt in @(Get-SafeProp $claim 'Notes' @())) {
        $nc   = [string](Get-SafeProp $nt 'Code' '')
        $ntxt = [string](Get-SafeProp $nt 'Text' '')
        if ($ntxt) { $remItems.Add("[$nc] $ntxt") }
    }
    foreach ($att in @(Get-SafeProp $claim 'Attachments' @())) {
        $rt = [string](Get-SafeProp $att 'ReportType' '')
        $tc = [string](Get-SafeProp $att 'TransmissionCode' '')
        $ac = [string](Get-SafeProp $att 'AttachmentControlNo' '')
        $remItems.Add("PWK: Type=$rt Trans=$tc Ctrl=$ac")
    }
    $box19Text = $remItems -join "`r`n"
    $hasBox19  = ($remItems.Count -gt 0)

    $labInfo   = Get-Cms1500OutsideLabInfo -ServiceLines $lines
    $box20Text = if ($labInfo.HasOutsideLab) {
        "[X] YES   [ ] NO     |     $("{0:C2}" -f $labInfo.TotalCharge)  ($($labInfo.Count) line(s))"
    } else {
        '[ ] YES   [X] NO     |     $0.00'
    }

    $bandRow8 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400
    $cellBox19 = New-Cms1500PaperCell `
        -Caption '19. ADDITIONAL CLAIM INFORMATION (Designated by NUCC · NTE / PWK)' `
        -ValueText $box19Text `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 `
        -BackColor $(if ($hasBox19) { $clrYellow50 } else { [System.Drawing.Color]::White }) -MinHeight 44
    $cellBox20 = New-Cms1500PaperCell `
        -Caption '20. OUTSIDE LAB?' -RightCaption '$ CHARGES' `
        -ValueText $box20Text `
        -CaptionFont $fontBoxCap -ValueFont $(if ($labInfo.HasOutsideLab) { $fontBoxValBld } else { $fontBoxVal }) `
        -CaptionFg $clrNavy -ValueFg $(if ($labInfo.HasOutsideLab) { $clrAmber800 } else { $clrSlate900 }) -EmptyFg $clrSlate400 `
        -BackColor $(if ($labInfo.HasOutsideLab) { $clrAmber100 } else { [System.Drawing.Color]::White }) -MinHeight 44
    Add-Cms1500BandCells -Band $bandRow8 -Cells @($cellBox19.Panel, $cellBox20.Panel)
    $paperBands.Add($bandRow8)

    # --- ROW 9 (2 cols: 62% | 38%): Classic Box 21 (4x3 A-L grid) + Stacked Box 22 / Box 23 ---
    $icdIndBadge = 'ICD Ind. [ — ]'
    if ($dxList.Count -gt 0) {
        $firstQ = [string](Get-SafeProp $dxList[0] 'Qualifier' '')
        if ($firstQ -eq 'ABK' -or $firstQ -eq 'ABF')     { $icdIndBadge = 'ICD Ind. [ 0 ]  ICD-10-CM' }
        elseif ($firstQ -eq 'BK' -or $firstQ -eq 'BF')   { $icdIndBadge = 'ICD Ind. [ 9 ]  ICD-9-CM' }
        elseif ($firstQ)                                 { $icdIndBadge = "ICD Ind. [ $firstQ ]" }
    }

    $pnlBox21 = [System.Windows.Forms.Panel]::new()
    $pnlBox21.BackColor = [System.Drawing.Color]::White
    $pnlBox21.AutoSize = $true
    $pnlBox21.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlBox21.Padding = [System.Windows.Forms.Padding]::new(6, 4, 6, 6)

    $pnlBox21Hdr = [System.Windows.Forms.Panel]::new()
    $pnlBox21Hdr.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlBox21Hdr.Height = 18
    $pnlBox21Hdr.BackColor = [System.Drawing.Color]::White

    $lblB21Title = [System.Windows.Forms.Label]::new()
    $lblB21Title.Text = '21. DIAGNOSIS OR NATURE OF ILLNESS OR INJURY  (Relate A–L to service line below)'
    $lblB21Title.Font = $fontBoxCap
    $lblB21Title.ForeColor = $clrNavy
    $lblB21Title.Dock = [System.Windows.Forms.DockStyle]::Left
    $lblB21Title.AutoSize = $true

    $lblB21Icd = [System.Windows.Forms.Label]::new()
    $lblB21Icd.Text = $icdIndBadge
    $lblB21Icd.Font = $fontBadge
    $lblB21Icd.ForeColor = $clrNavy
    $lblB21Icd.BackColor = $clrBlue50
    $lblB21Icd.Dock = [System.Windows.Forms.DockStyle]::Right
    $lblB21Icd.AutoSize = $true
    $lblB21Icd.Padding = [System.Windows.Forms.Padding]::new(4, 0, 4, 0)

    $pnlBox21Hdr.Controls.Add($lblB21Icd)
    $pnlBox21Hdr.Controls.Add($lblB21Title)

    # Exact 4 columns x 3 rows (A-L) classic CMS-1500 diagnosis matrix
    $tlpDxWrap = [System.Windows.Forms.Panel]::new()
    $tlpDxWrap.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpDxWrap.AutoSize = $true
    $tlpDxWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpDxWrap.BackColor = $clrSlate300
    $tlpDxWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $tlpDxWrap.Margin = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)

    $tlpDx = [System.Windows.Forms.TableLayoutPanel]::new()
    $tlpDx.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpDx.AutoSize = $true
    $tlpDx.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpDx.ColumnCount = 4
    $tlpDx.RowCount = 3
    $tlpDx.BackColor = $clrSlate300
    $tlpDx.CellBorderStyle = [System.Windows.Forms.TableLayoutPanelCellBorderStyle]::None
    $tlpDx.Margin = [System.Windows.Forms.Padding]::new(0)
    $tlpDx.Padding = [System.Windows.Forms.Padding]::new(0)
    for ($c = 0; $c -lt 4; $c++) {
        [void]$tlpDx.ColumnStyles.Add([System.Windows.Forms.ColumnStyle]::new([System.Windows.Forms.SizeType]::Percent, 25))
    }
    for ($r = 0; $r -lt 3; $r++) {
        [void]$tlpDx.RowStyles.Add([System.Windows.Forms.RowStyle]::new([System.Windows.Forms.SizeType]::AutoSize))
    }

    for ($slot = 0; $slot -lt 12; $slot++) {
        $rIdx = [int][Math]::Floor($slot / 4)
        $cIdx = $slot % 4
        $letter = [string][char](65 + $slot)

        $dxCell = [System.Windows.Forms.Panel]::new()
        $dxCell.Dock = [System.Windows.Forms.DockStyle]::Fill
        $dxCell.Height = 25
        $dxCell.Padding = [System.Windows.Forms.Padding]::new(5, 3, 4, 3)
        $dxR = if ($cIdx -lt 3) { 1 } else { 0 }
        $dxB = if ($rIdx -lt 2) { 1 } else { 0 }
        $dxCell.Margin = [System.Windows.Forms.Padding]::new(0, 0, $dxR, $dxB)

        $dxLbl = [System.Windows.Forms.Label]::new()
        $dxLbl.Dock = [System.Windows.Forms.DockStyle]::Fill
        $dxLbl.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
        $dxLbl.AutoEllipsis = $true

        if ($slot -lt $dxList.Count) {
            $dxItem = $dxList[$slot]
            $isPrin = ($slot -eq 0 -or [bool](Get-SafeProp $dxItem 'IsPrincipal' $false))
            $fCode  = [string](Get-SafeProp $dxItem 'FormattedCode' '')
            $dxCell.BackColor = if ($isPrin) { $clrBlue50 } else { [System.Drawing.Color]::White }
            $dxLbl.ForeColor  = if ($isPrin) { $clrNavy } else { $clrSlate900 }
            $dxLbl.Font       = $fontMonoDx
            $dxLbl.Text       = if ($isPrin) { "$letter. $fCode (Prin)" } else { "$letter. $fCode" }
        } else {
            $dxCell.BackColor = $clrSlate50
            $dxLbl.ForeColor  = $clrSlate300
            $dxLbl.Font       = $fontMono
            $dxLbl.Text       = "$letter."
        }

        $dxCell.Controls.Add($dxLbl)
        $tlpDx.Controls.Add($dxCell, $cIdx, $rIdx)
    }

    $tlpDxWrap.Controls.Add($tlpDx)
    $pnlBox21.Controls.Add($tlpDxWrap)
    $pnlBox21.Controls.Add($pnlBox21Hdr)

    # Box 22 (STRICT RULE: NEVER show ICN when FrequencyCode == '1' or blank!)
    $isNonOrig = (-not [string]::IsNullOrWhiteSpace($freqCode) -and $freqCode -ne '1')
    $box22Text = if ($isNonOrig) {
        if ($safeIcn) {
            "CODE: $freqCode ($freqLabel)`r`nORIGINAL REF. NO. (ICN): $safeIcn"
        } else {
            "CODE: $freqCode ($freqLabel)`r`nORIGINAL REF. NO. (ICN): —"
        }
    } else {
        "CODE: $(if ($freqCode) { "$freqCode ($freqLabel)" } else { '1 (Original)' })`r`nORIGINAL REF. NO.: "
    }
    $box22Highlight = $isNonOrig
    $cellBox22 = New-Cms1500PaperCell `
        -Caption '22. RESUBMISSION CODE' -RightCaption 'ORIGINAL REF. NO.' `
        -ValueText $box22Text `
        -CaptionFont $fontBoxCap -ValueFont $(if ($box22Highlight) { $fontMonoBold } else { $fontBoxVal }) `
        -CaptionFg $clrNavy -ValueFg $(if ($box22Highlight) { $clrAmber800 } else { $clrSlate900 }) -EmptyFg $clrSlate400 `
        -BackColor $(if ($box22Highlight) { $clrAmber100 } else { [System.Drawing.Color]::White }) -MinHeight 52

    # Box 23 Prior Auth / Referral / CLIA / Mammography / MRN / Other non-F8 Refs
    $b23List = [System.Collections.Generic.List[string]]::new()
    $paVal  = [string](Get-SafeProp $claim 'PriorAuthorization' '')
    $rfVal  = [string](Get-SafeProp $claim 'ReferralNumber' '')
    $clVal  = [string](Get-SafeProp $claim 'CliaNumber' '')
    $mmVal  = [string](Get-SafeProp $claim 'MammographyCertNumber' '')
    $mrnVal = [string](Get-SafeProp $claim 'MedicalRecordNumber' '')
    if ($paVal)  { $b23List.Add("Prior Auth (G1): $paVal") }
    if ($rfVal)  { $b23List.Add("Referral (9F): $rfVal") }
    if ($clVal)  { $b23List.Add("CLIA (X4): $clVal") }
    if ($mmVal)  { $b23List.Add("Mammography (EW): $mmVal") }
    if ($mrnVal) { $b23List.Add("MRN (EA): $mrnVal") }
    foreach ($rf in @(Get-SafeProp $claim 'References' @())) {
        $rq = [string](Get-SafeProp $rf 'Qualifier' '')
        # Never leak F8 (ICN) into Box 23; skip already listed qualifiers
        if ($rq -in @('F8', 'G1', '9F', 'X4', 'EW', 'EA', 'Y4')) { continue }
        $rv = [string](Get-SafeProp $rf 'Value' '')
        if ($rv) { $b23List.Add("$(Get-SafeProp $rf 'Label' $rq) ($rq): $rv") }
    }
    $cellBox23 = New-Cms1500PaperCell `
        -Caption '23. PRIOR AUTHORIZATION NUMBER' `
        -ValueText ($b23List -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontMono `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 52

    $colBox22And23 = New-Cms1500StackedColumn -Rows @($cellBox22.Panel, $cellBox23.Panel) -GridLineColor $clrSlate400 -LastRowStretchIndex 1

    $bandRow9 = New-Cms1500PaperBand -ColumnPercents @(62, 38) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    Add-Cms1500BandCells -Band $bandRow9 -Cells @($pnlBox21, $colBox22And23)
    $paperBands.Add($bandRow9)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrNavy -Height 2))

    #---------------------------------------------------------------------------
    # 4. SERVICE LINES BLOCK (BOXES 24A-24J) WITH 6-LINE OVERFLOW PAGINATION
    #---------------------------------------------------------------------------
    $pnlBox24Hdr = [System.Windows.Forms.Panel]::new()
    $pnlBox24Hdr.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlBox24Hdr.Height = 32
    $pnlBox24Hdr.BackColor = $clrBlue50
    $pnlBox24Hdr.Padding = [System.Windows.Forms.Padding]::new(8, 4, 8, 4)

    $lblBox24Title = [System.Windows.Forms.Label]::new()
    $lblBox24Title.Text = "24. SERVICE LINES (A–J)  —  $($lines.Count) Line(s)"
    $lblBox24Title.Font = $fontCardHdr
    $lblBox24Title.ForeColor = $clrNavy
    $lblBox24Title.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblBox24Title.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft

    $flpPager = [System.Windows.Forms.FlowLayoutPanel]::new()
    $flpPager.Dock = [System.Windows.Forms.DockStyle]::Right
    $flpPager.AutoSize = $true
    $flpPager.WrapContents = $false
    $flpPager.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $flpPager.BackColor = $clrBlue50
    $flpPager.Padding = [System.Windows.Forms.Padding]::new(0, 1, 0, 0)

    $btnPrevPage = [System.Windows.Forms.Button]::new()
    $btnPrevPage.Text = '< Prev'
    $btnPrevPage.Size = [System.Drawing.Size]::new(64, 23)
    $btnPrevPage.Margin = [System.Windows.Forms.Padding]::new(0, 0, 6, 0)
    $btnPrevPage.FlatStyle = [System.Windows.Forms.FlatStyle]::System

    $lblPageInfo = [System.Windows.Forms.Label]::new()
    $lblPageInfo.Text = ''
    $lblPageInfo.Font = $fontSubTitle
    $lblPageInfo.ForeColor = $clrNavy
    $lblPageInfo.AutoSize = $true
    $lblPageInfo.Padding = [System.Windows.Forms.Padding]::new(4, 4, 4, 0)
    $lblPageInfo.Margin = [System.Windows.Forms.Padding]::new(0, 0, 6, 0)

    $btnNextPage = [System.Windows.Forms.Button]::new()
    $btnNextPage.Text = 'Next >'
    $btnNextPage.Size = [System.Drawing.Size]::new(64, 23)
    $btnNextPage.Margin = [System.Windows.Forms.Padding]::new(0, 0, 10, 0)
    $btnNextPage.FlatStyle = [System.Windows.Forms.FlatStyle]::System

    $btnAllLines = [System.Windows.Forms.Button]::new()
    $btnAllLines.Text = "Show All Lines ($($lines.Count))"
    $btnAllLines.Size = [System.Drawing.Size]::new(136, 23)
    $btnAllLines.Margin = [System.Windows.Forms.Padding]::new(0)
    $btnAllLines.BackColor = $clrNavy
    $btnAllLines.ForeColor = [System.Drawing.Color]::White
    $btnAllLines.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAllLines.FlatAppearance.BorderSize = 0
    $btnAllLines.Font = $fontBadge

    $flpPager.Controls.AddRange(@($btnPrevPage, $lblPageInfo, $btnNextPage, $btnAllLines))
    $pnlBox24Hdr.Controls.Add($lblBox24Title)
    $pnlBox24Hdr.Controls.Add($flpPager)

    $paperBands.Add($pnlBox24Hdr)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrSlate400 -Height 1))

    # Box 24A-24J DataGridView
    $dgvLines = [System.Windows.Forms.DataGridView]::new()
    $dgvLines.Dock = [System.Windows.Forms.DockStyle]::Top
    $dgvLines.Height = 140
    $dgvLines.ReadOnly = $true
    $dgvLines.AllowUserToAddRows = $false
    $dgvLines.AllowUserToDeleteRows = $false
    $dgvLines.AllowUserToResizeRows = $false
    $dgvLines.MultiSelect = $false
    $dgvLines.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $dgvLines.RowHeadersVisible = $false
    $dgvLines.BackgroundColor = [System.Drawing.Color]::White
    $dgvLines.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $dgvLines.GridColor = $clrSlate300
    $dgvLines.AlternatingRowsDefaultCellStyle.BackColor = $clrSlate50
    $dgvLines.DefaultCellStyle.SelectionBackColor = $clrBlue100
    $dgvLines.DefaultCellStyle.SelectionForeColor = $clrSlate900
    $dgvLines.DefaultCellStyle.Font = $fontRegular
    $dgvLines.ColumnHeadersHeight = 36
    $dgvLines.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
    $dgvLines.EnableHeadersVisualStyles = $false
    $dgvLines.ColumnHeadersDefaultCellStyle.BackColor = $clrSlate100
    $dgvLines.ColumnHeadersDefaultCellStyle.ForeColor = $clrNavy
    $dgvLines.ColumnHeadersDefaultCellStyle.Font = $fontGridHdr
    $dgvLines.ColumnHeadersDefaultCellStyle.WrapMode = [System.Windows.Forms.DataGridViewTriState]::True
    $dgvLines.ColumnHeadersDefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter
    $dgvLines.RowTemplate.Height = 25
    Enable-DoubleBuffer -Control $dgvLines

    $lineCols = @(
        @{ Name = 'Ln';           Header = 'Ln';                           Width = 32;  Align = 'Center'; Fill = $false },
        @{ Name = 'Dos';          Header = '24A. DATE(S) OF SERVICE';      Width = 94;  Align = 'Left';   Fill = $false },
        @{ Name = 'Pos';          Header = '24B. POS';                     Width = 48;  Align = 'Center'; Fill = $false },
        @{ Name = 'Emg';          Header = '24C. EMG';                     Width = 44;  Align = 'Center'; Fill = $false },
        @{ Name = 'Proc';         Header = '24D. PROCEDURES / MODIFIER';   Width = 172; Align = 'Left';   Fill = $false },
        @{ Name = 'DxPtr';        Header = '24E. DIAGNOSIS POINTER';       Width = 126; Align = 'Left';   Fill = $false },
        @{ Name = 'Charges';      Header = '24F. $ CHARGES';               Width = 88;  Align = 'Right';  Fill = $false },
        @{ Name = 'Units';        Header = '24G. DAYS / UNITS';            Width = 58;  Align = 'Right';  Fill = $false },
        @{ Name = 'Epsdt';        Header = '24H. EPSDT';                   Width = 52;  Align = 'Center'; Fill = $false },
        @{ Name = 'IdQual';       Header = '24I. ID QUAL';                 Width = 50;  Align = 'Center'; Fill = $false },
        @{ Name = 'RendNpi';      Header = '24J. RENDERING PROVIDER ID #'; Width = 102; Align = 'Left';   Fill = $false },
        @{ Name = 'Supplemental'; Header = '24 SHADED / SUPPLEMENTAL';     Width = 115; Align = 'Left';   Fill = $true  }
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
        switch ($lc.Align) {
            'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
            'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
        }
        if ($lc.Name -in @('Proc', 'Charges', 'RendNpi', 'Dos')) {
            $col.DefaultCellStyle.Font = $fontMono
        }
        [void]$dgvLines.Columns.Add($col)
    }

    # Right-click copy cell / row context menu on dgvLines
    $ctxMenuLines = [System.Windows.Forms.ContextMenuStrip]::new()
    $miCopyCell = [System.Windows.Forms.ToolStripMenuItem]::new('Copy Cell Value')
    $miCopyRow  = [System.Windows.Forms.ToolStripMenuItem]::new('Copy Line Summary')
    [void]$ctxMenuLines.Items.Add($miCopyCell)
    [void]$ctxMenuLines.Items.Add($miCopyRow)
    $dgvLines.ContextMenuStrip = $ctxMenuLines
    $disposables.Add($ctxMenuLines)

    $paperBands.Add($dgvLines)

    # Subtotal / Claim Total footer strip
    $pnlLinesFooter = [System.Windows.Forms.Panel]::new()
    $pnlLinesFooter.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLinesFooter.Height = 28
    $pnlLinesFooter.BackColor = $clrSlate100
    $pnlLinesFooter.Padding = [System.Windows.Forms.Padding]::new(10, 4, 10, 4)

    $lblSummaryTotal = [System.Windows.Forms.Label]::new()
    $lblSummaryTotal.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummaryTotal.Font = $fontBold
    $lblSummaryTotal.ForeColor = $clrNavy
    $lblSummaryTotal.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $pnlLinesFooter.Controls.Add($lblSummaryTotal)

    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrSlate300 -Height 1))
    $paperBands.Add($pnlLinesFooter)

    # Conditional Selected-Line Supplemental Details strip
    $pnlLineExtras = [System.Windows.Forms.Panel]::new()
    $pnlLineExtras.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLineExtras.AutoSize = $true
    $pnlLineExtras.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlLineExtras.BackColor = $clrYellow50
    $pnlLineExtras.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)
    $pnlLineExtras.Visible = $false

    $lblLineExtras = [System.Windows.Forms.Label]::new()
    $lblLineExtras.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblLineExtras.AutoSize = $true
    $lblLineExtras.Font = $fontSubTitle
    $lblLineExtras.ForeColor = $clrSlate900
    $pnlLineExtras.Controls.Add($lblLineExtras)

    $paperBands.Add($pnlLineExtras)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrNavy -Height 2))

    #---------------------------------------------------------------------------
    # 5. BOTTOM PAPER FOOTER (BOXES 25 THROUGH 33)
    #---------------------------------------------------------------------------

    # --- ROW 10 (6 cols: 22% | 20% | 14% | 16% | 14% | 14%): Financial Line ---
    $taxIdVal  = ''
    $taxIdType = ''
    foreach ($br in @(Get-SafeProp $bp 'References' @())) {
        $bq = [string](Get-SafeProp $br 'Qualifier' '')
        if ($bq -eq 'EI' -or $bq -eq 'SY') {
            $taxIdVal  = [string](Get-SafeProp $br 'Value' '')
            $taxIdType = $bq
            break
        }
    }
    if (-not $taxIdVal) {
        $taxIdVal = [string](Get-SafeProp $ClaimSummary 'BillingProviderTaxId' '')
    }
    $ssnCk = if ($taxIdType -eq 'SY') { '[X] SSN' } else { '[ ] SSN' }
    $einCk = if ($taxIdType -eq 'EI' -or (-not $taxIdType -and $taxIdVal)) { '[X] EIN' } else { '[ ] EIN' }
    $box25Text = if ($taxIdVal) { "$taxIdVal`r`n$ssnCk   $einCk" } else { "$ssnCk   $einCk" }

    $patPaidRaw = Get-SafeProp $claim 'PatientAmountPaid' $null
    $patPaidDec = if ($null -ne $patPaidRaw) { [decimal]$patPaidRaw } else { [decimal]0 }
    $box29Total = $patPaidDec + $priorInfo.Total
    $box29Sub   = if ($null -ne $patPaidRaw -and $priorInfo.HasAny) {
        ("Pat {0:C2} + COB {1:C2}" -f $patPaidDec, $priorInfo.Total)
    } elseif ($null -ne $patPaidRaw) {
        'Patient Paid (AMT*F5)'
    } elseif ($priorInfo.HasAny) {
        'Prior Payer COB Paid'
    } else {
        ''
    }

    $balDue = $claimTotal - $box29Total
    $box30Text = if ($box29Total -gt 0) { ("Est. Bal: {0:C2}" -f $balDue) } else { '' }

    $bandRow10 = New-Cms1500PaperBand -ColumnPercents @(22, 20, 14, 16, 14, 14) -GridLineColor $clrSlate400
    $cellBox25 = New-Cms1500PaperCell -Caption '25. FEDERAL TAX I.D. NUMBER' -RightCaption 'SSN / EIN' -ValueText $box25Text `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 52
    $cellBox26 = New-Cms1500PaperCell -Caption "26. PATIENT'S ACCOUNT NO." -ValueText $invoice `
        -CaptionFont $fontBoxCap -ValueFont $fontMonoBold -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 52
    $cellBox27 = New-Cms1500PaperCell -Caption '27. ACCEPT ASSIGNMENT?' -ValueText (Format-Cms1500AcceptAssignmentChecks -Code ([string](Get-SafeProp $claim 'AcceptAssignment' ''))) `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 52
    $cellBox28 = New-Cms1500PaperCell -Caption '28. TOTAL CHARGE' -ValueText ("{0:C2}" -f $claimTotal) `
        -CaptionFont $fontBoxCap -ValueFont $fontTotalBig -CaptionFg $clrNavy -ValueFg $clrNavy -EmptyFg $clrSlate400 -BackColor $clrBlue50 -MinHeight 52
    $cellBox29 = New-Cms1500PaperCell -Caption '29. AMOUNT PAID' -ValueText ("{0:C2}" -f $box29Total) -SubText $box29Sub `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld -SubFont $fontMicro -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate500 -MinHeight 52
    $cellBox30 = New-Cms1500PaperCell -Caption '30. Rsvd for NUCC Use' -ValueText $box30Text -EmptyDisplay '—' `
        -CaptionFont $fontBoxCap -ValueFont $fontSubTitle -CaptionFg $clrSlate500 -ValueFg $clrSlate600 -EmptyFg $clrSlate400 -BackColor $clrSlate50 -MinHeight 52

    Add-Cms1500BandCells -Band $bandRow10 -Cells @(
        $cellBox25.Panel, $cellBox26.Panel, $cellBox27.Panel,
        $cellBox28.Panel, $cellBox29.Panel, $cellBox30.Panel
    )
    $paperBands.Add($bandRow10)

    # --- ROW 11 (3 cols: 30% | 35% | 35%): Bottom Provider Band (Boxes 31, 32, 33) ---
    # Box 31 Rendering Provider / Physician Signature (2310B)
    $rendProv = Get-SafeProp $cProvs 'RenderingProvider' $null
    $b31Lines = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $rendProv) {
        $b31Lines.Add([string](Get-SafeProp $rendProv 'FormattedName' ''))
        $rNpi = [string](Get-SafeProp $rendProv 'Id' '')
        if ($rNpi) { $b31Lines.Add("NPI: $rNpi") }
        $rTax = [string](Get-SafeProp (Get-SafeProp $rendProv 'Specialty' $null) 'TaxonomyCode' '')
        if ($rTax) { $b31Lines.Add("Taxonomy: $rTax") }
        foreach ($rr in @(Get-SafeProp $rendProv 'References' @())) {
            $b31Lines.Add("$(Get-SafeProp $rr 'Qualifier'): $(Get-SafeProp $rr 'Value')")
        }
    } else {
        $b31Lines.Add('(See Billing Provider / Line 24J)')
    }
    $provSig = [string](Get-SafeProp $claim 'ProviderSignature' '')
    $sigTxt  = if ($provSig -eq 'Y') { 'Signature on File (CLM06=Y)' } elseif ($provSig) { "Signature (CLM06=$provSig)" } else { 'Signature on File' }
    $b31Lines.Add("$sigTxt$(if ($sigDate) { "  ·  Date: $sigDate" })")

    $cellBox31 = New-Cms1500PaperCell `
        -Caption '31. SIGNATURE OF PHYSICIAN OR SUPPLIER INCLUDING DEGREES OR CREDENTIALS' `
        -ValueText ($b31Lines -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 106

    # Box 32 Service Facility Location Information (2310C) + bottom split 32a | 32b
    $facProv  = Get-SafeProp $cProvs 'ServiceFacility' $null
    $b32Body  = [System.Collections.Generic.List[string]]::new()
    $b32aNpi  = ''
    $b32bList = [System.Collections.Generic.List[string]]::new()
    if ($null -ne $facProv) {
        $fn = [string](Get-SafeProp $facProv 'FormattedName' '')
        if ($fn) { $b32Body.Add($fn) }
        $fAddr = Format-Cms1500Address -Entity $facProv
        if ($fAddr) { $b32Body.Add($fAddr) }
        $b32aNpi = [string](Get-SafeProp $facProv 'Id' '')
        foreach ($fr in @(Get-SafeProp $facProv 'References' @())) {
            $b32bList.Add("$(Get-SafeProp $fr 'Qualifier'): $(Get-SafeProp $fr 'Value')")
        }
    }

    $cellBox32Top = New-Cms1500PaperCell `
        -Caption '32. SERVICE FACILITY LOCATION INFORMATION' `
        -ValueText ($b32Body -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxVal `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 74
    $bandBox32Sub = New-Cms1500PaperBand -ColumnPercents @(50, 50) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    $cellBox32a = New-Cms1500PaperCell -Caption '32a. NPI' -ValueText $b32aNpi `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 31
    $cellBox32b = New-Cms1500PaperCell -Caption '32b. Other ID' -ValueText ($b32bList -join ', ') `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrSlate600 -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -BackColor $clrSlate50 -MinHeight 31
    Add-Cms1500BandCells -Band $bandBox32Sub -Cells @($cellBox32a.Panel, $cellBox32b.Panel)
    $colBox32 = New-Cms1500StackedColumn -Rows @($cellBox32Top.Panel, $bandBox32Sub) -GridLineColor $clrSlate400 -LastRowStretchIndex 0

    # Box 33 Billing Provider Info & Ph # (2010AA + optional 2010AB) + bottom split 33a | 33b
    $bpName   = [string](Get-SafeProp $bp 'FormattedName' (Get-SafeProp $ClaimSummary 'BillingProviderName' ''))
    $bpAddr   = Format-Cms1500Address -Entity $bp
    $bpPhone  = Get-Cms1500ProviderContactPhone -Entity $bp
    $bpNpi    = [string](Get-SafeProp $bp 'Id' (Get-SafeProp $ClaimSummary 'BillingProviderNpi' ''))
    $bpTax    = [string](Get-SafeProp (Get-SafeProp $bp 'Specialty' $null) 'TaxonomyCode' '')
    $b33bList = [System.Collections.Generic.List[string]]::new()
    if ($bpTax) { $b33bList.Add("ZZ: $bpTax") }
    foreach ($br in @(Get-SafeProp $bp 'References' @())) {
        $bq = [string](Get-SafeProp $br 'Qualifier' '')
        if ($bq -in @('EI', 'SY')) { continue }
        $bv = [string](Get-SafeProp $br 'Value' '')
        if ($bv) { $b33bList.Add("${bq}: $bv") }
    }

    $b33Body = [System.Collections.Generic.List[string]]::new()
    if ($bpName) { $b33Body.Add($bpName) }
    if ($bpAddr) { $b33Body.Add($bpAddr) }
    if ($null -ne $payTo) {
        $ptName = [string](Get-SafeProp $payTo 'FormattedName' '')
        $ptAddr = Format-Cms1500AddressSingleLine -Entity $payTo
        $b33Body.Add("Pay-To (2010AB): $(if ($ptName) { $ptName } else { '(Same)' })$(if ($ptAddr) { " — $ptAddr" })")
    }

    $cellBox33Top = New-Cms1500PaperCell `
        -Caption '33. BILLING PROVIDER INFO & PH #' -RightCaption $bpPhone `
        -ValueText ($b33Body -join "`r`n") `
        -CaptionFont $fontBoxCap -ValueFont $fontBoxValBld `
        -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -RightCaptionFg $clrNavy -MinHeight 74
    $bandBox33Sub = New-Cms1500PaperBand -ColumnPercents @(50, 50) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    $cellBox33a = New-Cms1500PaperCell -Caption '33a. NPI' -ValueText $bpNpi `
        -CaptionFont $fontBoxCap -ValueFont $fontMonoBold -CaptionFg $clrNavy -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -MinHeight 31
    $cellBox33b = New-Cms1500PaperCell -Caption '33b. Taxonomy / Other ID' -ValueText ($b33bList -join ', ') `
        -CaptionFont $fontBoxCap -ValueFont $fontMono -CaptionFg $clrSlate600 -ValueFg $clrSlate900 -EmptyFg $clrSlate400 -BackColor $clrSlate50 -MinHeight 31
    Add-Cms1500BandCells -Band $bandBox33Sub -Cells @($cellBox33a.Panel, $cellBox33b.Panel)
    $colBox33 = New-Cms1500StackedColumn -Rows @($cellBox33Top.Panel, $bandBox33Sub) -GridLineColor $clrSlate400 -LastRowStretchIndex 0

    $bandRow11 = New-Cms1500PaperBand -ColumnPercents @(30, 35, 35) -GridLineColor $clrSlate400 -BottomBorderHeight 0
    Add-Cms1500BandCells -Band $bandRow11 -Cells @($cellBox31.Panel, $colBox32, $colBox33)
    $paperBands.Add($bandRow11)

    # Bottom Paper Micro-Footer Strip
    $pnlPaperFoot = [System.Windows.Forms.Panel]::new()
    $pnlPaperFoot.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPaperFoot.Height = 20
    $pnlPaperFoot.BackColor = $clrSlate100
    $pnlPaperFoot.Padding = [System.Windows.Forms.Padding]::new(8, 3, 8, 2)

    $lblFootLeft = [System.Windows.Forms.Label]::new()
    $lblFootLeft.Text = 'NUCC Instruction Manual available at: www.nucc.org'
    $lblFootLeft.Font = $fontMicro
    $lblFootLeft.ForeColor = $clrSlate500
    $lblFootLeft.Dock = [System.Windows.Forms.DockStyle]::Left
    $lblFootLeft.AutoSize = $true

    $lblFootRight = [System.Windows.Forms.Label]::new()
    $lblFootRight.Text = 'APPROVED OMB-0938-1197 FORM 1500 (02-12)  ·  LOCAL READ-ONLY X12 837P VIEW'
    $lblFootRight.Font = $fontMicro
    $lblFootRight.ForeColor = $clrSlate500
    $lblFootRight.Dock = [System.Windows.Forms.DockStyle]::Right
    $lblFootRight.AutoSize = $true

    $pnlPaperFoot.Controls.Add($lblFootRight)
    $pnlPaperFoot.Controls.Add($lblFootLeft)
    $paperBands.Add((New-Cms1500SectionRule -RuleColor $clrSlate400 -Height 1))
    $paperBands.Add($pnlPaperFoot)

    # Assemble all paper bands in reverse Dock=Top order (bottom-most first)
    for ($bi = $paperBands.Count - 1; $bi -ge 0; $bi--) {
        $paperCanvas.Controls.Add($paperBands[$bi])
    }
    $paperOuter.Controls.Add($paperCanvas)
    #endregion

    #region SUPPLEMENTARY 1: Optional Blank NM101 Parser Resilience Notice
    $pnlBlankWarnWrap = [System.Windows.Forms.Panel]::new()
    $pnlBlankWarnWrap.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBlankWarnWrap.AutoSize = $true
    $pnlBlankWarnWrap.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlBlankWarnWrap.BackColor = $clrAmber500
    $pnlBlankWarnWrap.Padding = [System.Windows.Forms.Padding]::new(1)
    $pnlBlankWarnWrap.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)
    $pnlBlankWarnWrap.Visible = ($blankWarns.Count -gt 0)

    if ($blankWarns.Count -gt 0) {
        $pnlBlankInner = [System.Windows.Forms.Panel]::new()
        $pnlBlankInner.Dock = [System.Windows.Forms.DockStyle]::Top
        $pnlBlankInner.AutoSize = $true
        $pnlBlankInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $pnlBlankInner.BackColor = $clrAmber100
        $pnlBlankInner.Padding = [System.Windows.Forms.Padding]::new(10, 6, 10, 6)

        $bwSegs = @($blankWarns | ForEach-Object { [string](Get-SafeProp $_ 'RawSegment' '') })
        $lblBw = [System.Windows.Forms.Label]::new()
        $lblBw.Text = "Parser Resilience Notice: Blank NM101 entity segment tolerated on this claim — $($bwSegs -join ' ; ')"
        $lblBw.Font = $fontSubTitle
        $lblBw.ForeColor = $clrAmber800
        $lblBw.Dock = [System.Windows.Forms.DockStyle]::Top
        $lblBw.AutoSize = $true
        $pnlBlankInner.Controls.Add($lblBw)
        $pnlBlankWarnWrap.Controls.Add($pnlBlankInner)
    }
    #endregion

    #region SUPPLEMENTARY 2: Collapsible Prior Payer / COB / EOB Card (2320/2330/2430)
    # OMITTED (Visible = $false) when claim has no COB; COLLAPSED by default when present!
    $cobCard = [System.Windows.Forms.Panel]::new()
    $cobCard.BackColor = $clrAmber500
    $cobCard.Padding = [System.Windows.Forms.Padding]::new(1)
    $cobCard.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 12)
    $cobCard.Dock = [System.Windows.Forms.DockStyle]::Fill
    $cobCard.AutoSize = $true
    $cobCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cobCard.Visible = $hasCob

    $cobInner = [System.Windows.Forms.Panel]::new()
    $cobInner.BackColor = [System.Drawing.Color]::White
    $cobInner.Dock = [System.Windows.Forms.DockStyle]::Top
    $cobInner.AutoSize = $true
    $cobInner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    $cobHeaderBtn = [System.Windows.Forms.Button]::new()
    $cobHeaderBtn.Dock = [System.Windows.Forms.DockStyle]::Top
    $cobHeaderBtn.Height = 36
    $cobHeaderBtn.BackColor = $clrAmber100
    $cobHeaderBtn.ForeColor = $clrAmber800
    $cobHeaderBtn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $cobHeaderBtn.FlatAppearance.BorderSize = 0
    $cobHeaderBtn.Font = $fontCardHdr
    $cobHeaderBtn.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $cobHeaderBtn.Cursor = [System.Windows.Forms.Cursors]::Hand
    $cobHeaderBtn.Text = ("  ▶  PRIOR PAYER / COB / EOB DETAILS ({0} Payer(s) · Prior Paid: {1:C2})  —  Click to Expand" -f `
        $cobList.Count, $priorInfo.Total)

    $cobBody = [System.Windows.Forms.Panel]::new()
    $cobBody.Dock = [System.Windows.Forms.DockStyle]::Top
    $cobBody.AutoSize = $true
    $cobBody.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $cobBody.BackColor = [System.Drawing.Color]::White
    $cobBody.Padding = [System.Windows.Forms.Padding]::new(10, 8, 10, 10)
    $cobBody.Visible = $false  # STRICT: collapsed by default!

    if ($hasCob) {
        $cobBodyParts = [System.Collections.Generic.List[System.Windows.Forms.Control]]::new()

        foreach ($cob in $cobList) {
            $csbr = Get-SafeProp $cob 'SBR' $null
            $op   = Get-SafeProp $cob 'OtherPayer' $null
            $osub = Get-SafeProp $cob 'OtherSubscriber' $null
            $moa  = Get-SafeProp $cob 'MOA' $null
            $oi   = Get-SafeProp $cob 'OI' $null

            $seqLbl = [string](Get-SafeProp $csbr 'PayerSequenceLabel' (Get-SafeProp $csbr 'PayerSequenceCode' 'Prior'))
            $opName = [string](Get-SafeProp $op 'FormattedName' '(Unknown Prior Payer)')
            $opId   = [string](Get-SafeProp $op 'Id' '')
            $paid   = Get-SafeProp $cob 'PayerPaidAmount' $null
            $remPat = Get-SafeProp $cob 'RemainingPatientLiability' $null
            $nonCov = Get-SafeProp $cob 'NonCoveredAmount' $null
            $adjDt  = [string](Get-SafeProp $cob 'AdjudicationDate' '')

            $pCard = [System.Windows.Forms.Panel]::new()
            $pCard.Dock = [System.Windows.Forms.DockStyle]::Top
            $pCard.AutoSize = $true
            $pCard.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
            $pCard.BackColor = $clrYellow50
            $pCard.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
            $pCard.Padding = [System.Windows.Forms.Padding]::new(8, 6, 8, 6)
            $pCard.Margin = [System.Windows.Forms.Padding]::new(0, 0, 0, 8)

            $detailLines = [System.Collections.Generic.List[string]]::new()
            $metrics = [System.Collections.Generic.List[string]]::new()
            if ($null -ne $paid)   { $metrics.Add(("Paid: {0:C2}" -f [decimal]$paid)) }
            if ($null -ne $remPat) { $metrics.Add(("Rem Pat Liab: {0:C2}" -f [decimal]$remPat)) }
            if ($null -ne $nonCov) { $metrics.Add(("Non-Covered: {0:C2}" -f [decimal]$nonCov)) }
            if ($adjDt)            { $metrics.Add("Adj Date: $adjDt") }
            $grpNo = [string](Get-SafeProp $csbr 'GroupOrPolicyNumber' '')
            if ($grpNo)            { $metrics.Add("Group #: $grpNo") }
            $cCfi = [string](Get-SafeProp $csbr 'ClaimFilingLabel' '')
            if ($cCfi)             { $metrics.Add("Filing: $cCfi") }
            if ($metrics.Count -gt 0) { $detailLines.Add($metrics -join '   |   ') }

            if ($null -ne $osub) {
                $osName = [string](Get-SafeProp $osub 'FormattedName' '')
                $osId   = [string](Get-SafeProp $osub 'Id' '')
                if ($osName -or $osId) {
                    $detailLines.Add("Other Subscriber (2330A): $osName$(if ($osId) { " [ID: $osId]" })")
                }
            }

            $casItems = @(Get-SafeProp $cob 'Adjustments' @())
            if ($casItems.Count -gt 0) {
                $casTexts = @($casItems | ForEach-Object {
                    ("{0}-{1}: {2:C2}" -f (Get-SafeProp $_ 'GroupCode'), (Get-SafeProp $_ 'ReasonCode'), [decimal](Get-SafeProp $_ 'Amount' 0))
                })
                $detailLines.Add("Claim-Level CAS: $($casTexts -join '  |  ')")
            }

            if ($null -ne $moa) {
                $moaBits = [System.Collections.Generic.List[string]]::new()
                $rRate  = [string](Get-SafeProp $moa 'ReimbursementRate' '')
                $hPay   = [string](Get-SafeProp $moa 'HcpcsPayable' '')
                $rCodes = @(Get-SafeProp $moa 'RemarkCodes' @())
                if ($rRate) { $moaBits.Add("Reimb Rate: $rRate%") }
                if ($hPay)  { $moaBits.Add("HCPCS Payable: $hPay") }
                if ($rCodes.Count -gt 0) { $moaBits.Add("Remarks: $($rCodes -join ', ')") }
                if ($moaBits.Count -gt 0) { $detailLines.Add("MOA: $($moaBits -join '  |  ')") }
            }

            if ($null -ne $oi) {
                $oiA = [string](Get-SafeProp $oi 'BenefitsAssignment' '')
                $oiR = [string](Get-SafeProp $oi 'ReleaseOfInfo' '')
                if ($oiA -or $oiR) {
                    $detailLines.Add("OI: BenefitsAssign=$oiA  ReleaseOfInfo=$oiR")
                }
            }

            $lblPBody = [System.Windows.Forms.Label]::new()
            $lblPBody.Text = $detailLines -join "`r`n"
            $lblPBody.Font = $fontRegular
            $lblPBody.ForeColor = $clrSlate900
            $lblPBody.Dock = [System.Windows.Forms.DockStyle]::Top
            $lblPBody.AutoSize = $true
            $lblPBody.Padding = [System.Windows.Forms.Padding]::new(0, 3, 0, 0)

            $lblPHdr = [System.Windows.Forms.Label]::new()
            $lblPHdr.Text = "[$seqLbl]  $opName$(if ($opId) { "   [Payer ID: $opId]" })"
            $lblPHdr.Font = $fontBold
            $lblPHdr.ForeColor = $clrAmber800
            $lblPHdr.Dock = [System.Windows.Forms.DockStyle]::Top
            $lblPHdr.AutoSize = $true

            $pCard.Controls.Add($lblPBody)
            $pCard.Controls.Add($lblPHdr)
            $cobBodyParts.Add($pCard)
        }

        # Collect 2430 line adjudications across all service lines
        $adjRows = [System.Collections.Generic.List[object]]::new()
        foreach ($sl in $lines) {
            $lAdjs = @(Get-SafeProp $sl 'Adjudications' @())
            foreach ($a in $lAdjs) {
                $adjRows.Add([PSCustomObject]@{
                    LineNumber = [string](Get-SafeProp $sl 'LineNumber' '')
                    Procedure  = [string](Get-SafeProp $a 'ProcedureCode' (Get-SafeProp $sl 'ProcedureCode' ''))
                    PayerId    = [string](Get-SafeProp $a 'OtherPayerId' '')
                    PaidAmount = [decimal](Get-SafeProp $a 'PaidAmount' 0)
                    PaidUnits  = [string](Get-SafeProp $a 'PaidUnits' '')
                    AdjDate    = [string](Get-SafeProp $a 'AdjudicationDate' '')
                    CasText    = ((@(Get-SafeProp $a 'Adjustments' @()) | ForEach-Object {
                        ("{0}-{1}: {2:C2}" -f (Get-SafeProp $_ 'GroupCode'), (Get-SafeProp $_ 'ReasonCode'), [decimal](Get-SafeProp $_ 'Amount' 0))
                    }) -join ', ')
                })
            }
        }

        if ($adjRows.Count -gt 0) {
            $lblAdjTitle = [System.Windows.Forms.Label]::new()
            $lblAdjTitle.Text = "LINE-LEVEL ADJUDICATIONS (LOOP 2430 · $($adjRows.Count) record(s))"
            $lblAdjTitle.Font = $fontBoxCap
            $lblAdjTitle.ForeColor = $clrAmber800
            $lblAdjTitle.Dock = [System.Windows.Forms.DockStyle]::Top
            $lblAdjTitle.AutoSize = $true
            $lblAdjTitle.Padding = [System.Windows.Forms.Padding]::new(0, 6, 0, 4)

            $dgvAdj = [System.Windows.Forms.DataGridView]::new()
            $dgvAdj.Dock = [System.Windows.Forms.DockStyle]::Top
            $dgvAdj.ReadOnly = $true
            $dgvAdj.AllowUserToAddRows = $false
            $dgvAdj.AllowUserToDeleteRows = $false
            $dgvAdj.AllowUserToResizeRows = $false
            $dgvAdj.MultiSelect = $false
            $dgvAdj.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
            $dgvAdj.RowHeadersVisible = $false
            $dgvAdj.BackgroundColor = [System.Drawing.Color]::White
            $dgvAdj.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
            $dgvAdj.GridColor = $clrSlate200
            $dgvAdj.ColumnHeadersHeight = 26
            $dgvAdj.ColumnHeadersHeightSizeMode = [System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode]::DisableResizing
            $dgvAdj.EnableHeadersVisualStyles = $false
            $dgvAdj.ColumnHeadersDefaultCellStyle.BackColor = $clrAmber100
            $dgvAdj.ColumnHeadersDefaultCellStyle.ForeColor = $clrAmber800
            $dgvAdj.ColumnHeadersDefaultCellStyle.Font = $fontBold
            $dgvAdj.RowTemplate.Height = 23
            Enable-DoubleBuffer -Control $dgvAdj

            $adjColDefs = @(
                @{ Name = 'Ln';      Header = 'Ln';              Width = 42;  Align = 'Center'; Fill = $false },
                @{ Name = 'Proc';    Header = 'Procedure';       Width = 90;  Align = 'Left';   Fill = $false },
                @{ Name = 'PayerId'; Header = 'Other Payer ID';  Width = 120; Align = 'Left';   Fill = $false },
                @{ Name = 'Paid';    Header = 'Paid Amt';        Width = 94;  Align = 'Right';  Fill = $false },
                @{ Name = 'Units';   Header = 'Paid Qty';        Width = 68;  Align = 'Right';  Fill = $false },
                @{ Name = 'AdjDate'; Header = 'Adj Date';        Width = 94;  Align = 'Left';   Fill = $false },
                @{ Name = 'Cas';     Header = 'CAS Adjustments'; Width = 180; Align = 'Left';   Fill = $true  }
            )
            foreach ($ac in $adjColDefs) {
                $col = [System.Windows.Forms.DataGridViewTextBoxColumn]::new()
                $col.Name = $ac.Name
                $col.HeaderText = $ac.Header
                $col.SortMode = [System.Windows.Forms.DataGridViewColumnSortMode]::NotSortable
                if ($ac.Fill) {
                    $col.AutoSizeMode = [System.Windows.Forms.DataGridViewAutoSizeColumnMode]::Fill
                    $col.MinimumWidth = $ac.Width
                } else {
                    $col.Width = $ac.Width
                }
                switch ($ac.Align) {
                    'Right'  { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight }
                    'Center' { $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleCenter }
                }
                [void]$dgvAdj.Columns.Add($col)
            }
            foreach ($ar in $adjRows) {
                [void]$dgvAdj.Rows.Add(
                    $ar.LineNumber, $ar.Procedure, $ar.PayerId,
                    ("{0:C2}" -f $ar.PaidAmount), $ar.PaidUnits, $ar.AdjDate, $ar.CasText
                )
            }
            $adjH = $dgvAdj.ColumnHeadersHeight + ($adjRows.Count * $dgvAdj.RowTemplate.Height) + 18
            $dgvAdj.Height = [Math]::Max(68, [Math]::Min(220, $adjH))

            $cobBodyParts.Add($lblAdjTitle)
            $cobBodyParts.Add($dgvAdj)
        }

        # Add in reverse Dock=Top order
        for ($i = $cobBodyParts.Count - 1; $i -ge 0; $i--) {
            $cobBody.Controls.Add($cobBodyParts[$i])
        }
    }

    $cobInner.Controls.Add($cobBody)
    $cobInner.Controls.Add($cobHeaderBtn)
    $cobCard.Controls.Add($cobInner)
    #endregion

    # Add Paper Sheet + Supplementary Notices into tlpCards
    $tlpCards.Controls.Add($paperOuter,       0, 0)
    $tlpCards.Controls.Add($pnlBlankWarnWrap, 0, 1)
    $tlpCards.Controls.Add($cobCard,          0, 2)

    $pnlScrollHost.Controls.Add($tlpCards)
    $splitContent.Panel1.Controls.Add($pnlScrollHost)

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
    $lblRawTitle.ForeColor = $clrNavy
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
    $radRawFull.Text = "Full Context ($fullSegCnt)"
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
    $splitContent.Panel2.Controls.Add($pnlRawHost)
    #endregion

    # Assemble Form in correct Dock order (Fill first, then Top)
    $form.Controls.Add($splitContent)
    $form.Controls.Add($pnlHeader)

    # Copy-feedback reset timer (disposed in FormClosed)
    $copyFeedbackTimer = [System.Windows.Forms.Timer]::new()
    $copyFeedbackTimer.Interval = 1500
    $disposables.Add($copyFeedbackTimer)

    # Central UI Context object attached to $form.Tag and every event-emitting control's .Tag
    $ctx = [PSCustomObject]@{
        Form               = $form
        State              = $state
        ScrollHost         = $pnlScrollHost
        CardsTable         = $tlpCards
        LinesGrid          = $dgvLines
        LineExtrasPanel    = $pnlLineExtras
        LineExtrasLabel    = $lblLineExtras
        SummaryFooterPanel = $pnlLinesFooter
        SummaryTotalLabel  = $lblSummaryTotal
        CobCard            = $cobCard
        CobBody            = $cobBody
        CobHeaderBtn       = $cobHeaderBtn
        SplitContent       = $splitContent
        RawTextBox         = $rtbRaw
        RadRawClaim        = $radRawClaim
        RadRawFull         = $radRawFull
        PageInfoLabel      = $lblPageInfo
        BtnPrevPage        = $btnPrevPage
        BtnNextPage        = $btnNextPage
        BtnAllLines        = $btnAllLines
        BtnCopySummary     = $btnCopySummary
        BtnRawToggle       = $btnRawToggle
        BtnPrint           = $btnPrint
        BtnClose           = $btnClose
        BtnCopyRaw         = $btnCopyRaw
        Box22Label         = $cellBox22.ValueLabel
        CopyFeedbackTimer  = $copyFeedbackTimer
    }

    foreach ($ctrl in @(
        $form, $pnlScrollHost, $dgvLines, $cobHeaderBtn, $btnPrevPage, $btnNextPage,
        $btnAllLines, $btnCopySummary, $btnRawToggle, $btnPrint, $btnClose,
        $radRawClaim, $radRawFull, $btnCopyRaw, $copyFeedbackTimer, $miCopyCell, $miCopyRow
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
        Invoke-X12Cms1500SyncCardWidths -Ctx $sender.Tag
    })

    $pnlScrollHost.add_SizeChanged({
        param($sender, $e)
        Invoke-X12Cms1500SyncCardWidths -Ctx $sender.Tag
    })

    $btnCopySummary.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $txt = Get-X12Cms1500PlainTextSummary -Ctx $cObj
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

    $btnRawToggle.add_Click({
        param($sender, $e)
        Invoke-X12Cms1500ToggleRaw -Ctx $sender.Tag
    })

    $btnPrint.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        [System.Windows.Forms.MessageBox]::Show(
            "CMS-1500 Print / PDF export is scheduled for Milestone 7.`r`nIn the meantime, you can click 'Copy Summary' to copy a structured plain-text CMS-1500 view.",
            'Print CMS-1500 (Milestone 7)',
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        ) | Out-Null
    })

    $btnClose.add_Click({
        param($sender, $e)
        $sender.Tag.Form.Close()
    })

    $btnPrevPage.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.PageIndex -gt 0) {
            $cObj.State.PageIndex--
            Invoke-X12Cms1500RenderLines -Ctx $cObj
        }
    })

    $btnNextPage.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $cObj.State.PageIndex++
        Invoke-X12Cms1500RenderLines -Ctx $cObj
    })

    $btnAllLines.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $cObj.State.ShowAllLines = -not $cObj.State.ShowAllLines
        Invoke-X12Cms1500RenderLines -Ctx $cObj
    })

    $dgvLines.add_SelectionChanged({
        param($sender, $e)
        $cObj = $sender.Tag
        if ($cObj.State.SuppressLineSelection) { return }
        Invoke-X12Cms1500RenderLineExtras -Ctx $cObj
    })

    $dgvLines.add_CellMouseDown({
        param($sender, $e)
        if ($e.Button -eq [System.Windows.Forms.MouseButtons]::Right -and $e.RowIndex -ge 0 -and $e.ColumnIndex -ge 0) {
            $sender.ClearSelection()
            $sender.Rows[$e.RowIndex].Selected = $true
            $sender.CurrentCell = $sender.Rows[$e.RowIndex].Cells[$e.ColumnIndex]
        }
    })

    $miCopyCell.add_Click({
        param($sender, $e)
        Invoke-X12Cms1500CopyGridCell -Ctx $sender.Tag
    })

    $miCopyRow.add_Click({
        param($sender, $e)
        Invoke-X12Cms1500CopyGridCell -Ctx $sender.Tag -WholeRow
    })

    $cobHeaderBtn.add_Click({
        param($sender, $e)
        Invoke-X12Cms1500ToggleCob -Ctx $sender.Tag
    })

    $radRawClaim.add_CheckedChanged({
        param($sender, $e)
        if (-not $sender.Checked) { return }
        $cObj = $sender.Tag
        $cObj.State.RawMode = 'ClaimOnly'
        Invoke-X12Cms1500RenderRawText -Ctx $cObj
    })

    $radRawFull.add_CheckedChanged({
        param($sender, $e)
        if (-not $sender.Checked) { return }
        $cObj = $sender.Tag
        $cObj.State.RawMode = 'FullContext'
        Invoke-X12Cms1500RenderRawText -Ctx $cObj
    })

    $btnCopyRaw.add_Click({
        param($sender, $e)
        $cObj = $sender.Tag
        $rawTxt = $cObj.RawTextBox.Text
        if ([string]::IsNullOrEmpty($rawTxt)) {
            $rawTxt = Get-Cms1500RawText -ClaimDetail $cObj.State.ClaimDetail -Mode $cObj.State.RawMode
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

    # Initial service lines render & card width sync
    Invoke-X12Cms1500RenderLines -Ctx $ctx
    Invoke-X12Cms1500SyncCardWidths -Ctx $ctx

    return $form
}

function Show-X12Cms1500Form {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ClaimSummary,
        [Parameter(Mandatory)]
        $ClaimDetail,
        [System.Windows.Forms.IWin32Window]$Owner = $null
    )

    $form = New-X12Cms1500Form -ClaimSummary $ClaimSummary -ClaimDetail $ClaimDetail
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
