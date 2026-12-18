#Requires -Version 5.1
<#
.SYNOPSIS
    Two-tier ANSI ASC X12 835 (v5010X221 / 5010X221A1) Electronic Remittance Advice (ERA) parser.
.DESCRIPTION
    Tier 1 (ConvertFrom-X12835Index):
        Fast single-pass streaming scan that indexes every ST/SE check (BPR/TRN/1000A/1000B/PLB)
        and every CLP claim summary with exact math reconciliation and segment slice pointers.
    Tier 2 (ConvertFrom-X12835ClaimDetail, ConvertFrom-X12835CheckDetail):
        Full lossless sparse on-demand extraction of header, payer/payee, claim, service lines,
        adjustments (CAS/CARC), remarks (LQ/MOA/MIA/RARC), and provider-level adjustments (PLB).

    Pure Windows PowerShell 5.1 + built-in .NET Framework 4.x. No Add-Type, no external modules.
#>

Set-StrictMode -Version Latest

#region Internal 835 Sparse & Resilience Helpers

$script:X12835KnownNm1IdQualifiers = [System.Collections.Generic.HashSet[string]]::new(
    [string[]]@('XX', 'MI', 'FI', '34', 'HN', 'II', 'BD', 'MC', 'MR', 'PC', 'PI', 'XV', 'C', 'SV', 'BS', '24', '46', 'AD'),
    [System.StringComparer]::OrdinalIgnoreCase
)

function Set-X12835SparseProp {
    param(
        [Parameter(Mandatory)]
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [Parameter(Mandatory)]
        [string]$Name,
        [AllowNull()]
        $Value
    )
    if ($null -eq $Value) { return }
    if ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value)) { return }
    $Target[$Name] = $Value
}

function Add-X12835ListProp {
    param(
        [Parameter(Mandatory)]
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [Parameter(Mandatory)]
        [string]$Name,
        [AllowNull()]
        $Item
    )
    if (-not $Target.Contains($Name)) {
        $Target[$Name] = [System.Collections.Generic.List[object]]::new()
    }
    $Target[$Name].Add($Item)
}

function Convert-X12835ListsToArrays {
    param(
        [Parameter(Mandatory)]
        [System.Collections.Specialized.OrderedDictionary]$Target
    )
    $keys = @($Target.Keys)
    foreach ($k in $keys) {
        $val = $Target[$k]
        if ($val -is [System.Collections.Generic.List[object]]) {
            $Target[$k] = $val.ToArray()
        }
    }
}

function Parse-X12835Nm1Sparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts,
        [string]$LoopName = '',
        [AllowNull()]
        [System.Collections.Generic.List[string]]$ParseWarnings = $null
    )
    $entCode = (Get-X12Element $Parts 1).Trim()
    $entType = (Get-X12Element $Parts 2).Trim()
    $lastOrg = (Get-X12Element $Parts 3).Trim()
    $first   = (Get-X12Element $Parts 4).Trim()
    $middle  = (Get-X12Element $Parts 5).Trim()
    $prefix  = (Get-X12Element $Parts 6).Trim()
    $nm107   = (Get-X12Element $Parts 7).Trim()
    $nm108   = (Get-X12Element $Parts 8).Trim()
    $nm109   = (Get-X12Element $Parts 9).Trim()
    $nm110   = (Get-X12Element $Parts 10).Trim()

    $suffix  = $nm107
    $idQual  = $nm108
    $effId   = $nm109
    $anomaly = ''

    # Resilience Case 1: Left-shifted NM1 (ID placed in NM108, NM109 blank; optional qualifier in NM107)
    if ([string]::IsNullOrWhiteSpace($nm109) -and -not [string]::IsNullOrWhiteSpace($nm108)) {
        $qualIn07 = (-not [string]::IsNullOrWhiteSpace($nm107)) -and $script:X12835KnownNm1IdQualifiers.Contains($nm107)
        if ($nm108.Length -gt 2 -or $qualIn07) {
            $effId  = $nm108
            if ($qualIn07) {
                $idQual = $nm107
                $suffix = ''
            } else {
                $idQual = ''
            }
            $anomaly = 'ShiftedLeft'
            if ($null -ne $ParseWarnings) {
                $qNote = if ($idQual) { " (qual='$idQual' from NM107)" } else { '' }
                $ParseWarnings.Add("Shifted NM1*$entCode recovered ID '$effId' from NM108$qNote.")
            }
        }
    }
    # Resilience Case 2: Extended NM110 (NM108 blank, NM110 carries per-patient Member ID)
    elseif ([string]::IsNullOrWhiteSpace($nm108) -and -not [string]::IsNullOrWhiteSpace($nm110)) {
        $effId   = $nm110
        $anomaly = 'ExtendedNm110'
        if ($null -ne $ParseWarnings) {
            $ParseWarnings.Add("Extended NM1*$entCode has blank NM108 and NM110='$nm110' (NM109='$nm109'); using NM110 as effective ID.")
        }
    }

    $formatted = Format-X12Name `
        -LastOrOrg  $lastOrg `
        -First      $first `
        -Middle     $middle `
        -Suffix     $suffix `
        -EntityType $entType

    $o = [ordered]@{}
    Set-X12835SparseProp $o 'Loop'          $LoopName
    Set-X12835SparseProp $o 'EntityCode'    $entCode
    Set-X12835SparseProp $o 'EntityType'    $entType
    Set-X12835SparseProp $o 'LastOrOrgName' $lastOrg
    Set-X12835SparseProp $o 'FirstName'     $first
    Set-X12835SparseProp $o 'MiddleName'    $middle
    Set-X12835SparseProp $o 'NamePrefix'    $prefix
    Set-X12835SparseProp $o 'NameSuffix'    $suffix
    Set-X12835SparseProp $o 'IdQualifier'   $idQual
    Set-X12835SparseProp $o 'Id'            $effId
    Set-X12835SparseProp $o 'FormattedName' $formatted

    if ($anomaly -eq 'ShiftedLeft') {
        Set-X12835SparseProp $o 'ParseAnomaly' 'ShiftedLeft'
        Set-X12835SparseProp $o 'RawNm107'     $nm107
        Set-X12835SparseProp $o 'RawNm108'     $nm108
    } elseif ($anomaly -eq 'ExtendedNm110') {
        Set-X12835SparseProp $o 'ParseAnomaly' 'ExtendedNm110'
        Set-X12835SparseProp $o 'RawNm109'     $nm109
        Set-X12835SparseProp $o 'RawNm110'     $nm110
    }

    return $o
}

function Parse-X12835N1Sparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts,
        [string]$LoopName = ''
    )
    $o = [ordered]@{}
    Set-X12835SparseProp $o 'Loop'        $LoopName
    Set-X12835SparseProp $o 'EntityCode'  (Get-X12Element $Parts 1).Trim()
    Set-X12835SparseProp $o 'Name'        (Get-X12Element $Parts 2).Trim()
    Set-X12835SparseProp $o 'IdQualifier' (Get-X12Element $Parts 3).Trim()
    Set-X12835SparseProp $o 'Id'          (Get-X12Element $Parts 4).Trim()
    return $o
}

function Apply-X12835N3Sparse {
    param(
        [AllowNull()]
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    if ($null -eq $Target) { return }
    Set-X12835SparseProp $Target 'Address1' (Get-X12Element $Parts 1).Trim()
    Set-X12835SparseProp $Target 'Address2' (Get-X12Element $Parts 2).Trim()
}

function Apply-X12835N4Sparse {
    param(
        [AllowNull()]
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    if ($null -eq $Target) { return }
    Set-X12835SparseProp $Target 'City'               (Get-X12Element $Parts 1).Trim()
    Set-X12835SparseProp $Target 'State'              (Get-X12Element $Parts 2).Trim()
    Set-X12835SparseProp $Target 'Zip'                (Get-X12Element $Parts 3).Trim()
    Set-X12835SparseProp $Target 'CountryCode'        (Get-X12Element $Parts 4).Trim()
    Set-X12835SparseProp $Target 'CountrySubdivision' (Get-X12Element $Parts 7).Trim()
}

function Parse-X12835PerSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $fn = (Get-X12Element $Parts 1).Trim()
    $o = [ordered]@{}
    Set-X12835SparseProp $o 'ContactFunction'      $fn
    Set-X12835SparseProp $o 'ContactFunctionLabel' (Get-X12PerFunctionLabel $fn)
    Set-X12835SparseProp $o 'ContactName'          (Get-X12Element $Parts 2).Trim()

    $comms = [System.Collections.Generic.List[object]]::new()
    foreach ($pair in @(@(3,4), @(5,6), @(7,8))) {
        $q = (Get-X12Element $Parts $pair[0]).Trim()
        $v = (Get-X12Element $Parts $pair[1]).Trim()
        if ($q -or $v) {
            $comms.Add([ordered]@{
                Qualifier = $q
                Label     = (Get-X12PerCommLabel $q)
                Number    = $v
            })
        }
    }
    if ($comms.Count -gt 0) {
        $o['Communications'] = $comms.ToArray()
    }
    return $o
}

function Parse-X12835RefSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $v = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $o = [ordered]@{
        Qualifier = $q
        Label     = $(if ($script:X12RefQualifierMap.ContainsKey($q)) { $script:X12RefQualifierMap[$q] } else { $q })
        Value     = $v
    }
    if ($plen -gt 3 -and $Parts[3].Length -gt 0) {
        $d = $Parts[3].Trim()
        if ($d.Length -gt 0) { $o['Description'] = $d }
    }
    return $o
}

function Parse-X12835DtmSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $v = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $fmt = if ($v.Length -eq 8) { "$($v.Substring(4,2))/$($v.Substring(6,2))/$($v.Substring(0,4))" } else { $v }
    $iso = if ($v.Length -eq 8) { "$($v.Substring(0,4))-$($v.Substring(4,2))-$($v.Substring(6,2))" } else { $v }
    return [ordered]@{
        Qualifier = $q
        Label     = $(if ($script:X12DtpQualifierMap.ContainsKey($q)) { $script:X12DtpQualifierMap[$q] } else { $q })
        RawValue  = $v
        Formatted = $fmt
        IsoDate   = $iso
    }
}

function Parse-X12835AmtSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $v = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $amt = [decimal]0
    if ($v.Length -gt 0) { [void][decimal]::TryParse($v, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$amt) }
    return [ordered]@{
        Qualifier = $q
        Label     = $(if ($script:X12AmtQualifierMap.ContainsKey($q)) { $script:X12AmtQualifierMap[$q] } else { $q })
        Amount    = $amt
        RawAmount = $v
    }
}

function Parse-X12835QtySparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $v = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $qty = [decimal]0
    if ($v.Length -gt 0) { [void][decimal]::TryParse($v, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$qty) }
    return [ordered]@{
        Qualifier   = $q
        Label       = $(if ($script:X12QtyQualifierMap.ContainsKey($q)) { $script:X12QtyQualifierMap[$q] } else { $q })
        Quantity    = $qty
        RawQuantity = $v
    }
}

function Parse-X12835CasSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $grp = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $grpLabel = if ($script:X12CasGroupMap.ContainsKey($grp)) { $script:X12CasGroupMap[$grp] } else { $grp }
    $invC = [System.Globalization.CultureInfo]::InvariantCulture
    $nSty = [System.Globalization.NumberStyles]::Float
    $carcMap = $script:X12CarcMap
    $items = [System.Collections.Generic.List[object]]::new()

    # Up to 6 (Reason, Amount, Quantity) triplets: (2,3,4), (5,6,7), (8,9,10), (11,12,13), (14,15,16), (17,18,19)
    for ($idx = 2; $idx -lt $plen; $idx += 3) {
        $reason = $Parts[$idx].Trim()
        $amtRaw = if (($idx + 1) -lt $plen) { $Parts[$idx + 1].Trim() } else { '' }
        $qtyRaw = if (($idx + 2) -lt $plen) { $Parts[$idx + 2].Trim() } else { '' }
        if ($reason.Length -eq 0 -and $amtRaw.Length -eq 0) { continue }

        $desc = if ($carcMap.ContainsKey($reason)) { $carcMap[$reason] } else { '' }
        $amt  = [decimal]0
        if ($amtRaw.Length -gt 0) { [void][decimal]::TryParse($amtRaw, $nSty, $invC, [ref]$amt) }
        $adj = [ordered]@{
            GroupCode   = $grp
            GroupLabel  = $grpLabel
            ReasonCode  = $reason
            Description = $desc
            Amount      = $amt
        }
        if ($qtyRaw.Length -gt 0) { $adj['Quantity'] = $qtyRaw }
        $items.Add($adj)
    }
    return $items.ToArray()
}

function Parse-X12835PlbSparse {
    param(
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Parts,
        [Parameter(Mandatory)]
        [char]$ComponentSeparator
    )
    $plen    = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $provId  = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $fiscRaw = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $fiscFmt = if ($fiscRaw.Length -eq 8) { "$($fiscRaw.Substring(4,2))/$($fiscRaw.Substring(6,2))/$($fiscRaw.Substring(0,4))" } else { $fiscRaw }

    $invCulture = [System.Globalization.CultureInfo]::InvariantCulture
    $numStyle   = [System.Globalization.NumberStyles]::Float
    $plbMap     = $script:X12PlbReasonMap
    $items      = [System.Collections.Generic.List[object]]::new()

    # Up to 6 (Reason:RefId, Amount) pairs at indices (3,4), (5,6), (7,8), (9,10), (11,12), (13,14)
    for ($idx = 3; $idx -lt $plen; $idx += 2) {
        $compRaw = $Parts[$idx].Trim()
        $amtRaw  = if (($idx + 1) -lt $plen) { $Parts[$idx + 1].Trim() } else { '' }
        if ($compRaw.Length -eq 0 -and $amtRaw.Length -eq 0) { continue }

        $sepIdx = $compRaw.IndexOf($ComponentSeparator)
        $reason = ''
        $refId  = ''
        if ($sepIdx -ge 0) {
            $reason = $compRaw.Substring(0, $sepIdx).Trim()
            $refId  = $compRaw.Substring($sepIdx + 1).Trim()
        } else {
            $reason = $compRaw
        }

        $pAmt = [decimal]0
        if ($amtRaw.Length -gt 0) { [void][decimal]::TryParse($amtRaw, $numStyle, $invCulture, [ref]$pAmt) }
        $rLbl = if ($plbMap.ContainsKey($reason)) { $plbMap[$reason] } else { $reason }

        $items.Add([ordered]@{
            ProviderId          = $provId
            FiscalPeriodDateRaw = $fiscRaw
            FiscalPeriodDate    = $fiscFmt
            ReasonCode          = $reason
            ReasonLabel         = $rLbl
            ReferenceId         = $refId
            Amount              = $pAmt
            RawIdentifier       = $compRaw
        })
    }
    return $items.ToArray()
}

function Parse-X12835SvcComposite {
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Composite,
        [Parameter(Mandatory)]
        [char]$ComponentSeparator
    )
    if ([string]::IsNullOrWhiteSpace($Composite)) {
        return [ordered]@{
            Qualifier   = ''
            Code        = ''
            Modifiers   = @()
            Description = ''
        }
    }
    $sub  = $Composite.Split($ComponentSeparator)
    $slen = $sub.Length
    $qual = if ($slen -gt 0) { $sub[0].Trim() } else { '' }
    $code = if ($slen -gt 1) { $sub[1].Trim() } else { '' }
    $mods = [System.Collections.Generic.List[string]]::new()
    $mLim = [Math]::Min(5, $slen - 1)
    for ($m = 2; $m -le $mLim; $m++) {
        $mv = $sub[$m].Trim()
        if ($mv.Length -gt 0) { $mods.Add($mv) }
    }
    $desc = if ($slen -gt 6) { $sub[6].Trim() } else { '' }
    return [ordered]@{
        Qualifier   = $qual
        Code        = $code
        Modifiers   = $mods.ToArray()
        Description = $desc
    }
}

function Parse-X12835HeaderAndPlbSlice {
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters,
        [int]$IsaSegIdx = -1,
        [int]$GsSegIdx = -1,
        [int]$HeaderStartSeg = -1,
        [int]$HeaderEndSeg = -1,
        [int]$PlbStartSeg = -1,
        [int]$PlbEndSeg = -1
    )
    $es = $Delimiters.ElementSeparator[0]
    $cs = $Delimiters.ComponentSeparator[0]

    $envelope      = [ordered]@{}
    $paymentHeader = [ordered]@{}
    $payer         = [ordered]@{}
    $payee         = [ordered]@{}
    $plbList       = [System.Collections.Generic.List[object]]::new()
    $rawHeaderSegs = [System.Collections.Generic.List[string]]::new()
    $rawPlbSegs    = [System.Collections.Generic.List[string]]::new()

    if ($IsaSegIdx -ge 0 -and $IsaSegIdx -lt $Segments.Length) {
        $seg = $Segments[$IsaSegIdx]
        $p = $seg.Split($es)
        if ($p[0] -eq 'ISA') {
            Set-X12835SparseProp $envelope 'SenderQualifier'      (Get-X12Element $p 5).Trim()
            Set-X12835SparseProp $envelope 'SenderId'             (Get-X12Element $p 6).Trim()
            Set-X12835SparseProp $envelope 'ReceiverQualifier'    (Get-X12Element $p 7).Trim()
            Set-X12835SparseProp $envelope 'ReceiverId'           (Get-X12Element $p 8).Trim()
            Set-X12835SparseProp $envelope 'InterchangeDate'      (ConvertFrom-X12Date (Get-X12Element $p 9))
            Set-X12835SparseProp $envelope 'InterchangeTime'      (Get-X12Element $p 10).Trim()
            Set-X12835SparseProp $envelope 'InterchangeVersion'   (Get-X12Element $p 12).Trim()
            Set-X12835SparseProp $envelope 'InterchangeControlNo' (Get-X12Element $p 13).Trim()
            Set-X12835SparseProp $envelope 'UsageIndicator'       (Get-X12Element $p 15).Trim()
        }
    }

    if ($GsSegIdx -ge 0 -and $GsSegIdx -lt $Segments.Length) {
        $seg = $Segments[$GsSegIdx]
        $p = $seg.Split($es)
        if ($p[0] -eq 'GS') {
            Set-X12835SparseProp $envelope 'AppSenderCode'   (Get-X12Element $p 2).Trim()
            Set-X12835SparseProp $envelope 'AppReceiverCode' (Get-X12Element $p 3).Trim()
            Set-X12835SparseProp $envelope 'GroupDate'       (ConvertFrom-X12Date (Get-X12Element $p 4))
            Set-X12835SparseProp $envelope 'GroupTime'       (Get-X12Element $p 5).Trim()
            Set-X12835SparseProp $envelope 'GroupControlNo'  (Get-X12Element $p 6).Trim()
            Set-X12835SparseProp $envelope 'VersionCode'     (Get-X12Element $p 8).Trim()
        }
    }

    $loop = 'HEADER'
    $activeOrg = $null

    if ($HeaderStartSeg -ge 0 -and $HeaderEndSeg -ge $HeaderStartSeg) {
        $hEnd = [Math]::Min($HeaderEndSeg, $Segments.Length - 1)
        for ($k = $HeaderStartSeg; $k -le $hEnd; $k++) {
            $seg = $Segments[$k]
            $rawHeaderSegs.Add($seg)
            $sepPos = $seg.IndexOf($es)
            if ($sepPos -lt 1) { continue }
            $tag = $seg.Substring(0, $sepPos)
            $p   = $seg.Split($es)

            switch ($tag) {
                'ST' {
                    Set-X12835SparseProp $envelope 'TransactionSetCode'   (Get-X12Element $p 1).Trim()
                    Set-X12835SparseProp $envelope 'TransactionControlNo' (Get-X12Element $p 2).Trim()
                    Set-X12835SparseProp $envelope 'ImplementationRef'    (Get-X12Element $p 3).Trim()
                }
                'BPR' {
                    $hCode = (Get-X12Element $p 1).Trim()
                    $mCode = (Get-X12Element $p 4).Trim()
                    $pDateRaw = (Get-X12Element $p 16).Trim()
                    $bpr = [ordered]@{
                        HandlingCode          = $hCode
                        HandlingLabel         = (Get-X12BprHandlingLabel $hCode)
                        CheckAmount           = (ConvertFrom-X12Decimal (Get-X12Element $p 2))
                        CreditDebit           = (Get-X12Element $p 3).Trim()
                        PaymentMethod         = $mCode
                        PaymentMethodLabel    = (Get-X12BprPaymentMethodLabel $mCode)
                    }
                    Set-X12835SparseProp $bpr 'PaymentFormat'             (Get-X12Element $p 5).Trim()
                    Set-X12835SparseProp $bpr 'SenderDfiIdQualifier'      (Get-X12Element $p 6).Trim()
                    Set-X12835SparseProp $bpr 'SenderDfiId'               (Get-X12Element $p 7).Trim()
                    Set-X12835SparseProp $bpr 'SenderAccountQualifier'    (Get-X12Element $p 8).Trim()
                    Set-X12835SparseProp $bpr 'SenderAccountNumber'       (Get-X12Element $p 9).Trim()
                    Set-X12835SparseProp $bpr 'OriginatingCompanyId'      (Get-X12Element $p 10).Trim()
                    Set-X12835SparseProp $bpr 'OriginatingCompanySupp'    (Get-X12Element $p 11).Trim()
                    Set-X12835SparseProp $bpr 'ReceiverDfiIdQualifier'    (Get-X12Element $p 12).Trim()
                    Set-X12835SparseProp $bpr 'ReceiverDfiId'             (Get-X12Element $p 13).Trim()
                    Set-X12835SparseProp $bpr 'ReceiverAccountQualifier'  (Get-X12Element $p 14).Trim()
                    Set-X12835SparseProp $bpr 'ReceiverAccountNumber'     (Get-X12Element $p 15).Trim()
                    Set-X12835SparseProp $bpr 'PaymentDateRaw'            $pDateRaw
                    Set-X12835SparseProp $bpr 'PaymentDate'               (ConvertFrom-X12Date -Value $pDateRaw)
                    Set-X12835SparseProp $bpr 'PaymentDateIso'            (ConvertTo-X12IsoDate -Value $pDateRaw)
                    $paymentHeader['BPR'] = $bpr
                }
                'TRN' {
                    $trn = [ordered]@{}
                    Set-X12835SparseProp $trn 'TraceTypeCode'             (Get-X12Element $p 1).Trim()
                    Set-X12835SparseProp $trn 'TraceNumber'               (Get-X12Element $p 2).Trim()
                    Set-X12835SparseProp $trn 'OriginatingCompanyId'      (Get-X12Element $p 3).Trim()
                    Set-X12835SparseProp $trn 'OriginatingCompanySupp'    (Get-X12Element $p 4).Trim()
                    $paymentHeader['TRN'] = $trn
                }
                'CUR' {
                    $cur = [ordered]@{}
                    Set-X12835SparseProp $cur 'EntityCode'   (Get-X12Element $p 1).Trim()
                    Set-X12835SparseProp $cur 'CurrencyCode' (Get-X12Element $p 2).Trim()
                    Set-X12835SparseProp $cur 'ExchangeRate' (Get-X12Element $p 3).Trim()
                    $paymentHeader['CUR'] = $cur
                }
                'DTM' {
                    $dtm = Parse-X12835DtmSparse -Parts $p
                    Add-X12835ListProp $paymentHeader 'Dates' $dtm
                    if ($dtm['Qualifier'] -eq '405') {
                        Set-X12835SparseProp $paymentHeader 'ProductionDate' $dtm['Formatted']
                    }
                }
                'N1' {
                    $ec = (Get-X12Element $p 1).Trim()
                    if ($ec -eq 'PR') {
                        $loop = '1000A'
                        $payer = Parse-X12835N1Sparse -Parts $p -LoopName '1000A'
                        $activeOrg = $payer
                    } elseif ($ec -eq 'PE') {
                        $loop = '1000B'
                        $payee = Parse-X12835N1Sparse -Parts $p -LoopName '1000B'
                        $activeOrg = $payee
                    }
                }
                'N3' {
                    Apply-X12835N3Sparse -Target $activeOrg -Parts $p
                }
                'N4' {
                    Apply-X12835N4Sparse -Target $activeOrg -Parts $p
                }
                'REF' {
                    $refObj = Parse-X12835RefSparse -Parts $p
                    if ($loop -eq '1000A') {
                        Add-X12835ListProp $payer 'References' $refObj
                    } elseif ($loop -eq '1000B') {
                        Add-X12835ListProp $payee 'References' $refObj
                    } else {
                        Add-X12835ListProp $paymentHeader 'References' $refObj
                    }
                }
                'PER' {
                    $perObj = Parse-X12835PerSparse -Parts $p
                    if ($loop -eq '1000A') {
                        Add-X12835ListProp $payer 'Contacts' $perObj
                    } elseif ($loop -eq '1000B') {
                        Add-X12835ListProp $payee 'Contacts' $perObj
                    }
                }
                'RDM' {
                    $rdm = [ordered]@{}
                    Set-X12835SparseProp $rdm 'ReportTransmissionCode' (Get-X12Element $p 1).Trim()
                    Set-X12835SparseProp $rdm 'Name'                   (Get-X12Element $p 2).Trim()
                    Set-X12835SparseProp $rdm 'CommunicationNumber'    (Get-X12Element $p 3).Trim()
                    if ($loop -eq '1000B') {
                        $payee['RDM'] = $rdm
                    } else {
                        $paymentHeader['RDM'] = $rdm
                    }
                }
            }
        }
    }

    if ($PlbStartSeg -ge 0 -and $PlbEndSeg -ge $PlbStartSeg) {
        $pEnd = [Math]::Min($PlbEndSeg, $Segments.Length - 1)
        for ($k = $PlbStartSeg; $k -le $pEnd; $k++) {
            $seg = $Segments[$k]
            $sepPos = $seg.IndexOf($es)
            if ($sepPos -lt 1) { continue }
            $tag = $seg.Substring(0, $sepPos)
            if ($tag -ne 'PLB') { continue }
            $rawPlbSegs.Add($seg)
            $p = $seg.Split($es)
            $items = @(Parse-X12835PlbSparse -Parts $p -ComponentSeparator $cs)
            foreach ($it in $items) {
                $plbList.Add($it)
            }
        }
    }

    Convert-X12835ListsToArrays -Target $paymentHeader
    Convert-X12835ListsToArrays -Target $payer
    Convert-X12835ListsToArrays -Target $payee

    return [PSCustomObject]@{
        Envelope          = $envelope
        PaymentHeader     = $paymentHeader
        Payer             = $payer
        Payee             = $payee
        PlbAdjustments    = $plbList.ToArray()
        RawHeaderSegments = $rawHeaderSegs.ToArray()
        RawPlbSegments    = $rawPlbSegs.ToArray()
    }
}

#endregion

#region Tier 1: Fast Streaming 835 Indexer

function ConvertFrom-X12835Index {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$X12File
    )

    $segments = $X12File.Segments
    $delims   = $X12File.Delimiters
    $es       = $delims.ElementSeparator[0]
    $cs       = $delims.ComponentSeparator[0]

    $typeInfo = Get-X12FileTypeInfo -Segments $segments -Delimiters $delims
    $envCheck = Test-X12Envelope    -Segments $segments -Delimiters $delims

    $fileId = if ($X12File.FileHash.Length -ge 16) { $X12File.FileHash.Substring(0, 16) } else { $X12File.FileHash }

    $checks   = [System.Collections.Generic.List[object]]::new()
    $claims   = [System.Collections.Generic.List[object]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    if ($typeInfo.FileType -ne '835') {
        $warnings.Add("Expected 835 file, detected '$($typeInfo.FileType)' (Guide: '$($typeInfo.ImplementationGuide)').")
    }
    if (-not $envCheck.IsValid) {
        foreach ($err in $envCheck.Errors) {
            $warnings.Add("Envelope: $err")
        }
    }

    # Fast culture-invariant decimal & lookup refs (avoids per-segment CmdletBinding overhead)
    $invCulture    = [System.Globalization.CultureInfo]::InvariantCulture
    $numStyle      = [System.Globalization.NumberStyles]::Float
    $clpStatusMap  = $script:X12ClpStatusMap
    $bprHandMap    = $script:X12BprHandlingMap
    $bprMethMap    = $script:X12BprPaymentMethodMap
    $freqMap       = $script:X12FrequencyCodeMap
    $rarcMap       = $script:X12RarcMap

    $isaControlNo  = ''
    $isaDate       = ''
    $isaSenderId   = ''
    $isaReceiverId = ''

    # File-level rollups & anomaly counters
    $script:X835State = [PSCustomObject]@{
        ActiveCheck       = $null
        ActiveClaim       = $null
        CheckCounter      = 0
        ClaimCounter      = 0
        TotalLines        = 0
        TotalCharges      = [decimal]0
        TotalPaid         = [decimal]0
        TotalPatientResp  = [decimal]0
        TotalPlb          = [decimal]0
        TotalCheckAmount  = [decimal]0
        ShiftedNm1Count   = 0
        ShiftedNm1First   = -1
        ExtendedNm1Count  = 0
        ExtendedNm1First  = -1
        Checks            = $checks
        Claims            = $claims
    }

    function Finalize-Active835Claim {
        param([int]$EndSegIndex)
        $c = $script:X835State.ActiveClaim
        if ($null -eq $c) { return }

        $c.EndSegIndex = $EndSegIndex

        # Fast .NET Array.Sort for DOS range (no PowerShell Sort-Object pipeline)
        if ($c._LineDosIso.Count -gt 0) {
            [string[]]$dosArray = $c._LineDosIso.ToArray()
        } else {
            [string[]]$dosArray = $c._ClaimDosIso.ToArray()
        }
        if ($dosArray.Length -gt 0) {
            if ($dosArray.Length -gt 1) {
                [System.Array]::Sort([System.Array]$dosArray, [System.StringComparer]::Ordinal)
            }
            $firstIso = $dosArray[0]
            $lastIso  = $dosArray[$dosArray.Length - 1]
            $c.EarliestDosIso = $firstIso
            $c.EarliestDos    = if ($firstIso.Length -eq 10) { "$($firstIso.Substring(5,2))/$($firstIso.Substring(8,2))/$($firstIso.Substring(0,4))" } else { $firstIso }
            $c.LatestDos      = if ($lastIso.Length -eq 10)  { "$($lastIso.Substring(5,2))/$($lastIso.Substring(8,2))/$($lastIso.Substring(0,4))" } else { $lastIso }
        }

        $c.LineDosList      = $c._LineDosDisplay.ToArray()
        $c.ProcedureCodes   = $c._Procedures.ToArray()
        $c.ServiceLineCount = $c._LineCount
        $c.CarcCodes        = $c._CarcList.ToArray()
        $c.RarcCodes        = $c._RarcList.ToArray()

        if ($c._RarcList.Count -gt 0) {
            $c.HasRemarks = $true
            $remParts = [System.Collections.Generic.List[string]]::new()
            foreach ($rc in $c._RarcList) {
                $rDesc = if ($rarcMap.ContainsKey($rc)) { $rarcMap[$rc] } else { '' }
                if ($rDesc) { $remParts.Add("$rc`: $rDesc") } else { $remParts.Add($rc) }
            }
            $joined = ($remParts.ToArray()) -join ' | '
            $c.RemarksPreview = if ($joined.Length -gt 120) { $joined.Substring(0, 120) + '...' } else { $joined }
        }

        if ($c.MemberName.Length -eq 0 -and $c.PatientName.Length -gt 0) {
            $c.MemberName = $c.PatientName
        }

        # Claim balance reconciliation: CLP03 - CLP04 - Sum(CAS)
        $claimDiff = $c.TotalCharge - $c.TotalPaid - $c.TotalAdjustments
        $c.ClaimBalanceDiff = [Math]::Round($claimDiff, 2)
        $c.IsBalanced       = ([Math]::Abs($claimDiff) -le [decimal]0.005)

        $allowedVal = if ($c.HasExplicitAllowed) { $c._AllowedSum } else { $null }

        $summary = [PSCustomObject]@{
            FileId                  = $c.FileId
            FileName                = $c.FileName
            FileType                = '835'
            TransactionControlNo    = $c.TransactionControlNo
            ClaimIndex              = $c.ClaimIndex
            Invoice                 = $c.Invoice
            TotalCharge             = $c.TotalCharge
            PlaceOfService          = $c.PlaceOfService
            FrequencyCode           = $c.FrequencyCode
            FrequencyLabel          = $c.FrequencyLabel
            ICN                     = $c.ICN
            DisplayICN              = $c.DisplayICN
            PatientName             = $c.PatientName
            MemberName              = $c.MemberName
            MemberId                = $c.MemberId
            PayerName               = $c.PayerName
            PayerId                 = $c.PayerId
            ClaimFilingIndicator    = $c.ClaimFilingIndicator
            BillingProviderName     = $c.BillingProviderName
            BillingProviderNpi      = $c.BillingProviderNpi
            BillingProviderTaxId    = $c.BillingProviderTaxId
            RenderingProviderName   = $c.RenderingProviderName
            ServiceLineCount        = $c.ServiceLineCount
            EarliestDos             = $c.EarliestDos
            EarliestDosIso          = $c.EarliestDosIso
            LatestDos               = $c.LatestDos
            LineDosList             = $c.LineDosList
            ProcedureCodes          = $c.ProcedureCodes
            HasCob                  = $c.HasCob
            HasRemarks              = $c.HasRemarks
            RemarksPreview          = $c.RemarksPreview
            CheckIndex              = $c.CheckIndex
            TraceNumber             = $c.TraceNumber
            PaymentDate             = $c.PaymentDate
            PaymentDateIso          = $c.PaymentDateIso
            PaymentMethod           = $c.PaymentMethod
            CheckAmount             = $c.CheckAmount
            ClaimStatusCode         = $c.ClaimStatusCode
            ClaimStatusLabel        = $c.ClaimStatusLabel
            TotalPaid               = $c.TotalPaid
            PatientResponsibility   = $c.PatientResponsibility
            TotalAdjustments        = $c.TotalAdjustments
            AdjCO                   = $c.AdjCO
            AdjPR                   = $c.AdjPR
            AdjOA                   = $c.AdjOA
            AdjPI                   = $c.AdjPI
            AdjCR                   = $c.AdjCR
            AllowedAmount           = $allowedVal
            HasExplicitAllowed      = $c.HasExplicitAllowed
            InterestAmount          = $c.InterestAmount
            IsReversal              = $c.IsReversal
            IsDenied                = $c.IsDenied
            IsZeroPay               = $c.IsZeroPay
            IsCrossover             = $c.IsCrossover
            CheckHasPlb             = $false
            HasLinkedPlb            = $false
            ClaimBalanceDiff        = $c.ClaimBalanceDiff
            IsBalanced              = $c.IsBalanced
            CarcCodes               = $c.CarcCodes
            RarcCodes               = $c.RarcCodes
            IsaSegIdx               = $c.IsaSegIdx
            GsSegIdx                = $c.GsSegIdx
            HeaderStartSeg          = $c.HeaderStartSeg
            HeaderEndSeg            = $c.HeaderEndSeg
            LxSegIdx                = $c.LxSegIdx
            StartSegIndex           = $c.StartSegIndex
            EndSegIndex             = $c.EndSegIndex
            PlbStartSeg             = -1
            PlbEndSeg               = -1
        }

        $script:X835State.Claims.Add($summary)
        if ($null -ne $script:X835State.ActiveCheck) {
            $script:X835State.ActiveCheck._CheckClaims.Add($summary)
            $script:X835State.ActiveCheck.SumClaimAdj += $c.TotalAdjustments
            if ($c._ClaimRefs.Count -gt 0) {
                $script:X835State.ActiveCheck._ClaimRefsByIdx[$c.ClaimIndex] = $c._ClaimRefs.ToArray()
            }
        }
        $script:X835State.ActiveClaim = $null
    }

    function Finalize-Active835Check {
        param([int]$SeSegIndex)
        $chk = $script:X835State.ActiveCheck
        if ($null -eq $chk) { return }

        Finalize-Active835Claim -EndSegIndex ($SeSegIndex - 1)

        if ($chk.HeaderEndSeg -lt $chk.HeaderStartSeg) {
            $chk.HeaderEndSeg = [Math]::Max($chk.HeaderStartSeg, $SeSegIndex - 1)
        }
        $chk.SeSegIdx = $SeSegIndex

        $hasPlb = ($chk.PlbItemCount -gt 0)
        $balDiff = $chk.SumClaimPaid - $chk.SumPlb - $chk.CheckAmount
        $chk.CheckBalanceDiff = [Math]::Round($balDiff, 2)
        $chk.IsBalanced       = ([Math]::Abs($balDiff) -le [decimal]0.005)

        $plbSummary = ''
        if ($chk._PlbReasonCounts.Count -gt 0) {
            $pairs = [System.Collections.Generic.List[string]]::new()
            $sortedKeys = @($chk._PlbReasonCounts.Keys)
            if ($sortedKeys.Length -gt 1) { [System.Array]::Sort([System.Array]$sortedKeys, [System.StringComparer]::Ordinal) }
            foreach ($rk in $sortedKeys) {
                $pairs.Add("$rk($($chk._PlbReasonCounts[$rk]))")
            }
            $plbSummary = ($pairs.ToArray()) -join ', '
        }

        # Backfill check-level PLB pointers & enhanced linked PLB flags (matching Invoice, ICN, or claim REF)
        [string[]]$plbRefArray = if ($hasPlb) { $chk._PlbRefList.ToArray() } else { [string[]]@() }
        $comp = [System.StringComparison]::OrdinalIgnoreCase
        foreach ($clm in $chk._CheckClaims) {
            $clm.CheckHasPlb  = $hasPlb
            $clm.PlbStartSeg  = $chk.PlbStartSeg
            $clm.PlbEndSeg    = $chk.PlbEndSeg
            $clm.HeaderEndSeg = $chk.HeaderEndSeg
            if ($hasPlb) {
                $linked = $false
                $inv = if ($clm.Invoice) { $clm.Invoice.Trim() } else { '' }
                $icn = if ($clm.ICN) { $clm.ICN.Trim() } else { '' }
                if ($inv -and $chk._PlbRefSet.Contains($inv)) {
                    $linked = $true
                } elseif ($icn -and $chk._PlbRefSet.Contains($icn)) {
                    $linked = $true
                } else {
                    # Check claim-level REF values against PLB RefSet
                    if ($chk._ClaimRefsByIdx.ContainsKey($clm.ClaimIndex)) {
                        foreach ($rv in $chk._ClaimRefsByIdx[$clm.ClaimIndex]) {
                            if ($chk._PlbRefSet.Contains($rv)) { $linked = $true; break }
                        }
                    }
                    # Fallback: check embedded token match (e.g. payer prefixed/suffixed invoice or ICN inside PLBxx-2)
                    if (-not $linked -and $plbRefArray.Length -gt 0 -and ($inv.Length -ge 5 -or $icn.Length -ge 5)) {
                        foreach ($pr in $plbRefArray) {
                            if (($inv.Length -ge 5 -and $pr.IndexOf($inv, $comp) -ge 0) -or
                                ($icn.Length -ge 5 -and $pr.IndexOf($icn, $comp) -ge 0)) {
                                $linked = $true
                                break
                            }
                        }
                    }
                }
                if ($linked) { $clm.HasLinkedPlb = $true }
            }
        }

        $checkSummary = [PSCustomObject]@{
            FileId               = $chk.FileId
            FileName             = $chk.FileName
            CheckIndex           = $chk.CheckIndex
            TransactionControlNo = $chk.TransactionControlNo
            HandlingCode         = $chk.HandlingCode
            HandlingLabel        = $chk.HandlingLabel
            CheckAmount          = $chk.CheckAmount
            CreditDebit          = $chk.CreditDebit
            PaymentMethod        = $chk.PaymentMethod
            PaymentMethodLabel   = $chk.PaymentMethodLabel
            PaymentFormat        = $chk.PaymentFormat
            PaymentDate          = $chk.PaymentDate
            PaymentDateIso       = $chk.PaymentDateIso
            ProductionDate       = $chk.ProductionDate
            TraceNumber          = $chk.TraceNumber
            OriginatingCompanyId = $chk.OriginatingCompanyId
            PayerName            = $chk.PayerName
            PayerId              = $chk.PayerId
            PayeeName            = $chk.PayeeName
            PayeeNpi             = $chk.PayeeNpi
            PayeeTaxId           = $chk.PayeeTaxId
            ClaimCount           = $chk.ClaimCount
            ServiceLineCount     = $chk.ServiceLineCount
            SumClaimCharges      = $chk.SumClaimCharges
            SumClaimPaid         = $chk.SumClaimPaid
            SumPatientResp       = $chk.SumPatientResp
            SumClaimAdj          = $chk.SumClaimAdj
            PlbSegmentCount      = $chk.PlbSegmentCount
            PlbItemCount         = $chk.PlbItemCount
            SumPlb               = $chk.SumPlb
            CheckBalanceDiff     = $chk.CheckBalanceDiff
            IsBalanced           = $chk.IsBalanced
            PlbReasonSummary     = $plbSummary
            HasPlb               = $hasPlb
            HasReversals         = $chk.HasReversals
            IsaSegIdx            = $chk.IsaSegIdx
            GsSegIdx             = $chk.GsSegIdx
            StSegIdx             = $chk.StSegIdx
            SeSegIdx             = $chk.SeSegIdx
            HeaderStartSeg       = $chk.HeaderStartSeg
            HeaderEndSeg         = $chk.HeaderEndSeg
            PlbStartSeg          = $chk.PlbStartSeg
            PlbEndSeg            = $chk.PlbEndSeg
        }

        $script:X835State.TotalCheckAmount += $chk.CheckAmount
        $script:X835State.TotalPlb         += $chk.SumPlb
        $script:X835State.Checks.Add($checkSummary)
        $script:X835State.ActiveCheck = $null
    }

    $loop      = 'INIT'
    $isaSegIdx = 0
    $gsSegIdx  = -1
    $lxSegIdx  = -1
    $segCount  = $segments.Length

    for ($i = 0; $i -lt $segCount; $i++) {
        $seg = $segments[$i]
        $sepPos = $seg.IndexOf($es)
        if ($sepPos -lt 1) { continue }
        $tag = $seg.Substring(0, $sepPos)

        switch ($tag) {
            'ISA' {
                Finalize-Active835Check -SeSegIndex ($i - 1)
                $isaSegIdx = $i
                $loop = 'ISA'
                if ([string]::IsNullOrEmpty($isaControlNo)) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    if ($pl -gt 6)  { $isaSenderId   = $p[6].Trim() }
                    if ($pl -gt 8)  { $isaReceiverId = $p[8].Trim() }
                    if ($pl -gt 9) {
                        $d6 = $p[9].Trim()
                        $isaDate = if ($d6.Length -eq 6) { "$($d6.Substring(2,2))/$($d6.Substring(4,2))/20$($d6.Substring(0,2))" } else { $d6 }
                    }
                    if ($pl -gt 13) { $isaControlNo = $p[13].Trim() }
                }
            }
            'GS' {
                Finalize-Active835Check -SeSegIndex ($i - 1)
                $gsSegIdx = $i
                $loop = 'GS'
            }
            'ST' {
                Finalize-Active835Check -SeSegIndex ($i - 1)
                $p = $seg.Split($es)
                $script:X835State.CheckCounter++
                $lxSegIdx = -1
                $loop = 'HEADER'

                $script:X835State.ActiveCheck = [PSCustomObject]@{
                    FileId               = $fileId
                    FileName             = $X12File.FileName
                    CheckIndex           = $script:X835State.CheckCounter
                    TransactionControlNo = if ($p.Length -gt 2) { $p[2].Trim() } else { '' }
                    HandlingCode         = ''
                    HandlingLabel        = ''
                    CheckAmount          = [decimal]0
                    CreditDebit          = ''
                    PaymentMethod        = ''
                    PaymentMethodLabel   = ''
                    PaymentFormat        = ''
                    PaymentDate          = ''
                    PaymentDateIso       = ''
                    ProductionDate       = ''
                    TraceNumber          = ''
                    OriginatingCompanyId = ''
                    PayerName            = ''
                    PayerId              = ''
                    PayeeName            = ''
                    PayeeNpi             = ''
                    PayeeTaxId           = ''
                    ClaimCount           = 0
                    ServiceLineCount     = 0
                    SumClaimCharges      = [decimal]0
                    SumClaimPaid         = [decimal]0
                    SumPatientResp       = [decimal]0
                    SumClaimAdj          = [decimal]0
                    PlbSegmentCount      = 0
                    PlbItemCount         = 0
                    SumPlb               = [decimal]0
                    CheckBalanceDiff     = [decimal]0
                    IsBalanced           = $true
                    HasReversals         = $false
                    IsaSegIdx            = $isaSegIdx
                    GsSegIdx             = $gsSegIdx
                    StSegIdx             = $i
                    SeSegIdx             = -1
                    HeaderStartSeg       = $i
                    HeaderEndSeg         = -1
                    PlbStartSeg          = -1
                    PlbEndSeg            = -1
                    _CheckClaims         = [System.Collections.Generic.List[object]]::new()
                    _PlbRefSet           = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    _PlbRefList          = [System.Collections.Generic.List[string]]::new()
                    _PlbReasonCounts     = @{}
                    _ClaimRefsByIdx      = @{}
                }
            }
            'SE' {
                Finalize-Active835Check -SeSegIndex $i
                $loop = 'SE'
            }
            'BPR' {
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    $hCode = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                    [decimal]$chkAmt = 0
                    if ($pl -gt 2 -and $p[2].Length -gt 0) { [void][decimal]::TryParse($p[2].Trim(), $numStyle, $invCulture, [ref]$chkAmt) }
                    $mCode = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                    $pDate = if ($pl -gt 16) { $p[16].Trim() } else { '' }

                    $chk.HandlingCode       = $hCode
                    $chk.HandlingLabel      = if ($bprHandMap.ContainsKey($hCode)) { $bprHandMap[$hCode] } else { $hCode }
                    $chk.CheckAmount        = $chkAmt
                    $chk.CreditDebit        = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                    $chk.PaymentMethod      = $mCode
                    $chk.PaymentMethodLabel = if ($bprMethMap.ContainsKey($mCode)) { $bprMethMap[$mCode] } else { $mCode }
                    $chk.PaymentFormat      = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                    if ($pDate.Length -eq 8) {
                        $chk.PaymentDate    = "$($pDate.Substring(4,2))/$($pDate.Substring(6,2))/$($pDate.Substring(0,4))"
                        $chk.PaymentDateIso = "$($pDate.Substring(0,4))-$($pDate.Substring(4,2))-$($pDate.Substring(6,2))"
                    } elseif ($pDate.Length -gt 0) {
                        $chk.PaymentDate    = ConvertFrom-X12Date -Value $pDate
                        $chk.PaymentDateIso = ConvertTo-X12IsoDate -Value $pDate
                    }
                }
            }
            'TRN' {
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    if ($pl -gt 2) { $chk.TraceNumber          = $p[2].Trim() }
                    if ($pl -gt 3) { $chk.OriginatingCompanyId = $p[3].Trim() }
                }
            }
            'N1' {
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk -and $null -eq $script:X835State.ActiveClaim) {
                    $p  = $seg.Split($es)
                    $pl = $p.Length
                    $ec = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                    if ($ec -eq 'PR') {
                        $loop = '1000A'
                        if ($pl -gt 2) { $chk.PayerName = $p[2].Trim() }
                        if ($pl -gt 4) { $n104 = $p[4].Trim(); if ($n104) { $chk.PayerId = $n104 } }
                    } elseif ($ec -eq 'PE') {
                        $loop = '1000B'
                        if ($pl -gt 2) { $chk.PayeeName = $p[2].Trim() }
                        $n103 = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                        $n104 = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                        if ($n103 -eq 'XX' -and $n104) {
                            $chk.PayeeNpi = $n104
                        } elseif ($n103 -eq 'FI' -and $n104) {
                            $chk.PayeeTaxId = $n104
                        }
                    }
                }
            }
            'REF' {
                $chk = $script:X835State.ActiveCheck
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $chk -and $null -eq $clm) {
                    $p = $seg.Split($es)
                    if ($p.Length -gt 2) {
                        $rq = $p[1].Trim()
                        $rv = $p[2].Trim()
                        if ($loop -eq '1000A' -and $rq -eq '2U' -and $chk.PayerId.Length -eq 0) {
                            $chk.PayerId = $rv
                        } elseif ($loop -eq '1000B') {
                            if ($rq -eq 'TJ' -and $rv) {
                                $chk.PayeeTaxId = $rv
                            } elseif ($rq -eq 'HPI' -and $rv -and $chk.PayeeNpi.Length -eq 0) {
                                $chk.PayeeNpi = $rv
                            }
                        }
                    }
                } elseif ($null -ne $clm -and $loop -eq '2100') {
                    # Collect claim-level REF values for PLB cross-linking
                    $p = $seg.Split($es)
                    if ($p.Length -gt 2) {
                        $rv = $p[2].Trim()
                        if ($rv.Length -ge 4) {
                            $clm._ClaimRefs.Add($rv)
                        }
                    }
                }
            }
            'LX' {
                Finalize-Active835Claim -EndSegIndex ($i - 1)
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk -and $chk.HeaderEndSeg -lt $chk.HeaderStartSeg) {
                    $chk.HeaderEndSeg = $i - 1
                }
                $lxSegIdx = $i
                $loop = '2000'
            }
            'CLP' {
                Finalize-Active835Claim -EndSegIndex ($i - 1)
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk -and $chk.HeaderEndSeg -lt $chk.HeaderStartSeg) {
                    $chk.HeaderEndSeg = $i - 1
                }

                $script:X835State.ClaimCounter++
                $loop = '2100'

                $p        = $seg.Split($es)
                $pl       = $p.Length
                $invoice  = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                $stCode   = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                [decimal]$chgAmt  = 0
                [decimal]$paidAmt = 0
                [decimal]$patResp = 0
                if ($pl -gt 3 -and $p[3].Length -gt 0) { [void][decimal]::TryParse($p[3].Trim(), $numStyle, $invCulture, [ref]$chgAmt) }
                if ($pl -gt 4 -and $p[4].Length -gt 0) { [void][decimal]::TryParse($p[4].Trim(), $numStyle, $invCulture, [ref]$paidAmt) }
                if ($pl -gt 5 -and $p[5].Length -gt 0) { [void][decimal]::TryParse($p[5].Trim(), $numStyle, $invCulture, [ref]$patResp) }
                $cfiCode  = if ($pl -gt 6) { $p[6].Trim() } else { '' }
                $icn      = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                $posCode  = if ($pl -gt 8) { $p[8].Trim() } else { '' }
                $freqCode = if ($pl -gt 9) { $p[9].Trim() } else { '' }

                $isRev   = ($stCode -eq '22')
                $isDen   = ($stCode -eq '4')
                $isZero  = ($paidAmt -eq [decimal]0)
                $isXover = ($stCode -eq '19' -or $stCode -eq '20' -or $stCode -eq '21' -or $stCode -eq '23')
                $hasCob  = ($isXover -or $stCode -eq '2' -or $stCode -eq '3')

                $script:X835State.TotalCharges     += $chgAmt
                $script:X835State.TotalPaid        += $paidAmt
                $script:X835State.TotalPatientResp += $patResp

                if ($null -ne $chk) {
                    $chk.ClaimCount++
                    $chk.SumClaimCharges += $chgAmt
                    $chk.SumClaimPaid    += $paidAmt
                    $chk.SumPatientResp  += $patResp
                    if ($isRev) { $chk.HasReversals = $true }
                }

                $freqLbl = if ($freqMap.ContainsKey($freqCode)) { $freqMap[$freqCode] } else { $freqCode }
                $stLbl   = if ($clpStatusMap.ContainsKey($stCode)) { $clpStatusMap[$stCode] } else { $stCode }

                $script:X835State.ActiveClaim = [PSCustomObject]@{
                    FileId                  = $fileId
                    FileName                = $X12File.FileName
                    TransactionControlNo    = if ($null -ne $chk) { $chk.TransactionControlNo } else { '' }
                    ClaimIndex              = $script:X835State.ClaimCounter
                    Invoice                 = $invoice
                    TotalCharge             = $chgAmt
                    PlaceOfService          = $posCode
                    FrequencyCode           = $freqCode
                    FrequencyLabel          = $freqLbl
                    ICN                     = $icn
                    DisplayICN              = $icn
                    PatientName             = ''
                    MemberName              = ''
                    MemberId                = ''
                    PayerName               = if ($null -ne $chk) { $chk.PayerName } else { '' }
                    PayerId                 = if ($null -ne $chk) { $chk.PayerId } else { '' }
                    ClaimFilingIndicator    = $cfiCode
                    BillingProviderName     = if ($null -ne $chk) { $chk.PayeeName } else { '' }
                    BillingProviderNpi      = if ($null -ne $chk) { $chk.PayeeNpi } else { '' }
                    BillingProviderTaxId    = if ($null -ne $chk) { $chk.PayeeTaxId } else { '' }
                    RenderingProviderName   = ''
                    ServiceLineCount        = 0
                    EarliestDos             = ''
                    EarliestDosIso          = ''
                    LatestDos               = ''
                    LineDosList             = @()
                    ProcedureCodes          = @()
                    HasCob                  = $hasCob
                    HasRemarks              = $false
                    RemarksPreview          = ''
                    CheckIndex              = if ($null -ne $chk) { $chk.CheckIndex } else { 0 }
                    TraceNumber             = if ($null -ne $chk) { $chk.TraceNumber } else { '' }
                    PaymentDate             = if ($null -ne $chk) { $chk.PaymentDate } else { '' }
                    PaymentDateIso          = if ($null -ne $chk) { $chk.PaymentDateIso } else { '' }
                    PaymentMethod           = if ($null -ne $chk) { $chk.PaymentMethod } else { '' }
                    CheckAmount             = if ($null -ne $chk) { $chk.CheckAmount } else { [decimal]0 }
                    ClaimStatusCode         = $stCode
                    ClaimStatusLabel        = $stLbl
                    TotalPaid               = $paidAmt
                    PatientResponsibility   = $patResp
                    TotalAdjustments        = [decimal]0
                    AdjCO                   = [decimal]0
                    AdjPR                   = [decimal]0
                    AdjOA                   = [decimal]0
                    AdjPI                   = [decimal]0
                    AdjCR                   = [decimal]0
                    HasExplicitAllowed      = $false
                    InterestAmount          = [decimal]0
                    IsReversal              = $isRev
                    IsDenied                = $isDen
                    IsZeroPay               = $isZero
                    IsCrossover             = $isXover
                    ClaimBalanceDiff        = [decimal]0
                    IsBalanced              = $true
                    CarcCodes               = @()
                    RarcCodes               = @()
                    IsaSegIdx               = $isaSegIdx
                    GsSegIdx                = $gsSegIdx
                    HeaderStartSeg          = if ($null -ne $chk) { $chk.HeaderStartSeg } else { -1 }
                    HeaderEndSeg            = if ($null -ne $chk) { $chk.HeaderEndSeg } else { -1 }
                    LxSegIdx                = $lxSegIdx
                    StartSegIndex           = $i
                    EndSegIndex             = $i
                    _LineCount              = 0
                    _AllowedSum             = [decimal]0
                    _LineDosIso             = [System.Collections.Generic.List[string]]::new()
                    _LineDosDisplay         = [System.Collections.Generic.List[string]]::new()
                    _ClaimDosIso            = [System.Collections.Generic.List[string]]::new()
                    _Procedures             = [System.Collections.Generic.List[string]]::new()
                    _ClaimRefs              = [System.Collections.Generic.List[string]]::new()
                    _CarcSet                = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    _CarcList               = [System.Collections.Generic.List[string]]::new()
                    _RarcSet                = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
                    _RarcList               = [System.Collections.Generic.List[string]]::new()
                }
            }
            'NM1' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p = $seg.Split($es)
                    $plen = $p.Length
                    $ec = if ($plen -gt 1) { $p[1].Trim() } else { '' }
                    if ($ec -eq 'TT') {
                        $clm.IsCrossover = $true
                        $clm.HasCob      = $true
                    } elseif ($ec -eq 'PR') {
                        $clm.HasCob = $true
                    } elseif ($ec -eq 'QC' -or $ec -eq 'IL' -or $ec -eq '82') {
                        $et   = if ($plen -gt 2)  { $p[2].Trim() }  else { '' }
                        $lo   = if ($plen -gt 3)  { $p[3].Trim() }  else { '' }
                        $fi   = if ($plen -gt 4)  { $p[4].Trim() }  else { '' }
                        $mi   = if ($plen -gt 5)  { $p[5].Trim() }  else { '' }
                        $n07  = if ($plen -gt 7)  { $p[7].Trim() }  else { '' }
                        $n08  = if ($plen -gt 8)  { $p[8].Trim() }  else { '' }
                        $n09  = if ($plen -gt 9)  { $p[9].Trim() }  else { '' }
                        $n10  = if ($plen -gt 10) { $p[10].Trim() } else { '' }

                        $suf = $n07
                        $id  = $n09
                        if ($n09.Length -eq 0 -and $n08.Length -gt 0) {
                            $q07 = ($n07.Length -gt 0) -and $script:X12835KnownNm1IdQualifiers.Contains($n07)
                            if ($n08.Length -gt 2 -or $q07) {
                                $id = $n08
                                if ($q07) { $suf = '' }
                                $script:X835State.ShiftedNm1Count++
                                if ($script:X835State.ShiftedNm1First -lt 0) { $script:X835State.ShiftedNm1First = $i }
                            }
                        } elseif ($n08.Length -eq 0 -and $n10.Length -gt 0) {
                            $id = $n10
                            $script:X835State.ExtendedNm1Count++
                            if ($script:X835State.ExtendedNm1First -lt 0) { $script:X835State.ExtendedNm1First = $i }
                        }

                        $fn = ''
                        if ($lo.Length -gt 0 -or $fi.Length -gt 0 -or $mi.Length -gt 0) {
                            if ($et -eq '2') {
                                $fn = $lo
                            } else {
                                $fn = $lo
                                if ($fi.Length -gt 0) { $fn = "$fn, $fi" }
                                if ($mi.Length -gt 0) { $fn = "$fn $mi" }
                                if ($suf.Length -gt 0) { $fn = "$fn $suf" }
                            }
                        }

                        if ($ec -eq 'QC') {
                            if ($fn.Length -gt 0) { $clm.PatientName = $fn }
                            if ($id.Length -gt 0) { $clm.MemberId = $id }
                        } elseif ($ec -eq 'IL') {
                            if ($fn.Length -gt 0) { $clm.MemberName = $fn }
                            if ($id.Length -gt 0 -and $clm.MemberId.Length -eq 0) { $clm.MemberId = $id }
                        } elseif ($ec -eq '82') {
                            if ($fn.Length -gt 0) { $clm.RenderingProviderName = $fn }
                        }
                    }
                }
            }
            'SVC' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $loop = '2110'
                    $clm._LineCount++
                    $script:X835State.TotalLines++
                    if ($null -ne $script:X835State.ActiveCheck) {
                        $script:X835State.ActiveCheck.ServiceLineCount++
                    }
                    $p = $seg.Split($es)
                    if ($p.Length -gt 1 -and $p[1].Length -gt 0) {
                        $scParts = $p[1].Split($cs)
                        if ($scParts.Length -gt 1 -and $scParts[1].Length -gt 0) {
                            $clm._Procedures.Add($scParts[1].Trim())
                        }
                    }
                }
            }
            'CAS' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    $grp = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                    for ($idx = 2; $idx -lt $pl; $idx += 3) {
                        $rc  = $p[$idx].Trim()
                        $raw = if (($idx + 1) -lt $pl) { $p[$idx + 1].Trim() } else { '' }
                        if ($rc.Length -eq 0 -and $raw.Length -eq 0) { continue }
                        [decimal]$amt = 0
                        if ($raw.Length -gt 0) { [void][decimal]::TryParse($raw, $numStyle, $invCulture, [ref]$amt) }
                        $clm.TotalAdjustments += $amt
                        switch ($grp) {
                            'CO' { $clm.AdjCO += $amt }
                            'PR' { $clm.AdjPR += $amt }
                            'OA' { $clm.AdjOA += $amt }
                            'PI' { $clm.AdjPI += $amt }
                            'CR' { $clm.AdjCR += $amt }
                        }
                        if ($rc.Length -gt 0 -and $clm._CarcSet.Add($rc)) {
                            $clm._CarcList.Add($rc)
                        }
                    }
                }
            }
            'DTM' {
                $p  = $seg.Split($es)
                if ($p.Length -gt 2) {
                    $dq = $p[1].Trim()
                    $dv = $p[2].Trim()
                    if ($null -eq $script:X835State.ActiveClaim) {
                        if ($dq -eq '405' -and $null -ne $script:X835State.ActiveCheck) {
                            $script:X835State.ActiveCheck.ProductionDate = if ($dv.Length -eq 8) { "$($dv.Substring(4,2))/$($dv.Substring(6,2))/$($dv.Substring(0,4))" } else { ConvertFrom-X12Date -Value $dv }
                        }
                    } else {
                        $clm = $script:X835State.ActiveClaim
                        if ($loop -eq '2110') {
                            if ($dv.Length -gt 0 -and ($dq -eq '472' -or $dq -eq '150' -or $dq -eq '151')) {
                                if ($dv.Length -eq 8) {
                                    $yr = $dv.Substring(0,4); $mo = $dv.Substring(4,2); $dy = $dv.Substring(6,2)
                                    $clm._LineDosDisplay.Add("$mo/$dy/$yr")
                                    $clm._LineDosIso.Add("$yr-$mo-$dy")
                                } else {
                                    $clm._LineDosDisplay.Add((ConvertFrom-X12Date -Value $dv))
                                    $clm._LineDosIso.Add((ConvertTo-X12IsoDate -Value $dv))
                                }
                            }
                        } else {
                            if ($dv.Length -gt 0 -and ($dq -eq '232' -or $dq -eq '233')) {
                                if ($dv.Length -eq 8) {
                                    $clm._ClaimDosIso.Add("$($dv.Substring(0,4))-$($dv.Substring(4,2))-$($dv.Substring(6,2))")
                                } else {
                                    $clm._ClaimDosIso.Add((ConvertTo-X12IsoDate -Value $dv))
                                }
                            }
                        }
                    }
                }
            }
            'AMT' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p  = $seg.Split($es)
                    if ($p.Length -gt 2) {
                        $aq = $p[1].Trim()
                        if ($aq -eq 'B6' -or ($aq -eq 'I' -and $loop -eq '2100')) {
                            [decimal]$av = 0
                            if ($p[2].Length -gt 0) { [void][decimal]::TryParse($p[2].Trim(), $numStyle, $invCulture, [ref]$av) }
                            if ($aq -eq 'B6') {
                                $clm._AllowedSum += $av
                                $clm.HasExplicitAllowed = $true
                            } else {
                                $clm.InterestAmount += $av
                            }
                        }
                    }
                }
            }
            'LQ' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p  = $seg.Split($es)
                    if ($p.Length -gt 2) {
                        $rc = $p[2].Trim()
                        if ($rc.Length -gt 0 -and $clm._RarcSet.Add($rc)) {
                            $clm._RarcList.Add($rc)
                        }
                    }
                }
            }
            'MOA' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p = $seg.Split($es)
                    $maxIdx = [Math]::Min(7, $p.Length - 1)
                    for ($idx = 3; $idx -le $maxIdx; $idx++) {
                        $rc = $p[$idx].Trim()
                        if ($rc.Length -gt 0 -and $clm._RarcSet.Add($rc)) {
                            $clm._RarcList.Add($rc)
                        }
                    }
                }
            }
            'MIA' {
                $clm = $script:X835State.ActiveClaim
                if ($null -ne $clm) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    foreach ($idx in @(5, 20, 21, 22, 23)) {
                        if ($idx -lt $pl) {
                            $rc = $p[$idx].Trim()
                            if ($rc.Length -gt 0 -and $clm._RarcSet.Add($rc)) {
                                $clm._RarcList.Add($rc)
                            }
                        }
                    }
                }
            }
            'PLB' {
                Finalize-Active835Claim -EndSegIndex ($i - 1)
                $chk = $script:X835State.ActiveCheck
                if ($null -ne $chk) {
                    if ($chk.HeaderEndSeg -lt $chk.HeaderStartSeg) {
                        $chk.HeaderEndSeg = $i - 1
                    }
                    if ($chk.PlbStartSeg -lt 0) { $chk.PlbStartSeg = $i }
                    $chk.PlbEndSeg = $i
                    $chk.PlbSegmentCount++
                    $loop = 'PLB'

                    $p = $seg.Split($es)
                    $pl = $p.Length
                    for ($idx = 3; $idx -lt $pl; $idx += 2) {
                        $compRaw = $p[$idx].Trim()
                        $amtRaw  = if (($idx + 1) -lt $pl) { $p[$idx + 1].Trim() } else { '' }
                        if ($compRaw.Length -eq 0 -and $amtRaw.Length -eq 0) { continue }

                        $cParts = $compRaw.Split($cs)
                        $rCode  = $cParts[0].Trim()
                        $refId  = if ($cParts.Length -gt 1) { $cParts[1].Trim() } else { '' }
                        [decimal]$pAmt = 0
                        if ($amtRaw.Length -gt 0) { [void][decimal]::TryParse($amtRaw, $numStyle, $invCulture, [ref]$pAmt) }

                        $chk.PlbItemCount++
                        $chk.SumPlb += $pAmt
                        if ($rCode.Length -gt 0) {
                            if ($chk._PlbReasonCounts.ContainsKey($rCode)) {
                                $chk._PlbReasonCounts[$rCode] = $chk._PlbReasonCounts[$rCode] + 1
                            } else {
                                $chk._PlbReasonCounts[$rCode] = 1
                            }
                        }
                        if ($refId.Length -gt 0) {
                            if ($chk._PlbRefSet.Add($refId)) {
                                $chk._PlbRefList.Add($refId)
                            }
                        }
                    }
                }
            }
        }
    }

    # Close any trailing check/claim if file ended without SE
    Finalize-Active835Check -SeSegIndex ($segCount - 1)

    if ($script:X835State.ShiftedNm1Count -gt 0) {
        $warnings.Add("Recovered $($script:X835State.ShiftedNm1Count) left-shifted NM1 segment(s) with ID in NM108 (first at seg #$($script:X835State.ShiftedNm1First)).")
    }
    if ($script:X835State.ExtendedNm1Count -gt 0) {
        $warnings.Add("Recovered $($script:X835State.ExtendedNm1Count) extended NM1 segment(s) with blank NM108 and ID in NM110 (first at seg #$($script:X835State.ExtendedNm1First)).")
    }

    return [PSCustomObject]@{
        FileId           = $fileId
        FilePath         = $X12File.FilePath
        FileName         = $X12File.FileName
        FileSize         = $X12File.FileSize
        FileHash         = $X12File.FileHash
        FileType         = '835'
        FileTypeInfo     = $typeInfo
        IsaControlNo     = $isaControlNo
        IsaDate          = $isaDate
        IsaSenderId      = $isaSenderId
        IsaReceiverId    = $isaReceiverId
        Delimiters       = $delims
        EnvelopeCheck    = $envCheck
        SegmentCount     = $segCount
        CheckCount       = $checks.Count
        ClaimCount       = $claims.Count
        LineCount        = $script:X835State.TotalLines
        TotalCharges     = $script:X835State.TotalCharges
        TotalPaid        = $script:X835State.TotalPaid
        TotalPatientResp = $script:X835State.TotalPatientResp
        TotalPlb         = $script:X835State.TotalPlb
        TotalCheckAmount = $script:X835State.TotalCheckAmount
        Warnings         = $warnings.ToArray()
        Checks           = $checks.ToArray()
        Claims           = $claims.ToArray()
    }
}

#endregion

#region Tier 2: On-Demand Check & Claim Detail Extractors

function ConvertFrom-X12835CheckDetail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$CheckSummary,
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters
    )

    $hdr = Parse-X12835HeaderAndPlbSlice `
        -Segments       $Segments `
        -Delimiters     $Delimiters `
        -IsaSegIdx      $CheckSummary.IsaSegIdx `
        -GsSegIdx       $CheckSummary.GsSegIdx `
        -HeaderStartSeg $CheckSummary.HeaderStartSeg `
        -HeaderEndSeg   $CheckSummary.HeaderEndSeg `
        -PlbStartSeg    $CheckSummary.PlbStartSeg `
        -PlbEndSeg      $CheckSummary.PlbEndSeg

    return [PSCustomObject]@{
        Summary           = $CheckSummary
        Envelope          = $hdr.Envelope
        PaymentHeader     = $hdr.PaymentHeader
        Payer             = $hdr.Payer
        Payee             = $hdr.Payee
        PlbAdjustments    = $hdr.PlbAdjustments
        RawHeaderSegments = $hdr.RawHeaderSegments
        RawPlbSegments    = $hdr.RawPlbSegments
    }
}

function ConvertFrom-X12835ClaimDetail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$ClaimSummary,
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters,
        [switch]$SkipCheckPlbs
    )

    $es = $Delimiters.ElementSeparator[0]
    $cs = $Delimiters.ComponentSeparator[0]

    $plbS = if ($SkipCheckPlbs) { -1 } else { $ClaimSummary.PlbStartSeg }
    $plbE = if ($SkipCheckPlbs) { -1 } else { $ClaimSummary.PlbEndSeg }

    $hdr = Parse-X12835HeaderAndPlbSlice `
        -Segments       $Segments `
        -Delimiters     $Delimiters `
        -IsaSegIdx      $ClaimSummary.IsaSegIdx `
        -GsSegIdx       $ClaimSummary.GsSegIdx `
        -HeaderStartSeg $ClaimSummary.HeaderStartSeg `
        -HeaderEndSeg   $ClaimSummary.HeaderEndSeg `
        -PlbStartSeg    $plbS `
        -PlbEndSeg      $plbE

    $contextSegs = [System.Collections.Generic.List[string]]::new()
    if ($ClaimSummary.IsaSegIdx -ge 0 -and $ClaimSummary.IsaSegIdx -lt $Segments.Length) {
        $contextSegs.Add($Segments[$ClaimSummary.IsaSegIdx])
    }
    if ($ClaimSummary.GsSegIdx -ge 0 -and $ClaimSummary.GsSegIdx -lt $Segments.Length) {
        $contextSegs.Add($Segments[$ClaimSummary.GsSegIdx])
    }
    foreach ($s in $hdr.RawHeaderSegments) { $contextSegs.Add($s) }

    # Provider Summary (Loop 2000: LX + immediately following TS3 / TS2 only)
    $providerSummary = [ordered]@{}
    if ($ClaimSummary.LxSegIdx -ge 0 -and $ClaimSummary.LxSegIdx -lt $Segments.Length) {
        $lxSeg = $Segments[$ClaimSummary.LxSegIdx]
        $contextSegs.Add($lxSeg)
        $lxParts = $lxSeg.Split($es)
        Set-X12835SparseProp $providerSummary 'AssignedNumber' (Get-X12Element $lxParts 1).Trim()

        for ($k = $ClaimSummary.LxSegIdx + 1; $k -lt $Segments.Length; $k++) {
            $s = $Segments[$k]
            $sp = $s.IndexOf($es)
            if ($sp -lt 1) { break }
            $t = $s.Substring(0, $sp)
            if ($t -eq 'TS3') {
                $contextSegs.Add($s)
                $p = $s.Split($es)
                $ts3 = [ordered]@{}
                Set-X12835SparseProp $ts3 'ProviderId'         (Get-X12Element $p 1).Trim()
                Set-X12835SparseProp $ts3 'FacilityTypeCode'   (Get-X12Element $p 2).Trim()
                Set-X12835SparseProp $ts3 'FiscalPeriodDate'   (ConvertFrom-X12Date (Get-X12Element $p 3))
                Set-X12835SparseProp $ts3 'TotalClaimCount'    (Get-X12Element $p 4).Trim()
                Set-X12835SparseProp $ts3 'TotalClaimCharges'  (ConvertFrom-X12Decimal (Get-X12Element $p 5))
                for ($ti = 6; $ti -lt $p.Length; $ti++) {
                    Set-X12835SparseProp $ts3 ("TS3{0:D2}" -f $ti) (Get-X12Element $p $ti).Trim()
                }
                $providerSummary['TS3'] = $ts3
            } elseif ($t -eq 'TS2') {
                $contextSegs.Add($s)
                $p = $s.Split($es)
                $ts2 = [ordered]@{}
                for ($ti = 1; $ti -lt $p.Length; $ti++) {
                    Set-X12835SparseProp $ts2 ("TS2{0:D2}" -f $ti) (Get-X12Element $p $ti).Trim()
                }
                $providerSummary['TS2'] = $ts2
            } else {
                break
            }
        }
    }

    # Parse Claim Body (Loop 2100 + Loop 2110)
    $claim         = [ordered]@{}
    $entities      = [ordered]@{}
    $serviceLines  = [System.Collections.Generic.List[object]]::new()
    $parseWarnings = [System.Collections.Generic.List[string]]::new()
    $rawClaimSegs  = [System.Collections.Generic.List[string]]::new()

    $loop       = '2100'
    $activeLine = $null
    $lineNo     = 0

    $cStart = [int]$ClaimSummary.StartSegIndex
    $cEnd   = [Math]::Min([int]$ClaimSummary.EndSegIndex, $Segments.Length - 1)

    if ($cStart -ge 0 -and $cEnd -ge $cStart) {
        for ($k = $cStart; $k -le $cEnd; $k++) {
            $seg = $Segments[$k]
            $rawClaimSegs.Add($seg)
            $contextSegs.Add($seg)

            $sepPos = $seg.IndexOf($es)
            if ($sepPos -lt 1) { continue }
            $tag = $seg.Substring(0, $sepPos)
            $p   = $seg.Split($es)

            switch ($tag) {
                'CLP' {
                    $loop = '2100'
                    $stCode = (Get-X12Element $p 2).Trim()
                    $cfi    = (Get-X12Element $p 6).Trim()
                    $freq   = (Get-X12Element $p 9).Trim()

                    $claim['Invoice']               = (Get-X12Element $p 1).Trim()
                    $claim['ClaimStatusCode']       = $stCode
                    $claim['ClaimStatusLabel']      = Get-X12ClpStatusLabel $stCode
                    $claim['TotalCharge']           = ConvertFrom-X12Decimal (Get-X12Element $p 3)
                    $claim['TotalPaid']             = ConvertFrom-X12Decimal (Get-X12Element $p 4)
                    $claim['PatientResponsibility'] = ConvertFrom-X12Decimal (Get-X12Element $p 5)
                    Set-X12835SparseProp $claim 'ClaimFilingCode'   $cfi
                    Set-X12835SparseProp $claim 'ClaimFilingLabel'  (Get-X12ClaimFilingLabel $cfi)
                    Set-X12835SparseProp $claim 'ICN'               (Get-X12Element $p 7).Trim()
                    Set-X12835SparseProp $claim 'PlaceOfService'    (Get-X12Element $p 8).Trim()
                    Set-X12835SparseProp $claim 'FrequencyCode'     $freq
                    Set-X12835SparseProp $claim 'FrequencyLabel'    (Get-X12FrequencyLabel $freq)
                    Set-X12835SparseProp $claim 'PatientStatusCode' (Get-X12Element $p 10).Trim()
                    Set-X12835SparseProp $claim 'DrgCode'           (Get-X12Element $p 11).Trim()
                    Set-X12835SparseProp $claim 'DrgWeight'         (Get-X12Element $p 12).Trim()
                    Set-X12835SparseProp $claim 'DischargeFraction' (Get-X12Element $p 13).Trim()
                    Set-X12835SparseProp $claim 'YesNoCondition'    (Get-X12Element $p 14).Trim()
                }
                'NM1' {
                    $nm1 = Parse-X12835Nm1Sparse -Parts $p -LoopName $loop -ParseWarnings $parseWarnings
                    $ec  = if ($nm1.Contains('EntityCode')) { $nm1['EntityCode'] } else { 'UNKNOWN' }
                    $entities[$ec] = $nm1
                }
                'MIA' {
                    $mia = [ordered]@{}
                    $miaLabels = @{
                        1='CoveredDaysOrVisits'; 2='PpsOperatingOutlierAmount'; 3='LifetimePsychiatricDays'
                        4='ClaimDrgAmount'; 6='ClaimDisproportionateShareAmount'; 7='ClaimMspPassThroughAmount'
                        8='ClaimPpsCapitalAmount'; 9='PpsCapitalFspDrgAmount'; 10='PpsCapitalHspDrgAmount'
                        11='PpsCapitalDshDrgAmount'; 12='OldCapitalAmount'; 13='PpsCapitalImeAmount'
                        14='PpsOperatingHospitalSpecificDrgAmount'; 15='CostReportDayCount'
                        16='PpsOperatingFederalSpecificDrgAmount'; 17='ClaimPpsCapitalOutlierAmount'
                        18='ClaimIndirectTeachingAmount'; 19='NonPayableProfCompAmount'
                        24='PpsCapitalExceptionAmount'
                    }
                    foreach ($idx in ($miaLabels.Keys | Sort-Object)) {
                        Set-X12835SparseProp $mia $miaLabels[$idx] (Get-X12Element $p $idx).Trim()
                    }
                    $miaRarcs = [System.Collections.Generic.List[object]]::new()
                    foreach ($idx in @(5, 20, 21, 22, 23)) {
                        $rc = (Get-X12Element $p $idx).Trim()
                        if ($rc) {
                            $miaRarcs.Add([ordered]@{ Code = $rc; Description = (Get-X12RarcDescription $rc) })
                        }
                    }
                    if ($miaRarcs.Count -gt 0) { $mia['RemarkCodes'] = $miaRarcs.ToArray() }
                    $claim['MIA'] = $mia
                }
                'MOA' {
                    $moa = [ordered]@{}
                    Set-X12835SparseProp $moa 'ReimbursementRate'        (Get-X12Element $p 1).Trim()
                    Set-X12835SparseProp $moa 'HcpcsPayableAmount'       (Get-X12Element $p 2).Trim()
                    $moaRarcs = [System.Collections.Generic.List[object]]::new()
                    for ($idx = 3; $idx -le 7; $idx++) {
                        $rc = (Get-X12Element $p $idx).Trim()
                        if ($rc) {
                            $moaRarcs.Add([ordered]@{ Code = $rc; Description = (Get-X12RarcDescription $rc) })
                        }
                    }
                    if ($moaRarcs.Count -gt 0) { $moa['RemarkCodes'] = $moaRarcs.ToArray() }
                    Set-X12835SparseProp $moa 'EsrdPaymentAmount'        (Get-X12Element $p 8).Trim()
                    Set-X12835SparseProp $moa 'NonPayableProfCompAmount' (Get-X12Element $p 9).Trim()
                    $claim['MOA'] = $moa
                }
                'SVC' {
                    $loop = '2110'
                    $lineNo++
                    $c1 = Parse-X12835SvcComposite -Composite (Get-X12Element $p 1) -ComponentSeparator $cs
                    $c6 = Parse-X12835SvcComposite -Composite (Get-X12Element $p 6) -ComponentSeparator $cs

                    $billed = ConvertFrom-X12Decimal (Get-X12Element $p 2)
                    $paid   = ConvertFrom-X12Decimal (Get-X12Element $p 3)
                    $revCd  = (Get-X12Element $p 4).Trim()
                    $uPaid  = (Get-X12Element $p 5).Trim()
                    $uOrig  = (Get-X12Element $p 7).Trim()

                    $sl = [ordered]@{
                        LineNumber              = $lineNo
                        ProcedureQualifier      = $c1['Qualifier']
                        ProcedureQualifierLabel = (Get-X12SvcQualifierLabel $c1['Qualifier'])
                        ProcedureCode           = $c1['Code']
                        Modifiers               = $c1['Modifiers']
                        BilledAmount            = $billed
                        PaidAmount              = $paid
                        PatRespAmount           = [decimal]0
                        OtherAdjAmount          = [decimal]0
                        TotalAdjAmount          = [decimal]0
                        LineBalanceDiff         = [decimal]0
                    }
                    Set-X12835SparseProp $sl 'ProcedureDescription'        $c1['Description']
                    Set-X12835SparseProp $sl 'RevenueCode'                 $revCd
                    if (-not [string]::IsNullOrWhiteSpace($uPaid)) {
                        $sl['PaidUnits'] = ConvertFrom-X12Decimal $uPaid
                    }
                    Set-X12835SparseProp $sl 'SubmittedProcedureQualifier' $c6['Qualifier']
                    Set-X12835SparseProp $sl 'SubmittedProcedureCode'      $c6['Code']
                    if ($c6['Modifiers'].Length -gt 0) {
                        $sl['SubmittedModifiers'] = $c6['Modifiers']
                    }
                    if (-not [string]::IsNullOrWhiteSpace($uOrig)) {
                        $sl['OriginalUnits'] = ConvertFrom-X12Decimal $uOrig
                    }

                    $serviceLines.Add($sl)
                    $activeLine = $sl
                }
                'CAS' {
                    $adjs = @(Parse-X12835CasSparse -Parts $p)
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        foreach ($a in $adjs) {
                            Add-X12835ListProp $activeLine 'Adjustments' $a
                            $activeLine['TotalAdjAmount'] = $activeLine['TotalAdjAmount'] + $a['Amount']
                            if ($a['GroupCode'] -eq 'PR') {
                                $activeLine['PatRespAmount'] = $activeLine['PatRespAmount'] + $a['Amount']
                            } else {
                                $activeLine['OtherAdjAmount'] = $activeLine['OtherAdjAmount'] + $a['Amount']
                            }
                        }
                    } else {
                        foreach ($a in $adjs) {
                            Add-X12835ListProp $claim 'Adjustments' $a
                        }
                    }
                }
                'REF' {
                    $refObj = Parse-X12835RefSparse -Parts $p
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        Add-X12835ListProp $activeLine 'References' $refObj
                    } else {
                        Add-X12835ListProp $claim 'References' $refObj
                    }
                }
                'DTM' {
                    $dtmObj = Parse-X12835DtmSparse -Parts $p
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        Add-X12835ListProp $activeLine 'Dates' $dtmObj
                        switch ($dtmObj['Qualifier']) {
                            '472' { Set-X12835SparseProp $activeLine 'ServiceDate'      $dtmObj['Formatted'] }
                            '150' { Set-X12835SparseProp $activeLine 'ServiceDateStart' $dtmObj['Formatted'] }
                            '151' { Set-X12835SparseProp $activeLine 'ServiceDateEnd'   $dtmObj['Formatted'] }
                        }
                    } else {
                        Add-X12835ListProp $claim 'Dates' $dtmObj
                    }
                }
                'AMT' {
                    $amtObj = Parse-X12835AmtSparse -Parts $p
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        Add-X12835ListProp $activeLine 'Amounts' $amtObj
                        if ($amtObj['Qualifier'] -eq 'B6') {
                            $activeLine['AllowedAmount'] = $amtObj['Amount']
                        }
                    } else {
                        Add-X12835ListProp $claim 'Amounts' $amtObj
                    }
                }
                'QTY' {
                    $qtyObj = Parse-X12835QtySparse -Parts $p
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        Add-X12835ListProp $activeLine 'Quantities' $qtyObj
                    } else {
                        Add-X12835ListProp $claim 'Quantities' $qtyObj
                    }
                }
                'PER' {
                    $perObj = Parse-X12835PerSparse -Parts $p
                    Add-X12835ListProp $claim 'Contacts' $perObj
                }
                'LQ' {
                    if ($loop -eq '2110' -and $null -ne $activeLine) {
                        $lqQ = (Get-X12Element $p 1).Trim()
                        $lqC = (Get-X12Element $p 2).Trim()
                        if ($lqC) {
                            Add-X12835ListProp $activeLine 'Remarks' ([ordered]@{
                                Qualifier   = $lqQ
                                Code        = $lqC
                                Description = (Get-X12RarcDescription $lqC)
                            })
                        }
                    }
                }
            }
        }
    }

    # Finalize service lines (convert scratch lists to arrays & compute LineBalanceDiff)
    foreach ($sl in $serviceLines) {
        Convert-X12835ListsToArrays -Target $sl
        if (-not $sl.Contains('ServiceDate') -and $sl.Contains('ServiceDateStart')) {
            if ($sl.Contains('ServiceDateEnd') -and $sl['ServiceDateEnd'] -ne $sl['ServiceDateStart']) {
                $sl['ServiceDate'] = "$($sl['ServiceDateStart']) - $($sl['ServiceDateEnd'])"
            } else {
                $sl['ServiceDate'] = $sl['ServiceDateStart']
            }
        }
        $sl['LineBalanceDiff'] = [Math]::Round(($sl['BilledAmount'] - $sl['PaidAmount'] - $sl['TotalAdjAmount']), 2)
    }

    if ($entities.Count -gt 0) {
        $claim['Entities'] = $entities
    }
    Convert-X12835ListsToArrays -Target $claim

    # Append PLB segments to RawContextSegments and cross-link PLB items matching Invoice, ICN, or claim REF
    foreach ($s in $hdr.RawPlbSegments) { $contextSegs.Add($s) }

    $linkedPlb = [System.Collections.Generic.List[object]]::new()
    $invMatch  = if ($ClaimSummary.Invoice) { $ClaimSummary.Invoice.Trim() } else { '' }
    $icnMatch  = if ($ClaimSummary.ICN)     { $ClaimSummary.ICN.Trim() }     else { '' }
    $refMatches = [System.Collections.Generic.List[object]]::new()
    if ($claim.Contains('References')) {
        foreach ($rf in @($claim['References'])) {
            $rv = if ($rf.Contains('Value')) { [string]$rf['Value'] } else { '' }
            $rq = if ($rf.Contains('Qualifier')) { [string]$rf['Qualifier'] } else { '' }
            if ($rv -and $rv.Trim().Length -ge 4) {
                $refMatches.Add([PSCustomObject]@{ Qualifier = $rq; Value = $rv.Trim() })
            }
        }
    }

    $comp = [System.StringComparison]::OrdinalIgnoreCase
    foreach ($plbItem in @($hdr.PlbAdjustments)) {
        $refId = if ($plbItem.Contains('ReferenceId')) { ([string]$plbItem['ReferenceId']).Trim() } else { '' }
        if ([string]::IsNullOrEmpty($refId)) { continue }

        $matchedBy = ''
        if ($invMatch -and ([string]::Equals($refId, $invMatch, $comp) -or ($invMatch.Length -ge 5 -and $refId.IndexOf($invMatch, $comp) -ge 0))) {
            $matchedBy = 'Invoice'
        } elseif ($icnMatch -and ([string]::Equals($refId, $icnMatch, $comp) -or ($icnMatch.Length -ge 5 -and $refId.IndexOf($icnMatch, $comp) -ge 0))) {
            $matchedBy = 'Payer ICN'
        } else {
            foreach ($rm in $refMatches) {
                if ([string]::Equals($refId, $rm.Value, $comp) -or ($rm.Value.Length -ge 5 -and $refId.IndexOf($rm.Value, $comp) -ge 0)) {
                    $matchedBy = "REF*$($rm.Qualifier)"
                    break
                }
            }
        }

        if ($matchedBy) {
            $copy = [ordered]@{}
            foreach ($k in $plbItem.Keys) { $copy[$k] = $plbItem[$k] }
            $copy['MatchedBy'] = $matchedBy
            $linkedPlb.Add($copy)
        }
    }

    return [PSCustomObject]@{
        Summary              = $ClaimSummary
        Envelope             = $hdr.Envelope
        PaymentHeader        = $hdr.PaymentHeader
        Payer                = $hdr.Payer
        Payee                = $hdr.Payee
        ProviderSummary      = $providerSummary
        Claim                = $claim
        ServiceLines         = $serviceLines.ToArray()
        CheckPlbAdjustments  = $hdr.PlbAdjustments
        LinkedPlbAdjustments = $linkedPlb.ToArray()
        ParseWarnings        = $parseWarnings.ToArray()
        RawClaimSegments     = $rawClaimSegs.ToArray()
        RawContextSegments   = $contextSegs.ToArray()
    }
}

#endregion
