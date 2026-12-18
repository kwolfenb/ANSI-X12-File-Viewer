#Requires -Version 5.1
<#
.SYNOPSIS
    Two-tier ANSI ASC X12 837P (v5010X222 / 5010X222A1) Professional Claim parser.
.DESCRIPTION
    Tier 1 (ConvertFrom-X12837PIndex):
        Fast single-pass streaming scan that builds lightweight searchable claim summaries
        plus exact segment slice pointers for on-demand Tier 2 parsing.
    Tier 2 (ConvertFrom-X12837PClaimDetail):
        Full lossless sparse extraction of every populated discrete X12 element for a single
        claim (aligned with Epic PB 837P v5010 spec and NUCC 02/12 1500 Claim Form Map).

    Pure Windows PowerShell 5.1 + built-in .NET Framework. No Add-Type, no external modules.
#>

Set-StrictMode -Version Latest

#region Internal Sparse Object Helpers

function Set-SparseProp {
    param(
        [Parameter(Mandatory)][System.Collections.Specialized.OrderedDictionary]$Target,
        [Parameter(Mandatory)][string]$Name,
        [AllowNull()]$Value
    )
    if ($null -eq $Value) { return }
    if ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value)) { return }
    $Target[$Name] = $Value
}

function Parse-X12Nm1Sparse {
    param(
        [string[]]$Parts,
        [string]$LoopName
    )
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $o = [ordered]@{}
    if ($LoopName -and $LoopName.Trim().Length -gt 0) { $o['Loop'] = $LoopName }
    $ec = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $et = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $lo = if ($plen -gt 3) { $Parts[3].Trim() } else { '' }
    $fi = if ($plen -gt 4) { $Parts[4].Trim() } else { '' }
    $mi = if ($plen -gt 5) { $Parts[5].Trim() } else { '' }
    $pr = if ($plen -gt 6) { $Parts[6].Trim() } else { '' }
    $su = if ($plen -gt 7) { $Parts[7].Trim() } else { '' }
    $iq = if ($plen -gt 8) { $Parts[8].Trim() } else { '' }
    $id = if ($plen -gt 9) { $Parts[9].Trim() } else { '' }

    if ($ec.Length -gt 0) { $o['EntityCode']    = $ec }
    if ($et.Length -gt 0) { $o['EntityType']    = $et }
    if ($lo.Length -gt 0) { $o['LastOrOrgName'] = $lo }
    if ($fi.Length -gt 0) { $o['FirstName']     = $fi }
    if ($mi.Length -gt 0) { $o['MiddleName']    = $mi }
    if ($pr.Length -gt 0) { $o['NamePrefix']    = $pr }
    if ($su.Length -gt 0) { $o['NameSuffix']    = $su }
    if ($iq.Length -gt 0) { $o['IdQualifier']   = $iq }
    if ($id.Length -gt 0) { $o['Id']            = $id }

    $formatted = if ($et -eq '2' -or $fi.Length -eq 0) {
        $lo
    } else {
        $fn = "$lo, $fi"
        if ($mi.Length -gt 0) { $fn = "$fn $mi" }
        if ($su.Length -gt 0) { $fn = "$fn $su" }
        $fn
    }
    if ($formatted.Length -gt 0) { $o['FormattedName'] = $formatted }

    return $o
}

function Apply-X12N3Sparse {
    param(
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [string[]]$Parts
    )
    if ($null -eq $Target -or $null -eq $Parts) { return }
    $plen = $Parts.Length
    if ($plen -gt 1) { $a1 = $Parts[1].Trim(); if ($a1.Length -gt 0) { $Target['Address1'] = $a1 } }
    if ($plen -gt 2) { $a2 = $Parts[2].Trim(); if ($a2.Length -gt 0) { $Target['Address2'] = $a2 } }
}

function Apply-X12N4Sparse {
    param(
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [string[]]$Parts
    )
    if ($null -eq $Target -or $null -eq $Parts) { return }
    $plen = $Parts.Length
    if ($plen -gt 1) { $v = $Parts[1].Trim(); if ($v.Length -gt 0) { $Target['City']               = $v } }
    if ($plen -gt 2) { $v = $Parts[2].Trim(); if ($v.Length -gt 0) { $Target['State']              = $v } }
    if ($plen -gt 3) { $v = $Parts[3].Trim(); if ($v.Length -gt 0) { $Target['Zip']                = $v } }
    if ($plen -gt 4) { $v = $Parts[4].Trim(); if ($v.Length -gt 0) { $Target['CountryCode']        = $v } }
    if ($plen -gt 7) { $v = $Parts[7].Trim(); if ($v.Length -gt 0) { $Target['CountrySubdivision'] = $v } }
}

function Parse-X12PerSparse {
    param([string[]]$Parts)
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $o = [ordered]@{}
    if ($plen -gt 1) { $v = $Parts[1].Trim(); if ($v.Length -gt 0) { $o['ContactFunction'] = $v } }
    if ($plen -gt 2) { $v = $Parts[2].Trim(); if ($v.Length -gt 0) { $o['ContactName']     = $v } }
    $comms = [System.Collections.Generic.List[object]]::new()
    for ($ci = 3; $ci -le 7; $ci += 2) {
        $q = if ($plen -gt $ci) { $Parts[$ci].Trim() } else { '' }
        $v = if ($plen -gt ($ci + 1)) { $Parts[$ci + 1].Trim() } else { '' }
        if ($q.Length -gt 0 -or $v.Length -gt 0) {
            $comms.Add([ordered]@{ Qualifier = $q; Number = $v })
        }
    }
    if ($comms.Count -gt 0) { $o['Communications'] = $comms.ToArray() }
    return $o
}

function Parse-X12RefSparse {
    param([string[]]$Parts)
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $v = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $o = [ordered]@{
        Qualifier = $q
        Label     = $(if ($script:X12RefQualifierMap.ContainsKey($q)) { $script:X12RefQualifierMap[$q] } else { $q })
        Value     = $v
    }
    if ($plen -gt 3) { $d = $Parts[3].Trim(); if ($d.Length -gt 0) { $o['Description'] = $d } }
    return $o
}

function Parse-X12DtpSparse {
    param([string[]]$Parts)
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $q = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $f = if ($plen -gt 2) { $Parts[2].Trim() } else { '' }
    $v = if ($plen -gt 3) { $Parts[3].Trim() } else { '' }
    $fmt = if ($v.Length -eq 8) { "$($v.Substring(4,2))/$($v.Substring(6,2))/$($v.Substring(0,4))" } else { (ConvertFrom-X12Date -Value $v) }
    return [ordered]@{
        Qualifier = $q
        Label     = $(if ($script:X12DtpQualifierMap.ContainsKey($q)) { $script:X12DtpQualifierMap[$q] } else { $q })
        Format    = $f
        RawValue  = $v
        Formatted = $fmt
    }
}

function Parse-X12AmtSparse {
    param([string[]]$Parts)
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

function Parse-X12CasSparse {
    param([string[]]$Parts)
    $plen = if ($null -ne $Parts) { $Parts.Length } else { 0 }
    $grp  = if ($plen -gt 1) { $Parts[1].Trim() } else { '' }
    $gLbl = if ($script:X12CasGroupMap.ContainsKey($grp)) { $script:X12CasGroupMap[$grp] } else { $grp }
    $invC = [System.Globalization.CultureInfo]::InvariantCulture
    $nSty = [System.Globalization.NumberStyles]::Float
    $items = [System.Collections.Generic.List[object]]::new()
    # CAS carries up to 6 (Reason, Amount, Quantity) triplets: (2,3,4), (5,6,7), (8,9,10), (11,12,13), (14,15,16), (17,18,19)
    for ($idx = 2; $idx -lt $plen; $idx += 3) {
        $reason = $Parts[$idx].Trim()
        $amtRaw = if (($idx + 1) -lt $plen) { $Parts[$idx + 1].Trim() } else { '' }
        $qtyRaw = if (($idx + 2) -lt $plen) { $Parts[$idx + 2].Trim() } else { '' }
        if ($reason.Length -eq 0 -and $amtRaw.Length -eq 0) { continue }
        $amt = [decimal]0
        if ($amtRaw.Length -gt 0) { [void][decimal]::TryParse($amtRaw, $nSty, $invC, [ref]$amt) }
        $adj = [ordered]@{
            GroupCode  = $grp
            GroupLabel = $gLbl
            ReasonCode = $reason
            Amount     = $amt
        }
        if ($qtyRaw.Length -gt 0) { $adj['Quantity'] = $qtyRaw }
        $items.Add($adj)
    }
    return $items.ToArray()
}

function Add-ListProp {
    param(
        [System.Collections.Specialized.OrderedDictionary]$Target,
        [string]$Name,
        $Item
    )
    if (-not $Target.Contains($Name)) {
        $Target[$Name] = [System.Collections.Generic.List[object]]::new()
    }
    $Target[$Name].Add($Item)
}

function Parse-X12PatSparse {
    param([string[]]$Parts)
    $o = [ordered]@{}
    $rel = Get-X12Element $Parts 1
    if ($rel) {
        $o['RelationshipCode']  = $rel
        $o['RelationshipLabel'] = Get-X12RelationshipLabel $rel
    }
    $deathDate = Get-X12Element $Parts 6
    if ($deathDate) {
        $o['DeathDateRaw'] = $deathDate
        $o['DeathDate']    = ConvertFrom-X12Date $deathDate
    }
    Set-SparseProp $o 'WeightUnit'         (Get-X12Element $Parts 7)
    Set-SparseProp $o 'Weight'             (Get-X12Element $Parts 8)
    Set-SparseProp $o 'PregnancyIndicator' (Get-X12Element $Parts 9)
    return $o
}

function Parse-X12SbrSparse {
    param([string[]]$Parts)
    $o = [ordered]@{}
    $seq = Get-X12Element $Parts 1
    if ($seq) {
        $o['PayerSequenceCode']  = $seq
        $o['PayerSequenceLabel'] = Get-X12PayerSequenceLabel $seq
    }
    $rel = Get-X12Element $Parts 2
    if ($rel) {
        $o['RelationshipCode']  = $rel
        $o['RelationshipLabel'] = Get-X12RelationshipLabel $rel
    }
    Set-SparseProp $o 'GroupOrPolicyNumber' (Get-X12Element $Parts 3)
    Set-SparseProp $o 'GroupOrPlanName'     (Get-X12Element $Parts 4)
    Set-SparseProp $o 'InsuranceTypeCode'   (Get-X12Element $Parts 5)
    $cfi = Get-X12Element $Parts 9
    if ($cfi) {
        $o['ClaimFilingCode']  = $cfi
        $o['ClaimFilingLabel'] = Get-X12ClaimFilingLabel $cfi
    }
    return $o
}

#endregion

#region Tier 1: Fast Streaming 837P Indexer

function ConvertFrom-X12837PIndex {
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

    $claims   = [System.Collections.Generic.List[object]]::new()
    $warnings = [System.Collections.Generic.List[string]]::new()

    if ($typeInfo.FileType -ne '837P') {
        $warnings.Add("Expected 837P file, detected '$($typeInfo.FileType)' (Guide: '$($typeInfo.ImplementationGuide)').")
    }
    if (-not $envCheck.IsValid) {
        foreach ($err in $envCheck.Errors) {
            $warnings.Add("Envelope: $err")
        }
    }

    # State variables (reset on boundaries)
    $loop = 'INIT'
    $stCtrl = ''
    $isaSegIdx = 0
    $gsSegIdx  = -1
    $headerStartSeg = -1
    $headerEndSeg   = -1
    $isaControlNo   = ''
    $isaDate        = ''
    $isaSenderId    = ''
    $isaReceiverId  = ''

    # Fast culture-invariant decimal & lookup refs (avoids per-segment CmdletBinding overhead)
    $invCulture   = [System.Globalization.CultureInfo]::InvariantCulture
    $numStyle     = [System.Globalization.NumberStyles]::Float
    $freqMap      = $script:X12FrequencyCodeMap
    $relMap       = $script:X12RelationshipMap
    $payerSeqMap  = $script:X12PayerSequenceMap

    # Billing Provider (2000A)
    $bpStartSeg = -1
    $bpEndSeg   = -1
    $bpName     = ''
    $bpNpi      = ''
    $bpTaxId    = ''

    # Subscriber (2000B)
    $subStartSeg   = -1
    $subEndSeg     = -1
    $subFilingCode = ''
    $subRelCode    = ''
    $subCfiCode    = ''
    $subName       = ''
    $subMemberId   = ''
    $payerName     = ''
    $payerId       = ''

    # Patient (2000C, optional)
    $patStartSeg   = -1
    $patEndSeg     = -1
    $patName       = ''
    $patRelCode    = ''
    $hasDistinctPatient = $false

    # Active Claim (2300)
    $claimCounter = 0
    $totalLines   = 0
    $totalCharges = [decimal]0

    # Dedicated function (NOT a dot-sourced scriptblock with return!)
    function Finalize-CurrentClaim {
        param([int]$EndSegIndex)
        $c = $script:Active837Claim
        if ($null -eq $c) { return }

        $c.EndSegIndex = $EndSegIndex

        # Finalize DOS range using fast .NET Array.Sort (no PowerShell Sort-Object pipeline)
        $dosArray = $c._LineDosIso.ToArray()
        if ($dosArray.Length -gt 0) {
            if ($dosArray.Length -gt 1) {
                [System.Array]::Sort([System.Array]$dosArray, [System.StringComparer]::Ordinal)
            }
            $firstIso = $dosArray[0]
            $lastIso  = $dosArray[$dosArray.Length - 1]
            $c.EarliestDosIso = $firstIso
            $c.EarliestDos = if ($firstIso.Length -eq 10) { "$($firstIso.Substring(5,2))/$($firstIso.Substring(8,2))/$($firstIso.Substring(0,4))" } else { $firstIso }
            $c.LatestDos   = if ($lastIso.Length -eq 10)  { "$($lastIso.Substring(5,2))/$($lastIso.Substring(8,2))/$($lastIso.Substring(0,4))" } else { $lastIso }
        }
        $c.LineDosList    = $c._LineDosDisplay.ToArray()
        $c.ProcedureCodes = $c._Procedures.ToArray()
        $c.ServiceLineCount = $c._LineCount

        # ICN display rule per requirements: only shown in grid/view when FrequencyCode != '1'
        if ($c.FrequencyCode -ne '1' -and -not [string]::IsNullOrWhiteSpace($c.ICN)) {
            $c.DisplayICN = $c.ICN
        }

        if ($c._Remarks.Count -gt 0) {
            $c.HasRemarks = $true
            $joined = ($c._Remarks.ToArray()) -join ' | '
            $c.RemarksPreview = if ($joined.Length -gt 120) { $joined.Substring(0, 120) + '...' } else { $joined }
        }

        # Build clean serializable summary object (strip underscore scratch lists)
        $summary = [PSCustomObject]@{
            FileId                  = $c.FileId
            FileName                = $c.FileName
            FileType                = '837P'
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
            PatientRelationshipCode = $c.PatientRelationshipCode
            PatientRelationship     = $c.PatientRelationship
            PayerName               = $c.PayerName
            PayerId                 = $c.PayerId
            FilingOrderCode         = $c.FilingOrderCode
            FilingOrder             = $c.FilingOrder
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
            CobPayerCount           = $c.CobPayerCount
            IsSecondaryOrHigher     = $c.IsSecondaryOrHigher
            HasRemarks              = $c.HasRemarks
            RemarksPreview          = $c.RemarksPreview
            # Segment slice pointers for instant Tier 2 extraction
            IsaSegIdx               = $c.IsaSegIdx
            GsSegIdx                = $c.GsSegIdx
            HeaderStartSeg          = $c.HeaderStartSeg
            HeaderEndSeg            = $c.HeaderEndSeg
            ProviderStartSeg        = $c.ProviderStartSeg
            ProviderEndSeg          = $c.ProviderEndSeg
            SubscriberStartSeg      = $c.SubscriberStartSeg
            SubscriberEndSeg        = $c.SubscriberEndSeg
            PatientStartSeg         = $c.PatientStartSeg
            PatientEndSeg           = $c.PatientEndSeg
            StartSegIndex           = $c.StartSegIndex
            EndSegIndex             = $c.EndSegIndex
        }

        $claims.Add($summary)
        $script:Active837Claim = $null
    }

    $script:Active837Claim = $null
    $segCount = $segments.Length

    for ($i = 0; $i -lt $segCount; $i++) {
        $seg = $segments[$i]
        $sepPos = $seg.IndexOf($es)
        if ($sepPos -lt 1) { continue }
        $tag = $seg.Substring(0, $sepPos)

        switch ($tag) {
            'ISA' {
                Finalize-CurrentClaim -EndSegIndex ($i - 1)
                $isaSegIdx = $i
                $loop = 'ISA'
                $p = $seg.Split($es)
                $pl = $p.Length
                if ([string]::IsNullOrEmpty($isaControlNo)) {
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
                Finalize-CurrentClaim -EndSegIndex ($i - 1)
                $gsSegIdx = $i
                $loop = 'GS'
            }
            'ST' {
                Finalize-CurrentClaim -EndSegIndex ($i - 1)
                $p = $seg.Split($es)
                $stCtrl = if ($p.Length -gt 2) { $p[2].Trim() } else { '' }
                $headerStartSeg = $i
                $headerEndSeg   = $i
                $bpStartSeg = -1; $bpEndSeg = -1
                $subStartSeg = -1; $subEndSeg = -1
                $patStartSeg = -1; $patEndSeg = -1
                $loop = 'HEADER'
            }
            'SE' {
                Finalize-CurrentClaim -EndSegIndex ($i - 1)
                $loop = 'SE'
            }
            'HL' {
                Finalize-CurrentClaim -EndSegIndex ($i - 1)
                $p = $seg.Split($es)
                $hlLevel = if ($p.Length -gt 3) { $p[3].Trim() } else { '' }

                if ($loop -eq 'HEADER' -or $loop -eq '1000A' -or $loop -eq '1000B') {
                    $headerEndSeg = $i - 1
                }
                if ($bpStartSeg -ge 0 -and $bpEndSeg -lt $bpStartSeg) { $bpEndSeg = $i - 1 }
                if ($subStartSeg -ge 0 -and $subEndSeg -lt $subStartSeg) { $subEndSeg = $i - 1 }
                if ($patStartSeg -ge 0 -and $patEndSeg -lt $patStartSeg) { $patEndSeg = $i - 1 }

                switch ($hlLevel) {
                    '20' {
                        $loop = '2000A'
                        $bpStartSeg = $i; $bpEndSeg = -1
                        $bpName = ''; $bpNpi = ''; $bpTaxId = ''
                        $subStartSeg = -1; $subEndSeg = -1
                        $patStartSeg = -1; $patEndSeg = -1
                        $hasDistinctPatient = $false
                    }
                    '22' {
                        $loop = '2000B'
                        $subStartSeg = $i; $subEndSeg = -1
                        $subFilingCode = ''; $subRelCode = ''; $subCfiCode = ''
                        $subName = ''; $subMemberId = ''
                        $payerName = ''; $payerId = ''
                        $patStartSeg = -1; $patEndSeg = -1
                        $patName = ''; $patRelCode = ''
                        $hasDistinctPatient = $false
                    }
                    '23' {
                        $loop = '2000C'
                        $patStartSeg = $i; $patEndSeg = -1
                        $patName = ''; $patRelCode = ''
                        $hasDistinctPatient = $true
                    }
                    default {
                        $warnings.Add("Seg #$i : Unexpected HL level code '$hlLevel'.")
                    }
                }
            }
            'SBR' {
                if ($null -eq $script:Active837Claim) {
                    $p = $seg.Split($es)
                    $pl = $p.Length
                    $subFilingCode = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                    $subRelCode    = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                    $subCfiCode    = if ($pl -gt 9) { $p[9].Trim() } else { '' }
                } else {
                    $loop = '2320'
                    $script:Active837Claim.HasCob = $true
                    $script:Active837Claim.CobPayerCount++
                }
            }
            'PAT' {
                if ($loop -eq '2000C') {
                    $p = $seg.Split($es)
                    $patRelCode = if ($p.Length -gt 1) { $p[1].Trim() } else { '' }
                }
            }
            'NM1' {
                $p = $seg.Split($es)
                $pl = $p.Length
                $entCode = if ($pl -gt 1) { $p[1].Trim() } else { '' }

                if ($entCode.Length -eq 0) {
                    $warnings.Add("Seg #$i : Blank NM101 entity code tolerated ($seg).")
                    if ($null -ne $script:Active837Claim) {
                        $loop = 'BLANK_NM1'
                    }
                    continue
                }

                if ($null -eq $script:Active837Claim) {
                    switch ($entCode) {
                        '41' { $loop = '1000A' }
                        '40' { $loop = '1000B' }
                        '85' {
                            $loop = '2010AA'
                            $et = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                            $lo = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            if ($et -eq '2') {
                                $bpName = $lo
                            } else {
                                $fi = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                                $mi = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                                $sf = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                                $bpName = $lo
                                if ($fi) { $bpName = "$bpName, $fi" }
                                if ($mi) { $bpName = "$bpName $mi" }
                                if ($sf) { $bpName = "$bpName $sf" }
                            }
                            if ($pl -gt 9 -and $p[8] -eq 'XX') { $bpNpi = $p[9].Trim() }
                        }
                        '87' { $loop = '2010AB' }
                        'IL' {
                            $loop = '2010BA'
                            $et = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                            $lo = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            if ($et -eq '2') {
                                $subName = $lo
                            } else {
                                $fi = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                                $mi = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                                $sf = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                                $subName = $lo
                                if ($fi) { $subName = "$subName, $fi" }
                                if ($mi) { $subName = "$subName $mi" }
                                if ($sf) { $subName = "$subName $sf" }
                            }
                            $subMemberId = if ($pl -gt 9) { $p[9].Trim() } else { '' }
                        }
                        'PR' {
                            $loop = '2010BB'
                            $payerName = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            $payerId   = if ($pl -gt 9) { $p[9].Trim() } else { '' }
                        }
                        'QC' {
                            $loop = '2010CA'
                            $et = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                            $lo = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            if ($et -eq '2') {
                                $patName = $lo
                            } else {
                                $fi = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                                $mi = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                                $sf = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                                $patName = $lo
                                if ($fi) { $patName = "$patName, $fi" }
                                if ($mi) { $patName = "$patName $mi" }
                                if ($sf) { $patName = "$patName $sf" }
                            }
                        }
                    }
                } else {
                    # Inside Claim (2300/2310/2320/2330/2400/2420)
                    if ($loop -eq '2320' -or $loop -eq '2330A' -or $loop -eq '2330B') {
                        if ($entCode -eq 'IL') { $loop = '2330A' }
                        elseif ($entCode -eq 'PR') { $loop = '2330B' }
                    } elseif ($loop.StartsWith('24')) {
                        if ($entCode -eq '82' -and $script:Active837Claim.RenderingProviderName.Length -eq 0) {
                            $et = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                            $lo = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            if ($et -eq '2') {
                                $script:Active837Claim.RenderingProviderName = $lo
                            } else {
                                $fi = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                                $mi = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                                $sf = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                                $rn = $lo
                                if ($fi) { $rn = "$rn, $fi" }
                                if ($mi) { $rn = "$rn $mi" }
                                if ($sf) { $rn = "$rn $sf" }
                                $script:Active837Claim.RenderingProviderName = $rn
                            }
                        }
                    } else {
                        if ($entCode -eq '82') {
                            $loop = '2310B'
                            $et = if ($pl -gt 2) { $p[2].Trim() } else { '' }
                            $lo = if ($pl -gt 3) { $p[3].Trim() } else { '' }
                            if ($et -eq '2') {
                                $script:Active837Claim.RenderingProviderName = $lo
                            } else {
                                $fi = if ($pl -gt 4) { $p[4].Trim() } else { '' }
                                $mi = if ($pl -gt 5) { $p[5].Trim() } else { '' }
                                $sf = if ($pl -gt 7) { $p[7].Trim() } else { '' }
                                $rn = $lo
                                if ($fi) { $rn = "$rn, $fi" }
                                if ($mi) { $rn = "$rn $mi" }
                                if ($sf) { $rn = "$rn $sf" }
                                $script:Active837Claim.RenderingProviderName = $rn
                            }
                        } elseif ($entCode -eq 'DN') { $loop = '2310A' }
                        elseif ($entCode -eq '77')   { $loop = '2310C' }
                        elseif ($entCode -eq 'DQ')   { $loop = '2310D' }
                    }
                }
            }
            'REF' {
                if ($null -eq $script:Active837Claim) {
                    if ($loop -eq '2010AA') {
                        $p = $seg.Split($es)
                        if ($p.Length -gt 2) {
                            $refQ = $p[1].Trim()
                            if ($refQ -eq 'EI' -or $refQ -eq 'SY') {
                                $bpTaxId = $p[2].Trim()
                            }
                        }
                    }
                } elseif ($loop -eq '2300') {
                    $p = $seg.Split($es)
                    if ($p.Length -gt 2 -and $p[1].Trim() -eq 'F8') {
                        $script:Active837Claim.ICN = $p[2].Trim()
                    }
                }
            }
            'CLM' {
                Finalize-CurrentClaim -EndSegIndex ($i - 1)

                if ($bpStartSeg -ge 0 -and $bpEndSeg -lt $bpStartSeg)   { $bpEndSeg = $i - 1 }
                if ($subStartSeg -ge 0 -and $subEndSeg -lt $subStartSeg) { $subEndSeg = $i - 1 }
                if ($patStartSeg -ge 0 -and $patEndSeg -lt $patStartSeg) { $patEndSeg = $i - 1 }

                $claimCounter++
                $loop = '2300'

                $p = $seg.Split($es)
                $pl = $p.Length
                $invoice = if ($pl -gt 1) { $p[1].Trim() } else { '' }
                [decimal]$chgAmt = 0
                if ($pl -gt 2 -and $p[2].Length -gt 0) {
                    [void][decimal]::TryParse($p[2].Trim(), $numStyle, $invCulture, [ref]$chgAmt)
                }
                $posCode = ''; $freqCode = ''
                if ($pl -gt 5 -and $p[5].Length -gt 0) {
                    $clm05 = $p[5].Split($cs)
                    if ($clm05.Length -gt 0) { $posCode  = $clm05[0] }
                    if ($clm05.Length -gt 2) { $freqCode = $clm05[2] }
                }

                $totalCharges += $chgAmt

                $effPatientName = if ($hasDistinctPatient -and $patName) { $patName } else { $subName }
                $effRelCode     = if ($hasDistinctPatient -and $patRelCode) { $patRelCode } elseif ($subRelCode) { $subRelCode } else { '18' }

                $freqLbl = if ($freqMap.ContainsKey($freqCode)) { $freqMap[$freqCode] } else { $freqCode }
                $relLbl  = if ($relMap.ContainsKey($effRelCode)) { $relMap[$effRelCode] } else { $effRelCode }
                $filLbl  = if ($payerSeqMap.ContainsKey($subFilingCode)) { $payerSeqMap[$subFilingCode] } else { $subFilingCode }

                $script:Active837Claim = [PSCustomObject]@{
                    FileId                  = $fileId
                    FileName                = $X12File.FileName
                    TransactionControlNo    = $stCtrl
                    ClaimIndex              = $claimCounter
                    Invoice                 = $invoice
                    TotalCharge             = $chgAmt
                    PlaceOfService          = $posCode
                    FrequencyCode           = $freqCode
                    FrequencyLabel          = $freqLbl
                    ICN                     = ''
                    DisplayICN              = ''
                    PatientName             = $effPatientName
                    MemberName              = $subName
                    MemberId                = $subMemberId
                    PatientRelationshipCode = $effRelCode
                    PatientRelationship     = $relLbl
                    PayerName               = $payerName
                    PayerId                 = $payerId
                    FilingOrderCode         = $subFilingCode
                    FilingOrder             = $filLbl
                    ClaimFilingIndicator    = $subCfiCode
                    BillingProviderName     = $bpName
                    BillingProviderNpi      = $bpNpi
                    BillingProviderTaxId    = $bpTaxId
                    RenderingProviderName   = ''
                    ServiceLineCount        = 0
                    EarliestDos             = ''
                    EarliestDosIso          = ''
                    LatestDos               = ''
                    LineDosList             = @()
                    ProcedureCodes          = @()
                    HasCob                  = $false
                    CobPayerCount           = 0
                    IsSecondaryOrHigher     = ($subFilingCode -ne '' -and $subFilingCode -ne 'P')
                    HasRemarks              = $false
                    RemarksPreview          = ''
                    IsaSegIdx               = $isaSegIdx
                    GsSegIdx                = $gsSegIdx
                    HeaderStartSeg          = $headerStartSeg
                    HeaderEndSeg            = $headerEndSeg
                    ProviderStartSeg        = $bpStartSeg
                    ProviderEndSeg          = $bpEndSeg
                    SubscriberStartSeg      = $subStartSeg
                    SubscriberEndSeg        = $subEndSeg
                    PatientStartSeg         = $patStartSeg
                    PatientEndSeg           = $patEndSeg
                    StartSegIndex           = $i
                    EndSegIndex             = $i
                    _LineCount              = 0
                    _LineDosIso             = [System.Collections.Generic.List[string]]::new()
                    _LineDosDisplay         = [System.Collections.Generic.List[string]]::new()
                    _Procedures             = [System.Collections.Generic.List[string]]::new()
                    _Remarks                = [System.Collections.Generic.List[string]]::new()
                }
            }
            'NTE' {
                if ($null -ne $script:Active837Claim) {
                    $p = $seg.Split($es)
                    if ($p.Length -gt 2) {
                        $txt = $p[2].Trim()
                        if ($txt.Length -gt 0) { $script:Active837Claim._Remarks.Add($txt) }
                    }
                }
            }
            'LX' {
                if ($null -ne $script:Active837Claim) {
                    $loop = '2400'
                    $script:Active837Claim._LineCount++
                    $totalLines++
                }
            }
            'SV1' {
                if ($null -ne $script:Active837Claim) {
                    $loop = '2400'
                    $p = $seg.Split($es)
                    if ($p.Length -gt 1 -and $p[1].Length -gt 0) {
                        $sv101 = $p[1].Split($cs)
                        if ($sv101.Length -gt 1 -and $sv101[1].Length -gt 0) {
                            $script:Active837Claim._Procedures.Add($sv101[1])
                        }
                    }
                }
            }
            'DTP' {
                if ($null -ne $script:Active837Claim -and $loop.StartsWith('24')) {
                    $p = $seg.Split($es)
                    if ($p.Length -gt 3 -and $p[1].Trim() -eq '472') {
                        $rawDate = $p[3].Trim()
                        if ($rawDate.Length -eq 8) {
                            $yr = $rawDate.Substring(0, 4)
                            $mo = $rawDate.Substring(4, 2)
                            $dy = $rawDate.Substring(6, 2)
                            $script:Active837Claim._LineDosDisplay.Add("$mo/$dy/$yr")
                            $script:Active837Claim._LineDosIso.Add("$yr-$mo-$dy")
                        } elseif ($rawDate.Length -gt 0) {
                            $script:Active837Claim._LineDosDisplay.Add((ConvertFrom-X12Date $rawDate))
                            $script:Active837Claim._LineDosIso.Add((ConvertTo-X12IsoDate $rawDate))
                        }
                    }
                }
            }
        }
    }

    # Close trailing claim if file ended without SE
    Finalize-CurrentClaim -EndSegIndex ($segCount - 1)

    return [PSCustomObject]@{
        FileId           = $fileId
        FilePath         = $X12File.FilePath
        FileName         = $X12File.FileName
        FileSize         = $X12File.FileSize
        FileHash         = $X12File.FileHash
        FileType         = $typeInfo.FileType
        FileTypeInfo     = $typeInfo
        IsaControlNo     = $isaControlNo
        IsaDate          = $isaDate
        IsaSenderId      = $isaSenderId
        IsaReceiverId    = $isaReceiverId
        Delimiters       = $delims
        EnvelopeCheck    = $envCheck
        SegmentCount     = $segCount
        ClaimCount       = $claims.Count
        LineCount        = $totalLines
        TotalCharges     = $totalCharges
        Warnings         = $warnings.ToArray()
        Claims           = $claims.ToArray()
    }
}

#endregion

#region Tier 2: Full On-Demand Sparse 837P Claim Extractor

function ConvertFrom-X12837PClaimDetail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$ClaimSummary,
        [Parameter(Mandatory)]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters
    )

    $es = $Delimiters.ElementSeparator[0]
    $cs = $Delimiters.ComponentSeparator[0]

    # Collect the exact ordered segment indices belonging to this claim's full context
    $sliceList = [System.Collections.Generic.List[string]]::new()
    $claimRawList = [System.Collections.Generic.List[string]]::new()

    if ($ClaimSummary.IsaSegIdx -ge 0 -and $ClaimSummary.IsaSegIdx -lt $Segments.Length) {
        $sliceList.Add($Segments[$ClaimSummary.IsaSegIdx])
    }
    if ($ClaimSummary.GsSegIdx -ge 0 -and $ClaimSummary.GsSegIdx -lt $Segments.Length) {
        $sliceList.Add($Segments[$ClaimSummary.GsSegIdx])
    }

    $ranges = @(
        @($ClaimSummary.HeaderStartSeg,     $ClaimSummary.HeaderEndSeg,     $false),
        @($ClaimSummary.ProviderStartSeg,   $ClaimSummary.ProviderEndSeg,   $false),
        @($ClaimSummary.SubscriberStartSeg, $ClaimSummary.SubscriberEndSeg, $false),
        @($ClaimSummary.PatientStartSeg,    $ClaimSummary.PatientEndSeg,    $false),
        @($ClaimSummary.StartSegIndex,      $ClaimSummary.EndSegIndex,      $true)
    )

    foreach ($r in $ranges) {
        $sIdx = [int]$r[0]
        $eIdx = [int]$r[1]
        $isClaimBody = [bool]$r[2]
        if ($sIdx -lt 0 -or $eIdx -lt $sIdx) { continue }
        $eClamped = [Math]::Min($eIdx, $Segments.Length - 1)
        for ($k = $sIdx; $k -le $eClamped; $k++) {
            $segText = $Segments[$k]
            $sliceList.Add($segText)
            if ($isClaimBody) {
                $claimRawList.Add($segText)
            }
        }
    }

    # Build sparse full detail tree
    $envelope        = [ordered]@{}
    $submitter       = [ordered]@{}
    $receiver        = [ordered]@{}
    $billingProvider = [ordered]@{}
    $payToProvider   = [ordered]@{}
    $subscriber      = [ordered]@{}
    $payer           = [ordered]@{}
    $patient         = [ordered]@{}
    $claim           = [ordered]@{}
    $claimProviders  = [ordered]@{}
    $cobList         = [System.Collections.Generic.List[object]]::new()
    $serviceLines    = [System.Collections.Generic.List[object]]::new()
    $blankEntities   = [System.Collections.Generic.List[object]]::new()
    $diagnoses       = [System.Collections.Generic.List[object]]::new()

    $loop = 'INIT'
    $activeEntity = $null
    $activeCob    = $null
    $activeLine   = $null
    $activeLineAdj = $null
    $inClaim      = $false

    foreach ($seg in $sliceList) {
        $sepPos = $seg.IndexOf($es)
        if ($sepPos -lt 1) { continue }
        $tag = $seg.Substring(0, $sepPos)
        $p   = $seg.Split($es)

        switch ($tag) {
            'ISA' {
                Set-SparseProp $envelope 'SenderQualifier'      (Get-X12Element $p 5).Trim()
                Set-SparseProp $envelope 'SenderId'             (Get-X12Element $p 6).Trim()
                Set-SparseProp $envelope 'ReceiverQualifier'    (Get-X12Element $p 7).Trim()
                Set-SparseProp $envelope 'ReceiverId'           (Get-X12Element $p 8).Trim()
                Set-SparseProp $envelope 'InterchangeDate'      (ConvertFrom-X12Date (Get-X12Element $p 9))
                Set-SparseProp $envelope 'InterchangeTime'      (Get-X12Element $p 10).Trim()
                Set-SparseProp $envelope 'InterchangeVersion'   (Get-X12Element $p 12).Trim()
                Set-SparseProp $envelope 'InterchangeControlNo' (Get-X12Element $p 13).Trim()
                Set-SparseProp $envelope 'UsageIndicator'       (Get-X12Element $p 15).Trim()
            }
            'GS' {
                Set-SparseProp $envelope 'AppSenderCode'   (Get-X12Element $p 2).Trim()
                Set-SparseProp $envelope 'AppReceiverCode' (Get-X12Element $p 3).Trim()
                Set-SparseProp $envelope 'GroupDate'       (ConvertFrom-X12Date (Get-X12Element $p 4))
                Set-SparseProp $envelope 'GroupTime'       (Get-X12Element $p 5).Trim()
                Set-SparseProp $envelope 'GroupControlNo'  (Get-X12Element $p 6).Trim()
                Set-SparseProp $envelope 'VersionCode'     (Get-X12Element $p 8).Trim()
            }
            'ST' {
                Set-SparseProp $envelope 'TransactionSetCode'   (Get-X12Element $p 1).Trim()
                Set-SparseProp $envelope 'TransactionControlNo' (Get-X12Element $p 2).Trim()
                Set-SparseProp $envelope 'ImplementationRef'    (Get-X12Element $p 3).Trim()
            }
            'BHT' {
                Set-SparseProp $envelope 'BhtPurpose'    (Get-X12Element $p 2).Trim()
                Set-SparseProp $envelope 'BhtRefId'      (Get-X12Element $p 3).Trim()
                Set-SparseProp $envelope 'BhtCreateDate' (ConvertFrom-X12Date (Get-X12Element $p 4))
                Set-SparseProp $envelope 'BhtCreateTime' (Get-X12Element $p 5).Trim()
                Set-SparseProp $envelope 'BhtTypeCode'   (Get-X12Element $p 6).Trim()
            }
            'HL' {
                $lvl = (Get-X12Element $p 3).Trim()
                switch ($lvl) {
                    '20' { $loop = '2000A'; $activeEntity = $billingProvider }
                    '22' { $loop = '2000B'; $activeEntity = $subscriber }
                    '23' { $loop = '2000C'; $activeEntity = $patient }
                }
            }
            'PRV' {
                $prvObj = [ordered]@{}
                Set-SparseProp $prvObj 'ProviderCode' (Get-X12Element $p 1)
                Set-SparseProp $prvObj 'Qualifier'    (Get-X12Element $p 2)
                Set-SparseProp $prvObj 'TaxonomyCode' (Get-X12Element $p 3)
                if ($null -ne $activeEntity) {
                    $activeEntity['Specialty'] = $prvObj
                }
            }
            'SBR' {
                $sbrObj = Parse-X12SbrSparse -Parts $p
                if (-not $inClaim) {
                    $subscriber['SBR'] = $sbrObj
                } else {
                    $loop = '2320'
                    $activeCob = [ordered]@{ SBR = $sbrObj }
                    $cobList.Add($activeCob)
                    $activeEntity = $activeCob
                }
            }
            'PAT' {
                $patObj = Parse-X12PatSparse -Parts $p
                if ($patObj.Count -gt 0) {
                    if ($loop -eq '2000C') {
                        $patient['PAT'] = $patObj
                    } else {
                        $subscriber['PAT'] = $patObj
                    }
                }
            }
            'OI' {
                if ($null -ne $activeCob) {
                    $oi = [ordered]@{}
                    Set-SparseProp $oi 'BenefitsAssignment'      (Get-X12Element $p 3)
                    Set-SparseProp $oi 'PatientSignatureSource'  (Get-X12Element $p 4)
                    Set-SparseProp $oi 'ReleaseOfInfo'           (Get-X12Element $p 6)
                    if ($oi.Count -gt 0) { $activeCob['OI'] = $oi }
                }
            }
            'MOA' {
                if ($null -ne $activeCob) {
                    $moa = [ordered]@{}
                    Set-SparseProp $moa 'ReimbursementRate' (Get-X12Element $p 1)
                    Set-SparseProp $moa 'HcpcsPayable'      (Get-X12Element $p 2)
                    $rems = [System.Collections.Generic.List[string]]::new()
                    for ($rIdx = 3; $rIdx -le 7; $rIdx++) {
                        $rc = (Get-X12Element $p $rIdx).Trim()
                        if ($rc) { $rems.Add($rc) }
                    }
                    if ($rems.Count -gt 0) { $moa['RemarkCodes'] = $rems.ToArray() }
                    Set-SparseProp $moa 'EsrdPayment'       (Get-X12Element $p 8)
                    Set-SparseProp $moa 'NonPayableProf'    (Get-X12Element $p 9)
                    if ($moa.Count -gt 0) { $activeCob['MOA'] = $moa }
                }
            }
            'DMG' {
                $dmg = [ordered]@{}
                $dobRaw = Get-X12Element $p 2
                if ($dobRaw) {
                    $dmg['BirthDateRaw'] = $dobRaw
                    $dmg['BirthDate']    = ConvertFrom-X12Date $dobRaw
                }
                Set-SparseProp $dmg 'Gender' (Get-X12Element $p 3)
                if ($dmg.Count -gt 0 -and $null -ne $activeEntity) {
                    $activeEntity['Demographics'] = $dmg
                }
            }
            'NM1' {
                $ent = (Get-X12Element $p 1).Trim()
                if ([string]::IsNullOrEmpty($ent)) {
                    $blankObj = Parse-X12Nm1Sparse -Parts $p -LoopName "$loop/BlankNM1"
                    $blankObj['RawSegment'] = $seg
                    $blankEntities.Add($blankObj)
                    $activeEntity = $blankObj
                    $loop = 'BLANK_NM1'
                    continue
                }

                if (-not $inClaim) {
                    switch ($ent) {
                        '41' {
                            $loop = '1000A'
                            $submitter = Parse-X12Nm1Sparse -Parts $p -LoopName '1000A'
                            $activeEntity = $submitter
                        }
                        '40' {
                            $loop = '1000B'
                            $receiver = Parse-X12Nm1Sparse -Parts $p -LoopName '1000B'
                            $activeEntity = $receiver
                        }
                        '85' {
                            $loop = '2010AA'
                            $nm = Parse-X12Nm1Sparse -Parts $p -LoopName '2010AA'
                            foreach ($k in $nm.Keys) { $billingProvider[$k] = $nm[$k] }
                            $activeEntity = $billingProvider
                        }
                        '87' {
                            $loop = '2010AB'
                            $payToProvider = Parse-X12Nm1Sparse -Parts $p -LoopName '2010AB'
                            $activeEntity = $payToProvider
                        }
                        'IL' {
                            $loop = '2010BA'
                            $nm = Parse-X12Nm1Sparse -Parts $p -LoopName '2010BA'
                            foreach ($k in $nm.Keys) { $subscriber[$k] = $nm[$k] }
                            $activeEntity = $subscriber
                        }
                        'PR' {
                            $loop = '2010BB'
                            $payer = Parse-X12Nm1Sparse -Parts $p -LoopName '2010BB'
                            $activeEntity = $payer
                        }
                        'QC' {
                            $loop = '2010CA'
                            $nm = Parse-X12Nm1Sparse -Parts $p -LoopName '2010CA'
                            foreach ($k in $nm.Keys) { $patient[$k] = $nm[$k] }
                            $activeEntity = $patient
                        }
                    }
                } elseif ($null -ne $activeLine) {
                    # Service-line level providers (2420A-H)
                    $lineRole = switch ($ent) {
                        '82' { 'RenderingProvider' }
                        'QB' { 'PurchasedServiceProvider' }
                        '77' { 'ServiceFacility' }
                        'DQ' { 'SupervisingProvider' }
                        'DK' { 'OrderingProvider' }
                        'DN' { 'ReferringProvider' }
                        'PQ' { 'AmbulancePickup' }
                        '45' { 'AmbulanceDropoff' }
                        default { "Provider_$ent" }
                    }
                    $loop = "2420_$ent"
                    $nm = Parse-X12Nm1Sparse -Parts $p -LoopName "2420/$lineRole"
                    if (-not $activeLine.Contains('Providers')) { $activeLine['Providers'] = [ordered]@{} }
                    $activeLine['Providers'][$lineRole] = $nm
                    $activeEntity = $nm
                } elseif ($null -ne $activeCob) {
                    # COB loops 2330A/2330B/2330C-G
                    if ($ent -eq 'IL') {
                        $loop = '2330A'
                        $nm = Parse-X12Nm1Sparse -Parts $p -LoopName '2330A'
                        $activeCob['OtherSubscriber'] = $nm
                        $activeEntity = $nm
                    } elseif ($ent -eq 'PR') {
                        $loop = '2330B'
                        $nm = Parse-X12Nm1Sparse -Parts $p -LoopName '2330B'
                        $activeCob['OtherPayer'] = $nm
                        $activeEntity = $nm
                    } else {
                        $loop = "2330_$ent"
                        $nm = Parse-X12Nm1Sparse -Parts $p -LoopName "2330/$ent"
                        Add-ListProp -Target $activeCob -Name 'OtherProviders' -Item $nm
                        $activeEntity = $nm
                    }
                } else {
                    # Claim-level providers (2310A-F)
                    $role = switch ($ent) {
                        'DN' { 'ReferringProvider' }
                        '82' { 'RenderingProvider' }
                        '77' { 'ServiceFacility' }
                        'DQ' { 'SupervisingProvider' }
                        'PQ' { 'AmbulancePickup' }
                        '45' { 'AmbulanceDropoff' }
                        default { "Provider_$ent" }
                    }
                    $loop = "2310_$ent"
                    $nm = Parse-X12Nm1Sparse -Parts $p -LoopName "2310/$role"
                    $claimProviders[$role] = $nm
                    $activeEntity = $nm
                }
            }
            'N3' {
                Apply-X12N3Sparse -Target $activeEntity -Parts $p
            }
            'N4' {
                Apply-X12N4Sparse -Target $activeEntity -Parts $p
            }
            'PER' {
                $perObj = Parse-X12PerSparse -Parts $p
                if ($null -ne $activeEntity) {
                    Add-ListProp -Target $activeEntity -Name 'Contacts' -Item $perObj
                }
            }
            'CLM' {
                $inClaim = $true
                $loop = '2300'
                $activeEntity = $claim
                $activeCob = $null
                $activeLine = $null

                $clm05 = (Get-X12Element $p 5).Split($cs)
                $pos   = Get-X12Element $clm05 0
                $facQ  = Get-X12Element $clm05 1
                $freq  = Get-X12Element $clm05 2

                $claim['Invoice']        = (Get-X12Element $p 1).Trim()
                $claim['TotalCharge']    = ConvertFrom-X12Decimal (Get-X12Element $p 2)
                Set-SparseProp $claim 'PlaceOfService'        $pos
                Set-SparseProp $claim 'FacilityCodeQualifier' $facQ
                Set-SparseProp $claim 'FrequencyCode'         $freq
                Set-SparseProp $claim 'FrequencyLabel'        (Get-X12FrequencyLabel $freq)
                Set-SparseProp $claim 'ProviderSignature'     (Get-X12Element $p 6)
                Set-SparseProp $claim 'AcceptAssignment'      (Get-X12Element $p 7)
                Set-SparseProp $claim 'BenefitsAssignment'    (Get-X12Element $p 8)
                Set-SparseProp $claim 'ReleaseOfInfo'         (Get-X12Element $p 9)
                Set-SparseProp $claim 'PatientSignatureSource'(Get-X12Element $p 10)

                $clm11Raw = Get-X12Element $p 11
                if (-not [string]::IsNullOrWhiteSpace($clm11Raw)) {
                    $c11 = $clm11Raw.Split($cs)
                    $causes = [System.Collections.Generic.List[string]]::new()
                    foreach ($idx11 in @(0,1,2)) {
                        $val11 = Get-X12Element $c11 $idx11
                        if ($val11) { $causes.Add($val11) }
                    }
                    if ($causes.Count -gt 0) { $claim['RelatedCauses'] = $causes.ToArray() }
                    Set-SparseProp $claim 'AutoAccidentState'   (Get-X12Element $c11 3)
                    Set-SparseProp $claim 'AutoAccidentCountry' (Get-X12Element $c11 4)
                }

                Set-SparseProp $claim 'SpecialProgramCode'    (Get-X12Element $p 12)
                Set-SparseProp $claim 'ParticipationAgreement'(Get-X12Element $p 16)
                Set-SparseProp $claim 'DelayReasonCode'       (Get-X12Element $p 20)
            }
            'HI' {
                # Can hold Diagnosis codes (ABK/BK/ABF/BF), Anesthesia (BP), Condition codes (BG)
                for ($hIdx = 1; $hIdx -lt $p.Length; $hIdx++) {
                    $comp = $p[$hIdx]
                    if ([string]::IsNullOrWhiteSpace($comp)) { continue }
                    $sub = $comp.Split($cs)
                    $q = Get-X12Element $sub 0
                    $code = Get-X12Element $sub 1
                    if ($q -in @('ABK','BK','ABF','BF')) {
                        $ptr = $diagnoses.Count + 1
                        $diagnoses.Add([ordered]@{
                            Pointer       = $ptr
                            Qualifier     = $q
                            RawCode       = $code
                            FormattedCode = (Format-X12IcdCode -Code $code -Qualifier $q)
                            IsPrincipal   = ($q -eq 'ABK' -or $q -eq 'BK')
                        })
                    } elseif ($q -eq 'BP') {
                        Add-ListProp -Target $claim -Name 'AnesthesiaProcedures' -Item $code
                    } elseif ($q -eq 'BG') {
                        Add-ListProp -Target $claim -Name 'ConditionCodes' -Item $code
                    } else {
                        Add-ListProp -Target $claim -Name 'OtherHiCodes' -Item ([ordered]@{ Qualifier = $q; Code = $code })
                    }
                }
            }
            'REF' {
                $refObj = Parse-X12RefSparse -Parts $p
                if ($null -ne $activeLine) {
                    if ($loop -like '2420_*' -and $null -ne $activeEntity) {
                        Add-ListProp -Target $activeEntity -Name 'References' -Item $refObj
                    } elseif ($loop -eq '2410' -and $activeLine.Contains('Drug')) {
                        Add-ListProp -Target $activeLine['Drug'] -Name 'References' -Item $refObj
                    } else {
                        Add-ListProp -Target $activeLine -Name 'References' -Item $refObj
                        if ($refObj.Qualifier -eq '6R') { $activeLine['LineControlNumber'] = $refObj.Value }
                    }
                } elseif ($null -ne $activeCob) {
                    if (($loop -eq '2330A' -or $loop -eq '2330B' -or $loop -like '2330_*') -and $null -ne $activeEntity) {
                        Add-ListProp -Target $activeEntity -Name 'References' -Item $refObj
                    } else {
                        Add-ListProp -Target $activeCob -Name 'References' -Item $refObj
                    }
                } elseif ($inClaim) {
                    if (($loop -like '2310_*' -or $loop -eq 'BLANK_NM1') -and $null -ne $activeEntity) {
                        Add-ListProp -Target $activeEntity -Name 'References' -Item $refObj
                    } else {
                        Add-ListProp -Target $claim -Name 'References' -Item $refObj
                        switch ($refObj.Qualifier) {
                            'F8' { $claim['ICN'] = $refObj.Value }
                            'EA' { $claim['MedicalRecordNumber'] = $refObj.Value }
                            'G1' { $claim['PriorAuthorization'] = $refObj.Value }
                            '9F' { $claim['ReferralNumber'] = $refObj.Value }
                            'X4' { $claim['CliaNumber'] = $refObj.Value }
                            'EW' { $claim['MammographyCertNumber'] = $refObj.Value }
                        }
                    }
                } elseif ($null -ne $activeEntity) {
                    Add-ListProp -Target $activeEntity -Name 'References' -Item $refObj
                }
            }
            'DTP' {
                $dtpObj = Parse-X12DtpSparse -Parts $p
                if ($null -ne $activeLineAdj) {
                    $activeLineAdj['AdjudicationDate'] = $dtpObj.Formatted
                    $activeLineAdj['AdjudicationDateRaw'] = $dtpObj.RawValue
                } elseif ($null -ne $activeLine) {
                    Add-ListProp -Target $activeLine -Name 'Dates' -Item $dtpObj
                    if ($dtpObj.Qualifier -eq '472') {
                        $activeLine['ServiceDate']    = $dtpObj.Formatted
                        $activeLine['ServiceDateRaw'] = $dtpObj.RawValue
                    }
                } elseif ($null -ne $activeCob) {
                    Add-ListProp -Target $activeCob -Name 'Dates' -Item $dtpObj
                    if ($dtpObj.Qualifier -eq '573') {
                        $activeCob['AdjudicationDate'] = $dtpObj.Formatted
                    }
                } elseif ($inClaim) {
                    Add-ListProp -Target $claim -Name 'Dates' -Item $dtpObj
                }
            }
            'AMT' {
                $amtObj = Parse-X12AmtSparse -Parts $p
                if ($null -ne $activeLineAdj) {
                    Add-ListProp -Target $activeLineAdj -Name 'Amounts' -Item $amtObj
                } elseif ($null -ne $activeLine) {
                    Add-ListProp -Target $activeLine -Name 'Amounts' -Item $amtObj
                } elseif ($null -ne $activeCob) {
                    Add-ListProp -Target $activeCob -Name 'Amounts' -Item $amtObj
                    switch ($amtObj.Qualifier) {
                        'D'   { $activeCob['PayerPaidAmount'] = $amtObj.Amount }
                        'EAF' { $activeCob['RemainingPatientLiability'] = $amtObj.Amount }
                        'A8'  { $activeCob['NonCoveredAmount'] = $amtObj.Amount }
                    }
                } elseif ($inClaim) {
                    Add-ListProp -Target $claim -Name 'Amounts' -Item $amtObj
                    if ($amtObj.Qualifier -eq 'F5') { $claim['PatientAmountPaid'] = $amtObj.Amount }
                }
            }
            'CAS' {
                $casItems = Parse-X12CasSparse -Parts $p
                if ($null -ne $activeLineAdj) {
                    foreach ($ci in $casItems) { Add-ListProp -Target $activeLineAdj -Name 'Adjustments' -Item $ci }
                } elseif ($null -ne $activeCob) {
                    foreach ($ci in $casItems) { Add-ListProp -Target $activeCob -Name 'Adjustments' -Item $ci }
                }
            }
            'NTE' {
                $nteObj = [ordered]@{
                    Code = (Get-X12Element $p 1)
                    Text = (Get-X12Element $p 2)
                }
                if ($null -ne $activeLine) {
                    Add-ListProp -Target $activeLine -Name 'Notes' -Item $nteObj
                } elseif ($inClaim) {
                    Add-ListProp -Target $claim -Name 'Notes' -Item $nteObj
                }
            }
            'PWK' {
                $pwk = [ordered]@{}
                Set-SparseProp $pwk 'ReportType'         (Get-X12Element $p 1)
                Set-SparseProp $pwk 'TransmissionCode'   (Get-X12Element $p 2)
                Set-SparseProp $pwk 'IdQualifier'        (Get-X12Element $p 5)
                Set-SparseProp $pwk 'AttachmentControlNo'(Get-X12Element $p 6)
                if ($null -ne $activeLine) { Add-ListProp -Target $activeLine -Name 'Attachments' -Item $pwk }
                elseif ($inClaim)          { Add-ListProp -Target $claim -Name 'Attachments' -Item $pwk }
            }
            'CN1' {
                $cn1 = [ordered]@{}
                Set-SparseProp $cn1 'ContractType' (Get-X12Element $p 1)
                Set-SparseProp $cn1 'Amount'       (Get-X12Element $p 2)
                if ($null -ne $activeLine) { $activeLine['Contract'] = $cn1 }
                elseif ($inClaim)          { $claim['Contract'] = $cn1 }
            }
            'CR1' {
                $cr1 = [ordered]@{}
                Set-SparseProp $cr1 'WeightUnit'     (Get-X12Element $p 1)
                Set-SparseProp $cr1 'Weight'         (Get-X12Element $p 2)
                Set-SparseProp $cr1 'ReasonCode'     (Get-X12Element $p 4)
                Set-SparseProp $cr1 'DistanceUnit'   (Get-X12Element $p 5)
                Set-SparseProp $cr1 'Distance'       (Get-X12Element $p 6)
                if ($null -ne $activeLine) { $activeLine['Ambulance'] = $cr1 }
                elseif ($inClaim)          { $claim['Ambulance'] = $cr1 }
            }
            'CR2' {
                $cr2 = [ordered]@{}
                Set-SparseProp $cr2 'NatureOfCondition' (Get-X12Element $p 8)
                Set-SparseProp $cr2 'XRayAvailable'     (Get-X12Element $p 12)
                if ($inClaim) { $claim['SpinalManipulation'] = $cr2 }
            }
            'CRC' {
                $crc = [ordered]@{}
                Set-SparseProp $crc 'CodeCategory' (Get-X12Element $p 1)
                Set-SparseProp $crc 'ResponseCode' (Get-X12Element $p 2)
                $inds = [System.Collections.Generic.List[string]]::new()
                for ($cIdx = 3; $cIdx -lt $p.Length; $cIdx++) {
                    if ($p[$cIdx]) { $inds.Add($p[$cIdx]) }
                }
                if ($inds.Count -gt 0) { $crc['ConditionIndicators'] = $inds.ToArray() }
                if ($null -ne $activeLine) { Add-ListProp -Target $activeLine -Name 'ConditionIndicators' -Item $crc }
                elseif ($inClaim)          { Add-ListProp -Target $claim -Name 'ConditionIndicators' -Item $crc }
            }
            'LX' {
                $loop = '2400'
                $activeCob = $null
                $activeLineAdj = $null
                $activeLine = [ordered]@{
                    LineNumber = (Get-X12Element $p 1).Trim()
                }
                $serviceLines.Add($activeLine)
                $activeEntity = $activeLine
            }
            'SV1' {
                if ($null -ne $activeLine) {
                    $sv101 = (Get-X12Element $p 1).Split($cs)
                    Set-SparseProp $activeLine 'ProcedureQualifier' (Get-X12Element $sv101 0)
                    Set-SparseProp $activeLine 'ProcedureCode'      (Get-X12Element $sv101 1)

                    $mods = [System.Collections.Generic.List[string]]::new()
                    foreach ($mIdx in @(2,3,4,5)) {
                        $m = Get-X12Element $sv101 $mIdx
                        if ($m) { $mods.Add($m) }
                    }
                    if ($mods.Count -gt 0) { $activeLine['Modifiers'] = $mods.ToArray() }
                    Set-SparseProp $activeLine 'ProcedureDescription' (Get-X12Element $sv101 6)

                    $activeLine['ChargeAmount'] = ConvertFrom-X12Decimal (Get-X12Element $p 2)
                    Set-SparseProp $activeLine 'UnitBasis' (Get-X12Element $p 3)
                    $activeLine['Units'] = ConvertFrom-X12Decimal (Get-X12Element $p 4)
                    Set-SparseProp $activeLine 'PlaceOfService' (Get-X12Element $p 5)

                    $ptrRaw = Get-X12Element $p 7
                    if ($ptrRaw) {
                        $ptrs = $ptrRaw.Split($cs) | Where-Object { $_ -ne '' }
                        $activeLine['DiagnosisPointers'] = @($ptrs)
                    }
                    Set-SparseProp $activeLine 'EmergencyIndicator'      (Get-X12Element $p 9)
                    Set-SparseProp $activeLine 'EpsdtIndicator'          (Get-X12Element $p 11)
                    Set-SparseProp $activeLine 'FamilyPlanningIndicator' (Get-X12Element $p 12)
                }
            }
            'LIN' {
                if ($null -ne $activeLine) {
                    $loop = '2410'
                    $drug = [ordered]@{}
                    Set-SparseProp $drug 'Qualifier' (Get-X12Element $p 2)
                    Set-SparseProp $drug 'NdcCode'   (Get-X12Element $p 3)
                    $activeLine['Drug'] = $drug
                }
            }
            'CTP' {
                if ($null -ne $activeLine) {
                    if (-not $activeLine.Contains('Drug')) { $activeLine['Drug'] = [ordered]@{} }
                    Set-SparseProp $activeLine['Drug'] 'UnitPrice' (Get-X12Element $p 3)
                    Set-SparseProp $activeLine['Drug'] 'Quantity'  (Get-X12Element $p 4)
                    $ctp05 = (Get-X12Element $p 5).Split($cs)
                    Set-SparseProp $activeLine['Drug'] 'UnitOfMeasure' (Get-X12Element $ctp05 0)
                }
            }
            'MEA' {
                if ($null -ne $activeLine) {
                    $mea = [ordered]@{
                        RefId     = (Get-X12Element $p 1)
                        Qualifier = (Get-X12Element $p 2)
                        Value     = (Get-X12Element $p 3)
                    }
                    Add-ListProp -Target $activeLine -Name 'TestResults' -Item $mea
                }
            }
            'QTY' {
                if ($null -ne $activeLine) {
                    $activeLine['QuantityInfo'] = [ordered]@{
                        Qualifier = (Get-X12Element $p 1)
                        Quantity  = (Get-X12Element $p 2)
                    }
                }
            }
            'PS1' {
                if ($null -ne $activeLine) {
                    $activeLine['PurchasedService'] = [ordered]@{
                        ProviderId = (Get-X12Element $p 1)
                        Charge     = ConvertFrom-X12Decimal (Get-X12Element $p 2)
                    }
                }
            }
            'SVD' {
                if ($null -ne $activeLine) {
                    $loop = '2430'
                    $svd03 = (Get-X12Element $p 3).Split($cs)
                    $adj = [ordered]@{
                        OtherPayerId = (Get-X12Element $p 1)
                        PaidAmount   = ConvertFrom-X12Decimal (Get-X12Element $p 2)
                    }
                    Set-SparseProp $adj 'ProcedureQualifier' (Get-X12Element $svd03 0)
                    Set-SparseProp $adj 'ProcedureCode'      (Get-X12Element $svd03 1)
                    $svdMods = [System.Collections.Generic.List[string]]::new()
                    foreach ($mIdx in @(2,3,4,5)) {
                        $m = Get-X12Element $svd03 $mIdx
                        if ($m) { $svdMods.Add($m) }
                    }
                    if ($svdMods.Count -gt 0) { $adj['Modifiers'] = $svdMods.ToArray() }
                    Set-SparseProp $adj 'PaidUnits' (Get-X12Element $p 5)

                    Add-ListProp -Target $activeLine -Name 'Adjudications' -Item $adj
                    $activeLineAdj = $adj
                }
            }
            'LQ' {
                if ($null -ne $activeLine) {
                    $loop = '2440'
                    Add-ListProp -Target $activeLine -Name 'FormIds' -Item ([ordered]@{
                        Qualifier = (Get-X12Element $p 1)
                        Code      = (Get-X12Element $p 2)
                    })
                }
            }
            'FRM' {
                if ($null -ne $activeLine) {
                    $frm = [ordered]@{}
                    Set-SparseProp $frm 'QuestionId' (Get-X12Element $p 1)
                    Set-SparseProp $frm 'YesNo'      (Get-X12Element $p 2)
                    Set-SparseProp $frm 'Text'       (Get-X12Element $p 3)
                    Set-SparseProp $frm 'Date'       (Get-X12Element $p 4)
                    Set-SparseProp $frm 'Percent'    (Get-X12Element $p 5)
                    Add-ListProp -Target $activeLine -Name 'SupportingDocs' -Item $frm
                }
            }
        }
    }

    if ($diagnoses.Count -gt 0) {
        $claim['Diagnoses'] = $diagnoses.ToArray()
        # Resolve diagnosis pointer codes onto each service line for easy display
        foreach ($sl in $serviceLines) {
            if ($sl.Contains('DiagnosisPointers')) {
                $resolved = [System.Collections.Generic.List[string]]::new()
                foreach ($ptrStr in $sl['DiagnosisPointers']) {
                    [int]$pNum = 0
                    if ([int]::TryParse($ptrStr, [ref]$pNum) -and $pNum -ge 1 -and $pNum -le $diagnoses.Count) {
                        $resolved.Add($diagnoses[$pNum - 1]['FormattedCode'])
                    }
                }
                if ($resolved.Count -gt 0) {
                    $sl['ResolvedDiagnoses'] = $resolved.ToArray()
                }
            }
        }
    }

    # Build final sparse result (omitting empty top-level sections)
    $detail = [ordered]@{
        Summary         = $ClaimSummary
        Envelope        = $envelope
        Submitter       = $submitter
        Receiver        = $receiver
        BillingProvider = $billingProvider
    }
    if ($payToProvider.Count -gt 0)  { $detail['PayToProvider']  = $payToProvider }
    $detail['Subscriber'] = $subscriber
    $detail['Payer']      = $payer
    if ($patient.Count -gt 0)        { $detail['Patient']        = $patient }
    $detail['Claim']      = $claim
    if ($claimProviders.Count -gt 0) { $detail['ClaimProviders'] = $claimProviders }
    if ($cobList.Count -gt 0)        { $detail['COB']            = $cobList.ToArray() }
    $detail['ServiceLines'] = $serviceLines.ToArray()
    if ($blankEntities.Count -gt 0)  { $detail['BlankEntityWarnings'] = $blankEntities.ToArray() }
    $detail['RawClaimSegments']   = $claimRawList.ToArray()
    $detail['RawContextSegments'] = $sliceList.ToArray()

    return [PSCustomObject]$detail
}

#endregion
