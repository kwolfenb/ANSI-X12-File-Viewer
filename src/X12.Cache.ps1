#Requires -Version 5.1
<#
.SYNOPSIS
    Local compressed session cache manager for X12 837/835 Viewer.
.DESCRIPTION
    Stores per-file GZip-compressed Tier 1 indexes (.index.json.gz) and
    compressed segment payloads (.segments.gz) under %LOCALAPPDATA%\837_835_Viewer\cache
    (local-only, never synced to OneDrive). Loaded files persist across app restarts.
#>

Set-StrictMode -Version Latest

function Get-X12CacheSafeProp {
    param(
        [AllowNull()]$Obj,
        [Parameter(Mandatory)][string]$Name,
        [AllowNull()]$Default = $null
    )
    if ($null -eq $Obj) { return $Default }
    $prop = $Obj.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    if ($null -eq $prop.Value) { return $Default }
    return $prop.Value
}

function Get-X12DefaultCacheRoot {
    [CmdletBinding()]
    param()
    $base = [Environment]::GetFolderPath('LocalApplicationData')
    if ([string]::IsNullOrWhiteSpace($base)) {
        $base = $env:LOCALAPPDATA
    }
    return (Join-Path $base '837_835_Viewer\cache')
}

function Initialize-X12Cache {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    if (-not (Test-Path -LiteralPath $CacheRoot)) {
        [System.IO.Directory]::CreateDirectory($CacheRoot) | Out-Null
    }
    return $CacheRoot
}

function Get-X12CacheManifestPath {
    param([string]$CacheRoot = (Get-X12DefaultCacheRoot))
    return (Join-Path $CacheRoot 'manifest.json')
}

function Get-X12CacheManifest {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    $manifestPath = Get-X12CacheManifestPath -CacheRoot $CacheRoot
    if (-not (Test-Path -LiteralPath $manifestPath)) {
        return [PSCustomObject]@{
            Version = 1
            Files   = @()
        }
    }
    try {
        $raw = [System.IO.File]::ReadAllText($manifestPath, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($raw)) {
            return [PSCustomObject]@{ Version = 1; Files = @() }
        }
        $obj = $raw | ConvertFrom-Json
        if ($null -eq $obj.Files) {
            $obj | Add-Member -NotePropertyName Files -NotePropertyValue @() -Force
        }
        # Ensure Files is always an array in PowerShell 5.1
        $obj.Files = @($obj.Files)
        return $obj
    } catch {
        return [PSCustomObject]@{ Version = 1; Files = @() }
    }
}

function Save-X12CacheManifest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Manifest,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    Initialize-X12Cache -CacheRoot $CacheRoot | Out-Null
    $manifestPath = Get-X12CacheManifestPath -CacheRoot $CacheRoot
    $Manifest.Files = @($Manifest.Files)
    $json = $Manifest | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText($manifestPath, $json, [System.Text.Encoding]::UTF8)
}

#region Fast GZip TSV Index Serialization (5x-10x faster than ConvertTo-Json / ConvertFrom-Json)

function Write-X12GZipTsvIndex {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][PSCustomObject]$IndexedResult
    )

    $invC = [System.Globalization.CultureInfo]::InvariantCulture
    $ft   = [string](Get-X12CacheSafeProp $IndexedResult 'FileType' '837P')
    $is835 = [string]::Equals($ft, '835', [System.StringComparison]::OrdinalIgnoreCase)
    $arrSep = [string][char]0x001F

    # Small file-level header metadata (single small JSON line — <1 KB)
    $metaObj = [PSCustomObject]@{
        FileId           = $IndexedResult.FileId
        FileName         = $IndexedResult.FileName
        FilePath         = $IndexedResult.FilePath
        FileSize         = [int64](Get-X12CacheSafeProp $IndexedResult 'FileSize' 0)
        FileHash         = [string](Get-X12CacheSafeProp $IndexedResult 'FileHash' '')
        FileType         = $ft
        FileTypeInfo     = (Get-X12CacheSafeProp $IndexedResult 'FileTypeInfo' $null)
        Delimiters       = (Get-X12CacheSafeProp $IndexedResult 'Delimiters' $null)
        EnvelopeCheck    = (Get-X12CacheSafeProp $IndexedResult 'EnvelopeCheck' $null)
        SegmentCount     = [int](Get-X12CacheSafeProp $IndexedResult 'SegmentCount' 0)
        IsaControlNo     = [string](Get-X12CacheSafeProp $IndexedResult 'IsaControlNo' '')
        IsaDate          = [string](Get-X12CacheSafeProp $IndexedResult 'IsaDate' '')
        IsaSenderId      = [string](Get-X12CacheSafeProp $IndexedResult 'IsaSenderId' '')
        IsaReceiverId    = [string](Get-X12CacheSafeProp $IndexedResult 'IsaReceiverId' '')
        ClaimCount       = [int](Get-X12CacheSafeProp $IndexedResult 'ClaimCount' 0)
        LineCount        = [int](Get-X12CacheSafeProp $IndexedResult 'LineCount' 0)
        TotalCharges     = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalCharges' ([decimal]0))
        CheckCount       = [int](Get-X12CacheSafeProp $IndexedResult 'CheckCount' 0)
        TotalPaid        = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPaid' ([decimal]0))
        TotalPatientResp = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPatientResp' ([decimal]0))
        TotalPlb         = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPlb' ([decimal]0))
        TotalCheckAmount = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalCheckAmount' ([decimal]0))
        Warnings         = @(Get-X12CacheSafeProp $IndexedResult 'Warnings' @())
    }
    $metaJson = ($metaObj | ConvertTo-Json -Depth 6 -Compress)

    $fs = [System.IO.File]::Create($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionLevel]::Optimal)
        try {
            $sw = [System.IO.StreamWriter]::new($gz, [System.Text.Encoding]::UTF8)
            try {
                $sw.WriteLine('X12TSV1')
                $sw.WriteLine($metaJson)

                if ($is835) {
                    $checksProp = $IndexedResult.PSObject.Properties['Checks']
                    if ($null -ne $checksProp -and $null -ne $checksProp.Value) {
                        foreach ($k in @($checksProp.Value)) {
                            if ($null -eq $k) { continue }
                            $row = @(
                                'K',
                                $k.CheckIndex,
                                $k.TransactionControlNo,
                                $k.HandlingCode,
                                $k.HandlingLabel,
                                ([decimal]$k.CheckAmount).ToString($invC),
                                $k.CreditDebit,
                                $k.PaymentMethod,
                                $k.PaymentMethodLabel,
                                $k.PaymentFormat,
                                $k.PaymentDate,
                                $k.PaymentDateIso,
                                $k.ProductionDate,
                                $k.TraceNumber,
                                $k.OriginatingCompanyId,
                                $k.PayerName,
                                $k.PayerId,
                                $k.PayeeName,
                                $k.PayeeNpi,
                                $k.PayeeTaxId,
                                $k.ClaimCount,
                                $k.ServiceLineCount,
                                ([decimal]$k.SumClaimCharges).ToString($invC),
                                ([decimal]$k.SumClaimPaid).ToString($invC),
                                ([decimal]$k.SumPatientResp).ToString($invC),
                                ([decimal](Get-X12CacheSafeProp $k 'SumClaimAdj' ([decimal]0))).ToString($invC),
                                $k.PlbSegmentCount,
                                $k.PlbItemCount,
                                ([decimal]$k.SumPlb).ToString($invC),
                                ([decimal]$k.CheckBalanceDiff).ToString($invC),
                                $(if ($k.IsBalanced) { '1' } else { '0' }),
                                $k.PlbReasonSummary,
                                $(if ($k.HasPlb) { '1' } else { '0' }),
                                $(if ($k.HasReversals) { '1' } else { '0' }),
                                $k.IsaSegIdx,
                                $k.GsSegIdx,
                                $k.StSegIdx,
                                $k.SeSegIdx,
                                $k.HeaderStartSeg,
                                $k.HeaderEndSeg,
                                $k.PlbStartSeg,
                                $k.PlbEndSeg
                            )
                            $sw.WriteLine(($row -join "`t").Replace("`r", ' ').Replace("`n", ' '))
                        }
                    }

                    foreach ($c in @($IndexedResult.Claims)) {
                        if ($null -eq $c) { continue }
                        $allowStr = if ($null -ne $c.AllowedAmount) { ([decimal]$c.AllowedAmount).ToString($invC) } else { '' }
                        $remClean = if ($c.RemarksPreview) { ([string]$c.RemarksPreview).Replace("`t", ' ').Replace("`r", ' ').Replace("`n", ' ') } else { '' }
                        $row = @(
                            'C',
                            $c.TransactionControlNo,
                            $c.ClaimIndex,
                            $c.Invoice,
                            ([decimal]$c.TotalCharge).ToString($invC),
                            $c.PlaceOfService,
                            $c.FrequencyCode,
                            $c.FrequencyLabel,
                            $c.ICN,
                            $c.DisplayICN,
                            $c.PatientName,
                            $c.MemberName,
                            $c.MemberId,
                            $c.PayerName,
                            $c.PayerId,
                            $c.ClaimFilingIndicator,
                            $c.BillingProviderName,
                            $c.BillingProviderNpi,
                            $c.BillingProviderTaxId,
                            $c.RenderingProviderName,
                            $c.ServiceLineCount,
                            $c.EarliestDos,
                            $c.EarliestDosIso,
                            $c.LatestDos,
                            (@($c.LineDosList) -join $arrSep),
                            (@($c.ProcedureCodes) -join $arrSep),
                            $(if ($c.HasCob) { '1' } else { '0' }),
                            $(if ($c.HasRemarks) { '1' } else { '0' }),
                            $remClean,
                            $c.CheckIndex,
                            $c.TraceNumber,
                            $c.PaymentDate,
                            $c.PaymentDateIso,
                            $c.PaymentMethod,
                            ([decimal]$c.CheckAmount).ToString($invC),
                            $c.ClaimStatusCode,
                            $c.ClaimStatusLabel,
                            ([decimal]$c.TotalPaid).ToString($invC),
                            ([decimal]$c.PatientResponsibility).ToString($invC),
                            ([decimal]$c.TotalAdjustments).ToString($invC),
                            ([decimal]$c.AdjCO).ToString($invC),
                            ([decimal]$c.AdjPR).ToString($invC),
                            ([decimal]$c.AdjOA).ToString($invC),
                            ([decimal]$c.AdjPI).ToString($invC),
                            ([decimal]$c.AdjCR).ToString($invC),
                            $allowStr,
                            $(if ($c.HasExplicitAllowed) { '1' } else { '0' }),
                            ([decimal]$c.InterestAmount).ToString($invC),
                            $(if ($c.IsReversal) { '1' } else { '0' }),
                            $(if ($c.IsDenied) { '1' } else { '0' }),
                            $(if ($c.IsZeroPay) { '1' } else { '0' }),
                            $(if ($c.IsCrossover) { '1' } else { '0' }),
                            $(if ($c.CheckHasPlb) { '1' } else { '0' }),
                            $(if ($c.HasLinkedPlb) { '1' } else { '0' }),
                            ([decimal]$c.ClaimBalanceDiff).ToString($invC),
                            $(if ($c.IsBalanced) { '1' } else { '0' }),
                            (@($c.CarcCodes) -join $arrSep),
                            (@($c.RarcCodes) -join $arrSep),
                            $c.IsaSegIdx,
                            $c.GsSegIdx,
                            $c.HeaderStartSeg,
                            $c.HeaderEndSeg,
                            $c.LxSegIdx,
                            $c.StartSegIndex,
                            $c.EndSegIndex,
                            $c.PlbStartSeg,
                            $c.PlbEndSeg
                        )
                        $sw.WriteLine(($row -join "`t"))
                    }
                } else {
                    foreach ($c in @($IndexedResult.Claims)) {
                        if ($null -eq $c) { continue }
                        $remClean = if ($c.RemarksPreview) { ([string]$c.RemarksPreview).Replace("`t", ' ').Replace("`r", ' ').Replace("`n", ' ') } else { '' }
                        $row = @(
                            'C',
                            $c.TransactionControlNo,
                            $c.ClaimIndex,
                            $c.Invoice,
                            ([decimal]$c.TotalCharge).ToString($invC),
                            $c.PlaceOfService,
                            $c.FrequencyCode,
                            $c.FrequencyLabel,
                            $c.ICN,
                            $c.DisplayICN,
                            $c.PatientName,
                            $c.MemberName,
                            $c.MemberId,
                            $c.PatientRelationshipCode,
                            $c.PatientRelationship,
                            $c.PayerName,
                            $c.PayerId,
                            $c.FilingOrderCode,
                            $c.FilingOrder,
                            $c.ClaimFilingIndicator,
                            $c.BillingProviderName,
                            $c.BillingProviderNpi,
                            $c.BillingProviderTaxId,
                            $c.RenderingProviderName,
                            $c.ServiceLineCount,
                            $c.EarliestDos,
                            $c.EarliestDosIso,
                            $c.LatestDos,
                            (@($c.LineDosList) -join $arrSep),
                            (@($c.ProcedureCodes) -join $arrSep),
                            $(if ($c.HasCob) { '1' } else { '0' }),
                            $c.CobPayerCount,
                            $(if ($c.IsSecondaryOrHigher) { '1' } else { '0' }),
                            $(if ($c.HasRemarks) { '1' } else { '0' }),
                            $remClean,
                            $c.IsaSegIdx,
                            $c.GsSegIdx,
                            $c.HeaderStartSeg,
                            $c.HeaderEndSeg,
                            $c.ProviderStartSeg,
                            $c.ProviderEndSeg,
                            $c.SubscriberStartSeg,
                            $c.SubscriberEndSeg,
                            $c.PatientStartSeg,
                            $c.PatientEndSeg,
                            $c.StartSegIndex,
                            $c.EndSegIndex
                        )
                        $sw.WriteLine(($row -join "`t"))
                    }
                }
            } finally { $sw.Dispose() }
        } finally { $gz.Dispose() }
    } finally { $fs.Dispose() }

    return ([System.IO.FileInfo]::new($Path)).Length
}

function Read-X12GZipTsvIndex {
    param([Parameter(Mandatory)][string]$Path)

    $invC     = [System.Globalization.CultureInfo]::InvariantCulture
    $numStyle = [System.Globalization.NumberStyles]::Float
    $tabChar  = [char]"`t"
    $arrChar  = [char]0x001F
    $emptyArr = [string[]]@()

    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionMode]::Decompress)
        try {
            $sr = [System.IO.StreamReader]::new($gz, [System.Text.Encoding]::UTF8)
            try {
                $ver = $sr.ReadLine()
                if ($ver -ne 'X12TSV1') { return $null }
                $metaLine = $sr.ReadLine()
                if ([string]::IsNullOrWhiteSpace($metaLine)) { return $null }
                $meta = $metaLine | ConvertFrom-Json

                $fileId   = [string]$meta.FileId
                $fileName = [string]$meta.FileName
                $ft       = [string](Get-X12CacheSafeProp $meta 'FileType' '837P')
                $is835    = [string]::Equals($ft, '835', [System.StringComparison]::OrdinalIgnoreCase)

                $checks = [System.Collections.Generic.List[object]]::new()
                $claims = [System.Collections.Generic.List[object]]::new()

                while ($null -ne ($line = $sr.ReadLine())) {
                    if ($line.Length -lt 2) { continue }
                    $p = $line.Split($tabChar)
                    $kind = $p[0]

                    if ($is835 -and $kind -eq 'K') {
                        $checks.Add([PSCustomObject]@{
                            FileId               = $fileId
                            FileName             = $fileName
                            CheckIndex           = [int]$p[1]
                            TransactionControlNo = $p[2]
                            HandlingCode         = $p[3]
                            HandlingLabel        = $p[4]
                            CheckAmount          = [decimal]$p[5]
                            CreditDebit          = $p[6]
                            PaymentMethod        = $p[7]
                            PaymentMethodLabel   = $p[8]
                            PaymentFormat        = $p[9]
                            PaymentDate          = $p[10]
                            PaymentDateIso       = $p[11]
                            ProductionDate       = $p[12]
                            TraceNumber          = $p[13]
                            OriginatingCompanyId = $p[14]
                            PayerName            = $p[15]
                            PayerId              = $p[16]
                            PayeeName            = $p[17]
                            PayeeNpi             = $p[18]
                            PayeeTaxId           = $p[19]
                            ClaimCount           = [int]$p[20]
                            ServiceLineCount     = [int]$p[21]
                            SumClaimCharges      = [decimal]$p[22]
                            SumClaimPaid         = [decimal]$p[23]
                            SumPatientResp       = [decimal]$p[24]
                            SumClaimAdj          = [decimal]$p[25]
                            PlbSegmentCount      = [int]$p[26]
                            PlbItemCount         = [int]$p[27]
                            SumPlb               = [decimal]$p[28]
                            CheckBalanceDiff     = [decimal]$p[29]
                            IsBalanced           = ($p[30] -eq '1')
                            PlbReasonSummary     = $p[31]
                            HasPlb               = ($p[32] -eq '1')
                            HasReversals         = ($p[33] -eq '1')
                            IsaSegIdx            = [int]$p[34]
                            GsSegIdx             = [int]$p[35]
                            StSegIdx             = [int]$p[36]
                            SeSegIdx             = [int]$p[37]
                            HeaderStartSeg       = [int]$p[38]
                            HeaderEndSeg         = [int]$p[39]
                            PlbStartSeg          = [int]$p[40]
                            PlbEndSeg            = [int]$p[41]
                        })
                    } elseif ($is835 -and $kind -eq 'C') {
                        $allowVal = if ($p[45].Length -gt 0) { [decimal]$p[45] } else { $null }
                        $claims.Add([PSCustomObject]@{
                            FileId                  = $fileId
                            FileName                = $fileName
                            FileType                = '835'
                            TransactionControlNo    = $p[1]
                            ClaimIndex              = [int]$p[2]
                            Invoice                 = $p[3]
                            TotalCharge             = [decimal]$p[4]
                            PlaceOfService          = $p[5]
                            FrequencyCode           = $p[6]
                            FrequencyLabel          = $p[7]
                            ICN                     = $p[8]
                            DisplayICN              = $p[9]
                            PatientName             = $p[10]
                            MemberName              = $p[11]
                            MemberId                = $p[12]
                            PayerName               = $p[13]
                            PayerId                 = $p[14]
                            ClaimFilingIndicator    = $p[15]
                            BillingProviderName     = $p[16]
                            BillingProviderNpi      = $p[17]
                            BillingProviderTaxId    = $p[18]
                            RenderingProviderName   = $p[19]
                            ServiceLineCount        = [int]$p[20]
                            EarliestDos             = $p[21]
                            EarliestDosIso          = $p[22]
                            LatestDos               = $p[23]
                            LineDosList             = if ($p[24].Length -gt 0) { $p[24].Split($arrChar) } else { $emptyArr }
                            ProcedureCodes          = if ($p[25].Length -gt 0) { $p[25].Split($arrChar) } else { $emptyArr }
                            HasCob                  = ($p[26] -eq '1')
                            HasRemarks              = ($p[27] -eq '1')
                            RemarksPreview          = $p[28]
                            CheckIndex              = [int]$p[29]
                            TraceNumber             = $p[30]
                            PaymentDate             = $p[31]
                            PaymentDateIso          = $p[32]
                            PaymentMethod           = $p[33]
                            CheckAmount             = [decimal]$p[34]
                            ClaimStatusCode         = $p[35]
                            ClaimStatusLabel        = $p[36]
                            TotalPaid               = [decimal]$p[37]
                            PatientResponsibility   = [decimal]$p[38]
                            TotalAdjustments        = [decimal]$p[39]
                            AdjCO                   = [decimal]$p[40]
                            AdjPR                   = [decimal]$p[41]
                            AdjOA                   = [decimal]$p[42]
                            AdjPI                   = [decimal]$p[43]
                            AdjCR                   = [decimal]$p[44]
                            AllowedAmount           = $allowVal
                            HasExplicitAllowed      = ($p[46] -eq '1')
                            InterestAmount          = [decimal]$p[47]
                            IsReversal              = ($p[48] -eq '1')
                            IsDenied                = ($p[49] -eq '1')
                            IsZeroPay               = ($p[50] -eq '1')
                            IsCrossover             = ($p[51] -eq '1')
                            CheckHasPlb             = ($p[52] -eq '1')
                            HasLinkedPlb            = ($p[53] -eq '1')
                            ClaimBalanceDiff        = [decimal]$p[54]
                            IsBalanced              = ($p[55] -eq '1')
                            CarcCodes               = if ($p[56].Length -gt 0) { $p[56].Split($arrChar) } else { $emptyArr }
                            RarcCodes               = if ($p[57].Length -gt 0) { $p[57].Split($arrChar) } else { $emptyArr }
                            IsaSegIdx               = [int]$p[58]
                            GsSegIdx                = [int]$p[59]
                            HeaderStartSeg          = [int]$p[60]
                            HeaderEndSeg            = [int]$p[61]
                            LxSegIdx                = [int]$p[62]
                            StartSegIndex           = [int]$p[63]
                            EndSegIndex             = [int]$p[64]
                            PlbStartSeg             = [int]$p[65]
                            PlbEndSeg               = [int]$p[66]
                        })
                    } elseif (-not $is835 -and $kind -eq 'C') {
                        $claims.Add([PSCustomObject]@{
                            FileId                  = $fileId
                            FileName                = $fileName
                            FileType                = '837P'
                            TransactionControlNo    = $p[1]
                            ClaimIndex              = [int]$p[2]
                            Invoice                 = $p[3]
                            TotalCharge             = [decimal]$p[4]
                            PlaceOfService          = $p[5]
                            FrequencyCode           = $p[6]
                            FrequencyLabel          = $p[7]
                            ICN                     = $p[8]
                            DisplayICN              = $p[9]
                            PatientName             = $p[10]
                            MemberName              = $p[11]
                            MemberId                = $p[12]
                            PatientRelationshipCode = $p[13]
                            PatientRelationship     = $p[14]
                            PayerName               = $p[15]
                            PayerId                 = $p[16]
                            FilingOrderCode         = $p[17]
                            FilingOrder             = $p[18]
                            ClaimFilingIndicator    = $p[19]
                            BillingProviderName     = $p[20]
                            BillingProviderNpi      = $p[21]
                            BillingProviderTaxId    = $p[22]
                            RenderingProviderName   = $p[23]
                            ServiceLineCount        = [int]$p[24]
                            EarliestDos             = $p[25]
                            EarliestDosIso          = $p[26]
                            LatestDos               = $p[27]
                            LineDosList             = if ($p[28].Length -gt 0) { $p[28].Split($arrChar) } else { $emptyArr }
                            ProcedureCodes          = if ($p[29].Length -gt 0) { $p[29].Split($arrChar) } else { $emptyArr }
                            HasCob                  = ($p[30] -eq '1')
                            CobPayerCount           = [int]$p[31]
                            IsSecondaryOrHigher     = ($p[32] -eq '1')
                            HasRemarks              = ($p[33] -eq '1')
                            RemarksPreview          = $p[34]
                            IsaSegIdx               = [int]$p[35]
                            GsSegIdx                = [int]$p[36]
                            HeaderStartSeg          = [int]$p[37]
                            HeaderEndSeg            = [int]$p[38]
                            ProviderStartSeg        = [int]$p[39]
                            ProviderEndSeg          = [int]$p[40]
                            SubscriberStartSeg      = [int]$p[41]
                            SubscriberEndSeg        = [int]$p[42]
                            PatientStartSeg         = [int]$p[43]
                            PatientEndSeg           = [int]$p[44]
                            StartSegIndex           = [int]$p[45]
                            EndSegIndex             = [int]$p[46]
                        })
                    }
                }

                $meta | Add-Member -NotePropertyName Claims -NotePropertyValue $claims.ToArray() -Force
                if ($is835) {
                    $meta | Add-Member -NotePropertyName Checks -NotePropertyValue $checks.ToArray() -Force
                }
                $meta.Warnings = @(Get-X12CacheSafeProp $meta 'Warnings' @())
                return $meta
            } finally { $sr.Dispose() }
        } finally { $gz.Dispose() }
    } finally { $fs.Dispose() }
}

#endregion

function Save-X12ParsedFilePayloads {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$IndexedResult,
        [Parameter(Mandatory)]
        [string[]]$Segments,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    Initialize-X12Cache -CacheRoot $CacheRoot | Out-Null

    # Thread-safe per-file payload write (does NOT touch manifest.json so multiple runspaces can run in parallel)
    $fileId        = $IndexedResult.FileId
    $indexFileName = "$fileId.index.tsv.gz"
    $segsFileName  = "$fileId.segments.gz"

    $indexPath = Join-Path $CacheRoot $indexFileName
    $segsPath  = Join-Path $CacheRoot $segsFileName

    $indexBytes = Write-X12GZipTsvIndex -Path $indexPath -IndexedResult $IndexedResult
    $segsBytes  = Write-X12GZipLines -Path $segsPath -Lines $Segments
    $totalCompressed = $indexBytes + $segsBytes

    $srcWriteUtc = ''
    if ($IndexedResult.FilePath -and (Test-Path -LiteralPath $IndexedResult.FilePath)) {
        try { $srcWriteUtc = ([System.IO.FileInfo]::new($IndexedResult.FilePath)).LastWriteTimeUtc.ToString('o') } catch { }
    }

    return [PSCustomObject]@{
        FileId               = $fileId
        SourcePath           = $IndexedResult.FilePath
        SourceLastWriteUtc   = $srcWriteUtc
        FileName             = $IndexedResult.FileName
        FileType             = (Get-X12CacheSafeProp $IndexedResult 'FileType' '837P')
        FileHash             = $IndexedResult.FileHash
        OriginalBytes        = $IndexedResult.FileSize
        CompressedIndexBytes = $indexBytes
        CompressedSegBytes   = $segsBytes
        CompressedBytes      = $totalCompressed
        SegmentCount         = $Segments.Length
        ClaimCount           = $IndexedResult.ClaimCount
        LineCount            = $IndexedResult.LineCount
        TotalCharges         = $IndexedResult.TotalCharges
        CheckCount           = [int](Get-X12CacheSafeProp $IndexedResult 'CheckCount' 0)
        TotalPaid            = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPaid' ([decimal]0))
        TotalPatientResp     = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPatientResp' ([decimal]0))
        TotalPlb             = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalPlb' ([decimal]0))
        TotalCheckAmount     = [decimal](Get-X12CacheSafeProp $IndexedResult 'TotalCheckAmount' ([decimal]0))
        LoadedUtc            = [datetime]::UtcNow.ToString('o')
        IndexFile            = $indexFileName
        SegmentsFile         = $segsFileName
    }
}

function Register-X12ManifestEntries {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [object[]]$Entries,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    if ($null -eq $Entries -or $Entries.Length -eq 0) { return }
    $manifest = Get-X12CacheManifest -CacheRoot $CacheRoot
    $byId = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($existing in @($manifest.Files)) {
        if ($null -ne $existing -and $existing.FileId) {
            $byId[$existing.FileId] = $existing
        }
    }
    foreach ($e in $Entries) {
        if ($null -ne $e -and $e.FileId) {
            $byId[$e.FileId] = $e
        }
    }
    $list = [System.Collections.Generic.List[object]]::new()
    foreach ($v in $byId.Values) { $list.Add($v) }
    $manifest.Files = $list.ToArray()
    Save-X12CacheManifest -Manifest $manifest -CacheRoot $CacheRoot
}

function Save-X12ParsedFileToCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$IndexedResult,
        [Parameter(Mandatory)]
        [string[]]$Segments,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    $entryObj = Save-X12ParsedFilePayloads -IndexedResult $IndexedResult -Segments $Segments -CacheRoot $CacheRoot
    Register-X12ManifestEntries -Entries @($entryObj) -CacheRoot $CacheRoot
    return $entryObj
}

function Get-X12CachedIndex {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$FileId,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    # Fast GZip TSV format first; seamless fallback to legacy JSON.GZ format
    $tsvPath = Join-Path $CacheRoot "$FileId.index.tsv.gz"
    if (Test-Path -LiteralPath $tsvPath) {
        $parsed = Read-X12GZipTsvIndex -Path $tsvPath
        if ($null -ne $parsed) { return $parsed }
    }
    $jsonPath = Join-Path $CacheRoot "$FileId.index.json.gz"
    if (Test-Path -LiteralPath $jsonPath) {
        return (Read-X12GZipJson -Path $jsonPath)
    }
    return $null
}

function Get-X12CachedSegments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$FileId,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    $segsPath = Join-Path $CacheRoot "$FileId.segments.gz"
    if (-not (Test-Path -LiteralPath $segsPath)) { return $null }
    return (Read-X12GZipLines -Path $segsPath)
}

function Remove-X12CachedFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$FileId,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    $manifest = Get-X12CacheManifest -CacheRoot $CacheRoot
    $remaining = [System.Collections.Generic.List[object]]::new()
    foreach ($entry in @($manifest.Files)) {
        if ($entry.FileId -eq $FileId) {
            foreach ($rel in @($entry.IndexFile, $entry.SegmentsFile)) {
                if ($rel) {
                    $p = Join-Path $CacheRoot $rel
                    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
                }
            }
        } else {
            $remaining.Add($entry)
        }
    }
    $manifest.Files = $remaining.ToArray()
    Save-X12CacheManifest -Manifest $manifest -CacheRoot $CacheRoot
}

function Clear-X12Cache {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    if (Test-Path -LiteralPath $CacheRoot) {
        Get-ChildItem -LiteralPath $CacheRoot -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    }
}

#region Multi-File In-Memory Search Workspace

function New-X12SessionStore {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    return [PSCustomObject]@{
        CacheRoot            = $CacheRoot
        LoadedFiles          = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        FileCompressedBytes  = [System.Collections.Generic.Dictionary[string, int64]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Claims               = [System.Collections.Generic.List[object]]::new()
        Claims837P           = [System.Collections.Generic.List[object]]::new()
        SearchBlobs837P      = [System.Collections.Generic.List[string]]::new()
        Claims835            = [System.Collections.Generic.List[object]]::new()
        SearchBlobs835       = [System.Collections.Generic.List[string]]::new()
        Checks835            = [System.Collections.Generic.List[object]]::new()
        InvoiceIndex         = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        IcnIndex             = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        MemberIdIndex        = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        TraceIndex           = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        TraceCheckIndex      = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        SegmentCache         = [System.Collections.Generic.Dictionary[string, string[]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        SegmentCacheOrder    = [System.Collections.Generic.List[string]]::new()
        MaxSegmentCacheFiles = 6
    }
}

function Set-X12SessionSegments {
    param(
        [Parameter(Mandatory)][PSCustomObject]$Session,
        [Parameter(Mandatory)][string]$FileId,
        [Parameter(Mandatory)][AllowEmptyCollection()][AllowEmptyString()][string[]]$Segments
    )
    $Session.SegmentCache[$FileId] = $Segments
    $ord = $Session.SegmentCacheOrder
    $idx = $ord.IndexOf($FileId)
    if ($idx -ge 0) { $ord.RemoveAt($idx) }
    $ord.Add($FileId)

    $cap = [Math]::Max(1, [int]$Session.MaxSegmentCacheFiles)
    while ($ord.Count -gt $cap) {
        $evictId = $ord[0]
        $ord.RemoveAt(0)
        [void]$Session.SegmentCache.Remove($evictId)
    }
}

function Get-X12UncachedFilePaths {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][PSCustomObject]$Session,
        [Parameter(Mandatory)][string[]]$FilePaths,
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )

    # Fast O(1) duplicate pre-check using (SourcePath|Size|LastWriteUtc) + (FileName|Size) + manifest fallback
    $knownExact = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $knownByNameSize = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $manifest = Get-X12CacheManifest -CacheRoot $CacheRoot
    foreach ($me in @($manifest.Files)) {
        if ($null -eq $me -or -not $Session.LoadedFiles.ContainsKey([string]$me.FileId)) { continue }
        $sp  = [string](Get-X12CacheSafeProp $me 'SourcePath' '')
        $sz  = [int64](Get-X12CacheSafeProp $me 'OriginalBytes' -1)
        $lw  = [string](Get-X12CacheSafeProp $me 'SourceLastWriteUtc' '')
        $fn  = [string](Get-X12CacheSafeProp $me 'FileName' '')
        $fh  = [string](Get-X12CacheSafeProp $me 'FileHash' '')
        if ($sp -and $sz -ge 0 -and $lw) { [void]$knownExact.Add("$sp|$sz|$lw") }
        if ($fn -and $sz -ge 0 -and $fh) { $knownByNameSize["$fn|$sz"] = $fh }
    }

    $newFiles = [System.Collections.Generic.List[string]]::new()
    $skippedCount = 0
    foreach ($fp in $FilePaths) {
        if ([string]::IsNullOrWhiteSpace($fp) -or -not (Test-Path -LiteralPath $fp)) { continue }
        $fi = [System.IO.FileInfo]::new($fp)
        $exactKey = "$($fi.FullName)|$($fi.Length)|$($fi.LastWriteTimeUtc.ToString('o'))"
        if ($knownExact.Contains($exactKey)) {
            $skippedCount++
            continue
        }
        $nsKey = "$($fi.Name)|$($fi.Length)"
        if ($knownByNameSize.ContainsKey($nsKey)) {
            # Confirm identical content via fast SHA-256 only when name+size already match
            $sha = [System.Security.Cryptography.SHA256]::Create()
            try {
                $stream = [System.IO.File]::OpenRead($fi.FullName)
                try {
                    $hashHex = ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '').ToLowerInvariant()
                } finally { $stream.Dispose() }
            } finally { $sha.Dispose() }
            if ([string]::Equals($hashHex, $knownByNameSize[$nsKey], [System.StringComparison]::OrdinalIgnoreCase)) {
                $skippedCount++
                continue
            }
        }
        $newFiles.Add($fi.FullName)
    }

    return [PSCustomObject]@{
        NewFiles     = $newFiles.ToArray()
        SkippedCount = $skippedCount
    }
}

function Add-X12IndexedResultToSession {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Session,
        [Parameter(Mandatory)]
        [PSCustomObject]$IndexedResult,
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Segments = $null,
        [int64]$CompressedBytes = 0
    )
    $fileId = $IndexedResult.FileId
    if ($Session.LoadedFiles.ContainsKey($fileId)) {
        # Already loaded in this session
        return $false
    }

    $fileType = [string](Get-X12CacheSafeProp $IndexedResult 'FileType' '837P')
    $is835    = [string]::Equals($fileType, '835', [System.StringComparison]::OrdinalIgnoreCase)

    $Session.LoadedFiles[$fileId] = $IndexedResult
    if ($CompressedBytes -gt 0) {
        $Session.FileCompressedBytes[$fileId] = $CompressedBytes
    } elseif (-not $Session.FileCompressedBytes.ContainsKey($fileId)) {
        $Session.FileCompressedBytes[$fileId] = [int64]0
    }
    if ($null -ne $Segments) {
        Set-X12SessionSegments -Session $Session -FileId $fileId -Segments $Segments
    }

    $invIdx = $Session.InvoiceIndex
    $icnIdx = $Session.IcnIndex
    $midIdx = $Session.MemberIdIndex
    $trIdx  = $Session.TraceIndex
    $sep    = [char]0x001F

    foreach ($c in @($IndexedResult.Claims)) {
        if ($null -eq $c) { continue }
        # Ensure legacy cached 837P summaries always carry a FileType property
        if ($null -eq $c.PSObject.Properties['FileType']) {
            $c | Add-Member -NotePropertyName FileType -NotePropertyValue $fileType -Force
        }

        $invVal = if ($null -ne $c.Invoice)     { [string]$c.Invoice }     else { '' }
        $patVal = if ($null -ne $c.PatientName) { [string]$c.PatientName } else { '' }
        $memVal = if ($null -ne $c.MemberName)  { [string]$c.MemberName }  else { '' }
        $midVal = if ($null -ne $c.MemberId)    { [string]$c.MemberId }    else { '' }
        $icnVal = if ($null -ne $c.ICN)         { [string]$c.ICN }         else { '' }

        $Session.Claims.Add($c)
        if ($is835) {
            $Session.Claims835.Add($c)
            $Session.SearchBlobs835.Add("$invVal$sep$patVal$sep$memVal$sep$midVal$sep$icnVal")
        } else {
            $Session.Claims837P.Add($c)
            $Session.SearchBlobs837P.Add("$invVal$sep$patVal$sep$memVal$sep$midVal")
        }

        if ($invVal.Length -gt 0) {
            $inv = $invVal.Trim()
            if ($inv.Length -gt 0) {
                if (-not $invIdx.ContainsKey($inv)) {
                    $invIdx[$inv] = [System.Collections.Generic.List[object]]::new()
                }
                $invIdx[$inv].Add($c)
            }
        }

        if ($icnVal.Length -gt 0) {
            $icn = $icnVal.Trim()
            if ($icn.Length -gt 0) {
                if (-not $icnIdx.ContainsKey($icn)) {
                    $icnIdx[$icn] = [System.Collections.Generic.List[object]]::new()
                }
                $icnIdx[$icn].Add($c)
            }
        }

        if ($midVal.Length -gt 0) {
            $mid = $midVal.Trim()
            if ($mid.Length -gt 0) {
                if (-not $midIdx.ContainsKey($mid)) {
                    $midIdx[$mid] = [System.Collections.Generic.List[object]]::new()
                }
                $midIdx[$mid].Add($c)
            }
        }

        if ($is835) {
            $trVal = if ($null -ne $c.TraceNumber) { [string]$c.TraceNumber } else { '' }
            if ($trVal.Length -gt 0) {
                $tr = $trVal.Trim()
                if ($tr.Length -gt 0) {
                    if (-not $trIdx.ContainsKey($tr)) {
                        $trIdx[$tr] = [System.Collections.Generic.List[object]]::new()
                    }
                    $trIdx[$tr].Add($c)
                }
            }
        }
    }

    $checksProp = $IndexedResult.PSObject.Properties['Checks']
    if ($null -ne $checksProp -and $null -ne $checksProp.Value) {
        foreach ($chk in @($checksProp.Value)) {
            if ($null -eq $chk) { continue }
            $Session.Checks835.Add($chk)
            $chkTr = [string](Get-X12CacheSafeProp $chk 'TraceNumber' '')
            if (-not [string]::IsNullOrWhiteSpace($chkTr)) {
                $trKey = $chkTr.Trim()
                if (-not $Session.TraceCheckIndex.ContainsKey($trKey)) {
                    $Session.TraceCheckIndex[$trKey] = [System.Collections.Generic.List[object]]::new()
                }
                $Session.TraceCheckIndex[$trKey].Add($chk)
            }
        }
    }

    return $true
}

function Restore-X12SessionFromCache {
    [CmdletBinding()]
    param(
        [string]$CacheRoot = (Get-X12DefaultCacheRoot)
    )
    $session = New-X12SessionStore -CacheRoot $CacheRoot
    $manifest = Get-X12CacheManifest -CacheRoot $CacheRoot

    foreach ($entry in @($manifest.Files)) {
        $idx = Get-X12CachedIndex -FileId $entry.FileId -CacheRoot $CacheRoot
        if ($null -ne $idx) {
            $cb = [int64](Get-X12CacheSafeProp $entry 'CompressedBytes' 0)
            Add-X12IndexedResultToSession -Session $session -IndexedResult $idx -CompressedBytes $cb | Out-Null
        }
    }
    return $session
}

function Get-X12SessionSegments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Session,
        [Parameter(Mandatory)]
        [string]$FileId
    )
    if ($Session.SegmentCache.ContainsKey($FileId)) {
        # Refresh MRU position
        $ord = $Session.SegmentCacheOrder
        $idx = $ord.IndexOf($FileId)
        if ($idx -ge 0 -and $idx -ne ($ord.Count - 1)) {
            $ord.RemoveAt($idx)
            $ord.Add($FileId)
        }
        return $Session.SegmentCache[$FileId]
    }
    $segs = Get-X12CachedSegments -FileId $FileId -CacheRoot $Session.CacheRoot
    if ($null -ne $segs) {
        Set-X12SessionSegments -Session $Session -FileId $FileId -Segments $segs
        return $segs
    }
    # Fallback: re-read from original source file if still on disk
    if ($Session.LoadedFiles.ContainsKey($FileId)) {
        $src = $Session.LoadedFiles[$FileId].FilePath
        if ($src -and (Test-Path -LiteralPath $src)) {
            $raw = Read-X12File -Path $src
            Set-X12SessionSegments -Session $Session -FileId $FileId -Segments $raw.Segments
            return $raw.Segments
        }
    }
    throw "Could not load raw segments for FileId '$FileId'."
}

function Search-X12SessionClaims {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [PSCustomObject]$Session,
        [string]$Query = '',
        [string]$Invoice = '',
        [string]$PatientOrMember = '',
        [string]$Payer = '',
        [string]$FileName = '',
        [switch]$CobOnly,
        [switch]$RemarksOnly,
        [string]$FileType = '',
        [string]$TraceNumber = '',
        [string]$ClaimStatus = '',
        [switch]$DeniedOnly,
        [switch]$ReversalsOnly,
        [switch]$ZeroPayOnly,
        [switch]$CheckHasPlbOnly
    )
    $comp       = [System.StringComparison]::OrdinalIgnoreCase
    $q          = if ($Query)           { $Query.Trim() }           else { '' }
    $invFilter  = if ($Invoice)         { $Invoice.Trim() }         else { '' }
    $patFilter  = if ($PatientOrMember) { $PatientOrMember.Trim() } else { '' }
    $payFilter  = if ($Payer)           { $Payer.Trim() }           else { '' }
    $fnFilter   = if ($FileName)        { $FileName.Trim() }        else { '' }
    $ftFilter   = if ($FileType)        { $FileType.Trim() }        else { '' }
    $trFilter   = if ($TraceNumber)     { $TraceNumber.Trim() }     else { '' }
    $stFilter   = if ($ClaimStatus)     { $ClaimStatus.Trim() }     else { '' }

    $has835Filters = ([bool]$trFilter) -or ([bool]$stFilter) -or $DeniedOnly -or $ReversalsOnly -or $ZeroPayOnly -or $CheckHasPlbOnly

    # If explicitly scoped to 837P while 835-only filters are active, no claim can match
    if ($has835Filters -and [string]::Equals($ftFilter, '837P', $comp)) {
        return @()
    }

    $effectiveFt = if ($ftFilter) { $ftFilter } elseif ($has835Filters) { '835' } else { '' }

    $noExtraFilters = (-not $CobOnly) -and (-not $RemarksOnly) -and (-not $has835Filters) -and
                      ([string]::IsNullOrEmpty($patFilter)) -and ([string]::IsNullOrEmpty($payFilter)) -and
                      ([string]::IsNullOrEmpty($fnFilter))

    # Fast path 1: exact Invoice O(1) lookup (with optional FileType filter)
    if ($invFilter -and [string]::IsNullOrEmpty($q) -and $noExtraFilters) {
        if ($Session.InvoiceIndex.ContainsKey($invFilter)) {
            $hits = $Session.InvoiceIndex[$invFilter]
            if ([string]::IsNullOrEmpty($effectiveFt)) {
                return $hits.ToArray()
            }
            $filtered = [System.Collections.Generic.List[object]]::new()
            foreach ($h in $hits) {
                $hFt = [string](Get-X12CacheSafeProp $h 'FileType' '837P')
                if ([string]::Equals($hFt, $effectiveFt, $comp)) { $filtered.Add($h) }
            }
            return $filtered.ToArray()
        }
    }

    # Fast path 2: exact TraceNumber O(1) lookup (when no other filters)
    if ($trFilter -and [string]::IsNullOrEmpty($q) -and [string]::IsNullOrEmpty($invFilter) -and
        [string]::IsNullOrEmpty($patFilter) -and [string]::IsNullOrEmpty($payFilter) -and
        [string]::IsNullOrEmpty($fnFilter) -and [string]::IsNullOrEmpty($stFilter) -and
        -not $CobOnly -and -not $RemarksOnly -and -not $DeniedOnly -and -not $ReversalsOnly -and
        -not $ZeroPayOnly -and -not $CheckHasPlbOnly) {
        if ($Session.TraceIndex.ContainsKey($trFilter)) {
            return $Session.TraceIndex[$trFilter].ToArray()
        }
    }

    # Fast path 3: single-box Query exact hit on Invoice / ICN / MemberId / TraceNumber
    if ($q -and [string]::IsNullOrEmpty($invFilter) -and $noExtraFilters) {
        $exactList = $null
        if ($Session.InvoiceIndex.ContainsKey($q)) {
            $exactList = $Session.InvoiceIndex[$q]
        } elseif ($Session.IcnIndex.ContainsKey($q)) {
            $exactList = $Session.IcnIndex[$q]
        } elseif ($Session.MemberIdIndex.ContainsKey($q)) {
            $exactList = $Session.MemberIdIndex[$q]
        } elseif ($Session.TraceIndex.ContainsKey($q)) {
            $exactList = $Session.TraceIndex[$q]
        }
        if ($null -ne $exactList) {
            if ([string]::IsNullOrEmpty($effectiveFt)) {
                return $exactList.ToArray()
            }
            $filtered = [System.Collections.Generic.List[object]]::new()
            foreach ($h in $exactList) {
                $hFt = [string](Get-X12CacheSafeProp $h 'FileType' '837P')
                if ([string]::Equals($hFt, $effectiveFt, $comp)) { $filtered.Add($h) }
            }
            if ($filtered.Count -gt 0) {
                return $filtered.ToArray()
            }
        }
    }

    # Choose narrowest candidate source collection
    if ($trFilter -and $Session.TraceIndex.ContainsKey($trFilter)) {
        $source = $Session.TraceIndex[$trFilter]
    } elseif ([string]::Equals($effectiveFt, '837P', $comp)) {
        $source = $Session.Claims837P
    } elseif ([string]::Equals($effectiveFt, '835', $comp)) {
        $source = $Session.Claims835
    } else {
        $source = $Session.Claims
    }

    $results = [System.Collections.Generic.List[object]]::new()

    foreach ($c in $source) {
        if ($effectiveFt) {
            $cFt = [string](Get-X12CacheSafeProp $c 'FileType' '837P')
            if (-not [string]::Equals($cFt, $effectiveFt, $comp)) { continue }
        }

        if ($CobOnly -and -not [bool](Get-X12CacheSafeProp $c 'HasCob' $false)) { continue }
        if ($RemarksOnly -and -not [bool](Get-X12CacheSafeProp $c 'HasRemarks' $false)) { continue }

        if ($has835Filters) {
            if ($DeniedOnly -and -not [bool](Get-X12CacheSafeProp $c 'IsDenied' $false)) { continue }
            if ($ReversalsOnly -and -not [bool](Get-X12CacheSafeProp $c 'IsReversal' $false)) { continue }
            if ($ZeroPayOnly -and -not [bool](Get-X12CacheSafeProp $c 'IsZeroPay' $false)) { continue }
            if ($CheckHasPlbOnly -and -not [bool](Get-X12CacheSafeProp $c 'CheckHasPlb' $false)) { continue }
            if ($trFilter) {
                $cTr = [string](Get-X12CacheSafeProp $c 'TraceNumber' '')
                if ($cTr.IndexOf($trFilter, $comp) -lt 0) { continue }
            }
            if ($stFilter) {
                $cStCode  = [string](Get-X12CacheSafeProp $c 'ClaimStatusCode' '')
                $cStLabel = [string](Get-X12CacheSafeProp $c 'ClaimStatusLabel' '')
                if (-not [string]::Equals($cStCode, $stFilter, $comp) -and $cStLabel.IndexOf($stFilter, $comp) -lt 0) {
                    continue
                }
            }
        }

        if ($invFilter) {
            $cInv = [string](Get-X12CacheSafeProp $c 'Invoice' '')
            if ($cInv.IndexOf($invFilter, $comp) -lt 0) { continue }
        }
        if ($fnFilter) {
            $cFn = [string](Get-X12CacheSafeProp $c 'FileName' '')
            if ($cFn.IndexOf($fnFilter, $comp) -lt 0) { continue }
        }
        if ($payFilter) {
            $cPay = [string](Get-X12CacheSafeProp $c 'PayerName' '')
            if ($cPay.IndexOf($payFilter, $comp) -lt 0) { continue }
        }
        if ($patFilter) {
            $cPat = [string](Get-X12CacheSafeProp $c 'PatientName' '')
            $cMem = [string](Get-X12CacheSafeProp $c 'MemberName' '')
            if ($cPat.IndexOf($patFilter, $comp) -lt 0 -and $cMem.IndexOf($patFilter, $comp) -lt 0) { continue }
        }

        if ($q) {
            $cInv = [string](Get-X12CacheSafeProp $c 'Invoice' '')
            $cPat = [string](Get-X12CacheSafeProp $c 'PatientName' '')
            $cMem = [string](Get-X12CacheSafeProp $c 'MemberName' '')
            $cMid = [string](Get-X12CacheSafeProp $c 'MemberId' '')
            $cPay = [string](Get-X12CacheSafeProp $c 'PayerName' '')
            $cBp  = [string](Get-X12CacheSafeProp $c 'BillingProviderName' '')
            $cIcn = [string](Get-X12CacheSafeProp $c 'ICN' '')
            $cTr  = [string](Get-X12CacheSafeProp $c 'TraceNumber' '')

            $hit = ($cInv.IndexOf($q, $comp) -ge 0) -or
                   ($cPat.IndexOf($q, $comp) -ge 0) -or
                   ($cMem.IndexOf($q, $comp) -ge 0) -or
                   ($cMid.IndexOf($q, $comp) -ge 0) -or
                   ($cPay.IndexOf($q, $comp) -ge 0) -or
                   ($cBp.IndexOf($q, $comp) -ge 0) -or
                   ($cIcn -and $cIcn.IndexOf($q, $comp) -ge 0) -or
                   ($cTr  -and $cTr.IndexOf($q, $comp) -ge 0)
            if (-not $hit) { continue }
        }

        $results.Add($c)
    }

    return $results.ToArray()
}

#endregion
