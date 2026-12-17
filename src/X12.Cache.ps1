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
    $indexFileName = "$fileId.index.json.gz"
    $segsFileName  = "$fileId.segments.gz"

    $indexPath = Join-Path $CacheRoot $indexFileName
    $segsPath  = Join-Path $CacheRoot $segsFileName

    $indexBytes = Write-X12GZipJson -Path $indexPath -InputObject $IndexedResult -Depth 12
    $segsBytes  = Write-X12GZipLines -Path $segsPath -Lines $Segments
    $totalCompressed = $indexBytes + $segsBytes

    return [PSCustomObject]@{
        FileId               = $fileId
        SourcePath           = $IndexedResult.FilePath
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
    $indexPath = Join-Path $CacheRoot "$FileId.index.json.gz"
    if (-not (Test-Path -LiteralPath $indexPath)) { return $null }
    return (Read-X12GZipJson -Path $indexPath)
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
        CacheRoot           = $CacheRoot
        LoadedFiles         = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        FileCompressedBytes = [System.Collections.Generic.Dictionary[string, int64]]::new([System.StringComparer]::OrdinalIgnoreCase)
        Claims              = [System.Collections.Generic.List[object]]::new()
        Claims837P          = [System.Collections.Generic.List[object]]::new()
        SearchBlobs837P     = [System.Collections.Generic.List[string]]::new()
        Claims835           = [System.Collections.Generic.List[object]]::new()
        SearchBlobs835      = [System.Collections.Generic.List[string]]::new()
        Checks835           = [System.Collections.Generic.List[object]]::new()
        InvoiceIndex        = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        IcnIndex            = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        MemberIdIndex       = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        TraceIndex          = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        TraceCheckIndex     = [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]::new([System.StringComparer]::OrdinalIgnoreCase)
        SegmentCache        = [System.Collections.Generic.Dictionary[string, string[]]]::new([System.StringComparer]::OrdinalIgnoreCase)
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
        $Session.SegmentCache[$fileId] = $Segments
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
        return $Session.SegmentCache[$FileId]
    }
    $segs = Get-X12CachedSegments -FileId $FileId -CacheRoot $Session.CacheRoot
    if ($null -ne $segs) {
        $Session.SegmentCache[$FileId] = $segs
        return $segs
    }
    # Fallback: re-read from original source file if still on disk
    if ($Session.LoadedFiles.ContainsKey($FileId)) {
        $src = $Session.LoadedFiles[$FileId].FilePath
        if ($src -and (Test-Path -LiteralPath $src)) {
            $raw = Read-X12File -Path $src
            $Session.SegmentCache[$FileId] = $raw.Segments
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
