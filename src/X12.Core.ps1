#Requires -Version 5.1
<#
.SYNOPSIS
    Core X12 EDI parsing, validation, formatting, and GZip cache utilities.
.DESCRIPTION
    Pure Windows PowerShell 5.1 + built-in .NET Framework 4.x implementation.
    No external modules, no Add-Type C# compilation, read-only on source files.
#>

Set-StrictMode -Version Latest

#region Code Lookup Tables

$script:X12RelationshipMap = @{
    '01' = 'Spouse'
    '18' = 'Self'
    '19' = 'Child'
    '20' = 'Employee'
    '21' = 'Unknown'
    '39' = 'Organ Donor'
    '40' = 'Cadaver Donor'
    '53' = 'Life Partner'
    'G8' = 'Other Relationship'
}

$script:X12PayerSequenceMap = @{
    'P' = 'Primary'
    'S' = 'Secondary'
    'T' = 'Tertiary'
    'A' = 'Payer 4'
    'B' = 'Payer 5'
    'C' = 'Payer 6'
    'D' = 'Payer 7'
    'E' = 'Payer 8'
    'F' = 'Payer 9'
    'G' = 'Payer 10'
    'H' = 'Payer 11'
    'U' = 'Unknown'
}

$script:X12FrequencyCodeMap = @{
    '1' = 'Original'
    '2' = 'Interim - First Claim'
    '3' = 'Interim - Continuing Claim'
    '4' = 'Interim - Last Claim'
    '6' = 'Corrected'
    '7' = 'Replacement'
    '8' = 'Void / Cancel'
}

$script:X12ClaimFilingMap = @{
    '09' = 'Self-pay'
    '11' = 'Other Non-Federal Programs'
    '12' = 'PPO'
    '13' = 'POS'
    '14' = 'EPO'
    '15' = 'Indemnity Insurance'
    '16' = 'HMO Medicare Risk'
    '17' = 'Dental Maintenance Org'
    'AM' = 'Automobile Medical'
    'BL' = 'Blue Cross / Blue Shield'
    'CH' = 'CHAMPUS / TRICARE'
    'CI' = 'Commercial Insurance'
    'DS' = 'Disability'
    'FI' = 'Federal Employees Program'
    'HM' = 'HMO'
    'LM' = 'Liability Medical'
    'MA' = 'Medicare Part A'
    'MB' = 'Medicare Part B'
    'MC' = 'Medicaid'
    'OF' = 'Other Federal Program'
    'TV' = 'Title V'
    'VA' = 'Veterans Affairs Plan'
    'WC' = 'Workers Compensation'
    'ZZ' = 'Mutually Defined'
}

$script:X12DtpQualifierMap = @{
    '009' = 'Process Date'
    '036' = 'Expiration Date'
    '050' = 'Received Date'
    '090' = 'Assumed Care Date'
    '091' = 'Relinquished Care Date'
    '096' = 'Discharge Date'
    '150' = 'Service Period Start'
    '151' = 'Service Period End'
    '232' = 'Claim Statement Period Start'
    '233' = 'Claim Statement Period End'
    '296' = 'Authorized Return to Work'
    '297' = 'Last Worked Date'
    '304' = 'Date Last Seen'
    '314' = 'Disability Dates'
    '360' = 'Initial Disability Start'
    '361' = 'Initial Disability End'
    '405' = 'Production Date'
    '431' = 'Onset of Current Illness/Symptom'
    '434' = 'Statement Dates'
    '435' = 'Admission Date'
    '439' = 'Accident Date'
    '453' = 'Acute Manifestation Date'
    '454' = 'Initial Treatment Date'
    '455' = 'Last X-Ray Date'
    '461' = 'Last Certification Date'
    '463' = 'Begin Therapy Date'
    '471' = 'Prescription Date'
    '472' = 'Service Date'
    '484' = 'Last Menstrual Period'
    '573' = 'Adjudication / Payment Date'
    '607' = 'Certification Revision Date'
    '738' = 'Most Recent Hemoglobin/Hematocrit Date'
    '739' = 'Most Recent Serum Creatine Date'
}

$script:X12RefQualifierMap = @{
    '0B'  = 'State License Number'
    '0K'  = 'Policy Form Identifying Number'
    '1B'  = 'Blue Shield Provider Number'
    '1C'  = 'Medicare Provider Number'
    '1D'  = 'Medicaid Provider Number'
    '1G'  = 'Provider UPIN'
    '1H'  = 'CHAMPUS Identification'
    '1L'  = 'Group or Policy Number'
    '1W'  = 'Member Identification Number'
    '2U'  = 'Payer Identification Number'
    '4N'  = 'Service Auth Exception Code'
    '6R'  = 'Line Item Control Number'
    '9A'  = 'Repriced Claim Reference Number'
    '9C'  = 'Adjusted Repriced Claim Reference Number'
    '9F'  = 'Referral Number'
    'BB'  = 'Authorization Number'
    'CE'  = 'Class of Contract Code'
    'D9'  = 'Clearinghouse Claim ID'
    'EA'  = 'Medical Record Number'
    'EI'  = 'Employer Tax ID (EIN)'
    'EV'  = 'Receiver Identification Number'
    'EW'  = 'Mammography Certification #'
    'F2'  = 'Version Identification'
    'F8'  = 'Payer Claim Control # (ICN)'
    'FY'  = 'Claim Office Number'
    'G1'  = 'Prior Authorization Number'
    'G2'  = 'Provider Commercial Number'
    'HPI' = 'CMS National Provider Identifier (NPI)'
    'IG'  = 'Insurance Policy Number'
    'LU'  = 'Location Number'
    'LX'  = 'IDE Number'
    'P4'  = 'Demonstration Project ID'
    'PQ'  = 'Payee Identification'
    'SY'  = 'Social Security Number'
    'TJ'  = 'Federal Tax ID'
    'X4'  = 'CLIA Number'
    'Y4'  = 'Property/Casualty Claim #'
}

$script:X12AmtQualifierMap = @{
    'A8'  = 'COB Total Non-Covered Amount'
    'AU'  = 'Coverage Amount'
    'B6'  = 'Allowed Amount'
    'D'   = 'COB Payer Paid Amount'
    'DY'  = 'Per Day Limit'
    'EAF' = 'Remaining Patient Liability'
    'F2'  = 'Negotiated Discount'
    'F3'  = 'Patient Estimated Amount Due'
    'F5'  = 'Patient Amount Paid'
    'I'   = 'Interest'
    'KH'  = 'Deduction Amount'
    'NL'  = 'Negative Ledger Balance'
    'T'   = 'Tax'
    'T2'  = 'Total Claim Before Taxes'
    'ZC'  = 'Atypical Services Waiting Time Discount'
    'ZH'  = 'Claim Tax Amount'
    'ZK'  = 'Federal Medicare/Medicaid Payment Mandate - Cat 1'
    'ZL'  = 'Federal Medicare/Medicaid Payment Mandate - Cat 2'
    'ZM'  = 'Federal Medicare/Medicaid Payment Mandate - Cat 3'
    'ZN'  = 'Federal Medicare/Medicaid Payment Mandate - Cat 4'
    'ZO'  = 'Federal Medicare/Medicaid Payment Mandate - Cat 5'
}

$script:X12CasGroupMap = @{
    'CO' = 'Contractual Obligation'
    'CR' = 'Correction and Reversals'
    'OA' = 'Other Adjustments'
    'PI' = 'Payer Initiated Reductions'
    'PR' = 'Patient Responsibility'
}

$script:X12ClpStatusMap = @{
    '1'  = 'Processed as Primary'
    '2'  = 'Processed as Secondary'
    '3'  = 'Processed as Tertiary'
    '4'  = 'Denied'
    '19' = 'Processed as Primary, Forwarded'
    '20' = 'Processed as Secondary, Forwarded'
    '21' = 'Processed as Tertiary, Forwarded'
    '22' = 'Reversal of Previous Payment'
    '23' = 'Not Our Claim, Forwarded'
    '25' = 'Predetermination Pricing Only'
}

$script:X12BprHandlingMap = @{
    'C' = 'Payment Accompanies Remittance Advice'
    'D' = 'Make Payment Only'
    'H' = 'Notification Only'
    'I' = 'Remittance Information Only'
    'P' = 'Prenotification of Future Transfers'
    'U' = 'Split Payment and Remittance'
    'X' = 'Handling Party Option to Split Payment and Remittance'
}

$script:X12BprPaymentMethodMap = @{
    'ACH' = 'Automated Clearing House (EFT)'
    'BOP' = 'Financial Institution Option'
    'CHK' = 'Check'
    'FWT' = 'Federal Reserve Wire Transfer'
    'NON' = 'Non-Payment Data'
}

$script:X12PlbReasonMap = @{
    '50' = 'Late Charge'
    '51' = 'Interest Penalty Charge'
    '72' = 'Authorized Return'
    '90' = 'Early Payment Allowance'
    'AH' = 'Origination Fee'
    'AM' = 'Applied to Borrower Account'
    'AP' = 'Acceleration of Benefits'
    'B2' = 'Rebate'
    'B3' = 'Recovery Allowance'
    'BD' = 'Bad Debt Adjustment'
    'BN' = 'Bonus'
    'C5' = 'Temporary Allowance'
    'CR' = 'Capitation Interest'
    'CS' = 'Adjustment'
    'CT' = 'Capitation Payment'
    'CV' = 'Capital Passthrough'
    'CW' = 'CRNA Passthrough'
    'DM' = 'Direct Medical Education Passthrough'
    'E3' = 'Withholding'
    'FB' = 'Forwarding Balance'
    'FC' = 'Fund Allocation'
    'GO' = 'Graduate Medical Education Passthrough'
    'HM' = 'Hemophilia Clotting Factor Supplement'
    'IP' = 'Incentive Premium Payment'
    'IR' = 'IRS Withholding'
    'IS' = 'Interim Settlement'
    'J1' = 'Nonreimbursable'
    'L3' = 'Penalty'
    'L6' = 'Interest Owed'
    'LE' = 'Levy'
    'LS' = 'Lump Sum'
    'OA' = 'Organ Acquisition Passthrough'
    'OB' = 'Offset for Affiliated Providers'
    'PI' = 'Periodic Interim Payment'
    'PL' = 'Payment Final'
    'RA' = 'Retro-activity Adjustment'
    'RE' = 'Return on Equity'
    'SL' = 'Student Loan Repayment'
    'TL' = 'Third Party Liability'
    'WO' = 'Overpayment Recovery'
    'WU' = 'Unspecified Recovery'
}

$script:X12CarcMap = @{
    '1'   = 'Deductible Amount'
    '2'   = 'Coinsurance Amount'
    '3'   = 'Co-payment Amount'
    '4'   = 'The procedure code is inconsistent with the modifier used'
    '5'   = 'The procedure code/bill type is inconsistent with the place of service'
    '11'  = 'The diagnosis is inconsistent with the procedure'
    '16'  = 'Claim/service lacks information or has submission/billing error(s)'
    '18'  = 'Exact duplicate claim/service'
    '22'  = 'This care may be covered by another payer per coordination of benefits'
    '23'  = 'The impact of prior payer(s) adjudication including payments and/or adjustments'
    '24'  = 'Charges are covered under a capitation agreement/managed care plan'
    '26'  = 'Expenses incurred prior to coverage'
    '27'  = 'Expenses incurred after coverage terminated'
    '29'  = 'The time limit for filing has expired'
    '31'  = 'Patient cannot be identified as our insured'
    '32'  = 'Our records indicate that this dependent is not an eligible dependent'
    '35'  = 'Lifetime benefit maximum has been reached'
    '39'  = 'Services denied at the time authorization/pre-certification was requested'
    '45'  = 'Charge exceeds fee schedule/maximum allowable or contracted/legislated fee arrangement'
    '49'  = 'Non-covered service because it is a routine exam or screening procedure'
    '50'  = 'Non-covered services because this is not deemed a medical necessity by the payer'
    '55'  = 'Procedure/treatment/drug is deemed experimental/investigational'
    '56'  = 'Procedure/treatment has not been deemed proven to be effective'
    '58'  = 'Treatment was deemed by the payer to have been rendered in an inappropriate setting'
    '59'  = 'Processed based on multiple or concurrent procedure rules'
    '66'  = 'Blood Deductible'
    '96'  = 'Non-covered charge(s)'
    '97'  = 'The benefit for this service is included in the payment/allowance for another service/procedure'
    '100' = 'Payment made to patient/insured/responsible party'
    '104' = 'Managed care withholding'
    '109' = 'Claim/service not covered by this payer/contractor'
    '114' = 'Procedure/product not approved by the Food and Drug Administration'
    '119' = 'Benefit maximum for this time period or occurrence has been reached'
    '125' = 'Submission/billing error(s)'
    '129' = 'Prior processing information appears incorrect'
    '131' = 'Claim specific negotiated discount'
    '136' = 'Failure to follow prior payer coverage rules'
    '140' = 'Patient/Insured health identification number and name do not match'
    '144' = 'Incentive adjustment, e.g. preferred product/service'
    '146' = 'Diagnosis was invalid for the date(s) of service reported'
    '151' = 'Payment adjusted because the payer deems the information submitted does not support this many/frequency of services'
    '167' = 'This (these) diagnosis(es) is (are) not covered'
    '170' = 'Payment is denied when performed/billed by this type of provider'
    '181' = 'Procedure code was invalid on the date of service'
    '185' = 'The rendering provider is not eligible to perform the service billed'
    '192' = 'Non standard adjustment code from paper remittance'
    '197' = 'Precertification/authorization/notification/pre-treatment absent'
    '198' = 'Precertification/notification/authorization/pre-treatment exceeded'
    '204' = 'This service/equipment/drug is not covered under the patient current benefit plan'
    '208' = 'National Provider Identifier - Not matched'
    '222' = 'Exceeds the contracted maximum number of hours/days/units by this provider'
    '223' = 'Adjustment code for mandated federal, state or local law/regulation that is not already covered by another code'
    '226' = 'Information requested from the Billing/Rendering Provider was not provided or was insufficient/incomplete'
    '227' = 'Information requested from the patient/insured/responsible party was not provided or was insufficient/incomplete'
    '234' = 'This procedure is not paid separately'
    '236' = 'This procedure or procedure/modifier combination is not compatible with another procedure or procedure/modifier combination'
    '242' = 'Services not provided by network/primary care providers'
    '252' = 'An attachment/other documentation is required to adjudicate this claim/service'
    '253' = 'Sequestration - reduction in federal payment'
    '256' = 'Service not payable per managed care contract'
    '272' = 'Coverage/program guidelines were not met'
    'B7'  = 'This provider was not certified/eligible to be paid for this procedure/service on this date of service'
    'B15' = 'This service/procedure requires that a qualifying service/procedure be received and covered'
    'P12' = 'Workers compensation jurisdictional fee schedule adjustment'
}

$script:X12RarcMap = @{
    'M1'    = 'X-ray not taken within the past 12 months or near enough to the start of treatment'
    'M15'   = 'Separately billed services/tests have been bundled as they are considered components of the same procedure'
    'M20'   = 'Missing/incomplete/invalid HCPCS'
    'M27'   = 'The patient has been relieved of liability of payment of these items and services under the limitation of liability provision'
    'M51'   = 'Missing/incomplete/invalid procedure code(s)'
    'M76'   = 'Missing/incomplete/invalid diagnosis or condition'
    'M80'   = 'Not covered when performed during the same session/date as a previously processed service for the patient'
    'MA01'  = 'Alert: If you do not agree with what we approved for these services, you may appeal our decision'
    'MA04'  = 'Secondary payment cannot be considered without the identity of or payment information from the primary payer'
    'MA07'  = 'Alert: The claim information has also been forwarded to Medicaid for review'
    'MA13'  = 'Alert: You may be subject to penalties if you bill the patient for amounts not reported with the PR group code'
    'MA18'  = 'Alert: The claim information is also being forwarded to the patient supplemental insurer'
    'MA27'  = 'Missing/incomplete/invalid entitlement number or name shown on the claim'
    'MA30'  = 'Missing/incomplete/invalid type of bill'
    'MA130' = 'Your claim contains incomplete and/or invalid information, and no appeal rights are afforded'
    'N1'    = 'Alert: You may appeal this decision in writing within the required time limits'
    'N19'   = 'Procedure code incidental to primary procedure'
    'N20'   = 'Service not payable with other service rendered on the same date'
    'N30'   = 'Patient ineligible for this service'
    'N56'   = 'Procedure code billed is not correct/valid for the services billed or the date of service billed'
    'N115'  = 'This decision was based on a Local Coverage Determination (LCD)'
    'N130'  = 'Consult plan benefit documents/guidelines for information about restrictions for this service'
    'N211'  = 'Alert: You may not appeal this decision'
    'N220'  = 'Alert: See the payer web site or contact the payer for information regarding this adjustment'
    'N286'  = 'Referring provider primary identifier'
    'N362'  = 'The number of Days or Units of Service exceeds our acceptable maximum'
    'N381'  = 'Alert: Consult our contractual agreement for restrictions/billing/payment information related to these charges'
    'N386'  = 'This decision was based on a National Coverage Determination (NCD)'
    'N432'  = 'Adjustment based on a Recovery Audit'
    'N479'  = 'Missing Explanation of Benefits (Coordination of Benefits or Medicare Secondary Payer)'
    'N517'  = 'Resubmit a new claim with the requested information'
    'N519'  = 'Invalid combination of HCPCS modifiers'
    'N522'  = 'Duplicate of a claim processed, or to be processed, as a crossover claim'
    'N657'  = 'This should be billed with the appropriate code for these services'
}

$script:X12PerFunctionMap = @{
    'CX' = 'Payers Claim Office'
    'BL' = 'Technical Department'
    'IC' = 'Information Contact'
}

$script:X12PerCommMap = @{
    'TE' = 'Telephone'
    'EM' = 'Electronic Mail'
    'FX' = 'Facsimile'
    'EX' = 'Telephone Extension'
    'UR' = 'Website / URL'
}

$script:X12QtyQualifierMap = @{
    'CA' = 'Covered - Actual'
    'CD' = 'Co-insured - Actual'
    'LA' = 'Life-time Reserve - Actual'
    'LE' = 'Life-time Reserve - Estimated'
    'NE' = 'Non-Covered Estimated'
    'NR' = 'Not Replaced Blood Units'
    'OU' = 'Outlier Days'
    'PS' = 'Prescription'
    'VS' = 'Visits'
    'ZK' = 'Federal Medicare/Medicaid Payment Mandate - Cat 1'
    'ZL' = 'Federal Medicare/Medicaid Payment Mandate - Cat 2'
    'ZM' = 'Federal Medicare/Medicaid Payment Mandate - Cat 3'
    'ZN' = 'Federal Medicare/Medicaid Payment Mandate - Cat 4'
    'ZO' = 'Federal Medicare/Medicaid Payment Mandate - Cat 5'
}

$script:X12SvcQualifierMap = @{
    'HC' = 'HCPCS / CPT'
    'NU' = 'NUBC Revenue Code'
    'AD' = 'ADA Dental Code'
    'ER' = 'Jurisdiction Specific Procedure'
    'IV' = 'Home Infusion EDI Coalition'
    'N4' = 'National Drug Code (NDC)'
    'WK' = 'Advanced Billing Concepts (ABC)'
}

#endregion

#region Helper Functions

function Resolve-X12Path {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    # Use PowerShell provider resolution (avoids [IO.Path]::GetFullPath resolving against System32)
    $resolved = Resolve-Path -LiteralPath $Path -ErrorAction Stop
    return $resolved.ProviderPath
}

function Get-X12CodeLabel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Map,
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Code
    )
    if ([string]::IsNullOrWhiteSpace($Code)) { return '' }
    $key = $Code.Trim()
    if ($Map.ContainsKey($key)) { return $Map[$key] }
    return $key
}

function Get-X12RelationshipLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12RelationshipMap -Code $Code)
}

function Get-X12PayerSequenceLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12PayerSequenceMap -Code $Code)
}

function Get-X12FrequencyLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12FrequencyCodeMap -Code $Code)
}

function Get-X12ClaimFilingLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12ClaimFilingMap -Code $Code)
}

function Get-X12DtpLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12DtpQualifierMap -Code $Code)
}

function Get-X12RefLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12RefQualifierMap -Code $Code)
}

function Get-X12AmtLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12AmtQualifierMap -Code $Code)
}

function Get-X12CasGroupLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12CasGroupMap -Code $Code)
}

function Get-X12ClpStatusLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12ClpStatusMap -Code $Code)
}

function Get-X12BprHandlingLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12BprHandlingMap -Code $Code)
}

function Get-X12BprPaymentMethodLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12BprPaymentMethodMap -Code $Code)
}

function Get-X12PlbReasonLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12PlbReasonMap -Code $Code)
}

function Get-X12CarcDescription {
    param([AllowNull()][AllowEmptyString()][string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return '' }
    $key = $Code.Trim().ToUpperInvariant()
    if ($script:X12CarcMap.ContainsKey($key)) { return $script:X12CarcMap[$key] }
    return ''
}

function Get-X12RarcDescription {
    param([AllowNull()][AllowEmptyString()][string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return '' }
    $key = $Code.Trim().ToUpperInvariant()
    if ($script:X12RarcMap.ContainsKey($key)) { return $script:X12RarcMap[$key] }
    return ''
}

function Get-X12PerFunctionLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12PerFunctionMap -Code $Code)
}

function Get-X12PerCommLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12PerCommMap -Code $Code)
}

function Get-X12QtyQualifierLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12QtyQualifierMap -Code $Code)
}

function Get-X12SvcQualifierLabel {
    param([AllowNull()][string]$Code)
    return (Get-X12CodeLabel -Map $script:X12SvcQualifierMap -Code $Code)
}

function Get-X12Element {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [AllowNull()]
        [AllowEmptyCollection()]
        [AllowEmptyString()]
        [string[]]$Elements,
        [Parameter(Mandatory)]
        [int]$Index
    )
    if ($null -ne $Elements -and $Index -ge 0 -and $Index -lt $Elements.Length) {
        return $Elements[$Index]
    }
    return ''
}

function ConvertFrom-X12Decimal {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )
    if ([string]::IsNullOrWhiteSpace($Value)) { return [decimal]0 }
    [decimal]$parsed = 0
    if ([decimal]::TryParse($Value.Trim(), [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsed)) {
        return $parsed
    }
    return [decimal]0
}

function ConvertFrom-X12Date {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value,
        [string]$Format = 'MM/dd/yyyy'
    )
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    $v = $Value.Trim()

    # Range date: CCYYMMDD-CCYYMMDD
    if ($v.Length -eq 17 -and $v[8] -eq '-') {
        $start = ConvertFrom-X12Date -Value $v.Substring(0, 8) -Format $Format
        $end   = ConvertFrom-X12Date -Value $v.Substring(9, 8) -Format $Format
        if ($start -eq $end) { return $start }
        return "$start - $end"
    }

    # Standard 8-digit CCYYMMDD
    if ($v.Length -eq 8 -and $v -match '^\d{8}$') {
        try {
            $dt = [datetime]::ParseExact($v, 'yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture)
            return $dt.ToString($Format, [System.Globalization.CultureInfo]::InvariantCulture)
        } catch {
            return $v
        }
    }

    # ISA 6-digit YYMMDD
    if ($v.Length -eq 6 -and $v -match '^\d{6}$') {
        try {
            $dt = [datetime]::ParseExact($v, 'yyMMdd', [System.Globalization.CultureInfo]::InvariantCulture)
            return $dt.ToString($Format, [System.Globalization.CultureInfo]::InvariantCulture)
        } catch {
            return $v
        }
    }

    return $v
}

function ConvertTo-X12IsoDate {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    $v = $Value.Trim()
    if ($v.Length -ge 8 -and $v.Substring(0, 8) -match '^\d{8}$') {
        return "$($v.Substring(0,4))-$($v.Substring(4,2))-$($v.Substring(6,2))"
    }
    return $v
}

function Format-X12Name {
    [CmdletBinding()]
    param(
        [AllowNull()][string]$LastOrOrg,
        [AllowNull()][string]$First = '',
        [AllowNull()][string]$Middle = '',
        [AllowNull()][string]$Suffix = '',
        [AllowNull()][string]$EntityType = ''
    )
    $l = if ($LastOrOrg) { $LastOrOrg.Trim() } else { '' }
    $f = if ($First) { $First.Trim() } else { '' }
    $m = if ($Middle) { $Middle.Trim() } else { '' }
    $s = if ($Suffix) { $Suffix.Trim() } else { '' }

    if ($EntityType -eq '2' -or ([string]::IsNullOrEmpty($f) -and [string]::IsNullOrEmpty($m))) {
        return $l
    }

    $parts = [System.Collections.Generic.List[string]]::new()
    if ($f) { $parts.Add($f) }
    if ($m) { $parts.Add($m) }
    if ($s) { $parts.Add($s) }

    if ($l -and $parts.Count -gt 0) {
        return "$l, $($parts -join ' ')"
    }
    if ($l) { return $l }
    return ($parts -join ' ')
}

function Format-X12IcdCode {
    [CmdletBinding()]
    param(
        [AllowNull()][string]$Code,
        [AllowNull()][string]$Qualifier
    )
    if ([string]::IsNullOrWhiteSpace($Code)) { return '' }
    $c = $Code.Trim()
    # ICD-10-CM codes (ABK/ABF) have an implied decimal after character 3 when length > 3
    if (($Qualifier -eq 'ABK' -or $Qualifier -eq 'ABF') -and $c.Length -gt 3 -and $c.IndexOf('.') -lt 0) {
        return $c.Substring(0, 3) + '.' + $c.Substring(3)
    }
    return $c
}

function Get-X12FileHash {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $fullPath = Resolve-X12Path -Path $Path
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $stream = [System.IO.File]::OpenRead($fullPath)
    try {
        $hashBytes = $sha.ComputeHash($stream)
        return ([System.BitConverter]::ToString($hashBytes)).Replace('-', '').ToLowerInvariant()
    } finally {
        $stream.Dispose()
        $sha.Dispose()
    }
}

#endregion

#region Delimiters, Tokenization & Envelope Validation

function Get-X12Delimiters {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$RawText
    )
    # Strip UTF-8 BOM or leading whitespace if present
    $trimmed = $RawText.TrimStart([char]0xFEFF, ' ', "`t", "`r", "`n")
    if ($trimmed.Length -lt 106 -or -not $trimmed.StartsWith('ISA')) {
        throw "File does not begin with a valid 106-character X12 ISA segment."
    }

    $elementSep    = $trimmed[3]
    $repetitionSep = $trimmed[82]
    $componentSep  = $trimmed[104]
    $segmentTerm   = $trimmed[105]

    return [PSCustomObject]@{
        ElementSeparator    = [string]$elementSep
        RepetitionSeparator = [string]$repetitionSep
        ComponentSeparator  = [string]$componentSep
        SegmentTerminator   = [string]$segmentTerm
    }
}

function Read-X12File {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $fullPath = Resolve-X12Path -Path $Path
    $fi = [System.IO.FileInfo]::new($fullPath)
    if (-not $fi.Exists) {
        throw "File not found: $fullPath"
    }

    # Read-only open so source file is never modified or locked for other readers
    $rawText = [System.IO.File]::ReadAllText($fullPath, [System.Text.Encoding]::UTF8)
    $delims  = Get-X12Delimiters -RawText $rawText

    $segTermChar = $delims.SegmentTerminator[0]
    $rawParts = $rawText.Split($segTermChar)

    $segments = [System.Collections.Generic.List[string]]::new($rawParts.Length)
    foreach ($part in $rawParts) {
        # Remove CR/LF between segments without stripping significant trailing spaces inside ISA
        $clean = $part.Trim([char]0xFEFF, "`r", "`n")
        if ($clean.Length -gt 0) {
            $segments.Add($clean)
        }
    }

    $fileHash = Get-X12FileHash -Path $fullPath

    return [PSCustomObject]@{
        FilePath   = $fullPath
        FileName   = $fi.Name
        FileSize   = $fi.Length
        FileHash   = $fileHash
        Delimiters = $delims
        Segments   = $segments.ToArray()
    }
}

function Get-X12FileTypeInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters
    )
    $es = $Delimiters.ElementSeparator[0]
    $gsVersion = ''
    $stCode    = ''
    $stVersion = ''
    $isaDate   = ''
    $isaCtrl   = ''
    $usageInd  = ''

    $limit = [Math]::Min($Segments.Length, 25)
    for ($i = 0; $i -lt $limit; $i++) {
        $seg = $Segments[$i]
        if ($seg.StartsWith("ISA$es")) {
            $p = $seg.Split($es)
            $isaDate  = ConvertFrom-X12Date -Value (Get-X12Element $p 9)
            $isaCtrl  = (Get-X12Element $p 13).Trim()
            $usageInd = (Get-X12Element $p 15).Trim()
        } elseif ($seg.StartsWith("GS$es")) {
            $p = $seg.Split($es)
            $gsVersion = (Get-X12Element $p 8).Trim()
        } elseif ($seg.StartsWith("ST$es")) {
            $p = $seg.Split($es)
            $stCode    = (Get-X12Element $p 1).Trim()
            $stVersion = (Get-X12Element $p 3).Trim()
            break
        }
    }

    $ver = if ($stVersion) { $stVersion } else { $gsVersion }
    $fileType = 'Unknown'
    switch ($stCode) {
        '837' {
            if ($ver -like '*X222*')     { $fileType = '837P' }
            elseif ($ver -like '*X223*') { $fileType = '837I' }
            elseif ($ver -like '*X224*') { $fileType = '837D' }
            else                         { $fileType = '837' }
        }
        '835' { $fileType = '835' }
        '277' { $fileType = '277' }
        default { if ($stCode) { $fileType = $stCode } }
    }

    return [PSCustomObject]@{
        FileType             = $fileType
        TransactionSetCode   = $stCode
        ImplementationGuide  = $ver
        InterchangeDate      = $isaDate
        InterchangeControlNo = $isaCtrl
        UsageIndicator       = $usageInd
    }
}

function Test-X12Envelope {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string[]]$Segments,
        [Parameter(Mandatory)]
        [PSCustomObject]$Delimiters
    )
    $es = $Delimiters.ElementSeparator[0]
    $errors = [System.Collections.Generic.List[string]]::new()

    $isaCtrl = $null
    $gsCountInIsa = 0
    $gsCtrl = $null
    $stCountInGs = 0
    $stCtrl = $null
    $stStartIdx = -1
    $totalTransactions = 0
    $totalGroups = 0
    $totalInterchanges = 0

    for ($i = 0; $i -lt $Segments.Length; $i++) {
        $seg = $Segments[$i]
        $sepPos = $seg.IndexOf($es)
        if ($sepPos -lt 1) { continue }
        $tag = $seg.Substring(0, $sepPos)

        switch ($tag) {
            'ISA' {
                $p = $seg.Split($es)
                $isaCtrl = (Get-X12Element $p 13).Trim()
                $gsCountInIsa = 0
                $totalInterchanges++
            }
            'GS' {
                $p = $seg.Split($es)
                $gsCtrl = (Get-X12Element $p 6).Trim()
                $stCountInGs = 0
                $gsCountInIsa++
                $totalGroups++
            }
            'ST' {
                $p = $seg.Split($es)
                $stCtrl = (Get-X12Element $p 2).Trim()
                $stStartIdx = $i
                $stCountInGs++
                $totalTransactions++
            }
            'SE' {
                $p = $seg.Split($es)
                $seCount = (Get-X12Element $p 1).Trim()
                $seCtrl  = (Get-X12Element $p 2).Trim()
                if ($stStartIdx -ge 0) {
                    $actualCount = $i - $stStartIdx + 1
                    if ($seCount -ne [string]$actualCount) {
                        $errors.Add("SE segment count mismatch at seg #$i (ST=$stCtrl): SE01=$seCount, actual=$actualCount")
                    }
                }
                if ($null -ne $stCtrl -and $seCtrl -ne $stCtrl) {
                    $errors.Add("ST/SE control mismatch at seg #$i : ST02=$stCtrl, SE02=$seCtrl")
                }
                $stCtrl = $null
                $stStartIdx = -1
            }
            'GE' {
                $p = $seg.Split($es)
                $geCount = (Get-X12Element $p 1).Trim()
                $geCtrl  = (Get-X12Element $p 2).Trim()
                if ($geCount -ne [string]$stCountInGs) {
                    $errors.Add("GE transaction count mismatch at seg #$i (GS=$gsCtrl): GE01=$geCount, actual=$stCountInGs")
                }
                if ($null -ne $gsCtrl -and $geCtrl -ne $gsCtrl) {
                    $errors.Add("GS/GE control mismatch at seg #$i : GS06=$gsCtrl, GE02=$geCtrl")
                }
                $gsCtrl = $null
            }
            'IEA' {
                $p = $seg.Split($es)
                $ieaCount = (Get-X12Element $p 1).Trim()
                $ieaCtrl  = (Get-X12Element $p 2).Trim()
                if ($ieaCount -ne [string]$gsCountInIsa) {
                    $errors.Add("IEA group count mismatch at seg #$i (ISA=$isaCtrl): IEA01=$ieaCount, actual=$gsCountInIsa")
                }
                if ($null -ne $isaCtrl -and $ieaCtrl -ne $isaCtrl) {
                    $errors.Add("ISA/IEA control mismatch at seg #$i : ISA13=$isaCtrl, IEA02=$ieaCtrl")
                }
                $isaCtrl = $null
            }
        }
    }

    if ($null -ne $stCtrl)  { $errors.Add("Unclosed ST transaction set (ST02=$stCtrl).") }
    if ($null -ne $gsCtrl)  { $errors.Add("Unclosed GS functional group (GS06=$gsCtrl).") }
    if ($null -ne $isaCtrl) { $errors.Add("Unclosed ISA interchange (ISA13=$isaCtrl).") }

    return [PSCustomObject]@{
        IsValid           = ($errors.Count -eq 0)
        InterchangeCount  = $totalInterchanges
        GroupCount        = $totalGroups
        TransactionCount  = $totalTransactions
        SegmentCount      = $Segments.Length
        Errors            = $errors.ToArray()
    }
}

#endregion

#region GZip Compression Helpers (Built-in .NET)

function Write-X12GZipText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [Parameter(Mandatory)]
        [string]$Text
    )
    $dir = [System.IO.Path]::GetDirectoryName($Path)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
    }

    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
    $fs = [System.IO.File]::Create($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionLevel]::Optimal)
        try {
            $gz.Write($bytes, 0, $bytes.Length)
        } finally {
            $gz.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
    return ([System.IO.FileInfo]::new($Path)).Length
}

function Read-X12GZipText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionMode]::Decompress)
        try {
            $sr = [System.IO.StreamReader]::new($gz, [System.Text.Encoding]::UTF8)
            try {
                return $sr.ReadToEnd()
            } finally {
                $sr.Dispose()
            }
        } finally {
            $gz.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
}

function Write-X12GZipLines {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [Parameter(Mandatory)]
        [string[]]$Lines
    )
    $dir = [System.IO.Path]::GetDirectoryName($Path)
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
    }

    $fs = [System.IO.File]::Create($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionLevel]::Optimal)
        try {
            $sw = [System.IO.StreamWriter]::new($gz, [System.Text.Encoding]::UTF8)
            try {
                foreach ($line in $Lines) {
                    $sw.WriteLine($line)
                }
            } finally {
                $sw.Dispose()
            }
        } finally {
            $gz.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
    return ([System.IO.FileInfo]::new($Path)).Length
}

function Read-X12GZipLines {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $list = [System.Collections.Generic.List[string]]::new()
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $gz = [System.IO.Compression.GZipStream]::new($fs, [System.IO.Compression.CompressionMode]::Decompress)
        try {
            $sr = [System.IO.StreamReader]::new($gz, [System.Text.Encoding]::UTF8)
            try {
                while ($null -ne ($line = $sr.ReadLine())) {
                    $list.Add($line)
                }
            } finally {
                $sr.Dispose()
            }
        } finally {
            $gz.Dispose()
        }
    } finally {
        $fs.Dispose()
    }
    return $list.ToArray()
}

function Write-X12GZipJson {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [Parameter(Mandatory)]
        $InputObject,
        [int]$Depth = 10
    )
    $json = $InputObject | ConvertTo-Json -Depth $Depth -Compress
    return (Write-X12GZipText -Path $Path -Text $json)
}

function Read-X12GZipJson {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )
    $json = Read-X12GZipText -Path $Path
    if ([string]::IsNullOrWhiteSpace($json)) { return $null }
    return ($json | ConvertFrom-Json)
}

#endregion
