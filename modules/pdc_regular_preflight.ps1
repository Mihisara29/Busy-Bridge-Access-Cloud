# BusyCloud Stage C10 - pilot-only, read-only conversion preflight.
# Requires the existing native PDC status module (15) and the verified XML helper (18).
# MUST NOT be wired to a public route until permissions/authorization are reviewed.
# NO SaveVchFromXML, NO SQL writes, NO commission writes, NO voucher mutation.
# Intended for Windows PowerShell 5.1 in an existing BusyCloud Main API session.
function Test-BCPdcRegularConversionPreflight {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][ValidateRange(1,2147483647)][int]$VchCode,
        [Parameter(Mandatory=$true)][ValidateNotNullOrEmpty()][string]$ExpectedVchNo,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    # Source modules are deliberately not automatically dot-sourced here.
    # Main API must load them only from vetted local source and enforce admin authorization.
    if($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        return @{success=$false;readOnly=$true;errorCode='PILOT_SCOPE';error='This preflight is restricted to the approved test company.'}
    }
    if([string]::IsNullOrWhiteSpace($ExpectedVchNo) -or $ExpectedVchNo.Length -gt 100) {
        return @{success=$false;readOnly=$true;errorCode='BAD_NUMBER';error='Expected receipt number is required.'}
    }
    $fi=$null
    try {
        if(-not (Get-Command 'Get-BCPdcReceiptStatusReadOnly' -CommandType Function -ErrorAction SilentlyContinue)) {
            throw 'MISSING_STATUS_MODULE'
        }
        if(-not (Get-Command 'New-BCPdcRegularXmlCandidate' -CommandType Function -ErrorAction SilentlyContinue)) {
            throw 'MISSING_XML_MODULE'
        }
        $before=Get-BCPdcReceiptStatusReadOnly -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
        if(-not $before.success -or $null -eq $before.data) { throw 'STATUS_UNAVAILABLE' }
        $b=$before.data
        if([int]$b.vchCode -ne $VchCode -or [int]$b.vchType -ne 14 -or ([string]$b.vchNo).Trim() -cne $ExpectedVchNo) {
            throw 'VOUCHER_IDENTITY_MISMATCH'
        }
        if([string]$b.status -cne 'PDC' -or -not [bool]$b.xmlConsistent) { throw 'NOT_VERIFIED_PDC' }
        if([long]$b.postingRowCount -lt 2) { throw 'POSTINGS_NOT_VERIFIED' }
        if(-not (Get-Command 'Connect-BUSY' -CommandType Function -ErrorAction SilentlyContinue)) { throw 'MISSING_COM_FUNCTION' }
        $fi=Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($null -eq $fi) {throw 'NATIVE_READ_UNAVAILABLE'}
        $err='';$rawXml=$null
        try { $rawXml=$fi.GetVchXML($VchCode,[ref]$err) }
        catch { $rawXml=$fi.GetVchXML($VchCode) }
        if([string]::IsNullOrWhiteSpace([string]$rawXml)) {throw 'EMPTY_NATIVE_XML'}
        $candidate=New-BCPdcRegularXmlCandidate -RawXml ([string]$rawXml) -ExpectedVchCode $VchCode -ExpectedVchNo $ExpectedVchNo -VerifiedPostingStatus 'PDC'
        if(-not $candidate.success -or [int]$candidate.removedNodeCount -lt 3) {throw 'CANDIDATE_REJECTED'}
        # Re-read native status after the XML read to detect obvious concurrent modifications.
        # This does NOT provide an atomic lock. A future native save must repeat all checks.
        $after=Get-BCPdcReceiptStatusReadOnly -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
        if(-not $after.success -or $null -eq $after.data) { throw 'SECOND_STATUS_UNAVAILABLE' }
        $a=$after.data
        if([int]$a.vchCode -ne $VchCode -or ([string]$a.vchNo).Trim() -cne $ExpectedVchNo -or
           [string]$a.status -cne 'PDC' -or -not [bool]$a.xmlConsistent -or
           [long]$a.postingRowCount -ne [long]$b.postingRowCount -or
           [string]$a.voucherDate -cne [string]$b.voucherDate) {
            throw 'SOURCE_CHANGED_DURING_PREFLIGHT'
        }
        if([string]$candidate.voucherDate -cne ([datetime]::ParseExact([string]$b.voucherDate,'yyyy-MM-dd',[System.Globalization.CultureInfo]::InvariantCulture)).ToString('dd-MM-yyyy')) {
            throw 'SOURCE_DATE_MISMATCH'
        }
        # DO NOT serialize or log candidateXml: it contains sensitive accounting data.
        # This is a preview, NOT an authorization or transaction-safe live save.
        return @{
            success=$true;readOnly=$true;pilotCompany='instance_2/Comp0005'
            vchCode=$VchCode;vchNo=$ExpectedVchNo;sourceStatus='PDC'
            originalVoucherDate=[string]$b.voucherDate;oldPdcDate=[string]$candidate.oldPdcDate
            postingRowCount=[long]$b.postingRowCount
            removedPdcMarkers=[int]$candidate.removedNodeCount
            candidatePrepared=$true;nativeSavePerformed=$false;commissionCalculated=$false
            eligibleForLiveSave=$false
            nextAction='Review approval/allocations and verified realization-date policy, then revalidate under an explicit protected native conversion operation.'
        }
    } catch {
        # Deliberately returns only a controlled classification, never raw XML or credentials.
        $reason=[string]$_.Exception.Message
        $allowed=@('MISSING_STATUS_MODULE','MISSING_XML_MODULE','STATUS_UNAVAILABLE','VOUCHER_IDENTITY_MISMATCH',
                   'NOT_VERIFIED_PDC','POSTINGS_NOT_VERIFIED','MISSING_COM_FUNCTION','NATIVE_READ_UNAVAILABLE',
                   'EMPTY_NATIVE_XML','CANDIDATE_REJECTED','SECOND_STATUS_UNAVAILABLE',
                   'SOURCE_CHANGED_DURING_PREFLIGHT','SOURCE_DATE_MISMATCH')
        if($reason -notin $allowed) { $reason='XML_OR_NATIVE_VERIFICATION_FAILED' }
        return @{success=$false;readOnly=$true;errorCode=$reason;error='Conversion preflight rejected the Receipt. No changes made.'}
    } finally {
        if($null -ne $fi -and (Get-Command 'Disconnect-BUSY' -CommandType Function -ErrorAction SilentlyContinue)) {
            try { Disconnect-BUSY $fi } catch {}
        }
    }
}
