# C27 SOURCE REVIEW ONLY. This module does not perform native writes.
# Pilot authorization must be server-controlled; do not trust only PDC fields from a browser.
function Test-BCPdcPilotGateC27 {
    param($AuthResult, [bool]$RequireAuth, [string]$InstanceId,
        [string]$CompanyCode, [string]$ServiceMode,
        [string]$ServerWriteFlag,
        [string]$OperatorConfirmation, $Data)
    if (-not $RequireAuth -or $null -eq $AuthResult -or
        $null -eq $AuthResult.user -or
        -not (Test-IsPermissionAdminUser -User $AuthResult.user)) {
        return @{allowed=$false;code='C27_ADMIN_AUTH_REQUIRED'}
    }
    if ($ServiceMode -eq 'Reports' -or $InstanceId -ine 'instance_2' -or
        $CompanyCode -ine 'Comp0005') {
        return @{allowed=$false;code='C27_TEST_COMPANY_MAIN_ONLY'}
    }
    if ($ServerWriteFlag -cne 'I_ENABLE_PDC_PILOT_NATIVE_SAVES') {
        return @{allowed=$false;code='C27_WRITE_FLAG_OFF'}
    }
    if ($OperatorConfirmation -cne 'I_CONFIRM_ONE_TEST_PDC_CREATE') {
        return @{allowed=$false;code='C27_EXPLICIT_CONFIRMATION_REQUIRED'}
    }
    if ($null -eq $Data -or [string]$Data.vchType -cne '14' -or
        [string]::IsNullOrWhiteSpace([string]$Data.pdcDate)) {
        return @{allowed=$false;code='C27_PDC_RECEIPT_REQUIRED'}
    }
    foreach($prohibited in @('vchCode','tmpVchCode','originalId','preserveApprovalStatus','existingVoucher')) {
        if ($null -ne $Data.PSObject.Properties[$prohibited]) {
            return @{allowed=$false;code='C27_CREATE_ONLY'}
        }
    }
    # Series is an independent Receipt property; do not authorize PDC by series name.
    # The authenticated native preflight validates VchType=14 series configuration,
    # bank-mode account, proposed number, duplicate number and XML before save.
    if ([string]::IsNullOrWhiteSpace([string]$Data.vchSeries) -or
        ([string]$Data.vchSeries).Trim().Length -gt 100) {
        return @{allowed=$false;code='C40_RECEIPT_SERIES_REQUIRED'}
    }
    return @{allowed=$true;code='C27_READY_FOR_READONLY_PREFLIGHT'}
}
