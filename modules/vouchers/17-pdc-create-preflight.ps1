# BUSYCLOUD_PDC_STAGE_C2_PREFLIGHT_V1
# Standalone, authenticated-pilot-only Receipt creation validation.
# Read-only on BUSY/SQL. No financial save, approval mutation, audit mutation,
# commission calculation or voucher numbering reservation.
# Loaded lazily by the isolated /busy/pdc/create-preflight route.

function Test-BCPdcReceiptCreatePreflight {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    if($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        return @{success=$false;errorCode='PILOT_ONLY';error='Only instance_2/Comp0005 is supported.'}
    }
    try {
        if($null -eq $Data -or [string]$Data.vchType -ne '14') {throw 'Only new Receipt VchType=14 is supported.'}
        foreach($forbidden in @('vchCode','tmpVchCode','originalId','preserveApprovalStatus','existingVoucher')) {
            if($null -ne $Data.PSObject.Properties[$forbidden]) {
                throw 'Existing-voucher identity/status fields are prohibited in a creation request.'
            }
        }
        $pdcText=([string]$Data.pdcDate).Trim()
        $vchDateText=([string]$Data.date).Trim()
        [string[]]$dateFormats=@('yyyy-MM-dd','dd-MM-yyyy')
        $pdcDt=[datetime]::MinValue
        $vchDt=[datetime]::MinValue
        if(-not [datetime]::TryParseExact($pdcText,$dateFormats,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$pdcDt)) {
            throw 'PDC Date must be a valid YYYY-MM-DD or DD-MM-YYYY date.'
        }
        if(-not [datetime]::TryParseExact($vchDateText,$dateFormats,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$vchDt)) {
            throw 'Receipt Date must be a valid YYYY-MM-DD or DD-MM-YYYY date.'
        }
        if($pdcDt.Date -lt $vchDt.Date) {throw 'For this pilot, PDC Date must not precede Receipt Date.'}
        $series=([string]$Data.vchSeries).Trim()
        $requestedNo=([string]$Data.vchNo).Trim()
        if([string]::IsNullOrWhiteSpace($series) -or [string]::IsNullOrWhiteSpace($requestedNo)) {
            throw 'Voucher series and proposed voucher number are required.'
        }
        if($series.Length -gt 100 -or $requestedNo.Length -gt 100) {throw 'Series or voucher number is too long.'}
        $entries=@($Data.accounts)
        if($entries.Count -lt 2 -or $entries.Count -gt 30) {throw 'Receipt must contain 2-30 account postings.'}
        $debit=[decimal]0;$credit=[decimal]0;$debitCount=0
        foreach($acc in $entries) {
            if($null -eq $acc){throw 'Empty account posting.'}
            $side=([string]$acc.dc).Trim().ToUpperInvariant()
            $name=([string]$acc.accountName).Trim()
            if([string]::IsNullOrWhiteSpace($name) -or $name.Length -gt 255){throw 'Invalid account name.'}
            $amount=[decimal]0
            if(-not [decimal]::TryParse(([string]$acc.amount),[Globalization.NumberStyles]::Number,[Globalization.CultureInfo]::InvariantCulture,[ref]$amount) -or $amount -le 0) {
                throw 'All account posting amounts must be positive valid decimals.'
            }
            if($side -eq 'D'){$debit += $amount;$debitCount++}
            elseif($side -eq 'C'){$credit += $amount}
            else {throw 'Account posting side must be D or C.'}
        }
        if($debitCount -ne 1 -or ([string]$entries[0].dc).ToUpperInvariant() -ne 'D') {
            throw 'Stage C2 pilot requires a single Bank Debit posting as the first entry (single-entry Receipt format).'
        }
        if($debit -ne $credit){throw 'Receipt debit and credit totals must match.'}
        $cashBank=Get-CashBankAccounts -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $cashBank.success){throw ('Account group lookup failed: '+[string]$cashBank.error)}
        $bankMatch=@($cashBank.data | Where-Object {
            ([string]$_.name).Trim() -ceq ([string]$entries[0].accountName).Trim() -and ([string]$_.type).Trim() -eq 'Bank'
        })
        if($bankMatch.Count -ne 1){throw 'Receipt Mode must be a real account in the Bank Accounts group, not Cash-in-hand.'}
        # Match existing voucher party group restrictions even on read-only preflight.
        $access=Test-VoucherPartyAccountAccess -AuthResult $AuthResult -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
        if(-not $access.success){throw ('Party Account permission check failed: '+[string]$access.error)}
        if(-not $access.allowed){throw 'One or more credit/party accounts are not allowed for this user.'}

        # The current backend reads numbering configuration without COM. This is
        # only a preview; it does NOT reserve a number for a subsequent save.
        $numbering=Get-WebNumberingConfig -VchType 14 -SeriesName $series -VoucherDate $vchDt.ToString('yyyy-MM-dd') -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $numbering.success){throw ('Numbering check failed: '+[string]$numbering.error)}
        $numCfg=$numbering.data
        $candidate=if(([string]$numCfg.source).ToUpperInvariant() -eq 'WEB' -and $numCfg.is_active) {
            ([string]$numCfg.next_vch_no).Trim()
        } else {$requestedNo}
        if([string]::IsNullOrWhiteSpace($candidate)){throw 'Could not resolve a proposed voucher number.'}

        # BUSY COM is opened only for read operations needed by the production
        # builder (AutoVchNo/config) and the duplicate-number preflight.
        $fi=$null
        try {
            $fi=Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
            if($null -eq $fi){throw 'Could not open BUSY for read-only preflight.'}
            if(Test-VoucherNumberExists -fi $fi -VchType 14 -SeriesName $series -VchNo $candidate) {
                throw 'Proposed voucher number already exists. Refresh numbering before creating.'
            }
            $cfg=$script:VoucherConfig[14]
            if($null -eq $cfg -or -not $cfg.isAccounting -or [string]$cfg.xmlRoot -ne 'Receipt') {
                throw 'Production Receipt builder config was not available.'
            }
            # Clone request data: production builder uses the candidate number,
            # never mutate the caller's parsed HTTP body.
            $clone=$Data | ConvertTo-Json -Depth 30 -Compress | ConvertFrom-Json
            $clone.vchNo=$candidate
            $regularXml=Build-AccountingVoucherXml -Data $clone -Cfg $cfg -VchType 14 -VchNo $candidate -SkipBBA $false -fi $fi -Narration2 ''
            $transformed=Convert-BCReceiptCreateXmlToPdcPreview -RegularReceiptXml $regularXml -PdcDate $pdcText -ExpectedVchNo $candidate
            $warnings=@('PREVIEW ONLY. No voucher has been saved and no voucher number is reserved.',
                'WEB Approval and PDC commission settlement rules must be verified before enabling native writes.')
            return @{success=$true;readOnly=$true;saveEnabled=$false;pilotCompany='instance_2/Comp0005';data=@{
                proposedVchNo=$candidate;vchSeries=$series;receiptDate=$vchDt.ToString('yyyy-MM-dd');pdcDate=$transformed.pdcDate
                postingRows=$transformed.postingRows;pendingBbaRefs=$transformed.pendingBbaRefs;pdcMarkers=$transformed.pdcMarkers
                bankAccountType='Bank';debitTotal=[string]$debit;creditTotal=[string]$credit;numberingSource=[string]$numCfg.source
                xmlValidated=$true;numberReserved=$false;warnings=$warnings
            }}
        } finally {
            if($null -ne $fi){Disconnect-BUSY $fi}
        }
    } catch {
        return @{success=$false;readOnly=$true;saveEnabled=$false;errorCode='PREFLIGHT_REJECTED';error=$_.Exception.Message}
    }
}
