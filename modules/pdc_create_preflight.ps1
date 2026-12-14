# C44.1 - TEST COMPANY ONLY: native-series numbering compatibility.
# Read-only BUSY numbering, used before either COM save or durable reservation.
# A valid Receipt series is allowed regardless of its name; native auto-series
# numbers MUST agree with BUSY's generated number to prevent blank VchNo saves.
function Test-BCPdcC44NativeNumbering {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$Series,
        [Parameter(Mandatory=$true)][string]$VoucherNo,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        return @{success=$false;errorCode='C44_TEST_COMPANY_ONLY';error='C44 numbering is restricted to test Comp0005.'}
    }
    if ([string]::IsNullOrWhiteSpace($Series) -or [string]::IsNullOrWhiteSpace($VoucherNo)) {
        return @{success=$false;errorCode='C44_NUMBER_MISSING';error='Receipt series and voucher number are required.'}
    }
    try {
        $info=Get-NumberingConfig -VchType 14 -SeriesName $Series -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $info -or -not $info.success -or -not $info.data){
            throw ('Native BUSY numbering configuration unavailable for series '+$Series+'.')
        }
        $isAuto=([bool]$info.data.is_auto)
        $next=([string]$info.data.next_vch_no).Trim()
        $sequence=[long]0
        try {$sequence=[long]$info.data.current_no} catch {}
        # Preserve the already validated CHQ path exactly as installed.
        # This is a compatibility path, not a series allowlist.
        if($Series -ieq 'CHQ'){
            return @{success=$true;isAuto=$isAuto;sequence=$sequence;nextNumber=$next;series=$Series;legacyVerifiedSeries=$true;errorCode=''}
        }
        if($isAuto){
            if([string]::IsNullOrWhiteSpace($next) -or $sequence -le 0){
                throw ('Native automatic numbering for series '+$Series+' has no valid next number.')
            }
            if(-not ([string]$VoucherNo).Trim().Equals($next,[System.StringComparison]::OrdinalIgnoreCase)){
                return @{success=$false;errorCode='C44_NATIVE_AUTO_NUMBER_MISMATCH';error=(
                    'BUSY series '+$Series+' is AUTO-numbered. The proposed number '+$VoucherNo+
                    ' is not BUSY next number '+$next+'. No native save attempted. Select the native suggested number or correct the series numbering configuration.')}
            }
        }
        return @{success=$true;isAuto=$isAuto;sequence=$sequence;nextNumber=$next;series=$Series;errorCode=''}
    } catch {
        return @{success=$false;errorCode='C44_NATIVE_NUMBERING_UNVERIFIED';error=$_.Exception.Message}
    }
}

# Only for TEST PDC creation XML. The normal/Regular voucher XML builder
# is deliberately unchanged. Avoid inventing AutoVchNo for a manual series;
# for an automatic series use BUSY's real next sequence, not digits scraped
# out of a typed number (e.g. 'dvd45534' -> 45534).
function Update-BCPdcC44CreateXmlNumbering {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$Xml,
        [Parameter(Mandatory=$true)]$NumberPolicy,
        [Parameter(Mandatory=$true)][string]$ExpectedVchNo
    )
    if(-not $NumberPolicy.success){throw 'C44 cannot transform XML without verified native numbering.'}
    $settings=New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing=[System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver=$null
    $settings.MaxCharactersInDocument=2097152
    $doc=New-Object System.Xml.XmlDocument
    $doc.XmlResolver=$null
    $doc.PreserveWhitespace=$true
    $reader=$null;$str=New-Object System.IO.StringReader($Xml)
    try {
        $reader=[System.Xml.XmlReader]::Create($str,$settings)
        $doc.Load($reader)
    } finally {
        if($reader){$reader.Close()}
        $str.Dispose()
    }
    $root=$doc.DocumentElement
    if(-not $root -or $root.LocalName -cne 'Receipt'){throw 'C44 expected a Receipt XML root.'}
    $no=$root.SelectSingleNode('./VchNo')
    $series=$root.SelectSingleNode('./VchSeriesName')
    if(-not $no -or -not ([string]$no.InnerText).Trim().Equals($ExpectedVchNo,[System.StringComparison]::Ordinal)){
        throw 'C44 outgoing voucher number changed unexpectedly.'
    }
    if(-not $series -or -not ([string]$series.InnerText).Trim().Equals([string]$NumberPolicy.series,[System.StringComparison]::OrdinalIgnoreCase)){
        throw 'C44 outgoing voucher series changed unexpectedly.'
    }
    # The existing CHQ save/readback path has been proven end-to-end.
    # Do not alter its XML while fixing other series.
    if($NumberPolicy.legacyVerifiedSeries -eq $true){return $Xml}
    $auto=$root.SelectSingleNode('./AutoVchNo')
    if([bool]$NumberPolicy.isAuto){
        if([long]$NumberPolicy.sequence -le 0){throw 'C44 auto sequence is invalid.'}
        if(-not $auto){$auto=$doc.CreateElement('AutoVchNo');[void]$root.InsertAfter($auto,$no)}
        $auto.InnerText=([long]$NumberPolicy.sequence).ToString([Globalization.CultureInfo]::InvariantCulture)
    } else {
        # C49 TEST PILOT: manual BUSY series must retain the positive AutoVchNo
        # already produced by the EXISTING accounting XML builder. C44 removed
        # it for manual series; the two observed blank-number saves took that path.
        # This does NOT invent a sequence or change the proposed visible VchNo.
        # Reject before native COM save if the regular builder did not produce it.
        $parsedBuilderAuto=[long]0
        if(-not $auto -or
            -not [long]::TryParse(([string]$auto.InnerText).Trim(), [ref]$parsedBuilderAuto) -or
            $parsedBuilderAuto -le 0 -or $parsedBuilderAuto -gt [int]::MaxValue) {
            throw 'C49 manual-series XML lacks a valid builder AutoVchNo. No native PDC save permitted.'
        }
    }
    return $doc.OuterXml
}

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

        # C44: reject an incompatible BUSY AUTO-series number BEFORE claim/COM.
        # The series name is not restricted (CHQ/CASH/invoice/etc are all allowed).
        $nativePolicy=Test-BCPdcC44NativeNumbering -Series $series -VoucherNo $candidate -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $nativePolicy.success){throw ([string]$nativePolicy.errorCode+': '+[string]$nativePolicy.error)}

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
            $regularXml=Update-BCPdcC44CreateXmlNumbering -Xml $regularXml -NumberPolicy $nativePolicy -ExpectedVchNo $candidate
            $transformed=Convert-BCReceiptCreateXmlToPdcPreview -RegularReceiptXml $regularXml -PdcDate $pdcText -ExpectedVchNo $candidate
            $warnings=@('PREVIEW ONLY. No voucher has been saved and no voucher number is reserved.',
                'WEB Approval and PDC commission settlement rules must be verified before enabling native writes.')
            return @{success=$true;readOnly=$true;saveEnabled=$false;pilotCompany='instance_2/Comp0005';data=@{
                proposedVchNo=$candidate;vchSeries=$series;receiptDate=$vchDt.ToString('yyyy-MM-dd');pdcDate=$transformed.pdcDate
                postingRows=$transformed.postingRows;pendingBbaRefs=$transformed.pendingBbaRefs;pdcMarkers=$transformed.pdcMarkers
                bankAccountType='Bank';debitTotal=[string]$debit;creditTotal=[string]$credit;numberingSource=[string]$numCfg.source;nativeNumberingMode=$(if($nativePolicy.isAuto){'AUTO'}else{'MANUAL'})
                xmlValidated=$true;numberReserved=$false;warnings=$warnings
            }}
        } finally {
            if($null -ne $fi){Disconnect-BUSY $fi}
        }
    } catch {
        return @{success=$false;readOnly=$true;saveEnabled=$false;errorCode='PREFLIGHT_REJECTED';error=$_.Exception.Message}
    }
}
