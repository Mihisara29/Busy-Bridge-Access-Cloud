# 14-commands.ps1
# Extracted from vouchers.ps1. Keep functions behavior-compatible with the monolith.

function Create-Voucher {
    param($Data, [string]$InstanceId = "", [string]$CompanyCode = "", [string]$ValidatedPdcDate = "", [string]$ExpectedPdcVoucherNo = "", [bool]$OfflineSyncSale = $false, [string]$C257ExpectedNumber = "", $C257FiscalContext = $null)

    $vchType = [int]$Data.vchType
    $cfg = $script:VoucherConfig[$vchType]
    if (-not $cfg) { return @{ success=$false; error="Unsupported vchType: $vchType" } }

    $validationError = Validate-VoucherData $Data $cfg
    if ($validationError) { return @{ success=$false; error=$validationError } }

    # C108: LIVE and LOCAL now call one trusted, server-side pre-COM guard.
    # C74 and C86 retain their original narrow restrictions. Unverified masters
    # are NOT authorized. The XML builder is unchanged by C108.
    $c108Decision = Test-C108SaleSundryPreflight -Data $Data `
        -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $OfflineSyncSale
    if (-not $c108Decision.success) {
        return @{
            success=$false; created=$false; doNotRetry=$true
            errorCode=[string]$c108Decision.errorCode
            error=('No BUSY voucher was saved. ' + [string]$c108Decision.error)
        }
    }
    $c74GiftContext = $c108Decision.C74GiftContext
    $c86LcContext = $c108Decision.C86LcContext
    $c143Context = $c108Decision.C143Context
    $c156Context = $c108Decision.C156Context
    $c175DiscountTest = ([string]$c108Decision.Kind -ceq 'C175_DISCOUNT_COM_TEST')
    $c175SaveAttempted = $false

    # ------------------------------------------------------------
    # VOUCHERS THAT MUST NOT GENERATE BBA
    #
    # 12 = Sale Order
    # 13 = Purchase Order
    # 11 = Delivery Order / Material Issue
    # 4  = Goods Received Note / Material Receipt
    # 26 = Sales Quotation
    # 27 = Purchase Quotation
    #
    # Orders, challans/GRNs and quotations are non-financial pending
    # documents. They must not create Pending Bill / Bill-by-Bill
    # Adjustment references.
    # ------------------------------------------------------------
    $isChallanType = ($vchType -eq 11 -or $vchType -eq 4)
    $isOrderType = ($vchType -eq 12 -or $vchType -eq 13)
    $isQuotationType = ($vchType -eq 26 -or $vchType -eq 27)

    $skipBBA = [bool](
        $isChallanType -or
        $isOrderType -or
        $isQuotationType
    )

    # C26 review-only: if a future authenticated API route authorizes a PDC creation,
    # never retry an uncertain native create. No current route supplies ValidatedPdcDate.
    # C60: offline idempotency owns retries. Never let Create-Voucher
    # silently retry an uncertain native Sale save inside one sync call.
    $maxAttempts = if ($c175DiscountTest -or $OfflineSyncSale -or $null -ne $c74GiftContext -or $null -ne $c143Context -or $null -ne $c156Context -or -not [string]::IsNullOrWhiteSpace($ValidatedPdcDate)) { 1 } else { 2 }
    $c74SaveAttempted = $false
    $c143SaveAttempted = $false
    $c156SaveAttempted = $false
    $pdcSaveAttempted = $false
    $attempt = 1
    $lastExceptionMsg = ""
    $attempt = 1
    $lastExceptionMsg = ""

    while ($attempt -le $maxAttempts) {
        $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $fi) { return @{ success=$false; error="BUSY connection failed" } }

        try {
            $seriesName = ([string]$Data.vchSeries).Trim()
            $busyDateText = [string]$Data.date
            $voucherDate = [datetime]::Now.Date
            if ($busyDateText -match '^\d{2}-\d{2}-\d{4}$') {
                $voucherDate = [datetime]::ParseExact($busyDateText, 'dd-MM-yyyy', [System.Globalization.CultureInfo]::InvariantCulture)
            } elseif ($busyDateText -match '^\d{4}-\d{2}-\d{2}$') {
                $voucherDate = [datetime]::ParseExact($busyDateText, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
            }

            # C192: SQL COM must be connected to the exact fiscal database
            # used by the configured company's source accounting planner.
            if($null -ne $c156Context -and [int]$c156Context.VerifiedDbType -eq 1){
                $probe=$null
                try{
                    $probe=$fi.GetRecordset('SELECT DB_NAME() AS ActiveDB')
                    if($null -eq $probe -or [bool]$probe.EOF){
                        throw 'C192 SQL COM fiscal context unreadable; no native Save.'
                    }
                    $actualDb=([string]$probe.Fields.Item('ActiveDB').Value).Trim()
                    if([string]::IsNullOrWhiteSpace($actualDb) -or
                       $actualDb -ine ([string]$c156Context.VerifiedDatabase)){
                        throw ('C192 SQL COM fiscal mismatch: '+$actualDb)
                    }
                }finally{
                    if($null -ne $probe){
                        try{$probe.Close()}catch{}
                        try{[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($probe)}catch{}
                    }
                }
            }

            # Read the administrator-selected source for this type + series.
            $adminConfigResult = Get-WebNumberingConfig `
                -VchType $vchType `
                -SeriesName $seriesName `
                -VoucherDate $voucherDate.ToString('yyyy-MM-dd') `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode

            if (-not $adminConfigResult.success) { throw $adminConfigResult.error }
            $adminConfig = $adminConfigResult.data

            # WEB source is authoritative. BUSY source keeps the number submitted by
            # the existing BUSY numbering flow.
            $vchNo = if ($adminConfig.source -eq 'WEB' -and $adminConfig.is_active) {
                ([string]$adminConfig.next_vch_no).Trim()
            } else {
                ([string]$Data.vchNo).Trim()
            }

            if ([string]::IsNullOrWhiteSpace($vchNo)) { return @{ success=$false; error='Voucher number is required.' } }
            # C27: a preflighted PDC must use the exact number re-selected at save time.
            # Reject BEFORE any native COM SaveVchFromXML if numbering changed.
            if (-not [string]::IsNullOrWhiteSpace($ValidatedPdcDate) -and
                ([string]::IsNullOrWhiteSpace($ExpectedPdcVoucherNo) -or
                 $vchNo -cne $ExpectedPdcVoucherNo)) {
                return @{success=$false;created=$false;doNotRetry=$true;
                    errorCode='C27_PDC_PREFLIGHT_NUMBER_CHANGED';
                    error='Voucher number changed since read-only preflight. Recheck; no save attempted.'}
            }


            # C257: server-only pre-save guard. All normal LIVE paths unchanged.
            if ($C257ExpectedNumber) {
                if (-not $OfflineSyncSale -or $vchType -notin @(14,19) -or
                    $vchNo -cne $C257ExpectedNumber -or $null -eq $C257FiscalContext) {
                    throw 'C257 expected accounting number or context changed.'
                }
                Get-C257Approval $vchType $InstanceId $CompanyCode
                $nowNumber=Get-EffectiveNumberingConfig -VchType $vchType -SeriesName $seriesName -VoucherDate $voucherDate.ToString('yyyy-MM-dd') -InstanceId $InstanceId -CompanyCode $CompanyCode
                if($nowNumber.success -ne $true){throw 'C257 current numbering unavailable before save.'}
                $nowCfg=Get-OfflineSyncPropertyValue -Object $nowNumber -Names @('data') -DefaultValue $nowNumber
                $nowAuto=ConvertTo-OfflineSyncBool (Get-OfflineSyncPropertyValue -Object $nowCfg -Names @('is_auto','isAuto') -DefaultValue $false)
                if($nowAuto -and ([string](Get-OfflineSyncPropertyValue -Object $nowCfg -Names @('next_vch_no','nextVchNo') -DefaultValue '')).Trim() -cne $C257ExpectedNumber){
                    throw 'C257 native auto number changed before save; no native COM attempt.'
                }
                if ([int]$C257FiscalContext.dbType -eq 1) {
                    $rs=$null
                    try {
                        $rs=$fi.GetRecordset('SELECT DB_NAME() AS ActiveDB')
                        if ($null -eq $rs -or $rs.EOF -or ([string]$rs.Fields.Item('ActiveDB').Value).Trim() -ine ([string]$C257FiscalContext.database).Trim()) {
                            throw 'C257 SQL COM fiscal database mismatch.'
                        }
                    } finally { if($null -ne $rs){try{$rs.Close()}catch{};try{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($rs)}catch{}} }
                } else {
                    # Access OpenDB has no DB_NAME(); compare a native witness
                    # from the selected fiscal BDS against the active COM view.
                    $w=@(Get-C257Rows $C257FiscalContext.connection $false 'SELECT TOP 1 VchCode,VchType,VchNo,[Date] FROM Tran1 ORDER BY VchCode DESC')
                    if($w.Count -ne 1){throw 'C257 Access fiscal evidence unavailable.'}
                    $rs=$null
                    try {
                        $rs=$fi.GetRecordset('SELECT TOP 1 VchCode,VchType,VchNo,[Date] FROM Tran1 ORDER BY VchCode DESC')
                        if($null -eq $rs -or $rs.EOF -or [int]$rs.Fields.Item('VchCode').Value -ne [int]$w[0].VchCode -or
                           [int]$rs.Fields.Item('VchType').Value -ne [int]$w[0].VchType -or
                           ([string]$rs.Fields.Item('VchNo').Value).Trim() -cne ([string]$w[0].VchNo).Trim() -or
                           (Get-OfflineSyncDateKey -Value ($rs.Fields.Item('Date').Value)) -cne (Get-OfflineSyncDateKey -Value $w[0].Date)){throw 'C257 Access COM/BDS fiscal witness mismatch.'}
                    } finally {if($null -ne $rs){try{$rs.Close()}catch{};try{[void][Runtime.InteropServices.Marshal]::ReleaseComObject($rs)}catch{}}}
                }
            }

            $exists = Test-VoucherNumberExists -fi $fi -VchType $vchType -SeriesName $seriesName -VchNo $vchNo `
                -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($exists) {
                return @{ success=$false; error="Voucher number '$vchNo' already exists in series '$seriesName'. Refresh and try again." }
            }

            # Generate a server-owned marker only when the test feature is enabled.
            # Frontend input cannot override this value.
            $busyCloudNarration2 = New-BusyCloudNarration2 `
                -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -VchType $vchType -VchSeries $seriesName `
                -VchDate $busyDateText -VchNo $vchNo

            # Ensure XML builders receive the final backend-selected number.
            $Data.vchNo = $vchNo
            if ($c175DiscountTest) {
                $c175Income = ([string]$c108Decision.IncomeAccount).Trim()
                if ([string]::IsNullOrWhiteSpace($c175Income)) { throw 'C175 income name not resolved.' }
                foreach ($c175Item in @($Data.items)) {
                    if ($null -ne $c175Item) {
                        $c175Item | Add-Member -MemberType NoteProperty -Name salesAccount -Value $c175Income -Force
                    }
                }
                # Convert the standard browser New Reference into a server-owned
                # net-amount New Reference using final verified voucher number.
                $c175NetCalc = Get-BCSaleSundryNetTotal -Items $Data.items -BillSundries $Data.billSundries -InstanceId $InstanceId -CompanyCode $CompanyCode
                $Data.refEntries = @(@{srNo=1;refType=1;refNo=$vchNo;
                    amount=[decimal]$c175NetCalc.Net;dueDate=$Data.date})
            }
            # C73: Use the existing verified WEB Sale numbering path for LIVE
            # and OFFLINE calls. The duplicate preflight above remains active.
            $xml = if ($cfg.isAccounting) {
                Build-AccountingVoucherXml -Data $Data -Cfg $cfg -VchType $vchType -VchNo $vchNo -SkipBBA $false -fi $fi -Narration2 $busyCloudNarration2
            } else {
                Build-VoucherXml -Data $Data -Cfg $cfg -VchType $vchType -VchNo $vchNo -SkipBBA $skipBBA -fi $fi -Narration2 $busyCloudNarration2 `
                    -SkipBusyAutoSequence ($vchType -eq 9 -and $adminConfig.source -eq 'WEB' -and [bool]$adminConfig.is_active) `
                    -C74GiftContext $c74GiftContext -C86LcContext $c86LcContext -C143Context $c143Context -C156Context $c156Context `
                    -InstanceId $InstanceId -CompanyCode $CompanyCode
            }

            # C175: validate that the legacy XML still includes the Discount
            # sundry, correct net total and exactly balanced accounting before
            # allowing the one native COM attempt. Never silently omit the sundry.
            if ($c175DiscountTest) {
                $c175Calc = Get-BCSaleSundryNetTotal -Items $Data.items -BillSundries $Data.billSundries -InstanceId $InstanceId -CompanyCode $CompanyCode
                $c175Parsed = [xml]$xml
                $c175Bs = @($c175Parsed.SelectNodes('//BillSundries/BSDetail'))
                if ($c175Bs.Count -ne 1 -or
                    ([string]$c175Bs[0].BSName) -cne 'Discount' -or
                    [math]::Abs([decimal]$c175Bs[0].Amt-[decimal]$Data.billSundries[0].amount) -gt [decimal]0.01) {
                    throw 'C175 Discount was dropped/changed in XML; no save.'
                }
                $c175Accs = @($c175Parsed.SelectNodes('//AccEntries/AccDetail'))
                if ($c175Accs.Count -ne 2) {
                    throw 'C175 expects exactly two balanced account entries; no save.'
                }
                [decimal]$c175Sum = 0
                foreach ($ae in $c175Accs) { $c175Sum += [decimal]$ae.AmtMainCur }
                if ([math]::Abs($c175Sum) -gt [decimal]0.01 -or
                    ([string]$c175Accs[0].AccountName).Trim() -cne ([string]$Data.party).Trim() -or
                    ([string]$c175Accs[1].AccountName).Trim() -cne ([string]$c108Decision.IncomeAccount).Trim() -or
                    [math]::Abs([decimal]$c175Accs[0].AmtMainCur+[decimal]$c175Calc.Net) -gt [decimal]0.01 -or
                    [math]::Abs([decimal]$c175Accs[1].AmtMainCur-[decimal]$c175Calc.Net) -gt [decimal]0.01) {
                    throw 'C175 party/income account XML mismatch; no native save.'
                }
                Write-Host ('  [C175 COM EXPERIMENT] gross={0} net={1} sundry=Discount; one native attempt only' -f $c175Calc.Gross,$c175Calc.Net) -ForegroundColor Yellow
            }

            # C29 NATIVE PDC CREATE - DISABLED UNTIL ADMIN PILOT ROUTE IS AUTHORIZED.
            # Must run before the FIRST native save: never create Regular and then
            # change it to PDC, or C24 may record the incorrect original provenance.
            $isPilotPdcCreate = -not [string]::IsNullOrWhiteSpace($ValidatedPdcDate)
            if ($isPilotPdcCreate) {
                if ($vchType -ne 14 -or $InstanceId -ine 'instance_2' -or
                    $CompanyCode -ine 'Comp0005') {
                    throw 'C26_PDC_PILOT_SCOPE_REFUSED'
                }
                if (-not (Get-Command 'Convert-BCReceiptCreateXmlToPdcPreview' -CommandType Function -ErrorAction SilentlyContinue)) {
                    throw 'C26_PDC_XML_TRANSFORMER_NOT_LOADED'
                }
                # C44: TOCTOU numbering recheck and per-series native XML normalization.
                # This is before SaveVchFromXML; any mismatch prevents a new voucher.
                if (-not (Get-Command 'Test-BCPdcC44NativeNumbering' -CommandType Function -ErrorAction SilentlyContinue) -or
                    -not (Get-Command 'Update-BCPdcC44CreateXmlNumbering' -CommandType Function -ErrorAction SilentlyContinue)) {
                    throw 'C44_NUMBERING_MODULE_NOT_LOADED'
                }
                $nativePolicy = Test-BCPdcC44NativeNumbering -Series $seriesName -VoucherNo $vchNo -InstanceId $InstanceId -CompanyCode $CompanyCode
                if (-not $nativePolicy.success) {
                    return @{success=$false;created=$false;doNotRetry=$true;errorCode=[string]$nativePolicy.errorCode;
                        error=([string]$nativePolicy.error+' No native save attempted.')}
                }
                $xml = Update-BCPdcC44CreateXmlNumbering -Xml ([string]$xml) -NumberPolicy $nativePolicy -ExpectedVchNo $vchNo
                $pdcCandidate = Convert-BCReceiptCreateXmlToPdcPreview `
                    -RegularReceiptXml ([string]$xml) -PdcDate $ValidatedPdcDate -ExpectedVchNo $vchNo
                if (-not $pdcCandidate -or $pdcCandidate.readOnly -ne $true -or
                    [int]$pdcCandidate.pdcMarkers -lt 3 -or
                    [string]::IsNullOrWhiteSpace([string]$pdcCandidate.xml)) {
                    throw 'C26_PDC_XML_PREPARATION_FAILED'
                }
                $xml = [string]$pdcCandidate.xml
            }

            $errMsg = ""
            # Once a PDC SaveVchFromXML is attempted, any error is an uncertain
            # accounting outcome. Never automatically retry or re-post this Receipt.
            if ($isPilotPdcCreate) { $pdcSaveAttempted = $true }
            if ($null -ne $c74GiftContext) { $c74SaveAttempted = $true }
            if ($null -ne $c143Context) { $c143SaveAttempted = $true }
            if ($null -ne $c156Context) { $c156SaveAttempted = $true }
            if ($c175DiscountTest) { $c175SaveAttempted = $true }
            $saved = $fi.SaveVchFromXML($vchType, $xml, [ref]$errMsg)
            if ($saved -ne $true) {
                # E4A-DIAG: Diagnostic only. Never print the voucher XML, access token, or full payload.
                # The original native outcome remains uncertain and all no-retry guards are unchanged.
                $nativeSaveText = ([string]$errMsg).Trim()
                if ([string]::IsNullOrWhiteSpace($nativeSaveText)) { $nativeSaveText = '[EMPTY_NATIVE_ERROR]' }
                $nativeSaveText = ($nativeSaveText -replace '[\r\n\t]+', ' ').Trim()
                $nativeSaveText = $nativeSaveText -replace '(?i)(password|pwd|token|secret|api[_-]?key)\s*[:=]\s*[^\s;,]+', '$1=[REDACTED]'
                if ($nativeSaveText.Length -gt 400) {
                    $nativeSaveText = $nativeSaveText.Substring(0, 400) + '...[TRUNCATED]'
                }
                Write-Host ('[BUSY-NATIVE-SAVE-UNSUCCESSFUL] type={0} result={1} nativeError={2}' -f `
                    $vchType, ([string]$saved), $nativeSaveText) -ForegroundColor Yellow
                if ($c175DiscountTest) {
                    return @{success=$false;created=$null;doNotRetry=$true;
                        errorCode='C175_NATIVE_SAVE_UNCERTAIN';
                        error='C175 Discount COM returned unsuccessful. Voucher may exist. Reconcile in BUSY; never retry.'}
                }
                if ($null -ne $c156Context) {
                    return @{success=$false;created=$null;doNotRetry=$true;
                        errorCode='C156_NATIVE_SAVE_UNCERTAIN';
                        error='Native save outcome uncertain. Reconcile in BUSY; do NOT retry.'}
                }
                if ($null -ne $c143Context) {
                    return @{success=$false;created=$null;doNotRetry=$true;
                        errorCode='C143_NATIVE_SAVE_OUTCOME_UNCERTAIN';
                        error='C143 native save returned unsuccessful; reconcile in BUSY. Do NOT retry.'}
                }
                if ($isPilotPdcCreate) {
                    return @{ success=$false; created=$null; doNotRetry=$true;
                        errorCode='C26_PDC_NATIVE_SAVE_OUTCOME_UNCERTAIN';
                        error='BUSY PDC save outcome uncertain. Inspect native voucher; do not retry.' }
                }
                if ($null -ne $c74GiftContext) {
                    return @{ success=$false; created=$null; doNotRetry=$true;
                        errorCode='C74_GIFT_NATIVE_SAVE_UNCERTAIN';
                        error=('BUSY may have saved this GIFT VOUCHER Sale. Do not retry; inspect native BUSY. '+[string]$errMsg) }
                }
                return @{ success=$false; error=if ($errMsg) { $errMsg } else { 'Unknown BUSY error' } }
            }

            # C48: PDC native save is non-retryable. Resolve exactly one native
            # Receipt by BUSY-persisted Narration2, type, series, date, and PDC
            # posting. A missing/mismatched VchNo is REVIEW_REQUIRED (not success).
            $verifiedPdcIdentityC48=$null
            if ($isPilotPdcCreate) {
                $verifiedPdcIdentityC48=Find-BCPdcNewReceiptAfterSaveC48 `
                    -fi $fi -ExpectedNarration2 $busyCloudNarration2 `
                    -ExpectedSeries $seriesName -ExpectedDate $busyDateText `
                    -ExpectedVchNo $vchNo
                if (-not $verifiedPdcIdentityC48.success) {
                    $reviewCode=0
                    try {$reviewCode=[int]$verifiedPdcIdentityC48.vchCode}catch{}
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C48_PDC_SAVED_REVIEW_REQUIRED';
                        error=('BUSY saved the PDC Receipt. Native identity/number readback requires review; do not save again. '+[string]$verifiedPdcIdentityC48.error);
                        data=@{vchType=$vchType;vchNo=$vchNo;vchSeries=$seriesName;
                            date=$Data.date;vchCode=$reviewCode}}
                }
            }

            # Apply the administrator's BusyCloud approval policy immediately
            # after BUSY creates the voucher:
            #   policy OFF -> ApprovalStatus 0 (Approval Not Required)
            #   policy ON  -> ApprovalStatus 2 (To be Approved)
            $approvalStateResult = Set-WebCreatedVoucherApprovalState `
                -fi $fi `
                -VchType $vchType `
                -VchNo $vchNo `
                -VchSeries ([string]$Data.vchSeries) `
                -VchDate ([string]$Data.date) `
                -UserName ([string]$Data.bridgeUserName) `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -VerifiedPdcIdentityC48 $verifiedPdcIdentityC48

            if (-not $approvalStateResult.success) {
                # The voucher already exists at this point. Explicitly return a
                # partial-success response so the client never retries creation.
                return @{
                    success = $false
                    created = $true
                    error = "Voucher was created in BUSY, but BusyCloud could not apply its configured approval state. Do not create it again. Details: $($approvalStateResult.error)"
                    data = @{
                        vchType = $vchType
                        vchSeries = $seriesName
                        vchNo = $vchNo
                        date = $Data.date
                        vchCode = $approvalStateResult.vchCode
                    }
                }
            }

            # BUSY COM may ignore unknown XML tags on some releases. Verify
            # readback; never turn a COM-created voucher into a retryable failure.
            $narration2Confirmed = $null
            if (-not [string]::IsNullOrWhiteSpace($busyCloudNarration2)) {
                $narration2Confirmed = $false
                try {
                    $postedCode = [int]$approvalStateResult.vchCode
                    $readback = Get-BusyCloudVoucherNarration2ByCode -fi $fi -VchCode $postedCode
                    $narration2Confirmed = ($readback -ceq $busyCloudNarration2)
                }
                catch { Write-Warning ("Narration2 readback failed for newly created voucher: " + $_.Exception.Message) }
                if (-not $narration2Confirmed) {
                    Write-Warning "BUSY voucher WAS CREATED, but Narration2 was not verified. Do not create it again; inspect the voucher before enabling for other companies."
                }
            }

            if ($isPilotPdcCreate -and -not $narration2Confirmed) {
                return @{success=$false;created=$true;doNotRetry=$true;
                    errorCode='C48_PDC_NARRATION2_REVIEW_REQUIRED';
                    error='Native PDC saved but its unique identity marker was not verified; no retry.';
                    data=@{vchCode=$approvalStateResult.vchCode;vchNo=$vchNo;vchSeries=$seriesName;date=$Data.date}}
            }

            # C26: read back the PDC native posting before reporting success.
            # If post-save verification is uncertain, do not invite a second save.
            if ($isPilotPdcCreate) {
                if (-not (Get-Command 'Get-BCPdcReceiptStatusReadOnly' -CommandType Function -ErrorAction SilentlyContinue)) {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C26_PDC_POSTSAVE_VERIFIER_NOT_LOADED';
                        error='Native Receipt saved, but PDC posting verification is unavailable. Manual review required.';
                        data=@{vchCode=$approvalStateResult.vchCode;vchNo=$vchNo}}
                }
                try {
                    $pdcPosted = Get-BCPdcReceiptStatusReadOnly -VchCode ([int]$approvalStateResult.vchCode) `
                        -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
                    if (-not $pdcPosted.success -or -not $pdcPosted.data -or
                        [string]$pdcPosted.data.status -cne 'PDC' -or
                        -not [bool]$pdcPosted.data.xmlConsistent) {
                        throw 'C26_PDC_NATIVE_READBACK_MISMATCH'
                    }
                } catch {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C26_PDC_POSTSAVE_REVIEW_REQUIRED';
                        error='Native Receipt saved; PDC readback not verified. Inspect in BUSY, do not retry.';
                        data=@{vchCode=$approvalStateResult.vchCode;vchNo=$vchNo}}
                }
            }
            # C74: native readback is REQUIRED. This never creates another COM object.
            # If any Tran1/Tran2/Tran3 value differs, the voucher MAY exist:
            # return created=true/doNotRetry and keep the operator in manual review.
            if ($null -ne $c74GiftContext) {
                $c74Ctx=$null; $c74Conn=$null
                try {
                    $c74Ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if ($null -eq $c74Ctx -or [int]$c74Ctx.dbType -ne 1 -or
                        ([string]$c74Ctx.database) -ine 'BusyComp0005_db12026') { throw 'Wrong fiscal SQL context.' }
                    $c74Conn=$c74Ctx.connection
                    if ($null -eq $c74Conn) { throw 'Missing fiscal SQL connection.' }
                    $header=Find-OfflinePostedVoucher -Connection $c74Conn -IsSqlServer $true `
                        -VchType 9 -VchNo $vchNo -SeriesName $seriesName `
                        -VchCode ([int]$approvalStateResult.vchCode)
                    if ($null -eq $header -or ([string]$header.VchNo).Trim() -cne $vchNo) {
                        throw 'Native Sale header identity not confirmed.'
                    }
                    $check=Test-OfflineC74GiftSaleIntegrity -Connection $c74Conn -Header $header `
                        -ExpectedPayload $Data -VoucherDate ([string]$Data.date) -ExpectedSeries $seriesName
                    if (-not $check.complete) { throw ('Native accounting mismatch: '+(@($check.reasons) -join ' ')) }
                    Write-Host "  [C74 GIFT NATIVE VERIFIED] code=$([int]$header.VchCode) no=$vchNo gross=$($c74GiftContext.Gross) net=$($c74GiftContext.Net) gift=$($c74GiftContext.Gift)" -ForegroundColor Green
                }
                catch {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C74_GIFT_NATIVE_POSTSAVE_REVIEW_REQUIRED';
                        error=('A native Sale may already exist. Do NOT save again. Check BUSY and reconcile: '+$_.Exception.Message);
                        data=@{vchCode=$approvalStateResult.vchCode;vchNo=$vchNo;vchSeries=$seriesName;date=$Data.date}}
                }
                finally { if ($c74Conn) { try{$c74Conn.Dispose()}catch{} } }
            }
            # C156: strict native accounting readback required BEFORE success.
            if ($null -ne $c156Context) {
                $c156Conn=$null
                try {
                    $r=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if($null -eq $r -or $null -eq $r.connection -or
                       [int]$r.dbType -ne [int]$c156Context.VerifiedDbType -or
                       ([string]$r.database) -cne ([string]$c156Context.VerifiedDatabase) -or
                       ([string]$c156Context.VerifiedCompany) -ine $CompanyCode -or
                       ([string]$c156Context.VerifiedInstance) -ine $InstanceId){
                        throw 'C192 post-save fiscal database/provider/company mismatch.'
                    }
                    $c156Conn=$r.connection
                    $c192IsSql=([int]$r.dbType -eq 1)
                    $nativeHeader=Find-OfflinePostedVoucher -Connection $c156Conn -IsSqlServer $c192IsSql `
                        -VchType 9 -VchNo $vchNo -SeriesName $seriesName -VchCode ([int]$approvalStateResult.vchCode)
                    if($null -eq $nativeHeader){throw 'C192 native voucher header missing after SaveVchFromXML.'}
                    $result=Test-OfflineC156MasterDrivenIntegrity -Connection $c156Conn -Header $nativeHeader `
                        -ExpectedPayload $Data -VoucherDate ([string]$Data.date) -ExpectedSeries $seriesName `
                        -ExpectedPlan $c156Context.Plan -IsSqlServer $c192IsSql `
                        -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if(-not [bool]$result.complete){throw ('C156 native accounting discrepancy: '+(@($result.reasons) -join '; '))}
                } catch {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C156_NATIVE_POSTSAVE_REVIEW_REQUIRED';
                        error=('C156 native Sale MAY ALREADY EXIST; do not retry. '+$_.Exception.Message);
                        data=@{vchNo=$vchNo;vchSeries=$seriesName;date=$Data.date;vchCode=$approvalStateResult.vchCode}}
                } finally {if($c156Conn){try{$c156Conn.Dispose()}catch{}}}
            }
            # C143: both LIVE and LOCAL require strict SQL native accounting
            # verification before Create-Voucher may report success.
            if ($null -ne $c143Context) {
                $c143Sql=$null
                try {
                    $readContext=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if ($null -eq $readContext -or [int]$readContext.dbType -ne 1 -or
                        ([string]$readContext.database) -cne ([string]$c143Context.VerifiedDatabase)) {
                        throw 'C143 fiscal readback database mismatch.'
                    }
                    $c143Sql=$readContext.connection
                    $header=Find-OfflinePostedVoucher -Connection $c143Sql -IsSqlServer $true `
                        -VchType 9 -VchNo $vchNo -SeriesName $seriesName `
                        -VchCode ([int]$approvalStateResult.vchCode)
                    if ($null -eq $header) { throw 'C143 native header missing after save.' }
                    if ($null -ne $c143Context.C153Plan) {
                        $check=Test-OfflineC153GeneralizedSaleIntegrity -Connection $c143Sql -Header $header `
                            -ExpectedPayload $Data -VoucherDate ([string]$Data.date) -ExpectedSeries $seriesName `
                            -ExpectedPlan $c143Context.C153Plan
                    } else {
                        $check=Test-OfflineC143ConsolidatedSaleIntegrity -Connection $c143Sql -Header $header `
                            -ExpectedPayload $Data -VoucherDate ([string]$Data.date) -ExpectedSeries $seriesName
                    }
                    if (-not [bool]$check.complete) {
                        throw ('C143 native accounting mismatch: '+(@($check.reasons) -join '; '))
                    }
                }
                catch {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C143_NATIVE_POSTSAVE_REVIEW_REQUIRED';
                        error=('C143 native Sale MAY ALREADY EXIST. Do NOT retry. '+$_.Exception.Message);
                        data=@{vchNo=$vchNo;vchSeries=$seriesName;date=$Data.date;
                            vchCode=$approvalStateResult.vchCode}}
                }
                finally { if ($c143Sql){try{$c143Sql.Dispose()}catch{}} }
            }
            # C175: after COM save, do not report success before independent
            # readback of item values, Discount, balanced ledger and new reference.
            if ($c175DiscountTest) {
                $c175Conn = $null
                try {
                    $c175Ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if ($null -eq $c175Ctx -or [int]$c175Ctx.dbType -ne 1 -or
                        ([string]$c175Ctx.database) -cne 'BusyComp0005_db12026') {
                        throw 'C175 post-save fiscal mismatch.'
                    }
                    $c175Conn=$c175Ctx.connection
                    if ($null -eq $c175Conn) { throw 'C175 post-save SQL connection unavailable.' }
                    $c175Header=Find-OfflinePostedVoucher -Connection $c175Conn -IsSqlServer $true `
                        -VchType 9 -VchNo $vchNo -SeriesName $seriesName -VchCode ([int]$approvalStateResult.vchCode)
                    if ($null -eq $c175Header) { throw 'C175 voucher not found after COM save.' }
                    $c175Check=Test-OfflineC64DiscountSaleIntegrity -Connection $c175Conn -Header $c175Header `
                        -ExpectedPayload $Data -VoucherDate ([string]$Data.date) -ExpectedSeries $seriesName
                    if (-not [bool]$c175Check.complete) {
                        throw ('C175 native discount readback mismatch: ' + (@($c175Check.reasons) -join '; '))
                    }
                    $c175Expected=[decimal]$c175Check.expectedTotal
                    $c175LedgerRows=@(Get-OfflineC64SqlRows -Connection $c175Conn -Sql @'
SELECT MasterCode1,Value1 FROM dbo.Tran2
WHERE VchType=9 AND VchCode=@Code AND RecType=1
'@ -Parameters @{Code=[int]$c175Header.VchCode})
                    $c175IncomeRows=@(Get-OfflineC64SqlRows -Connection $c175Conn -Sql @'
SELECT CM1 FROM dbo.Master1 WHERE MasterType=13
AND LTRIM(RTRIM(Name))=@SaleType
AND ISNULL(BlockedMaster,0)=0 AND ISNULL(DeactiveMaster,0)=0
'@ -Parameters @{SaleType=([string]$Data.saleType).Trim()})
                    if ($c175IncomeRows.Count -ne 1 -or $c175LedgerRows.Count -ne 2) {
                        throw 'C175 income master or ledger shape not unique.'
                    }
                    $c175IncomeCode=[int]$c175IncomeRows[0].CM1
                    $c175PartyRows=@($c175LedgerRows | Where-Object {
                        [int]$_.MasterCode1 -eq [int]$c175Header.MasterCode1 -and
                        [math]::Abs([decimal]$_.Value1+$c175Expected) -le [decimal]0.02
                    })
                    $c175IncomePosted=@($c175LedgerRows | Where-Object {
                        [int]$_.MasterCode1 -eq $c175IncomeCode -and
                        [math]::Abs([decimal]$_.Value1-$c175Expected) -le [decimal]0.02
                    })
                    if ($c175PartyRows.Count -ne 1 -or $c175IncomePosted.Count -ne 1) {
                        throw 'C175 native Sales Type income ledger/party allocation mismatch.'
                    }
                    $c175Refs=@(Get-OfflineC64SqlRows -Connection $c175Conn -Sql @'
SELECT RecType,Method,NewRefVchType,NewRefVchCode,Value1
FROM dbo.Tran3 WHERE VchType=9 AND VchCode=@Code AND RecType=1
'@ -Parameters @{Code=[int]$c175Header.VchCode})
                    if ($c175Refs.Count -ne 1 -or
                        [int]$c175Refs[0].Method -ne 1 -or
                        [int]$c175Refs[0].NewRefVchType -ne 9 -or
                        [int]$c175Refs[0].NewRefVchCode -ne [int]$c175Header.VchCode -or
                        [math]::Abs([decimal]$c175Refs[0].Value1+$c175Expected) -gt [decimal]0.02) {
                        throw 'C175 native new-reference identity/amount mismatch.'
                    }
                    Write-Host ('  [C175 NATIVE DISCOUNT VERIFIED] code={0} net={1}' -f $c175Header.VchCode,$c175Expected) -ForegroundColor Green
                }
                catch {
                    return @{success=$false;created=$true;doNotRetry=$true;
                        errorCode='C175_NATIVE_POSTSAVE_REVIEW_REQUIRED';
                        error=('C175 COM save was attempted; voucher may exist. DO NOT RETRY. '+$_.Exception.Message);
                        data=@{vchNo=$vchNo;vchSeries=$seriesName;date=$Data.date;vchCode=$approvalStateResult.vchCode}}
                }
                finally {if($null -ne $c175Conn){try{$c175Conn.Dispose()}catch{}}}
            }
            Clear-StockCaches -InstanceId $InstanceId -CompanyCode $CompanyCode
            return @{
                success=$true
                message="$($cfg.xmlRoot) created successfully"
                data=@{
                    vchType=$vchType
                    vchSeries=$seriesName
                    vchNo=$vchNo
                    date=$Data.date
                    party=$Data.party
                    numberingSource=$adminConfig.source
                    vchCode=$approvalStateResult.vchCode
                    approvalRequired=$approvalStateResult.approvalRequired
                    approvalStatus=$approvalStateResult.approvalStatus
                    approvalStatusText=$approvalStateResult.approvalStatusText
                    narration2=$busyCloudNarration2
                    narration2Confirmed=$narration2Confirmed
                }
            }
        } catch {
            $lastExceptionMsg = $_.Exception.Message
            if ($c175SaveAttempted) {
                return @{success=$false;created=$null;doNotRetry=$true;
                    errorCode='C175_NATIVE_OUTCOME_UNCERTAIN';
                    error=('C175 native Discount voucher may exist. Reconcile; do NOT retry. '+$lastExceptionMsg)}
            }
            if ($c156SaveAttempted) {
                return @{success=$false;created=$null;doNotRetry=$true;
                    errorCode='C156_NATIVE_OUTCOME_UNCERTAIN';
                    error=('C156 native Sale may exist. Reconcile, do NOT retry. '+$lastExceptionMsg)}
            }
            if ($c143SaveAttempted) {
                return @{success=$false;created=$null;doNotRetry=$true;
                    errorCode='C143_NATIVE_SAVE_OUTCOME_UNCERTAIN';
                    error=('C143 native Sale may already exist. Do NOT retry. '+$lastExceptionMsg)}
            }
            if ($c74SaveAttempted) {
                return @{success=$false;created=$null;doNotRetry=$true;
                    errorCode='C74_GIFT_NATIVE_OUTCOME_UNCERTAIN';
                    error=('Native GIFT VOUCHER save may have occurred. Do not retry; inspect BUSY. '+$lastExceptionMsg)}
            }
            if ($null -ne $c74GiftContext) {
                return @{success=$false;created=$false;doNotRetry=$true;
                    errorCode='C74_GIFT_PREFLIGHT_OR_XML_FAILED';
                    error=('No confirmed native save; do not submit repeatedly. '+$lastExceptionMsg)}
            }
            if ($pdcSaveAttempted) {
                # A thrown COM error is not proof the voucher was not saved.
                return @{success=$false;created=$null;doNotRetry=$true;
                    errorCode='C26_PDC_NATIVE_SAVE_OUTCOME_UNCERTAIN';
                    error='Native PDC save may have occurred; inspect BUSY before any retry.'}
            }
            $script:ActiveConnection = $null
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
            $attempt++
        } finally {
            Disconnect-BUSY $fi
        }
    }

    return @{ success=$false; error="Database error. Connection reset. Details: $lastExceptionMsg" }
}

function Modify-Voucher {
    param($Data, [string]$InstanceId = "",[string]$CompanyCode = "")

    $vchType = [int]$Data.vchType
    $cfg = $script:VoucherConfig[$vchType]
    
    if (-not $cfg) { return @{ success = $false; error = "Unsupported vchType" } }
    if (-not $Data.vchNo -or [string]$Data.vchNo -eq "") { return @{ success = $false; error = "vchNo is required for modify" } }

        # ------------------------------------------------------------
    # Keep BBA behaviour consistent between Create and Modify.
    # ------------------------------------------------------------
    $isChallanType = ($vchType -eq 11 -or $vchType -eq 4)
    $isOrderType = ($vchType -eq 12 -or $vchType -eq 13)
    $isQuotationType = ($vchType -eq 26 -or $vchType -eq 27)

    $skipBBA = [bool](
        $isChallanType -or
        $isOrderType -or
        $isQuotationType
    )
    
    $maxAttempts = 2
    $attempt = 1
    $lastExceptionMsg = ""

    while ($attempt -le $maxAttempts) {
        $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $fi) { return @{ success = $false; error = "BUSY connection failed" } }
        
        try {
            # routes.ps1 resolves the existing voucher before modify and places
            # its current approval state here. Preserve 0/1/2 exactly across
            # SaveVchFromXML; otherwise BUSY may auto-change approval state.
            $approvalStatusToPreserve = -1
            try {
                if ($null -ne $Data.preserveApprovalStatus) {
                    $candidateStatus = [int]$Data.preserveApprovalStatus
                    if ($candidateStatus -in @(0,1,2)) { $approvalStatusToPreserve = $candidateStatus }
                }
            } catch {}

            $approvalVchCode = 0
            $approvalMarkerSnapshot = $null

            if ($approvalStatusToPreserve -in @(0,1,2)) {
                $beforeState = Get-VoucherApprovalStateByIdentity `
                    -VchType $vchType `
                    -VchNo ([string]$Data.vchNo) `
                    -VchDate ([string]$Data.date) `
                    -VchSeries ([string]$Data.vchSeries) `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -ExistingFi $fi

                if ($beforeState.success -and $beforeState.found) {
                    $approvalVchCode = [int]$beforeState.vchCode
                }

                # Approved vouchers must retain the original Action=3 marker so
                # BUSY continues to show the original Approved By / Approved At.
                if ($approvalStatusToPreserve -eq 1 -and $approvalVchCode -gt 0) {
                    $approvalRs = $fi.GetRecordset("SELECT TOP 1 Type,ActionTime,UserName,D1,D2,D3,D4,D5,Notes,ComputerName FROM CheckList WHERE Code=$approvalVchCode AND Action=3 ORDER BY ActionTime DESC")
                    if ($approvalRs -and -not $approvalRs.EOF) {
                        function Read-ModifyApprovalField { param($R,[string]$F,$D); try { $v=$R.Fields.Item($F).Value; if ($null -ne $v -and $v -ne [System.DBNull]::Value) { return $v } } catch {}; return $D }
                        $approvalMarkerSnapshot = @{
                            Type = [int](Read-ModifyApprovalField $approvalRs "Type" 2)
                            ActionTime = Read-ModifyApprovalField $approvalRs "ActionTime" (Get-Date)
                            UserName = [string](Read-ModifyApprovalField $approvalRs "UserName" "")
                            D1 = Read-ModifyApprovalField $approvalRs "D1" 0
                            D2 = Read-ModifyApprovalField $approvalRs "D2" 0
                            D3 = Read-ModifyApprovalField $approvalRs "D3" 0
                            D4 = Read-ModifyApprovalField $approvalRs "D4" 0
                            D5 = Read-ModifyApprovalField $approvalRs "D5" 0
                            Notes = [string](Read-ModifyApprovalField $approvalRs "Notes" "")
                            ComputerName = [string](Read-ModifyApprovalField $approvalRs "ComputerName" "BUSYCLOUD")
                        }
                    }
                    if ($approvalRs) { try { $approvalRs.Close() } catch {} }
                }
            }

            # Preserve an existing Narration2 (including an unrelated integration's
            # provenance). Only add BusyCloud marker if this field was empty.
            $busyCloudNarration2 = ''
            if (Test-BusyCloudNarration2Enabled) {
                $beforeMarkerState = Get-VoucherApprovalStateByIdentity `
                    -VchType $vchType -VchNo ([string]$Data.vchNo) `
                    -VchDate ([string]$Data.date) -VchSeries ([string]$Data.vchSeries) `
                    -InstanceId $InstanceId -CompanyCode $CompanyCode -ExistingFi $fi
                if (-not $beforeMarkerState.success -or -not $beforeMarkerState.found) {
                    throw 'Could not safely identify existing BUSY voucher to preserve Narration2.'
                }
                $busyCloudNarration2 = Get-BusyCloudVoucherNarration2ByCode `
                    -fi $fi -VchCode ([int]$beforeMarkerState.vchCode)
                if ([string]::IsNullOrWhiteSpace($busyCloudNarration2)) {
                    $busyCloudNarration2 = New-BusyCloudNarration2 `
                        -InstanceId $InstanceId -CompanyCode $CompanyCode `
                        -VchType $vchType -VchSeries ([string]$Data.vchSeries) `
                        -VchDate ([string]$Data.date) -VchNo ([string]$Data.vchNo)
                }
            }

           $xml = if ($cfg.isAccounting) {
                Build-AccountingVoucherXml `
                    -Data $Data `
                    -Cfg $cfg `
                    -VchType $vchType `
                    -VchNo ([string]$Data.vchNo) `
                    -SkipBBA $false `
                    -fi $fi `
                    -Narration2 $busyCloudNarration2
            } else {
                Build-VoucherXml `
                    -Data $Data `
                    -Cfg $cfg `
                    -VchType $vchType `
                    -VchNo ([string]$Data.vchNo) `
                    -SkipBBA $skipBBA `
                    -fi $fi `
                    -Narration2 $busyCloudNarration2 `
                    -InstanceId $InstanceId -CompanyCode $CompanyCode
            }

            $errMsg = ""
            $saved = $fi.SaveVchFromXML($vchType, $xml, [ref]$errMsg, $true)
            
            if ($saved -eq $true) {
                # Restore the exact approval state that existed before modify.
                # 0 = Approval Not Required, 1 = Approved, 2 = To be Approved.
                if ($approvalStatusToPreserve -in @(0,1,2)) {
                    if ($approvalVchCode -le 0) {
                        $afterState = Get-VoucherApprovalStateByIdentity `
                            -VchType $vchType `
                            -VchNo ([string]$Data.vchNo) `
                            -VchDate ([string]$Data.date) `
                            -VchSeries ([string]$Data.vchSeries) `
                            -InstanceId $InstanceId `
                            -CompanyCode $CompanyCode `
                            -ExistingFi $fi
                        if ($afterState.success -and $afterState.found) { $approvalVchCode = [int]$afterState.vchCode }
                    }

                    if ($approvalVchCode -gt 0) {
                        $fi.ExecuteQuery("UPDATE Tran1 SET ApprovalStatus=$approvalStatusToPreserve WHERE VchCode=$approvalVchCode")

                        # SaveVchFromXML can rewrite a pending Sale Order's
                        # Tran2 item rows to the normal RecType=4 representation.
                        # Once we restore ApprovalStatus=2, normalize the detail
                        # rows back to the empirically verified BUSY pending
                        # representation (Sale Order RecType 15).
                        #
                        # This uses the existing voucher-type-scoped helper;
                        # currently only VchType 12 has a verified mapping.
                        if ($approvalStatusToPreserve -eq 2) {
                            Set-BusyPendingVoucherStructure `
                                -fi $fi `
                                -VchCode $approvalVchCode `
                                -VchType $vchType
                        }

                        if ($approvalStatusToPreserve -ne 1) {
                            # Pending / Not Required must not carry an approval marker.
                            $fi.ExecuteQuery("DELETE FROM CheckList WHERE Code=$approvalVchCode AND Action=3")
                        }
                        else {
                            # Keep exactly the original approval marker. If BUSY
                            # generates/removes Action=3 during SaveVchFromXML,
                            # normalize it back to the pre-modify Approved By / At.
                            if ($null -ne $approvalMarkerSnapshot) {
                                function To-ModifyNumberLiteral { param($Value); try { return ([double]$Value).ToString("0.################", [System.Globalization.CultureInfo]::InvariantCulture) } catch { return "0" } }
                                $found = Get-InstanceForCompany -CompanyCode $CompanyCode -InstanceId $InstanceId
                                $dbType = if ($found -and $null -ne $found.instance.dbType) { [int]$found.instance.dbType } else { 0 }
                                $dt = [datetime]$approvalMarkerSnapshot.ActionTime
                                $dateExpr = if ($dbType -eq 1) { "'" + $dt.ToString("yyyy-MM-dd HH:mm:ss.fff") + "'" } else { "#" + $dt.ToString("MM/dd/yyyy HH:mm:ss") + "#" }
                                $safeApprovedBy = ([string]$approvalMarkerSnapshot.UserName).Replace("'", "''")
                                $safeApprovalNotes = ([string]$approvalMarkerSnapshot.Notes).Replace("'", "''")
                                $safeApprovalComputer = ([string]$approvalMarkerSnapshot.ComputerName).Replace("'", "''")
                                $d1 = To-ModifyNumberLiteral $approvalMarkerSnapshot.D1
                                $d2 = To-ModifyNumberLiteral $approvalMarkerSnapshot.D2
                                $d3 = To-ModifyNumberLiteral $approvalMarkerSnapshot.D3
                                $d4 = To-ModifyNumberLiteral $approvalMarkerSnapshot.D4
                                $d5 = To-ModifyNumberLiteral $approvalMarkerSnapshot.D5
                                $markerType = [int]$approvalMarkerSnapshot.Type
                                $fi.ExecuteQuery("DELETE FROM CheckList WHERE Code=$approvalVchCode AND Action=3")
                                $fi.ExecuteQuery("INSERT INTO CheckList (Type,Code,Action,ActionTime,UserName,D1,D2,D3,D4,D5,Notes,ComputerName) VALUES ($markerType,$approvalVchCode,3,$dateExpr,'$safeApprovedBy',$d1,$d2,$d3,$d4,$d5,'$safeApprovalNotes','$safeApprovalComputer')")
                            }
                        }
                    }
                }

                if ($Data.bridgeUserName) {
                    Update-CheckListCreator -fi $fi -VchType $vchType -VchNo ([string]$Data.vchNo) -VchDate $Data.date -VchSeries ([string]$Data.vchSeries) -UserName $Data.bridgeUserName -InstanceId $InstanceId -CompanyCode $CompanyCode
                }

                Clear-StockCaches -InstanceId $InstanceId -CompanyCode $CompanyCode
                return @{
                    success = $true
                    message = "$($cfg.xmlRoot) modified"
                    data = @{
                        vchType = $vchType
                        vchSeries = $Data.vchSeries
                        vchNo = $Data.vchNo
                        date = $Data.date
                    }
                }
            } else {
                return @{ success = $false; error = if ($errMsg) { $errMsg } else { "Unknown BUSY error" } }
            }
        } catch {
            $lastExceptionMsg = $_.Exception.Message
            $script:ActiveConnection = $null
            try { $script:ActiveConnection.CloseDB() } catch {}
            try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
            
            if ($attempt -eq 1) {
                Write-Host "2026-06-26 [WARNING] Idle connection timeout detected on Modify. Reconnecting for Attempt 2..." -ForegroundColor Yellow
            }
            $attempt++
        } finally {
            Disconnect-BUSY $fi
        }
    }

    return @{ success = $false; error = "Database error. Connection reset. Details: $lastExceptionMsg" }
}



# ═══════════════════════════════════════════════════════════════
#  DELETE VOUCHER
# ═══════════════════════════════════════════════════════════════

function Delete-Voucher {
    param($Data, [string]$InstanceId = "", [string]$CompanyCode = "")

    $cfg = $script:VoucherConfig[[int]$Data.vchType]
    if (-not $cfg) { return @{ success = $false; error = "Unsupported vchType" } }
    
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $fi) { return @{ success = $false; error = "BUSY connection failed" } }
    
    try {
        $errMsg = ""
        $deleted = $fi.DeleteVch($Data.vchType, $Data.vchSeries, $Data.vchDate, $Data.vchNo, [ref]$errMsg)
        
        if ($deleted -eq $true) {
            Clear-StockCaches -InstanceId $InstanceId -CompanyCode $CompanyCode
            return @{ success = $true; message = "Voucher deleted successfully" }
        } else {
            return @{ success = $false; error = if ($errMsg) { $errMsg } else { "Unknown BUSY error" } }
        }
    } catch {
        $script:ActiveConnection = $null
        try { $script:ActiveConnection.CloseDB() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
        return @{ success = $false; error = "Database error. Connection reset. Please try deleting again." }
    } finally {
        Disconnect-BUSY $fi
    }
}

