# C153 TEST ONLY: explicit, separate startup opt-in for generalized flat-additive Sales.
# This gate never authorizes any other company/fiscal database or unmarked voucher.
$script:C153AdditiveEnabledAtStartup = (
    [string][Environment]::GetEnvironmentVariable(
        'BUSYCLOUD_C153_COMP0005_ADDITIVE_GATE', 'Process') -ceq '1'
)
Write-Host ("  [C153-BOOT] pid={0} additiveTestGate={1}" -f $PID, $script:C153AdditiveEnabledAtStartup) -ForegroundColor DarkCyan
function Test-C153StartupGate { return ($script:C153AdditiveEnabledAtStartup -eq $true) }

# C148: Snapshot the explicit C145 test gate WHEN the module loads in Main.
# Deliberately immutable for this Main lifetime. Authorizing a new test run
# requires a restart with the flag explicitly set. No default authorization.
$script:C148C145GateEnabledAtStartup = (
    [string][Environment]::GetEnvironmentVariable(
        'BUSYCLOUD_C145_COMP0005_TEST_GATE', 'Process') -ceq '1'
)
Write-Host ("  [C148-C145-BOOT] pid={0} testGate={1}" -f $PID, $script:C148C145GateEnabledAtStartup) -ForegroundColor DarkCyan
function Test-C148C145StartupGate {
    return ($script:C148C145GateEnabledAtStartup -eq $true)
}

# 05-xml-accounting.ps1
# Extracted from vouchers.ps1. Keep functions behavior-compatible with the monolith.

# Sale-only accounting total parity: a Bill Sundry is either an addition or a
# deduction, matching the voucher form's named-sundry convention.
# This helper never writes BUSY records.
# C74 restricted, server-authorized native GIFT VOUCHER pilot. No writes.
# This is deliberately limited to Comp0005 and ONE exact nonzero master.
# No new COM objects: read the current fiscal SQL master directly.
function Get-C74GiftSaleContext {
    param($Data, [string]$InstanceId, [string]$CompanyCode)
    $sundries = @($Data.billSundries | Where-Object {
        $null -ne $_ -and [math]::Abs([decimal]$_.amount) -gt [decimal]0.005
    })
    $gifts = @($sundries | Where-Object {
        ([string]$_.name).Trim().Equals('GIFT VOUCHER',[System.StringComparison]::OrdinalIgnoreCase)
    })
    if ($gifts.Count -eq 0) { return $null }
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        throw 'C74 GIFT VOUCHER native posting is allowed only in the Comp0005 test pilot.'
    }
    if ($sundries.Count -ne 1 -or $gifts.Count -ne 1) {
        throw 'C74 pilot supports exactly one nonzero GIFT VOUCHER Bill Sundry; mixed sundries are blocked.'
    }
    $giftRow = $gifts[0]
    if ([decimal]$giftRow.amount -le 0 -or [math]::Abs([decimal]$giftRow.percentVal) -gt 0) {
        throw 'C74 pilot requires one positive absolute GIFT VOUCHER amount and no percentage.'
    }
    $gift=[decimal]::Round([decimal]$giftRow.amount,2,[System.MidpointRounding]::AwayFromZero)
    if ($gift -le 0) { throw 'C74 GIFT VOUCHER amount must exceed zero.' }
    if (([string]$Data.saleType).Trim() -ine 'Services') {
        throw 'C74 pilot is limited to Services Sales, matching the verified native example.'
    }
    if ($null -ne $Data.settlements) {
        throw 'C74 pilot does not support POS settlements; use a normal credit Sale.'
    }
    if ($Data.linkedOrder -or @($Data.linkedChallans | Where-Object { $null -ne $_ }).Count -gt 0) {
        throw 'C74 pilot does not support linked orders or challans.'
    }
    $items=@($Data.items | Where-Object {
        $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)
    })
    if ($items.Count -eq 0) { throw 'C74 pilot requires at least one native item.' }
    [decimal]$gross=0
    $saleAcc=''
    foreach($item in $items){
        $itemCode=0
        try{$itemCode=[int]$item.itemCode}catch{}
        if ($itemCode -le 0 -or [decimal]$item.qty -le 0 -or [decimal]$item.amount -le 0 -or
            [decimal]$item.discVal -ne 0) {
            throw 'C74 pilot requires valid item identity/quantity/amount and no item-level discounts.'
        }
        $cf=[decimal]0; $af=[decimal]0
        try{$cf=[decimal]$item.conFactor}catch{}
        try{$af=[decimal]$item.altQtyConFactor}catch{}
        if (($cf -ne 0 -and $cf -ne 1) -or ($af -ne 0 -and $af -ne 1) -or
            [bool]$item.enteredInAltUnit) {
            throw 'C74 pilot supports main-unit, unity-conversion items only.'
        }
        $itemSalesAccount=([string]$item.salesAccount).Trim()
        if ($itemSalesAccount.Length -eq 0) { $itemSalesAccount='Sales' }
        if ($saleAcc.Length -eq 0) { $saleAcc=$itemSalesAccount }
        elseif (-not $saleAcc.Equals($itemSalesAccount,[System.StringComparison]::OrdinalIgnoreCase)) {
            throw 'C74 pilot requires one common Sales account across all items.'
        }
        $gross += [decimal]$item.amount
    }
    $gross=[decimal]::Round($gross,2,[System.MidpointRounding]::AwayFromZero)
    $net=$gross-$gift
    if ($net -le 0) { throw 'C74 pilot requires a positive Sale net amount.' }
    $refs=@($Data.refEntries | Where-Object { $null -ne $_ })
    if ($refs.Count -gt 1) { throw 'C74 pilot supports one New Reference, not split/adjustment references.' }
    if ($refs.Count -eq 1) {
        if ([int]$refs[0].refType -ne 1) { throw 'C74 pilot requires a New Reference (Method 1).' }
        $clientRef=[decimal]$refs[0].amount
        if ([math]::Abs($clientRef-$net) -gt [decimal]0.02 -and
            [math]::Abs($clientRef-$gross) -gt [decimal]0.02) {
            throw 'C74 pilot reference amount does not match either expected gross or net.'
        }
    }
    $ctx=$null; $conn=$null; $cmd=$null; $reader=$null
    try {
        if (-not (Get-Command Get-BusyCloudFastConfigDbContext -ErrorAction SilentlyContinue)) {
            throw 'C74 fiscal SQL resolver unavailable.'
        }
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or [int]$ctx.dbType -ne 1 -or
            ([string]$ctx.database) -ine 'BusyComp0005_db12026') {
            throw 'C74 wrong or unknown fiscal database.'
        }
        $conn=$ctx.connection
        if ($null -eq $conn) { throw 'C74 fiscal SQL connection is unavailable.' }
        $cmd=$conn.CreateCommand()
        $cmd.CommandTimeout=10
        $cmd.CommandText=@'
SELECT M.Code,M.Name,M.I1,M.I7,M.B1,M.B2,M.CM3,M.BlockedMaster,M.DeactiveMaster,A.Name AS AccountName
FROM Master1 M LEFT JOIN Master1 A ON A.Code=M.CM3
WHERE M.MasterType=9 AND M.Code=2931
'@
        $reader=$cmd.ExecuteReader()
        if (-not $reader.Read()) { throw 'C74 native GIFT VOUCHER master (2931) not found.' }
        $masterOK=([int]$reader['Code'] -eq 2931 -and
            ([string]$reader['Name']).Trim() -ceq 'GIFT VOUCHER' -and
            [int]$reader['I1'] -eq 0 -and [int]$reader['I7'] -eq 1 -and
            -not [bool]$reader['B1'] -and -not [bool]$reader['B2'] -and
            -not [bool]$reader['BlockedMaster'] -and -not [bool]$reader['DeactiveMaster'] -and
            [int]$reader['CM3'] -eq 2930 -and
            ([string]$reader['AccountName']).Trim() -ceq 'GIFT VOUCHER EXPENSES')
        if (-not $masterOK) { throw 'C74 native GIFT VOUCHER master settings changed: posting refused.' }
    }
    finally {
        if ($reader){$reader.Close();$reader.Dispose()}
        if ($cmd){$cmd.Dispose()}
        if ($conn){$conn.Dispose()}
    }
    return @{
        Gross=$gross; Net=$net; Gift=$gift; SundryCode=2931
        ExpenseCode=2930; ExpenseAccount='GIFT VOUCHER EXPENSES'
        SalesAccount=$saleAcc; ReferenceGross=$gross
    }
}

# C86: OFF by default, single verified pilot profile only.
# A native Services Sale on 2026-11-30 (VchCode 14266) established:
# Gross 195762.70 + LC 50.00 = customer/header/reference 195812.70.
# The service-income ledger was 1088, and the item remained gross.
# This is NOT a general additive Bill Sundry engine.
function Get-C86LcServiceSaleContext {
    param($Data, [string]$InstanceId, [string]$CompanyCode, [bool]$OfflineSyncSale = $false)
    $sundries = @($Data.billSundries | Where-Object { $null -ne $_ })
    $nonzero = @($sundries | Where-Object { [math]::Abs([decimal]$_.amount) -gt [decimal]0.005 })
    $lc = @($nonzero | Where-Object {
        ([string]$_.name).Trim().Equals('LC Chargers',[System.StringComparison]::OrdinalIgnoreCase)
    })
    if ($lc.Count -eq 0) { return $null }
    if ($env:BUSYCLOUD_C86_LC_SERVICES_PILOT -cne '1') {
        throw 'C86 LC Chargers pilot is DISABLED; no native Sale will be created.'
    }
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005' -or -not $OfflineSyncSale) {
        throw 'C86 LC Chargers pilot allows only Comp0005 offline Sales on the test instance.'
    }
    if (@($sundries).Count -ne 1 -or $nonzero.Count -ne 1 -or $lc.Count -ne 1) {
        throw 'C86 requires exactly one Bill Sundry row: LC Chargers, with no mixed or zero-value rows.'
    }
    if (([string]$Data.vchSeries).Trim() -ine 'TAX_OTHERS' -or
        ([string]$Data.saleType).Trim() -ine 'Services') {
        throw 'C86 only permits TAX_OTHERS Services Sales, matching native reference voucher 14266.'
    }
    if (([string]$Data.party).Trim() -ine '12 ZONE (PVT) LTD') {
        throw 'C86 pilot customer must match the native reference: 12 ZONE (PVT) LTD.'
    }
    if ($null -ne $Data.settlements -or $Data.linkedOrder -or
        @($Data.linkedChallans | Where-Object { $null -ne $_ }).Count -gt 0) {
        throw 'C86 excludes settlements, linked orders, and linked challans.'
    }
    $rows=@($Data.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
    if ($rows.Count -ne 1) { throw 'C86 pilot accepts exactly one native item.' }
    $item=$rows[0]
    $itemCode=0; try {$itemCode=[int]$item.itemCode} catch {}
    if ($itemCode -ne 1185 -or ([string]$item.itemName).Trim() -ine 'ATF MULTI-VEHICLE 4L') {
        throw 'C86 pilot item must match native reference item code 1185.'
    }
    # BusyWeb VoucherItem payload does not include salesAccount. Do not require
    # a client-owned ledger field for the C86 accounting decision. The server
    # validates native account 1088 below and forces it in AccEntries XML.
    # Reject an explicit unknown ledger if a future client starts supplying one.
    $suppliedIncome=([string]$item.salesAccount).Trim()
    if ($suppliedIncome.Length -gt 0 -and
        $suppliedIncome -ine 'Sales' -and
        $suppliedIncome -ine 'Service Charges Receipts') {
        throw 'C86 received an unexpected item income-account value; no native save attempted.'
    }
    if ([decimal]$item.qty -le 0 -or [decimal]$item.amount -le 0 -or [decimal]$item.discVal -ne 0 -or
        [bool]$item.enteredInAltUnit) { throw 'C86 requires positive item qty/gross, no item discount and main unit.' }
    $cf=[decimal]0; $af=[decimal]0
    try {$cf=[decimal]$item.conFactor} catch {}
    try {$af=[decimal]$item.altQtyConFactor} catch {}
    if ($cf -notin @(0,1) -or $af -notin @(0,1)) { throw 'C86 supports unity item conversion only.' }
    if ([decimal]$lc[0].amount -le 0 -or [math]::Abs([decimal]$lc[0].percentVal) -gt 0) {
        throw 'C86 requires a positive absolute LC Chargers amount, no percentage.'
    }
    if ([int]$lc[0].srNo -ne 1) { throw 'C86 requires the Bill Sundry to be row 1.' }
    $charge=[decimal]::Round([decimal]$lc[0].amount,2,[System.MidpointRounding]::AwayFromZero)
    if ($charge -le 0 -or $charge -gt 100) { throw 'C86 pilot LC amount must be between Rs. 0.01 and Rs. 100.00.' }
    $gross=[decimal]::Round([decimal]$item.amount,2,[System.MidpointRounding]::AwayFromZero)
    $total=$gross+$charge
    $refs=@($Data.refEntries | Where-Object { $null -ne $_ })
    if ($refs.Count -gt 1) { throw 'C86 only permits one New Reference, not split or against references.' }
    if ($refs.Count -eq 1) {
        if ([int]$refs[0].refType -ne 1 -or
            [math]::Abs([decimal]$refs[0].amount-$total) -gt [decimal]0.02) {
            throw 'C86 New Reference must equal the full gross-plus-LC customer amount.'
        }
    }
    $ctx=$null; $conn=$null; $cmd=$null; $reader=$null
    try {
        if (-not (Get-Command Get-BusyCloudFastConfigDbContext -ErrorAction SilentlyContinue)) {
            throw 'C86 fiscal SQL master resolver unavailable.'
        }
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or [int]$ctx.dbType -ne 1 -or
            ([string]$ctx.database) -ine 'BusyComp0005_db12026') {
            throw 'C86 fiscal database mismatch.'
        }
        $conn=$ctx.connection
        if ($null -eq $conn) { throw 'C86 fiscal SQL connection unavailable.' }
        $cmd=$conn.CreateCommand()
        $cmd.CommandTimeout=10
        $cmd.CommandText=@'
SELECT M.Code,M.Name,M.I1,M.I2,M.I3,M.I5,M.I7,M.B1,M.B2,M.B7,
       M.CM1,M.CM2,M.CM3,M.BlockedMaster,M.DeactiveMaster
FROM dbo.Master1 M WHERE M.MasterType=9 AND M.Code=1630
'@
        $reader=$cmd.ExecuteReader()
        if (-not $reader.Read()) { throw 'C86 native LC Chargers master code 1630 is missing.' }
        $ok=([int]$reader['Code'] -eq 1630 -and
            ([string]$reader['Name']).Trim() -ceq 'LC Chargers' -and
            [int]$reader['I1'] -eq 1 -and [int]$reader['I2'] -eq 0 -and
            [int]$reader['I3'] -eq 2 -and [int]$reader['I5'] -eq 0 -and
            [int]$reader['I7'] -eq 1 -and
            -not [bool]$reader['B1'] -and [bool]$reader['B2'] -and -not [bool]$reader['B7'] -and
            [int]$reader['CM1'] -eq 0 -and [int]$reader['CM2'] -eq 0 -and
            [int]$reader['CM3'] -eq 0 -and
            -not [bool]$reader['BlockedMaster'] -and -not [bool]$reader['DeactiveMaster'])
        if (-not $ok) { throw 'C86 native LC Chargers configuration changed; no save attempted.' }
        $reader.Close(); $reader.Dispose(); $reader=$null
        $cmd.CommandText=@'
SELECT Code,Name,BlockedMaster,DeactiveMaster FROM dbo.Master1
WHERE Code IN (1088,1185,4212)
'@
        $reader=$cmd.ExecuteReader()
        $masterRows=@{}
        while ($reader.Read()) {
            $code=[int]$reader['Code']
            $masterRows[$code]=@{Name=([string]$reader['Name']).Trim();
                Blocked=[bool]$reader['BlockedMaster'];Deactive=[bool]$reader['DeactiveMaster']}
        }
        $expectedNames=@{1088='Service Charges Receipts';1185='ATF MULTI-VEHICLE 4L';4212='12 ZONE (PVT) LTD'}
        foreach($id in @($expectedNames.Keys)) {
            $name=[string]$expectedNames[$id]
            if (-not $masterRows.ContainsKey($id) -or $masterRows[$id].Name -cne $name -or
                $masterRows[$id].Blocked -or $masterRows[$id].Deactive) {
                throw "C86 fiscal master $id does not match verified native configuration."
            }
        }
    } finally {
        if ($reader) { $reader.Close();$reader.Dispose() }
        if ($cmd) { $cmd.Dispose() }
        if ($conn) { $conn.Dispose() }
    }
    return @{Gross=$gross;Net=$total;Charge=$charge;SundryCode=1630;
        IncomeAccountCode=1088;IncomeAccount='Service Charges Receipts';
        ItemCode=1185;CustomerCode=4212;ReferenceAmount=$total}
}

function Get-BCSaleSundryNetTotal {
    param($Items, $BillSundries)

    [decimal]$gross = 0
    foreach ($item in @($Items)) {
        if ([string]::IsNullOrWhiteSpace([string]$item.itemName)) { continue }
        [decimal]$lineAmount = [decimal]$item.amount
        if ($lineAmount -lt 0) { throw 'Negative Sale item amount is not supported by the net posting safety check.' }
        $gross += $lineAmount
    }
    $gross = [decimal]::Round($gross, 2, [System.MidpointRounding]::AwayFromZero)
    if ($gross -le 0) { throw 'Sale with bill sundries must have a positive item total.' }

    [decimal]$net = $gross
    foreach ($bs in @($BillSundries)) {
        if ($null -eq $bs) { continue }
        $name = ([string]$bs.name).Trim()
        $amount = [math]::Abs([decimal]$bs.amount)
        if ($amount -eq 0) { continue }
        if ([string]::IsNullOrWhiteSpace($name)) {
            throw 'Cannot post a nonzero unnamed Bill Sundry.'
        }
        # This targeted patch is validated for subtractive Bill Sundries only.
        # Tax, freight or other positive sundries may require separate accounting
        # allocations in BUSY; reject until their native posting parity is known.
        if ($name -match '(?i)discount|less|\(-\)') { $net -= $amount }
        else { throw "Unsupported additive Sale Bill Sundry '$name' in the discount net-posting safety patch." }
    }
    $net = [decimal]::Round($net, 2, [System.MidpointRounding]::AwayFromZero)
    if ($net -lt 0) { throw 'Bill sundries cannot exceed the Sale gross amount.' }
    return @{ Gross = $gross; Net = $net }
}

function Build-BillSundriesXml {
    param($billSundries, [decimal]$PercentBaseAmount = 0)

    if (-not $billSundries -or $billSundries.Count -eq 0) {
        return ""
    }

    $xml = "<BillSundries>"
    foreach ($bs in $billSundries) {
        $xml += "<BSDetail>"
        $xml += "<SrNo>$($bs.srNo)</SrNo>"
        $xml += "<BSName>$([System.Security.SecurityElement]::Escape($bs.name))</BSName>"
        $xml += "<Amt>$($bs.amount)</Amt>"
        if ($bs.percentVal) {
            $xml += "<PercentVal>$($bs.percentVal)</PercentVal>"
            if ($PercentBaseAmount -gt 0) {
                $baseText = $PercentBaseAmount.ToString('0.00', [System.Globalization.CultureInfo]::InvariantCulture)
                $xml += "<PercentOperatedOn>$baseText</PercentOperatedOn>"
            }
        }
        $xml += "</BSDetail>"
    }
    $xml += "</BillSundries>"

    return $xml
}

function Build-AccEntriesXml {
    param($items, [string]$PartyName, [double]$TotalAmt,[int]$VchType, $Settlements, $C74GiftContext = $null, $C86LcContext = $null, $C143Context = $null)

    $salesAcc = "Sales"
    $purcAcc = "Purchase"
    
    foreach ($item in $items) {
        if ($item.salesAccount -and $item.salesAccount -ne "") {
            $salesAcc = $item.salesAccount
        }
        if ($item.purchaseAccount -and $item.purchaseAccount -ne "") {
            $purcAcc = $item.purchaseAccount
        }
    }

    # C86.11: only for the server-verified Services+LC pilot context.
    # For ordinary Sales, Returns, Discount and GIFT VOUCHER, keep old behavior.
    if ($VchType -eq 9 -and $null -ne $C86LcContext) {
        if ([int]$C86LcContext.IncomeAccountCode -ne 1088 -or
            ([string]$C86LcContext.IncomeAccount).Trim() -cne 'Service Charges Receipts') {
            throw 'C86 accounting context lacks verified native income master 1088.'
        }
        $salesAcc = 'Service Charges Receipts'
    }

    if ($VchType -eq 9 -and $null -ne $C143Context) {
        if (-not [bool]$C143Context.NativeWriteAuthorized -or
            [string]$C143Context.Profile -cne 'C143_CONSOLIDATED_SERVICE_INCOME' -or
            [int]$C143Context.IncomeAccountCode -ne 1088 -or
            ([string]$C143Context.IncomeAccount) -cne 'Service Charges Receipts' -or
            [math]::Abs([decimal]$TotalAmt-[decimal]$C143Context.Net) -gt [decimal]0.005) {
            throw 'C143 account context or total is invalid.'
        }
        $salesAcc='Service Charges Receipts'
    }

    $cashAmt = 0; $cardAmt = 0; $giftAmt = 0
    $cashAcc = "Cash"; $cardAcc = ""; $giftAcc = ""
    
    if ($null -ne $Settlements) {
        if ($Data.settlements.cash -and $Data.settlements.cash.amount) {
            $cashAmt = [double]$Data.settlements.cash.amount
            if ($Data.settlements.cash.account) { $cashAcc = $Data.settlements.cash.account }
        }
        if ($Data.settlements.card -and $Data.settlements.card.amount) {
            $cardAmt = [double]$Data.settlements.card.amount
            if ($Data.settlements.card.account) { $cardAcc = $Data.settlements.card.account }
        }
        if ($Data.settlements.gift -and $Data.settlements.gift.amount) {
            $giftAmt = [double]$Data.settlements.gift.amount
            if ($Data.settlements.gift.account) { $giftAcc = $Data.settlements.gift.account }
        }
    }

    $totalSettled = $cashAmt + $cardAmt + $giftAmt
    $partyBalance = $TotalAmt - $totalSettled
    if ($VchType -eq 9 -and $null -ne $C74GiftContext) {
        if ($totalSettled -ne 0) { throw 'C74 does not support settled Sales.' }
        $partyBalance = [double]$C74GiftContext.Gross
    }

    $xml = "<AccEntries>"
    
    if ($VchType -eq 9 -or $VchType -eq 3) {
        
                        # 1. Dynamic assignments to handle Dr/Cr directions cleanly
            if ($VchType -eq 9) {
                # Sale Invoice: Party Dr (1, Negative), Sales Cr (2, Positive)
                $partyAmtType = 1; $partyAmt = -$partyBalance
                $saleAmtType  = 2; $saleAmt  = $TotalAmt
            } else {
                # Sale Return: Party Cr (2, Positive), Sales Dr (1, Negative)
                $partyAmtType = 2; $partyAmt = $partyBalance
                $saleAmtType  = 1; $saleAmt  = -$TotalAmt
            }
        
           # 2. Customer Party AccDetail (updated to use $partyAmtType)
            if ([Math]::Round($partyBalance, 2) -gt 0 -or $totalSettled -eq 0) {
                $xml += "<AccDetail>"
                $xml += "<AccountName>$([System.Security.SecurityElement]::Escape($PartyName))</AccountName>"
                $xml += "<AmountType>$partyAmtType</AmountType>"
                $xml += "<AmtMainCur>$($partyAmt.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur>"
                $xml += "</AccDetail>"
            }
        
                $xml += "<AccDetail>"
                $xml += "<AccountName>$([System.Security.SecurityElement]::Escape($salesAcc))</AccountName>"
                $xml += "<AmountType>$saleAmtType</AmountType>"
                $xml += "<AmtMainCur>$($saleAmt.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur>"
                $xml += "</AccDetail>"

        if ($VchType -eq 9 -and $null -ne $C74GiftContext) {
            # Native Tran2 RecType=1: party=-gross, Sales=+net, gift expenses=+gift.
            $c74Amt=([decimal]$C74GiftContext.Gift).ToString('0.00',[System.Globalization.CultureInfo]::InvariantCulture)
            $c74Account=[System.Security.SecurityElement]::Escape([string]$C74GiftContext.ExpenseAccount)
            $xml += "<AccDetail><AccountName>$c74Account</AccountName><AmountType>2</AmountType><AmtMainCur>$c74Amt</AmtMainCur></AccDetail>"
        }

        if ($cashAmt -gt 0 -and $cashAcc) {
            $cAmt = -$cashAmt
            $xml += "<AccDetail><AccountName>$([System.Security.SecurityElement]::Escape($cashAcc))</AccountName><AmountType>1</AmountType><AmtMainCur>$($cAmt.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur></AccDetail>"
        }
        if ($cardAmt -gt 0 -and $cardAcc) {
            $cAmt = -$cardAmt
            $xml += "<AccDetail><AccountName>$([System.Security.SecurityElement]::Escape($cardAcc))</AccountName><AmountType>1</AmountType><AmtMainCur>$($cAmt.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur></AccDetail>"
        }
        if ($giftAmt -gt 0 -and $giftAcc) {
            $cAmt = -$giftAmt
            $xml += "<AccDetail><AccountName>$([System.Security.SecurityElement]::Escape($giftAcc))</AccountName><AmountType>1</AmountType><AmtMainCur>$($cAmt.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur></AccDetail>"
        }
    } elseif ($VchType -eq 2 -or $VchType -eq 10) {

            # 1. Dynamic assignments to handle Dr/Cr directions cleanly
    if ($VchType -eq 2) {
        # Purchase: Party Cr (2, Positive), Purchase Dr (1, Negative)
        $partyAmtType = 2; $partyAmtVal = $TotalAmt
        $purcAmtType  = 1; $purcAmtVal  = -$TotalAmt
    } else {
        # Purchase Return: Party Dr (1, Negative), Purchase Cr (2, Positive)
        $partyAmtType = 1; $partyAmtVal = -$TotalAmt
        $purcAmtType  = 2; $purcAmtVal  = $TotalAmt
    }
    
        $negAmt = -$TotalAmt
        
        # 2. Supplier Party AccDetail
        $xml += "<AccDetail>"
        $xml += "<AccountName>$([System.Security.SecurityElement]::Escape($PartyName))</AccountName>"
        $xml += "<AmountType>$partyAmtType</AmountType>"
        $xml += "<AmtMainCur>$($partyAmtVal.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur>"
        $xml += "</AccDetail>"
        
        # 3. Purchase Account AccDetail
        $xml += "<AccDetail>"
        $xml += "<AccountName>$([System.Security.SecurityElement]::Escape($purcAcc))</AccountName>"
        $xml += "<AmountType>$purcAmtType</AmountType>"
        $xml += "<AmtMainCur>$($purcAmtVal.ToString('0.##',[System.Globalization.CultureInfo]::InvariantCulture))</AmtMainCur>"
        $xml += "</AccDetail>"
    }
    
    $xml += "</AccEntries>"
    return $xml
}

function Build-PendingBillDetailsXml {
    param($refEntries, [string]$PartyName, [string]$VchDate, [int]$VchType,[string]$VchNo)

    if ($null -eq $refEntries) { return "" }
    $refs = @($refEntries)
    if ($refs.Count -eq 0) { return "" }

    $xml = "<BillDetail>"
    $xml += "<MasterName1>$([System.Security.SecurityElement]::Escape($PartyName))</MasterName1>"

    foreach ($ref in $refs) {
        $rNo = if ($ref.refNo -eq "AUTO" -or [string]::IsNullOrWhiteSpace($ref.refNo)) { $VchNo } else { $ref.refNo }
        $dueDate = if ($ref.dueDate) { $ref.dueDate } else { $VchDate }
        
        $val = [double]$ref.amount
        if ($VchType -eq 9 -or $VchType -eq 10) {
            $val = -($val)
        }
        $valStr = $val.ToString("0.00",[System.Globalization.CultureInfo]::InvariantCulture)

        $xml += "<BillRefs>"
        $xml += "<Method>$($ref.refType)</Method>"
        $xml += "<SrNo>$($ref.srNo)</SrNo>"
        $xml += "<RefNo>$([System.Security.SecurityElement]::Escape($rNo))</RefNo>"
        $xml += "<Date>$VchDate</Date>"
        $dueDate = if ($ref.dueDate) { $ref.dueDate } else { $VchDate }
        $xml += "<DueDate>$dueDate</DueDate>"
        $xml += "<Value1>$valStr</Value1>"
        $xml += "<VchType>$VchType</VchType>"
        $xml += "<MfgDate>$VchDate</MfgDate>"
        $xml += "</BillRefs>"
    }

    $xml += "</BillDetail>"
    return $xml
}

function Build-PendingOrdersXml {
    param($items, [string]$PartyName, $linkedOrder, [int]$VchType, [string]$VchDate = "")

    if (-not $linkedOrder -or -not $linkedOrder.vchNo) {
        return ""
    }

    $xml = "<PendingOrders>"
    foreach ($item in $items) {
        $qty = [double]$item.qty
        $altQty = if ($item.altQty) { [double]$item.altQty } else { $qty }
        $price = if ($item.price) { [double]$item.price } else { 0 }
        $altPrice = if ($item.altPrice) { [double]$item.altPrice } else { $price }
        
        $qtyStr = (-$qty).ToString("0.000",[System.Globalization.CultureInfo]::InvariantCulture)
        $altQtyStr = (-$altQty).ToString("0.000",[System.Globalization.CultureInfo]::InvariantCulture)

        $xml += "<OrderDetail>"
        $xml += "<MasterName1>$([System.Security.SecurityElement]::Escape($item.itemName))</MasterName1>"
        $xml += "<MasterName2>$([System.Security.SecurityElement]::Escape($PartyName))</MasterName2>"
        $xml += "<OrderRefs>"
        $xml += "<Method>2</Method>"
        $xml += "<SrNo>1</SrNo>"
        $xml += "<RefNo>$([System.Security.SecurityElement]::Escape($linkedOrder.vchNo))</RefNo>"
        $xml += "<Date>$($linkedOrder.date)</Date>"
        $dueDate = if ($linkedOrder.date) { $linkedOrder.date } else { $VchDate }
        $xml += "<DueDate>$dueDate</DueDate>"
        $xml += "<Value1>$qtyStr</Value1>"
        $xml += "<Value2>$altQtyStr</Value2>"
        $xml += "<MainTranPrice>$price</MainTranPrice>"
        $xml += "<VchType>$VchType</VchType>"
        $xml += "<ItemSrNo>$($item.srNo)</ItemSrNo>"
        $xml += "<AltTranPrice>$altPrice</AltTranPrice>"
        $xml += "<MfgDate>$($linkedOrder.date)</MfgDate>"
        $xml += "</OrderRefs>"
        $xml += "</OrderDetail>"
    }
    
    $xml += "</PendingOrders>"
    return $xml
}

function Build-PendingChallansXml {
    param($items, [string]$PartyName, $linkedChallans, [int]$VchType, [string]$VchNo, [string]$VchDate, $fi)

    if ($VchType -eq 11 -or $VchType -eq 4) {
        $xml = "<PendingChallans>"
        foreach ($item in $items) {
            $qty        = [double]$item.qty
            $conFactor  = if ($item.altQtyConFactor -and [double]$item.altQtyConFactor -ne 0) { [double]$item.altQtyConFactor } else { 1 }
            $altQty     = if ($item.altQty -and [double]$item.altQty -ne 0) { [double]$item.altQty } else { [Math]::Round($qty * $conFactor, 3) }
            $price      = [double]$item.price
            $altPrice   = if ($altQty -ne 0) { [Math]::Round(($price * $qty) / $altQty, 4) } else { $price }

            $qtyStr     = (-$qty).ToString("0.000", [System.Globalization.CultureInfo]::InvariantCulture)
            $altQtyStr  = (-$altQty).ToString("0.000", [System.Globalization.CultureInfo]::InvariantCulture)
            $paddedVchNo = Pad-VchNo $VchNo

            $xml += "<ChallanDetail>"
            $xml += "<MasterName1>$([System.Security.SecurityElement]::Escape($item.itemName))</MasterName1>"
            $xml += "<MasterName2>$([System.Security.SecurityElement]::Escape($PartyName))</MasterName2>"
            $xml += "<ChallanRefs>"
            $xml += "<Method>1</Method>"
            $xml += "<SrNo>1</SrNo>"
            $xml += "<RefNo>$([System.Security.SecurityElement]::Escape($paddedVchNo))</RefNo>"
            $xml += "<Date>$VchDate</Date>"
            $xml += "<DueDate>$VchDate</DueDate>"
            $xml += "<Value1>$qtyStr</Value1>"
            $xml += "<Value2>$altQtyStr</Value2>"
            $xml += "<MainTranPrice>$price</MainTranPrice>"
            $xml += "<VchType>$VchType</VchType>"
            $xml += "<ItemSrNo>$($item.srNo)</ItemSrNo>"
            $xml += "<AltTranPrice>$altPrice</AltTranPrice>"
            $xml += "<MfgDate>$VchDate</MfgDate>"
            $xml += "</ChallanRefs>"
            $xml += "</ChallanDetail>"
        }
        $xml += "</PendingChallans>"
        return $xml
    }

    if (($VchType -eq 9 -or $VchType -eq 2) -and $linkedChallans -and @($linkedChallans).Count -gt 0 -and $null -ne $fi) {
        $xml = "<PendingChallans>"
        
        $partyCode = ""
        $safeParty = $PartyName -replace "'", "''"
        $mRst = $fi.GetRecordset("SELECT Code FROM Master1 WHERE Name = '$safeParty'")
        if ($mRst -and -not $mRst.EOF) {
            $partyCode = $mRst.Fields.Item("Code").Value.ToString()
        }
        if ($mRst) { try { $mRst.Close() } catch {} }

        $masterMap = @{}
        $itemQryRst = $fi.GetRecordset("SELECT Code, Name FROM Master1 WHERE MasterType = 6")
        if ($itemQryRst -and -not $itemQryRst.EOF) {
            while (-not $itemQryRst.EOF) {
                $masterMap[$itemQryRst.Fields.Item("Code").Value.ToString()] = $itemQryRst.Fields.Item("Name").Value.ToString()
                $itemQryRst.MoveNext()
            }
            $itemQryRst.Close()
        }

        $dbType = 0
        if ($script:ActiveConnection -ne $null) {
            $instance = Get-InstanceConfig -InstanceId $script:ActiveInstanceId
            if ($null -ne $instance -and $null -ne $instance.dbType) {
                $dbType = [int]$instance.dbType
            }
        }
        $wildcard = if ($dbType -eq 1) { "%" } else { "*" }

        foreach ($item in $items) {
            $qty      = [double]$item.qty
            $altQty   = if ($item.altQty  -and [double]$item.altQty  -ne 0) { [double]$item.altQty  } else { $qty }
            $altPrice = if ($item.altPrice -and [double]$item.altPrice -ne 0) { [double]$item.altPrice } else { [double]$item.price }
            $itemSrNo = [int]$item.srNo
            
            foreach ($lc in $linkedChallans) {
                $paddedRefNo = Pad-VchNo $lc.vchNo
                
                $resolvedRefCode  = ""
                $resolvedItemCode = ""
                if ($partyCode -ne "") {
                    $safeNo = $lc.vchNo.Trim() -replace "'", "''"
                    $targetRecType = if ($VchType -eq 9) { 3 } else { 4 }
                    
                    $refQry = "SELECT RefCode, MasterCode1 FROM Tran3 WHERE Method=1 AND RecType=$targetRecType AND MasterCode2=$partyCode AND [No] LIKE '$wildcard$safeNo$wildcard' AND ItemSrNo=$itemSrNo"
                    $refRst = $fi.GetRecordset($refQry)
                    if ($refRst -and -not $refRst.EOF) {
                        $resolvedRefCode  = $refRst.Fields.Item("RefCode").Value.ToString()
                        $resolvedItemCode = $refRst.Fields.Item("MasterCode1").Value.ToString()
                    }
                    if ($refRst) { try { $refRst.Close() } catch {} }
                }

                if ($resolvedItemCode -eq "") {
                    $safeItem = $item.itemName -replace "'", "''"
                    $iRst = $fi.GetRecordset("SELECT Code FROM Master1 WHERE Name = '$safeItem'")
                    if ($iRst -and -not $iRst.EOF) {
                        $resolvedItemCode = $iRst.Fields.Item("Code").Value.ToString()
                    }
                    if ($iRst) { try { $iRst.Close() } catch {} }
                }

                $resolvedItemName = if ($null -ne $masterMap -and $masterMap.ContainsKey($resolvedItemCode)) { $masterMap[$resolvedItemCode] } else { $item.itemName }

                $xml += "<ChallanDetail>"
                $xml += "<MasterName1>$([System.Security.SecurityElement]::Escape($resolvedItemName))</MasterName1>"
                $xml += "<MasterName2>$([System.Security.SecurityElement]::Escape($PartyName))</MasterName2>"
                if ($resolvedItemCode -ne "") { $xml += "<tmpMasterCode1>$resolvedItemCode</tmpMasterCode1>" }
                if ($partyCode -ne "")        { $xml += "<tmpMasterCode2>$partyCode</tmpMasterCode2>" }
                
                $xml += "<ChallanRefs>"
                $xml += "<Method>2</Method>"
                $xml += "<SrNo>1</SrNo>"
                $xml += "<RefNo>$([System.Security.SecurityElement]::Escape($paddedRefNo))</RefNo>"
                $xml += "<Date>$VchDate</Date>"
                $dueDate = if ($lc.date) { $lc.date } else { $VchDate }
                $xml += "<DueDate>$dueDate</DueDate>"
                $xml += "<Value1>$qty</Value1>"
                $xml += "<Value2>$altQty</Value2>"
                $xml += "<MainTranPrice>$([double]$item.price)</MainTranPrice>"
                $xml += "<VchType>$VchType</VchType>"
                $xml += "<ItemSrNo>$itemSrNo</ItemSrNo>"
                $xml += "<AltTranPrice>$altPrice</AltTranPrice>"
                $xml += "<MfgDate>$VchDate</MfgDate>"
                
                if ($resolvedRefCode -ne "") {
                    $xml += "<tmpRefCode>$resolvedRefCode</tmpRefCode>"
                    $xml += "<tmpRecType>$targetRecType</tmpRecType>"
                    if ($resolvedItemCode -ne "") { $xml += "<tmpMasterCode1>$resolvedItemCode</tmpMasterCode1>" }
                    if ($partyCode -ne "")        { $xml += "<tmpMasterCode2>$partyCode</tmpMasterCode2>" }
                    $xml += "<TranType>6</TranType>"
                }
                
                $xml += "</ChallanRefs>"
                $xml += "</ChallanDetail>"
            }
        }
        $xml += "</PendingChallans>"
        return $xml
    }
    return ""
}



# C108: Single pre-COM Bill Sundry decision for both LIVE and LOCAL Sales.
# Transitional safety integration: REUSES existing C74, C86 and discount-only
# guards. It does NOT implement the unverified universal posting engine.
# Safe to call before any LOCAL number is selected or POSTING_TO_BUSY is set.

# ================================================================
# C143 - EXACT-SHAPE CONSOLIDATED ADDITIVE SALE TEST-CLONE PROFILE
# No General Sales authorization. Production Comp0005 is EXCLUDED.
# All changes are source-only until separately deployed and tested.
# ================================================================
function Get-C143TargetShape {
    param($Data)
    if ($null -eq $Data) { return '' }
    $rows=@($Data.billSundries | Where-Object { $null -ne $_ })
    if ($rows.Count -ne 3) { return '' }
    $names=@($rows | ForEach-Object { ([string]$_.name).Trim().ToUpperInvariant() } | Sort-Object)
    $key=$names -join '|'
    if ($key -ceq 'OTHER CLEARING CHARGES|PAL|SLSI CHARGES') { return 'LOCAL_OTHER_PAL_SLSI' }
    if ($key -ceq 'LC CHARGERS|OTHER CLEARING CHARGES|PAL') { return 'LIVE_LC_OTHER_PAL' }
    return ''
}
function ConvertTo-C143Money {
    param($Value,[string]$Field)
    $raw=([string]$Value).Trim()
    if ($raw -cnotmatch '\A(?:0|[1-9][0-9]*)(?:\.[0-9]{1,2})?\z') {
        throw ('C143 invalid canonical decimal for '+$Field)
    }
    return [decimal]::Parse($raw,[System.Globalization.NumberStyles]::AllowDecimalPoint,
        [System.Globalization.CultureInfo]::InvariantCulture)
}
function New-C143SalePlanFromTrustedMasters {
    param($Data,$MasterByCode)
    $shape=Get-C143TargetShape -Data $Data
    if ([string]::IsNullOrWhiteSpace($shape)) { throw 'C143 unsupported sundry combination.' }
    if ([int]$Data.vchType -ne 9 -or ([string]$Data.saleType).Trim() -cne 'Services' -or
        ([string]$Data.vchSeries).Trim() -cne 'TAX_OTHERS' -or
        ([string]$Data.party).Trim() -cne '12 ZONE (PVT) LTD') {
        throw 'C143 voucher type, series, sale type or customer differs from the exact test fixture.'
    }
    if ($null -ne $Data.settlements -or $Data.linkedOrder -or
        @($Data.linkedChallans | Where-Object { $null -ne $_ }).Count -gt 0) {
        throw 'C143 forbids settlements, linked orders and challans.'
    }
    $items=@($Data.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
    if ($items.Count -ne 1) { throw 'C143 requires exactly one native item.' }
    $item=$items[0]
    if ([int]$item.itemCode -ne 1178 -or ([string]$item.itemName).Trim() -cne '30/70 GREEN 2L' -or
        [bool]$item.enteredInAltUnit -or [decimal]$item.discVal -ne 0 -or
        [decimal]$item.qty -ne 1) { throw 'C143 item/quantity/discount mismatch.' }
    $incomeField=([string]$item.salesAccount).Trim()
    if ($incomeField.Length -gt 0 -and $incomeField -cne 'Sales' -and
        $incomeField -cne 'Service Charges Receipts') {
        throw 'C143 unexpected client income-account field.'
    }
    $gross=ConvertTo-C143Money -Value $item.amount -Field 'item.amount'
    if ($gross -ne [decimal]3419.49) { throw 'C143 gross amount differs from the exact approved test fixture.' }
    $expectedCodes=@{'LC CHARGERS'=1630;'OTHER CLEARING CHARGES'=1632;'PAL'=1624;'SLSI CHARGES'=1637}
    $expectedAmounts=@{'LC CHARGERS'=[decimal]10;'OTHER CLEARING CHARGES'=[decimal]123;
        'PAL'=[decimal]10;'SLSI CHARGES'=[decimal]78}
    $used=@{}; $seq=@{}; $sundries=@(); [decimal]$charges=0
    foreach($row in @($Data.billSundries)) {
        $name=([string]$row.name).Trim(); $key=$name.ToUpperInvariant(); $code=[int]$expectedCodes[$key]
        if ($code -le 0 -or $used.ContainsKey($code)) { throw 'C143 unknown or duplicate sundry.' }
        $n=[int]$row.srNo
        if ($n -lt 1 -or $n -gt 3 -or $seq.ContainsKey($n)) { throw 'C143 invalid/duplicate sundry row number.' }
        if ($null -ne $row.percentVal -and [decimal]$row.percentVal -ne 0) { throw 'C143 percentages not authorized.' }
        $amount=ConvertTo-C143Money -Value $row.amount -Field $name
        if ($amount -ne $expectedAmounts[$key]) { throw 'C143 sundry amount differs from exact fixture.' }
        $master=$MasterByCode[$code]
        if ($null -eq $master -or [int]$master.Code -ne $code -or
            ([string]$master.Name).Trim() -cne $name -or
            [int]$master.I1 -ne 1 -or [int]$master.I2 -ne 0 -or [int]$master.I3 -ne 2 -or
            [int]$master.I5 -ne 0 -or [int]$master.I7 -ne 1 -or
            [bool]$master.B1 -or -not [bool]$master.B2 -or [bool]$master.B7 -or
            [int]$master.CM1 -ne 0 -or [int]$master.CM2 -ne 0 -or [int]$master.CM3 -ne 0 -or
            [bool]$master.BlockedMaster -or [bool]$master.DeactiveMaster) {
            throw ('C143 native fiscal Bill Sundry master differs: '+$name)
        }
        $used[$code]=$true; $seq[$n]=$true; $charges += $amount
        $sundries+=@{SrNo=$n;Name=$name;Code=$code;Amount=$amount}
    }
    if ($shape -ceq 'LOCAL_OTHER_PAL_SLSI' -and $charges -ne [decimal]211) { throw 'C143 LOCAL charges mismatch.' }
    if ($shape -ceq 'LIVE_LC_OTHER_PAL' -and $charges -ne [decimal]143) { throw 'C143 LIVE charges mismatch.' }
    $required=@{1088='Service Charges Receipts';1178='30/70 GREEN 2L';4212='12 ZONE (PVT) LTD'}
    foreach($code in @($required.Keys)) {
        $m=$MasterByCode[$code]
        if ($null -eq $m -or ([string]$m.Name).Trim() -cne [string]$required[$code] -or
            [bool]$m.BlockedMaster -or [bool]$m.DeactiveMaster) {
            throw ('C143 required fiscal master invalid: '+$code)
        }
    }
    $total=[decimal]::Round($gross+$charges,2,[System.MidpointRounding]::AwayFromZero)
    $refs=@($Data.refEntries | Where-Object { $null -ne $_ })
    if ($refs.Count -gt 1) { throw 'C143 only permits one New Reference.' }
    if ($refs.Count -eq 1) {
        if ([int]$refs[0].refType -ne 1 -or
            (ConvertTo-C143Money -Value $refs[0].amount -Field 'refEntries.amount') -ne $total) {
            throw 'C143 reference must be one New Reference for the exact total.'
        }
    }
    return @{
        Profile='C143_CONSOLIDATED_SERVICE_INCOME'; Shape=$shape; Gross=$gross;
        ChargeTotal=$charges; Net=$total; IncomeAccountCode=1088;
        IncomeAccount='Service Charges Receipts'; CustomerCode=4212;
        ItemCode=1178; ReferenceAmount=$total;
        Sundries=@($sundries | Sort-Object SrNo);
        # Pure plan creation is NOT permission for a native write.
        NativeWriteAuthorized=$false
    }
}
# C145: The operator has explicitly identified instance_2/Comp0005 as a TEST
# company. This pilot is enabled only for that EXACT SQL fiscal database,
# ONLY for the two C143 fixtures, with a user-entered narration marker.
# No other voucher acquires new posting permissions.
function Get-C143TestCloneContext {
    param($Data,[string]$InstanceId,[string]$CompanyCode)
    $shape=Get-C143TargetShape -Data $Data
    if (-not $shape) { return $null }
    Write-Host ("  [C148-C145-CHECK] pid={0} startupGate={1} runtimeGate={2}" -f `
        $PID, (Test-C148C145StartupGate),
        ([string]$env:BUSYCLOUD_C145_COMP0005_TEST_GATE -ceq '1')) -ForegroundColor DarkCyan
    if (-not (Test-C148C145StartupGate)) {
        throw 'C145 three-sundry test pilot is DISABLED. No native save attempted.'
    }
    if ($InstanceId -cne 'instance_2' -or $CompanyCode -cne 'Comp0005') {
        throw 'C145 permits only the explicitly authorized test scope instance_2 / Comp0005.'
    }
    # An old browser draft or accidental click must not silently become a
    # newly authorized test voucher. User must enter this exact narration.
    if (([string]$Data.narration).Trim() -cne 'C145-BILL-SUNDRY-TEST') {
        throw 'C145 test narration must be C145-BILL-SUNDRY-TEST. No native save attempted.'
    }
    if (-not (Get-Command Get-BusyCloudFastConfigDbContext -ErrorAction SilentlyContinue)) {
        throw 'C145 trusted fiscal SQL resolver is unavailable.'
    }
    $ctx=$null; $conn=$null; $cmd=$null; $reader=$null
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or [int]$ctx.dbType -ne 1 -or
            ([string]$ctx.database) -cne 'BusyComp0005_db12026') {
            throw 'C145 target fiscal database does not match BusyComp0005_db12026.'
        }
        $conn=$ctx.connection
        if ($null -eq $conn -or $conn.State -ne [System.Data.ConnectionState]::Open -or
            ([string]$conn.Database) -cne 'BusyComp0005_db12026') {
            throw 'C145 trusted SQL connection is not the verified test database.'
        }
        $cmd=$conn.CreateCommand(); $cmd.CommandTimeout=10
        $cmd.CommandText=@'
SELECT Code,Name,I1,I2,I3,I5,I7,B1,B2,B7,CM1,CM2,CM3,BlockedMaster,DeactiveMaster
FROM dbo.Master1 WHERE Code IN (1088,1178,4212,1630,1632,1624,1637)
'@
        $reader=$cmd.ExecuteReader(); $masters=@{}
        while ($reader.Read()) {
            $code=[int]$reader['Code']
            if ($masters.ContainsKey($code)) { throw 'C145 duplicate fiscal master code.' }
            $masters[$code]=[pscustomobject]@{
                Code=$code;Name=[string]$reader['Name'];
                I1=[int]$reader['I1'];I2=[int]$reader['I2'];I3=[int]$reader['I3'];
                I5=[int]$reader['I5'];I7=[int]$reader['I7'];
                B1=[bool]$reader['B1'];B2=[bool]$reader['B2'];B7=[bool]$reader['B7'];
                CM1=[int]$reader['CM1'];CM2=[int]$reader['CM2'];CM3=[int]$reader['CM3'];
                BlockedMaster=[bool]$reader['BlockedMaster'];
                DeactiveMaster=[bool]$reader['DeactiveMaster']
            }
        }
        if ($masters.Count -ne 7) { throw 'C145 missing required fiscal master records.' }
        $plan=New-C143SalePlanFromTrustedMasters -Data $Data -MasterByCode $masters
        $plan.NativeWriteAuthorized=$true
        $plan.VerifiedDatabase='BusyComp0005_db12026'
        $plan.VerifiedCompany='Comp0005'
        return $plan
    }
    finally {
        if ($reader){$reader.Close();$reader.Dispose()}
        if ($cmd){$cmd.Dispose()}
        if ($conn){$conn.Dispose()}
    }
}
function Build-C143BillSundriesXml {
    param($C143Context)
    if ($null -eq $C143Context -or -not [bool]$C143Context.NativeWriteAuthorized -or
        [string]$C143Context.Profile -cne 'C143_CONSOLIDATED_SERVICE_INCOME') {
        throw 'C143 valid server-owned accounting context required.'
    }
    $xml='<BillSundries>'
    foreach($row in @($C143Context.Sundries)) {
        $n=[int]$row.SrNo
        $name=[System.Security.SecurityElement]::Escape([string]$row.Name)
        $amount=([decimal]$row.Amount).ToString('0.00',[System.Globalization.CultureInfo]::InvariantCulture)
        $xml += "<BSDetail><SrNo>$n</SrNo><BSName>$name</BSName><Amt>$amount</Amt></BSDetail>"
    }
    return ($xml+'</BillSundries>')
}

#requires -Version 5.1
# C151R: fixes row serial validation by set membership; NO native writes enabled.
# C151: Generalized flat-additive Sales accounting PLANNER, not a writer.
# Source-only. Never save a voucher or mark an offline transaction SYNCED.
# Supported PLAN scope: Services/Direct, TAX_OTHERS, no discounts,
# percentages, settlement, linked documents or alternative units.
# Four explicitly enumerated sundry master codes only. Every plan remains
# NativeWriteAuthorized=$false regardless of tests or the environment.

function ConvertTo-C151UnsignedDecimal {
    param($Value,[string]$Field,[int]$Scale=2)
    if ($null -eq $Value) { throw ('C151 missing value: '+$Field) }
    if ($Value -is [string]) { $raw=$Value.Trim() }
    elseif ($Value -is [decimal] -or $Value -is [double] -or
            $Value -is [single] -or $Value -is [int] -or $Value -is [long]) {
        $raw=[System.Convert]::ToString($Value,[System.Globalization.CultureInfo]::InvariantCulture)
    } else { throw ('C151 invalid numeric type: '+$Field) }
    if ($Scale -lt 0 -or $Scale -gt 4) { throw 'C151 invalid internal decimal scale.' }
    $digits='[0-9]{1,'+$Scale+'}'
    $pattern=if($Scale -eq 0){'\A(?:0|[1-9][0-9]*)\z'}else{'\A(?:0|[1-9][0-9]*)(?:\.'+$digits+')?\z'}
    if($raw -cnotmatch $pattern) { throw ('C151 noncanonical positive decimal: '+$Field) }
    $number=[decimal]::Parse($raw,[System.Globalization.NumberStyles]::AllowDecimalPoint,
        [System.Globalization.CultureInfo]::InvariantCulture)
    if($number -gt [decimal]1000000000) { throw ('C151 value exceeds review limit: '+$Field) }
    return $number
}
function Test-C151ActiveMaster {
    param($Master,[int]$Code,[string]$Name)
    if($null -eq $Master -or [int]$Master.Code -ne $Code -or
        -not ([string]$Master.Name).Trim().Equals($Name,[System.StringComparison]::OrdinalIgnoreCase) -or
        [bool]$Master.BlockedMaster -or [bool]$Master.DeactiveMaster){
        throw ('C151 fiscal master absent, ambiguous or disabled: '+$Name)
    }
}
function Test-C151AdditiveMasterProfile {
    param($Master,[int]$Code,[string]$Name)
    Test-C151ActiveMaster -Master $Master -Code $Code -Name $Name
    if([int]$Master.I1 -ne 1 -or [int]$Master.I2 -ne 0 -or
       [int]$Master.I3 -ne 2 -or [int]$Master.I5 -ne 0 -or
       [int]$Master.I7 -ne 1 -or [bool]$Master.B1 -or
       -not [bool]$Master.B2 -or [bool]$Master.B7 -or
       [int]$Master.CM1 -ne 0 -or [int]$Master.CM2 -ne 0 -or [int]$Master.CM3 -ne 0){
       throw ('C151 sundry fiscal settings differ from C142/C127 profile: '+$Name)
    }
}
function New-C151TrustedCatalogFromSnapshot {
    param($MasterRows,[int]$PartyCode=4212,[int]$IncomeCode=1088)
    $byCode=@{}
    foreach($m in $MasterRows){
        if($null -eq $m){continue}
        $code=[int]$m.Code
        if($code -le 0 -or $byCode.ContainsKey($code)){
            throw 'C151 duplicate or invalid fiscal master code.'
        }
        $byCode[$code]=$m
    }
    if($byCode.Count -lt 7){throw 'C151 incomplete fiscal master snapshot.'}
    if(-not $byCode.ContainsKey($PartyCode) -or -not $byCode.ContainsKey($IncomeCode)){
        throw 'C151 party or income master missing.'
    }
    return @{MasterByCode=$byCode;PartyCode=$PartyCode;IncomeCode=$IncomeCode;
        SnapshotKind='SUPPLIED_FOR_PREVIEW_ONLY';NativeWriteAuthorized=$false}
}
function Get-C151TrustedCatalogFromFiscalSql {
    param([string]$InstanceId,[string]$CompanyCode,[string]$PartyName,$ItemCodes)
    # This method SELECTs from the active fiscal database; it cannot post.
    # Scope currently limited to the already verified Comp0005 test company.
    if($InstanceId -cne 'instance_2' -or $CompanyCode -cne 'Comp0005'){
        throw 'C151 fiscal catalog query is restricted to test instance_2/Comp0005.'
    }
    if(-not (Get-Command Get-BusyCloudFastConfigDbContext -ErrorAction SilentlyContinue)){
        throw 'C151 trusted fiscal resolver unavailable.'
    }
    if([string]::IsNullOrWhiteSpace($PartyName)) {throw 'C151 party name required.'}
    $codes=@(1088,1630,1632,1624,1637)
    foreach($id in $ItemCodes){
        $code=[int]$id
        if($code -le 0){throw 'C151 invalid item code.'}
        $codes+= $code
    }
    $codes=@($codes | Sort-Object -Unique)
    # Codes are strictly typed integers before being inserted into the IN list.
    $sqlCodes=($codes | ForEach-Object { [string][int]$_ }) -join ','
    $ctx=$null; $conn=$null; $cmd=$null; $reader=$null
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($null -eq $ctx -or [int]$ctx.dbType -ne 1 -or
           ([string]$ctx.database) -cne 'BusyComp0005_db12026'){
            throw 'C151 wrong fiscal database.'
        }
        $conn=$ctx.connection
        if($null -eq $conn -or $conn.State -ne [System.Data.ConnectionState]::Open -or
           ([string]$conn.Database) -cne 'BusyComp0005_db12026'){
            throw 'C151 fiscal SQL connection mismatch.'
        }
        $cmd=$conn.CreateCommand(); $cmd.CommandTimeout=10
        $cmd.CommandText='SELECT Code,Name,MasterType,I1,I2,I3,I5,I7,B1,B2,B7,CM1,CM2,CM3,BlockedMaster,DeactiveMaster FROM dbo.Master1 WHERE Code IN ('+$sqlCodes+') OR Name=@PartyName'
        [void]$cmd.Parameters.Add('@PartyName',[System.Data.SqlDbType]::NVarChar,255)
        $cmd.Parameters['@PartyName'].Value=$PartyName.Trim()
        $reader=$cmd.ExecuteReader()
        $masters=@(); $partyCodes=@()
        while($reader.Read()) {
            $code=[int]$reader['Code']; $name=([string]$reader['Name']).Trim()
            if($name.Equals($PartyName.Trim(),[System.StringComparison]::OrdinalIgnoreCase)){$partyCodes+= $code}
            $masters+= [pscustomobject]@{
                Code=$code;Name=$name;MasterType=[int]$reader['MasterType'];I1=[int]$reader['I1'];I2=[int]$reader['I2'];
                I3=[int]$reader['I3'];I5=[int]$reader['I5'];I7=[int]$reader['I7'];
                B1=[bool]$reader['B1'];B2=[bool]$reader['B2'];B7=[bool]$reader['B7'];
                CM1=[int]$reader['CM1'];CM2=[int]$reader['CM2'];CM3=[int]$reader['CM3'];
                BlockedMaster=[bool]$reader['BlockedMaster'];DeactiveMaster=[bool]$reader['DeactiveMaster']
            }
        }
        if($partyCodes.Count -ne 1){throw 'C151 party name does not uniquely resolve in fiscal Master1.'}
        $catalog=New-C151TrustedCatalogFromSnapshot -MasterRows $masters -PartyCode ([int]$partyCodes[0]) -IncomeCode 1088
        $catalog.SnapshotKind='FISCAL_SQL_READ_ONLY'
        return $catalog
    } finally {
        if($reader){$reader.Close();$reader.Dispose()}
        if($cmd){$cmd.Dispose()}
        if($conn){$conn.Dispose()}
    }
}
function New-C151GeneralizedAdditiveSalePlan {
    param($Data,$Catalog)
    if($null -eq $Data -or $null -eq $Catalog){throw 'C151 payload/catalog missing.'}
    if([int]$Data.vchType -ne 9 -or
       ([string]$Data.saleType).Trim() -cne 'Services' -or
       ([string]$Data.vchSeries).Trim() -cne 'TAX_OTHERS' -or
       ([string]$Data.type).Trim() -notin @('','Direct')){
        throw 'C151 only plans Services/Direct TAX_OTHERS Sales.'
    }
    if($null -ne $Data.settlements -or $Data.linkedOrder -or
       @($Data.linkedChallans | Where-Object {$null -ne $_}).Count -gt 0){
        throw 'C151 excludes settlements, linked orders/challans.'
    }
    $masters=$Catalog.MasterByCode
    $partyCode=[int]$Catalog.PartyCode; $incomeCode=[int]$Catalog.IncomeCode
    $partyName=([string]$Data.party).Trim()
    Test-C151ActiveMaster -Master $masters[$partyCode] -Code $partyCode -Name $partyName
    Test-C151ActiveMaster -Master $masters[$incomeCode] -Code $incomeCode -Name 'Service Charges Receipts'
    if($incomeCode -ne 1088){throw 'C151 unexpected consolidated income code.'}
    $items=@($Data.items | Where-Object {$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)})
    if($items.Count -lt 1 -or $items.Count -gt 20){throw 'C151 item count must be 1-20.'}
    $itemRows=@(); $itemSerials=@{}; [decimal]$gross=0
    foreach($it in $items){
        $sr=[int]$it.srNo; $code=[int]$it.itemCode
        if($sr -lt 1 -or $itemSerials.ContainsKey($sr)){throw 'C151 invalid or duplicate item SrNo.'}
        $itemSerials[$sr]=$true
        $name=([string]$it.itemName).Trim()
        Test-C151ActiveMaster -Master $masters[$code] -Code $code -Name $name
        if([bool]$it.enteredInAltUnit -or
           ([string]$it.salesAccount).Trim() -notin @('','Sales','Service Charges Receipts')){
            throw 'C151 alternative-unit or client income-account override not supported.'
        }
        $disc=ConvertTo-C151UnsignedDecimal -Value $it.discVal -Field 'item.discVal'
        if($disc -ne 0){throw 'C151 item discount not approved.'}
        $cf=if($null -eq $it.conFactor){[decimal]1}else{ConvertTo-C151UnsignedDecimal -Value $it.conFactor -Field 'item.conFactor' -Scale 4}
        $altCf=if($null -eq $it.altQtyConFactor){[decimal]1}else{ConvertTo-C151UnsignedDecimal -Value $it.altQtyConFactor -Field 'item.altQtyConFactor' -Scale 4}
        if($cf -ne 1 -or $altCf -ne 1){throw 'C151 requires unit conversion 1.'}
        if([string]::IsNullOrWhiteSpace([string]$it.unit)){throw 'C151 item unit is required.'}
        $qty=ConvertTo-C151UnsignedDecimal -Value $it.qty -Field 'item.qty' -Scale 4
        $unitPrice=ConvertTo-C151UnsignedDecimal -Value $it.price -Field 'item.price' -Scale 2
        $amt=ConvertTo-C151UnsignedDecimal -Value $it.amount -Field 'item.amount'
        if($qty -le 0 -or $unitPrice -le 0 -or $amt -le 0){throw 'C151 item quantity and value must be positive.'}
        $computed=[decimal]::Round($qty*$unitPrice,2,[System.MidpointRounding]::AwayFromZero)
        if($computed -ne $amt){throw 'C151 item quantity, price and amount do not reconcile.'}
        $gross+=$amt
        $itemRows+= @{SrNo=$sr;Code=$code;Name=$name;Qty=$qty;Unit=([string]$it.unit).Trim();
            Price=$unitPrice;Gross=$amt;ExpectedTran2Value1=(-$qty);ExpectedTran2Value3=(-$amt);ExpectedD5=$amt}
    }
    # Verify the serial set, independently of hashtable sorting behavior in Windows PowerShell 5.1.
    for($expected=1;$expected -le $itemRows.Count;$expected++){
        if(-not $itemSerials.ContainsKey($expected)){throw 'C151 item SrNo must be contiguous.'}
    }
    $allowed=@{'LC CHARGERS'=1630;'OTHER CLEARING CHARGES'=1632;'PAL'=1624;'SLSI CHARGES'=1637}
    $sundryRows=@($Data.billSundries | Where-Object {$null -ne $_})
    if($sundryRows.Count -lt 1 -or $sundryRows.Count -gt 4){throw 'C151 expects 1-4 flat additive sundries.'}
    $seenCodes=@{}; $seenSeq=@{}; $planRows=@(); [decimal]$charges=0
    foreach($row in $sundryRows){
        $name=([string]$row.name).Trim(); $key=$name.ToUpperInvariant()
        if(-not $allowed.ContainsKey($key)){throw ('C151 sundry not approved for preview: '+$name)}
        $code=[int]$allowed[$key]; $sr=[int]$row.srNo
        if($seenCodes.ContainsKey($code) -or $sr -lt 1 -or $seenSeq.ContainsKey($sr)){
            throw 'C151 repeated sundry or row number.'
        }
        $seenCodes[$code]=$true; $seenSeq[$sr]=$true
        Test-C151AdditiveMasterProfile -Master $masters[$code] -Code $code -Name $name
        $pct=if($null -eq $row.percentVal){[decimal]0}else{ConvertTo-C151UnsignedDecimal -Value $row.percentVal -Field 'percentVal'}
        if($pct -ne 0){throw 'C151 percentage sundries require separate native evidence.'}
        $amt=ConvertTo-C151UnsignedDecimal -Value $row.amount -Field 'sundry.amount'
        if($amt -le 0){throw 'C151 zero/negative sundry is not approved.'}
        $charges += $amt
        $planRows += @{SrNo=$sr;Code=$code;Name=$name;Amount=$amt;ExpectedTran2Value3=$amt}
    }
    # Enforce every serial from 1 through N exactly once. Duplicates were rejected above.
    # Unlike Sort-Object SrNo on hashtables, this does not depend on key adaptation/order.
    for($expected=1;$expected -le $planRows.Count;$expected++){
        if(-not $seenSeq.ContainsKey($expected)){throw 'C151 sundry SrNo must be contiguous.'}
    }
    $gross=[decimal]::Round($gross,2,[System.MidpointRounding]::AwayFromZero)
    $net=[decimal]::Round($gross+$charges,2,[System.MidpointRounding]::AwayFromZero)
    $refs=@($Data.refEntries | Where-Object {$null -ne $_})
    if($refs.Count -gt 1){throw 'C151 split or adjustment references not supported.'}
    if($refs.Count -eq 1){
        if([int]$refs[0].refType -ne 1 -or
           (ConvertTo-C151UnsignedDecimal -Value $refs[0].amount -Field 'refEntries.amount') -ne $net){
            throw 'C151 must use a New Reference for the calculated amount.'
        }
    }
    return @{
        Profile='C151_FLAT_ADDITIVE_CONSOLIDATED_PREVIEW';
        NativeWriteAuthorized=$false;Approval='UNAPPROVED_REQUIRES_NATIVE_TEST';
        Gross=$gross;Charges=$charges;Net=$net;PartyCode=$partyCode;PartyName=$partyName;
        IncomeCode=1088;IncomeName='Service Charges Receipts';
        Items=@($itemRows | Sort-Object -Property { [int]$_.SrNo });
        Sundries=@($planRows | Sort-Object -Property { [int]$_.SrNo });
        Accounting=@(
          @{Code=$partyCode;Name=$partyName;AmountType=1;SignedAmount=(-$net)},
          @{Code=1088;Name='Service Charges Receipts';AmountType=2;SignedAmount=$net}
        );
        References=@(@{Method=1;PartyCode=$partyCode;SignedAmount=(-$net)});
        Restrictions=@{Percentages=$false;Discounts=$false;Tax=$false;
            Settlements=$false;AlternativeUnits=$false;LinkedDocuments=$false}
    }
}
function Get-C151PreviewXml {
    param($Plan)
    if($null -eq $Plan -or [string]$Plan.Profile -cne 'C151_FLAT_ADDITIVE_CONSOLIDATED_PREVIEW' -or
       [bool]$Plan.NativeWriteAuthorized){
        throw 'C151 preview refuses missing or write-authorized plans.'
    }
    $culture=[System.Globalization.CultureInfo]::InvariantCulture
    $xml='<C151Preview><NativeWriteAuthorized>false</NativeWriteAuthorized><BillSundries>'
    foreach($row in @($Plan.Sundries)){
        $sr=[int]$row.SrNo
        $name=[System.Security.SecurityElement]::Escape([string]$row.Name)
        $amount=([decimal]$row.Amount).ToString('0.00',$culture)
        $xml+="<BSDetail><SrNo>$sr</SrNo><BSName>$name</BSName><Amt>$amount</Amt></BSDetail>"
    }
    $xml+='</BillSundries><AccEntries>'
    foreach($row in @($Plan.Accounting)){
        $name=[System.Security.SecurityElement]::Escape([string]$row.Name)
        $type=[int]$row.AmountType
        $amt=([decimal]$row.SignedAmount).ToString('0.00',$culture)
        $xml+="<AccDetail><AccountName>$name</AccountName><AmountType>$type</AmountType><AmtMainCur>$amt</AmtMainCur></AccDetail>"
    }
    $xml+='</AccEntries></C151Preview>'
    return $xml
}


# C153: GENERALIZED ADDITIVE TEST-COMPANY WRITER. This adapts the C151R pure
# plan to the EXACT XML contract already proven by C145, without changing
# Build-VoucherXml or any broader Sales accounting rules.
# All other companies, VAT/discount/percentage/settlements and unmarked payloads
# retain their existing restrictive path. A failed preflight is BEFORE native COM.
function Get-C153TestAdditiveContext {
    param($Data,[string]$InstanceId,[string]$CompanyCode)
    if (([string]$Data.narration).Trim() -cne 'C153-BILL-SUNDRY-TEST') { return $null }
    if ([int]$Data.vchType -ne 9 -or @($Data.billSundries | Where-Object {$null -ne $_}).Count -lt 1) {
        throw 'C153 marker requires a Sale with additive Bill Sundries.'
    }
    Write-Host ("  [C153-PREFLIGHT] pid={0} startupGate={1}" -f $PID,(Test-C153StartupGate)) -ForegroundColor DarkCyan
    if (-not (Test-C153StartupGate)) { throw 'C153 generalized additive TEST gate is disabled. No native save attempted.' }
    if ($InstanceId -cne 'instance_2' -or $CompanyCode -cne 'Comp0005') {
        throw 'C153 permits only TEST instance_2 / Comp0005.'
    }
    $items=@($Data.items | Where-Object {$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)})
    $codes=@($items | ForEach-Object { [int]$_.itemCode })
    $catalog=Get-C151TrustedCatalogFromFiscalSql -InstanceId $InstanceId -CompanyCode $CompanyCode `
        -PartyName ([string]$Data.party) -ItemCodes $codes
    if ([string]$catalog.SnapshotKind -cne 'FISCAL_SQL_READ_ONLY' -or [bool]$catalog.NativeWriteAuthorized) {
        throw 'C153 trusted fiscal catalog invalid.'
    }
    if ([int]$catalog.PartyCode -eq 1088 -or [int]$catalog.PartyCode -in @(1630,1632,1624,1637) -or
        [int]$catalog.PartyCode -in @($codes)) {
        throw 'C153 fiscal party code is an item, income, or sundry master.'
    }
    # Native BUSY Master1 roles: 2=ledger account, 6=item, 9=Bill Sundry.
    # These typed roles are independently checked against the active fiscal DB.
    $partyKey=[int]$catalog.PartyCode
    if ([int]$catalog.MasterByCode[$partyKey].MasterType -ne 2 -or
        [int]$catalog.MasterByCode[1088].MasterType -ne 2) {
        throw 'C153 party/income master is not an accounting ledger (MasterType 2).'
    }
    foreach($itemCode in $codes){
        $itemKey=[int]$itemCode
        if ($itemKey -in @(1088,1630,1632,1624,1637) -or
            [int]$catalog.MasterByCode[$itemKey].MasterType -ne 6) {
            throw 'C153 item code is not a native inventory item (MasterType 6).'
        }
    }
    foreach($sundryCode in @(1630,1632,1624,1637)) {
        if ([int]$catalog.MasterByCode[$sundryCode].MasterType -ne 9) {
            throw 'C153 configured additive master is not a native Bill Sundry (MasterType 9).'
        }
    }
    $plan=New-C151GeneralizedAdditiveSalePlan -Data $Data -Catalog $catalog
    if ($null -eq $plan -or [bool]$plan.NativeWriteAuthorized -or
        ([string]$plan.Profile) -cne 'C151_FLAT_ADDITIVE_CONSOLIDATED_PREVIEW') {
        throw 'C153 invalid server-generated additive accounting plan.'
    }
    # Reuse only the existing, previously proven consolidated XML family.
    # C153Plan stays UNAUTHORIZED for the independent C152 comparator.
    return @{
        Profile='C143_CONSOLIDATED_SERVICE_INCOME';Shape='C153_GENERAL_ADDITIVE_TEST';
        Gross=[decimal]$plan.Gross;Net=[decimal]$plan.Net;ChargeTotal=[decimal]$plan.Charges;
        IncomeAccountCode=[int]$plan.IncomeCode;IncomeAccount=[string]$plan.IncomeName;
        CustomerCode=[int]$plan.PartyCode;ReferenceAmount=[decimal]$plan.Net;
        Sundries=@($plan.Sundries);C153Plan=$plan;
        NativeWriteAuthorized=$true;
        VerifiedDatabase='BusyComp0005_db12026';VerifiedCompany='Comp0005';
        VerifiedBy='C153_SERVER_RESOLVED_SQL_MASTER_TEST_ONLY'
    }
}

function Test-C108SaleSundryPreflight {
    param(
        $Data,
        [string]$InstanceId,
        [string]$CompanyCode,
        [bool]$OfflineSyncSale = $false
    )
    $giftContext = $null
    $lcContext = $null
    $c143Context = $null
    if ($null -eq $Data -or [int]$Data.vchType -ne 9) {
        return @{success=$true;Kind='NOT_SALE';C74GiftContext=$null;C86LcContext=$null}
    }
    if ($null -eq $Data.billSundries -or @($Data.billSundries).Count -eq 0) {
        return @{success=$true;Kind='NO_SUNDRIES';C74GiftContext=$null;C86LcContext=$null}
    }
    try {
        # C192: every authenticated company configured in instances.json enters
        # the same native-master-driven planner for a Sale with Bill Sundries.
        # No Bill Sundry name/code whitelist and no special narration token.
        if(Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode){
            $c192=Get-C156MasterDrivenContext -Data $Data -InstanceId $InstanceId `
                -CompanyCode $CompanyCode -OfflineSyncSale $OfflineSyncSale
            if($null -eq $c192 -or -not [bool]$c192.NativeWriteAuthorized){
                throw 'C192 could not construct the current-company accounting context.'
            }
            Write-Host ('  [C192 CONFIGURED COMPANY {0}/{1}] mode={2} items={3} sundries={4} nativeHeader={5}; COM NOT YET CALLED' -f `
                $InstanceId,$CompanyCode,$(if($OfflineSyncSale){'LOCAL'}else{'LIVE'}), `
                @($Data.items|Where-Object{$null -ne $_ -and $_.itemName}).Count, `
                @($Data.billSundries|Where-Object{$null -ne $_ -and $_.name}).Count, `
                [string]$c192.Plan.NativeHeaderAmount) -ForegroundColor Yellow
            return @{success=$true;Kind='C156_MASTER_DRIVEN_TEST';C74GiftContext=$null;
                C86LcContext=$null;C143Context=$null;C156Context=$c192}
        }
        # C175/C176: TEMPORARY SINGLE-DISCOUNT COM EXPERIMENT ONLY.
        # C175 LIVE requires C175-DISCOUNT-COM-TEST; C176 LOCAL requires
        # C176-LOCAL-DISCOUNT-COM-TEST. Both reuse the already-tested legacy
        # Discount XML path, not a generic bypass for arbitrary Bill Sundries.
        # LOCAL retains its ledger, NUMBERING, POSTING_TO_BUSY crash boundary,
        # idempotency and fail-closed native SQL readback in offline_voucher_sync.ps1.
        # C186: operator-requested LOCAL experimentation with native fiscal
        # master settings. No selected sundry name/code list is consulted.
        # C188: the operator's enabled LOCAL test applies to ALL selected native
        # Bill Sundries in Comp0005, regardless of narration/master names/codes.
        # Selection is not an implicit posting approval: actual BUSY readback must match.
        if ($OfflineSyncSale -and $InstanceId -ceq 'instance_2' -and
            $CompanyCode -ceq 'Comp0005' -and
            (Test-C156MasterTestGate) -and (Test-C186LocalExperimentGate)) {
            $c186Context=Get-C156MasterDrivenContext -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $true
            if($null -eq $c186Context -or -not [bool]$c186Context.C186Experiment){
                throw 'C186 native master plan could not be built.'
            }
            Write-Host ('  [C186 LOCAL EXPERIMENT] items={0} sundries={1} projectedNet={2}; native COM has NOT run.' -f
                @($Data.items|Where-Object{$null -ne $_ -and $_.itemName}).Count,
                @($Data.billSundries|Where-Object{$null -ne $_ -and $_.name}).Count,
                [string]$c186Context.Plan.Net) -ForegroundColor Yellow
            return @{success=$true;Kind='C156_MASTER_DRIVEN_TEST';C74GiftContext=$null;
                C86LcContext=$null;C143Context=$null;C156Context=$c186Context}
        }
        # C187: separate LIVE Comp0005 experimental path. The same native
        # fiscal-master-driven plan as C186 is used, not the C154 whitelist.
        # Existing C186 LOCAL and ordinary LIVE paths remain unchanged.
        # C188: LIVE routes by test company + opt-in process flags, not the
        # voucher narration. Any native master code selected by the user enters
        # the same experimental master resolver (not C154's whitelist).
        if (-not $OfflineSyncSale -and $InstanceId -ceq 'instance_2' -and
            $CompanyCode -ceq 'Comp0005' -and
            (Test-C156MasterTestGate) -and (Test-C187LiveExperimentGate)) {
            $c187Context=Get-C156MasterDrivenContext -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $false
            if($null -eq $c187Context -or -not [bool]$c187Context.C187LiveExperiment){
                throw 'C187 native fiscal master plan could not be created.'
            }
            Write-Host ('  [C187 LIVE EXPERIMENT] items={0} sundries={1} projectedNet={2}; native COM has NOT run.' -f
                @($Data.items|Where-Object{$null -ne $_ -and $_.itemName}).Count,
                @($Data.billSundries|Where-Object{$null -ne $_ -and $_.name}).Count,
                [string]$c187Context.Plan.Net) -ForegroundColor Yellow
            return @{success=$true;Kind='C156_MASTER_DRIVEN_TEST';C74GiftContext=$null;
                C86LcContext=$null;C143Context=$null;C156Context=$c187Context}
        }
        $c176LocalDiscount = ($OfflineSyncSale -and
            ([string]$Data.narration).Trim() -ceq 'C176-LOCAL-DISCOUNT-COM-TEST')
        $c175LiveDiscount = (-not $OfflineSyncSale -and
            ([string]$Data.narration).Trim() -ceq 'C175-DISCOUNT-COM-TEST')
        if ($InstanceId -ceq 'instance_2' -and $CompanyCode -ceq 'Comp0005' -and
            ($c175LiveDiscount -or $c176LocalDiscount) -and
            ([string]$Data.vchSeries).Trim() -ceq 'TAX_OTHERS' -and
            ([string]$Data.saleType).Trim() -ceq 'Services' -and
            $null -eq $Data.settlements -and $null -eq $Data.linkedOrder -and
            @($Data.refEntries|Where-Object{$null -ne $_}).Count -le 1) {
            $activeBs = @($Data.billSundries | Where-Object {
                $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
            })
            $c175Refs = @($Data.refEntries|Where-Object{$null -ne $_})
            if (($c175Refs.Count -eq 0 -or [int]$c175Refs[0].refType -eq 1) -and
                $activeBs.Count -eq 1 -and
                ([string]$activeBs[0].name).Trim() -ceq 'Discount' -and
                [int]$activeBs[0].masterCode -eq 1103 -and
                [decimal]$activeBs[0].amount -gt 0 -and
                [decimal]$activeBs[0].percentVal -gt 0 -and
                [decimal]$activeBs[0].percentVal -le 100) {
                # Verify fiscal SQL context before allowing the native save path.
                $c175Sql = $null
                try {
                    $c175Ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if ($null -eq $c175Ctx -or [int]$c175Ctx.dbType -ne 1 -or
                        ([string]$c175Ctx.database) -cne 'BusyComp0005_db12026') {
                        throw 'C175 wrong fiscal database; no save authorized.'
                    }
                    $c175Sql = $c175Ctx.connection
                    if ($null -eq $c175Sql) { throw 'C175 no fiscal SQL connection.' }
                    # Validate native Discount identity, mode and active status.
                    $mCmd = $c175Sql.CreateCommand()
                    $mCmd.CommandText = @'
SELECT COUNT(*) FROM dbo.Master1
WHERE Code=1103 AND MasterType=9 AND LTRIM(RTRIM(Name))='Discount'
  AND I1=0 AND I2=1
  AND ISNULL(BlockedMaster,0)=0 AND ISNULL(DeactiveMaster,0)=0
'@
                    $mCmd.CommandTimeout = 10
                    if ([int]$mCmd.ExecuteScalar() -ne 1) {
                        throw 'C175 native Discount master changed; no save authorized.'
                    }
                # Resolve the actual Sales Type income ledger from active fiscal
                # master settings; legacy default 'Sales' is not authoritative.
                $incomeCmd = $c175Sql.CreateCommand()
                $incomeCmd.CommandText = @'
SELECT L.Name
FROM dbo.Master1 S INNER JOIN dbo.Master1 L ON L.Code=S.CM1 AND L.MasterType=2
WHERE S.MasterType=13 AND LTRIM(RTRIM(S.Name))='Services'
  AND ISNULL(S.BlockedMaster,0)=0 AND ISNULL(S.DeactiveMaster,0)=0
  AND ISNULL(L.BlockedMaster,0)=0 AND ISNULL(L.DeactiveMaster,0)=0
'@
                $incomeCmd.CommandTimeout = 10
                $c175IncomeName = [string]$incomeCmd.ExecuteScalar()
                if ([string]::IsNullOrWhiteSpace($c175IncomeName)) {
                    throw 'C175 active Services income account missing.'
                }
                }
                finally { if ($null -ne $c175Sql) {try {$c175Sql.Dispose()} catch {}} }
                # The native COM layer will receive the old-style Discount XML.
                # Financial totals still come from the legacy net-only Discount path.
                $c175CalcCheck = Get-BCSaleSundryNetTotal -Items $Data.items -BillSundries $activeBs
                $c175DiscExpected = [decimal]::Round(
                    ([decimal]$c175CalcCheck.Gross * [decimal]$activeBs[0].percentVal) / [decimal]100,
                    2, [System.MidpointRounding]::AwayFromZero)
                if ([math]::Abs([decimal]$activeBs[0].amount-$c175DiscExpected) -gt [decimal]0.01) {
                    throw 'C175 on-screen discount amount does not match percentage/base.'
                }
                if ($c176LocalDiscount) {
                    Write-Host '  [C176 LOCAL DISCOUNT] Temporary C154 rule bypass after master/fiscal verification; COM has NOT been called yet.' -ForegroundColor Yellow
                } else {
                    Write-Host '  [C175 DISCOUNT TEST] C154 classifier bypassed for this one LIVE Discount; COM has NOT been called yet.' -ForegroundColor Yellow
                }
                return @{success=$true;Kind='C175_DISCOUNT_COM_TEST';
                    IncomeAccount=[string]$c175IncomeName;
                    C74GiftContext=$null;C86LcContext=$null;C143Context=$null;C156Context=$null}
            }
        }
        # C156: resolve CURRENT fiscal master settings, not developer-selected names.
        $c156Context = Get-C156MasterDrivenContext -Data $Data `
            -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $OfflineSyncSale
        if ($null -ne $c156Context) {
            return @{success=$true;Kind='C156_MASTER_DRIVEN_TEST';
                C74GiftContext=$null;C86LcContext=$null;C143Context=$null;C156Context=$c156Context}
        }
        # C153 explicit test marker is routed first. Never fall through to a
        # legacy verifier after a C153 validation or native-save decision.
        $c153Context = Get-C153TestAdditiveContext -Data $Data `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -ne $c153Context) {
            return @{success=$true;Kind='C153_GENERAL_ADDITIVE_TEST_ONLY';
                C74GiftContext=$null;C86LcContext=$null;C143Context=$c153Context}
        }
        # C143: recognize the two EXACT mixed shapes before C86's LC-only pilot.
        # The new profile is disabled by default and cannot authorize Comp0005.
        $c143Context = Get-C143TestCloneContext -Data $Data `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -ne $c143Context) {
            return @{success=$true;Kind='C145_COMP0005_EXPLICIT_TEST_PROFILE';
                C74GiftContext=$null;C86LcContext=$null;C143Context=$c143Context}
        }
        $giftContext = Get-C74GiftSaleContext -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -ne $giftContext) {
            return @{success=$true;Kind='C74_EXISTING_GIFT_PILOT';C74GiftContext=$giftContext;C86LcContext=$null}
        }
        $lcContext = Get-C86LcServiceSaleContext -Data $Data -InstanceId $InstanceId `
            -CompanyCode $CompanyCode -OfflineSyncSale $OfflineSyncSale
        if ($null -ne $lcContext) {
            return @{success=$true;Kind='C86_EXISTING_LC_PILOT';C74GiftContext=$null;C86LcContext=$lcContext}
        }
        # This is the SAME restrictive fallback previously used by Create-Voucher.
        # Never interpret a similar native Master1 shape as permission to post.
        $null = Get-BCSaleSundryNetTotal -Items $Data.items -BillSundries $Data.billSundries
        return @{success=$true;Kind='EXISTING_DISCOUNT_FALLBACK';C74GiftContext=$null;C86LcContext=$null}
    }
    catch {
        return @{
            success=$false
            Kind='PRE_NATIVE_VALIDATION_REJECTED'
            errorCode='C108_SALE_SUNDRY_PRE_SAVE_REJECTED'
            error=('Bill Sundry cannot be safely posted with the currently verified native rules. ' + $_.Exception.Message)
            created=$false
            doNotRetry=$true
            C74GiftContext=$null
            C86LcContext=$null
        }
    }
}


# C154 and C156 are test-only master-driven engine candidates.
# C154 - Native BUSY21 master-driven Sale bill sundry accounting planner.
# SOURCE ONLY. Never authorizes SaveVchFromXML. No fixed Bill Sundry IDs or names.
# All master settings MUST originate from the active fiscal company DB.

function ConvertTo-C154Decimal {
    param($Value, [string]$Field = 'amount')
    if ($null -eq $Value -or [string]$Value -eq '') { return [decimal]0 }
    $text = [string]$Value
    if ($text -notmatch '^-?\d+(?:\.\d+)?$') { throw "C154 invalid invariant decimal for $Field" }
    $number = [decimal]0
    if (-not [decimal]::TryParse($text, [System.Globalization.NumberStyles]::AllowLeadingSign -bor [System.Globalization.NumberStyles]::AllowDecimalPoint, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
        throw "C154 decimal out of range for $Field"
    }
    return $number
}

function Get-C154Setting {
    param($Master, [string]$Name)
    if ($Master -is [System.Collections.IDictionary]) {
        foreach ($key in @($Master.Keys)) { if ([string]$key -ieq $Name) { return $Master[$key] } }
        return $null
    }
    foreach($property in @($Master.PSObject.Properties)) { if ($property.Name -ieq $Name) { return $property.Value } }
    return $null
}

function New-C154Catalog {
    param([object[]]$MasterRows)
    $byCode=@{}; $byName=@{}
    foreach($m in @($MasterRows)) {
        if($null -eq $m) {continue}
        $code=[int](Get-C154Setting $m 'Code')
        $name=([string](Get-C154Setting $m 'Name')).Trim()
        if($code -le 0 -or [string]::IsNullOrWhiteSpace($name) -or $byCode.ContainsKey($code)) { throw 'C154 fiscal catalog has invalid/duplicate master.' }
        $byCode[$code]=$m
        $key=$name.ToUpperInvariant()
        if(-not $byName.ContainsKey($key)) { $byName[$key]=@() }
        $byName[$key]=@($byName[$key])+@($m)
    }
    return @{ ByCode=$byCode; ByName=$byName; NativeWriteAuthorized=$false }
}

function Assert-C154ActiveMaster {
    param($Master,[int]$ExpectedType)
    if($null -eq $Master) {throw 'C154 selected fiscal master not found.'}
    if([int](Get-C154Setting $Master 'MasterType') -ne $ExpectedType) {throw 'C154 master has incorrect BUSY MasterType.'}
    # Native BUSY21 owns blocked/deactive posting semantics; do not reject a selected Bill Sundry here.
    # Preserve only native MasterType verification for correct XML master resolution.
}

function Resolve-C154BillSundry {
    param($Row, $Catalog)
    $name=([string](Get-C154Setting $Row 'name')).Trim()
    $code=[int](Get-C154Setting $Row 'masterCode')
    if($code -le 0) { $code=[int](Get-C154Setting $Row 'code') }
    if($code -gt 0) {
        if(-not $Catalog.ByCode.ContainsKey($code)) {throw 'C154 selected Bill Sundry code not found in active fiscal masters.'}
        $master=$Catalog.ByCode[$code]
        if($name -and ([string](Get-C154Setting $master 'Name')).Trim() -cne $name) {throw 'C154 stale Bill Sundry code/name mismatch; refresh masters.'}
    } else {
        # Existing legacy drafts can be resolved by exact UNIQUE name, never a regex.
        if(-not $name) {throw 'C154 Bill Sundry master identity missing.'}
        $key=$name.ToUpperInvariant()
        if(-not $Catalog.ByName.ContainsKey($key) -or @($Catalog.ByName[$key]).Count -ne 1) {throw 'C154 legacy Bill Sundry name cannot be uniquely resolved.'}
        $master=@($Catalog.ByName[$key])[0]
    }
    Assert-C154ActiveMaster -Master $master -ExpectedType 9
    return $master
}

function Get-C154MasterFingerprint {
    param($Master)
    # C161: canonical representation shared by the LIVE master-list API and
    # server preflight/LOCAL sync. Never hash raw SqlDataReader values in one
    # path and typed PowerShell values in the other.
    $fields=@('Code','Name','MasterType','I1','I2','I3','I5','I7','B1','B2','B7','CM1','CM2','CM3','BlockedMaster','DeactiveMaster')
    $boolFields=@('B1','B2','B7','BlockedMaster','DeactiveMaster')
    $values=@()
    foreach($f in $fields) {
        if ($Master -is [System.Collections.IDictionary]) { $value=$Master[$f] }
        else { $prop=$Master.PSObject.Properties[$f]; if($null -eq $prop){$value=$null}else{$value=$prop.Value} }
        if($null -eq $value -or $value -is [System.DBNull]) {
            if($f -eq 'Name') { $value='' } else { $value=0 }
        }
        if($f -eq 'Name') { $normalized=([string]$value).Trim() }
        elseif($f -in $boolFields) { $normalized=[string]([bool]$value) }
        else { $normalized=[string]([int]$value) }
        $values+= $normalized
    }
    if([string]::IsNullOrWhiteSpace($values[1]) -or [int]$values[0] -le 0) {
        throw 'C161 master fingerprint requires a valid fiscal master identity.'
    }
    $bytes=[System.Text.Encoding]::UTF8.GetBytes(($values -join [char]31))
    $sha=[System.Security.Cryptography.SHA256]::Create()
    try {return ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-','')}
    finally {$sha.Dispose()}
}

function Resolve-C154PostingRule {
    param($Master)
    # Rule selection is driven ONLY by BUSINESS SETTINGS, never master code/name.
    # Only native accounting archetypes supported by supplied BUSY examples are modeled.
    # Unknown calculation/adjustment methods MUST NOT default to a flat charge.
    $i1=[int](Get-C154Setting $Master 'I1')
    $i2=[int](Get-C154Setting $Master 'I2')
    $i3=[int](Get-C154Setting $Master 'I3')
    $i5=[int](Get-C154Setting $Master 'I5')
    $i7=[int](Get-C154Setting $Master 'I7')
    $b1=[bool](Get-C154Setting $Master 'B1')
    $b2=[bool](Get-C154Setting $Master 'B2')
    $b7=[bool](Get-C154Setting $Master 'B7')
    $cm1=[int](Get-C154Setting $Master 'CM1')
    $cm2=[int](Get-C154Setting $Master 'CM2')
    $cm3=[int](Get-C154Setting $Master 'CM3')
    if($i1 -notin @(0,1)) {throw 'C154 unknown native additive/subtractive mode.'}
    # C160 (Comp0005 test-only): BUSY can retain a disabled percentage basis
    # setting (I5=2, Nett Bill Amount) after selecting Absolute Amount (I2=0).
    # The active calculation method is I2. Accept the two OBSERVED basis
    # values only; keep all accounting flags/ledger shape restrictions and
    # reject unknown calculation modes. No master name/ID special case.
    if($i1 -eq 1 -and $i2 -eq 0 -and $i3 -eq 2 -and $i5 -in @(0,2) -and $i7 -eq 1 -and
       -not $b1 -and -not $b7 -and $cm1 -eq 0 -and $cm2 -eq 0 -and $cm3 -eq 0) {
        return @{Rule='FLAT_CONSOLIDATED';Sign=1;AccountCode=0;Reason='Native flat Sales income pattern';MasterB2=$b2}
    }
    if($i1 -eq 1 -and $i2 -eq 1 -and $i3 -eq 2 -and $i5 -eq 1 -and $i7 -eq 1 -and
       -not $b1 -and -not $b2 -and -not $b7 -and $cm1 -gt 0 -and $cm2 -eq $cm1 -and $cm3 -eq 0) {
        return @{Rule='PERCENT_SEPARATE_LEDGER';Sign=1;AccountCode=$cm1;Reason='Native tax split ledger pattern'}
    }
    # C166: Native BUSY Sale DEC-260006 (code 14274) demonstrates a percentage
    # item-base charge with NO separate account in the master: Tran2 RecType=1
    # is party -4035 / income +4035, and RecType=3 is (18,3419.49,615.51).
    # The rule is configuration-driven, not keyed to the example master ID/name.
    if($i1 -eq 1 -and $i2 -eq 1 -and $i3 -eq 2 -and $i5 -eq 1 -and $i7 -eq 1 -and
       -not $b1 -and -not $b2 -and -not $b7 -and $cm1 -eq 0 -and $cm2 -eq 0 -and $cm3 -eq 0) {
        return @{Rule='PERCENT_CONSOLIDATED';Sign=1;AccountCode=0;Reason='Native percentage consolidated Sales income pattern (C166)'}
    }
    throw ('C154 unverified BUSY calculation/accounting configuration for MasterCode ' + [string](Get-C154Setting $Master 'Code') + '. Requires native evidence; no save allowed.')
}


# C186: restricted Comp0005 LOCAL experiment. The selected Bill Sundry's native
# master configuration (NOT a master ID/name allowlist) determines a *hypothesis*
# for voucher accounting. This is NOT a proven BUSY calculator. In particular,
# I5=93 rounding and compound percentages may be recomputed by native BUSY.
# Only enabled with explicit process gate + exact test narration; the native
# SQL readback remains mandatory, and mismatches stay REVIEW_REQUIRED.
$script:C186LocalExperimentGate = ([string][Environment]::GetEnvironmentVariable('BUSYCLOUD_C186_LOCAL_MULTI_SUNDRY_TEST_GATE','Process') -ceq '1')
Write-Host ("  [C186-BOOT] pid={0} localMultiSundryExperiment={1}" -f $PID,$script:C186LocalExperimentGate) -ForegroundColor DarkCyan
function Test-C186LocalExperimentGate { return [bool]$script:C186LocalExperimentGate }

# C187 is a separate opt-in test gate. No changes to normal LIVE or C186 LOCAL.
$script:C187LiveExperimentGate = ([string][Environment]::GetEnvironmentVariable('BUSYCLOUD_C187_LIVE_MULTI_SUNDRY_TEST_GATE','Process') -ceq '1')
Write-Host ("  [C187-BOOT] pid={0} liveMultiSundryExperiment={1}" -f $PID,$script:C187LiveExperimentGate) -ForegroundColor DarkCyan
function Test-C187LiveExperimentGate { return [bool]$script:C187LiveExperimentGate }

function Resolve-C186ExperimentalPostingRule {
    param($Master,$Catalog,[switch]$C187SpecialExperiment)
    Assert-C154ActiveMaster -Master $Master -ExpectedType 9
    $code=[int](Get-C154Setting $Master 'Code')
    $add=[int](Get-C154Setting $Master 'I1')
    $method=[int](Get-C154Setting $Master 'I2')
    $ledger=[int](Get-C154Setting $Master 'CM1')
    $ledger2=[int](Get-C154Setting $Master 'CM2')
    $ledger3=[int](Get-C154Setting $Master 'CM3')
    $special=[bool](Get-C154Setting $Master 'B7')
    if($add -notin @(0,1)) {throw "C186 unsupported native sign configuration for master $code."}
    if($method -notin @(0,1)) {throw "C186 unsupported native calculation method for master $code."}
    # C187: no master name/code whitelist. Third-ledger native master properties
    # are modeled separately as an *experimental accounting hypothesis*.
    # For the LIVE pilot only, a positive third-ledger entry offsets a subtractive
    # sundry without reducing the gross party ledger, consistent with the C74
    # documented BUSY gift accounting family. Native SQL readback remains final.
    if($special -or $ledger3 -gt 0){
        if(-not $C187SpecialExperiment){throw "C186 special third-ledger/gift settings cannot be reconstructed for master $code."}
        if($ledger3 -le 0 -or -not $Catalog.ByCode.ContainsKey($ledger3)){
            throw "C187 native master $code has no resolvable third ledger; no COM save."
        }
        Assert-C154ActiveMaster -Master $Catalog.ByCode[$ledger3] -ExpectedType 2
        $kind=if($method -eq 0){'FLAT_THIRD_LEDGER'}else{'PERCENT_THIRD_LEDGER'}
        return @{Rule=$kind;Sign=$(if($add -eq 1){1}else{-1});AccountCode=$ledger3;
            Reason='C187 native third-ledger experimental hypothesis, unproven until BUSY readback';
            NativeCalculationCode=[int](Get-C154Setting $Master 'I5');
            NativeAdjustCode=[int](Get-C154Setting $Master 'I7')}
    }
    if($ledger -eq 0 -and $ledger2 -ne 0){throw "C186 inconsistent native ledger linkage for master $code."}
    if($ledger -gt 0){
        if($ledger2 -ne $ledger){throw "C186 inconsistent separate-account masters for $code."}
        if(-not $Catalog.ByCode.ContainsKey($ledger)){throw "C186 native accounting ledger not found for $code."}
        Assert-C154ActiveMaster -Master $Catalog.ByCode[$ledger] -ExpectedType 2
    }
    $rule = if($method -eq 0){ if($ledger -gt 0){'FLAT_SEPARATE_LEDGER'}else{'FLAT_CONSOLIDATED'} }
        else { if($ledger -gt 0){'PERCENT_SEPARATE_LEDGER'}else{'PERCENT_CONSOLIDATED'} }
    return @{Rule=$rule;Sign=$(if($add -eq 1){1}else{-1});AccountCode=$ledger;
        Reason='C186 unverified native-master-driven experimental hypothesis';
        NativeCalculationCode=[int](Get-C154Setting $Master 'I5');
        NativeAdjustCode=[int](Get-C154Setting $Master 'I7')}
}

function New-C154MasterDrivenSalePlan {
    param($Data, [object[]]$FiscalMasterRows, [int]$PartyCode, [int]$IncomeCode,
          [switch]$C186Experiment, [switch]$C187SpecialExperiment)
    if($null -eq $Data -or [int](Get-C154Setting $Data 'vchType') -ne 9) {throw 'C154 Sale payload required.'}
    if([int]$PartyCode -le 0 -or [int]$IncomeCode -le 0 -or $PartyCode -eq $IncomeCode){throw 'C154 server-resolved ledger IDs required.'}
    if($null -ne (Get-C154Setting $Data 'settlements') -or $null -ne (Get-C154Setting $Data 'linkedOrder')){throw 'C154 settled/linked Sales require separate native evidence.'}
    $catalog=New-C154Catalog -MasterRows $FiscalMasterRows
    if(-not $catalog.ByCode.ContainsKey($PartyCode) -or -not $catalog.ByCode.ContainsKey($IncomeCode)) {throw 'C154 fiscal ledger master missing.'}
    Assert-C154ActiveMaster -Master $catalog.ByCode[$PartyCode] -ExpectedType 2
    Assert-C154ActiveMaster -Master $catalog.ByCode[$IncomeCode] -ExpectedType 2
    $items=@(Get-C154Setting $Data 'items' | Where-Object {$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string](Get-C154Setting $_ 'itemName'))})
    if($items.Count -eq 0) {throw 'C154 non-empty item list required.'}
    [decimal]$gross=0; $nativeItems=@()
    foreach($item in $items){
        $code=[int](Get-C154Setting $item 'itemCode')
        if(-not $catalog.ByCode.ContainsKey($code)){throw 'C154 item code absent in current fiscal database.'}
        Assert-C154ActiveMaster -Master $catalog.ByCode[$code] -ExpectedType 6
        if(([string](Get-C154Setting $catalog.ByCode[$code] 'Name')).Trim() -cne ([string](Get-C154Setting $item 'itemName')).Trim()) {throw 'C154 stale item code/name.'}
        if((ConvertTo-C154Decimal (Get-C154Setting $item 'discVal') 'item discount') -ne 0) {throw 'C154 item discounts require separate readback rules.'}
        $qty=ConvertTo-C154Decimal (Get-C154Setting $item 'qty') 'item quantity'
        $price=ConvertTo-C154Decimal (Get-C154Setting $item 'price') 'item price'
        $amount=ConvertTo-C154Decimal (Get-C154Setting $item 'amount') 'item amount'
        if($qty -le 0 -or $price -lt 0 -or $amount -le 0){throw 'C154 nonpositive item amount/quantity.'}
        if([decimal]::Round($qty*$price,2,[System.MidpointRounding]::AwayFromZero) -ne $amount){throw 'C154 item amount disagrees with quantity times price.'}
        $gross += $amount
        $nativeItems+=@{Code=$code;Name=(Get-C154Setting $catalog.ByCode[$code] 'Name');Qty=$qty;Amount=$amount;ExpectedTran2Value3=(-$amount)}
    }
    $gross=[decimal]::Round($gross,2,[System.MidpointRounding]::AwayFromZero)
    $sundryRows=@(Get-C154Setting $Data 'billSundries' | Where-Object {$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string](Get-C154Setting $_ 'name'))})
    if($sundryRows.Count -eq 0){throw 'C154 requires at least one Bill Sundry.'}
    $postings=@(); [decimal]$consolidated=0; [decimal]$separate=0
    [decimal]$thirdLedgerSigned=0
    foreach($row in $sundryRows){
        $m=Resolve-C154BillSundry -Row $row -Catalog $catalog
        $code=[int](Get-C154Setting $m 'Code')
        # C194: each selected row is positional. Do not maintain a manual
        # Bill Sundry code/name allowance list or reject a repeated row here.
        # Native COM and the ordinal readback decide what BUSY actually saved.
        $currentFP=Get-C154MasterFingerprint -Master $m
        $payloadFP=([string](Get-C154Setting $row 'masterFingerprint')).Trim()
        if($payloadFP -and $payloadFP -cne $currentFP){throw 'C161 Bill Sundry master fingerprint differs from current fiscal settings. No BUSY voucher saved. LIVE: refresh and reselect the master; LOCAL: keep this draft for manual review. No automatic retry.'}
        $rule=if($C186Experiment){Resolve-C186ExperimentalPostingRule -Master $m -Catalog $catalog -C187SpecialExperiment:$C187SpecialExperiment}else{Resolve-C154PostingRule -Master $m}
        $amount=ConvertTo-C154Decimal (Get-C154Setting $row 'amount') 'Bill Sundry amount'
        $percent=ConvertTo-C154Decimal (Get-C154Setting $row 'percentVal') 'Bill Sundry percent'
        # C194: The entered monetary amount is authoritative for the XML
        # candidate. A native master may be percentage-configured while the
        # voucher UI supplies a direct amount (e.g. 123, no percent). Do not
        # infer a fake percentage and do not reject the chosen Bill Sundry.
        # When a rate is supplied and its item-base calculation agrees with
        # the monetary amount, include native PercentVal / PercentOperatedOn.
        # Otherwise send Amt only and let BUSY COM and native readback decide.
        # Negative monetary input is still rejected as malformed monetary data,
        # not because of any particular Bill Sundry master name or code.
        if($amount -lt 0 -or $percent -lt 0){throw 'C194 nonnegative Bill Sundry monetary values required.'}
        $emitPercentFields=$false
        if($percent -gt 0 -and $rule.Rule -in @(
                'PERCENT_SEPARATE_LEDGER','PERCENT_CONSOLIDATED','PERCENT_THIRD_LEDGER')) {
            $calculatedFromItemGross=[decimal]::Round($gross*$percent/[decimal]100,2,
                [System.MidpointRounding]::AwayFromZero)
            $emitPercentFields=($calculatedFromItemGross -eq $amount)
        }
        if(-not $emitPercentFields -and $rule.Rule -in @(
                'PERCENT_SEPARATE_LEDGER','PERCENT_CONSOLIDATED','PERCENT_THIRD_LEDGER')) {
            Write-Host ('  [C194 NATIVE AMOUNT MODE] sundry master={0} suppliedAmount={1}; percent metadata omitted; native readback required.' -f
                $code,$amount) -ForegroundColor DarkCyan
        }
        $signedAmount=$amount*[int]$rule.Sign
        if($rule.Rule -in @('FLAT_CONSOLIDATED','FLAT_SEPARATE_LEDGER','FLAT_THIRD_LEDGER')) {
            if($rule.Rule -eq 'FLAT_CONSOLIDATED'){$consolidated += $signedAmount}
            elseif($rule.Rule -eq 'FLAT_SEPARATE_LEDGER'){$separate += $signedAmount}
            else {$consolidated += $signedAmount; $thirdLedgerSigned += $signedAmount}
        } elseif($rule.Rule -in @('PERCENT_SEPARATE_LEDGER','PERCENT_CONSOLIDATED','PERCENT_THIRD_LEDGER')) {
            if($rule.Rule -eq 'PERCENT_THIRD_LEDGER') {
                $consolidated += $signedAmount
                $thirdLedgerSigned += $signedAmount
            } elseif($rule.Rule -eq 'PERCENT_CONSOLIDATED') {
                # New rule deliberately narrow until native evidence for compound
                # sundries/multi-item bases is collected. No code/name allowlist.
                if(-not $C186Experiment -and ($nativeItems.Count -ne 1 -or $sundryRows.Count -ne 1)){
                    throw 'C166 percentage consolidated currently requires one item and one sundry; no native save.'
                }
                $consolidated += $signedAmount
            } else {
                if(-not $catalog.ByCode.ContainsKey([int]$rule.AccountCode)){throw 'C154 tax ledger account missing.'}
                Assert-C154ActiveMaster -Master $catalog.ByCode[[int]$rule.AccountCode] -ExpectedType 2
                $separate += $signedAmount
            }
        } else { throw 'C154 unknown resolved rule.' }
        $postings+=@{Code=$code;Name=(Get-C154Setting $m 'Name');Rule=$rule.Rule;Sign=[int]$rule.Sign;
            Amount=$amount;Percent=$percent;EmitPercentFields=[bool]$emitPercentFields;
            LedgerAccountCode=[int]$rule.AccountCode;Fingerprint=$currentFP;
            ExpectedTran2Value3=$amount}
    }
    $total=[decimal]::Round($gross+$consolidated+$separate,2,[System.MidpointRounding]::AwayFromZero)
    if($total -le 0 -or $gross -le 0) {throw 'C186/C154 voucher net must be positive.'}
    $incometotal=$gross+$consolidated
    # Third-ledger sundries are a different accounting family: the party
    # entry is not decreased by a gift-like expense adjustment. C187 leaves
    # this as a hypothesis and NEVER reports success before native SQL parity.
    $partyAmount = -($total-$thirdLedgerSigned)
    # C189: BUSY may show a different header/customer amount from the
    # net-after-third-ledger adjustment. Derive the header from the
    # authoritative customer accounting row, not from a Bill Sundry ID.
    $nativeHeaderAmount = -[decimal]$partyAmount
    if ($nativeHeaderAmount -le [decimal]0) { throw 'C189 invalid native customer amount.' }
    $accounts=@(@{Code=$PartyCode;Amount=$partyAmount},@{Code=$IncomeCode;Amount=$incometotal})
    $taxGroups=@{}
    foreach($p in $postings){
        if($p.LedgerAccountCode -gt 0){
            $key=[int]$p.LedgerAccountCode
            if(-not $taxGroups.ContainsKey($key)){$taxGroups[$key]=[decimal]0}
            if([string]$p.Rule -in @('FLAT_THIRD_LEDGER','PERCENT_THIRD_LEDGER')){
                $taxGroups[$key]-=([decimal]$p.Amount*[int]$p.Sign)
            }else{
                $taxGroups[$key]+=([decimal]$p.Amount*[int]$p.Sign)
            }
        }
    }
    foreach($key in @($taxGroups.Keys)){$accounts+=@{Code=[int]$key;Amount=[decimal]$taxGroups[$key]}}
    [decimal]$balance=0; foreach($a in $accounts){$balance+=[decimal]$a.Amount}
    if([math]::Abs($balance) -gt [decimal]0.005){throw 'C154 accounting plan is unbalanced.'}
    # C207: BUSY stores item Tran2.Value3 after consolidated adjustments,
    # while item Tran2.D5 retains the original gross amount (native Sale 6627).
    # Calculate the same proportional allocation as Build-ItemsXml. Separate
    # ledger charges and third-ledger adjustments do not change item net.
    # This is an expected readback value, NOT a Bill Sundry posting gate.
    [decimal]$nativeItemAdjustedTotal = [decimal]::Round(
        ($gross + $consolidated - $thirdLedgerSigned), 2,
        [System.MidpointRounding]::AwayFromZero)
    [decimal]$nativeItemAllocated = 0
    for($itemIndex = 0; $itemIndex -lt $nativeItems.Count; $itemIndex++) {
        [decimal]$lineNet = if($itemIndex -eq ($nativeItems.Count - 1)) {
            $nativeItemAdjustedTotal - $nativeItemAllocated
        } else {
            [decimal]::Round(
                $nativeItemAdjustedTotal *
                    ([decimal]$nativeItems[$itemIndex].Amount / $gross),
                2, [System.MidpointRounding]::AwayFromZero)
        }
        $nativeItems[$itemIndex].ExpectedTran2Value3 = (-$lineNet)
        $nativeItemAllocated += $lineNet
    }
    return @{Version='C154';NativeWriteAuthorized=$false;VerifiedOnlyBySource=$true;
        MasterDriven=$true;PartyCode=$PartyCode;IncomeCode=$IncomeCode;ItemGross=$gross;
        ConsolidatedCharge=$consolidated;SeparateLedgerCharge=$separate;Net=$total;
        NativeHeaderAmount=$nativeHeaderAmount;
        Items=@($nativeItems);Sundries=@($postings);Accounting=@($accounts);
        NewReferenceSignedAmount=(-$nativeHeaderAmount);C186Experiment=[bool]$C186Experiment;
        C187SpecialExperiment=[bool]$C187SpecialExperiment;
        ThirdLedgerSigned=[decimal]$thirdLedgerSigned;
        Result='REQUIRES_NATIVE_COM_AND_SQL_VERIFICATION'}
}


# C156: read current fiscal masters on EVERY LIVE preflight or LOCAL sync.
# Scope: TEST database only; never trust client-supplied calculation methods or ledger codes.
$script:C156MasterTestGate = ([string][Environment]::GetEnvironmentVariable('BUSYCLOUD_C156_MASTER_DRIVEN_TEST_GATE','Process') -ceq '1')
Write-Host ("  [C156-BOOT] pid={0} masterDrivenTestGate={1}" -f $PID,$script:C156MasterTestGate) -ForegroundColor DarkCyan
# C192: company-neutral fiscal master mode. No Bill Sundry master/name allowlist,
# no narration marker, and no manually supplied process environment flag.
# This mode is a release CANDIDATE until every configured DB provider is verified.
$script:C192MultiCompanyNativeMasterMode = $true
Write-Host ("  [C192-BOOT] configuredCompanyNativeMasters={0}" -f $script:C192MultiCompanyNativeMasterMode) -ForegroundColor DarkCyan
function Test-C192ConfiguredCompanySundryMode {
    param([string]$InstanceId,[string]$CompanyCode)
    if(-not [bool]$script:C192MultiCompanyNativeMasterMode){return $false}
    if([string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode)){return $false}
    if(-not (Get-Command 'Get-InstanceForCompany' -CommandType Function -ErrorAction SilentlyContinue)){
        throw 'C192 authoritative company lookup is not loaded.'
    }
    $found=Get-InstanceForCompany -CompanyCode $CompanyCode -InstanceId $InstanceId
    if($null -eq $found -or $null -eq $found.instance -or $null -eq $found.company){return $false}
    if(([string]$found.instance.id).Trim() -ine $InstanceId -or ([string]$found.company.code).Trim() -ine $CompanyCode){return $false}
    $dbType=if($null -ne $found.instance.dbType){[int]$found.instance.dbType}else{0}
    if($dbType -notin @(0,1)){throw ('C192 unknown configured database type: '+$dbType)}
    return $true
}
# Keep the legacy C156 test gate scoped to its original paths. The new
# configured-company route is selected independently in Test-C108SaleSundryPreflight.
function Test-C156MasterTestGate {return [bool]$script:C156MasterTestGate}
Write-Host ('  [C193-BOOT] configDrivenCompanyNativeMasters={0}; legacyTestGateUnchanged={1}' -f `
    [bool]$script:C192MultiCompanyNativeMasterMode,[bool]$script:C156MasterTestGate) -ForegroundColor Green

function Get-C156TrustedFiscalMasterRows {
    param($Data,[string]$InstanceId,[string]$CompanyCode)
    if(-not (Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode)){
        throw 'C192 unknown instance/company. Nothing posted.'
    }
    if(-not (Get-Command 'Get-BusyCloudFastConfigDbContext' -CommandType Function -ErrorAction SilentlyContinue)){
        throw 'C192 fiscal database resolver unavailable.'
    }
    $codes=New-Object 'System.Collections.Generic.HashSet[int]'
    $itemCount=0; $sundryCount=0
    foreach($item in @($Data.items)){
        if($null -eq $item -or [string]::IsNullOrWhiteSpace([string]$item.itemName)){continue}
        if([int]$item.itemCode -le 0){throw 'C192 current fiscal item master code missing.'}
        [void]$codes.Add([int]$item.itemCode);$itemCount++
    }
    foreach($bs in @($Data.billSundries)){
        if($null -eq $bs -or [string]::IsNullOrWhiteSpace([string]$bs.name)){continue}
        if([int]$bs.masterCode -le 0){throw 'C192 current fiscal Bill Sundry master code missing.'}
        [void]$codes.Add([int]$bs.masterCode);$sundryCount++
    }
    if($itemCount -lt 1 -or $sundryCount -lt 1){throw 'C192 requires items and Bill Sundries.'}
    # The only dynamically concatenated part is a set of strictly parsed integers.
    $sqlCodes=(@($codes|ForEach-Object{[string][int]$_}) -join ',')
    $saleType=([string]$Data.saleType).Trim()
    if([string]::IsNullOrWhiteSpace($saleType) -or $saleType.Length -gt 255){throw 'C192 Sales Type missing or invalid.'}
    $ctx=$null;$cmd=$null;$reader=$null
    try{
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($null -eq $ctx -or $null -eq $ctx.connection -or [int]$ctx.dbType -notin @(0,1)){
            throw 'C192 active fiscal connection unavailable.'
        }
        $conn=$ctx.connection
        if($conn.State -ne [System.Data.ConnectionState]::Open){throw 'C192 fiscal connection is not open.'}
        $isSql=([int]$ctx.dbType -eq 1)
        if($isSql -and ([string]$conn.Database) -ine ([string]$ctx.database)){
            throw 'C192 SQL connection is not the selected fiscal database.'
        }
        $cmd=$conn.CreateCommand();$cmd.CommandTimeout=20
        $whereName=if($isSql){'LTRIM(RTRIM([Name]))=@SaleType'}else{'Trim([Name])=?'}
        $cmd.CommandText=('SELECT [Code],[Name],[MasterType],[I1],[I2],[I3],[I5],[I7],'+
            '[B1],[B2],[B7],[CM1],[CM2],[CM3],[BlockedMaster],[DeactiveMaster] '+
            'FROM [Master1] WHERE [MasterType]=2 OR [Code] IN ('+$sqlCodes+') '+
            'OR ([MasterType]=13 AND '+$whereName+')')
        $p=$cmd.CreateParameter();$p.ParameterName='@SaleType';$p.Value=$saleType
        [void]$cmd.Parameters.Add($p)
        $reader=$cmd.ExecuteReader();$rows=@()
        while($reader.Read()){
            $row=@{}
            foreach($field in @('Code','Name','MasterType','I1','I2','I3','I5','I7','B1','B2','B7','CM1','CM2','CM3','BlockedMaster','DeactiveMaster')){
                $v=$reader[$field]
                if($v -is [System.DBNull]){
                    if($field -in @('Code','Name','MasterType')){throw ('C192 current fiscal master missing '+$field)}
                    $v=0
                }
                if($field -eq 'Name'){$row[$field]=[string]$v}
                elseif($field -in @('B1','B2','B7','BlockedMaster','DeactiveMaster')){$row[$field]=[bool]$v}
                else{$row[$field]=[int]$v}
            }
            $rows+=,$row
        }
        return @($rows)
    }finally{
        if($reader){$reader.Close();$reader.Dispose()}
        if($cmd){$cmd.Dispose()}
        if($ctx -and $ctx.connection){$ctx.connection.Dispose()}
    }
}

function Resolve-C158SaleIncomeFromFiscalRows {
    param([object[]]$FiscalRows,[string]$SaleType)
    $wanted=([string]$SaleType).Trim()
    if([string]::IsNullOrWhiteSpace($wanted)) {throw 'C158 Sales Type cannot be blank.'}
    $matches=@($FiscalRows | Where-Object {
        [int](Get-C154Setting $_ 'MasterType') -eq 13 -and
        ([string](Get-C154Setting $_ 'Name')).Trim().Equals($wanted,[System.StringComparison]::OrdinalIgnoreCase)
    })
    if($matches.Count -ne 1){throw 'C158 Sales Type must resolve to exactly one current fiscal MasterType 13 master.'}
    $saleMaster=$matches[0]
    Assert-C154ActiveMaster -Master $saleMaster -ExpectedType 13
    $incomeCode=[int](Get-C154Setting $saleMaster 'CM1')
    if($incomeCode -le 0){throw 'C158 Sales Type lacks a configured income ledger (CM1).'}
    $income=@($FiscalRows | Where-Object {[int](Get-C154Setting $_ 'Code') -eq $incomeCode -and
        [int](Get-C154Setting $_ 'MasterType') -eq 2})
    if($income.Count -ne 1){throw 'C158 selected Sales income account is missing or ambiguous in fiscal database.'}
    Assert-C154ActiveMaster -Master $income[0] -ExpectedType 2
    return $incomeCode
}

function Get-C156MasterDrivenContext {
    param($Data,[string]$InstanceId,[string]$CompanyCode,[bool]$OfflineSyncSale=$false)
    if(-not (Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode)){return $null}
    if([int]$Data.vchType -ne 9 -or @($Data.billSundries|Where-Object{$null -ne $_}).Count -eq 0){return $null}
    # The rest are voucher-shape/integrity limits; none are Bill Sundry
    # code/name allowlists. An unmodelled shape must not be silently posted.
    if($null -ne $Data.settlements -or $null -ne $Data.linkedOrder -or
       @($Data.linkedChallans|Where-Object{$null -ne $_}).Count -gt 0){
        throw 'C192 linked/settled Sale requires a corresponding native accounting model.'
    }
    if([int]$Data.inputType -notin @(0,1) -or ([string]$Data.type).Trim() -notin @('','Direct')){
        throw 'C192 only Direct Sales are currently modelled.'
    }
    $refs=@($Data.refEntries|Where-Object{$null -ne $_})
    if($refs.Count -gt 1 -or ($refs.Count -eq 1 -and [int](Get-C154Setting $refs[0] 'refType') -ne 1)){
        throw 'C192 split/adjusted references require a separate native model.'
    }
    foreach($it in @($Data.items|Where-Object{$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)})){
        if([decimal]$it.discVal -ne 0 -or [bool]$it.enteredInAltUnit -or
           (([string]$it.conFactor).Trim() -notin @('','1','1.0','1.00')) -or
           (([string]$it.altQtyConFactor).Trim() -notin @('','1','1.0','1.00'))){
            throw 'C192 item discount/alternative unit conversion needs an explicit native calculation model.'
        }
    }
    $rows=@(Get-C156TrustedFiscalMasterRows -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode)
    $catalog=New-C154Catalog -MasterRows $rows
    $parties=@($rows|Where-Object{[int]$_.MasterType -eq 2 -and
        ([string]$_.Name).Trim().Equals(([string]$Data.party).Trim(),[System.StringComparison]::OrdinalIgnoreCase)})
    if($parties.Count -ne 1){throw 'C192 party does not uniquely resolve in the selected fiscal database.'}
    $partyCode=[int]$parties[0].Code
    $incomeCode=Resolve-C158SaleIncomeFromFiscalRows -FiscalRows $rows -SaleType ([string]$Data.saleType)
    $plan=New-C154MasterDrivenSalePlan -Data $Data -FiscalMasterRows $rows `
        -PartyCode $partyCode -IncomeCode $incomeCode -C186Experiment -C187SpecialExperiment
    Assert-C159AutomaticNewReference -Data $Data -ExpectedAmount ([decimal]$plan.Net)
    if($null -eq $plan -or -not [bool]$plan.MasterDriven -or
       [bool]$plan.NativeWriteAuthorized -or ([string]$plan.Version) -cne 'C154'){
        throw 'C192 accounting plan invalid.'
    }
    # C193: multiple selected native sundries may point at the SAME ledger.
    # Group those entries by native ledger code while preserving the original
    # total amount and first-seen ledger order. Never use a code/name whitelist.
    $accounts=@{}; $sums=@{}; $ordered=New-Object 'System.Collections.Generic.List[int]'
    foreach($a in @($plan.Accounting)){
        $code=[int]$a.Code
        if(-not $catalog.ByCode.ContainsKey($code)){throw 'C193 selected native accounting ledger is missing.'}
        Assert-C154ActiveMaster -Master $catalog.ByCode[$code] -ExpectedType 2
        if(-not $sums.ContainsKey($code)){$sums[$code]=[decimal]0;[void]$ordered.Add($code)}
        $sums[$code]+=[decimal]$a.Amount
        $accounts[$code]=([string](Get-C154Setting $catalog.ByCode[$code] 'Name')).Trim()
    }
    $merged=@(foreach($code in $ordered){
        # A zero net ledger is omitted, not rejected by a sundry whitelist.
        if([decimal]$sums[$code] -ne [decimal]0){
            @{Code=[int]$code; Amount=[decimal]$sums[$code]}
        }
    })
    $plan.Accounting=$merged
    $fiscal=$null
    try{
        $fiscal=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($null -eq $fiscal -or [int]$fiscal.dbType -notin @(0,1)){
            throw 'C192 current fiscal database verification failed.'
        }
        $fiscalDb=[string]$fiscal.database; $sql=([int]$fiscal.dbType -eq 1)
        if([string]::IsNullOrWhiteSpace($fiscalDb)){throw 'C192 fiscal identity missing.'}
    }finally{if($fiscal -and $fiscal.connection){$fiscal.connection.Dispose()}}
    return @{Profile='C156_MASTER_DRIVEN_NATIVE_CANDIDATE';Plan=$plan;AccountNames=$accounts;
        C186Experiment=$true;C187LiveExperiment=(-not $OfflineSyncSale);
        NativeWriteAuthorized=$true;VerifiedDatabase=$fiscalDb;
        VerifiedDbType=$(if($sql){1}else{0});VerifiedCompany=$CompanyCode;
        VerifiedInstance=$InstanceId;ReferenceAmount=[decimal]$plan.NativeHeaderAmount;
        MasterSnapshotHashes=@($plan.Sundries|ForEach-Object{$_.Fingerprint})}
}

function Build-C156SundriesXml {
    param($Context)
    if(-not [bool]$Context.NativeWriteAuthorized -or
       [string]$Context.Profile -cne 'C156_MASTER_DRIVEN_NATIVE_CANDIDATE') {throw 'C156 sundry XML authorization missing.'}
    $xml='<BillSundries>'; $index=0; $culture=[System.Globalization.CultureInfo]::InvariantCulture
    foreach($row in @($Context.Plan.Sundries)) {
        $index++
        $name=[System.Security.SecurityElement]::Escape([string]$row.Name)
        $amount=([decimal]$row.Amount).ToString('0.00',$culture)
        $xml+="<BSDetail><SrNo>$index</SrNo><BSName>$name</BSName><Amt>$amount</Amt>"
        # C194: emit percentage tags only when there is a genuine, coherent
        # percentage entry. An amount-only row must stay amount-only in XML.
        if([bool]$row.EmitPercentFields){
            $rate=([decimal]$row.Percent).ToString('0.####',$culture)
            $base=([decimal]$Context.Plan.ItemGross).ToString('0.00',$culture)
            $xml+="<PercentVal>$rate</PercentVal><PercentOperatedOn>$base</PercentOperatedOn>"
        }
        $xml+='</BSDetail>'
    }
    return ($xml+'</BillSundries>')
}

function Build-C156AccountingXml {
    param($Context,[decimal]$ActualNet)
    if(-not [bool]$Context.NativeWriteAuthorized -or
       [string]$Context.Profile -cne 'C156_MASTER_DRIVEN_NATIVE_CANDIDATE' -or
       [math]::Abs(([decimal]$Context.Plan.Net)-$ActualNet) -gt [decimal]0.005){throw 'C156 ledger context or net mismatch.'}
    $xml='<AccEntries>'; $sum=[decimal]0; $culture=[System.Globalization.CultureInfo]::InvariantCulture
    foreach($row in @($Context.Plan.Accounting)) {
        $code=[int]$row.Code; $amount=[decimal]$row.Amount
        if(-not $Context.AccountNames.ContainsKey($code) -or $amount -eq 0){throw 'C156 accounting row unresolved.'}
        $name=[System.Security.SecurityElement]::Escape([string]$Context.AccountNames[$code])
        $type=if($amount -lt 0){1}else{2}
        $amt=$amount.ToString('0.00',$culture)
        $xml+="<AccDetail><AccountName>$name</AccountName><AmountType>$type</AmountType><AmtMainCur>$amt</AmtMainCur></AccDetail>"
        $sum+=$amount
    }
    if([math]::Abs($sum) -gt [decimal]0.005){throw 'C156 unbalanced XML accounting rows.'}
    return ($xml+'</AccEntries>')
}


# C159: Validate browser intent, but NEVER trust its reference for native XML.
# This function performs no SQL, COM or save. C156 XML always emits exactly
# one native New Reference using final backend-selected voucher number and Net.
function Assert-C159AutomaticNewReference {
    param($Data,[decimal]$ExpectedAmount)
    $refs=@($Data.refEntries | Where-Object { $null -ne $_ })
    if($refs.Count -eq 0) { return }
    if($refs.Count -ne 1) { throw 'C159 only one automatic New Reference is supported.' }
    $ref=$refs[0]
    if([int](Get-C154Setting $ref 'srNo') -ne 1 -or
       [int](Get-C154Setting $ref 'refType') -ne 1) {
        throw 'C159 only row 1 / Method 1 (New Reference) is supported.'
    }
    $submittedNo=([string](Get-C154Setting $ref 'refNo')).Trim()
    $draftNo=([string](Get-C154Setting $Data 'vchNo')).Trim()
    # An offline provisional number may be reassigned by C76, which rewrites
    # only its automatic New Reference before calling Create-Voucher.
    # Empty/AUTO are existing C76 auto-placeholder conventions.
    if($submittedNo -cne $draftNo -and $submittedNo -cne 'AUTO' -and
       -not [string]::IsNullOrWhiteSpace($submittedNo)) {
        throw 'C159 a custom or stale New Reference number cannot be overridden.'
    }
    $amount=ConvertTo-C154Decimal (Get-C154Setting $ref 'amount') 'New Reference amount'
    if($amount -ne $ExpectedAmount){
        throw ('C159 submitted New Reference amount differs from master-driven net: expected ' +
            $ExpectedAmount.ToString('0.00',[System.Globalization.CultureInfo]::InvariantCulture))
    }
    $refDate=([string](Get-C154Setting $ref 'dueDate')).Trim()
    $voucherDate=([string](Get-C154Setting $Data 'date')).Trim()
    if($refDate -and $refDate -cne $voucherDate){
        throw 'C159 custom New Reference due date cannot be overridden.'
    }
}
