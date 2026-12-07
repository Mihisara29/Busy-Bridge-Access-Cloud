# 05-xml-accounting.ps1
# Extracted from vouchers.ps1. Keep functions behavior-compatible with the monolith.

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
    param($items, [string]$PartyName, [double]$TotalAmt,[int]$VchType, $Settlements)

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


# Feature 2D: trusted fiscal master lookup and validation helpers.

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
    if([bool](Get-C154Setting $Master 'BlockedMaster') -or [bool](Get-C154Setting $Master 'DeactiveMaster')) { throw 'C154 inactive/blocked master cannot be posted.' }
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

# Feature 2E: EXPERIMENTAL native-master posting-rule resolver; not activated for LIVE/LOCAL writes.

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

# Feature 2F: dormant C156 Sales XML builders; no LIVE/LOCAL posting path enabled.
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

# Feature 2H: dormant C159 automatic New Reference validation helper; no posting path enabled.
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
