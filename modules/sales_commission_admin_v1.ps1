# C56: Admin ledger operations without changing or creating SQL/Access tables.
# Uses BusyCloudCommissionEntry, BusyCloudCommissionSettlementEntry,
# BusyCloudCommissionAudit, and native BUSY tables for independent readback.
# Only Super User routes may call these functions. Never changes native BUSY vouchers.

# C57: Dates are sent as ISO-8601 TEXT, not PowerShell 5.1's /Date(ms)/ JSON values.
# Date-only native BUSY voucher fields retain the calendar date saved in that fiscal DB.
function ConvertTo-BCCommissionLedgerDate {
    param($Value,[switch]$WithTime)
    if($null -eq $Value -or $Value -is [DBNull] -or [string]::IsNullOrWhiteSpace([string]$Value)){return $null}
    try {
        $dt=if($Value -is [datetime]){$Value}else{[datetime]::Parse([string]$Value,[System.Globalization.CultureInfo]::InvariantCulture)}
        $pattern=if($WithTime){'yyyy-MM-ddTHH:mm:ss'}else{'yyyy-MM-dd'}
        return $dt.ToString($pattern,[System.Globalization.CultureInfo]::InvariantCulture)
    } catch {return $null}
}

# Read only, never infers a Receipt voucher number from AutoVchNo or BusyWeb narration.
# Chunked parameterized lookup works with both SQL Server and Access/Jet fiscal databases.
function Get-BCCommissionNativeHeadersC57 {
    param($Context,[int[]]$Codes)
    $found=@{}
    $distinct=@($Codes | Where-Object {$_ -gt 0} | Sort-Object -Unique)
    for($start=0;$start -lt $distinct.Count;$start+=100){
        $last=[math]::Min($start+99,$distinct.Count-1)
        $batch=@($distinct[$start..$last])
        $parameters=@(for($i=0;$i -lt $batch.Count;$i++){'@p'+$i})
        $sql='SELECT VchCode,VchType,VchNo,[Date] FROM Tran1 WHERE VchType IN (9,14) AND VchCode IN ('+($parameters -join ',')+')'
        foreach($header in @(Get-BCCommissionRows -Context $Context -Sql $sql -Values ([object[]]$batch))){
            $key=('{0}:{1}' -f [int]$header.VchType,[int]$header.VchCode)
            if($found.ContainsKey($key)){throw "Ambiguous native voucher identity: $key"}
            $found[$key]=$header
        }
    }
    return ,$found
}

function Get-BCCommissionPdcLifecycleC57 {
    param($Context,[int[]]$Codes)
    $found=@{}
    if([int]$Context.dbType -ne 1){return ,$found}
    if(-not (Test-WebApprovalTableExists -Connection $Context.connection -DbType 1 -TableName 'BusyCloudCommissionReceiptLifecycle')){return ,$found}
    $distinct=@($Codes | Where-Object {$_ -gt 0} | Sort-Object -Unique)
    for($start=0;$start -lt $distinct.Count;$start+=100){
        $last=[math]::Min($start+99,$distinct.Count-1)
        $batch=@($distinct[$start..$last])
        $parameters=@(for($i=0;$i -lt $batch.Count;$i++){'@p'+$i})
        $sql='SELECT ReceiptVchCode,OriginState,CurrentState,DatePolicyConfirmed,EffectiveSettlementDate FROM BusyCloudCommissionReceiptLifecycle WHERE ReceiptVchCode IN ('+($parameters -join ',')+')'
        foreach($entry in @(Get-BCCommissionRows -Context $Context -Sql $sql -Values ([object[]]$batch))){
            $key=[string]([int]$entry.ReceiptVchCode)
            if($found.ContainsKey($key)){throw "Ambiguous PDC lifecycle identity: $key"}
            $found[$key]=$entry
        }
    }
    return ,$found
}

function Get-BCCommissionAdminLedger {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)) {throw 'Commission storage is not initialized.'}
        $max=5000
        $all=New-Object System.Collections.ArrayList
        $legacy=@(Get-BCCommissionRows -Context $ctx -Sql @"
SELECT TOP $max EntryId,SaleVchCode,SaleVoucherNo,SaleDate,SalesRefCode,SalesRefName,
 SaleAmount,SettlementDate,AppliedRateBps,CommissionAmount,Status,[Mode],CreatedAt
FROM BusyCloudCommissionEntry ORDER BY CreatedAt DESC
"@)
        foreach($r in $legacy){
            $r['EntryKind']='LEGACY';$r['RowKey']='legacy-'+[string]$r.EntryId
            $r['ReceiptVchCode']=$null;$r['EligibleAmount']=$r.SaleAmount
            $r['UpdatedAt']=$r.CreatedAt
            [void]$all.Add($r)
        }
        $installCount=0
        if(Test-BCCommissionSettlementSchema -Context $ctx){
            $rows=@(Get-BCCommissionRows -Context $ctx -Sql @"
SELECT TOP $max EntryId,SaleVchCode,SaleVoucherNo,SaleDate,SalesRefCode,SalesRefName,
 SaleAmount,ReceiptVchCode,ReceiptDate,ReceiptAmount,EligibleAmount,DaysToSettle,
 AppliedRateBps,CommissionAmount,Status,CreatedAt,UpdatedAt
FROM BusyCloudCommissionSettlementEntry ORDER BY CreatedAt DESC
"@)
            $installCount=$rows.Count
            foreach($r in $rows){
                $r['EntryKind']='INSTALLMENT';$r['RowKey']='installment-'+[string]$r.EntryId
                $r['Mode']='TIME_TIER';$r['SettlementDate']=$r.ReceiptDate
                [void]$all.Add($r)
            }
        }

        # C57: Enrich commission snapshots from the actual native voucher header.
        # No SQL mutation and no schema assumptions about legacy Access/BDS customers.
        $voucherCodes=New-Object System.Collections.ArrayList
        $receiptCodes=New-Object System.Collections.ArrayList
        foreach($r in $all){
            if([int]$r.SaleVchCode -gt 0){[void]$voucherCodes.Add([int]$r.SaleVchCode)}
            if($null -ne $r.ReceiptVchCode -and [int]$r.ReceiptVchCode -gt 0){
                [void]$voucherCodes.Add([int]$r.ReceiptVchCode)
                [void]$receiptCodes.Add([int]$r.ReceiptVchCode)
            }
        }
        $native=Get-BCCommissionNativeHeadersC57 -Context $ctx -Codes ([int[]]@($voucherCodes.ToArray()))
        $lifecycle=Get-BCCommissionPdcLifecycleC57 -Context $ctx -Codes ([int[]]@($receiptCodes.ToArray()))
        foreach($r in $all){
            $saleKey='9:'+([int]$r.SaleVchCode)
            $r['SaleDate']=if($native.ContainsKey($saleKey)){
                ConvertTo-BCCommissionLedgerDate $native[$saleKey]['Date']
            }else{
                ConvertTo-BCCommissionLedgerDate $r['SaleDate']
            }
            $r['CreatedAt']=ConvertTo-BCCommissionLedgerDate $r['CreatedAt'] -WithTime
            $r['UpdatedAt']=ConvertTo-BCCommissionLedgerDate $r['UpdatedAt'] -WithTime
            $r['SettlementDate']=ConvertTo-BCCommissionLedgerDate $r['SettlementDate']
            $r['ReceiptDate']=$null
            $r['ReceiptVoucherNo']=$null
            $r['RegularizedDate']=$null
            $r['RegularizationState']='NO_RECEIPT'
            $r['ReceiptReadback']='NOT_APPLICABLE'
            if($null -ne $r.ReceiptVchCode -and [int]$r.ReceiptVchCode -gt 0){
                $receiptKey='14:'+([int]$r.ReceiptVchCode)
                if($native.ContainsKey($receiptKey)){
                    $receipt=$native[$receiptKey]
                    $r['ReceiptVoucherNo']=([string]$receipt.VchNo).Trim()
                    $r['ReceiptDate']=ConvertTo-BCCommissionLedgerDate $receipt['Date']
                    $r['ReceiptReadback']='VERIFIED_NATIVE'
                }else{
                    $r['ReceiptReadback']='NATIVE_HEADER_MISSING'
                }
                $r['RegularizationState']='UNKNOWN'
                $lifeKey=[string]([int]$r.ReceiptVchCode)
                if($lifecycle.ContainsKey($lifeKey)){
                    $life=$lifecycle[$lifeKey]
                    if([string]$life.OriginState -eq 'PDC_OBSERVED'){
                        $r['RegularizationState']='PDC_PENDING'
                        if([string]$life.CurrentState -eq 'REGULAR' -and
                           [int]$life.DatePolicyConfirmed -eq 1 -and
                           $null -ne $life.EffectiveSettlementDate){
                            $r['RegularizedDate']=ConvertTo-BCCommissionLedgerDate $life.EffectiveSettlementDate
                            if($r['RegularizedDate']){$r['RegularizationState']='PDC_VERIFIED'}
                        }
                    }elseif([string]$life.OriginState -eq 'REGULAR_CREATED'){
                        $r['RegularizationState']='NOT_PDC'
                    }
                }
            }
        }
        return @{success=$true;data=@{entries=@($all.ToArray());truncated=($legacy.Count -ge $max -or $installCount -ge $max);maxPerSource=$max;database=[string]$ctx.database}}
    } catch {return @{success=$false;error=$_.Exception.Message}}
    finally {Close-WebApprovalDbContext -Context $ctx}
}

function Get-BCCommissionAdminHistory {
    param([string]$InstanceId,[string]$CompanyCode,[int]$SaleVchCode,[string]$EntryId)
    $ctx=$null
    try {
        if($SaleVchCode -le 0 -or $EntryId -notmatch '^[0-9a-fA-F-]{36}$'){throw 'A valid commission entry must be selected.'}
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        $rows=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT TOP 300 Action,DetailJson,Actor,EventAt FROM BusyCloudCommissionAudit
WHERE SaleVchCode=@p0 ORDER BY EventAt DESC
'@ -Values @($SaleVchCode))
        $out=New-Object System.Collections.ArrayList
        foreach($row in $rows){
            $detail=$null
            try {$detail=ConvertFrom-Json -InputObject ([string]$row.DetailJson) -ErrorAction Stop}catch{}
            # Historical events may be Sale-level. Admin events must match this EntryId.
            if(([string]$row.Action).StartsWith('COMMISSION_ADMIN_')){
                if($null -eq $detail -or [string]$detail.entryId -ine $EntryId){continue}
            }
            [void]$out.Add(@{action=[string]$row.Action;actor=[string]$row.Actor;at=$row.EventAt;detail=$detail})
        }
        return @{success=$true;data=@($out.ToArray())}
    }catch{return @{success=$false;error=$_.Exception.Message}}
    finally {Close-WebApprovalDbContext -Context $ctx}
}

function Test-BCCommissionAdminNativeEligibility {
    param($Context,$Entry,[string]$Kind,$Transaction,[bool]$HasLifecycle=$false)
    $sale=@(Get-BCCommissionRows -Context $Context -Transaction $Transaction -Sql @'
SELECT VchCode,ApprovalStatus,Cancelled,VchCancelled FROM Tran1
WHERE VchType=9 AND VchCode=@p0
'@ -Values @([int]$Entry.SaleVchCode))
    if($sale.Count -ne 1 -or [int]$sale[0].Cancelled -ne 0 -or [int]$sale[0].VchCancelled -ne 0 -or [int]$sale[0].ApprovalStatus -notin @(0,1)) {
        throw 'Native Sale is missing, cancelled, or not approved. Cannot release.'
    }
    if($Kind -eq 'INSTALLMENT'){
        $receiptCode=[int]$Entry.ReceiptVchCode
        $receipt=@(Get-BCCommissionRows -Context $Context -Transaction $Transaction -Sql @'
SELECT VchCode,ApprovalStatus,Cancelled,VchCancelled FROM Tran1
WHERE VchType=14 AND VchCode=@p0
'@ -Values @($receiptCode))
        if($receipt.Count -ne 1 -or [int]$receipt[0].Cancelled -ne 0 -or [int]$receipt[0].VchCancelled -ne 0 -or [int]$receipt[0].ApprovalStatus -notin @(0,1)) {
            throw 'Native Receipt is missing, cancelled, or not approved. Cannot release.'
        }
        $notRegular=Get-BCCommissionScalar -Context $Context -Transaction $Transaction -Sql @'
SELECT COUNT(*) FROM Tran2 WHERE VchCode=@p0 AND VchType=14 AND (RecType IS NULL OR RecType<>1)
'@ -Values @($receiptCode)
        $posting=Get-BCCommissionScalar -Context $Context -Transaction $Transaction -Sql @'
SELECT COUNT(*) FROM Tran2 WHERE VchCode=@p0 AND VchType=14 AND RecType=1
'@ -Values @($receiptCode)
        if([int]$posting -le 0 -or [int]$notRegular -ne 0){throw 'Native Receipt is not fully Regular. Cannot release.'}
        # For lifecycle-enabled SQL customers, validate PDC conversion provenance.
        if([int]$Context.dbType -eq 1 -and $HasLifecycle){
            $life=@(Get-BCCommissionRows -Context $Context -Transaction $Transaction -Sql @'
SELECT OriginState,CurrentState,DatePolicyConfirmed,EffectiveSettlementDate
FROM BusyCloudCommissionReceiptLifecycle WHERE ReceiptVchCode=@p0
'@ -Values @($receiptCode))
            if($life.Count -ne 1){throw 'Lifecycle evidence missing. Cannot release.'}
            if([string]$life[0].CurrentState -cne 'REGULAR' -or [int]$life[0].DatePolicyConfirmed -ne 1 -or $null -eq $life[0].EffectiveSettlementDate){
                throw 'Receipt lifecycle not verified as Regular. Cannot release.'
            }
            if([string]$life[0].OriginState -ceq 'PDC_OBSERVED'){
                $evidence=Get-BCCommissionScalar -Context $Context -Transaction $Transaction -Sql @'
SELECT COUNT(*) FROM BusyCloudCommissionReceiptConversionEvidence
WHERE ReceiptVchCode=@p0 AND FinancialParityConfirmed=1
'@ -Values @($receiptCode)
                if([int]$evidence -ne 1){throw 'Verified PDC conversion evidence missing. Cannot release.'}
            }
        }
    }
}

function Invoke-BCCommissionAdminAction {
    param($Data,[string]$Actor,[string]$InstanceId,[string]$CompanyCode)
    $ctx=$null;$tx=$null
    try {
        $action=([string]$Data.action).Trim().ToUpperInvariant()
        $kind=([string]$Data.entryKind).Trim().ToUpperInvariant()
        $id=([string]$Data.entryId).Trim()
        $reason=([string]$Data.reason).Trim()
        $expected=([string]$Data.expectedStatus).Trim().ToUpperInvariant()
        if($action -notin @('HOLD','RELEASE','VOID','RESTORE','NOTE')){throw 'Unsupported administration action.'}
        if($kind -notin @('LEGACY','INSTALLMENT')){throw 'Unsupported entry type.'}
        $guid=[guid]::Empty
        if(-not [guid]::TryParse($id,[ref]$guid)){throw 'Invalid entry identifier.'}
        if($reason.Length -lt 10 -or $reason.Length -gt 500){throw 'Reason must be 10 to 500 characters.'}
        if([string]::IsNullOrWhiteSpace($Actor)){throw 'Authenticated administrator identity is required.'}
        if($expected -notin @('EARNED','ON_HOLD','VOIDED')){throw 'Refresh and select a current commission row.'}
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){throw 'Commission tables are unavailable.'}
        if($kind -eq 'INSTALLMENT' -and -not (Test-BCCommissionSettlementSchema -Context $ctx)){throw 'Installment table unavailable.'}
        $table=if($kind -eq 'INSTALLMENT'){'BusyCloudCommissionSettlementEntry'}else{'BusyCloudCommissionEntry'}
        $hasLifecycle=([int]$ctx.dbType -eq 1 -and (Test-WebApprovalTableExists -Connection $ctx.connection -DbType 1 -TableName 'BusyCloudCommissionReceiptLifecycle'))
        $level=if([int]$ctx.dbType -eq 1){[System.Data.IsolationLevel]::Serializable}else{[System.Data.IsolationLevel]::ReadCommitted}
        $tx=$ctx.connection.BeginTransaction($level)
        $row=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql "SELECT * FROM $table WHERE EntryId=@p0" -Values @($id))
        if($row.Count -ne 1){throw 'Entry not found. Refresh the table.'}
        $entry=$row[0]
        $before=[string]$entry.Status
        if($before -cne $expected){throw 'Commission changed since you opened it. Refresh and retry.'}
        if($before -eq 'REVERSED'){throw 'Automatic reversal is immutable; open the original Sale/Receipt to reconcile.'}
        $after=$before
        switch($action){
            'HOLD' {if($before -ne 'EARNED'){throw 'Only earned entries can be put on hold.'};$after='ON_HOLD'}
            'RELEASE' {if($before -ne 'ON_HOLD'){throw 'Only held entries can be released.'};Test-BCCommissionAdminNativeEligibility -Context $ctx -Entry $entry -Kind $kind -Transaction $tx -HasLifecycle $hasLifecycle;$after='EARNED'}
            'VOID' {if($before -notin @('EARNED','ON_HOLD')){throw 'Only active entries can be voided.'};$after='VOIDED'}
            'RESTORE' {if($before -ne 'VOIDED'){throw 'Only voided entries can be restored.'};$after='ON_HOLD'}
            'NOTE' { }
        }
        if($after -cne $before){
            $now=[datetime]::UtcNow
            $sql=if($kind -eq 'INSTALLMENT'){
                "UPDATE $table SET Status=@p0,UpdatedAt=@p1 WHERE EntryId=@p2 AND Status=@p3"
            } else {"UPDATE $table SET Status=@p0 WHERE EntryId=@p1 AND Status=@p2"}
            $v=if($kind -eq 'INSTALLMENT'){@($after,$now,$id,$before)}else{@($after,$id,$before)}
            $changed=Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql $sql -Values $v
            if($changed -ne 1){throw 'Concurrent change detected. No edit was applied.'}
        }
        Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action ('COMMISSION_ADMIN_'+$action) `
          -SaleVchCode ([int]$entry.SaleVchCode) -Actor $Actor -Detail @{
            entryId=$id;entryKind=$kind;reason=$reason;before=$before;after=$after;
            amount=[decimal]$entry.CommissionAmount;rateBps=[int]$entry.AppliedRateBps;
            receiptVchCode=$(if($kind -eq 'INSTALLMENT'){[int]$entry.ReceiptVchCode}else{$null});
            policy='NO_NATIVE_CHANGE_NO_AMOUNT_EDIT'
          }
        $tx.Commit();$tx=$null
        return @{success=$true;data=@{entryId=$id;status=$after;action=$action;message='Admin action applied and audited.'}}
    }catch{return @{success=$false;error=$_.Exception.Message}}
    finally {if($tx){try{$tx.Rollback()}catch{};$tx.Dispose()};Close-WebApprovalDbContext -Context $ctx}
}
