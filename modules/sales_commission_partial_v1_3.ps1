# BusyCloud partial-installment commission v1.3. Loaded AFTER sales_commission.ps1
# by the existing Main API. NO worker; NO native BUSY table mutations.
# All new data resides in the selected COMPANY FINANCIAL-YEAR database.
# Preserve the v1.2 FIXED-rate implementation unchanged.
# Validated source baseline: BusyCloud Sales Commission v1.1 + event-driven v1.2.

$script:BCCommissionV13LegacySync = (Get-Command Sync-BCCommissionSale -CommandType Function).ScriptBlock
$script:BCCommissionV13LegacyEntries = (Get-Command Get-BCCommissionEntries -CommandType Function).ScriptBlock

function Test-BCCommissionSettlementSchema {
    param($Context)
    return [bool](Test-WebApprovalTableExists -Connection $Context.connection -DbType ([int]$Context.dbType) -TableName 'BusyCloudCommissionSettlementEntry')
}
function Get-BCCommissionSettlementSchemaStatus {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        return @{success=$true;data=@{installed=(Test-BCCommissionSettlementSchema -Context $ctx);database=$ctx.database;scope='FISCAL'}}
    } catch {return @{success=$false;error=$_.Exception.Message}}
    finally { Close-WebApprovalDbContext -Context $ctx }
}
function Initialize-BCCommissionSettlementSchema {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)) {throw 'Initialize the existing four commission tables first.'}
        if(Test-BCCommissionSettlementSchema -Context $ctx) {
            # Older interrupted Access migrations might have created the table
            # without its uniqueness index. Retry that index explicitly.
            if([int]$ctx.dbType -eq 0){
                $indexFound=$false
                try {
                    $schema=$ctx.connection.GetSchema('Indexes')
                    foreach($row in $schema.Rows){
                        if([string]$row['INDEX_NAME'] -eq 'UX_BCCSE_Source'){$indexFound=$true;break}
                    }
                }catch{throw 'Cannot verify the Access settlement uniqueness index.'}
                if(-not $indexFound){
                    [void](Invoke-BCCommissionSql -Context $ctx -Sql 'CREATE UNIQUE INDEX UX_BCCSE_Source ON BusyCloudCommissionSettlementEntry (SaleVchCode,ReceiptVchCode,RefCode,MasterCode1)')
                }
            }
            return @{success=$true;data=@{installed=$true;alreadyExisted=$true;database=$ctx.database;scope='FISCAL'}}
        }
        $ddl = if([int]$ctx.dbType -eq 1) { @'
CREATE TABLE dbo.BusyCloudCommissionSettlementEntry (
 EntryId NVARCHAR(36) NOT NULL PRIMARY KEY,
 SaleVchCode INT NOT NULL, ReceiptVchCode INT NOT NULL,
 RefCode INT NOT NULL, MasterCode1 INT NOT NULL,
 SaleVoucherNo NVARCHAR(100) NOT NULL, SaleDate DATETIME2 NOT NULL,
 ReceiptDate DATETIME2 NOT NULL, SalesRefCode INT NOT NULL,
 SalesRefName NVARCHAR(200) NOT NULL, SaleAmount DECIMAL(19,4) NOT NULL,
 ReceiptAmount DECIMAL(19,4) NOT NULL, EligibleAmount DECIMAL(19,4) NOT NULL,
 DaysToSettle INT NOT NULL, PolicyRevision INT NOT NULL,
 AppliedRateBps INT NOT NULL, CommissionAmount DECIMAL(19,4) NOT NULL,
 Status NVARCHAR(20) NOT NULL, CreatedAt DATETIME2 NOT NULL, UpdatedAt DATETIME2 NOT NULL,
 CONSTRAINT UX_BCCSE_Source UNIQUE (SaleVchCode,ReceiptVchCode,RefCode,MasterCode1)
)
'@ } else { @'
CREATE TABLE [BusyCloudCommissionSettlementEntry] (
 [EntryId] TEXT(36) NOT NULL,
 [SaleVchCode] INTEGER NOT NULL, [ReceiptVchCode] INTEGER NOT NULL,
 [RefCode] INTEGER NOT NULL, [MasterCode1] INTEGER NOT NULL,
 [SaleVoucherNo] TEXT(100) NOT NULL, [SaleDate] DATETIME NOT NULL,
 [ReceiptDate] DATETIME NOT NULL, [SalesRefCode] INTEGER NOT NULL,
 [SalesRefName] TEXT(200) NOT NULL, [SaleAmount] CURRENCY NOT NULL,
 [ReceiptAmount] CURRENCY NOT NULL, [EligibleAmount] CURRENCY NOT NULL,
 [DaysToSettle] INTEGER NOT NULL, [PolicyRevision] INTEGER NOT NULL,
 [AppliedRateBps] INTEGER NOT NULL, [CommissionAmount] CURRENCY NOT NULL,
 [Status] TEXT(20) NOT NULL, [CreatedAt] DATETIME NOT NULL,
 [UpdatedAt] DATETIME NOT NULL,
 CONSTRAINT [PK_BCCSE] PRIMARY KEY ([EntryId])
)
'@ }
        [void](Invoke-BCCommissionSql -Context $ctx -Sql $ddl)
        if([int]$ctx.dbType -eq 0) {
            # Jet requires a separate unique index, protecting against duplicate receipt events.
            [void](Invoke-BCCommissionSql -Context $ctx -Sql 'CREATE UNIQUE INDEX UX_BCCSE_Source ON BusyCloudCommissionSettlementEntry (SaleVchCode,ReceiptVchCode,RefCode,MasterCode1)')
        }
        return @{success=$true;data=@{installed=$true;alreadyExisted=$false;database=$ctx.database;scope='FISCAL'}}
    } catch {return @{success=$false;error=$_.Exception.Message}}
    finally {Close-WebApprovalDbContext -Context $ctx}
}

# Pure function, suitable for local self-tests (no BUSY, SQL or Access connection).
# Events are pre-validated, grouped by one Receipt+Sale reference, and date ordered.
# OriginalRefAmount and SaleAmount cap the commissionable portion independently.
function Get-BCCommissionInstallmentPlan {
    param([decimal]$SaleAmount,[object[]]$References,[object[]]$Events,$Policy,[datetime]$SaleDate,[datetime]$AsOfDate=([datetime]::Today))
    if($SaleAmount -le 0){throw 'Sale amount must be positive.'}
    $refRemaining=@{}
    foreach($r in $References) {
        $key=('{0}|{1}' -f [int]$r.RefCode,[int]$r.MasterCode1)
        if($refRemaining.ContainsKey($key)){throw 'Duplicate original BUSY bill reference; inspection required.'}
        $refRemaining[$key]=[math]::Abs([decimal]$r.Value1)
    }
    if($refRemaining.Count -eq 0){return @{status='NO_BILL_REFERENCES';plan=@()}}
    $saleRemaining=$SaleAmount
    $pendingFuture=0
    $plan=New-Object System.Collections.ArrayList
    $ordered=@($Events | Sort-Object @{Expression={[datetime]$_['ReceiptDate']}},@{Expression={[int]$_['ReceiptVchCode']}},@{Expression={[int]$_['RefCode']}},@{Expression={[int]$_['MasterCode1']}})
    foreach($event in $ordered){
        $refKey=('{0}|{1}' -f [int]$event.RefCode,[int]$event.MasterCode1)
        if(-not $refRemaining.ContainsKey($refKey)){throw 'Receipt references a different Sale.'}
        $paid=[decimal]$event.ReceiptAmount
        if($paid -le 0){return @{status='NEGATIVE_OR_ZERO_ALLOCATION_REVIEW';plan=@()}}
        $receiptDate=([datetime]$event.ReceiptDate).Date
        if($receiptDate -lt $SaleDate.Date){return @{status='SETTLEMENT_BEFORE_SALE_REVIEW';plan=@()}}
        if($receiptDate -gt $AsOfDate.Date){$pendingFuture++;continue} # Future-dated allocation is not earned yet; preserve older earned installments.
        $eligible=[math]::Min($paid,[math]::Min($saleRemaining,$refRemaining[$refKey]))
        if($eligible -lt 0){$eligible=[decimal]0}
        $refRemaining[$refKey]-=$eligible
        $saleRemaining-=$eligible
        if($eligible -le 0){continue} # A receipt entirely in excess does not earn.
        $tier=Get-BCCommissionRateForSettlement -Policy $Policy -SaleDate $SaleDate -SettlementDate $receiptDate
        $commission=[math]::Round(($eligible*[decimal]$tier.rateBps/10000),2,[MidpointRounding]::AwayFromZero)
        [void]$plan.Add(@{
            SaleVchCode=[int]$event.SaleVchCode
            ReceiptVchCode=[int]$event.ReceiptVchCode
            RefCode=[int]$event.RefCode;MasterCode1=[int]$event.MasterCode1
            ReceiptDate=$receiptDate;ReceiptAmount=$paid;EligibleAmount=$eligible
            DaysToSettle=[int]$tier.days;AppliedRateBps=[int]$tier.rateBps
            CommissionAmount=[decimal]$commission
        })
    }
    return @{status='READY';plan=@($plan.ToArray());uncommissioned=$saleRemaining;pendingFuture=$pendingFuture}
}

# BUSYCLOUD_COMMISSION_RECEIPT_GROUPING_V1_3_1
# Get-BCCommissionRows returns hashtables. Group by an explicit composite
# string key instead of Group-Object property names, which can collapse
# unrelated receipt records into one group in Windows PowerShell 5.1.
function ConvertTo-BCCommissionReceiptAllocationEvents {
    param(
        [object[]]$Rows,
        [int]$SaleVchCode,
        [int]$RefCode,
        [int]$MasterCode1
    )
    $buckets = @{}
    foreach($row in @($Rows)) {
        if($null -eq $row) { continue }
        $receiptCode = [int]$row.ReceiptVchCode
        $rowRef = [int]$row.RefCode
        $rowAccount = [int]$row.MasterCode1
        if($receiptCode -le 0 -or $rowRef -ne $RefCode -or $rowAccount -ne $MasterCode1) {
            throw 'Receipt grouping key mismatch or missing ReceiptVchCode.'
        }
        if($null -eq $row.ReceiptDate) { throw 'Receipt grouping encountered a missing date.' }
        $key = '{0}|{1}|{2}' -f $receiptCode,$rowRef,$rowAccount
        $date = ([datetime]$row.ReceiptDate).Date
        $approved = [int]$row.ApprovalStatus
        $cancelled = [int]$row.Cancelled
        $vchCancelled = [int]$row.VchCancelled
        if(-not $buckets.ContainsKey($key)) {
            $buckets[$key] = @{
                SaleVchCode = $SaleVchCode
                ReceiptVchCode = $receiptCode
                RefCode = $rowRef
                MasterCode1 = $rowAccount
                ReceiptDate = $date
                ReceiptAmount = [decimal]0
                ApprovalStatus = $approved
                Cancelled = $cancelled
                VchCancelled = $vchCancelled
            }
        } else {
            $existing = $buckets[$key]
            if([datetime]$existing.ReceiptDate -ne $date -or
                [int]$existing.ApprovalStatus -ne $approved -or
                [int]$existing.Cancelled -ne $cancelled -or
                [int]$existing.VchCancelled -ne $vchCancelled) {
                throw 'Inconsistent metadata on repeated rows for the same Receipt allocation.'
            }
        }
        $buckets[$key].ReceiptAmount = [decimal]$buckets[$key].ReceiptAmount + [decimal]$row.ReceiptAmount
    }
    $result = New-Object System.Collections.ArrayList
    foreach($key in @($buckets.Keys | Sort-Object)) {
        $entry = $buckets[$key]
        if([int]$entry.Cancelled -ne 0 -or [int]$entry.VchCancelled -ne 0) { continue }
        if([int]$entry.ApprovalStatus -eq 2) { continue }
        if([int]$entry.ApprovalStatus -notin @(0,1)) { continue }
        [void]$result.Add(@{
            SaleVchCode = [int]$entry.SaleVchCode
            ReceiptVchCode = [int]$entry.ReceiptVchCode
            RefCode = [int]$entry.RefCode
            MasterCode1 = [int]$entry.MasterCode1
            ReceiptDate = [datetime]$entry.ReceiptDate
            ReceiptAmount = [decimal]$entry.ReceiptAmount
        })
    }
    return $result.ToArray()
}


function Get-BCCommissionSalesRefSnapshot {
    param($Context,[int]$SaleVchCode,[string]$InstanceId,[string]$CompanyCode)
    $fi=$null
    try {
        $fi=Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $fi){throw 'BUSY COM unavailable for Sales Ref verification.'}
        $err='';$xml=''
        try{$xml=$fi.GetVchXML($SaleVchCode,[ref]$err)}catch{$xml=$fi.GetVchXML($SaleVchCode)}
        if([string]::IsNullOrWhiteSpace([string]$xml)){throw 'BUSY did not return voucher XML.'}
        $doc=[xml]$xml
        $name=([string]$doc.DocumentElement.BrokerName).Trim()
        if(-not $name){return @{success=$true;status='NO_SALES_REF'}}
        $code=0
        [void][int]::TryParse([string]$doc.DocumentElement.tmpBrokerCode,[ref]$code)
        if($code -le 0){
            $rows=@(Get-BCCommissionRows -Context $Context -Sql 'SELECT Code FROM Master1 WHERE MasterType=19 AND Name=@p0' -Values @($name))
            if($rows.Count -ne 1){return @{success=$true;status='SALES_REF_AMBIGUOUS'}}
            $code=[int]$rows[0].Code
        }
        return @{success=$true;status='OK';code=$code;name=$name}
    }finally{# Match original module's COM lifetime convention; Connect-BUSY supplies connection cache.
        if($fi -and (Get-Command Disconnect-BUSY -ErrorAction SilentlyContinue)){
            try{Disconnect-BUSY $fi}catch{}
        }
    }
}

function Invoke-BCCommissionRepriceSaleAllocations {
    param([int]$SaleVchCode,[string]$InstanceId,[string]$CompanyCode,[string]$Actor='receipt-event')
    $ctx=$null;$tx=$null
    try {
        if($SaleVchCode -le 0){throw 'SaleVchCode must be positive.'}
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionSettlementSchema -Context $ctx)){return @{success=$false;status='SCHEMA_UPGRADE_REQUIRED';error='Admin must initialize the fiscal settlement-entry table before partial commissions can be recorded.'}}
        $p=Get-BCCommissionPolicyInternal -Context $ctx
        if($p.mode -ne 'TIME_TIER'){return @{success=$true;status='NOT_TIME_TIER'}}
        # C23 TEST-FISCAL SHADOW INTERLOCK: TIME_TIER reconciliation is paused only
        # for the specifically approved SQL test financial-year database.
        # This prevents both PDC and converted-PDC commission writes while the
        # new lifecycle tracking has not yet been wired to trusted create events.
        # All other databases and FIXED mode retain their existing behavior.
        if ([int]$ctx.dbType -eq 1 -and ([string]$ctx.database) -ieq 'BusyComp0005_db12026') {
            $c23Rows=@(Get-BCCommissionRows -Context $ctx -Sql "SELECT LaunchAtUtc,ShadowWriterEnabled,CommissionWriterEnabled FROM dbo.BusyCloudCommissionCohortControl WHERE CohortKey=N'PDC_REGULAR_DATE_V1_20261123'")
            if ($c23Rows.Count -ne 1) {
                return @{success=$false;status='C23_COHORT_MISSING_REVIEW';error='Test-fiscal TIME_TIER is blocked because the cohort cannot be verified.';changed=0}
            }
            $c23Gate=$c23Rows[0]
            if ($null -eq $c23Gate.LaunchAtUtc -or -not [bool]$c23Gate.ShadowWriterEnabled -or [bool]$c23Gate.CommissionWriterEnabled) {
                return @{success=$false;status='C23_SHADOW_GATE_NOT_SAFE';error='Test-fiscal TIME_TIER is blocked until a verified shadow-only cohort exists.';changed=0}
            }
            return @{success=$true;status='C23_TEST_FISCAL_TIME_TIER_PAUSED_SHADOW_ONLY';changed=0;earned=0}
        }
        # Old whole-Sale TIME_TIER earnings stay untouched; never duplicate the award.
        $legacy=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT EntryId,[Mode] FROM BusyCloudCommissionEntry WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
        if($legacy.Count){return @{success=$true;status='LEGACY_COMMISSION_REVIEW_REQUIRED'}}
        $sales=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 1 VchCode,VchNo,[Date],VchAmtBaseCur,VchSalePurcAmt,ApprovalStatus,Cancelled,VchCancelled FROM Tran1 WHERE VchType=9 AND VchCode=@p0' -Values @($SaleVchCode))
        if($sales.Count -ne 1){return @{success=$false;status='SALE_MISSING';error='Source Sale not found: existing awards require manual verification.'}}
        $s=$sales[0]
        if([int]$s.Cancelled -ne 0 -or [int]$s.VchCancelled -ne 0){return @{success=$true;status='CANCELLED_SALE_REVIEW_REQUIRED'}}
        if([int]$s.ApprovalStatus -eq 2){return @{success=$true;status='PENDING_BUSY_APPROVAL'}}
        if([int]$s.ApprovalStatus -notin @(0,1)){return @{success=$true;status='APPROVAL_NOT_VERIFIED'}}
        $saleDate=([datetime]$s.Date).Date
        # TIME_TIER: Sale date is used only to determine the Receipt day; do not reject older Sales.
        $amount=[math]::Abs([decimal]$s.VchAmtBaseCur)
        if($amount -le 0){$amount=[math]::Abs([decimal]$s.VchSalePurcAmt)}
        if($amount -le 0){return @{success=$true;status='ZERO_SALE_AMOUNT'}}
        $orig=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT RefCode,MasterCode1,Value1 FROM Tran3 WHERE VchCode=@p0 AND VchType=9 AND RecType=1 AND Method=1' -Values @($SaleVchCode))
        if($orig.Count -eq 0){return @{success=$true;status='NO_BILL_REFERENCES'}}
        $events=@()
        # Read all Receipt adjustments, not just those on the most recent Receipt.
        foreach($o in $orig) {
            $sql=@'
SELECT R.VchCode AS ReceiptVchCode,R.RefCode,R.MasterCode1,R.Value1 AS ReceiptAmount,
 H.[Date] AS ReceiptDate,H.ApprovalStatus,H.Cancelled,H.VchCancelled
FROM Tran3 R INNER JOIN Tran1 H ON H.VchCode=R.VchCode AND H.VchType=14
WHERE R.RecType=1 AND R.VchType=14 AND R.Method IN (2,3)
 AND R.RefCode=@p0 AND R.MasterCode1=@p1
'@
            $rows=@(Get-BCCommissionRows -Context $ctx -Sql $sql -Values @([int]$o.RefCode,[int]$o.MasterCode1))
            # One event per ReceiptVchCode + original bill reference. Never merge distinct Receipts.
            $events += @(ConvertTo-BCCommissionReceiptAllocationEvents -Rows $rows -SaleVchCode $SaleVchCode -RefCode ([int]$o.RefCode) -MasterCode1 ([int]$o.MasterCode1))
        }
        $planResult=Get-BCCommissionInstallmentPlan -SaleAmount $amount -References $orig -Events $events -Policy $p -SaleDate $saleDate
        if($planResult.status -ne 'READY'){
            # A negative/refund/future allocation invalidates prior eligibility.
            # Fail closed (ON_HOLD, not delete) pending an accounting review.
            $oldRows=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT EntryId FROM BusyCloudCommissionSettlementEntry WHERE SaleVchCode=@p0 AND Status=@p1' -Values @($SaleVchCode,'EARNED'))
            if($oldRows.Count -gt 0){
                $holdTx=$null
                try{
                    $holdTx=$ctx.connection.BeginTransaction()
                    foreach($old in $oldRows){
                        [void](Invoke-BCCommissionSql -Context $ctx -Transaction $holdTx -Sql 'UPDATE BusyCloudCommissionSettlementEntry SET Status=@p0,UpdatedAt=@p1 WHERE EntryId=@p2' -Values @('ON_HOLD',[datetime]::UtcNow,[string]$old.EntryId))
                    }
                    Write-BCCommissionAudit -Context $ctx -Transaction $holdTx -Action 'INSTALLMENT_ON_HOLD' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{reason=$planResult.status;count=$oldRows.Count}
                    $holdTx.Commit();$holdTx=$null
                }finally{if($holdTx){try{$holdTx.Rollback()}catch{};$holdTx.Dispose()}}
            }
            return @{success=$true;status=$planResult.status}
        }
        # COM is a read-only verification of the Sales Ref selected in the Sale.
        $ref=Get-BCCommissionSalesRefSnapshot -Context $ctx -SaleVchCode $SaleVchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($ref.status -ne 'OK'){return @{success=$true;status=$ref.status}}
        $existing=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT * FROM BusyCloudCommissionSettlementEntry WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
        $byKey=@{}
        foreach($e in $existing){$key=('{0}|{1}|{2}' -f [int]$e.ReceiptVchCode,[int]$e.RefCode,[int]$e.MasterCode1);$byKey[$key]=$e}
        $desired=@{}
        foreach($e in @($planResult.plan)){$key=('{0}|{1}|{2}' -f [int]$e.ReceiptVchCode,[int]$e.RefCode,[int]$e.MasterCode1);$desired[$key]=$e}
        $tx=$ctx.connection.BeginTransaction($(if([int]$ctx.dbType -eq 1){[System.Data.IsolationLevel]::Serializable}else{[System.Data.IsolationLevel]::ReadCommitted}))
        $changes=0;$total=[decimal]0
        foreach($key in $desired.Keys){
            $e=$desired[$key]
            $previous=$null
            if($byKey.ContainsKey($key)){$previous=$byKey[$key]}
            $rate=[int]$e.AppliedRateBps
            $revision=[int]$p.revision
            # Preserve rate at original earning; changing the policy does not reprice past events.
            if($previous -and [string]$previous.Status -in @('EARNED','ON_HOLD')){$rate=[int]$previous.AppliedRateBps;$revision=[int]$previous.PolicyRevision}
            $earned=[math]::Round(([decimal]$e.EligibleAmount*$rate/10000),2,[MidpointRounding]::AwayFromZero)
            $total += $earned
            if($previous){
                $same=([string]$previous.Status -eq 'EARNED' -and [decimal]$previous.EligibleAmount -eq [decimal]$e.EligibleAmount -and [decimal]$previous.ReceiptAmount -eq [decimal]$e.ReceiptAmount -and [datetime]$previous.ReceiptDate -eq [datetime]$e.ReceiptDate -and [decimal]$previous.CommissionAmount -eq $earned)
                if(-not $same){
                    [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'UPDATE BusyCloudCommissionSettlementEntry SET ReceiptDate=@p0,ReceiptAmount=@p1,EligibleAmount=@p2,DaysToSettle=@p3,AppliedRateBps=@p4,PolicyRevision=@p5,CommissionAmount=@p6,Status=@p7,UpdatedAt=@p8 WHERE EntryId=@p9' -Values @([datetime]$e.ReceiptDate,[decimal]$e.ReceiptAmount,[decimal]$e.EligibleAmount,[int]$e.DaysToSettle,$rate,$revision,$earned,'EARNED',[datetime]::UtcNow,[string]$previous.EntryId))
                    Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'INSTALLMENT_RECALCULATED' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{receiptVchCode=$e.ReceiptVchCode;oldAmount=$previous.CommissionAmount;newAmount=$earned;eligibleAmount=$e.EligibleAmount}
                    $changes++
                }
            } else {
                [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'INSERT INTO BusyCloudCommissionSettlementEntry (EntryId,SaleVchCode,ReceiptVchCode,RefCode,MasterCode1,SaleVoucherNo,SaleDate,ReceiptDate,SalesRefCode,SalesRefName,SaleAmount,ReceiptAmount,EligibleAmount,DaysToSettle,PolicyRevision,AppliedRateBps,CommissionAmount,Status,CreatedAt,UpdatedAt) VALUES (@p0,@p1,@p2,@p3,@p4,@p5,@p6,@p7,@p8,@p9,@p10,@p11,@p12,@p13,@p14,@p15,@p16,@p17,@p18,@p19)' -Values @(([guid]::NewGuid().ToString()),$SaleVchCode,[int]$e.ReceiptVchCode,[int]$e.RefCode,[int]$e.MasterCode1,([string]$s.VchNo).Trim(),$saleDate,[datetime]$e.ReceiptDate,[int]$ref.code,[string]$ref.name,$amount,[decimal]$e.ReceiptAmount,[decimal]$e.EligibleAmount,[int]$e.DaysToSettle,$revision,$rate,$earned,'EARNED',[datetime]::UtcNow,[datetime]::UtcNow))
                Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'INSTALLMENT_EARNED' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{receiptVchCode=$e.ReceiptVchCode;eligibleAmount=$e.EligibleAmount;commissionAmount=$earned;rateBps=$rate}
                $changes++
            }
        }
        foreach($key in $byKey.Keys){
            if($desired.ContainsKey($key)){continue}
            $old=$byKey[$key]
            if([string]$old.Status -eq 'REVERSED'){continue}
            [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'UPDATE BusyCloudCommissionSettlementEntry SET EligibleAmount=@p0,CommissionAmount=@p1,Status=@p2,UpdatedAt=@p3 WHERE EntryId=@p4' -Values @([decimal]0,[decimal]0,'REVERSED',[datetime]::UtcNow,[string]$old.EntryId))
            Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'INSTALLMENT_REVERSED' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{receiptVchCode=$old.ReceiptVchCode;oldCommission=$old.CommissionAmount}
            $changes++
        }
        $tx.Commit();$tx=$null
        return @{success=$true;status='INSTALLMENTS_RECONCILED';changed=$changes;totalEarned=$total;payments=$desired.Count;uncommissioned=$planResult.uncommissioned}
    }catch{
        if($tx){try{$tx.Rollback()}catch{}}
        return @{success=$false;status='PARTIAL_RECONCILE_FAILED';error=$_.Exception.Message}
    }finally{
        if($tx){$tx.Dispose()}
        Close-WebApprovalDbContext -Context $ctx
    }
}

# Hook into the EXISTING successful Sale, Receipt and approval routes.
# This override preserves the v1 FIXED implementation as-is.
function Sync-BCCommissionSale {
    param([int]$SaleVchCode,[string]$InstanceId,[string]$CompanyCode,[string]$Actor='system')
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){return @{success=$true;status='NOT_CONFIGURED'}}
        $p=Get-BCCommissionPolicyInternal -Context $ctx
        if($p.mode -eq 'TIME_TIER'){
            Close-WebApprovalDbContext -Context $ctx;$ctx=$null
            return Invoke-BCCommissionRepriceSaleAllocations -SaleVchCode $SaleVchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
        }
        if($p.mode -eq 'FIXED'){
            if(Test-BCCommissionSettlementSchema -Context $ctx){
                $tierEntries=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 1 EntryId FROM BusyCloudCommissionSettlementEntry WHERE SaleVchCode=@p0 AND Status IN (''EARNED'',''ON_HOLD'')' -Values @($SaleVchCode))
                if($tierEntries.Count -gt 0){return @{success=$true;status='HISTORICAL_TIER_EARNING_PRESENT_NO_FIXED_DOUBLE_PAYMENT'}}
            }
            Close-WebApprovalDbContext -Context $ctx;$ctx=$null
            return & $script:BCCommissionV13LegacySync -SaleVchCode $SaleVchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
        }
        return @{success=$true;status='DISABLED'}
    }catch{return @{success=$false;error=$_.Exception.Message}}finally{Close-WebApprovalDbContext -Context $ctx}
}

function Invoke-BCCommissionAfterVoucherSaved {
    param([int]$VchCode,[string]$InstanceId,[string]$CompanyCode,[string]$Actor='voucher-completed',[ValidateRange(1,100)][int]$MaximumLinkedSales=50)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){return @{success=$true;status='COMMISSION_NOT_INITIALIZED'}}
        $policy=Get-BCCommissionPolicyInternal -Context $ctx
        if($policy.mode -notin @('TIME_TIER','FIXED')){return @{success=$true;status='DISABLED'}}
        $v=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 1 VchType FROM Tran1 WHERE VchCode=@p0' -Values @($VchCode))
        if($v.Count -eq 1 -and [int]$v[0].VchType -eq 9){
            Close-WebApprovalDbContext -Context $ctx;$ctx=$null
            return Sync-BCCommissionSale -SaleVchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
        }
        if($policy.mode -ne 'TIME_TIER'){return @{success=$true;status='NOT_TIME_TIER'}}
        # Use current Receipt allocations AND previously stored entries. This also
        # identifies sales impacted when an allocation has been removed or cancelled.
        $sql=@'
SELECT DISTINCT B.VchCode AS SaleVchCode FROM Tran3 R
INNER JOIN Tran3 B ON B.RefCode=R.RefCode AND B.MasterCode1=R.MasterCode1
WHERE R.VchCode=@p0 AND R.VchType=14 AND R.RecType=1 AND R.Method IN (2,3)
 AND B.VchType=9 AND B.RecType=1 AND B.Method=1
'@
        $all=@()
        if($v.Count -eq 1 -and [int]$v[0].VchType -eq 14){$all+=@(Get-BCCommissionRows -Context $ctx -Sql $sql -Values @($VchCode))}
        if(Test-BCCommissionSettlementSchema -Context $ctx){
            $all+=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT DISTINCT SaleVchCode FROM BusyCloudCommissionSettlementEntry WHERE ReceiptVchCode=@p0' -Values @($VchCode))
        }
        $codes=@($all | ForEach-Object { [int]$_.SaleVchCode } | Sort-Object -Unique)
        if($codes.Count -gt $MaximumLinkedSales){return @{success=$false;status='TOO_MANY_LINKED_SALES';error='More than 50 linked Sales; requires an administrator-controlled follow-up.'}}
    }catch{return @{success=$false;status='LOOKUP_FAILED';error=$_.Exception.Message}}
    finally{Close-WebApprovalDbContext -Context $ctx}
    $earned=0;$pending=0;$problems=@();$details=@()
    foreach($saleCode in $codes){
        $r=Sync-BCCommissionSale -SaleVchCode $saleCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
        $details+=('Sale {0}: {1}; changed={2}' -f $saleCode,$r.status,$r.changed)
        if(-not $r.success){$problems+=('Sale '+$saleCode+': '+$r.error)}
        elseif([int]$r.changed -gt 0){$earned += [int]$r.changed}
        else{$pending++}
    }
    return @{success=($problems.Count -eq 0);status='RECEIPT_PROCESSED';mode='TIME_TIER';linkedSales=$codes.Count;earned=$earned;notYet=$pending;details=$details;errors=$problems;error=($problems -join '; ')}
}

function Get-BCCommissionEntries {
    param([string]$InstanceId,[string]$CompanyCode)
    $legacy=& $script:BCCommissionV13LegacyEntries -InstanceId $InstanceId -CompanyCode $CompanyCode
    if(-not $legacy.success){return $legacy}
    $all=New-Object System.Collections.ArrayList
    foreach($r in @($legacy.data)){
        if($null -eq $r){continue}
        $r['ReceiptVchCode']=$null;$r['EligibleAmount']=$r.SaleAmount;$r['ReceiptAmount']=$null;$r['EntryKind']='LEGACY';$r['RowKey']='legacy-'+[string]$r.SaleVchCode
        [void]$all.Add($r)
    }
    $ctx=$null
    try{
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(Test-BCCommissionSettlementSchema -Context $ctx){
            $rows=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 250 EntryId,SaleVchCode,SaleVoucherNo,SaleDate,SalesRefCode,SalesRefName,SaleAmount,ReceiptVchCode,ReceiptAmount,EligibleAmount,ReceiptDate,DaysToSettle,AppliedRateBps,CommissionAmount,Status,CreatedAt FROM BusyCloudCommissionSettlementEntry ORDER BY CreatedAt DESC')
            foreach($r in $rows){
                $r['Mode']='TIME_TIER';$r['SettlementDate']=$r.ReceiptDate;$r['EntryKind']='INSTALLMENT';$r['RowKey']=[string]$r.EntryId
                [void]$all.Add($r)
            }
        }
        return @{success=$true;data=@($all.ToArray() | Sort-Object @{Expression={$_.SettlementDate};Descending=$true},@{Expression={$_.SaleVchCode};Descending=$true} | Select-Object -First 250)}
    }catch{return @{success=$false;error=$_.Exception.Message}}
    finally{Close-WebApprovalDbContext -Context $ctx}
}
