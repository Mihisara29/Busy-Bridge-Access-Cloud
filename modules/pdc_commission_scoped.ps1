#Requires -Version 5.1
# C30 TEST ONLY - isolated scoped TIME_TIER writer. Does NOT change the C23.1 global pause.
# No native BUSY table writes. Only writes new settlement rows and commission audit for
# a specifically requested Sale with verified post-launch lifecycle provenance.
function Invoke-BCPdcC30CommissionForSale {
 [CmdletBinding()]
 param([int]$SaleVchCode,[int]$ConvertedReceiptVchCode,
       [ValidateSet('Preview','Commit')][string]$Mode='Preview',
       [string]$InstanceId,[string]$CompanyCode,[string]$Actor='c30-test-admin',
       [string]$Consent='')
 $ctx=$null;$tx=$null
 try {
  if($SaleVchCode -le 0 -or $ConvertedReceiptVchCode -le 0 -or
     $InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
    return @{success=$false;status='C30_SCOPE_REJECTED'}
  }
  if($Mode -eq 'Commit'){
    # C39: a previously permission-checked Receipt edit conversion may
    # authorize the exact Sale/Receipt pair within this one Main API request.
    # No browser-supplied flags/consent; all other C30 writes retain their gate.
    $trustedReceipt = 0; $trustedSale = 0
    try { $trustedReceipt = [int]$script:BCPdcC39AutoReceiptCode } catch {}
    try { $trustedSale = [int]$script:BCPdcC39AutoSaleCode } catch {}
    $trusted = ($trustedReceipt -gt 0 -and $trustedReceipt -eq $ConvertedReceiptVchCode -and
                $trustedSale -gt 0 -and $trustedSale -eq $SaleVchCode)
    if(-not $trusted -and
       ([string]$env:BUSYCLOUD_PDC_C30_COMMISSION_WRITES -cne 'I_ENABLE_SINGLE_TEST_SALE_COMMISSION' -or
        $Consent -cne ('COMMIT_C30_SALE_'+$SaleVchCode))) {
      return @{success=$false;status='C30_SCOPED_COMMISSION_WRITE_DISABLED'}
    }
  }
  $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
  if(-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.database -cne 'BusyComp0005_db12026') {
    return @{success=$false;status='C30_FISCAL_DATABASE_MISMATCH'}
  }
  $gate=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT LaunchAtUtc,ShadowWriterEnabled,CommissionWriterEnabled
FROM dbo.BusyCloudCommissionCohortControl
WHERE CohortKey=N'PDC_REGULAR_DATE_V1_20261123'
'@)
  if($gate.Count -ne 1 -or -not [bool]$gate[0].ShadowWriterEnabled -or
     [bool]$gate[0].CommissionWriterEnabled -or $null -eq $gate[0].LaunchAtUtc) {
    return @{success=$false;status='C30_C23_INTERLOCK_REQUIRED'}
  }
  $policy=Get-BCCommissionPolicyInternal -Context $ctx
  if([string]$policy.mode -cne 'TIME_TIER') {return @{success=$false;status='C30_NOT_TIME_TIER'}}
  $sale=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT TOP (1) VchCode,VchNo,[Date],VchAmtBaseCur,VchSalePurcAmt,ApprovalStatus,Cancelled,VchCancelled
FROM dbo.Tran1 WHERE VchType=9 AND VchCode=@p0
'@ -Values @($SaleVchCode))
  if($sale.Count -ne 1) {return @{success=$false;status='C30_SALE_NOT_FOUND'}}
  $s=$sale[0]
  if([int]$s.ApprovalStatus -notin @(0,1) -or [int]$s.Cancelled -ne 0 -or [int]$s.VchCancelled -ne 0) {
    return @{success=$false;status='C30_SALE_PENDING_OR_CANCELLED'}
  }
  $saleDate=([datetime]$s.Date).Date
  # C55: a backdated Sale is not evidence that an old settlement occurred.
  # Do not award legacy/pre-launch installments. For backdated Sales, every
  # linked allocation must have independently verified post-launch lifecycle
  # provenance and a post-launch effective settlement date, checked below.
  $cohortLaunchUtc=([datetime]$gate[0].LaunchAtUtc)
  $launchLocalDate=$cohortLaunchUtc.AddMinutes(330).Date
  $backdatedSale=($saleDate -lt $launchLocalDate)
  $legacy=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT EntryId FROM dbo.BusyCloudCommissionEntry WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
  if($legacy.Count -gt 0) {return @{success=$false;status='C30_LEGACY_EARNING_PRESENT'}}
  $amount=[math]::Abs([decimal]$s.VchAmtBaseCur)
  if($amount -le 0){$amount=[math]::Abs([decimal]$s.VchSalePurcAmt)}
  if($amount -le 0){return @{success=$false;status='C30_SALE_AMOUNT_INVALID'}}
  $refs=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT RefCode,MasterCode1,Value1 FROM dbo.Tran3
WHERE VchCode=@p0 AND VchType=9 AND RecType=1 AND Method=1
'@ -Values @($SaleVchCode))
  if($refs.Count -eq 0) {return @{success=$false;status='C30_SALE_NO_REFERENCES'}}
  $events=New-Object System.Collections.ArrayList
  $containsTarget=$false
  foreach($ref in $refs) {
    $rows=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT R.VchCode AS ReceiptVchCode,R.RefCode,R.MasterCode1,
  R.Value1 AS ReceiptAmount,H.[Date] AS ReceiptDate,
  H.ApprovalStatus,H.Cancelled,H.VchCancelled,H.VchNo
FROM dbo.Tran3 R JOIN dbo.Tran1 H ON H.VchCode=R.VchCode AND H.VchType=14
WHERE R.VchType=14 AND R.RecType=1 AND R.Method IN (2,3)
  AND R.RefCode=@p0 AND R.MasterCode1=@p1
  AND EXISTS (SELECT 1 FROM dbo.Tran2 T WHERE T.VchCode=R.VchCode AND T.VchType=14 AND T.RecType=1)
  AND NOT EXISTS (SELECT 1 FROM dbo.Tran2 T WHERE T.VchCode=R.VchCode AND T.VchType=14
                   AND (T.RecType IS NULL OR T.RecType<>1))
'@ -Values @([int]$ref.RefCode,[int]$ref.MasterCode1))
    # Validate every candidate before planning; never infer origin from native Regular state alone.
    $grouped=@(ConvertTo-BCCommissionReceiptAllocationEvents -Rows $rows -SaleVchCode $SaleVchCode -RefCode ([int]$ref.RefCode) -MasterCode1 ([int]$ref.MasterCode1))
    foreach($ev in $grouped) {
      $receiptCode=[int]$ev.ReceiptVchCode
      $life=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT L.ReceiptVchCode,L.ReceiptNo,L.OriginState,L.CurrentState,
 L.EffectiveSettlementDate,L.DateEvidence,L.DatePolicyConfirmed,L.VoucherDate,L.ObservedAt,
 E.EvidenceRef,E.EffectiveSettlementDate AS EvidenceDate,E.FinancialParityConfirmed
FROM dbo.BusyCloudCommissionReceiptLifecycle L
LEFT JOIN dbo.BusyCloudCommissionReceiptConversionEvidence E ON E.ReceiptVchCode=L.ReceiptVchCode
WHERE L.ReceiptVchCode=@p0
'@ -Values @($receiptCode))
      if($life.Count -ne 1) {return @{success=$false;status='C30_UNTRACKED_REGULAR_ALLOCATION_REVIEW';receiptCode=$receiptCode}}
      $l=$life[0]
      $header=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT VchNo,[Date],ApprovalStatus,Cancelled,VchCancelled FROM dbo.Tran1 WHERE VchType=14 AND VchCode=@p0' -Values @($receiptCode))
      if($header.Count -ne 1 -or ([string]$header[0].VchNo).Trim() -cne [string]$l.ReceiptNo -or
         ([datetime]$header[0].Date).Date -ne ([datetime]$l.VoucherDate).Date -or
         [int]$header[0].ApprovalStatus -notin @(0,1) -or [int]$header[0].Cancelled -ne 0 -or
         [int]$header[0].VchCancelled -ne 0){
         return @{success=$false;status='C30_RECEIPT_HEADER_OR_APPROVAL_CHANGED';receiptCode=$receiptCode}
      }
      if([string]$l.CurrentState -cne 'REGULAR' -or [int]$l.DatePolicyConfirmed -ne 1 -or
         $null -eq $l.EffectiveSettlementDate) {
        return @{success=$false;status='C30_CONVERSION_NOT_VERIFIED';receiptCode=$receiptCode}
      }
      $effective=([datetime]$l.EffectiveSettlementDate).Date
      # Refuse historic or unverifiable settlements for a backdated Sale.
      # Never rely on the Sale voucher date to prove when it was created.
      if($backdatedSale -and (
           $null -eq $l.ObservedAt -or ([datetime]$l.ObservedAt) -lt $cohortLaunchUtc -or
           $effective -lt $launchLocalDate)) {
        return @{success=$false;status='C55_BACKDATED_SALE_PRELAUNCH_SETTLEMENT_REVIEW';receiptCode=$receiptCode}
      }
      if([string]$l.OriginState -ceq 'PDC_OBSERVED') {
        if([string]::IsNullOrWhiteSpace([string]$l.EvidenceRef) -or
           $null -eq $l.EvidenceDate -or [int]$l.FinancialParityConfirmed -ne 1 -or
           ([datetime]$l.EvidenceDate).Date -ne $effective -or
           [string]$l.DateEvidence -cne 'CONTROLLED_COM_POSTSAVE') {
          return @{success=$false;status='C30_PDC_EVIDENCE_MISMATCH';receiptCode=$receiptCode}
        }
      } elseif([string]$l.OriginState -ceq 'REGULAR_CREATED') {
        if([string]$l.DateEvidence -cne 'BUSYCLOUD_NEW_RECEIPT' -or
           ([datetime]$l.VoucherDate).Date -ne $effective -or
           -not [string]::IsNullOrWhiteSpace([string]$l.EvidenceRef)) {
          return @{success=$false;status='C30_ORIGINAL_REGULAR_DATE_MISMATCH';receiptCode=$receiptCode}
        }
      } else {return @{success=$false;status='C30_UNTRUSTED_RECEIPT_ORIGIN';receiptCode=$receiptCode}}
      if($effective -lt $saleDate) {return @{success=$false;status='C30_SETTLEMENT_BEFORE_SALE_REVIEW'}}
      if($receiptCode -eq $ConvertedReceiptVchCode -and [string]$l.OriginState -ceq 'PDC_OBSERVED'){$containsTarget=$true}
      $ev.ReceiptDate=$effective
      [void]$events.Add($ev)
    }
  }
  if(-not $containsTarget){return @{success=$false;status='C30_TARGET_CONVERSION_NOT_ELIGIBLE'}}
  $plan=Get-BCCommissionInstallmentPlan -SaleAmount $amount -References $refs -Events @($events.ToArray()) -Policy $policy -SaleDate $saleDate
  if([string]$plan.status -cne 'READY'){return @{success=$false;status=('C30_'+[string]$plan.status)}}
  # COM read verifies the Sales Ref actually selected on the native Sale voucher.
  $broker=Get-BCCommissionSalesRefSnapshot -Context $ctx -SaleVchCode $SaleVchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
  if(-not $broker -or [string]$broker.status -cne 'OK' -or [int]$broker.code -le 0){
     return @{success=$false;status='C30_NATIVE_SALES_REF_NOT_VERIFIED'}
  }
  $existing=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT * FROM dbo.BusyCloudCommissionSettlementEntry WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
  $existingByKey=@{}
  foreach($old in $existing){
      if([string]$old.Status -notin @('EARNED','ON_HOLD')){return @{success=$false;status='C30_EXISTING_NON_EARNED_ROW_REVIEW'}}
      $k=('{0}|{1}|{2}' -f [int]$old.ReceiptVchCode,[int]$old.RefCode,[int]$old.MasterCode1)
      if($existingByKey.ContainsKey($k)){return @{success=$false;status='C30_DUPLICATE_OLD_ENTRY'}}
      $existingByKey[$k]=$old
  }
  $newEntries=@();$desiredKeys=@{}
  foreach($item in @($plan.plan)) {
    $k=('{0}|{1}|{2}' -f [int]$item.ReceiptVchCode,[int]$item.RefCode,[int]$item.MasterCode1)
    $desiredKeys[$k]=$true
    $rate=[int]$item.AppliedRateBps
    $expectedAmount=[decimal]$item.CommissionAmount
    if($existingByKey.ContainsKey($k)){
       $old=$existingByKey[$k]
       # Immutable: do NOT reprice, change date, or overwrite a previous earning.
       if([string]$old.Status -cne 'EARNED' -or [int]$old.AppliedRateBps -ne $rate -or
          [decimal]$old.EligibleAmount -ne [decimal]$item.EligibleAmount -or
          ([datetime]$old.ReceiptDate).Date -ne ([datetime]$item.ReceiptDate).Date -or
          [decimal]$old.CommissionAmount -ne $expectedAmount) {
           return @{success=$false;status='C30_EXISTING_EARNING_CONFLICT_REVIEW'}
       }
    } else { $newEntries+=,$item }
  }
  foreach($k in $existingByKey.Keys){
     if(-not $desiredKeys.ContainsKey($k)){
         return @{success=$false;status='C30_OLD_ENTRY_NOT_IN_NEW_PLAN_REVIEW'}
     }
  }
  # C36: plan entries are hashtables, not PowerShell objects with a property
  # discoverable by Measure-Object -Property. Use deterministic decimal math.
  [decimal]$newCommissionTotal = 0
  foreach($pending in @($newEntries)) {
    if($null -eq $pending -or $null -eq $pending.CommissionAmount) {
      throw 'C36_COMMISSION_PLAN_MISSING_AMOUNT'
    }
    [decimal]$partAmount = [decimal]$pending.CommissionAmount
    if($partAmount -lt 0) { throw 'C36_COMMISSION_PLAN_NEGATIVE_AMOUNT' }
    $newCommissionTotal += $partAmount
  }
  $preview=@{success=$true;status='C30_PLAN_READY';readOnly=($Mode -eq 'Preview');
    saleVchCode=$SaleVchCode;convertedReceiptVchCode=$ConvertedReceiptVchCode;
    newInstallmentCount=$newEntries.Count;existingInstallmentCount=$existing.Count;
    eligibleUnpaidBalance=$plan.uncommissioned;commissionPreview=$newCommissionTotal;
    saleVoucherDate=$saleDate.ToString('yyyy-MM-dd');
    eligibilityBasis=$(if($backdatedSale){'C55_VERIFIED_POST_LAUNCH_SETTLEMENT'}else{'C30_POST_LAUNCH_SALE'});
    noHistoricReprice=$true;commissionWriteAllowed=($Mode -eq 'Commit')}
  if($Mode -eq 'Preview'){return $preview}
  # Only insert immutable, previously unawarded rows; never update or reverse historical commissions.
  $tx=$ctx.connection.BeginTransaction([Data.IsolationLevel]::Serializable)
  $gateAgain=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql @'
SELECT ShadowWriterEnabled,CommissionWriterEnabled FROM dbo.BusyCloudCommissionCohortControl WITH (UPDLOCK,HOLDLOCK)
WHERE CohortKey=N'PDC_REGULAR_DATE_V1_20261123'
'@)
  if($gateAgain.Count -ne 1 -or -not [bool]$gateAgain[0].ShadowWriterEnabled -or [bool]$gateAgain[0].CommissionWriterEnabled){throw 'C30_COHORT_CHANGED_DURING_COMMIT'}
  $policyAgain=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql 'SELECT [Mode],Revision FROM dbo.BusyCloudCommissionPolicy WITH (UPDLOCK,HOLDLOCK) WHERE VchType=9')
  if($policyAgain.Count -ne 1 -or [string]$policyAgain[0].Mode -cne 'TIME_TIER' -or [int]$policyAgain[0].Revision -ne [int]$policy.revision){throw 'C30_POLICY_CHANGED_DURING_COMMIT'}
  $saleAgain=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql 'SELECT [Date],VchAmtBaseCur,VchSalePurcAmt,ApprovalStatus,Cancelled,VchCancelled FROM dbo.Tran1 WITH (HOLDLOCK) WHERE VchType=9 AND VchCode=@p0' -Values @($SaleVchCode))
  if($saleAgain.Count -ne 1 -or [int]$saleAgain[0].ApprovalStatus -notin @(0,1) -or [int]$saleAgain[0].Cancelled -ne 0 -or [int]$saleAgain[0].VchCancelled -ne 0 -or
     ([datetime]$saleAgain[0].Date).Date -ne $saleDate -or
     [decimal]$saleAgain[0].VchAmtBaseCur -ne [decimal]$s.VchAmtBaseCur -or
     [decimal]$saleAgain[0].VchSalePurcAmt -ne [decimal]$s.VchSalePurcAmt){throw 'C55_SALE_CHANGED_DURING_COMMIT'}
  foreach($item in @($plan.plan)){
     $validate=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql @'
SELECT H.ApprovalStatus,H.Cancelled,H.VchCancelled,L.CurrentState,L.DatePolicyConfirmed,L.EffectiveSettlementDate,
 L.OriginState,L.ObservedAt,L.DateEvidence,E.EvidenceRef,E.FinancialParityConfirmed,E.EffectiveSettlementDate AS EvidenceDate
FROM dbo.Tran1 H WITH (HOLDLOCK) JOIN dbo.BusyCloudCommissionReceiptLifecycle L WITH (HOLDLOCK) ON L.ReceiptVchCode=H.VchCode
LEFT JOIN dbo.BusyCloudCommissionReceiptConversionEvidence E WITH (HOLDLOCK) ON E.ReceiptVchCode=L.ReceiptVchCode
WHERE H.VchCode=@p0 AND H.VchType=14
'@ -Values @([int]$item.ReceiptVchCode))
     if($validate.Count -ne 1 -or [int]$validate[0].ApprovalStatus -notin @(0,1) -or
        [int]$validate[0].Cancelled -ne 0 -or [int]$validate[0].VchCancelled -ne 0 -or
        [string]$validate[0].CurrentState -cne 'REGULAR' -or [int]$validate[0].DatePolicyConfirmed -ne 1 -or
        ([datetime]$validate[0].EffectiveSettlementDate).Date -ne ([datetime]$item.ReceiptDate).Date){
        throw 'C30_RECEIPT_CHANGED_DURING_COMMIT'
     }
     if($backdatedSale) {
       if($null -eq $validate[0].ObservedAt -or
          ([datetime]$validate[0].ObservedAt) -lt $cohortLaunchUtc -or
          ([datetime]$validate[0].EffectiveSettlementDate).Date -lt $launchLocalDate) {
          throw 'C55_PRELAUNCH_RECEIPT_DURING_COMMIT'
       }
       if([string]$validate[0].OriginState -ceq 'PDC_OBSERVED' -and
          ([string]::IsNullOrWhiteSpace([string]$validate[0].EvidenceRef) -or
           [int]$validate[0].FinancialParityConfirmed -ne 1 -or
           [string]$validate[0].DateEvidence -cne 'CONTROLLED_COM_POSTSAVE' -or
           $null -eq $validate[0].EvidenceDate -or
           ([datetime]$validate[0].EvidenceDate).Date -ne ([datetime]$item.ReceiptDate).Date)) {
          throw 'C55_CONVERSION_EVIDENCE_CHANGED_DURING_COMMIT'
       }
     }
  }
  $existingAgain=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql 'SELECT * FROM dbo.BusyCloudCommissionSettlementEntry WITH (UPDLOCK,HOLDLOCK) WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
  if($existingAgain.Count -ne $existing.Count){throw 'C30_CONCURRENT_COMMISSION_UPDATE'}
  foreach($old in $existingAgain){
     $k=('{0}|{1}|{2}' -f [int]$old.ReceiptVchCode,[int]$old.RefCode,[int]$old.MasterCode1)
     if(-not $existingByKey.ContainsKey($k) -or [string]$existingByKey[$k].EntryId -cne [string]$old.EntryId -or
        [string]$old.Status -cne 'EARNED'){throw 'C30_OLD_COMMISSION_CHANGED'}
  }
  foreach($item in $newEntries){
    $now=[datetime]::UtcNow
    [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql @'
INSERT INTO dbo.BusyCloudCommissionSettlementEntry
(EntryId,SaleVchCode,ReceiptVchCode,RefCode,MasterCode1,SaleVoucherNo,SaleDate,ReceiptDate,
 SalesRefCode,SalesRefName,SaleAmount,ReceiptAmount,EligibleAmount,DaysToSettle,PolicyRevision,
 AppliedRateBps,CommissionAmount,Status,CreatedAt,UpdatedAt)
VALUES(@p0,@p1,@p2,@p3,@p4,@p5,@p6,@p7,@p8,@p9,@p10,@p11,@p12,@p13,@p14,@p15,@p16,@p17,@p18,@p19)
'@ -Values @(([guid]::NewGuid().ToString()),$SaleVchCode,[int]$item.ReceiptVchCode,
       [int]$item.RefCode,[int]$item.MasterCode1,([string]$s.VchNo).Trim(),$saleDate,
       [datetime]$item.ReceiptDate,[int]$broker.code,[string]$broker.name,
       $amount,[decimal]$item.ReceiptAmount,[decimal]$item.EligibleAmount,
       [int]$item.DaysToSettle,[int]$policy.revision,[int]$item.AppliedRateBps,
       [decimal]$item.CommissionAmount,'EARNED',$now,$now))
    Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'PDC_C30_VERIFIED_INSTALLMENT_EARNED' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{
      receiptVchCode=$item.ReceiptVchCode;verifiedDate=([datetime]$item.ReceiptDate).ToString('yyyy-MM-dd');
      eligibleAmount=$item.EligibleAmount;commissionAmount=$item.CommissionAmount;rateBps=$item.AppliedRateBps;
      datePolicyId='PDC_REGULAR_DATE_V1_20261123';scopedTest=$true;
      eligibilityBasis=$preview.eligibilityBasis;saleVoucherDate=$saleDate.ToString('yyyy-MM-dd')}
  }
  $tx.Commit();$tx=$null
  $preview.readOnly=$false;$preview.status='C30_SCOPED_INSTALLMENTS_COMMITTED';$preview.created=$newEntries.Count
  return $preview
 } catch {
   if($tx){try{$tx.Rollback()}catch{}}
   Write-Warning ('[C36 scoped commission] '+$_.Exception.GetType().Name+': '+$_.Exception.Message)
   return @{success=$false;status='C30_SCOPED_RECONCILIATION_REVIEW_NO_RETRY';saleVchCode=$SaleVchCode}
 } finally {
   if($tx){$tx.Dispose()}
   if($ctx){Close-WebApprovalDbContext -Context $ctx}
 }
}
