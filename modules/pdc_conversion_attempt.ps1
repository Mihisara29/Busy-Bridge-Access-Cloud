#Requires -Version 5.1
# TEST ONLY: authoritative conversion event record in financial-year SQL DB.
# Claim COM attempt durably before calling COM; same receipt code cannot be claimed twice.
function Invoke-BCPdcC30ConversionAttempt {
 [CmdletBinding()]
 param([ValidateSet('Claim','MarkVerified','MarkReview','MarkRegistered','MarkAwaitingApproval')][string]$Mode,
       [int]$VchCode,[string]$VchNo,[string]$SourceSha256,
       [string]$EvidenceRef='',[datetime]$VerifiedAtUtc=[datetime]::MinValue,
       [datetime]$EffectiveDate=[datetime]::MinValue,
       [string]$InstanceId,[string]$CompanyCode)
 if($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005' -or $VchCode -le 0 -or
    $SourceSha256 -cnotmatch '^[a-fA-F0-9]{64}$' -or [string]::IsNullOrWhiteSpace($VchNo)) {
   return @{success=$false;status='C30_ATTEMPT_SCOPE_OR_IDENTITY_REFUSED'}
 }
 $ctx=$null;$cmd=$null
 try {
    $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
    if(-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.database -cne 'BusyComp0005_db12026') {
      return @{success=$false;status='C30_ATTEMPT_WRONG_DATABASE'}
    }
    $cn=$ctx.connection;if($cn.State -ne [Data.ConnectionState]::Open){$cn.Open()}
    $cmd=$cn.CreateCommand();$cmd.CommandTimeout=20
    foreach($spec in @(@('@code','Int',$VchCode),@('@no','NVarChar',$VchNo),
          @('@sha','Char',$SourceSha256.ToLowerInvariant()))) {
       $sqlType=switch ([string]$spec[1]) { 'Int' {[System.Data.SqlDbType]::Int} 'NVarChar' {[System.Data.SqlDbType]::NVarChar} 'Char' {[System.Data.SqlDbType]::Char} default {throw 'BAD_PARAMETER_TYPE'} }
       $pr=$cmd.Parameters.Add([string]$spec[0],$sqlType)
       $pr.Value=$spec[2]
    }
    if($Mode -eq 'Claim'){
       if($EvidenceRef -cnotmatch '^C30:COM:[0-9]+:[0-9a-f]{32}$'){
          return @{success=$false;status='C30_ATTEMPT_REF_REQUIRED'}
       }
       $p=$cmd.Parameters.Add('@ref',[System.Data.SqlDbType]::NVarChar,160);$p.Value=$EvidenceRef
       $cmd.CommandText=@'
INSERT INTO dbo.BusyCloudPdcConversionAttempt
(ReceiptVchCode,ReceiptNo,OriginalXmlSha256,EvidenceRef,NativeSaveState,
 SaveAttemptedAtUtc,FinancialParityConfirmed,RegistrationStatus,UpdatedAtUtc)
VALUES (@code,@no,@sha,@ref,N'SAVE_ATTEMPTED',SYSUTCDATETIME(),0,N'NOT_ATTEMPTED',SYSUTCDATETIME())
'@
    } elseif($Mode -eq 'MarkVerified') {
       if($VerifiedAtUtc -eq [datetime]::MinValue -or $EffectiveDate -eq [datetime]::MinValue) {
          return @{success=$false;status='C30_VERIFIED_DATE_REQUIRED'}
       }
       $p=$cmd.Parameters.Add('@verified',[System.Data.SqlDbType]::DateTime2);$p.Value=$VerifiedAtUtc
       $p=$cmd.Parameters.Add('@effective',[System.Data.SqlDbType]::Date);$p.Value=$EffectiveDate.Date
       $cmd.CommandText=@'
UPDATE dbo.BusyCloudPdcConversionAttempt SET NativeSaveState=N'VERIFIED_COM',
 VerifiedAtUtc=@verified,EffectiveSettlementDate=@effective,FinancialParityConfirmed=1,UpdatedAtUtc=SYSUTCDATETIME()
WHERE ReceiptVchCode=@code AND ReceiptNo=@no AND OriginalXmlSha256=@sha AND NativeSaveState=N'SAVE_ATTEMPTED'
'@
    } elseif($Mode -eq 'MarkReview'){
       $cmd.CommandText=@'
UPDATE dbo.BusyCloudPdcConversionAttempt SET NativeSaveState=N'REVIEW_REQUIRED',
 RegistrationStatus=N'REVIEW_REQUIRED',UpdatedAtUtc=SYSUTCDATETIME()
WHERE ReceiptVchCode=@code AND ReceiptNo=@no AND OriginalXmlSha256=@sha AND NativeSaveState=N'SAVE_ATTEMPTED'
'@
    } else {
       $state=if($Mode -eq 'MarkRegistered'){'REGISTERED'}else{'AWAITING_APPROVAL'}
       $p=$cmd.Parameters.Add('@state',[System.Data.SqlDbType]::NVarChar,40);$p.Value=$state
       $cmd.CommandText=@'
UPDATE dbo.BusyCloudPdcConversionAttempt SET RegistrationStatus=@state,
 UpdatedAtUtc=SYSUTCDATETIME()
WHERE ReceiptVchCode=@code AND ReceiptNo=@no AND OriginalXmlSha256=@sha
  AND NativeSaveState=N'VERIFIED_COM' AND FinancialParityConfirmed=1
'@
    }
    $affected=[int]$cmd.ExecuteNonQuery()
    if($affected -ne 1){return @{success=$false;status='C30_ATTEMPT_CONFLICT_OR_DUPLICATE'}}
    return @{success=$true;status=('C30_ATTEMPT_'+$Mode.ToUpperInvariant())}
 } catch {
    Write-Warning ('[C30 conversion attempt] operation needs manual review '+$_.Exception.GetType().Name)
    return @{success=$false;status='C30_ATTEMPT_DB_REVIEW_NO_RETRY'}
 } finally {if($cmd){$cmd.Dispose()};if($ctx){Close-WebApprovalDbContext -Context $ctx}}
}
