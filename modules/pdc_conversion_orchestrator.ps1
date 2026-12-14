#Requires -Version 5.1
# C30 TEST-FISCAL ONLY. Conversion via C11 guarded native save, then C20 audited registration.
# No automatic retry and no commission writes here. Do not expose outside authenticated Admin Main API.
function Invoke-BCPdcC30ConvertAndRegister {
    [CmdletBinding()]
    param(
        [ValidateSet('Preview','Commit')][string]$Mode='Preview',
        [int]$VchCode,[string]$VchNo,[string]$ExpectedSha256='',
        [string]$ExplicitConfirmation='',
        [string]$InstanceId,[string]$CompanyCode,[string]$Actor
    )
    if($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005' -or $VchCode -le 0 -or
       [string]::IsNullOrWhiteSpace($VchNo) -or $VchNo.Length -gt 100) {
        return @{success=$false;status='C30_TEST_SCOPE_OR_IDENTITY_REFUSED'}
    }
    if($Mode -eq 'Commit' -and $ExplicitConfirmation -cne ('CONVERT-'+$VchCode+'-'+$VchNo)) {
        return @{success=$false;status='C30_CONVERSION_CONFIRMATION_MISSING'}
    }
    # Enforce prior PDC origin before ANY native conversion. Uses fiscal SQL only.
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.database -cne 'BusyComp0005_db12026') {
            return @{success=$false;status='C30_WRONG_FISCAL_DB'}
        }
        $rows=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT ReceiptVchCode,ReceiptNo,OriginState,CurrentState,DatePolicyConfirmed
FROM dbo.BusyCloudCommissionReceiptLifecycle WHERE ReceiptVchCode=@p0
'@ -Values @($VchCode))
        if($rows.Count -ne 1 -or [string]$rows[0].ReceiptNo -cne $VchNo -or
           [string]$rows[0].OriginState -cne 'PDC_OBSERVED' -or
           [string]$rows[0].CurrentState -cne 'PDC' -or [int]$rows[0].DatePolicyConfirmed -ne 0) {
            return @{success=$false;status='C30_PRIOR_TRACKED_PDC_REQUIRED'}
        }
    } catch { return @{success=$false;status='C30_LIFECYCLE_LOOKUP_FAILED'} }
    finally {if($ctx){Close-WebApprovalDbContext -Context $ctx}}
    $params=@{ VchCode=$VchCode;ExpectedVchNo=$VchNo;
      InstanceId=$InstanceId;CompanyCode=$CompanyCode;Mode=$Mode }
    if($Mode -eq 'Commit'){
        $params.ExpectedSourceSha256=$ExpectedSha256
        $params.Confirmation=$ExplicitConfirmation
        $params.ApprovedDisposableVoucherCode=$VchCode
    }
    if($Mode -eq 'Preview'){
        return (Invoke-BCPdcC11PilotConversion @params)
    }
    # Persistent single-attempt journal BEFORE SaveVchFromXML. No retry under a new key.
    if($ExpectedSha256 -cnotmatch '^[a-f0-9]{64}$') {
       return @{success=$false;status='C30_SOURCE_SHA256_REQUIRED'}
    }
    $ref='C30:COM:'+([string]$VchCode)+':'+([guid]::NewGuid().ToString('N'))
    $claim=Invoke-BCPdcC30ConversionAttempt -Mode Claim -VchCode $VchCode -VchNo $VchNo `
       -SourceSha256 $ExpectedSha256 -EvidenceRef $ref -InstanceId $InstanceId -CompanyCode $CompanyCode
    if(-not $claim.success){return @{success=$false;status=[string]$claim.status;doNotRetry=$true}}
    $r=Invoke-BCPdcC11PilotConversion @params
    if(-not $r.success){
       [void](Invoke-BCPdcC30ConversionAttempt -Mode MarkReview -VchCode $VchCode -VchNo $VchNo `
          -SourceSha256 $ExpectedSha256 -InstanceId $InstanceId -CompanyCode $CompanyCode)
       $r['doNotRetry']=$true
       return $r
    }
    $verifiedDate=[datetime]::Parse([string]$r.verifiedAtUtc,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AdjustToUniversal)
    $verifiedLocalDate=$verifiedDate.AddMinutes(330).Date
    $proof=Invoke-BCPdcC30ConversionAttempt -Mode MarkVerified -VchCode $VchCode -VchNo $VchNo `
         -SourceSha256 $ExpectedSha256 -VerifiedAtUtc $verifiedDate -EffectiveDate $verifiedLocalDate `
         -InstanceId $InstanceId -CompanyCode $CompanyCode
    if(-not $proof.success){
       return @{success=$false;status='C30_CONVERTED_ATTEMPT_EVIDENCE_NEEDS_REVIEW';nativeConversionSucceeded=$true;doNotRetry=$true}
    }
    # A completed native conversion is irreversible by rollback of our own SQL records.
    # If the evidence-registration step fails, mark MANUAL REVIEW, never native retry.
    $ctx=$null;$cmd=$null;$reader=$null
    try {
        $verified=[datetime]::Parse([string]$r.verifiedAtUtc,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AdjustToUniversal)
        $localDate=$verified.AddMinutes(330).Date  # Company is confirmed Sri Lanka (+05:30) for this test pilot.
        # Preserve the durable evidence reference written before the COM save.
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.database -cne 'BusyComp0005_db12026') {throw 'WRONG_DATABASE'}
        $cn=$ctx.connection
        if($cn.State -ne [Data.ConnectionState]::Open){$cn.Open()}
        $cmd=$cn.CreateCommand();$cmd.CommandTimeout=25
        $cmd.CommandText=@'
EXEC dbo.BusyCloudC20RegisterConversion_LAB
 @ReceiptVchCode=@receipt,@ExpectedReceiptNo=@number,@ExpectedVoucherDate=@voucherDate,
 @EvidenceKind=@kind,@EvidenceRef=@reference,@VerifiedAtUtc=@verified,
 @CompanyUtcOffsetMinutes=@offset,@EffectiveSettlementDate=@effective,
 @OriginalXmlSha256=@sha,@FinancialParityConfirmed=@parity,@Actor=@actor
'@
        $prms=@{
           '@receipt'=@('Int',$VchCode);'@number'=@('NVarChar',$VchNo);
           '@voucherDate'=@('Date',([datetime]$r.voucherDate));
           '@kind'=@('NVarChar','CONTROLLED_COM_POSTSAVE');
           '@reference'=@('NVarChar',$ref);
           '@verified'=@('DateTime2',$verified);
           '@offset'=@('Int',330);'@effective'=@('Date',$localDate);
           '@sha'=@('Char',([string]$r.sourceSha256));
           '@parity'=@('Bit',1);'@actor'=@('NVarChar',$Actor)
        }
        foreach($name in $prms.Keys){
            $kind=[string]$prms[$name][0];$value=$prms[$name][1]
            $sqlKind=[System.Data.SqlDbType]::$kind
            $p=$cmd.Parameters.Add($name,$sqlKind)
            $p.Value=$value
        }
        $reader=$cmd.ExecuteReader()
        if(-not $reader.Read() -or -not [bool]$reader['success']){throw 'REGISTRATION_DID_NOT_ACKNOWLEDGE'}
        $registeredStatus=[string]$reader['status']
        [void](Invoke-BCPdcC30ConversionAttempt -Mode MarkRegistered -VchCode $VchCode -VchNo $VchNo `
            -SourceSha256 $ExpectedSha256 -InstanceId $InstanceId -CompanyCode $CompanyCode)
        return @{success=$true;status='C30_CONVERTED_AND_REGISTERED';registration=$registeredStatus;
             vchCode=$VchCode;vchNo=$VchNo;effectiveSettlementDate=$localDate.ToString('yyyy-MM-dd');
             commissionCalculated=$false;doNotRetry=$true}
    } catch {
        [void](Invoke-BCPdcC30ConversionAttempt -Mode MarkAwaitingApproval -VchCode $VchCode -VchNo $VchNo `
            -SourceSha256 $ExpectedSha256 -InstanceId $InstanceId -CompanyCode $CompanyCode)
        Write-Warning ('[C30 CONVERSION] COM converted; registration pending/review: '+$_.Exception.GetType().Name)
        return @{success=$false;nativeConversionSucceeded=$true;status='C30_CONVERTED_REGISTRATION_REVIEW';
            vchCode=$VchCode;vchNo=$VchNo;doNotRetry=$true;commissionCalculated=$false}
    } finally {
        if($reader){$reader.Close();$reader.Dispose()};if($cmd){$cmd.Dispose()}
        if($ctx){Close-WebApprovalDbContext -Context $ctx}
    }
}

# Complete evidence registration AFTER separate approval; DOES NOT invoke native COM save.
function Invoke-BCPdcC30FinalizeStoredConversion {
 [CmdletBinding()]
 param([int]$VchCode,[string]$VchNo,[string]$InstanceId,[string]$CompanyCode,[string]$Actor)
 if($VchCode -le 0 -or $InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005'){
   return @{success=$false;status='C30_FINALIZE_TEST_SCOPE_REQUIRED'}
 }
 $ctx=$null;$cmd=$null;$reader=$null
 try {
    $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
    if(-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.database -cne 'BusyComp0005_db12026'){
      throw 'C30_WRONG_FISCAL_DB'
    }
    $attempt=@(Get-BCCommissionRows -Context $ctx -Sql @'
SELECT ReceiptVchCode,ReceiptNo,OriginalXmlSha256,EvidenceRef,VerifiedAtUtc,
 EffectiveSettlementDate,FinancialParityConfirmed,RegistrationStatus,NativeSaveState
FROM dbo.BusyCloudPdcConversionAttempt WHERE ReceiptVchCode=@p0
'@ -Values @($VchCode))
    if($attempt.Count -ne 1 -or [string]$attempt[0].ReceiptNo -cne $VchNo -or
       [string]$attempt[0].NativeSaveState -cne 'VERIFIED_COM' -or
       [int]$attempt[0].FinancialParityConfirmed -ne 1 -or
       [string]$attempt[0].RegistrationStatus -notin @('AWAITING_APPROVAL','NOT_ATTEMPTED')){
        return @{success=$false;status='C30_NO_VERIFIED_PENDING_CONVERSION'}
    }
    $a=$attempt[0]
    $h=Get-BCPdcC11ReceiptHeader -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
    if([string]$h.vchNo -cne $VchNo -or [int]$h.approvalStatus -notin @(0,1) -or
       [bool]$h.cancelled -or [bool]$h.vchCancelled){
        return @{success=$false;status='C30_AWAITING_NATIVE_APPROVAL_NO_COMMISSION'}
    }
    $n=Get-BCPdcReceiptStatusReadOnly -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
    if(-not $n.success -or [string]$n.data.status -cne 'Regular' -or -not [bool]$n.data.xmlConsistent){
       return @{success=$false;status='C30_NATIVE_REGULAR_READBACK_REQUIRED'}
    }
    $date=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT VoucherDate,ReceiptNo,OriginState,CurrentState FROM dbo.BusyCloudCommissionReceiptLifecycle WHERE ReceiptVchCode=@p0' -Values @($VchCode))
    if($date.Count -ne 1 -or [string]$date[0].OriginState -cne 'PDC_OBSERVED' -or
       [string]$date[0].CurrentState -cne 'PDC' -or [string]$date[0].ReceiptNo -cne $VchNo -or
       ([datetime]$date[0].VoucherDate).Date -ne ([datetime]$h.voucherDate).Date){
        return @{success=$false;status='C30_LIFECYCLE_PROVENANCE_CHANGED'}
    }
    $cmd=$ctx.connection.CreateCommand();$cmd.CommandTimeout=30
    $cmd.CommandText=@'
EXEC dbo.BusyCloudC20RegisterConversion_LAB
 @ReceiptVchCode=@receipt,@ExpectedReceiptNo=@number,@ExpectedVoucherDate=@voucherDate,
 @EvidenceKind=@kind,@EvidenceRef=@reference,@VerifiedAtUtc=@verified,
 @CompanyUtcOffsetMinutes=@offset,@EffectiveSettlementDate=@effective,
 @OriginalXmlSha256=@sha,@FinancialParityConfirmed=@parity,@Actor=@actor
'@
    $prms=@{
       '@receipt'=@('Int',$VchCode);'@number'=@('NVarChar',$VchNo);
       '@voucherDate'=@('Date',([datetime]$date[0].VoucherDate).Date);
       '@kind'=@('NVarChar','CONTROLLED_COM_POSTSAVE');
       '@reference'=@('NVarChar',([string]$a.EvidenceRef));
       '@verified'=@('DateTime2',([datetime]$a.VerifiedAtUtc));
       '@offset'=@('Int',330);'@effective'=@('Date',([datetime]$a.EffectiveSettlementDate).Date);
       '@sha'=@('Char',([string]$a.OriginalXmlSha256));
       '@parity'=@('Bit',1);'@actor'=@('NVarChar',$Actor)
    }
    foreach($name in $prms.Keys){
       $kind=[string]$prms[$name][0]
       $p=$cmd.Parameters.Add($name,[System.Data.SqlDbType]::$kind)
       $p.Value=$prms[$name][1]
    }
    $reader=$cmd.ExecuteReader()
    if(-not $reader.Read() -or -not [bool]$reader['success']){throw 'C30_REGISTRATION_NOT_ACKNOWLEDGED'}
    $reader.Close();$reader.Dispose();$reader=$null
    [void](Invoke-BCPdcC30ConversionAttempt -Mode MarkRegistered -VchCode $VchCode -VchNo $VchNo `
       -SourceSha256 ([string]$a.OriginalXmlSha256) -InstanceId $InstanceId -CompanyCode $CompanyCode)
    return @{success=$true;status='C30_STORED_CONVERSION_REGISTERED';vchCode=$VchCode;
      effectiveSettlementDate=([datetime]$a.EffectiveSettlementDate).ToString('yyyy-MM-dd');commissionCalculated=$false}
 } catch {
    return @{success=$false;status='C30_FINALIZE_REGISTRATION_REVIEW';doNotRetry=$true}
 } finally {if($reader){$reader.Close();$reader.Dispose()};if($cmd){$cmd.Dispose()};if($ctx){Close-WebApprovalDbContext -Context $ctx}}
}
