# C29: durable test-financial-year PDC creation request ledger. No BUSY COM calls.
# One request key/series+number can be claimed once; after SAVE_ATTEMPTED,
# duplicate requests must not call SaveVchFromXML again (even after a timeout).
function Invoke-BCPdcCreateAttemptC29 {
    [CmdletBinding()]
    param(
        [ValidateSet('Claim','MarkSaveAttempted','Resolve')][string]$Mode,
        [guid]$RequestKey,
        [string]$RawJson,
        [string]$ReceiptSeries='',
        [string]$ReceiptNo='',
        [ValidateSet('SAVED_VERIFIED','REVIEW_REQUIRED')][string]$FinalState='REVIEW_REQUIRED',
        [int]$ReceiptVchCode=0,
        [string]$InstanceId='',
        [string]$CompanyCode=''
    )
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005' -or
        $RequestKey -eq [guid]::Empty -or [string]::IsNullOrWhiteSpace($RawJson) -or
        $RawJson.Length -gt 65536) {
        return @{success=$false;code='C29_PILOT_SCOPE_OR_REQUEST_INVALID'}
    }
    if ($Mode -eq 'Claim' -and ([string]::IsNullOrWhiteSpace($ReceiptSeries) -or
        [string]::IsNullOrWhiteSpace($ReceiptNo) -or
        $ReceiptSeries.Length -gt 100 -or $ReceiptNo.Length -gt 100)) {
        return @{success=$false;code='C29_RECEIPT_IDENTITY_INVALID'}
    }
    if ($Mode -eq 'Resolve' -and $FinalState -ceq 'SAVED_VERIFIED' -and $ReceiptVchCode -le 0) {
        return @{success=$false;code='C29_VERIFIED_SAVE_NEEDS_CODE'}
    }
    $sha=[System.Security.Cryptography.SHA256]::Create()
    try {
        $digest=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($RawJson))).Replace('-','')
    } finally { $sha.Dispose() }
    $ctx=$null;$cmd=$null;$guard=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.scope -ne 'FISCAL' -or
            [string]$ctx.database -cne 'BusyComp0005_db12026' -or $null -eq $ctx.connection) {
            return @{success=$false;code='C29_FISCAL_DB_MISMATCH'}
        }
        $conn=$ctx.connection
        if ($conn.State -ne [System.Data.ConnectionState]::Open) {$conn.Open()}
        $guard=$conn.CreateCommand()
        $guard.CommandTimeout=15
        $guard.CommandText=@'
SELECT CASE WHEN DB_NAME()=N'BusyComp0005_db12026' AND
 OBJECT_ID(N'dbo.BusyCloudPdcCreateAttempt',N'U') IS NOT NULL AND
 EXISTS(SELECT 1 FROM dbo.BusyCloudCommissionCohortControl
 WHERE CohortKey=N'PDC_REGULAR_DATE_V1_20261123'
 AND ShadowWriterEnabled=1 AND CommissionWriterEnabled=0 AND LaunchAtUtc IS NOT NULL)
 THEN 1 ELSE 0 END
'@
        if ([int]$guard.ExecuteScalar() -ne 1) {
            return @{success=$false;code='C29_LEDGER_OR_SHADOW_GATE_UNAVAILABLE'}
        }
        $cmd=$conn.CreateCommand()
        $cmd.CommandTimeout=20
        [void]$cmd.Parameters.Add('@key',[System.Data.SqlDbType]::UniqueIdentifier)
        $cmd.Parameters['@key'].Value=$RequestKey
        [void]$cmd.Parameters.Add('@sha',[System.Data.SqlDbType]::Char,64)
        $cmd.Parameters['@sha'].Value=$digest
        if ($Mode -eq 'Claim') {
            [void]$cmd.Parameters.Add('@series',[System.Data.SqlDbType]::NVarChar,100)
            $cmd.Parameters['@series'].Value=$ReceiptSeries.Trim()
            [void]$cmd.Parameters.Add('@number',[System.Data.SqlDbType]::NVarChar,100)
            $cmd.Parameters['@number'].Value=$ReceiptNo.Trim()
            $cmd.CommandText=@'
INSERT INTO dbo.BusyCloudPdcCreateAttempt
(RequestKey,PayloadSha256,ReceiptSeries,ProposedReceiptNo,NativeSaveState)
VALUES(@key,@sha,@series,@number,N'CLAIMED')
'@
        } elseif ($Mode -eq 'MarkSaveAttempted') {
            $cmd.CommandText=@'
UPDATE dbo.BusyCloudPdcCreateAttempt WITH (UPDLOCK)
SET NativeSaveState=N'SAVE_ATTEMPTED', SaveAttemptedAtUtc=SYSUTCDATETIME()
WHERE RequestKey=@key AND PayloadSha256=@sha AND NativeSaveState=N'CLAIMED'
'@
        } else {
            [void]$cmd.Parameters.Add('@state',[System.Data.SqlDbType]::NVarChar,24)
            $cmd.Parameters['@state'].Value=$FinalState
            [void]$cmd.Parameters.Add('@vchCode',[System.Data.SqlDbType]::Int)
            $cmd.Parameters['@vchCode'].Value=if ($ReceiptVchCode -gt 0) {$ReceiptVchCode} else {[DBNull]::Value}
            $cmd.CommandText=@'
UPDATE dbo.BusyCloudPdcCreateAttempt WITH (UPDLOCK)
SET NativeSaveState=@state, ReceiptVchCode=@vchCode,
    ResolvedAtUtc=SYSUTCDATETIME()
WHERE RequestKey=@key AND PayloadSha256=@sha AND NativeSaveState=N'SAVE_ATTEMPTED'
'@
        }
        $count=$cmd.ExecuteNonQuery()
        if ($count -ne 1) { return @{success=$false;code='C29_ATTEMPT_STATE_CONFLICT_OR_DUPLICATE'} }
        return @{success=$true;code=('C29_'+$Mode.ToUpperInvariant()+'_COMMITTED')}
    } catch {
        # Including SQL duplicate-key errors, communication timeouts and unknown outcomes.
        # No automatic retry; do not create another voucher on this key or number.
        Write-Warning ('[BC-C29 LEDGER] '+$Mode+' failed; manual review required. '+$_.Exception.GetType().Name)
        return @{success=$false;code='C29_LEDGER_REVIEW_NO_RETRY'}
    } finally {
        if ($null -ne $cmd){$cmd.Dispose()}
        if ($null -ne $guard){$guard.Dispose()}
        if ($null -ne $ctx){try {Close-WebApprovalDbContext -Context $ctx} catch {}}
    }
}
