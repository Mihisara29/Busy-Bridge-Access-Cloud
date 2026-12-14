# BusyCloud C24 - trusted CREATE-only shadow observer for the designated TEST fiscal DB.
# No native BUSY writes. No commission writes. SQL proc guards authorization and accounting state.
# Load AFTER sales_commission_partial_v1_3.ps1 and BEFORE routes.ps1.
function Invoke-BCShadowObserveCreatedReceiptC24 {
    param(
        [int]$ReceiptVchCode,
        [string]$ExpectedReceiptNo,
        [string]$InstanceId,
        [string]$CompanyCode
    )
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        return @{success=$true;status='C24_OUT_OF_SCOPE_NO_ACTION'}
    }
    if ($ReceiptVchCode -le 0 -or [string]::IsNullOrWhiteSpace($ExpectedReceiptNo) -or
        $ExpectedReceiptNo.Length -gt 100) {
        return @{success=$false;status='C24_CREATE_IDENTITY_MISSING_REVIEW'}
    }
    $ctx=$null; $cmd=$null; $reader=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $ctx -or [int]$ctx.dbType -ne 1 -or [string]$ctx.scope -ne 'FISCAL' -or
            [string]$ctx.database -ine 'BusyComp0005_db12026') {
            return @{success=$false;status='C24_FISCAL_DB_MISMATCH_REVIEW'}
        }
        $cmd=$ctx.connection.CreateCommand()
        $cmd.CommandText='dbo.BusyCloudC20ObserveNewReceipt_LAB'
        $cmd.CommandType=[System.Data.CommandType]::StoredProcedure
        $cmd.CommandTimeout=30
        $p=$cmd.Parameters.Add('@ReceiptVchCode',[System.Data.SqlDbType]::Int)
        $p.Value=$ReceiptVchCode
        $p=$cmd.Parameters.Add('@ExpectedReceiptNo',[System.Data.SqlDbType]::NVarChar,100)
        $p.Value=$ExpectedReceiptNo
        $p=$cmd.Parameters.Add('@CreateEventRef',[System.Data.SqlDbType]::NVarChar,160)
        $p.Value='CREATE:BUSYWEB:'+([guid]::NewGuid().ToString('N'))
        $p=$cmd.Parameters.Add('@Actor',[System.Data.SqlDbType]::NVarChar,100)
        $p.Value='busyweb-mainapi-create'
        $reader=$cmd.ExecuteReader()
        if (-not $reader.Read()) {
            return @{success=$false;status='C24_PROC_RESULT_MISSING_REVIEW'}
        }
        $ok=[bool]$reader['success']
        $state=[string]$reader['status']
        if (-not $ok) {
            return @{success=$false;status='C24_PROC_REFUSED_REVIEW';detail=$state}
        }
        return @{success=$true;status=$state;receiptVchCode=$ReceiptVchCode}
    }
    catch {
        # BUSY voucher was already saved. Never throw to the HTTP response or retry it.
        return @{success=$false;status='C24_SHADOW_OBSERVATION_FAILED_REVIEW';error=$_.Exception.Message}
    }
    finally {
        if ($null -ne $reader) { try {$reader.Close()}catch{}; try {$reader.Dispose()}catch{} }
        if ($null -ne $cmd) { try {$cmd.Dispose()}catch{} }
        if ($null -ne $ctx) { try {Close-WebApprovalDbContext -Context $ctx}catch{} }
    }
}
