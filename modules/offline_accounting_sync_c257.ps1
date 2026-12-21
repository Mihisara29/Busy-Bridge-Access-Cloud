# C257: Regular Receipt (14) / Payment (19), independent New Reference only.
# A native attempt is permitted once per durable UUID. Automatic submissions
# require a previously verified C257 manual submission for the same fiscal DB,
# instance, company and voucher type. All other paths remain unchanged.
function Get-C257Rows {
    param($Db,[bool]$IsSql,[string]$Sql,[hashtable]$Params=@{})
    Get-C192NativeReadRows -Connection $Db -IsSqlServer $IsSql -Sql $Sql -Parameters $Params
}
function Get-C257Amount {
    param($Value)
    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [string]) { throw 'A numeric accounting amount is required.' }
    $a=[decimal]$Value
    if ($a -le 0 -or $a -gt 1000000000000 -or [decimal]::Round($a,2) -ne $a) { throw 'Amounts must be positive, at most two decimal places, and within the supported range.' }
    return $a
}
function Get-C257Approval {
    param([int]$Type,[string]$InstanceId,[string]$CompanyCode)
    # The general approval getter can perform legacy migration/DDL.
    # C257 previews explicitly READ the already initialized native policy.
    $c=$null
    try{
        $c=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        $isSql=([int]$c.dbType -eq 1)
        $native=@(Get-C257Rows $c.connection $isSql 'SELECT I1 FROM Config WHERE RecType=203 AND [Type]=@Type' @{Type=$Type})
        if($native.Count -gt 1 -or ($native.Count -eq 1 -and ($null -eq $native[0].I1 -or [int]$native[0].I1 -ne 0))){throw 'Native BUSY approval is enabled or ambiguous.'}
        $web=@(Get-C257Rows $c.connection $isSql 'SELECT WebApprovalEnabled FROM BusyCloudWebApprovalPolicy WHERE VoucherType=@Type' @{Type=$Type})
        if($web.Count -gt 1 -or ($web.Count -eq 1 -and ($null -eq $web[0].WebApprovalEnabled -or [int]$web[0].WebApprovalEnabled -ne 0))){throw 'WEB approval is enabled or ambiguous.'}
    }catch{throw ('C257 requires a verified NONE approval policy, initialized through normal BUSY settings: '+$_.Exception.Message)}
    finally{if($null -ne $c -and $null -ne $c.connection){$c.connection.Dispose()}}
}
function Get-C257PermissionRows {
    param([string]$InstanceId,[string]$CompanyCode,[string]$User)
    $pc=$null
    try {
        $pc=Get-WebApprovalPermanentDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        Get-C257Rows $pc.connection ([int]$pc.dbType -eq 1) 'SELECT [Name], I7,I9,M1,B35,B36 FROM MobileUserPreference WHERE LTRIM(RTRIM([Name]))=@UserName' @{UserName=$User}
    }finally{if($null -ne $pc -and $null -ne $pc.connection){$pc.connection.Dispose()}}
}
function Get-C257Plan {
    param($Db,[bool]$IsSql,$Payload,[int]$Type,[string]$Date,[string]$PostingNo)
    if ($null -eq $Payload -or [int]$Payload.vchType -ne $Type -or
        (([string]$Payload.plannedType).Trim().ToUpperInvariant() -notin @('','REGULAR')) -or
        ([string]$Payload.pdcDate).Trim()) { throw 'Only Regular accounting vouchers can synchronize; PDC is excluded.' }
    $rows=@($Payload.accounts)
    if ($rows.Count -lt 2 -or $rows.Count -gt 100) {throw 'Require 2 to 100 accounting lines.'}
    $bankSide=if($Type -eq 14){'D'}else{'C'}
    $partySide=if($Type -eq 14){'C'}else{'D'}
    $bankMasters=@(Get-C257Rows $Db $IsSql "SELECT Code,Name FROM Master1 WHERE MasterType=2 AND ParentGrp IN (SELECT Code FROM Master1 WHERE Name IN ('Cash-in-hand','Bank Accounts'))")
    $all=@();$banks=@();$parties=@();$debit=[decimal]0;$credit=[decimal]0
    $seen=@{};$refSeen=@{}
    foreach($r in $rows) {
        $name=([string]$r.accountName).Trim()
        if (-not $name -or $r.dc -cnotin @('D','C')) {throw 'Invalid account name/debit-credit side.'}
        $matches=@(Get-C257Rows $Db $IsSql 'SELECT Code,Name FROM Master1 WHERE MasterType=2 AND LTRIM(RTRIM(Name))=@Name' @{Name=$name})
        if ($matches.Count -ne 1 -or ([string]$matches[0].Name).Trim() -cne $name) {throw 'An exact current BUSY account master was not found.'}
        $code=[int]$matches[0].Code
        if ($code -le 0 -or $seen.ContainsKey($code)) {throw 'First-stage sync requires separate, unique accounting masters per row.'}
        $seen[$code]=$true
        $isBank=@($bankMasters | Where-Object {[int]$_.Code -eq $code}).Count -eq 1
        $amount=Get-C257Amount $r.amount
        $refs=@($r.bbaEntries | Where-Object {$null -ne $_})
        if ($r.dc -ceq 'D') {$debit+=$amount;$signed=-$amount}else{$credit+=$amount;$signed=$amount}
        $refPlan=@();$alloc=[decimal]0
        if ($isBank) {
            if ($r.dc -cne $bankSide -or $refs.Count -ne 0) {throw 'Cash/Bank must be on the balancing side with no bill references.'}
        } else {
            if ($r.dc -cne $partySide -or $refs.Count -lt 1 -or $refs.Count -gt 100) {throw 'Every party line must have New References on its correct posting side.'}
            foreach($ref in $refs) {
                $refNo=([string]$ref.refNo).Trim()
                if ([int]$ref.refType -ne 1 -or -not $refNo -or $refNo.Length -gt 100 -or $refNo -match '[\x00-\x1f]') {throw 'Only independent New Reference (Method 1) is allowed.'}
                if ($refNo -ceq 'AUTO') {$refNo=$PostingNo}
                $refKey="$code|$refNo"
                if($refSeen.ContainsKey($refKey)){throw 'Duplicate reference within the same party is not supported.'}
                $refSeen[$refKey]=$true
                $amt=Get-C257Amount $ref.amount
                $alloc+=$amt
                $due=if(([string]$ref.dueDate).Trim()){ConvertTo-OfflineSyncNumberingDate -Value ([string]$ref.dueDate)}else{$Date}
                $refPlan+=@{code=$code;refNo=$refNo;value=if($r.dc -ceq 'D') {-$amt}else{$amt};dueDate=$due}
            }
            if($alloc -ne $amount){throw 'New Reference allocation does not equal party line amount.'}
        }
        $rowPlan=@{code=$code;name=$name;value=$signed;refs=$refPlan;source=$r;isBank=$isBank}
        $all+= $rowPlan
        if($isBank){$banks+=$rowPlan}else{$parties+=$rowPlan}
    }
    if($banks.Count -ne 1 -or $parties.Count -lt 1 -or $debit -ne $credit){throw 'First-stage sync requires one balancing Cash/Bank account and fully balanced party rows.'}
    return @{rows=@($banks+$parties);total=$debit;referenceCount=$refSeen.Count}
}
function Test-C257NativeReadback {
    param($Db,[bool]$IsSql,[int]$Type,[int]$Code,[int]$SeriesCode,[string]$Date,[string]$Number,$Plan)
    $head=@(Get-C257Rows $Db $IsSql 'SELECT VchCode,VchNo,[Date],Cancelled,VchCancelled,VchSeriesCode FROM Tran1 WHERE VchType=@Type AND VchCode=@Code' @{Type=$Type;Code=$Code})
    if($head.Count -ne 1 -or [int]$head[0].Cancelled -ne 0 -or [int]$head[0].VchCancelled -ne 0 -or
        [int]$head[0].VchSeriesCode -ne $SeriesCode -or
        ([string]$head[0].VchNo).Trim() -cne $Number -or (Get-OfflineSyncDateKey -Value $head[0].Date) -cne $Date){throw 'Native Tran1 identity/date/series/cancellation mismatch.'}
    $byNo=@(Get-C257Rows $Db $IsSql 'SELECT VchCode FROM Tran1 WHERE VchType=@Type AND VchSeriesCode=@Series AND LTRIM(RTRIM(VchNo))=@Number' @{Type=$Type;Series=$SeriesCode;Number=$Number})
    if($byNo.Count -ne 1 -or [int]$byNo[0].VchCode -ne $Code){throw 'Native voucher number is ambiguous.'}
    $native=@(Get-C257Rows $Db $IsSql 'SELECT RecType,MasterCode1,Value1,ShortNar FROM Tran2 WHERE VchCode=@Code AND VchType=@Type AND RecType IN (1,5)' @{Code=$Code;Type=$Type})
    if($native.Count -ne @($Plan.rows).Count){throw 'Native Tran2 accounting entry count mismatch.'}
    foreach($r in $Plan.rows){
        $m=@($native | Where-Object {[int]$_.MasterCode1 -eq $r.code})
        if($m.Count -ne 1 -or [int]$m[0].RecType -ne 1 -or [math]::Abs([decimal]$m[0].Value1-[decimal]$r.value) -gt [decimal]0.0001 -or ([string]$m[0].ShortNar).Trim() -cne ([string]$r.source.shortNarration).Trim()){throw 'Native Tran2 signed accounting amount, short narration or RecType mismatch.'}
    }
    $actual=@(Get-C257Rows $Db $IsSql 'SELECT RecType,Method,MasterCode1,[No] AS RefNo,Value1,[Date],DueDate,RefCode,NewRefVchType,NewRefVchCode FROM Tran3 WHERE VchCode=@Code AND VchType=@Type' @{Code=$Code;Type=$Type})
    if($actual.Count -ne $Plan.referenceCount){throw 'Native Tran3 reference count mismatch.'}
    foreach($row in $Plan.rows){
        foreach($r in $row.refs){
            $m=@($actual | Where-Object {[int]$_.MasterCode1 -eq $r.code -and ([string]$_.RefNo).Trim() -ceq $r.refNo})
            if($m.Count -ne 1 -or [int]$m[0].RecType -ne 1 -or [int]$m[0].Method -ne 1 -or
                [int]$m[0].RefCode -le 0 -or [int]$m[0].NewRefVchType -ne $Type -or [int]$m[0].NewRefVchCode -ne $Code -or
                [math]::Abs([decimal]$m[0].Value1-[decimal]$r.value) -gt [decimal]0.0001 -or
                (Get-OfflineSyncDateKey -Value $m[0].Date) -cne $Date -or
                (Get-OfflineSyncDateKey -Value $m[0].DueDate) -cne $r.dueDate){throw 'Native Tran3 New Reference identity, linkage, signed amount or date mismatch.'}
            $created=@(Get-C257Rows $Db $IsSql 'SELECT VchCode FROM Tran3 WHERE RecType=1 AND Method=1 AND RefCode=@RefCode' @{RefCode=[int]$m[0].RefCode})
            if($created.Count -ne 1 -or [int]$created[0].VchCode -ne $Code){throw 'New reference code is not uniquely owned by the posted voucher.'}
        }
    }
    return $true
}
function Test-C257AutoReady {
    param($Db,[bool]$IsSql,[int]$Type,[string]$InstanceId,[string]$CompanyCode)
    $table=$script:OfflineSyncLedgerTable
    $p=@{VchType=$Type;InstanceId=$InstanceId;CompanyCode=$CompanyCode}
    # Unresolved outcomes block further automatic posting of that type.
    $review=@(Get-C257Rows $Db $IsSql "SELECT TOP 1 LocalId FROM [$table] WHERE [VchType]=@VchType AND [InstanceId]=@InstanceId AND [CompanyCode]=@CompanyCode AND [Status] IN ('REVIEW_REQUIRED','PROCESSING')" $p)
    if($review.Count){return $false}
    $prior=@(Get-C257Rows $Db $IsSql "SELECT TOP 50 RequestPayload,FinalVchCode FROM [$table] WHERE [VchType]=@VchType AND [InstanceId]=@InstanceId AND [CompanyCode]=@CompanyCode AND [Status]='SYNCED' ORDER BY [UpdatedAt] DESC" $p)
    foreach($r in $prior){
        try{
            $p0=$r.RequestPayload | ConvertFrom-Json -ErrorAction Stop
            # Every verified result (including later auto results) carries
            # this specific protocol marker. Initial auto still needs a manual success.
            if([int]$r.FinalVchCode -gt 0 -and $p0.accountingSyncIntent -in @('C257_MANUAL_V1','C257_AUTO_V1')){return $true}
        }catch{}
    }
    return $false
}
function Invoke-C257AccountingReconcile {
    param($Record,[string]$LocalId)
    # A lost HTTP response after the durable CAS is safe to recover. Without
    # this authoritative ledger, even a matching native number is NOT ownership.
    if(([string]$Record.Status).Trim() -ceq 'SYNCED' -and [int]$Record.FinalVchCode -gt 0 -and ([string]$Record.FinalVchNo).Trim()){
        return @{success=$true;httpStatus=200;alreadyProcessed=$true;localId=$LocalId;reconciliationStatus='SYNCED';finalVchCode=[int]$Record.FinalVchCode;finalVchNo=([string]$Record.FinalVchNo).Trim()}
    }
    return @{success=$false;httpStatus=409;reviewRequired=$true;reconciliationStatus='REVIEW_REQUIRED';localId=$LocalId;canRetry=$false;errorCode='C257_REVIEW_REQUIRED';error='Native outcome is not durably verified. Inspect the original fiscal BUSY voucher and ledger; do not recreate or retry.'}
}
function Invoke-C257AccountingSync {
    param($Data,$AuthResult,[string]$InstanceId,[string]$CompanyCode)
    $ErrorActionPreference='Stop'
    $id=([string]$Data.localId).Trim();$type=[int]$Data.vchType
    $preview=([string]$Data.accountingPreview -ceq 'READ_ONLY')
    $auto=([string]$Data.accountingSyncIntent -ceq 'C257_AUTO_V1')
    $user=([string]$AuthResult.user.name).Trim()
    $deny={param($msg,$status=409) @{success=$false;httpStatus=$status;localId=$id;nativeSaveAttempted=$false;canRetry=$false;errorCode='C257_PRE_SAVE';error=[string]$msg}}
    $db=$null;$read=$null;$fileLock=$null;$mutex=$null;$held=$false;$sqlLock=$false;$claimed=$false;$claimStarted=$false;$postingNo='';$code=0;$token=[guid]::NewGuid().ToString('N')
    try{
        if($type -notin @(14,19) -or $id -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'){throw 'C257 requires a permanent LOCAL UUID and Receipt/Payment type.'}
        if(-not $user -or $Data.instanceId -cne $InstanceId -or $Data.companyCode -cne $CompanyCode -or $Data.userName -cne $user){throw 'LOCAL user/company must match current authenticated scope.'}
        if($Data.accountingSyncIntent -cnotin @('C257_MANUAL_V1','C257_AUTO_V1') -or ($auto -and $Data.accountingNewLocalMarker -cne 'C257_NEW_LOCAL_V1')){throw 'An explicit C257 manual intent or new draft automatic marker is required.'}
        $series=([string]$Data.requestedVchSeries).Trim()
        $original=$Data.payload
        if(-not $series -or $series -cne ([string]$original.vchSeries).Trim() -or ([string]$Data.requestedVchNo).Trim() -cne ([string]$original.vchNo).Trim()){throw 'Saved voucher series/number mismatch.'}
        $date=ConvertTo-OfflineSyncNumberingDate -Value ([string]$Data.voucherDate)
        if($date -cne (ConvertTo-OfflineSyncNumberingDate -Value ([string]$original.date))){throw 'Saved voucher date mismatch.'}
        # Same fiscal convention as the current BUSY resolver. Never carry a
        # prior fiscal UUID into a new fiscal ledger or accept future fiscal dates.
        $now=Get-Date;$fy=if($now.Month -ge 4){$now.Year}else{$now.Year-1}
        $d=[datetime]::ParseExact($date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)
        $start=[datetime]::new($fy,4,1)
        if($d -lt $start -or $d -ge $start.AddYears(1)){throw 'Voucher date is outside the current BUSY fiscal year.'}
        $u=@(Get-C257PermissionRows $InstanceId $CompanyCode $user)
        if($u.Count -gt 1){throw 'Current user permission identity is ambiguous.'}
        if(-not (Test-IsPermissionAdminUser -User $AuthResult.user)){
            if($u.Count -ne 1){throw 'Unique current permission row required.'}
            $key=if($type -eq 14){'I7'}else{'I9'}
            $add=0;$raw=Get-OfflineSyncPropertyValue -Object $u[0] -Names @($key) -DefaultValue $null
            if(-not [int]::TryParse([string]$raw,[ref]$add) -or $add -eq 0){throw 'Current Receipt/Payment Add permission is not granted.'}
            $m1=([string](Get-OfflineSyncPropertyValue -Object $u[0] -Names @('M1') -DefaultValue '')).Trim()
            if($m1){
                $rules=$m1 | ConvertFrom-Json -ErrorAction Stop
                $list=Get-OfflineSyncPropertyValue -Object $rules -Names @([string]$type) -DefaultValue $null
                if($null -ne $list -and ($list -isnot [array] -or (@($list).Count -gt 0 -and $series -notin $list))){throw 'Current series permission denied or invalid.'}
            }
        }
        Get-C257Approval $type $InstanceId $CompanyCode
        if($type -eq 14){
            if($u.Count -eq 1 -and ([int]$u[0].B35 -ne 0)){throw 'Receipt tracking policy requires verification; offline Salesman GPS workflow is not supported.'}
        }
        $payload=Copy-OfflineSyncObject -Object $original
        $access=Invoke-OfflineVoucherCurrentAccessChecks -AuthResult $AuthResult -Payload $payload -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($access.success -ne $true){throw ([string]$access.error)}
        $payload=$access.data
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        $db=$ctx.connection;$isSql=([int]$ctx.dbType -eq 1)
        if($null -eq $db){throw 'Current fiscal database unavailable.'}
        if($isSql -and ([string]$ctx.database) -notmatch ('1'+$fy+'$')){throw 'Resolved SQL database is not the current named fiscal database.'}
        if(-not $isSql -and -not (Test-Path -LiteralPath ([string]$ctx.database) -PathType Leaf)){throw 'Current BDS fiscal file unavailable.'}
        $ledgerExists=if($isSql){$p=@(Get-C257Rows $db $isSql "SELECT CASE WHEN OBJECT_ID('dbo.BusyCloudOfflineVoucherSync','U') IS NULL THEN 0 ELSE 1 END AS Present");[int]$p[0].Present -eq 1}else{Test-OfflineSyncAccessTableExists -Connection $db -TableName $script:OfflineSyncLedgerTable}
        if(-not $preview){
            if(-not $isSql){$fileLock=[IO.File]::Open(([string]$ctx.database+'.BusyWebAccountingSync.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)}
            $lockText=([string]$ctx.database).ToUpperInvariant()+'|ACCOUNTING'
            $sha=[Security.Cryptography.SHA256]::Create()
            try{$key=(-join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($lockText)) | ForEach-Object {$_.ToString('x2')}))}finally{$sha.Dispose()}
            $mutex=[Threading.Mutex]::new($false,('Global\BusyWeb_Acc_'+$key.Substring(0,32)))
            try{$held=$mutex.WaitOne(0)}catch [Threading.AbandonedMutexException]{$held=$true}
            if(-not $held){throw 'Another native accounting sync is in progress.'}
            if($isSql){
                $resource='BusyWeb_OfflineAccounting_'+$key.Substring(0,40)
                $cmd=$db.CreateCommand()
                try{$cmd.CommandText="DECLARE @r int; EXEC @r=sys.sp_getapplock @Resource=@Resource,@LockMode='Exclusive',@LockOwner='Session',@LockTimeout=0; SELECT @r;"
                    $pa=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255);$pa.Value=$resource
                    if([int]$cmd.ExecuteScalar() -lt 0){throw 'SQL accounting sync lock is busy.'};$sqlLock=$true
                }finally{$cmd.Dispose()}
            }
            Ensure-OfflineSyncLedger -Connection $db -IsSqlServer $isSql
            $ledgerExists=$true
        }
        $hash=Get-OfflineSyncRequestHash -Data $Data
        if($ledgerExists){
            $table=$script:OfflineSyncLedgerTable
            $count=@(Get-C257Rows $db $isSql "SELECT COUNT(*) AS IdentityCount FROM [$table] WHERE LocalId=@LocalId AND InstanceId=@InstanceId AND CompanyCode=@CompanyCode" @{LocalId=$id;InstanceId=$InstanceId;CompanyCode=$CompanyCode})
            if($count.Count -ne 1 -or [int]$count[0].IdentityCount -gt 1){throw 'LOCAL UUID ledger identity is ambiguous.'}
            $existing=Get-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql -LocalId $id -InstanceId $InstanceId -CompanyCode $CompanyCode
            if($null -ne $existing){
                if(([string]$existing.UserName).Trim() -cne $user -or ([string]$existing.RequestHash).Trim() -cne $hash){throw 'LOCAL UUID is already bound to a different immutable request or user.'}
                if($preview){return @{success=$false;httpStatus=409;reviewRequired=$true;errorCode='C257_ALREADY_CLAIMED';error='This UUID already has a native ledger entry; Check BUSY, never repost.';localId=$id}}
                return Invoke-C257AccountingReconcile -Record $existing -LocalId $id
            }
        }
        $autoReady=$ledgerExists -and (Test-C257AutoReady $db $isSql $type $InstanceId $CompanyCode)
        $seriesCode=Resolve-OfflineSyncNativeSeriesCode -Connection $db -IsSqlServer $isSql -VchType $type -SeriesName $series
        $number=Get-EffectiveNumberingConfig -VchType $type -SeriesName $series -VoucherDate $date -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($number.success -ne $true){throw 'Current voucher numbering unavailable.'}
        $cfg=Get-OfflineSyncPropertyValue -Object $number -Names @('data') -DefaultValue $number
        $isAuto=ConvertTo-OfflineSyncBool (Get-OfflineSyncPropertyValue -Object $cfg -Names @('is_auto','isAuto') -DefaultValue $false)
        $postingNo=if($isAuto){([string](Get-OfflineSyncPropertyValue -Object $cfg -Names @('next_vch_no','nextVchNo') -DefaultValue '')).Trim()}else{([string]$Data.requestedVchNo).Trim()}
        if(-not $postingNo -or $postingNo.Length -gt 100 -or $postingNo -match '[\x00-\x1f]'){throw 'Native voucher number unavailable or invalid.'}
        $dupe=@(Get-C257Rows $db $isSql 'SELECT VchCode FROM Tran1 WHERE VchType=@Type AND VchSeriesCode=@Series AND LTRIM(RTRIM(VchNo))=@Number' @{Type=$type;Series=$seriesCode;Number=$postingNo})
        if($dupe.Count){throw 'Native voucher number already occupied; no posting.'}
        $plan=Get-C257Plan $db $isSql $payload $type $date $postingNo
        $nativeConfig=$script:VoucherConfig[$type]
        if($null -eq $nativeConfig){throw 'Native accounting voucher configuration is unavailable.'}
        $payloadValidation=Validate-VoucherData $payload $nativeConfig
        if($payloadValidation){throw ([string]$payloadValidation)}
        # Read-only schema probes before any irreversible work. Require the
        # fields essential for proving the resulting native accounting rows.
        [void]@(Get-C257Rows $db $isSql 'SELECT TOP 1 VchCode,VchNo,[Date],Cancelled,VchCancelled,VchSeriesCode FROM Tran1 WHERE VchType=@Type' @{Type=$type})
        [void]@(Get-C257Rows $db $isSql 'SELECT TOP 1 RecType,MasterCode1,Value1,ShortNar FROM Tran2 WHERE VchType=@Type' @{Type=$type})
        [void]@(Get-C257Rows $db $isSql 'SELECT TOP 1 RecType,Method,MasterCode1,[No],Value1,[Date],DueDate,RefCode,NewRefVchType,NewRefVchCode FROM Tran3 WHERE VchType=@Type' @{Type=$type})
        # Establish native New Reference sign and self-linkage on an existing
        # ordinary voucher BEFORE the first attempt. Missing evidence means
        # keep the draft pending; create/inspect a controlled LIVE fixture first.
        $samples=@(Get-C257Rows $db $isSql 'SELECT TOP 20 VchCode,MasterCode1,Value1,[No],DueDate,RefCode FROM Tran3 WHERE VchType=@Type AND RecType=1 AND Method=1 AND NewRefVchType=@Type AND NewRefVchCode=VchCode ORDER BY VchCode DESC' @{Type=$type})
        $evidence=$false
        foreach($sample in $samples){
            $sampleCode=[int]$sample.VchCode
            if(-not ([string]$sample.No).Trim() -or $null -eq $sample.DueDate -or [int]$sample.RefCode -le 0 -or
               ($type -eq 14 -and [decimal]$sample.Value1 -le 0) -or
               ($type -eq 19 -and [decimal]$sample.Value1 -ge 0)){continue}
            $h=@(Get-C257Rows $db $isSql 'SELECT VchCode,[Date] FROM Tran1 WHERE VchCode=@Code AND VchType=@Type AND Cancelled=0 AND VchCancelled=0' @{Code=$sampleCode;Type=$type})
            if($h.Count -ne 1){continue}
            $hd=Get-OfflineSyncDateKey -Value $h[0].Date
            if($hd -lt $start.ToString('yyyy-MM-dd') -or $hd -ge $start.AddYears(1).ToString('yyyy-MM-dd')){continue}
            $a=@(Get-C257Rows $db $isSql 'SELECT MasterCode1,Value1 FROM Tran2 WHERE VchCode=@Code AND VchType=@Type AND RecType=1 AND MasterCode1=@Master' @{Code=$sampleCode;Type=$type;Master=[int]$sample.MasterCode1})
            if($a.Count -ne 1 -or [decimal]$a[0].Value1*[decimal]$sample.Value1 -le 0){continue}
            $pdc=@(Get-C257Rows $db $isSql 'SELECT TOP 1 VchCode FROM Tran2 WHERE VchCode=@Code AND VchType=@Type AND RecType=5' @{Code=$sampleCode;Type=$type})
            if($pdc.Count){continue}
            $evidence=$true;break
        }
        if(-not $evidence){throw 'No existing regular current-fiscal native Method 1 New Reference with verified signed Tran2/Tran3 linkage. Read-only preview stopped; inspect a known LIVE fixture first.'}
        if($preview){return @{success=$true;httpStatus=200;previewOnly=$true;nativeSaveAttempted=$false;nativePostingEnabled=$true;nativeAutoPostingEnabled=[bool]$autoReady;localId=$id;series=$series;proposedVchNo=$postingNo;expectedAccountCount=@($plan.rows).Count;expectedReferenceCount=$plan.referenceCount;expectedTotal=$plan.total}}
        if($auto -and -not $autoReady){throw 'Automatic sync awaits a verified manual voucher of this type in the current fiscal database (and no unresolved outcomes).'}
        if(([string]$Data.accountingExpectedNumber).Trim() -cne $postingNo){throw 'Native number changed after preview; no saving attempted.'}
        # One exclusive claim before entering writer. Even a failed/ambiguous
        # INSERT is a review event rather than an invitation to submit again.
        $claimStarted=$true
        if([int](Add-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -UserName $user -RequestHash $hash -ProcessingToken $token) -ne 1){throw 'Unable to durably claim the accounting UUID.'}
        $claimed=$true
        $claimedRow=Get-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql -LocalId $id -InstanceId $InstanceId -CompanyCode $CompanyCode
        $count=@(Get-C257Rows $db $isSql "SELECT COUNT(*) AS IdentityCount FROM [$table] WHERE LocalId=@LocalId AND InstanceId=@InstanceId AND CompanyCode=@CompanyCode" @{LocalId=$id;InstanceId=$InstanceId;CompanyCode=$CompanyCode})
        if($count.Count -ne 1 -or [int]$count[0].IdentityCount -ne 1 -or $null -eq $claimedRow -or
           ([string]$claimedRow.ProcessingToken).Trim() -cne $token -or ([string]$claimedRow.RequestHash).Trim() -cne $hash){
            throw 'Durable accounting claim ownership is not unique.'
        }
        if([int](Set-OfflineSyncLedgerPhase -Connection $db -IsSqlServer $isSql -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token -Phase 'POSTING_TO_BUSY' -PostingVchNo $postingNo) -ne 1){throw 'Unable to durably set the posting phase.'}
        $max=@(Get-C257Rows $db $isSql 'SELECT MAX(VchCode) AS MaximumCode FROM Tran1')[0].MaximumCode
        # Single-entry BUSY configuration expects Cash/Bank as first account.
        # Preserve every line and New Reference; reorder transient payload only.
        $normalized=@();$i=0
        foreach($r in $plan.rows){$i++;$row=$r.source;$row | Add-Member -NotePropertyName srNo -NotePropertyValue $i -Force
            foreach($ref in @($row.bbaEntries | Where-Object {$null -ne $_})){
                if($ref.refNo -ceq 'AUTO'){$ref.refNo=$postingNo}
                if(([string]$ref.dueDate).Trim()){$ref.dueDate=([datetime]::ParseExact((ConvertTo-OfflineSyncNumberingDate -Value ([string]$ref.dueDate)),'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)).ToString('dd-MM-yyyy')}
            }
            $normalized+=$row
        }
        $payload.accounts=$normalized;$payload.vchNo=$postingNo;$payload.date=$d.ToString('dd-MM-yyyy')
        $payload | Add-Member -NotePropertyName bridgeUserName -NotePropertyValue $user -Force
        $saved=Create-Voucher -Data $payload -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $true -C257ExpectedNumber $postingNo -C257FiscalContext $ctx
        if($saved.success -ne $true -or [int]$saved.data.vchCode -le [int]$max -or ([string]$saved.data.vchNo).Trim() -cne $postingNo -or [bool]$saved.data.approvalRequired){throw 'Native save/returned identity/approval uncertain. Do not retry.'}
        $code=[int]$saved.data.vchCode
        $readCtx=Open-C245NativeReadbackContext -OriginalContext $ctx -InstanceId $InstanceId -CompanyCode $CompanyCode
        $read=$readCtx.connection
        [void](Test-C257NativeReadback $read $isSql $type $code $seriesCode $date $postingNo $plan)
        Get-C257Approval $type $InstanceId $CompanyCode
        if([int](Set-OfflineSyncLedgerSynced -Connection $db -IsSqlServer $isSql -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token -ExpectedStatus 'PROCESSING' -FinalVchNo $postingNo -FinalVchCode $code) -ne 1){throw 'Native accounting was saved but durable finalization failed.'}
        $warning=$null
        if($type -eq 14){
            # Preserve the existing trusted Receipt shadow pilot only.
            if($InstanceId -ieq 'instance_2' -and $CompanyCode -ieq 'Comp0005'){
                try{$shadow=Invoke-BCShadowObserveCreatedReceiptC24 -ReceiptVchCode $code -ExpectedReceiptNo $postingNo -InstanceId $InstanceId -CompanyCode $CompanyCode
                    if($shadow.success -ne $true){$warning='Receipt shadow observation requires review.'}
                }catch{$warning='Receipt shadow observation requires review.'}
            }
            try{$commission=Invoke-BCCommissionAfterVoucherSaved -VchCode $code -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor 'receipt-save'
                if($commission.success -ne $true){$warning=([string]$warning+' Receipt commission requires review.').Trim()}
            }catch{$warning=([string]$warning+' Receipt commission requires review.').Trim()}
        }
        return @{success=$true;httpStatus=200;created=$true;localId=$id;finalVchNo=$postingNo;finalVchCode=$code;reconciliationStatus='SYNCED';warning=$warning;message='Native accounting voucher posted once; Tran1/2/3 and durable ledger verified.'}
    }catch{
        if(-not $claimStarted){return (& $deny $_.Exception.Message)}
        $reason='C257 native outcome requires review: '+$_.Exception.Message
        if($claimed -and $null -ne $db){try{[void](Set-OfflineSyncLedgerReviewRequired -Connection $db -IsSqlServer $isSql -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token -ErrorMessage $reason)}catch{}}
        return @{success=$false;httpStatus=409;reviewRequired=$true;canRetry=$false;localId=$id;errorCode='C257_REVIEW_REQUIRED';error=$reason}
    }finally{
        if($null -ne $read){try{$read.Dispose()}catch{}}
        if($sqlLock -and $null -ne $db){try{$cmd=$db.CreateCommand();try{$cmd.CommandText="EXEC sys.sp_releaseapplock @Resource=@Resource,@LockOwner='Session'";$p=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255);$p.Value=$resource;[void]$cmd.ExecuteNonQuery()}finally{$cmd.Dispose()}}catch{}}
        if($null -ne $db){try{$db.Dispose()}catch{}}
        if($null -ne $fileLock){try{$fileLock.Dispose()}catch{}}
        if($held){try{$mutex.ReleaseMutex()}catch{}}
        if($null -ne $mutex){$mutex.Dispose()}
    }
}
