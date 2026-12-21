# C226 - Explicit, one-attempt LOCAL Return / Delivery / GRN synchronization.
# Supported BUSY voucher types: 3, 4, 10, 11 only.
# NO automatic posting. A read-only preflight must pass before the operator
# can explicitly submit an unchanged draft. No custom Bill Sundry lists/gates.
# Runtime errors after a durable POSTING_TO_BUSY claim are REVIEW_REQUIRED:
# the native BUSY COM call is NEVER automatically retried.
# This module is loaded from the end of offline_voucher_sync.ps1 after helpers.
# Native COM posting is DISABLED BY DEFAULT. For a controlled TEST database,
# the operator must explicitly set BUSYWEB_C226_NATIVE_POSTING=1 in the Main
# API process environment. Preview, draft saves and catalogs stay available.
# No per-company allowlists, native Bill Sundry gates or automatic posting.

function Test-C226NativeSnapshot {
    param($Connection, [bool]$IsSqlServer, [int]$Code, [int]$Type,
        $Payload, [string]$PostingNo, [string]$Series, [string]$Date,
        [int]$OriginalCode = 0, [int]$OriginalType = 0)
    if ($Code -le 0) { throw 'Native voucher code is missing.' }
    $p = @{ Code = $Code; Type = $Type }
    $headers = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT VchCode,VchType,VchNo,[Date],VchSeriesCode,MasterCode1,TranType,Cancelled,VchCancelled
FROM Tran1 WHERE VchCode=@Code AND VchType=@Type
'@ -Parameters $p)
    if ($headers.Count -ne 1) { throw 'Native voucher header is absent or ambiguous.' }
    $h = $headers[0]
    if ([int]$h.Cancelled -ne 0 -or [int]$h.VchCancelled -ne 0) { throw 'Native voucher is cancelled.' }
    $nativeSeries = Normalize-OfflineSyncSeriesName -Value (
        Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer -Code ([int]$h.VchSeriesCode)) -VchType $Type
    $wantedSeries = Normalize-OfflineSyncSeriesName -Value $Series -VchType $Type
    $nativeParty = Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer -Code ([int]$h.MasterCode1)
    if (([string]$h.VchNo).Trim() -cne $PostingNo -or
        $nativeSeries -ine $wantedSeries -or
        $nativeParty -cne ([string]$Payload.party).Trim() -or
        (Get-OfflineSyncDateKey -Value $h.Date) -cne $Date) {
        throw 'Native header number, series, party or date differs from LOCAL evidence.'
    }
    if ($Type -in @(4,11) -and [int]$h.TranType -ne 3) {
        throw 'Native Delivery/GRN TranType must be 3.'
    }
    # No assumption that an item line uses the same RecType in every BUSY type.
    # ALL item-master rows must be explainable one-for-one by the source draft.
    $nativeItems = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT I.SrNo,I.RecType,I.MasterCode1,I.Value1,I.D5
FROM Tran2 I INNER JOIN Master1 M ON M.Code=I.MasterCode1
WHERE M.MasterType=6 AND I.VchCode=@Code AND I.VchType=@Type ORDER BY I.SrNo,I.RecType
'@ -Parameters $p)
    $items = @($Payload.items | Where-Object { $null -ne $_ -and ([string]$_.itemName).Trim() })
    if ($nativeItems.Count -ne $items.Count) { throw 'Native item count differs; review native Tran2 rows.' }
    for ($i=0; $i -lt $items.Count; $i++) {
        $row = $nativeItems[$i]; $item = $items[$i]
        $nativeName = Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer -Code ([int]$row.MasterCode1)
        $itemCode = 0; try { $itemCode = [int]$item.itemCode } catch {}
        $qty = [decimal]$item.qty
        $amount = [decimal]$item.amount
        if ([int]$row.SrNo -ne ($i+1) -or $nativeName -cne ([string]$item.itemName).Trim() -or
            ($itemCode -gt 0 -and [int]$row.MasterCode1 -ne $itemCode) -or
            [math]::Abs([decimal]$row.Value1) -gt [decimal]1000000000000 -or
            [math]::Abs([math]::Abs([decimal]$row.Value1) - $qty) -gt [decimal]0.001 -or
            [math]::Abs([math]::Abs([decimal]$row.D5) - [math]::Abs($amount)) -gt [decimal]0.02) {
            throw ('Native item quantity, code or amount differs at line '+($i+1)+'.')
        }
    }
    # BUSY native masters decide which Bill Sundries are permitted; only the
    # AFTER-SAVE identity and amounts are compared, with no type/name allowlist.
    $expectedSundries = @($Payload.billSundries | Where-Object { $null -ne $_ -and ([string]$_.name).Trim() })
    $actualSundries = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT SrNo,MasterCode1,Value3 FROM Tran2
WHERE VchCode=@Code AND VchType=@Type AND RecType=3 ORDER BY SrNo
'@ -Parameters $p)
    if ($actualSundries.Count -ne $expectedSundries.Count) {
        throw 'Native Bill Sundry row count differs from the LOCAL draft.'
    }
    for ($i=0; $i -lt $expectedSundries.Count; $i++) {
        $nativeName = Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer -Code ([int]$actualSundries[$i].MasterCode1)
        if ($nativeName -cne ([string]$expectedSundries[$i].name).Trim() -or
            [math]::Abs([decimal]$actualSundries[$i].Value3 - [decimal]$expectedSundries[$i].amount) -gt [decimal]0.02) {
            throw ('Native Bill Sundry differs at line '+($i+1)+'.')
        }
    }
    if ($Type -in @(3,10)) {
        $returnMode=([string]$Payload.offlineReturnRefMode).Trim()
        if ($returnMode -ceq 'NEW_REF') {
            # A native standalone Return must create a NEW bill reference,
            # never reduce/consume an earlier original. Verify the party,
            # reference number, Method 1 and signed amount after native save.
            $newRows = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [No] AS RefNo,Method,RecType,MasterCode1,Value1 FROM Tran3
WHERE VchCode=@Code AND VchType=@Type AND RecType=1
'@ -Parameters $p)
            $expectedRefs=@($Payload.refEntries)
            if ($newRows.Count -ne 1 -or $expectedRefs.Count -ne 1 -or
                [int]$newRows[0].Method -ne 1 -or
                [int]$newRows[0].MasterCode1 -ne [int]$h.MasterCode1 -or
                ([string]$newRows[0].RefNo).Trim() -cne $PostingNo) {
                throw 'Standalone Return native New Ref identity/method mismatch.'
            }
            $wantedAmount=[decimal]$expectedRefs[0].amount
            $wantedSigned=if($Type -eq 10){ -$wantedAmount }else{ $wantedAmount }
            if ([math]::Abs([decimal]$newRows[0].Value1-$wantedSigned) -gt [decimal]0.02) {
                throw 'Standalone Return New Ref signed amount mismatch.'
            }
        } elseif ($returnMode -ceq 'AGAINST_ORIGINAL') {
            $linked = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT R.RefCode FROM Tran3 R INNER JOIN Tran3 O ON O.RefCode=R.RefCode
WHERE R.VchCode=@Code AND R.VchType=@Type AND R.Method=2 AND R.RecType=1
AND O.VchCode=@OriginalCode AND O.VchType=@OriginalType AND O.Method=1 AND O.RecType=1
AND O.MasterCode1=R.MasterCode1
'@ -Parameters @{Code=$Code;Type=$Type;OriginalCode=$OriginalCode;OriginalType=$OriginalType})
            if ($linked.Count -eq 0) { throw 'Native Return has no proven reference to its original voucher.' }
        } else { throw 'Native Return reference mode missing or unrecognized.' }
    } else {
        $bba = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT RecType FROM Tran3 WHERE VchCode=@Code AND VchType=@Type
'@ -Parameters $p)
        if ($bba.Count -ne 0) { throw 'Delivery/GRN unexpectedly created financial reference rows.' }
    }
    return $true
}

function Invoke-OfflineNewDocumentSyncC226 {
    param([Parameter(Mandatory=$true)]$Data,[Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode)
    $type = 0; try {$type=[int]$Data.vchType}catch{}
    $id = ([string]$Data.localId).Trim()
    $deny = {
        param([string]$Code,[string]$Message,[int]$Status=422)
        return @{success=$false;created=$false;nativeSaveAttempted=$false;
            httpStatus=$Status;errorCode=$Code;error=$Message;localId=$id;retryable=$false;canRetry=$false}
    }
    if ($type -notin @(3,4,10,11)) {return (& $deny 'C226_TYPE' 'Unknown Return/Delivery/GRN type.' 400)}
    if ($id -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') {
        return (& $deny 'C226_UUID' 'Permanent LOCAL UUID required.' 400)
    }
    $preview = ([string]$Data.documentPreview -ceq 'READ_ONLY')
    $intent=([string]$Data.documentSyncIntent).Trim()
    $autoRequested=($intent -ceq 'C227_NATIVE_AUTO_V1')
    if ($intent -cne 'C226_NATIVE_MANUAL_V1' -and -not $autoRequested) {
        return (& $deny 'C227_INTENT' 'A supported manual or explicitly gated automatic intent is required.' 403)
    }
    $autoMarker=([string]$Data.documentNewLocalMarker).Trim()
    if ($autoRequested -and $autoMarker -notin @('C227_NEW_LOCAL_V1','C230_EXPLICIT_ENROLLMENT_V1')) {
        return (& $deny 'C230_AUTO_MARKER' 'Automatic posting requires a new-document or explicitly enrolled existing-draft marker.' 403)
    }
    $user = ([string]$AuthResult.user.name).Trim()
    if (-not $user -or ([string]$Data.instanceId).Trim() -cne $InstanceId -or
        ([string]$Data.companyCode).Trim() -cne $CompanyCode -or
        ([string]$Data.userName).Trim() -cne $user) {
        return (& $deny 'C226_SCOPE' 'Authenticated company and user do not match the saved draft.' 403)
    }
    $original = $Data.payload
    if ($null -eq $original -or [int]$original.vchType -ne $type) {
        return (& $deny 'C226_PAYLOAD' 'Immutable saved type/payload unavailable.')
    }
    $returnMode=if($type -in @(3,10)){([string]$original.offlineReturnRefMode).Trim()}else{''}
    if($type -in @(3,10) -and $returnMode -notin @('NEW_REF','AGAINST_ORIGINAL')) {
        return (& $deny 'C229_RETURN_MODE' 'Return must explicitly specify NEW_REF or legacy AGAINST_ORIGINAL.' 409)
    }
    if($returnMode -ceq 'NEW_REF') {
        if ($null -ne $original.offlineOriginal) {
            return (& $deny 'C229_NEW_REF_LINK' 'Standalone New Ref cannot contain a previous original voucher.' 409)
        }
        $refArray=@($original.refEntries | Where-Object {$null -ne $_})
        if($refArray.Count -ne 1 -or [int]$refArray[0].refType -ne 1 -or
            -not ([string]$refArray[0].refNo).Trim() -or
            [decimal]$refArray[0].amount -le 0) {
            return (& $deny 'C229_NEW_REF' 'Exactly one positive, independent New Ref (Method 1) is required.' 409)
        }
    }
    $series = ([string]$Data.requestedVchSeries).Trim()
    if (-not $series -or $series -cne ([string]$original.vchSeries).Trim()) {
        return (& $deny 'C226_SERIES' 'LOCAL series changed.')
    }
    try {
        $date=ConvertTo-OfflineSyncNumberingDate -Value ([string]$Data.voucherDate)
        $payloadDate=ConvertTo-OfflineSyncNumberingDate -Value ([string]$original.date)
        if ($date -cne $payloadDate) {throw 'Date changed'}
    } catch {return (& $deny 'C226_DATE' 'LOCAL voucher date is invalid or has changed.')}
    $items=@($original.items | Where-Object {$null -ne $_ -and ([string]$_.itemName).Trim()})
    if ($items.Count -lt 1 -or $items.Count -gt 100) {return (& $deny 'C226_ITEMS' 'Require 1 to 100 item lines.')}
    foreach ($item in $items) {
        try {
            if (-not ([string]$item.itemName).Trim() -or [decimal]$item.qty -le 0 -or
                [decimal]$item.qty -gt [decimal]1000000000 -or
                [decimal]$item.amount -lt 0) {throw 'Invalid line'}
        } catch {return (& $deny 'C226_LINE' 'A LOCAL item quantity or amount is invalid.')}
    }
    # Per-type Add permission and allowed series are re-read from the current
    # native MobileUserPreference record. Cached browser authorization cannot
    # authorize a COM write. This is a voucher permission check, NOT a custom
    # Bill Sundry code/name gate; all sundries use current BUSY masters.
    $isAdmin=$false
    if (Get-Command Test-IsPermissionAdminUser -CommandType Function -ErrorAction SilentlyContinue) {
        $isAdmin=[bool](Test-IsPermissionAdminUser -User $AuthResult.user)
    }
    if (-not $isAdmin) {
        if (-not (Get-Command Get-UserPermissions -CommandType Function -ErrorAction SilentlyContinue)) {
            return (& $deny 'C226_PERMISSION_UNAVAILABLE' 'Native Add permissions cannot be read.' 409)
        }
        $currentPermissions=Get-UserPermissions -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $currentPermissions -or -not $currentPermissions.success) {
            return (& $deny 'C226_PERMISSION_UNVERIFIED' 'Current authenticated company permissions unavailable.' 409)
        }
        $rows=@($currentPermissions.data | Where-Object {
            ([string]$_.name).Trim() -ieq $user
        })
        if ($rows.Count -ne 1) {
            return (& $deny 'C226_PERMISSION_ROW' 'A unique current permission row for this BUSY user is required.' 403)
        }
        $addKey=switch ($type) {3{'C5'} 4{'I5'} 10{'I3'} 11{'C7'}}
        $addValue=Get-OfflineSyncPropertyValue -Object $rows[0] -Names @($addKey) -DefaultValue $null
        $addNumber=0
        if ($null -eq $addValue -or
            -not [int]::TryParse(([string]$addValue).Trim(),[ref]$addNumber) -or $addNumber -eq 0) {
            return (& $deny 'C226_NO_ADD_PERMISSION' 'Current native Add permission is not granted for this voucher type.' 403)
        }
        $m1=([string](Get-OfflineSyncPropertyValue -Object $rows[0] -Names @('M1') -DefaultValue '')).Trim()
        if ($m1) {
            try {$seriesRules=$m1 | ConvertFrom-Json -ErrorAction Stop} catch {
                return (& $deny 'C226_SERIES_PERMISSION_INVALID' 'Current voucher-series permission configuration is malformed.' 409)
            }
            $list=Get-OfflineSyncPropertyValue -Object $seriesRules -Names @([string]$type) -DefaultValue $null
            if ($null -ne $list) {
                if ($list -isnot [array]) {
                    return (& $deny 'C226_SERIES_PERMISSION_INVALID' 'Native voucher-series permission list is invalid.' 409)
                }
                $seriesAllowed=@($list | Where-Object { ([string]$_).Trim() -ieq $series })
                if (@($list).Count -gt 0 -and $seriesAllowed.Count -eq 0) {
                    return (& $deny 'C226_SERIES_DENIED' 'Current BUSY user is not authorized for this voucher series.' 403)
                }
            }
        }
    }
    $payload = Copy-OfflineSyncObject -Object $original
    $approval = Get-VoucherApprovalConfig -VchType $type -InstanceId $InstanceId -CompanyCode $CompanyCode
    if ($null -eq $approval -or $approval.success -ne $true) {
        return (& $deny 'C226_APPROVAL' 'Current document approval policy cannot be verified.' 409)
    }
    $approvalMode=-1
    $approvalRaw=Get-OfflineSyncPropertyValue -Object $approval.data -Names @('approval_mode_value') -DefaultValue $null
    if ($null -eq $approvalRaw -or -not [int]::TryParse(([string]$approvalRaw).Trim(),[ref]$approvalMode) -or
        $approvalMode -notin @(0,1)) {
        return (& $deny 'C226_APPROVAL_WEB' 'WEB/BOTH/unknown approval requires a separate approved workflow.' 409)
    }
    $allowed = Invoke-OfflineVoucherCurrentAccessChecks -AuthResult $AuthResult -Payload $payload `
        -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $allowed.success) {return $allowed}
    $payload=$allowed.data
    $cfg=$script:VoucherConfig[$type]
    if ($null -eq $cfg) {return (& $deny 'C226_NATIVE_TYPE' 'Voucher type not configured in BUSY.')}
    $validation=Validate-VoucherData $payload $cfg
    if ($validation) {return (& $deny 'C226_NATIVE_VALIDATION' ([string]$validation))}

    $db=$null;$fileLock=$null;$mutex=$null;$mutexHeld=$false;$appLockHeld=$false
    $nativeReadConnection=$null
    $appResource='';$isSql=$false;$ledgerClaimed=$false;$postingNo='';$token=[guid]::NewGuid().ToString('N')
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return (& $deny 'C226_DB' 'Current fiscal BUSY database unavailable.' 503)
        }
        $db=$ctx.connection;$isSql=([int]$ctx.dbType -eq 1)
        # Same BDS cross-host lock as existing C212 document writer.
        if (-not $isSql -and -not $preview) {
            $dbFile=([string]$ctx.database).Trim()
            if (-not (Test-Path -LiteralPath $dbFile -PathType Leaf)) {
                return (& $deny 'C226_BDS_PATH' 'Fiscal BDS path missing.' 409)
            }
            try {
                $fileLock=[IO.File]::Open(($dbFile+'.BusyWebDocSync.lock'),[IO.FileMode]::OpenOrCreate,
                    [IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
            } catch {return (& $deny 'C226_BDS_BUSY' 'Shared company document lock busy.' 409)}
        }
        $lockText=([string]$ctx.database).ToUpperInvariant()+'|'+$type+'|'+$series.ToUpperInvariant()
        $sha=[Security.Cryptography.SHA256]::Create()
        try { $lockKey=(-join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($lockText)) |
            ForEach-Object {$_.ToString('x2')})) } finally {$sha.Dispose()}
        $mutex=[Threading.Mutex]::new($false,('Global\BusyWeb_Doc_'+$lockKey.Substring(0,32)))
        try {$mutexHeld=$mutex.WaitOne(0)} catch [Threading.AbandonedMutexException] {$mutexHeld=$true}
        if (-not $mutexHeld) {return (& $deny 'C226_SERIES_BUSY' 'Document series being processed.' 409)}
        if ($isSql) {
            $appResource='BusyWeb_OfflineDoc_'+$lockKey.Substring(0,48)
            $cmd=$db.CreateCommand()
            try {
                $cmd.CommandText=@'
DECLARE @Result int;
EXEC @Result=sys.sp_getapplock @Resource=@Resource,@LockMode='Exclusive',@LockOwner='Session',@LockTimeout=0;
SELECT @Result;
'@
                $pa=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255);$pa.Value=$appResource
                if ([int]$cmd.ExecuteScalar() -lt 0) {return (& $deny 'C226_SQL_BUSY' 'SQL series posting lock busy.' 409)}
                $appLockHeld=$true
            } finally {$cmd.Dispose()}
        }
        $parentCode=0;$parentType=0
        if ($type -in @(3,10) -and $returnMode -ceq 'AGAINST_ORIGINAL') {
            $parentType=if($type -eq 3){9}else{2}
            $parent=$original.offlineOriginal
            $parentCode=0;try{$parentCode=[int]$parent.vchCode}catch{}
            if ($null -eq $parent -or $parentCode -le 0 -or [int]$parent.originalType -ne $parentType -or
                -not ([string]$parent.vchNo).Trim()) {
                return (& $deny 'C226_ORIGINAL' 'Verified original voucher identity absent. Reconnect and reselect original.' 409)
            }
            $head=@(Get-C192NativeReadRows -Connection $db -IsSqlServer $isSql -Sql @'
SELECT VchCode,VchType,VchNo,[Date],VchSeriesCode,MasterCode1,Cancelled,VchCancelled
FROM Tran1 WHERE VchCode=@Code AND VchType=@Type
'@ -Parameters @{Code=$parentCode;Type=$parentType})
            if ($head.Count -ne 1 -or [int]$head[0].Cancelled -ne 0 -or [int]$head[0].VchCancelled -ne 0) {
                return (& $deny 'C226_PARENT_CHANGED' 'Original voucher no longer uniquely valid.' 409)
            }
            $parentParty=Get-OfflineSyncMasterName -Connection $db -IsSqlServer $isSql -Code ([int]$head[0].MasterCode1)
            $parentSeries=Normalize-OfflineSyncSeriesName -Value (
                Get-OfflineSyncMasterName -Connection $db -IsSqlServer $isSql -Code ([int]$head[0].VchSeriesCode)) -VchType $parentType
            $savedParentSeries=([string]$parent.vchSeries).Trim()
            if (([string]$head[0].VchNo).Trim() -cne ([string]$parent.vchNo).Trim() -or
                ($savedParentSeries -and $parentSeries -ine (Normalize-OfflineSyncSeriesName -Value $savedParentSeries -VchType $parentType)) -or
                $parentParty -cne ([string]$original.party).Trim() -or
                (Get-OfflineSyncDateKey -Value $head[0].Date) -cne (Get-OfflineSyncDateKey -Value $parent.date)) {
                return (& $deny 'C226_PARENT_MISMATCH' 'Native original number/date/party differs from saved evidence.' 409)
            }
            $history=Get-ReturnHistory -OrigVchType $parentType -OrigVchCode $parentCode `
                -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -eq $history -or $history.success -ne $true -or -not (@($history.itemSummary).Count -gt 0)) {
                return (& $deny 'C226_RETURN_HISTORY' 'Current native return quantities unavailable.' 409)
            }
            $available=@{}
            foreach ($h in @($history.itemSummary)) {
                $code=([string]$h.itemCode).Trim()
                if (-not $code -or $available.ContainsKey($code)) {
                    return (& $deny 'C226_PARENT_ITEMS' 'Original item identity ambiguous.' 409)
                }
                $available[$code]=[decimal]$h.availableQty
            }
            $requested=@{}
            foreach($item in $items) {
                $code=([string]$item.itemCode).Trim()
                if (-not $code -or -not $available.ContainsKey($code)) {
                    return (& $deny 'C226_ITEM_CODE' 'Return item lacks an original matching BUSY item code.' 409)
                }
                if (-not $requested.ContainsKey($code)) {$requested[$code]=[decimal]0}
                $requested[$code]+=[decimal]$item.qty
            }
            foreach($code in @($requested.Keys)) {
                if ($requested[$code] -gt $available[$code] + [decimal]0.001) {
                    return (& $deny 'C226_RETURN_QTY' 'Return quantity exceeds current native availability.' 409)
                }
            }
            $against=@($original.refEntries | Where-Object {
                [int]$_.refType -eq 2 -and ([string]$_.refNo).Trim() -ceq ([string]$parent.vchNo).Trim()})
            if ($against.Count -ne 1) {
                return (& $deny 'C226_AGAINST_REF' 'Exactly one Against reference to the verified original is required.' 409)
            }
        }
        $ledgerExists=$false
        if ($isSql) {
            $probe=$db.CreateCommand()
            try {$probe.CommandText="SELECT CASE WHEN OBJECT_ID('dbo.BusyCloudOfflineVoucherSync','U') IS NULL THEN 0 ELSE 1 END";
                $ledgerExists=([int]$probe.ExecuteScalar() -eq 1)}finally{$probe.Dispose()}
        } else {$ledgerExists=Test-OfflineSyncAccessTableExists -Connection $db -TableName $script:OfflineSyncLedgerTable}
        if (-not $preview) {Ensure-OfflineSyncLedger -Connection $db -IsSqlServer $isSql}
        if ($ledgerExists -or -not $preview) {
            $existing=Get-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql `
                -LocalId $id -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -ne $existing) {
                return (& $deny 'C226_ALREADY_CLAIMED' ('Native ledger already has status '+[string]$existing.Status+'. Never repost.') 409)
            }
        }
        $number=Get-EffectiveNumberingConfig -VchType $type -SeriesName $series `
            -VoucherDate $date -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $number -or -not $number.success) {
            return (& $deny 'C226_NUMBERING' 'Current native numbering is unavailable.' 409)
        }
        $config=Get-OfflineSyncPropertyValue -Object $number -Names @('data') -DefaultValue $number
        $isAuto=ConvertTo-OfflineSyncBool (Get-OfflineSyncPropertyValue -Object $config -Names @('is_auto','isAuto') -DefaultValue $false)
        $postingNo=if($isAuto){([string](Get-OfflineSyncPropertyValue -Object $config -Names @('next_vch_no','nextVchNo') -DefaultValue '')).Trim()}else{([string]$Data.requestedVchNo).Trim()}
        if (-not $isAuto -and $postingNo -cne ([string]$original.vchNo).Trim()) {
            return (& $deny 'C226_MANUAL_NUMBER' 'Requested manual number differs from LOCAL draft.' 409)
        }
        if (-not $postingNo -or $postingNo.Length -gt 100 -or $postingNo -match '[\x00-\x1f]') {
            return (& $deny 'C226_NO_INVALID' 'Current native voucher number invalid.' 409)
        }
        $found=Find-OfflinePostedVoucher -Connection $db -IsSqlServer $isSql -VchType $type `
            -VchNo $postingNo -SeriesName $series
        if ($null -ne $found) {return (& $deny 'C226_DUPLICATE' 'BUSY number already occupied; do not post.' 409)}
        if ($preview) {
            return @{success=$true;previewOnly=$true;nativeSaveAttempted=$false;httpStatus=200;
                localId=$id;documentType=$type;series=$series;proposedVchNo=$postingNo;
                referenceMode=$returnMode;expectedNewRefNo=if($returnMode -ceq 'NEW_REF'){$postingNo}else{$null};
                expectedItemCount=$items.Count;originalReverified=($returnMode -ceq 'AGAINST_ORIGINAL');
                nativePostingEnabled=([string]$env:BUSYWEB_C226_NATIVE_POSTING -ceq '1');
                nativeAutoPostingEnabled=(([string]$env:BUSYWEB_C226_NATIVE_POSTING -ceq '1') -and
                    ([string]$env:BUSYWEB_C227_AUTO_DOC_SYNC -ceq '1'));
                message='C226/C227 read-only native preflight passed. No posting or ledger changes.'}
        }
        # The native writer remains OFF unless explicitly opted in; automatic
        # mode additionally requires its own independent test-process switch.
        # No ordinary C227 installation, build or Main restart enables posting.
        if ($autoRequested -and ([string]$env:BUSYWEB_C227_AUTO_DOC_SYNC -cne '1')) {
            return (& $deny 'C227_AUTO_POSTING_DISABLED' 'Automatic posting disabled until a controlled test enables the C227 server switch.' 403)
        }
        if (([string]$env:BUSYWEB_C226_NATIVE_POSTING -cne '1')) {
            return (& $deny 'C226_POSTING_DISABLED' 'C226 native posting is disabled by default. Test drafts and read-only preview first; enable only in a controlled BUSY test environment.' 403)
        }
        $hash=Get-OfflineSyncRequestHash -Data $Data
        $claimed=Add-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql -Data $Data `
            -InstanceId $InstanceId -CompanyCode $CompanyCode -UserName $user `
            -RequestHash $hash -ProcessingToken $token
        if ([int]$claimed -ne 1) {return (& $deny 'C226_CLAIM' 'Durable localId claim failed.' 409)}
        $ledgerClaimed=$true
        if ([int](Set-OfflineSyncLedgerPhase -Connection $db -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token `
            -Phase 'POSTING_TO_BUSY' -PostingVchNo $postingNo) -ne 1) {
            throw 'Could not transition durable ledger to native posting.'
        }
        $payload | Add-Member -MemberType NoteProperty -Name vchNo -Value $postingNo -Force
        if ($returnMode -ceq 'NEW_REF') {
            # The native numbering decision can differ from a stale offline
            # auto-number. Change only the transient payload, not the stored
            # immutable LOCAL draft or its permanent localId.
            $payloadRefRows=@($payload.refEntries)
            $payloadRefRows[0].refNo=$postingNo
        }
        $payload | Add-Member -MemberType NoteProperty -Name vchSeries -Value $series -Force
        $payload | Add-Member -MemberType NoteProperty -Name date -Value (
            [datetime]::ParseExact($date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture).ToString('dd-MM-yyyy')) -Force
        $payload | Add-Member -MemberType NoteProperty -Name bridgeUserName -Value $user -Force
        # Exactly one native SaveVchFromXML. Save failure is still an uncertain
        # native outcome: there is no automatic retry or second save call.
        $save=Create-Voucher -Data $payload -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $true
        if ($null -eq $save -or $save.success -ne $true) {
            throw ('Native BUSY save failed/uncertain: '+[string]$save.error)
        }
        $code=0;try{$code=[int]$save.data.vchCode}catch{}
        if ($code -le 0 -or ([string]$save.data.vchNo).Trim() -cne $postingNo -or
            [bool]$save.data.approvalRequired) {
            throw 'Native code, number or approval outcome not verified.'
        }
        # C245: Native BUSY COM uses an independent DB connection. Open
        # a fresh provider-neutral reader after the ONLY native save.
        $nativeReadContext=Open-C245NativeReadbackContext -OriginalContext $ctx `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        $nativeReadConnection=$nativeReadContext.connection
        [void](Test-C226NativeSnapshot -Connection $nativeReadConnection -IsSqlServer $isSql -Code $code -Type $type `
            -Payload $original -PostingNo $postingNo -Series $series -Date $date `
            -OriginalCode $parentCode -OriginalType $parentType)
        $finished=Set-OfflineSyncLedgerSynced -Connection $db -IsSqlServer $isSql -Data $Data `
            -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token `
            -ExpectedStatus 'PROCESSING' -FinalVchNo $postingNo -FinalVchCode $code
        if ([int]$finished -ne 1) {throw 'Native saved but ledger could not confirm SYNCHED state.'}
        return @{success=$true;created=$true;httpStatus=200;localId=$id;
            reconciliationStatus='SYNCED';finalVchNo=$postingNo;finalVchCode=$code;
            message='BUSY native voucher saved once and full header, item, sundry and reference readback verified.'}
    } catch {
        if (-not $ledgerClaimed) {return (& $deny 'C226_PRE_SAVE_FAILED' $_.Exception.Message 409)}
        $reason='C226_NATIVE_OUTCOME_UNCERTAIN: '+$_.Exception.Message
        if ($null -ne $db) {try {
            [void](Set-OfflineSyncLedgerReviewRequired -Connection $db -IsSqlServer $isSql -Data $Data `
                -InstanceId $InstanceId -CompanyCode $CompanyCode -ProcessingToken $token -ErrorMessage $reason)
        } catch {}}
        return @{success=$false;httpStatus=409;reviewRequired=$true;canRetry=$false;
            retryable=$false;localId=$id;errorCode='C226_REVIEW_REQUIRED';error=$reason}
    } finally {
        if ($null -ne $nativeReadConnection) {
            try { $nativeReadConnection.Close() } catch {}
            try { $nativeReadConnection.Dispose() } catch {}
        }
        if ($appLockHeld -and $null -ne $db) {
            try {
                $cmd=$db.CreateCommand()
                try {$cmd.CommandText="EXEC sys.sp_releaseapplock @Resource=@Resource,@LockOwner='Session';";
                    $pa=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255);$pa.Value=$appResource;
                    [void]$cmd.ExecuteNonQuery()}finally{$cmd.Dispose()}
            } catch {}
        }
        if ($null -ne $db) {try{$db.Close()}catch{};try{$db.Dispose()}catch{}}
        if ($null -ne $fileLock) {try{$fileLock.Dispose()}catch{}}
        if ($mutexHeld -and $null -ne $mutex) {try{$mutex.ReleaseMutex()}catch{}}
        if ($null -ne $mutex) {$mutex.Dispose()}
    }
}

# C226 manual Check BUSY: independent type-specific reconciliation. It NEVER
# calls Create-Voucher or converts an uncertain outcome into a retryable one.
function Invoke-C226ReconcileRecord {
    param($Connection,[bool]$IsSqlServer,$Record,[string]$LocalId,
        [string]$InstanceId,[string]$CompanyCode)
    $type=[int]$Record.VchType
    $status=([string]$Record.Status).Trim().ToUpperInvariant()
    if ($status -eq 'SYNCED') {
        return @{success=$true;httpStatus=200;reconciliationStatus='SYNCED';localId=$LocalId;
            finalVchNo=([string]$Record.FinalVchNo).Trim();
            finalVchCode=if($null -ne $Record.FinalVchCode){[int]$Record.FinalVchCode}else{$null};
            message='C226 previously verified against native BUSY readback.'}
    }
    if ($status -ne 'REVIEW_REQUIRED' -or
        -not [string]::IsNullOrWhiteSpace([string]$Record.ProcessingToken)) {
        return @{success=$false;httpStatus=409;reviewRequired=$true;
            errorCode='C226_RECONCILE_STATE';error='Only tokenless REVIEW_REQUIRED records are eligible for read-only reconciliation; no retry.'}
    }
    try {$data=([string]$Record.RequestPayload) | ConvertFrom-Json -ErrorAction Stop} catch {
        return @{success=$false;httpStatus=409;reviewRequired=$true;
            errorCode='C226_ORIGINAL_PAYLOAD_MISSING';error='Immutable original request is unreadable.'}
    }
    $expected=$data.payload
    if ($null -eq $expected -or [int]$expected.vchType -ne $type) {
        return @{success=$false;httpStatus=409;reviewRequired=$true;
            errorCode='C226_RECONCILE_TYPE';error='Original request voucher type mismatch.'}
    }
    $series=([string]$Record.VchSeries).Trim()
    $number=([string]$Record.PostingVchNo).Trim()
    if (-not $number -or -not $series) {
        return @{success=$false;httpStatus=409;reviewRequired=$true;
            errorCode='C226_POSTING_IDENTITY_MISSING';error='Posting candidate number or series was not durably stored.'}
    }
    try {
        $date=ConvertTo-OfflineSyncNumberingDate -Value ([string]$data.voucherDate)
        $possible=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT VchCode FROM Tran1 WHERE VchType=@Type AND LTRIM(RTRIM(VchNo))=@No
'@ -Parameters @{Type=$type;No=$number})
        if ($possible.Count -ne 1) {
            throw ('Candidate native voucher count is '+$possible.Count+' (must be 1).')
        }
        $code=[int]$possible[0].VchCode
        $parentCode=0;$parentType=0
        if ($type -in @(3,10) -and ([string]$expected.offlineReturnRefMode).Trim() -ceq 'AGAINST_ORIGINAL') {
            $parentCode=[int]$expected.offlineOriginal.vchCode
            $parentType=if($type -eq 3){9}else{2}
            if ($parentCode -le 0 -or [int]$expected.offlineOriginal.originalType -ne $parentType) {
                throw 'Saved original Return reference is not usable.'
            }
        }
        [void](Test-C226NativeSnapshot -Connection $Connection -IsSqlServer $IsSqlServer `
            -Code $code -Type $type -Payload $expected -PostingNo $number -Series $series `
            -Date $date -OriginalCode $parentCode -OriginalType $parentType)
        [void](Set-OfflineSyncLedgerSynced -Connection $Connection -IsSqlServer $IsSqlServer `
            -Data @{localId=$LocalId} -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ExpectedStatus 'REVIEW_REQUIRED' -FinalVchNo $number -FinalVchCode $code `
            -WarningMessage 'Confirmed by C226 manual readback; no second native save.')
        return @{success=$true;httpStatus=200;reconciliationStatus='SYNCED';localId=$LocalId;
            finalVchNo=$number;finalVchCode=$code;
            message='C226 native Return/Delivery/GRN verified; no native retry occurred.'}
    } catch {
        return @{success=$false;httpStatus=409;reviewRequired=$true;
            reconciliationStatus='REVIEW_REQUIRED';localId=$LocalId;
            errorCode='C226_NATIVE_RECONCILIATION_UNCERTAIN';
            error=('No retry. Manual BUSY reconciliation required: '+$_.Exception.Message)}
    }
}
