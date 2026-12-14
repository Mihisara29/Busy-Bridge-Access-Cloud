# BusyCloud Sales Commission V1 -- FINANCIAL YEAR database ONLY.
# Designed for Windows PowerShell 5.1 / 32-bit Jet OLE DB and SqlClient.
# Never updates BUSY native financial tables.
# Depends on modules/vch_setting.ps1 and modules/web_approval.ps1.

function Open-BCCommissionContext {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx = Get-WebApprovalFiscalDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $ctx -or -not $ctx.connection -or $ctx.scope -ne 'FISCAL') { throw 'Fiscal database resolver did not return a verified fiscal context.' }
    return $ctx
}

function New-BCCommissionCommand {
    param($Context,[string]$Sql,[object[]]$Values=@(),$Transaction=$null)
    $cmd=$Context.connection.CreateCommand()
    $cmd.CommandTimeout=20
    if ($null -ne $Transaction) {$cmd.Transaction=$Transaction}
    # SQL uses named params; Jet uses positional parameters, in this exact order.
    for ($i=$Values.Count-1;$i -ge 0;$i--) {
        $token='@p'+$i
        if ([int]$Context.dbType -eq 0) { $Sql=$Sql.Replace($token, '?') }
    }
    $cmd.CommandText=$Sql
    for($i=0;$i -lt $Values.Count;$i++) {
        $v=$Values[$i]
        if($null -eq $v) {$v=[DBNull]::Value}
        if([int]$Context.dbType -eq 1) {
            $pname='@p'+$i
            if($v -is [int] -or $v -is [long]) {
                $p=$cmd.Parameters.Add($pname,[System.Data.SqlDbType]::Int)
            } elseif($v -is [datetime]) {
                $p=$cmd.Parameters.Add($pname,[System.Data.SqlDbType]::DateTime2)
            } elseif($v -is [decimal] -or $v -is [double]) {
                $p=$cmd.Parameters.Add($pname,[System.Data.SqlDbType]::Decimal)
                $p.Precision=19;$p.Scale=4
            } else {
                $p=$cmd.Parameters.Add($pname,[System.Data.SqlDbType]::NVarChar,-1)
            }
            $p.Value=$v
        } else {
            $p=New-Object System.Data.OleDb.OleDbParameter
            $p.ParameterName='@p'+$i
            if($v -is [int] -or $v -is [long] -or ($v -is [DBNull] -and (($Sql -match 'CommissionTier' -and $i -eq 3) -or ($Sql -match 'CommissionAudit' -and $i -eq 2) -or ($Sql -match 'CommissionEntry' -and $i -eq 10)))) {$p.OleDbType=[System.Data.OleDb.OleDbType]::Integer}
            elseif($v -is [datetime] -or ($v -is [DBNull] -and $Sql -match 'CommissionEntry' -and $i -eq 9)) {$p.OleDbType=[System.Data.OleDb.OleDbType]::Date}
            elseif($v -is [decimal] -or $v -is [double]) {$p.OleDbType=[System.Data.OleDb.OleDbType]::Currency}
            elseif($Sql -match 'CommissionAudit' -and $i -eq 3){$p.OleDbType=[System.Data.OleDb.OleDbType]::LongVarWChar}
            else {$p.OleDbType=[System.Data.OleDb.OleDbType]::VarWChar}
            $p.Value=$v
            [void]$cmd.Parameters.Add($p)
        }
    }
    return $cmd
}

function Invoke-BCCommissionSql {
    param($Context,[string]$Sql,[object[]]$Values=@(),$Transaction=$null)
    $cmd=New-BCCommissionCommand -Context $Context -Sql $Sql -Values $Values -Transaction $Transaction
    try {return [int]$cmd.ExecuteNonQuery()} finally {$cmd.Dispose()}
}
function Get-BCCommissionRows {
    param($Context,[string]$Sql,[object[]]$Values=@(),$Transaction=$null)
    $cmd=New-BCCommissionCommand -Context $Context -Sql $Sql -Values $Values -Transaction $Transaction
    try {
        $reader=$cmd.ExecuteReader()
        try {
            $rows=@()
            while($reader.Read()) {
                $obj=@{}
                for($i=0;$i -lt $reader.FieldCount;$i++) {
                    $obj[$reader.GetName($i)]=if($reader.IsDBNull($i)){$null}else{$reader.GetValue($i)}
                }
                $rows+=,$obj
            }
            return $rows
        } finally {$reader.Close()}
    } finally {$cmd.Dispose()}
}
function Get-BCCommissionScalar {
    param($Context,[string]$Sql,[object[]]$Values=@(),$Transaction=$null)
    $cmd=New-BCCommissionCommand -Context $Context -Sql $Sql -Values $Values -Transaction $Transaction
    try {return $cmd.ExecuteScalar()} finally {$cmd.Dispose()}
}

function Test-BCCommissionTables {
    param($Context)
    foreach($name in @('BusyCloudCommissionPolicy','BusyCloudCommissionTier','BusyCloudCommissionEntry','BusyCloudCommissionAudit')) {
        if(-not (Test-WebApprovalTableExists -Connection $Context.connection -DbType ([int]$Context.dbType) -TableName $name)) {return $false}
    }
    return $true
}

function Initialize-BCCommissionTables {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        $ddls=if([int]$ctx.dbType -eq 1) {@{
            BusyCloudCommissionPolicy=@'
CREATE TABLE dbo.BusyCloudCommissionPolicy (
 VchType INT NOT NULL PRIMARY KEY, Mode NVARCHAR(16) NOT NULL, FixedRateBps INT NOT NULL,
 Revision INT NOT NULL, EffectiveFrom DATETIME2 NOT NULL, ChangedAt DATETIME2 NOT NULL,
 ChangedBy NVARCHAR(100) NOT NULL
)
'@
            BusyCloudCommissionTier=@'
CREATE TABLE dbo.BusyCloudCommissionTier (
 TierId NVARCHAR(36) NOT NULL PRIMARY KEY, Revision INT NOT NULL,
 FromDay INT NOT NULL, ToDay INT NULL, RateBps INT NOT NULL
)
'@
            BusyCloudCommissionEntry=@'
CREATE TABLE dbo.BusyCloudCommissionEntry (
 EntryId NVARCHAR(36) NOT NULL PRIMARY KEY, SaleVchCode INT NOT NULL UNIQUE,
 PolicyRevision INT NOT NULL, Mode NVARCHAR(16) NOT NULL, SaleVoucherNo NVARCHAR(100) NOT NULL,
 SaleDate DATETIME2 NOT NULL, SalesRefCode INT NOT NULL, SalesRefName NVARCHAR(200) NOT NULL,
 SaleAmount DECIMAL(19,4) NOT NULL, SettlementDate DATETIME2 NULL, DaysToSettle INT NULL,
 AppliedRateBps INT NOT NULL, CommissionAmount DECIMAL(19,4) NOT NULL,
 Status NVARCHAR(20) NOT NULL, CreatedAt DATETIME2 NOT NULL
)
'@
            BusyCloudCommissionAudit=@'
CREATE TABLE dbo.BusyCloudCommissionAudit (
 AuditId NVARCHAR(36) NOT NULL PRIMARY KEY, Action NVARCHAR(40) NOT NULL,
 SaleVchCode INT NULL, DetailJson NVARCHAR(MAX) NOT NULL,
 Actor NVARCHAR(100) NOT NULL, EventAt DATETIME2 NOT NULL
)
'@
        }} else {@{
            BusyCloudCommissionPolicy=@'
CREATE TABLE [BusyCloudCommissionPolicy] (
 [VchType] INTEGER NOT NULL, [Mode] TEXT(16) NOT NULL, [FixedRateBps] INTEGER NOT NULL,
 [Revision] INTEGER NOT NULL, [EffectiveFrom] DATETIME NOT NULL, [ChangedAt] DATETIME NOT NULL,
 [ChangedBy] TEXT(100) NOT NULL,
 CONSTRAINT [PK_BCCPolicy] PRIMARY KEY ([VchType])
)
'@
            BusyCloudCommissionTier=@'
CREATE TABLE [BusyCloudCommissionTier] (
 [TierId] TEXT(36) NOT NULL, [Revision] INTEGER NOT NULL,
 [FromDay] INTEGER NOT NULL, [ToDay] INTEGER, [RateBps] INTEGER NOT NULL,
 CONSTRAINT [PK_BCCTier] PRIMARY KEY ([TierId])
)
'@
            BusyCloudCommissionEntry=@'
CREATE TABLE [BusyCloudCommissionEntry] (
 [EntryId] TEXT(36) NOT NULL, [SaleVchCode] INTEGER NOT NULL,
 [PolicyRevision] INTEGER NOT NULL, [Mode] TEXT(16) NOT NULL, [SaleVoucherNo] TEXT(100) NOT NULL,
 [SaleDate] DATETIME NOT NULL, [SalesRefCode] INTEGER NOT NULL, [SalesRefName] TEXT(200) NOT NULL,
 [SaleAmount] CURRENCY NOT NULL, [SettlementDate] DATETIME, [DaysToSettle] INTEGER,
 [AppliedRateBps] INTEGER NOT NULL, [CommissionAmount] CURRENCY NOT NULL,
 [Status] TEXT(20) NOT NULL, [CreatedAt] DATETIME NOT NULL,
 CONSTRAINT [PK_BCCEntry] PRIMARY KEY ([EntryId])
)
'@
            BusyCloudCommissionAudit=@'
CREATE TABLE [BusyCloudCommissionAudit] (
 [AuditId] TEXT(36) NOT NULL, [Action] TEXT(40) NOT NULL,
 [SaleVchCode] INTEGER, [DetailJson] MEMO,
 [Actor] TEXT(100) NOT NULL, [EventAt] DATETIME NOT NULL,
 CONSTRAINT [PK_BCCAudit] PRIMARY KEY ([AuditId])
)
'@
        }}
        foreach($tableName in @('BusyCloudCommissionPolicy','BusyCloudCommissionTier','BusyCloudCommissionEntry','BusyCloudCommissionAudit')) {
            if(-not (Test-WebApprovalTableExists -Connection $ctx.connection -DbType ([int]$ctx.dbType) -TableName $tableName)) {
                [void](Invoke-BCCommissionSql -Context $ctx -Sql $ddls[$tableName])
            }
        }
        # Unique fiscal voucher key on Access as well.
        if([int]$ctx.dbType -eq 0) {
            try { [void](Invoke-BCCommissionSql -Context $ctx -Sql 'CREATE UNIQUE INDEX UX_BCCE_Sale ON BusyCloudCommissionEntry (SaleVchCode)') }
            catch { # Existing index is expected on rerun, otherwise verify before use.
                $indexPresent=$false
                try { $indexes=$ctx.connection.GetSchema('Indexes'); foreach($row in $indexes.Rows){ if(([string]$row['INDEX_NAME']) -eq 'UX_BCCE_Sale'){$indexPresent=$true} } } catch {}
                if(-not $indexPresent){throw 'Unable to verify Access unique SaleVchCode index. Resolve before using commission entries.'}
            }
        }
        return @{success=$true;database=$ctx.database;scope='FISCAL';initialized=$true}
    } catch {return @{success=$false;error=$_.Exception.Message}} finally {Close-WebApprovalDbContext -Context $ctx}
}

function Get-BCCommissionPolicyInternal {
    param($Context,$Transaction=$null)
    $p=@(Get-BCCommissionRows -Context $Context -Transaction $Transaction -Sql 'SELECT * FROM BusyCloudCommissionPolicy WHERE VchType=9')
    if($p.Count -eq 0){return @{mode='DISABLED';fixedRateBps=0;revision=0;effectiveFrom=$null;tiers=@()}}
    $p=$p[0]
    $rows=@(Get-BCCommissionRows -Context $Context -Transaction $Transaction -Sql 'SELECT * FROM BusyCloudCommissionTier WHERE Revision=@p0 ORDER BY FromDay' -Values @([int]$p.Revision))
    return @{mode=[string]$p.Mode;fixedRateBps=[int]$p.FixedRateBps;revision=[int]$p.Revision;effectiveFrom=$p.EffectiveFrom;tiers=@($rows | ForEach-Object { @{fromDay=[int]$_.FromDay;toDay=$(if($null -eq $_.ToDay){$null}else{[int]$_.ToDay});rateBps=[int]$_.RateBps} })}
}

function Get-BCCommissionConfiguration {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){return @{success=$true;data=@{initialized=$false;mode='DISABLED';fixedRateBps=0;revision=0;tiers=@();database=$ctx.database}}}
        $p=Get-BCCommissionPolicyInternal -Context $ctx
        $p['database']=$ctx.database;$p['initialized']=$true
        return @{success=$true;data=$p}
    } catch {return @{success=$false;error=$_.Exception.Message}} finally {Close-WebApprovalDbContext -Context $ctx}
}

function Test-BCCommissionConfig {
    param($Config)

    $mode = ([string]$Config.mode).Trim().ToUpperInvariant()
    if ($mode -notin @('DISABLED', 'FIXED', 'TIME_TIER')) {
        throw 'Mode must be DISABLED, FIXED, or TIME_TIER.'
    }

    $rate = 0
    if ($mode -eq 'FIXED') {
        if (-not [int]::TryParse([string]$Config.fixedRateBps, [ref]$rate) -or
            $rate -lt 0 -or $rate -gt 10000) {
            throw 'FixedRateBps must be between 0 and 10000 (100%).'
        }
    }

    $tiers = @()
    if ($mode -eq 'TIME_TIER') {
        $parsed = @()
        foreach ($t in @($Config.tiers)) {
            $from = 0
            $to = 0
            $bp = 0
            if ($null -eq $t -or
                -not [int]::TryParse([string]$t.fromDay, [ref]$from) -or $from -lt 1) {
                throw 'Tier FromDay must be at least 1.'
            }
            if (-not [int]::TryParse([string]$t.rateBps, [ref]$bp) -or
                $bp -lt 0 -or $bp -gt 10000) {
                throw 'Tier rate must be between 0 and 10000.'
            }
            $last = $null
            if ($null -ne $t.toDay -and [string]$t.toDay -ne '') {
                if (-not [int]::TryParse([string]$t.toDay, [ref]$to) -or $to -lt $from) {
                    throw 'Tier ToDay must be greater than or equal to FromDay.'
                }
                $last = [int]$to
            }
            # Normalize to objects with real numeric properties before sorting.
            $parsed += [pscustomobject]@{
                FromDay = [int]$from
                ToDay = $last
                RateBps = [int]$bp
            }
        }

        if ($parsed.Count -eq 0 -or $parsed.Count -gt 100) {
            throw 'Time tiers require 1 to 100 ranges.'
        }
        $sorted = @($parsed | Sort-Object -Property @{ Expression = { [int]$_.FromDay }; Ascending = $true })
        $expected = [int]1
        for ($i = 0; $i -lt $sorted.Count; $i++) {
            $tier = $sorted[$i]
            $start = [int]$tier.FromDay
            if ($start -ne $expected) {
                throw ('Tiers must start at day 1, without gaps or overlaps. Tier {0}: expected start {1}, received {2}.' -f ($i + 1), $expected, $start)
            }
            $isLast = ($i -eq $sorted.Count - 1)
            if ($null -eq $tier.ToDay) {
                if (-not $isLast) {
                    throw ('Only the final tier may have no upper bound (tier {0}).' -f ($i + 1))
                }
            }
            else {
                if ($isLast) { throw 'Final tier must have no upper bound.' }
                $expected = ([int]$tier.ToDay) + 1
            }
            # Preserve the original return shape used by Save-BCCommissionConfiguration.
            $tiers += @{
                fromDay = $start
                toDay = $(if ($null -eq $tier.ToDay) { $null } else { [int]$tier.ToDay })
                rateBps = [int]$tier.RateBps
            }
        }
    }

    return @{ mode = $mode; fixedRateBps = $rate; tiers = $tiers }
}

function Write-BCCommissionAudit {
    param($Context,[string]$Action,[int]$SaleVchCode=0,[string]$Actor,[object]$Detail,$Transaction=$null)
    $json=ConvertTo-Json -InputObject $Detail -Compress -Depth 7
    $auditSale=if($SaleVchCode -gt 0){$SaleVchCode}else{$null}
    [void](Invoke-BCCommissionSql -Context $Context -Transaction $Transaction -Sql 'INSERT INTO BusyCloudCommissionAudit (AuditId,Action,SaleVchCode,DetailJson,Actor,EventAt) VALUES (@p0,@p1,@p2,@p3,@p4,@p5)' -Values @(([guid]::NewGuid().ToString()),$Action,$auditSale,$json,$Actor,[datetime]::UtcNow))
}

function Save-BCCommissionConfiguration {
    param($Data,[string]$Actor,[string]$InstanceId,[string]$CompanyCode)
    $ctx=$null;$tx=$null
    try {
        $validated=Test-BCCommissionConfig -Config $Data
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){throw 'Commission schema not initialized; initialize tables first.'}
        $level=if([int]$ctx.dbType -eq 1){[System.Data.IsolationLevel]::Serializable}else{[System.Data.IsolationLevel]::ReadCommitted}
        $tx=$ctx.connection.BeginTransaction($level)
        $before=Get-BCCommissionPolicyInternal -Context $ctx -Transaction $tx # read snapshot inside the current transaction
        $old=@(Get-BCCommissionRows -Context $ctx -Transaction $tx -Sql 'SELECT Revision FROM BusyCloudCommissionPolicy WHERE VchType=9')
        $revision=if($old.Count){[int]$old[0].Revision+1}else{1}
        if($old.Count){
            [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'UPDATE BusyCloudCommissionPolicy SET [Mode]=@p0,FixedRateBps=@p1,Revision=@p2,EffectiveFrom=@p3,ChangedAt=@p4,ChangedBy=@p5 WHERE VchType=9' -Values @($validated.mode,[int]$validated.fixedRateBps,$revision,[datetime]::UtcNow,[datetime]::UtcNow,$Actor))
        }else{
            [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'INSERT INTO BusyCloudCommissionPolicy (VchType,[Mode],FixedRateBps,Revision,EffectiveFrom,ChangedAt,ChangedBy) VALUES (9,@p0,@p1,@p2,@p3,@p4,@p5)' -Values @($validated.mode,[int]$validated.fixedRateBps,$revision,[datetime]::UtcNow,[datetime]::UtcNow,$Actor))
        }
        foreach($t in $validated.tiers){
            [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'INSERT INTO BusyCloudCommissionTier (TierId,Revision,FromDay,ToDay,RateBps) VALUES (@p0,@p1,@p2,@p3,@p4)' -Values @(([guid]::NewGuid().ToString()),$revision,[int]$t.fromDay,$t.toDay,[int]$t.rateBps))
        }
        Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'POLICY_CHANGED' -Actor $Actor -Detail @{previousRevision=$before.revision;newRevision=$revision;mode=$validated.mode;fixedRateBps=$validated.fixedRateBps;tiers=$validated.tiers}
        $tx.Commit();$tx=$null
        return @{success=$true;data=@{mode=$validated.mode;revision=$revision}}
    } catch {if($tx){try{$tx.Rollback()}catch{}};return @{success=$false;error=$_.Exception.Message}} finally {if($tx){$tx.Dispose()};Close-WebApprovalDbContext -Context $ctx}
}

function Get-BCCommissionRateForSettlement {
    param($Policy,[datetime]$SaleDate,[datetime]$SettlementDate)
    $days=([datetime]$SettlementDate.Date-[datetime]$SaleDate.Date).Days+1
    if($days -lt 1){throw 'Settlement occurs before the Sale date.'}
    foreach($t in @($Policy.tiers)){
        if($days -ge [int]$t.fromDay -and ($null -eq $t.toDay -or $days -le [int]$t.toDay)){
            return @{days=$days;rateBps=[int]$t.rateBps}
        }
    }
    throw 'No configured commission tier covers the settlement date.'
}
function Get-BCCommissionPreview {
    param($Data,[string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){throw 'Commission schema is not initialized.'}
        $p=Get-BCCommissionPolicyInternal -Context $ctx
        if($p.mode -eq 'DISABLED'){throw 'Commission is disabled.'}
        $amount=[decimal]$Data.saleAmount
        if($amount -lt 0){throw 'Sale amount must not be negative.'}
        $days=$null;$rate=[int]$p.fixedRateBps
        if($p.mode -eq 'TIME_TIER'){
            if(-not $Data.settlementDate){throw 'Settlement date is required for time-tier preview.'}
            $tier=Get-BCCommissionRateForSettlement -Policy $p -SaleDate ([datetime]$Data.saleDate) -SettlementDate ([datetime]$Data.settlementDate)
            $days=$tier.days;$rate=$tier.rateBps
        }
        $commission=[math]::Round(($amount*$rate/10000),2,[MidpointRounding]::AwayFromZero)
        return @{success=$true;data=@{mode=$p.mode;revision=$p.revision;daysToSettle=$days;rateBps=$rate;commissionAmount=$commission;previewOnly=$true}}
    }catch{return @{success=$false;error=$_.Exception.Message}}finally{Close-WebApprovalDbContext -Context $ctx}
}

# Reconcile by native BUSY VchCode. Writes only commission-owned tables.
# Fail closed if no verified salesperson, ambiguous settlement, native approval pending,
# older sale prior to policy start, or cross-year settlement cannot be established.
function Sync-BCCommissionSale {
    param([int]$SaleVchCode,[string]$InstanceId,[string]$CompanyCode,[string]$Actor='system')
    $ctx=$null;$fi=$null;$tx=$null
    try {
        if($SaleVchCode -le 0){throw 'Positive SaleVchCode required.'}
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){return @{success=$true;status='NOT_CONFIGURED'}}
        $p=Get-BCCommissionPolicyInternal -Context $ctx
        if($p.mode -eq 'DISABLED'){return @{success=$true;status='DISABLED'}}
        $existing=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT EntryId,Status,CommissionAmount FROM BusyCloudCommissionEntry WHERE SaleVchCode=@p0' -Values @($SaleVchCode))
        if($existing.Count){return @{success=$true;status='ALREADY_RECORDED';data=$existing[0]}}
        $sales=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 1 VchCode,VchNo,[Date],VchAmtBaseCur,VchSalePurcAmt,ApprovalStatus,Cancelled,VchCancelled FROM Tran1 WHERE VchType=9 AND VchCode=@p0' -Values @($SaleVchCode))
        if(-not $sales.Count){throw 'Sale VchCode not found in selected fiscal database.'}
        $s=$sales[0]
        if([int]$s.Cancelled -ne 0 -or [int]$s.VchCancelled -ne 0){return @{success=$true;status='CANCELLED'}}
        if([int]$s.ApprovalStatus -eq 2){return @{success=$true;status='PENDING_BUSY_APPROVAL'}}
        if([int]$s.ApprovalStatus -notin @(0,1)){return @{success=$true;status='APPROVAL_NOT_VERIFIED'}}
        $saleDate=([datetime]$s.Date).Date
        if($saleDate -lt ([datetime]$p.effectiveFrom).Date){return @{success=$true;status='BEFORE_POLICY_START'}}
        $amount=[math]::Abs([decimal]$s.VchAmtBaseCur)
        if($amount -le 0){$amount=[math]::Abs([decimal]$s.VchSalePurcAmt)}
        if($amount -le 0){throw 'Sale has no positive verified amount.'}
        $fi=Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $fi){throw 'BUSY COM unavailable for Sales Ref verification.'}
        $err='';$vchXml=''
        try{$vchXml=$fi.GetVchXML($SaleVchCode,[ref]$err)}catch{$vchXml=$fi.GetVchXML($SaleVchCode)}
        if([string]::IsNullOrWhiteSpace([string]$vchXml)){throw 'BUSY did not return voucher XML.'}
        $parsed=[xml]$vchXml
        $salesRefName=([string]$parsed.DocumentElement.BrokerName).Trim()
        $salesRefCode=0
        [void][int]::TryParse([string]$parsed.DocumentElement.tmpBrokerCode,[ref]$salesRefCode)
        if([string]::IsNullOrWhiteSpace($salesRefName)){return @{success=$true;status='NO_SALES_REF'}}
        if($salesRefCode -le 0){
            $matches=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT Code FROM Master1 WHERE MasterType=19 AND Name=@p0' -Values @($salesRefName))
            if($matches.Count -ne 1){return @{success=$true;status='SALES_REF_AMBIGUOUS'}}
            $salesRefCode=[int]$matches[0].Code
        }
        $settleDate=$null;$days=$null;$rate=[int]$p.fixedRateBps
        if($p.mode -eq 'TIME_TIER'){
            $orig=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT RefCode,MasterCode1,Value1 FROM Tran3 WHERE VchCode=@p0 AND VchType=9 AND RecType=1 AND Method=1' -Values @($SaleVchCode))
            if($orig.Count -eq 0){return @{success=$true;status='NO_BILL_REFERENCES'}}
            $latest=$saleDate
            foreach($o in $orig){
                $refs=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT R.Method,R.Value1,R.[Date] FROM Tran3 R INNER JOIN Tran1 H ON H.VchCode=R.VchCode AND H.VchType=R.VchType WHERE R.RecType=1 AND R.Method IN (1,2,3) AND R.RefCode=@p0 AND R.MasterCode1=@p1 AND H.Cancelled=0 AND H.VchCancelled=0 ORDER BY R.[Date]' -Values @([int]$o.RefCode,[int]$o.MasterCode1))
                if($refs.Count -eq 0){return @{success=$true;status='REFERENCE_INCOMPLETE'}}
                $sum=[decimal]0;$adjustments=0;$latestRef=$saleDate
                foreach($r in $refs){
                    $sum += [decimal]$r.Value1
                    if([int]$r.Method -in @(2,3)){
                        $adjustments++
                        if(([datetime]$r.Date) -gt $latestRef){$latestRef=[datetime]$r.Date}
                    }
                }
                if($adjustments -eq 0 -or [math]::Abs($sum) -gt [decimal]0.01){return @{success=$true;status='NOT_FULLY_SETTLED'}}
                if($latestRef -gt $latest){$latest=$latestRef}
            }
            $settleDate=$latest.Date
            $tier=Get-BCCommissionRateForSettlement -Policy $p -SaleDate $saleDate -SettlementDate $settleDate
            $days=$tier.days;$rate=$tier.rateBps
        }
        $earned=[math]::Round($amount*$rate/10000,2,[MidpointRounding]::AwayFromZero)
        $level=if([int]$ctx.dbType -eq 1){[System.Data.IsolationLevel]::Serializable}else{[System.Data.IsolationLevel]::ReadCommitted}
        $tx=$ctx.connection.BeginTransaction($level)
        # Entry is one immutable earning snapshot per voucher. Never overwrite
        # an existing commission when an invoice or policy is modified.
        [void](Invoke-BCCommissionSql -Context $ctx -Transaction $tx -Sql 'INSERT INTO BusyCloudCommissionEntry (EntryId,SaleVchCode,PolicyRevision,[Mode],SaleVoucherNo,SaleDate,SalesRefCode,SalesRefName,SaleAmount,SettlementDate,DaysToSettle,AppliedRateBps,CommissionAmount,Status,CreatedAt) VALUES (@p0,@p1,@p2,@p3,@p4,@p5,@p6,@p7,@p8,@p9,@p10,@p11,@p12,@p13,@p14)' -Values @(([guid]::NewGuid().ToString()),$SaleVchCode,[int]$p.revision,$p.mode,[string]$s.VchNo,$saleDate,$salesRefCode,$salesRefName,[decimal]$amount,$settleDate,$days,$rate,[decimal]$earned,'EARNED',[datetime]::UtcNow))
        Write-BCCommissionAudit -Context $ctx -Transaction $tx -Action 'COMMISSION_EARNED' -SaleVchCode $SaleVchCode -Actor $Actor -Detail @{mode=$p.mode;revision=$p.revision;rateBps=$rate;amount=$earned;salesRefCode=$salesRefCode}
        $tx.Commit();$tx=$null
        return @{success=$true;status='EARNED';data=@{saleVchCode=$SaleVchCode;salesRefName=$salesRefName;rateBps=$rate;commissionAmount=$earned}}
    }catch{
        if($tx){try{$tx.Rollback()}catch{}}
        return @{success=$false;error=$_.Exception.Message}
    }finally{
        if($tx){$tx.Dispose()}
        Close-WebApprovalDbContext -Context $ctx
    }
}

function Get-BCCommissionEntries {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try{
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){return @{success=$true;data=@()}}
        $data=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 250 SaleVchCode,SaleVoucherNo,SaleDate,SalesRefCode,SalesRefName,SaleAmount,SettlementDate,DaysToSettle,AppliedRateBps,CommissionAmount,Status,Mode FROM BusyCloudCommissionEntry ORDER BY CreatedAt DESC')
        return @{success=$true;data=$data}
    }catch{return @{success=$false;error=$_.Exception.Message}}finally{Close-WebApprovalDbContext -Context $ctx}
}

# BUSYCLOUD_COMMISSION_EVENT_V1_2_BEGIN
# Post-commit commission processing. This function NEVER creates or modifies
# BUSY vouchers and must only be called AFTER BUSY reports save/approval success.
# All commission tables stay in the selected company's fiscal-year database.
# It is intentionally synchronous and bounded (no background worker).
function Invoke-BCCommissionAfterVoucherSaved {
    param(
        [int]$VchCode,
        [string]$InstanceId,
        [string]$CompanyCode,
        [string]$Actor='voucher-completed',
        [ValidateRange(1,100)][int]$MaximumLinkedSales=50
    )
    if($VchCode -le 0){return @{success=$true;status='NO_VOUCHER_CODE'}}
    $ctx=$null
    $voucherType=0
    $linkedSales=@()
    $policyMode='DISABLED'
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not (Test-BCCommissionTables -Context $ctx)){
            return @{success=$true;status='COMMISSION_NOT_INITIALIZED'}
        }
        $policy=Get-BCCommissionPolicyInternal -Context $ctx
        $policyMode=[string]$policy.mode
        if($policyMode -notin @('FIXED','TIME_TIER')){
            return @{success=$true;status='COMMISSION_DISABLED'}
        }
        $voucher=@(Get-BCCommissionRows -Context $ctx -Sql 'SELECT TOP 1 VchType,ApprovalStatus,Cancelled,VchCancelled FROM Tran1 WHERE VchCode=@p0' -Values @($VchCode))
        if($voucher.Count -ne 1){return @{success=$true;status='VOUCHER_NOT_FOUND'}}
        $v=$voucher[0]
        $voucherType=[int]$v.VchType
        if([int]$v.Cancelled -ne 0 -or [int]$v.VchCancelled -ne 0){return @{success=$true;status='VOUCHER_CANCELLED'}}
        if([int]$v.ApprovalStatus -eq 2){return @{success=$true;status='PENDING_BUSY_APPROVAL'}}
        if([int]$v.ApprovalStatus -notin @(0,1)){return @{success=$true;status='APPROVAL_UNVERIFIED'}}
        if($voucherType -eq 9){
            # The same verified, idempotent Sale calculation used elsewhere.
            # Executed after closing $ctx below to avoid holding two DB connections.
        } elseif($voucherType -eq 14 -and $policyMode -eq 'TIME_TIER'){
            # A Receipt can adjust multiple Sale bill references. Join by BOTH
            # the BUSY reference code and its master key, never voucher text.
            # The existing Sync-BCCommissionSale function re-verifies full
            # settlement and BUSY approval for each linked Sale independently.
            $sql=@'
SELECT DISTINCT S.VchCode AS SaleVchCode
FROM Tran3 R
INNER JOIN Tran3 B ON B.RefCode=R.RefCode AND B.MasterCode1=R.MasterCode1
INNER JOIN Tran1 S ON S.VchCode=B.VchCode AND S.VchType=9
WHERE R.VchCode=@p0 AND R.VchType=14 AND R.RecType=1 AND R.Method IN (2,3)
  AND B.VchType=9 AND B.RecType=1 AND B.Method=1
  AND S.Cancelled=0 AND S.VchCancelled=0
ORDER BY S.VchCode
'@
            $linkedSales=@(Get-BCCommissionRows -Context $ctx -Sql $sql -Values @($VchCode))
            if($linkedSales.Count -gt $MaximumLinkedSales){
                # Never silently leave part of a large Receipt unprocessed.
                return @{success=$false;status='TOO_MANY_LINKED_SALES';count=$linkedSales.Count;error='Receipt links more Sales than the configured synchronous processing limit. Requires a controlled follow-up; BUSY Receipt is already saved.'}
            }
        } else {
            return @{success=$true;status='NOT_A_COMMISSION_EVENT';mode=$policyMode;voucherType=$voucherType}
        }
    } catch {
        return @{success=$false;status='EVENT_LOOKUP_FAILED';error=$_.Exception.Message}
    } finally {
        Close-WebApprovalDbContext -Context $ctx
    }
    if($voucherType -eq 9){
        return Sync-BCCommissionSale -SaleVchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
    }
    $earned=0;$notYet=0;$errors=@();$statuses=@()
    foreach($row in $linkedSales){
        $saleCode=[int]$row.SaleVchCode
        try {
            $r=Sync-BCCommissionSale -SaleVchCode $saleCode -InstanceId $InstanceId -CompanyCode $CompanyCode -Actor $Actor
            if(-not $r.success){
                $errors+=('Sale {0}: {1}' -f $saleCode,$r.error)
            } else {
                $statuses+=('Sale {0}: {1}' -f $saleCode,$r.status)
                if($r.status -eq 'EARNED'){$earned++}
                elseif($r.status -ne 'ALREADY_RECORDED'){$notYet++}
            }
        } catch {
            $errors+=('Sale {0}: {1}' -f $saleCode,$_.Exception.Message)
        }
    }
    return @{
        success=($errors.Count -eq 0);status='RECEIPT_PROCESSED';mode='TIME_TIER'
        linkedSales=$linkedSales.Count;earned=$earned;notYet=$notYet
        errors=$errors;details=$statuses
    }
}
# BUSYCLOUD_COMMISSION_EVENT_V1_2_END
