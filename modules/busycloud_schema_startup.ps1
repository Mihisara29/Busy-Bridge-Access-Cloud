# BusyCloud-owned schema bootstrap — PowerShell 5.1 / 32-bit compatible.
# Dot-source only AFTER vch_setting.ps1 and web_approval.ps1 have loaded.
# Creates missing BusyCloud tables in the resolved financial-year DB.
# Does NOT modify any BUSY native table or existing voucher.

function Invoke-BCPdcSchemaNonQuery {
    param($Connection,[string]$Sql)
    $cmd=$Connection.CreateCommand()
    try {
        $cmd.CommandTimeout=30
        $cmd.CommandText=$Sql
        [void]$cmd.ExecuteNonQuery()
    } finally { $cmd.Dispose() }
}

function Test-BCPdcAccessIndex {
    param($Connection,[string]$Name)
    $rows=$Connection.GetSchema('Indexes')
    foreach($row in $rows.Rows) {
        if(([string]$row['INDEX_NAME']).Equals($Name,[System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function Ensure-BusyCloudPdcRegularizationStorage {
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null
    try {
        if(-not (Get-Command Get-WebApprovalFiscalDbContext -CommandType Function -ErrorAction SilentlyContinue)) {
            throw 'Fiscal DB resolver unavailable. Load vch_setting.ps1 and web_approval.ps1 first.'
        }
        $ctx=Get-WebApprovalFiscalDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $ctx -or -not $ctx.connection -or $ctx.scope -ne 'FISCAL') {
            throw 'Failed to resolve a financial-year database. No table created.'
        }
        $conn=$ctx.connection
        if([int]$ctx.dbType -eq 1) {
            # DDL executes in a SQL transaction and takes a named application lock.
            # Concurrent backend startups therefore do not race to create the table.
            $sql=@'
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRY
    BEGIN TRANSACTION;
    DECLARE @lockResult INT;
    EXEC @lockResult = sys.sp_getapplock
         @Resource=N'BusyCloudPDCRegularization.Schema.V1',
         @LockMode='Exclusive',
         @LockOwner='Transaction',
         @LockTimeout=15000;
    IF @lockResult < 0
        THROW 51101, 'Could not acquire BusyCloud PDC schema lock', 1;

    IF OBJECT_ID(N'dbo.BusyCloudPDCRegularization', N'U') IS NULL
    BEGIN
        CREATE TABLE dbo.BusyCloudPDCRegularization (
            RegularizationId BIGINT IDENTITY(1,1) NOT NULL
                CONSTRAINT PK_BusyCloudPDCRegularization PRIMARY KEY,
            RequestId UNIQUEIDENTIFIER NOT NULL,
            VoucherType SMALLINT NOT NULL
                CONSTRAINT DF_BCPDC_VoucherType DEFAULT (14),
            VoucherCode INT NOT NULL,
            VoucherNo NVARCHAR(100) NOT NULL,
            VoucherSeriesCode INT NULL,
            VoucherDate DATE NULL,
            PDCDateBefore DATE NULL,
            PreviousRecType SMALLINT NOT NULL
                CONSTRAINT DF_BCPDC_PreviousRecType DEFAULT (5),
            CurrentRecType SMALLINT NOT NULL
                CONSTRAINT DF_BCPDC_CurrentRecType DEFAULT (1),
            Status NVARCHAR(20) NOT NULL
                CONSTRAINT DF_BCPDC_Status DEFAULT (N'PENDING'),
            RequestedBy NVARCHAR(128) NOT NULL,
            RequestedAtUtc DATETIME2(3) NOT NULL
                CONSTRAINT DF_BCPDC_RequestedAt DEFAULT SYSUTCDATETIME(),
            ConfirmedAtUtc DATETIME2(3) NULL,
            FailureReason NVARCHAR(1000) NULL,
            SourceApp NVARCHAR(32) NOT NULL
                CONSTRAINT DF_BCPDC_SourceApp DEFAULT (N'BUSYCLOUD'),
            CONSTRAINT CK_BCPDC_VoucherType CHECK (VoucherType = 14),
            CONSTRAINT CK_BCPDC_RecTypes CHECK (PreviousRecType = 5 AND CurrentRecType = 1),
            CONSTRAINT CK_BCPDC_Status CHECK (Status IN (N'PENDING',N'CONFIRMED',N'FAILED')),
            CONSTRAINT CK_BCPDC_ConfirmedTime CHECK (
                (Status=N'CONFIRMED' AND ConfirmedAtUtc IS NOT NULL)
                OR (Status<>N'CONFIRMED' AND ConfirmedAtUtc IS NULL)
            ),
            CONSTRAINT UQ_BCPDC_RequestId UNIQUE (RequestId)
        );
    END;

    IF (SELECT COUNT(DISTINCT [name]) FROM sys.columns
        WHERE object_id=OBJECT_ID(N'dbo.BusyCloudPDCRegularization',N'U')
          AND [name] IN (
            N'RegularizationId',N'RequestId',N'VoucherType',N'VoucherCode',N'VoucherNo',
            N'VoucherSeriesCode',N'VoucherDate',N'PDCDateBefore',N'PreviousRecType',
            N'CurrentRecType',N'Status',N'RequestedBy',N'RequestedAtUtc',
            N'ConfirmedAtUtc',N'FailureReason',N'SourceApp')) <> 16
        THROW 51102, 'Existing BusyCloud PDC table has an incompatible schema', 1;

    IF NOT EXISTS (
        SELECT 1 FROM sys.columns c JOIN sys.types t ON c.user_type_id=t.user_type_id
        WHERE c.object_id=OBJECT_ID(N'dbo.BusyCloudPDCRegularization')
          AND c.name=N'RequestId' AND t.name=N'uniqueidentifier'
    ) THROW 51103, 'Existing PDC RequestId column has an unexpected type', 1;

    IF NOT EXISTS (
        SELECT 1 FROM sys.indexes i JOIN sys.index_columns ic ON i.object_id=ic.object_id AND i.index_id=ic.index_id
        JOIN sys.columns c ON c.object_id=ic.object_id AND c.column_id=ic.column_id
        WHERE i.object_id=OBJECT_ID(N'dbo.BusyCloudPDCRegularization')
          AND i.is_unique=1 AND c.name=N'RequestId' AND ic.key_ordinal=1
          AND (SELECT COUNT(*) FROM sys.index_columns z WHERE z.object_id=i.object_id AND z.index_id=i.index_id AND z.key_ordinal>0)=1
    ) THROW 51104, 'PDC RequestId uniqueness protection is missing', 1;

    IF NOT EXISTS (SELECT 1 FROM sys.indexes
        WHERE object_id=OBJECT_ID(N'dbo.BusyCloudPDCRegularization')
          AND name=N'IX_BCPDC_VoucherHistory')
        CREATE INDEX IX_BCPDC_VoucherHistory
          ON dbo.BusyCloudPDCRegularization(VoucherCode,RequestedAtUtc DESC);
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
'@
            Invoke-BCPdcSchemaNonQuery -Connection $conn -Sql $sql
        }
        elseif([int]$ctx.dbType -eq 0) {
            # Access/BDS variant: use explicit values for fields without defaults.
            $exists=Test-WebApprovalTableExists -Connection $conn -DbType 0 -TableName 'BusyCloudPDCRegularization'
            if(-not $exists) {
                $ddl=@'
CREATE TABLE [BusyCloudPDCRegularization] (
 [RegularizationId] COUNTER CONSTRAINT [PK_BCPDC] PRIMARY KEY,
 [RequestId] TEXT(36) NOT NULL,
 [VoucherType] SMALLINT NOT NULL,
 [VoucherCode] LONG NOT NULL,
 [VoucherNo] TEXT(100) NOT NULL,
 [VoucherSeriesCode] LONG,
 [VoucherDate] DATETIME,
 [PDCDateBefore] DATETIME,
 [PreviousRecType] SMALLINT NOT NULL,
 [CurrentRecType] SMALLINT NOT NULL,
 [Status] TEXT(20) NOT NULL,
 [RequestedBy] TEXT(128) NOT NULL,
 [RequestedAtUtc] DATETIME NOT NULL,
 [ConfirmedAtUtc] DATETIME,
 [FailureReason] MEMO,
 [SourceApp] TEXT(32) NOT NULL
)
'@
                Invoke-BCPdcSchemaNonQuery -Connection $conn -Sql $ddl
            }
            # Verify required columns in both newly-created and preexisting tables.
            $check=$conn.CreateCommand()
            try {
                $check.CommandText='SELECT [RegularizationId],[RequestId],[VoucherType],[VoucherCode],[VoucherNo],[VoucherSeriesCode],[VoucherDate],[PDCDateBefore],[PreviousRecType],[CurrentRecType],[Status],[RequestedBy],[RequestedAtUtc],[ConfirmedAtUtc],[FailureReason],[SourceApp] FROM [BusyCloudPDCRegularization]'
                $reader=$check.ExecuteReader([System.Data.CommandBehavior]::SchemaOnly); try { $reader.Close() } finally { $reader.Dispose() }
            } finally { $check.Dispose() }
            if(-not (Test-BCPdcAccessIndex -Connection $conn -Name 'UX_BCPDC_RequestId')) {
                Invoke-BCPdcSchemaNonQuery -Connection $conn -Sql 'CREATE UNIQUE INDEX UX_BCPDC_RequestId ON [BusyCloudPDCRegularization] ([RequestId])'
            }
            if(-not (Test-BCPdcAccessIndex -Connection $conn -Name 'IX_BCPDC_VoucherHistory')) {
                Invoke-BCPdcSchemaNonQuery -Connection $conn -Sql 'CREATE INDEX IX_BCPDC_VoucherHistory ON [BusyCloudPDCRegularization] ([VoucherCode], [RequestedAtUtc])'
            }
        }
        else { throw "Unsupported database type: $($ctx.dbType)" }
        return @{success=$true;companyCode=$CompanyCode;instanceId=$InstanceId;database=[string]$ctx.database;scope='FISCAL'}
    }
    catch {
        return @{success=$false;companyCode=$CompanyCode;instanceId=$InstanceId;error=$_.Exception.Message}
    }
    finally {
        if($ctx) { Close-WebApprovalDbContext -Context $ctx }
    }
}

function Initialize-BusyCloudExtensionStorage {
    param([Parameter(Mandatory=$true)][string]$ModuleRoot,[bool]$VerboseOutput=$true)

    # Existing Main startup already initializes Approval and Web Approval storage.
    # Reuse the commission modules' own idempotent migration functions when present.
    $commissionRoot=Join-Path $ModuleRoot 'sales_commission.ps1'
    $commissionPartial=Join-Path $ModuleRoot 'sales_commission_partial_v1_3.ps1'
    $commissionReady=$false; $partialReady=$false
    try {
        if(Test-Path -LiteralPath $commissionRoot) {
            if(-not (Get-Command Initialize-BCCommissionTables -CommandType Function -ErrorAction SilentlyContinue)) {
                . $commissionRoot
            }
            $commissionReady=([bool](Get-Command Initialize-BCCommissionTables -CommandType Function -ErrorAction SilentlyContinue))
        }
        if($commissionReady -and (Test-Path -LiteralPath $commissionPartial)) {
            if(-not (Get-Command Initialize-BCCommissionSettlementSchema -CommandType Function -ErrorAction SilentlyContinue)) {
                . $commissionPartial
            }
            $partialReady=([bool](Get-Command Initialize-BCCommissionSettlementSchema -CommandType Function -ErrorAction SilentlyContinue))
        }
    }
    catch {
        # This module is independent of PDC; log the blocker rather than skip PDC schema.
        if($VerboseOutput) { Write-Host "  [WARN] Commission migration module could not load: $($_.Exception.Message)" -ForegroundColor DarkYellow }
        $commissionReady=$false; $partialReady=$false
    }

    # C54: load SQL fiscal lifecycle migrations automatically. This runs after
    # core sales commission module load, without any SSMS/operator action.
    $c54Path=Join-Path $ModuleRoot 'busycloud_pdc_lifecycle_schema_c54.ps1'
    $c54Ready=$false
    try {
        if(-not (Test-Path -LiteralPath $c54Path)){throw 'C54_SCHEMA_MODULE_MISSING'}
        . $c54Path
        $c54Ready=([bool](Get-Command Initialize-BCPdcLifecycleSchemaC54 -CommandType Function -ErrorAction SilentlyContinue))
    } catch {
        if($VerboseOutput){Write-Host ('  [WARN] C54 lifecycle migration unavailable: '+$_.Exception.Message) -ForegroundColor DarkYellow}
    }

    $cfgPath=Join-Path (Split-Path -Parent $ModuleRoot) 'instances.json'
    if(-not (Test-Path -LiteralPath $cfgPath)) {
        return @{success=$false;initialized=0;failed=1;error='instances.json not found';results=@()}
    }
    try { $cfg=Get-Content -LiteralPath $cfgPath -Raw | ConvertFrom-Json }
    catch { return @{success=$false;initialized=0;failed=1;error=$_.Exception.Message;results=@()} }

    $resultRows=New-Object System.Collections.ArrayList
    $ok=0; $fail=0
    foreach($inst in @($cfg.instances)) {
        foreach($comp in @($inst.companies)) {
            $id=[string]$inst.id; $code=[string]$comp.code
            $pdc=Ensure-BusyCloudPdcRegularizationStorage -InstanceId $id -CompanyCode $code
            [void]$resultRows.Add(@{feature='PDC';instanceId=$id;companyCode=$code;result=$pdc})
            if($pdc.success) {
                $ok++
                if($VerboseOutput) { Write-Host "  [SCHEMA] PDC audit ready: $id/$code -> $($pdc.database)" -ForegroundColor DarkGreen }
            } else {
                $fail++
                if($VerboseOutput) { Write-Host "  [WARN] PDC audit schema FAILED: $id/$code - $($pdc.error)" -ForegroundColor DarkYellow }
            }
            if($commissionReady) {
                try {
                    $c=Initialize-BCCommissionTables -InstanceId $id -CompanyCode $code
                    [void]$resultRows.Add(@{feature='Commission';instanceId=$id;companyCode=$code;result=$c})
                    if(-not $c.success) { throw $c.error }
                    $ok++
                    if($VerboseOutput) { Write-Host "  [SCHEMA] Commission tables ready: $id/$code" -ForegroundColor DarkGreen }
                    if($partialReady) {
                        $s=Initialize-BCCommissionSettlementSchema -InstanceId $id -CompanyCode $code
                        [void]$resultRows.Add(@{feature='CommissionSettlement';instanceId=$id;companyCode=$code;result=$s})
                        if(-not $s.success) { throw $s.error }
                        $ok++
                        if($VerboseOutput) { Write-Host "  [SCHEMA] Commission settlement ready: $id/$code" -ForegroundColor DarkGreen }
                    }
                }
                catch {
                    $fail++
                    if($VerboseOutput) { Write-Host "  [WARN] Commission schema FAILED: $id/$code - $($_.Exception.Message)" -ForegroundColor DarkYellow }
                }
            }
            # SQL fiscal lifecycle tables are independent of prior recovery scripts.
            if($c54Ready) {
                $life=Initialize-BCPdcLifecycleSchemaC54 -InstanceId $id -CompanyCode $code
                [void]$resultRows.Add(@{feature='PdcLifecycleC54';instanceId=$id;companyCode=$code;result=$life})
                if($life.success) {
                    if($life.skipped) {
                        if($VerboseOutput) {Write-Host "  [SCHEMA] C54 SQL-only lifecycle skipped: $id/$code (Access/BDS)" -ForegroundColor DarkYellow}
                    } else {
                        $ok++
                        if($VerboseOutput) {Write-Host "  [SCHEMA] C54 PDC lifecycle ready: $id/$code -> $($life.database)" -ForegroundColor DarkGreen}
                    }
                } else {
                    $fail++
                    if($VerboseOutput) {Write-Host "  [WARN] C54 PDC lifecycle FAILED: $id/$code - $($life.error)" -ForegroundColor DarkYellow}
                }
            } else {
                $fail++
                if($VerboseOutput) {Write-Host "  [WARN] C54 PDC lifecycle migration is unavailable: $id/$code" -ForegroundColor DarkYellow}
            }
        }
    }
    return @{success=($fail -eq 0);initialized=$ok;failed=$fail;results=@($resultRows.ToArray())}
}
