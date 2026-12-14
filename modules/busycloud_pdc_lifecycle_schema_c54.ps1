# C54 — Automatic, idempotent PDC lifecycle schema on MAIN API startup.
# SQL fiscal companies only; no native BUSY table changes or voucher saves.
# New companies receive schema with commission cohort DISABLED (0/0).
# This is a schema migration, NOT permission/commission activation.
function Initialize-BCPdcLifecycleSchemaC54 {
    [CmdletBinding()]
    param([string]$InstanceId,[string]$CompanyCode)
    $ctx=$null; $cmd=$null
    try {
        $ctx=Open-BCCommissionContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $ctx -or -not $ctx.connection -or [string]$ctx.scope -cne 'FISCAL') {
            throw 'C54_FISCAL_CONTEXT_REQUIRED'
        }
        if([int]$ctx.dbType -ne 1) {
            # Current C20/C29/C30 engine uses SQL-only constructs, so do not
            # report Access/BDS as ready for this lifecycle contract.
            return @{success=$true;skipped=$true;reason='C54_SQL_LIFECYCLE_NOT_AVAILABLE_FOR_ACCESS';database=[string]$ctx.database}
        }
        $db=[string]$ctx.database
        if([string]::IsNullOrWhiteSpace($db) -or $db -notmatch '^[A-Za-z0-9_]+$' -or
           $db -notmatch '_db[0-9]+$') { throw 'C54_UNEXPECTED_FISCAL_DATABASE' }
        $conn=$ctx.connection
        if($conn.State -ne [System.Data.ConnectionState]::Open){$conn.Open()}
        $cmd=$conn.CreateCommand(); $cmd.CommandTimeout=60
        $cmd.CommandText=@'
SET NOCOUNT ON;
SET XACT_ABORT ON;
BEGIN TRY
    BEGIN TRANSACTION;
    DECLARE @lockResult int;
    EXEC @lockResult = sys.sp_getapplock
         @Resource=N'BusyCloud.PDC.Lifecycle.Schema.C54',
         @LockMode='Exclusive',@LockOwner='Transaction',@LockTimeout=15000;
    IF @lockResult < 0 THROW 55401,'C54: schema lock unavailable.',1;
    IF DB_NAME() <> @expectedDatabase THROW 55402,'C54: active fiscal database mismatch.',1;
    IF OBJECT_ID(N'dbo.Tran1',N'U') IS NULL OR OBJECT_ID(N'dbo.Tran2',N'U') IS NULL
       THROW 55403,'C54: native fiscal voucher tables missing.',1;

    IF OBJECT_ID(N'dbo.BusyCloudPdcCreateAttempt',N'U') IS NULL
    BEGIN
      CREATE TABLE dbo.BusyCloudPdcCreateAttempt (
        RequestKey uniqueidentifier NOT NULL PRIMARY KEY,
        PayloadSha256 char(64) NOT NULL,
        ReceiptSeries nvarchar(100) NOT NULL,
        ProposedReceiptNo nvarchar(100) NOT NULL,
        NativeSaveState nvarchar(40) NOT NULL,
        ReceiptVchCode int NULL,
        SaveAttemptedAtUtc datetime2(3) NULL,
        ResolvedAtUtc datetime2(3) NULL,
        CONSTRAINT CK_BC54CreateState CHECK (NativeSaveState IN
          (N'CLAIMED',N'SAVE_ATTEMPTED',N'SAVED_VERIFIED',N'REVIEW_REQUIRED'))
      );
    END;

    IF OBJECT_ID(N'dbo.BusyCloudCommissionCohortControl',N'U') IS NULL
    BEGIN
      CREATE TABLE dbo.BusyCloudCommissionCohortControl (
        CohortKey nvarchar(80) NOT NULL PRIMARY KEY,
        LaunchAtUtc datetime2(7) NULL,
        ShadowWriterEnabled bit NOT NULL CONSTRAINT DF_BC54Shadow DEFAULT(0),
        CommissionWriterEnabled bit NOT NULL CONSTRAINT DF_BC54Writer DEFAULT(0)
      );
    END;
    -- A newly deployed customer is never automatically opted into settlement writes.
    -- Existing test/pilot cohorts are never modified by this migration.
    IF NOT EXISTS(SELECT 1 FROM dbo.BusyCloudCommissionCohortControl
                  WHERE CohortKey=N'PDC_REGULAR_DATE_V1_20261123')
      INSERT dbo.BusyCloudCommissionCohortControl
        (CohortKey,LaunchAtUtc,ShadowWriterEnabled,CommissionWriterEnabled)
      VALUES (N'PDC_REGULAR_DATE_V1_20261123',NULL,0,0);

    IF OBJECT_ID(N'dbo.BusyCloudCommissionReceiptLifecycle',N'U') IS NULL
    BEGIN
      CREATE TABLE dbo.BusyCloudCommissionReceiptLifecycle (
        ReceiptVchCode int NOT NULL PRIMARY KEY,
        ReceiptNo nvarchar(100) NOT NULL,
        VoucherDate datetime2 NOT NULL,
        OriginState nvarchar(24) NOT NULL,
        CurrentState nvarchar(24) NOT NULL,
        EffectiveSettlementDate datetime2 NULL,
        DateEvidence nvarchar(40) NOT NULL,
        DatePolicyConfirmed int NOT NULL,
        ObservedAt datetime2 NOT NULL,
        UpdatedAt datetime2 NOT NULL,
        CONSTRAINT CK_BC54Origin CHECK(OriginState IN(N'PDC_OBSERVED',N'REGULAR_CREATED')),
        CONSTRAINT CK_BC54State CHECK(CurrentState IN(N'PDC',N'REGULAR')),
        CONSTRAINT CK_BC54Confirmed CHECK(DatePolicyConfirmed IN(0,1))
      );
    END;

    IF OBJECT_ID(N'dbo.BusyCloudCommissionReceiptConversionEvidence',N'U') IS NULL
    BEGIN
      CREATE TABLE dbo.BusyCloudCommissionReceiptConversionEvidence (
        ReceiptVchCode int NOT NULL PRIMARY KEY,
        DatePolicyId nvarchar(80) NOT NULL,
        EvidenceKind nvarchar(40) NOT NULL,
        EvidenceRef nvarchar(160) NOT NULL UNIQUE,
        VerifiedAtUtc datetime2(3) NOT NULL,
        CompanyUtcOffsetMinutes int NOT NULL,
        EffectiveSettlementDate date NOT NULL,
        OriginalXmlSha256 char(64) NULL,
        FinancialParityConfirmed bit NOT NULL,
        CreatedAtUtc datetime2(3) NOT NULL
      );
    END;

    IF OBJECT_ID(N'dbo.BusyCloudPdcConversionAttempt',N'U') IS NULL
    BEGIN
      CREATE TABLE dbo.BusyCloudPdcConversionAttempt (
        ReceiptVchCode int NOT NULL PRIMARY KEY,
        ReceiptNo nvarchar(100) NOT NULL,
        OriginalXmlSha256 char(64) NOT NULL,
        EvidenceRef nvarchar(160) NOT NULL UNIQUE,
        NativeSaveState nvarchar(40) NOT NULL,
        SaveAttemptedAtUtc datetime2(3) NOT NULL,
        VerifiedAtUtc datetime2(3) NULL,
        EffectiveSettlementDate date NULL,
        FinancialParityConfirmed bit NOT NULL,
        RegistrationStatus nvarchar(40) NOT NULL,
        UpdatedAtUtc datetime2(3) NOT NULL
      );
    END;

    -- Existing schema must match the caller contract; no unsafe ALTER or DROP.
    DECLARE @tables TABLE (TableName sysname NOT NULL,ColumnName sysname NOT NULL);
    INSERT @tables(TableName,ColumnName) VALUES
      (N'BusyCloudPdcCreateAttempt',N'RequestKey'),
      (N'BusyCloudPdcCreateAttempt',N'PayloadSha256'),
      (N'BusyCloudPdcCreateAttempt',N'ReceiptSeries'),
      (N'BusyCloudPdcCreateAttempt',N'ProposedReceiptNo'),
      (N'BusyCloudPdcCreateAttempt',N'NativeSaveState'),
      (N'BusyCloudPdcCreateAttempt',N'ReceiptVchCode'),
      (N'BusyCloudPdcCreateAttempt',N'SaveAttemptedAtUtc'),
      (N'BusyCloudPdcCreateAttempt',N'ResolvedAtUtc'),
      (N'BusyCloudCommissionCohortControl',N'CohortKey'),
      (N'BusyCloudCommissionCohortControl',N'LaunchAtUtc'),
      (N'BusyCloudCommissionCohortControl',N'ShadowWriterEnabled'),
      (N'BusyCloudCommissionCohortControl',N'CommissionWriterEnabled'),
      (N'BusyCloudCommissionReceiptLifecycle',N'ReceiptVchCode'),
      (N'BusyCloudCommissionReceiptLifecycle',N'ReceiptNo'),
      (N'BusyCloudCommissionReceiptLifecycle',N'VoucherDate'),
      (N'BusyCloudCommissionReceiptLifecycle',N'OriginState'),
      (N'BusyCloudCommissionReceiptLifecycle',N'CurrentState'),
      (N'BusyCloudCommissionReceiptLifecycle',N'EffectiveSettlementDate'),
      (N'BusyCloudCommissionReceiptLifecycle',N'DateEvidence'),
      (N'BusyCloudCommissionReceiptLifecycle',N'DatePolicyConfirmed'),
      (N'BusyCloudCommissionReceiptLifecycle',N'ObservedAt'),
      (N'BusyCloudCommissionReceiptLifecycle',N'UpdatedAt'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'ReceiptVchCode'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'DatePolicyId'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'EvidenceKind'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'EvidenceRef'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'VerifiedAtUtc'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'CompanyUtcOffsetMinutes'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'EffectiveSettlementDate'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'OriginalXmlSha256'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'FinancialParityConfirmed'),
      (N'BusyCloudCommissionReceiptConversionEvidence',N'CreatedAtUtc'),
      (N'BusyCloudPdcConversionAttempt',N'ReceiptVchCode'),
      (N'BusyCloudPdcConversionAttempt',N'ReceiptNo'),
      (N'BusyCloudPdcConversionAttempt',N'OriginalXmlSha256'),
      (N'BusyCloudPdcConversionAttempt',N'EvidenceRef'),
      (N'BusyCloudPdcConversionAttempt',N'NativeSaveState'),
      (N'BusyCloudPdcConversionAttempt',N'SaveAttemptedAtUtc'),
      (N'BusyCloudPdcConversionAttempt',N'VerifiedAtUtc'),
      (N'BusyCloudPdcConversionAttempt',N'EffectiveSettlementDate'),
      (N'BusyCloudPdcConversionAttempt',N'FinancialParityConfirmed'),
      (N'BusyCloudPdcConversionAttempt',N'RegistrationStatus'),
      (N'BusyCloudPdcConversionAttempt',N'UpdatedAtUtc');
    IF EXISTS(SELECT 1 FROM @tables x LEFT JOIN sys.tables t ON t.name=x.TableName AND SCHEMA_NAME(t.schema_id)=N'dbo'
          LEFT JOIN sys.columns c ON c.object_id=t.object_id AND c.name=x.ColumnName
          WHERE c.column_id IS NULL)
       THROW 55404,'C54: incompatible existing PDC lifecycle schema; migration refused.',1;

    -- Identity must remain unique, because idempotency and commission depend on it.
    IF NOT EXISTS (SELECT 1 FROM sys.key_constraints
                   WHERE parent_object_id=OBJECT_ID(N'dbo.BusyCloudPdcCreateAttempt') AND [type]='PK')
       THROW 55405,'C54: creation-attempt primary key missing.',1;
    IF NOT EXISTS (SELECT 1 FROM sys.key_constraints
                   WHERE parent_object_id=OBJECT_ID(N'dbo.BusyCloudCommissionReceiptLifecycle') AND [type]='PK')
       THROW 55406,'C54: lifecycle primary key missing.',1;
    IF NOT EXISTS (SELECT 1 FROM sys.key_constraints
                   WHERE parent_object_id=OBJECT_ID(N'dbo.BusyCloudPdcConversionAttempt') AND [type]='PK')
       THROW 55407,'C54: conversion attempt primary key missing.',1;

    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF XACT_STATE()<>0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
'@
        $p=$cmd.Parameters.Add('@expectedDatabase',[System.Data.SqlDbType]::NVarChar,128)
        $p.Value=$db
        [void]$cmd.ExecuteNonQuery()
        return @{success=$true;skipped=$false;database=$db;scope='FISCAL';schemaVersion='C54'}
    } catch {
        return @{success=$false;database=$(if($ctx){[string]$ctx.database}else{''});error=$_.Exception.Message}
    } finally {
        if($cmd){$cmd.Dispose()}
        if($ctx){Close-WebApprovalDbContext -Context $ctx}
    }
}
