# modules/offline_voucher_sync.ps1
# -----------------------------------------------------------------------------
# BusyCloud Local Voucher Synchronization (NEW implementation)
#
# This module is intentionally independent from the old offline_sync_*.ps1
# implementation. It provides:
#   - durable idempotency in the selected BUSY company database
#   - SQL Server + Access support
#   - safe retry / crash-window handling
#   - current numbering lookup immediately before posting
#   - reuse of the existing Create-Voucher pipeline
#
# Current scope: CREATE Sale vouchers only (BUSY VchType = 9).
# PowerShell 5.1 compatible.
# -----------------------------------------------------------------------------

Set-StrictMode -Version Latest

$script:OfflineSyncLedgerTable = 'BusyCloudOfflineVoucherSync'
$script:OfflineSyncStaleMinutes = 10

# -----------------------------------------------------------------------------
# Generic helpers
# -----------------------------------------------------------------------------

function Get-OfflineSyncPropertyValue {
    param(
        $Object,
        [Parameter(Mandatory = $true)][string[]]$Names,
        $DefaultValue = $null
    )

    if ($null -eq $Object) {
        return $DefaultValue
    }

    foreach ($name in $Names) {
        try {
            if ($Object -is [System.Collections.IDictionary]) {
                if ($Object.Contains($name)) {
                    return $Object[$name]
                }
            }

            $property = $Object.PSObject.Properties[$name]
            if ($null -ne $property) {
                return $property.Value
            }
        }
        catch {
        }
    }

    return $DefaultValue
}

function ConvertTo-OfflineSyncBool {
    param($Value)

    if ($Value -is [bool]) {
        return [bool]$Value
    }

    if ($null -eq $Value) {
        return $false
    }

    $text = ([string]$Value).Trim().ToLowerInvariant()
    return ($text -in @('1', 'true', 'yes', 'y'))
}

function Test-OfflineSyncDateText {
    param(
        [string]$Value
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }

    $parsed = [datetime]::MinValue
    $formats = @(
        'dd-MM-yyyy',
        'yyyy-MM-dd',
        'dd/MM/yyyy',
        'yyyy/MM/dd'
    )

    foreach ($format in $formats) {
        if (
            [datetime]::TryParseExact(
                $Value.Trim(),
                $format,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None,
                [ref]$parsed
            )
        ) {
            return $true
        }
    }

    return [datetime]::TryParse(
        $Value.Trim(),
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AllowWhiteSpaces,
        [ref]$parsed
    )
}


function ConvertTo-OfflineSyncNumberingDate {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Value
    )

    $clean = $Value.Trim()

    if ([string]::IsNullOrWhiteSpace($clean)) {
        throw 'Voucher date is required.'
    }

    $parsed = [datetime]::MinValue

    $formats = @(
        'dd-MM-yyyy',
        'yyyy-MM-dd',
        'dd/MM/yyyy',
        'yyyy/MM/dd'
    )

    foreach ($format in $formats) {
        if (
            [datetime]::TryParseExact(
                $clean,
                $format,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None,
                [ref]$parsed
            )
        ) {
            # The Web/BUSY numbering layer is safest with the ISO form.
            return $parsed.ToString('yyyy-MM-dd')
        }
    }

    if (
        [datetime]::TryParse(
            $clean,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AllowWhiteSpaces,
            [ref]$parsed
        )
    ) {
        return $parsed.ToString('yyyy-MM-dd')
    }

    throw "Voucher date '$Value' is invalid."
}

function Copy-OfflineSyncObject {
    param($Object)

    if ($null -eq $Object) {
        return $null
    }

    return (
        $Object |
        ConvertTo-Json -Depth 100 -Compress |
        ConvertFrom-Json
    )
}

function Get-OfflineSyncRequestHash {
    param(
        [Parameter(Mandatory = $true)]$Data
    )

    $hashSource = [ordered]@{
        schemaVersion      = Get-OfflineSyncPropertyValue -Object $Data -Names @('schemaVersion') -DefaultValue 1
        localId            = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
        localReference     = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localReference') -DefaultValue '')).Trim()
        vchType            = [int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0)
        requestedVchNo     = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchNo') -DefaultValue '')).Trim()
        requestedVchSeries = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchSeries') -DefaultValue '')).Trim()
        voucherDate        = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('voucherDate') -DefaultValue '')).Trim()
        payload            = Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
    }

    $json = $hashSource | ConvertTo-Json -Depth 100 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $sha = [System.Security.Cryptography.SHA256]::Create()

    try {
        $hashBytes = $sha.ComputeHash($bytes)
        return -join ($hashBytes | ForEach-Object { $_.ToString('x2') })
    }
    finally {
        $sha.Dispose()
    }
}

function New-OfflineSyncDbCommand {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][string]$Sql,
        [hashtable]$Parameters = @{}
    )

    $command = $Connection.CreateCommand()

    if ($IsSqlServer) {
        $command.CommandText = $Sql

        $parameterNames = @(
            [regex]::Matches($Sql, '@([A-Za-z_][A-Za-z0-9_]*)') |
            ForEach-Object { $_.Groups[1].Value } |
            Select-Object -Unique
        )

        foreach ($name in $parameterNames) {
            $parameter = $command.CreateParameter()
            $parameter.ParameterName = "@$name"

            $value = $null
            if ($Parameters.ContainsKey($name)) {
                $value = $Parameters[$name]
            }

            $parameter.Value = if ($null -eq $value) {
                [DBNull]::Value
            }
            else {
                $value
            }

            [void]$command.Parameters.Add($parameter)
        }
    }
    else {
        # OleDb parameters are positional even when SQL text uses @names.
        # Replace each occurrence with '?' and add the matching value in exactly
        # the same order in which it appears in the SQL statement.
        $matches = [regex]::Matches($Sql, '@([A-Za-z_][A-Za-z0-9_]*)')
        $command.CommandText = [regex]::Replace(
            $Sql,
            '@([A-Za-z_][A-Za-z0-9_]*)',
            '?'
        )

        # C231: Jet/OleDb is positional AND type-sensitive. The voucher sync
        # ledger contains MEMO, DATETIME, integer and TEXT columns. Relying on
        # CreateParameter()'s inferred VarWChar type for every value can produce
        # 'Data type mismatch in criteria expression' before BUSY COM is called.
        # Scope explicit binding ONLY to the shared offline ledger so normal
        # BUSY master and transaction queries retain their existing behavior.
        $accessLedgerSql = ($Sql.IndexOf(
            ('[' + $script:OfflineSyncLedgerTable + ']'),
            [System.StringComparison]::OrdinalIgnoreCase) -ge 0)

        foreach ($match in $matches) {
            $name = $match.Groups[1].Value
            $parameter = $command.CreateParameter()
            if ($accessLedgerSql) {
                $parameter.ParameterName = '@' + $name
                switch ($name) {
                    { $_ -in @('VchType', 'FinalVchCode', 'AttemptCount') } {
                        $parameter.OleDbType = [System.Data.OleDb.OleDbType]::Integer
                        break
                    }
                    'CanRetry' {
                        $parameter.OleDbType = [System.Data.OleDb.OleDbType]::UnsignedTinyInt
                        break
                    }
                    { $_ -in @('CreatedAt', 'UpdatedAt', 'SyncedAt') } {
                        # Jet DATETIME is OLE DB DBTYPE_DATE (schema DATA_TYPE 7).
                        # DBTimeStamp failed on the C232 isolated-copy INSERTs.
                        $parameter.OleDbType = [System.Data.OleDb.OleDbType]::Date
                        break
                    }
                    { $_ -in @('RequestPayload', 'ErrorMessage') } {
                        $parameter.OleDbType = [System.Data.OleDb.OleDbType]::LongVarWChar
                        break
                    }
                    default {
                        $parameter.OleDbType = [System.Data.OleDb.OleDbType]::VarWChar
                    }
                }
            }

            $value = $null
            if ($Parameters.ContainsKey($name)) {
                $value = $Parameters[$name]
            }

            $parameter.Value = if ($null -eq $value) {
                [DBNull]::Value
            }
            else {
                $value
            }

            # Never truncate a ledger MEMO or a scope/identity string. Jet
            # receives the full value and remains responsible for column limits.
            if ($accessLedgerSql -and $null -ne $value -and
                $parameter.OleDbType -in @(
                    [System.Data.OleDb.OleDbType]::VarWChar,
                    [System.Data.OleDb.OleDbType]::LongVarWChar)) {
                $parameter.Size = [math]::Max(1, ([string]$value).Length)
            }
            [void]$command.Parameters.Add($parameter)
        }
    }

    return $command
}

function Invoke-OfflineSyncNonQuery {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][string]$Sql,
        [hashtable]$Parameters = @{}
    )

    $command = New-OfflineSyncDbCommand `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $Sql `
        -Parameters $Parameters

    try {
        return [int]$command.ExecuteNonQuery()
    }
    catch {
        # Stage-only diagnostic; do not log parameter values or payload JSON.
        if (-not $IsSqlServer -and $Sql.IndexOf(
                ('[' + $script:OfflineSyncLedgerTable + ']'),
                [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $verb = [regex]::Match($Sql, '^\s*(INSERT|UPDATE|DELETE|CREATE)',
                [System.Text.RegularExpressions.RegexOptions]::IgnoreCase).Groups[1].Value.ToUpperInvariant()
            throw ('C231_ACCESS_LEDGER_' + $verb + ': ' + $_.Exception.Message)
        }
        throw
    }
    finally {
        $command.Dispose()
    }
}

function Invoke-OfflineSyncQuerySingle {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][string]$Sql,
        [hashtable]$Parameters = @{}
    )

    $command = New-OfflineSyncDbCommand `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $Sql `
        -Parameters $Parameters

    $reader = $null

    try {
        $reader = $command.ExecuteReader()

        if (-not $reader.Read()) {
            return $null
        }

        $row = [ordered]@{}

        for ($i = 0; $i -lt $reader.FieldCount; $i++) {
            $name = $reader.GetName($i)
            $row[$name] = if ($reader.IsDBNull($i)) {
                $null
            }
            else {
                $reader.GetValue($i)
            }
        }

        return [pscustomobject]$row
    }
    finally {
        if ($null -ne $reader) {
            try { $reader.Close() } catch {}
            try { $reader.Dispose() } catch {}
        }

        $command.Dispose()
    }
}

# -----------------------------------------------------------------------------
# Ledger storage
# -----------------------------------------------------------------------------

function Test-OfflineSyncAccessTableExists {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][string]$TableName
    )

    try {
        $schema = $Connection.GetSchema('Tables')

        foreach ($row in $schema.Rows) {
            $name = ''
            try { $name = ([string]$row['TABLE_NAME']).Trim() } catch {}

            if ($name -ieq $TableName) {
                return $true
            }
        }
    }
    catch {
    }

    return $false
}

function Ensure-OfflineSyncLedger {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer
    )

    $table = $script:OfflineSyncLedgerTable

    if ($IsSqlServer) {
        $sql = @"
IF OBJECT_ID('dbo.$table', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.$table (
        [Id] BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        [LocalId] VARCHAR(100) NOT NULL,
        [InstanceId] VARCHAR(100) NOT NULL,
        [CompanyCode] VARCHAR(50) NOT NULL,
        [UserName] NVARCHAR(150) NULL,
        [VchType] INT NOT NULL,
        [VchSeries] NVARCHAR(150) NULL,
        [RequestedVchNo] NVARCHAR(150) NULL,
        [PostingVchNo] NVARCHAR(150) NULL,
        [FinalVchNo] NVARCHAR(150) NULL,
        [FinalVchCode] INT NULL,
        [Status] VARCHAR(30) NOT NULL,
        [Phase] VARCHAR(30) NOT NULL,
        [ProcessingToken] VARCHAR(64) NULL,
        [RequestHash] VARCHAR(64) NOT NULL,
        [RequestPayload] NVARCHAR(MAX) NULL,
        [ErrorMessage] NVARCHAR(MAX) NULL,
        [CanRetry] INT NOT NULL CONSTRAINT [DF_${table}_CanRetry] DEFAULT(1),
        [AttemptCount] INT NOT NULL CONSTRAINT [DF_${table}_AttemptCount] DEFAULT(0),
        [CreatedAt] DATETIME2 NOT NULL,
        [UpdatedAt] DATETIME2 NOT NULL,
        [SyncedAt] DATETIME2 NULL,
        CONSTRAINT [UQ_${table}_Scope] UNIQUE ([LocalId], [InstanceId], [CompanyCode])
    );
END
"@

        [void](Invoke-OfflineSyncNonQuery `
            -Connection $Connection `
            -IsSqlServer $true `
            -Sql $sql)

        return
    }

    if (Test-OfflineSyncAccessTableExists -Connection $Connection -TableName $table) {
        return
    }

    $createSql = @"
CREATE TABLE [$table] (
    [Id] AUTOINCREMENT CONSTRAINT [PK_${table}] PRIMARY KEY,
    [LocalId] TEXT(100) NOT NULL,
    [InstanceId] TEXT(100) NOT NULL,
    [CompanyCode] TEXT(50) NOT NULL,
    [UserName] TEXT(150),
    [VchType] INTEGER NOT NULL,
    [VchSeries] TEXT(150),
    [RequestedVchNo] TEXT(150),
    [PostingVchNo] TEXT(150),
    [FinalVchNo] TEXT(150),
    [FinalVchCode] LONG,
    [Status] TEXT(30) NOT NULL,
    [Phase] TEXT(30) NOT NULL,
    [ProcessingToken] TEXT(64),
    [RequestHash] TEXT(64) NOT NULL,
    [RequestPayload] MEMO,
    [ErrorMessage] MEMO,
    [CanRetry] BYTE,
    [AttemptCount] LONG,
    [CreatedAt] DATETIME,
    [UpdatedAt] DATETIME,
    [SyncedAt] DATETIME
)
"@

    try {
        [void](Invoke-OfflineSyncNonQuery `
            -Connection $Connection `
            -IsSqlServer $false `
            -Sql $createSql)
    }
    catch {
        # Another request/process may have created it after our schema check.
        if (-not (Test-OfflineSyncAccessTableExists -Connection $Connection -TableName $table)) {
            throw
        }
    }

    $indexSql = @"
CREATE UNIQUE INDEX [UQ_${table}_Scope]
ON [$table] ([LocalId], [InstanceId], [CompanyCode])
"@

    try {
        [void](Invoke-OfflineSyncNonQuery `
            -Connection $Connection `
            -IsSqlServer $false `
            -Sql $indexSql)
    }
    catch {
        # If the index already exists because another process won the race,
        # the table is still usable.
    }
}

function Get-OfflineSyncLedgerRecord {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][string]$LocalId,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    $table = $script:OfflineSyncLedgerTable

    $sql = @"
SELECT TOP 1 *
FROM [$table]
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
"@

    return Invoke-OfflineSyncQuerySingle `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters @{
            LocalId = $LocalId
            InstanceId = $InstanceId
            CompanyCode = $CompanyCode
        }
}

function Add-OfflineSyncLedgerRecord {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$UserName,
        [Parameter(Mandatory = $true)][string]$RequestHash,
        [Parameter(Mandatory = $true)][string]$ProcessingToken
    )

    $table = $script:OfflineSyncLedgerTable
    $now = Get-Date
    $payloadJson = $Data | ConvertTo-Json -Depth 100 -Compress

    $vchType = [int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0)
    $series = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchSeries') -DefaultValue '')).Trim()
    $requestedNo = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchNo') -DefaultValue '')).Trim()

    $sql = @"
INSERT INTO [$table] (
    [LocalId], [InstanceId], [CompanyCode], [UserName],
    [VchType], [VchSeries], [RequestedVchNo],
    [Status], [Phase], [ProcessingToken], [RequestHash],
    [RequestPayload], [ErrorMessage], [CanRetry], [AttemptCount],
    [CreatedAt], [UpdatedAt]
)
VALUES (
    @LocalId, @InstanceId, @CompanyCode, @UserName,
    @VchType, @VchSeries, @RequestedVchNo,
    'PROCESSING', 'VALIDATING', @ProcessingToken, @RequestHash,
    @RequestPayload, NULL, 1, 1,
    @CreatedAt, @UpdatedAt
)
"@

    return Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters @{
            LocalId = ([string]$Data.localId).Trim()
            InstanceId = $InstanceId
            CompanyCode = $CompanyCode
            UserName = $UserName
            VchType = $vchType
            VchSeries = $series
            RequestedVchNo = $requestedNo
            ProcessingToken = $ProcessingToken
            RequestHash = $RequestHash
            RequestPayload = $payloadJson
            CreatedAt = $now
            UpdatedAt = $now
        }
}

function Set-OfflineSyncLedgerPhase {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$ProcessingToken,
        [Parameter(Mandatory = $true)][string]$Phase,
        [string]$PostingVchNo = ''
    )

    $table = $script:OfflineSyncLedgerTable
    $now = Get-Date

    $postingValue = if ([string]::IsNullOrWhiteSpace($PostingVchNo)) {
        $null
    }
    else {
        $PostingVchNo.Trim()
    }

    $parameters = @{
        Phase = $Phase
        UpdatedAt = $now
        LocalId = ([string]$Data.localId).Trim()
        InstanceId = $InstanceId
        CompanyCode = $CompanyCode
        ProcessingToken = $ProcessingToken
    }

    if ($null -eq $postingValue) {
        $sql = @"
UPDATE [$table]
SET [Phase] = @Phase,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = 'PROCESSING'
  AND [ProcessingToken] = @ProcessingToken
"@
    }
    else {
        $parameters['PostingVchNo'] = $postingValue
        $sql = @"
UPDATE [$table]
SET [Phase] = @Phase,
    [PostingVchNo] = @PostingVchNo,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = 'PROCESSING'
  AND [ProcessingToken] = @ProcessingToken
"@
    }

    return Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters $parameters
}

function Set-OfflineSyncLedgerFailed {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$ProcessingToken,
        [Parameter(Mandatory = $true)][string]$ErrorMessage,
        [bool]$CanRetry = $true
    )

    $table = $script:OfflineSyncLedgerTable

    $sql = @"
UPDATE [$table]
SET [Status] = 'FAILED',
    [Phase] = 'FAILED',
    [ErrorMessage] = @ErrorMessage,
    [CanRetry] = @CanRetry,
    [ProcessingToken] = NULL,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [ProcessingToken] = @ProcessingToken
"@

    return Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters @{
            ErrorMessage = $ErrorMessage
            CanRetry = if ($CanRetry) { 1 } else { 0 }
            UpdatedAt = Get-Date
            LocalId = ([string]$Data.localId).Trim()
            InstanceId = $InstanceId
            CompanyCode = $CompanyCode
            ProcessingToken = $ProcessingToken
        }
}

function Set-OfflineSyncLedgerReviewRequired {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [string]$ProcessingToken = '',
        [Parameter(Mandatory = $true)][string]$ErrorMessage
    )

    $table = $script:OfflineSyncLedgerTable

    $whereToken = ''
    $parameters = @{
        ErrorMessage = $ErrorMessage
        UpdatedAt = Get-Date
        LocalId = ([string]$Data.localId).Trim()
        InstanceId = $InstanceId
        CompanyCode = $CompanyCode
    }

    if (-not [string]::IsNullOrWhiteSpace($ProcessingToken)) {
        $whereToken = ' AND [ProcessingToken] = @ProcessingToken'
        $parameters['ProcessingToken'] = $ProcessingToken
    }

    $sql = @"
UPDATE [$table]
SET [Status] = 'REVIEW_REQUIRED',
    [Phase] = 'REVIEW_REQUIRED',
    [ErrorMessage] = @ErrorMessage,
    [CanRetry] = 0,
    [ProcessingToken] = NULL,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode$($whereToken)
"@

    return Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters $parameters
}

function Set-OfflineSyncLedgerSynced {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [string]$ProcessingToken = '',
        [Parameter(Mandatory = $true)]
        [ValidateSet('PROCESSING', 'REVIEW_REQUIRED')]
        [string]$ExpectedStatus,
        [Parameter(Mandatory = $true)][string]$FinalVchNo,
        [int]$FinalVchCode = 0,
        [string]$WarningMessage = ''
    )

    $table = $script:OfflineSyncLedgerTable
    $now = Get-Date

    $whereToken = ''
    $parameters = @{
        FinalVchNo = $FinalVchNo
        FinalVchCode = if ($FinalVchCode -gt 0) { $FinalVchCode } else { $null }
        ErrorMessage = if ([string]::IsNullOrWhiteSpace($WarningMessage)) { $null } else { $WarningMessage }
        UpdatedAt = $now
        SyncedAt = $now
        LocalId = ([string]$Data.localId).Trim()
        InstanceId = $InstanceId
        CompanyCode = $CompanyCode
    }

    # C131: compare-and-swap finalization. A posted voucher may exist even
    # when our ledger ownership has changed. Never mark an unrelated state
    # SYNCED. An active posting requires its exact ownership token; a manual
    # reconciliation requires a tokenless REVIEW_REQUIRED row.
    $parameters['ExpectedStatus'] = $ExpectedStatus
    if ($ExpectedStatus -eq 'PROCESSING') {
        if ([string]::IsNullOrWhiteSpace($ProcessingToken)) {
            throw 'C131_OFFLINE_SYNC_PROCESSING_TOKEN_REQUIRED: reconcile the native voucher; do not retry creation.'
        }
        $whereToken = ' AND [ProcessingToken] = @ProcessingToken'
        $parameters['ProcessingToken'] = $ProcessingToken
    }
    else {
        if (-not [string]::IsNullOrWhiteSpace($ProcessingToken)) {
            throw 'C131_OFFLINE_SYNC_REVIEW_TOKEN_UNEXPECTED: manual review must be tokenless.'
        }
        $whereToken = ' AND [ProcessingToken] IS NULL'
    }

    $sql = @"
UPDATE [$table]
SET [Status] = 'SYNCED',
    [Phase] = 'COMPLETED',
    [FinalVchNo] = @FinalVchNo,
    [FinalVchCode] = @FinalVchCode,
    [ErrorMessage] = @ErrorMessage,
    [CanRetry] = 0,
    [ProcessingToken] = NULL,
    [UpdatedAt] = @UpdatedAt,
    [SyncedAt] = @SyncedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = @ExpectedStatus$($whereToken)
"@

    # C129: The native readback may have succeeded while the ownership token
    # changed, or the durable ledger write matched no row. Never report a
    # voucher as SYNCED unless exactly one ledger row was finalized.
    # Throwing here fails closed; callers must not perform a second native create.
    $affected = [int](Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters $parameters)

    if ($affected -ne 1) {
        throw ('C129_OFFLINE_SYNC_FINALIZE_NOT_DURABLE: expected exactly one ' +
            'ledger row in SYNCED/COMPLETED transition; affected=' + $affected +
            '. Reconcile the existing BUSY voucher. Never create it again automatically.')
    }
    return $affected
}

function Claim-OfflineSyncExistingRecord {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Record,
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$RequestHash,
        [Parameter(Mandatory = $true)][string]$ProcessingToken
    )

    $status = ([string]$Record.Status).Trim().ToUpperInvariant()
    $phase = ([string]$Record.Phase).Trim().ToUpperInvariant()
    $storedHash = ([string]$Record.RequestHash).Trim().ToLowerInvariant()

    if ($storedHash -ne $RequestHash.ToLowerInvariant()) {
        return @{
            success = $false
            conflict = $true
            httpStatus = 409
            errorCode = 'IDEMPOTENCY_PAYLOAD_MISMATCH'
            error = 'This localId was already used for different voucher data. A localId must never be reused for another transaction.'
        }
    }

    if ($status -eq 'SYNCED') {
        $syncedAt = $null
        if ($null -ne $Record.SyncedAt) {
            try { $syncedAt = ([datetime]$Record.SyncedAt).ToString('o') } catch {}
        }

        return @{
            success = $true
            alreadyProcessed = $true
            localId = ([string]$Data.localId).Trim()
            finalVchNo = [string]$Record.FinalVchNo
            finalVchCode = if ($null -ne $Record.FinalVchCode) { [int]$Record.FinalVchCode } else { $null }
            syncedAt = $syncedAt
        }
    }

    if ($status -eq 'REVIEW_REQUIRED') {
        return @{
            success = $false
            conflict = $true
            reviewRequired = $true
            httpStatus = 409
            errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
            error = if (-not [string]::IsNullOrWhiteSpace([string]$Record.ErrorMessage)) {
                [string]$Record.ErrorMessage
            }
            else {
                'This transaction needs reconciliation before another create attempt can be made.'
            }
        }
    }

    if ($status -eq 'PROCESSING') {
        $updatedAt = [datetime]::MinValue
        try { $updatedAt = [datetime]$Record.UpdatedAt } catch {}

        $isFresh = (
            $updatedAt -ne [datetime]::MinValue -and
            $updatedAt -gt (Get-Date).AddMinutes(-1 * $script:OfflineSyncStaleMinutes)
        )

        if ($isFresh) {
            return @{
                success = $false
                conflict = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_IN_PROGRESS'
                error = 'This local voucher is already being synchronized.'
            }
        }

        # We deliberately never blindly retry after entering the BUSY posting
        # phase. The previous process could have created the voucher and crashed
        # before updating the ledger.
        if ($phase -in @('POSTING_TO_BUSY', 'COMPLETING')) {
            return @{
                success = $false
                conflict = $true
                stalePosting = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_STALE_POSTING'
                error = 'A previous synchronization stopped during BUSY posting. The server must reconcile the possible BUSY voucher before another create attempt.'
            }
        }

        $table = $script:OfflineSyncLedgerTable
        $oldToken = ([string]$Record.ProcessingToken).Trim()

        if ([string]::IsNullOrWhiteSpace($oldToken)) {
            return @{
                success = $false
                conflict = $true
                reviewRequired = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
                error = 'A stale PROCESSING record has no ownership token. Automatic retry is blocked for safety.'
            }
        }

        $rows = Invoke-OfflineSyncNonQuery `
            -Connection $Connection `
            -IsSqlServer $IsSqlServer `
            -Sql @"
UPDATE [$table]
SET [Status] = 'PROCESSING',
    [Phase] = 'VALIDATING',
    [ProcessingToken] = @ProcessingToken,
    [ErrorMessage] = NULL,
    [CanRetry] = 1,
    [AttemptCount] = [AttemptCount] + 1,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = 'PROCESSING'
  AND [ProcessingToken] = @OldProcessingToken
"@ `
            -Parameters @{
                ProcessingToken = $ProcessingToken
                UpdatedAt = Get-Date
                LocalId = ([string]$Data.localId).Trim()
                InstanceId = $InstanceId
                CompanyCode = $CompanyCode
                OldProcessingToken = $oldToken
            }

        if ($rows -eq 1) {
            return @{ success = $true; claimed = $true }
        }

        return @{
            success = $false
            conflict = $true
            httpStatus = 409
            errorCode = 'OFFLINE_SYNC_IN_PROGRESS'
            error = 'Another synchronization process claimed this local voucher.'
        }
    }

    if ($status -eq 'FAILED') {
        $canRetry = 0
        try { $canRetry = [int]$Record.CanRetry } catch {}

        # C108.1: only the exact pre-numbering, pre-native validation rejection
        # is a deterministic 422 on repeat. Never reclassify uncertain posting,
        # ordinary FAILED rows or REVIEW_REQUIRED as deterministic failures.
        # A changed payload must use a NEW localId (the immutable idempotency
        # hash is checked ABOVE this branch). Do not secretly reset this row.
        $preSaveMarker = 'C108_SALE_SUNDRY_PRE_SAVE_REJECTED:'
        $savedError = [string]$Record.ErrorMessage
        $postingCandidate = ([string]$Record.PostingVchNo).Trim()
        if ($canRetry -ne 1 -and $phase -eq 'FAILED' -and
            [string]::IsNullOrWhiteSpace($postingCandidate) -and
            $savedError.StartsWith($preSaveMarker,[System.StringComparison]::Ordinal)) {
            return @{
                success = $false
                created = $false
                reviewRequired = $false
                retryable = $false
                canRetry = $false
                httpStatus = 422
                errorCode = 'C108_SALE_SUNDRY_PRE_SAVE_REJECTED'
                error = $savedError
                message = 'This draft was rejected before a BUSY save. To change it, create a new local draft with a new localId; do not retry this unchanged record.'
            }
        }

        if ($canRetry -ne 1) {
            return @{
                success = $false
                conflict = $true
                reviewRequired = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
                error = if (-not [string]::IsNullOrWhiteSpace([string]$Record.ErrorMessage)) {
                    [string]$Record.ErrorMessage
                }
                else {
                    'The previous failure cannot be retried automatically.'
                }
            }
        }

        $table = $script:OfflineSyncLedgerTable
        $rows = Invoke-OfflineSyncNonQuery `
            -Connection $Connection `
            -IsSqlServer $IsSqlServer `
            -Sql @"
UPDATE [$table]
SET [Status] = 'PROCESSING',
    [Phase] = 'VALIDATING',
    [ProcessingToken] = @ProcessingToken,
    [ErrorMessage] = NULL,
    [CanRetry] = 1,
    [AttemptCount] = [AttemptCount] + 1,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = 'FAILED'
  AND [CanRetry] = 1
"@ `
            -Parameters @{
                ProcessingToken = $ProcessingToken
                UpdatedAt = Get-Date
                LocalId = ([string]$Data.localId).Trim()
                InstanceId = $InstanceId
                CompanyCode = $CompanyCode
            }

        if ($rows -eq 1) {
            return @{ success = $true; claimed = $true }
        }

        return @{
            success = $false
            conflict = $true
            httpStatus = 409
            errorCode = 'OFFLINE_SYNC_IN_PROGRESS'
            error = 'Another synchronization process claimed this retry first.'
        }
    }

    return @{
        success = $false
        conflict = $true
        httpStatus = 409
        errorCode = 'OFFLINE_SYNC_INVALID_SERVER_STATE'
        error = "Offline synchronization ledger has an unsupported state: $status."
    }
}

# -----------------------------------------------------------------------------
# Validation / numbering / reconciliation
# -----------------------------------------------------------------------------

function Test-OfflineVoucherSyncRequest {
    param(
        [Parameter(Mandatory = $true)]$Data
    )

    $localId = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($localId)) {
        return @{ success = $false; httpStatus = 400; errorCode = 'LOCAL_ID_REQUIRED'; error = 'localId is required.' }
    }

    $vchType = 0
    [void][int]::TryParse(
        [string](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0),
        [ref]$vchType
    )

    if ($vchType -ne 9) {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'OFFLINE_VOUCHER_TYPE_NOT_SUPPORTED'
            error = 'This first synchronization version supports new Sale vouchers only (vchType 9).'
        }
    }

    $payload = Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
    if ($null -eq $payload) {
        return @{ success = $false; httpStatus = 400; errorCode = 'PAYLOAD_REQUIRED'; error = 'Voucher payload is required.' }
    }

    $payloadVchType = 0
    [void][int]::TryParse([string]$payload.vchType, [ref]$payloadVchType)
    if ($payloadVchType -ne $vchType) {
        return @{ success = $false; httpStatus = 400; errorCode = 'VOUCHER_TYPE_MISMATCH'; error = 'payload.vchType must match vchType.' }
    }

    $series = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchSeries') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($series)) {
        $series = ([string]$payload.vchSeries).Trim()
    }

    if ([string]::IsNullOrWhiteSpace($series)) {
        return @{ success = $false; httpStatus = 400; errorCode = 'VOUCHER_SERIES_REQUIRED'; error = 'Voucher series is required.' }
    }

    $dateText = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('voucherDate') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($dateText)) {
        $dateText = ([string]$payload.date).Trim()
    }

    if (-not (Test-OfflineSyncDateText -Value $dateText)) {
        return @{ success = $false; httpStatus = 400; errorCode = 'INVALID_VOUCHER_DATE'; error = 'Voucher date is invalid.' }
    }

    $party = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('party') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($party)) {
        return @{ success = $false; httpStatus = 400; errorCode = 'PARTY_REQUIRED'; error = 'Sale Party is required.' }
    }

    $items = @()
    try { $items = @($payload.items) } catch {}
    if ($items.Count -eq 0) {
        return @{ success = $false; httpStatus = 400; errorCode = 'ITEMS_REQUIRED'; error = 'At least one Sale item is required.' }
    }

    return @{
        success = $true
        vchType = $vchType
        series = $series
        voucherDate = $dateText
    }
}

function Resolve-OfflineVoucherPostingNumber {
    param(
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$SeriesName,
        [Parameter(Mandatory = $true)][string]$VoucherDate
    )

    if (-not (Get-Command Get-EffectiveNumberingConfig -ErrorAction SilentlyContinue)) {
        return @{
            success = $false
            httpStatus = 500
            errorCode = 'NUMBERING_ENGINE_NOT_LOADED'
            error = 'Current BUSY/Web voucher numbering engine is not loaded.'
        }
    }

    # Local vouchers can contain dd-MM-yyyy (for example 16-09-2026),
    # while parts of the Web numbering engine parse dates using a culture
    # that may not accept that representation. Normalize only the date passed
    # to the numbering engine. The original voucher payload date is preserved.
    $numberingDate = ''

    try {
        $numberingDate = ConvertTo-OfflineSyncNumberingDate `
            -Value $VoucherDate
    }
    catch {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'INVALID_VOUCHER_DATE'
            error = $_.Exception.Message
        }
    }

    Write-Host (
        "  [OFFLINE-SYNC NUMBERING] type=9 series='{0}' voucherDate='{1}' numberingDate='{2}'" -f `
        $SeriesName,
        $VoucherDate,
        $numberingDate
    ) -ForegroundColor DarkCyan

    $config = Get-EffectiveNumberingConfig `
        -VchType 9 `
        -SeriesName $SeriesName `
        -VoucherDate $numberingDate `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if ($null -eq $config -or $config.success -eq $false) {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'NUMBERING_CONFIG_FAILED'
            error = if ($null -ne $config -and $config.error) {
                [string]$config.error
            }
            else {
                'Could not resolve the current voucher numbering configuration.'
            }
        }
    }

    $configData = Get-OfflineSyncPropertyValue `
        -Object $config `
        -Names @('data') `
        -DefaultValue $config

    $isAuto = ConvertTo-OfflineSyncBool (
        Get-OfflineSyncPropertyValue -Object $configData -Names @('is_auto', 'isAuto') -DefaultValue $false
    )

    if ($isAuto) {
        $nextNumber = ([string](
            Get-OfflineSyncPropertyValue `
                -Object $configData `
                -Names @('next_vch_no', 'nextVchNo') `
                -DefaultValue ''
        )).Trim()

        if ([string]::IsNullOrWhiteSpace($nextNumber)) {
            return @{
                success = $false
                httpStatus = 400
                errorCode = 'NEXT_VOUCHER_NUMBER_UNAVAILABLE'
                error = 'The series uses automatic numbering, but a current next voucher number could not be calculated.'
            }
        }

        return @{
            success = $true
            isAuto = $true
            vchNo = $nextNumber
            config = $configData
        }
    }

    # Manual-number series: preserve the number entered when the local voucher
    # was created. Create-Voucher remains responsible for its normal duplicate
    # checks against the current BUSY database.
    $requestedNumber = ([string](
        Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchNo') -DefaultValue ''
    )).Trim()

    if ([string]::IsNullOrWhiteSpace($requestedNumber)) {
        try { $requestedNumber = ([string]$Data.payload.vchNo).Trim() } catch {}
    }

    if ([string]::IsNullOrWhiteSpace($requestedNumber)) {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'MANUAL_VOUCHER_NUMBER_REQUIRED'
            error = 'This series uses manual numbering, but the local voucher has no voucher number.'
        }
    }

    return @{
        success = $true
        isAuto = $false
        vchNo = $requestedNumber
        config = $configData
    }
}

# C240: Resolve the exact BUSY21 native series code before treating an
# existing number as occupied. Another series may lawfully use the same number.
# Read the selected company's current Master1; do not maintain a series-name
# allowlist or use company-specific codes. If the mapping is not unique,
# fail closed before any new native SaveVchFromXML attempt.
function Resolve-OfflineSyncNativeSeriesCode {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][int]$VchType,
        [Parameter(Mandatory = $true)][string]$SeriesName
    )

    $wanted = $SeriesName.Trim()
    if ([string]::IsNullOrWhiteSpace($wanted)) {
        throw 'C240_NATIVE_SERIES_REQUIRED: The native voucher series is empty.'
    }
    $prefix = ('{0:D2}' -f $VchType)
    $prefixed = if ($wanted.StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase)) {
        $wanted
    } else {
        $prefix + $wanted
    }

    # Avoid provider-dependent string padding/equality on legacy Access/BDS
    # Master1.Name fields; compare the small voucher-series master set in .NET.
    $cmd = New-OfflineSyncDbCommand -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql 'SELECT [Code],[Name] FROM [Master1] WHERE [MasterType]=@Type' `
        -Parameters @{Type=21}
    $reader = $null
    $codes = New-Object 'System.Collections.Generic.List[int]'
    try {
        $reader = $cmd.ExecuteReader()
        while ($reader.Read()) {
            if ($reader.IsDBNull(0) -or $reader.IsDBNull(1)) {continue}
            $actualName = ([string]$reader.GetValue(1)).Trim()
            if ($actualName.Equals($wanted,[StringComparison]::OrdinalIgnoreCase) -or
                $actualName.Equals($prefixed,[StringComparison]::OrdinalIgnoreCase)) {
                $code = [int]$reader.GetValue(0)
                if ($code -gt 0 -and -not $codes.Contains($code)) {
                    [void]$codes.Add($code)
                }
            }
        }
    } finally {
        if ($null -ne $reader) {
            try {$reader.Close()} catch {}
            $reader.Dispose()
        }
        $cmd.Dispose()
    }
    if ($codes.Count -ne 1) {
        throw ('C240_NATIVE_SERIES_NOT_UNIQUE: Voucher type {0}, series ''{1}'' resolved to {2} native code(s). No native save is permitted until the series identity is clear.' -f $VchType,$wanted,$codes.Count)
    }
    return [int]$codes[0]
}

# C245: Native BUSY21 COM saves using its own connection. A fiscal DB
# connection opened BEFORE SaveVchFromXML is not proof that a subsequent
# Access/Jet or SQL SELECT observes the committed native write. Open a NEW
# current-fiscal context for POST-SAVE SELECTs only. Never retry COM.
# Preserve the ORIGINAL connection for the durable ledger and SQL app lock.
function Open-C245NativeReadbackContext {
    param(
        [Parameter(Mandatory=$true)]$OriginalContext,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
    if($null -eq $ctx -or $null -eq $ctx.connection){
        throw 'C245_POSTSAVE_READ_CONTEXT_UNAVAILABLE: Could not open a fresh native fiscal readback context.'
    }
    $actualDb=([string]$ctx.database).Trim()
    $expectedDb=([string]$OriginalContext.database).Trim()
    if([int]$ctx.dbType -ne [int]$OriginalContext.dbType -or
       -not $actualDb.Equals($expectedDb,[StringComparison]::OrdinalIgnoreCase)){
        try{$ctx.connection.Dispose()}catch{}
        throw ('C245_FISCAL_IDENTITY_CHANGED: Native readback provider or database differs. Expected '+
            $expectedDb+'; got '+$actualDb+'. No retry; manual review required.')
    }
    return $ctx
}

function Find-OfflinePostedVoucher {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][int]$VchType,
        [string]$VchNo = '',
        [string]$SeriesName = '',
        [int]$VchCode = 0
    )

    # Strongest identity: Create-Voucher returns the BUSY VchCode after a
    # successful create/approval-state normalization. Prefer it whenever we
    # have it because it avoids ambiguity across voucher series.
    if ($VchCode -gt 0) {
        return Invoke-OfflineSyncQuerySingle `
            -Connection $Connection `
            -IsSqlServer $IsSqlServer `
            -Sql @"
SELECT TOP 1
    [VchCode],
    [VchNo],
    [Date],
    [VchSeriesCode],
    [MasterCode1],
    [VchAmtBaseCur]
FROM [Tran1]
WHERE [VchCode] = @VchCode
  AND [VchType] = @VchType
"@ `
            -Parameters @{
                VchCode = $VchCode
                VchType = $VchType
            }
    }

    if ([string]::IsNullOrWhiteSpace($VchNo)) {
        return $null
    }

    $seriesFilter = ''
    $parameters = @{
        VchType = $VchType
        VchNo = $VchNo.Trim()
    }

    if (-not [string]::IsNullOrWhiteSpace($SeriesName)) {
        # C240: Always constrain this lookup to the ONE native series identity.
        # The Master1 name may be padded in Access/BDS, so resolve by .NET
        # comparison rather than a provider-dependent nested Name predicate.
        $nativeSeriesCode = Resolve-OfflineSyncNativeSeriesCode `
            -Connection $Connection -IsSqlServer $IsSqlServer `
            -VchType $VchType -SeriesName $SeriesName
        $seriesFilter = '  AND [VchSeriesCode] = @NativeSeriesCode'
        $parameters['NativeSeriesCode'] = $nativeSeriesCode
    }

    $sql = @"
SELECT TOP 1
    [VchCode],
    [VchNo],
    [Date],
    [VchSeriesCode],
    [MasterCode1],
    [VchAmtBaseCur]
FROM [Tran1]
WHERE [VchType] = @VchType
  AND LTRIM(RTRIM([VchNo])) = @VchNo
$seriesFilter
ORDER BY [VchCode] DESC
"@

    return Invoke-OfflineSyncQuerySingle `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql $sql `
        -Parameters $parameters
}

function Get-OfflineCreateResultInfo {
    param($Result)

    $success = ConvertTo-OfflineSyncBool (
        Get-OfflineSyncPropertyValue -Object $Result -Names @('success') -DefaultValue $false
    )

    $created = ConvertTo-OfflineSyncBool (
        Get-OfflineSyncPropertyValue -Object $Result -Names @('created') -DefaultValue $false
    )

    $data = Get-OfflineSyncPropertyValue -Object $Result -Names @('data') -DefaultValue $null

    $vchNo = ([string](
        Get-OfflineSyncPropertyValue `
            -Object $Result `
            -Names @('finalVchNo', 'vchNo', 'voucherNo') `
            -DefaultValue ''
    )).Trim()

    if ([string]::IsNullOrWhiteSpace($vchNo) -and $null -ne $data) {
        $vchNo = ([string](
            Get-OfflineSyncPropertyValue `
                -Object $data `
                -Names @('finalVchNo', 'vchNo', 'voucherNo') `
                -DefaultValue ''
        )).Trim()
    }

    $vchCode = 0
    $rawCode = Get-OfflineSyncPropertyValue `
        -Object $Result `
        -Names @('finalVchCode', 'vchCode', 'voucherCode') `
        -DefaultValue 0

    [void][int]::TryParse([string]$rawCode, [ref]$vchCode)

    if ($vchCode -le 0 -and $null -ne $data) {
        $rawCode = Get-OfflineSyncPropertyValue `
            -Object $data `
            -Names @('finalVchCode', 'vchCode', 'voucherCode') `
            -DefaultValue 0

        [void][int]::TryParse([string]$rawCode, [ref]$vchCode)
    }

    $message = ([string](
        Get-OfflineSyncPropertyValue -Object $Result -Names @('message') -DefaultValue ''
    )).Trim()

    # IMPORTANT:
    # "Sale created successfully" is a normal success message, NOT an error.
    # Only error/warning fields are considered an error condition here.
    $error = ([string](
        Get-OfflineSyncPropertyValue -Object $Result -Names @('error', 'warning') -DefaultValue ''
    )).Trim()

    return @{
        success = $success
        created = $created
        vchNo = $vchNo
        vchCode = $vchCode
        message = $message
        error = $error
    }
}


function Get-OfflineSyncMasterName {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [int]$Code = 0
    )

    if ($Code -le 0) {
        return ''
    }

    $row = Invoke-OfflineSyncQuerySingle `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql "SELECT TOP 1 [Name] FROM [Master1] WHERE [Code] = @Code" `
        -Parameters @{ Code = $Code }

    if ($null -eq $row) {
        return ''
    }

    return ([string]$row.Name).Trim()
}

function Normalize-OfflineSyncSeriesName {
    param(
        [string]$Value,
        [int]$VchType
    )

    $name = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($name)) {
        return ''
    }

    $prefix = ('{0:D2}' -f $VchType)
    if (
        $name.StartsWith(
            $prefix,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    ) {
        return $name.Substring($prefix.Length).Trim()
    }

    return $name
}


function Normalize-OfflineVoucherPostingPayload {
    param(
        [Parameter(Mandatory = $true)]$Payload
    )

    $copy = Copy-OfflineSyncObject -Object $Payload

    $normalizedItems = @()
    $itemIndex = 1

    try {
        foreach ($item in @($copy.items)) {
            if ($null -eq $item) { continue }

            $itemName = ''
            try { $itemName = ([string]$item.itemName).Trim() } catch {}
            if ([string]::IsNullOrWhiteSpace($itemName)) { continue }

            $item | Add-Member `
                -MemberType NoteProperty `
                -Name 'srNo' `
                -Value $itemIndex `
                -Force

            $normalizedItems += $item
            $itemIndex++
        }
    }
    catch {}

    $copy | Add-Member `
        -MemberType NoteProperty `
        -Name 'items' `
        -Value @($normalizedItems) `
        -Force

    $normalizedSundries = @()
    $sundryIndex = 1

    try {
        foreach ($sundry in @($copy.billSundries)) {
            if ($null -eq $sundry) { continue }

            $name = ''
            try { $name = ([string]$sundry.name).Trim() } catch {}
            if ([string]::IsNullOrWhiteSpace($name)) { continue }

            $sundry | Add-Member `
                -MemberType NoteProperty `
                -Name 'srNo' `
                -Value $sundryIndex `
                -Force

            $normalizedSundries += $sundry
            $sundryIndex++
        }
    }
    catch {}

    $copy | Add-Member `
        -MemberType NoteProperty `
        -Name 'billSundries' `
        -Value @($normalizedSundries) `
        -Force

    # BBA/reference rows should also be contiguous when present.
    $normalizedRefs = @()
    $refIndex = 1

    try {
        foreach ($ref in @($copy.refEntries)) {
            if ($null -eq $ref) { continue }

            $ref | Add-Member `
                -MemberType NoteProperty `
                -Name 'srNo' `
                -Value $refIndex `
                -Force

            $normalizedRefs += $ref
            $refIndex++
        }
    }
    catch {}

    if ($null -ne $copy.PSObject.Properties['refEntries']) {
        $copy | Add-Member `
            -MemberType NoteProperty `
            -Name 'refEntries' `
            -Value @($normalizedRefs) `
            -Force
    }

    return $copy
}

function Get-OfflineSyncDateKey {
    param($Value)

    if ($null -eq $Value -or $Value -eq [System.DBNull]::Value) {
        return ''
    }

    try {
        if ($Value -is [datetime]) {
            return ([datetime]$Value).ToString('yyyy-MM-dd')
        }
    }
    catch {}

    $raw = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return ''
    }

    try {
        return ConvertTo-OfflineSyncNumberingDate -Value $raw
    }
    catch {
        return ''
    }
}

function Get-OfflineSyncExpectedTotal {
    param($Payload)

    $total = 0.0

    try {
        foreach ($item in @($Payload.items)) {
            if ($null -eq $item) { continue }
            try { $total += [double]$item.amount } catch {}
        }
    }
    catch {}

    try {
        foreach ($bs in @($Payload.billSundries)) {
            if ($null -eq $bs) { continue }
            try { $total += [double]$bs.amount } catch {}
        }
    }
    catch {}

    return [Math]::Round([Math]::Abs($total), 2)
}

function Get-OfflineSyncItemSignature {
    param($Item)

    $name = ''
    $qty = 0.0

    try { $name = ([string]$Item.itemName).Trim().ToLowerInvariant() } catch {}
    try { $qty = [Math]::Round([double]$Item.qty, 4) } catch {}

    return ('{0}|{1}' -f $name, $qty.ToString('0.####', [System.Globalization.CultureInfo]::InvariantCulture))
}


# C64 - Native SQL Sale verification. This is read-only and only accepts the
# deliberately narrow, verified Discount bill sundry type. It never creates or
# modifies a BUSY voucher; no generic GIFT VOUCHER accounting assumptions.
function Get-OfflineC64SqlRows {
    param($Connection, [string]$Sql, [hashtable]$Parameters = @{})
    $command = New-OfflineSyncDbCommand -Connection $Connection -IsSqlServer $true -Sql $Sql -Parameters $Parameters
    $reader = $null
    try {
        $reader = $command.ExecuteReader()
        while ($reader.Read()) {
            $values = [ordered]@{}
            for ($i=0; $i -lt $reader.FieldCount; $i++) {
                $values[$reader.GetName($i)] = if ($reader.IsDBNull($i)) { $null } else { $reader.GetValue($i) }
            }
            [pscustomobject]$values
        }
    }
    finally {
        if ($null -ne $reader) { $reader.Close(); $reader.Dispose() }
        $command.Dispose()
    }
}

function Test-OfflineC64DiscountSaleIntegrity {
    param(
        $Connection, $Header, $ExpectedPayload, [string]$VoucherDate,
        [string]$ExpectedSeries
    )
    $reasons = New-Object System.Collections.ArrayList
    $code = [int]$Header.VchCode
    $number = ([string]$Header.VchNo).Trim()
    $party = Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.MasterCode1)
    $nativeSeries = Normalize-OfflineSyncSeriesName -Value (
        Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.VchSeriesCode)
    ) -VchType 9
    $expectedSeriesNormalized = Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    $expectedParty = ([string]$ExpectedPayload.party).Trim()
    $partyOK = ($expectedParty.Length -gt 0 -and $party.Equals($expectedParty,[System.StringComparison]::OrdinalIgnoreCase))
    $dateOK = ((Get-OfflineSyncDateKey -Value $Header.Date) -eq (Get-OfflineSyncDateKey -Value $VoucherDate))
    $seriesOK = ($expectedSeriesNormalized.Length -gt 0 -and $nativeSeries.Equals($expectedSeriesNormalized,[System.StringComparison]::OrdinalIgnoreCase))
    if (-not $partyOK) { [void]$reasons.Add('Party mismatch.') }
    if (-not $dateOK) { [void]$reasons.Add('Voucher date mismatch.') }
    if (-not $seriesOK) { [void]$reasons.Add('Voucher series mismatch.') }

    $expectedItems = @($ExpectedPayload.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
    $expectedBS = @($ExpectedPayload.billSundries | Where-Object { $null -ne $_ -and [decimal]$_.amount -ne 0 })
    $detail = @(Get-OfflineC64SqlRows -Connection $Connection -Sql @"
SELECT T.[RecType],T.[SrNo],T.[MasterCode1],T.[Value1],T.[Value2],T.[Value3],T.[D2],T.[D5],
       M.[Name] AS [MasterName]
FROM [Tran2] T
LEFT JOIN [Master1] M ON M.[Code] = T.[MasterCode1]
WHERE T.[VchType] = 9 AND T.[VchCode] = @Code AND T.[RecType] IN (1,2,3)
ORDER BY T.[RecType],T.[SrNo]
"@ -Parameters @{Code=$code})
    $items = @($detail | Where-Object { [int]$_.RecType -eq 2 })
    $sundries = @($detail | Where-Object { [int]$_.RecType -eq 3 })
    $ledgerRows = @($detail | Where-Object { [int]$_.RecType -eq 1 })
    $itemsOK = ($expectedItems.Count -gt 0 -and $items.Count -eq $expectedItems.Count)
    $sundriesOK = ($expectedBS.Count -gt 0 -and $sundries.Count -eq $expectedBS.Count)
    $gross = [decimal]0
    $discounts = [decimal]0
    $usedItemSrs = @{}
    $usedSundrySrs = @{}
    foreach ($item in $expectedItems) {
        $matched = @($items | Where-Object { [int]$_.SrNo -eq [int]$item.srNo })
        if ($matched.Count -ne 1 -or $usedItemSrs.ContainsKey([string]$item.srNo)) { $itemsOK=$false; continue }
        $usedItemSrs[[string]$item.srNo] = $true
        $native = $matched[0]
        $codeExpected=0
        try { $codeExpected=[int]$item.itemCode } catch {}
        $expectedName=([string]$item.itemName).Trim()
        $nameOK = ($expectedName.Length -gt 0 -and ([string]$native.MasterName).Trim().Equals($expectedName,[System.StringComparison]::OrdinalIgnoreCase))
        $codeOK=($codeExpected -gt 0 -and [int]$native.MasterCode1 -eq $codeExpected)
        $qOK=([math]::Abs([math]::Abs([decimal]$native.Value1)-[decimal]$item.qty) -le [decimal]0.0001)
        # This targeted native validator only accepts main-unit Sales with
        # unity conversions. Alternate/mixed units stay in manual review.
        $conversionOK=$false
        try {
            $conversionOK=([decimal]$item.conFactor -eq 1 -and
                [decimal]$item.altQtyConFactor -eq 1 -and
                [math]::Abs([math]::Abs([decimal]$native.Value2)-[decimal]$item.altQty) -le [decimal]0.0001)
        } catch {}
        $rateOK=([math]::Abs([decimal]$native.D2-[decimal]$item.price) -le [decimal]0.02)
        $amountOK=([math]::Abs([decimal]$native.D5-[decimal]$item.amount) -le [decimal]0.02)
        if (-not ($nameOK -and $codeOK -and $qOK -and $conversionOK -and $rateOK -and $amountOK)) { $itemsOK=$false }
        $gross += [decimal]$item.amount
    }
    foreach ($bs in $expectedBS) {
        $name=([string]$bs.name).Trim()
        # Explicitly refuse arbitrary/additive bill sundries and alternate sign treatments.
        if (-not $name.Equals('Discount',[System.StringComparison]::OrdinalIgnoreCase)) { $sundriesOK=$false; continue }
        $matched = @($sundries | Where-Object { [int]$_.SrNo -eq [int]$bs.srNo })
        if ($matched.Count -ne 1 -or $usedSundrySrs.ContainsKey([string]$bs.srNo)) { $sundriesOK=$false; continue }
        $usedSundrySrs[[string]$bs.srNo] = $true
        $native = $matched[0]
        $nameOK = ([string]$native.MasterName).Trim().Equals('Discount',[System.StringComparison]::OrdinalIgnoreCase)
        $amtOK = ([math]::Abs([math]::Abs([decimal]$native.Value3)-[math]::Abs([decimal]$bs.amount)) -le [decimal]0.02)
        if (-not ($nameOK -and $amtOK)) { $sundriesOK=$false }
        $discounts += [math]::Abs([decimal]$bs.amount)
    }
    $expectedNet = [math]::Round($gross - $discounts,2,[System.MidpointRounding]::AwayFromZero)
    $nativeNet = [math]::Round([math]::Abs([decimal]$Header.VchAmtBaseCur),2)
    $amountOK = ($expectedNet -gt 0 -and [math]::Abs($nativeNet-$expectedNet) -le [decimal]0.02)
    # The native voucher must have balanced account postings and a party posting.
    $nativeLedgerSum = [decimal]0
    $partyPost = $false
    foreach ($row in $ledgerRows) {
        $nativeLedgerSum += [decimal]$row.Value1
        if ([int]$row.MasterCode1 -eq [int]$Header.MasterCode1 -and
            [math]::Abs([math]::Abs([decimal]$row.Value1)-$nativeNet) -le [decimal]0.02) { $partyPost = $true }
    }
    $ledgerOK = ($ledgerRows.Count -ge 2 -and $partyPost -and [math]::Abs($nativeLedgerSum) -le [decimal]0.02)
    if (-not $itemsOK) { [void]$reasons.Add('Native item identity, quantity, rate or gross amount does not match the local payload.') }
    if (-not $sundriesOK) { [void]$reasons.Add('Native Discount bill sundry name/amount differs, or unsupported sundries exist.') }
    if (-not $amountOK) { [void]$reasons.Add('Native header net amount does not equal gross minus Discount.') }
    if (-not $ledgerOK) { [void]$reasons.Add('Native account postings are not confirmed balanced.') }
    return @{
        success=$true; complete=($reasons.Count -eq 0); vchCode=$code; vchNo=$number
        actualParty=$party; actualSeries=$nativeSeries; voucherDate=(Get-OfflineSyncDateKey -Value $Header.Date)
        expectedItemCount=$expectedItems.Count; actualItemCount=$items.Count
        expectedSundryCount=$expectedBS.Count; actualSundryCount=$sundries.Count
        itemsMatch=$itemsOK; headerAmountMatches=$amountOK; detailAmountMatches=$sundriesOK
        expectedTotal=[double]$expectedNet; headerAmount=[double]$nativeNet; detailTotal=[double]$nativeNet
        detailReadable=$true; headerFound=$true; verifiedBy='C64_NATIVE_TRAN2_READONLY'
        reasons=@($reasons.ToArray())
    }
}

# C74 native gift test-company verifier. Read-only and strict: no partial credit.
# Expected posting proven by native Sale 14259 / Tran2 + Tran3 (23 Nov 2026).
function Test-OfflineC74GiftSaleIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,[string]$ExpectedSeries)
    $reasons=New-Object System.Collections.ArrayList
    $code=[int]$Header.VchCode
    $no=([string]$Header.VchNo).Trim()
    $party=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.MasterCode1)
    $series=Normalize-OfflineSyncSeriesName -Value (
        Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.VchSeriesCode)
    ) -VchType 9
    $expectedSeriesName=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    if (-not $party.Equals((([string]$ExpectedPayload.party).Trim()),[System.StringComparison]::OrdinalIgnoreCase)) {
        [void]$reasons.Add('Party mismatch.')
    }
    if ($series -ine $expectedSeriesName -or $expectedSeriesName.Length -eq 0) {
        [void]$reasons.Add('Series mismatch.')
    }
    if ((Get-OfflineSyncDateKey -Value $Header.Date) -ne (Get-OfflineSyncDateKey -Value $VoucherDate)) {
        [void]$reasons.Add('Voucher date mismatch.')
    }
    $bs=@($ExpectedPayload.billSundries | Where-Object { $null -ne $_ -and [math]::Abs([decimal]$_.amount) -gt [decimal]0.005 })
    $expectedItems=@($ExpectedPayload.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
    [decimal]$gross=0; [decimal]$gift=0
    if ($bs.Count -ne 1 -or ([string]$bs[0].name).Trim() -ine 'GIFT VOUCHER') {
        [void]$reasons.Add('Not exactly one GIFT VOUCHER Bill Sundry.')
    } else { $gift=[math]::Abs([decimal]$bs[0].amount) }
    $detail=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT T.RecType,T.SrNo,T.MasterCode1,T.Value1,T.Value2,T.Value3,T.D2,T.D5,M.Name AS MasterName
FROM Tran2 T LEFT JOIN Master1 M ON M.Code=T.MasterCode1
WHERE T.VchType=9 AND T.VchCode=@Code AND T.RecType IN (1,2,3)
ORDER BY T.RecType,T.SrNo
'@ -Parameters @{Code=$code})
    $nativeItems=@($detail | Where-Object { [int]$_.RecType -eq 2 })
    $nativeSundries=@($detail | Where-Object { [int]$_.RecType -eq 3 })
    $ledgers=@($detail | Where-Object { [int]$_.RecType -eq 1 })
    $itemsOK=($expectedItems.Count -gt 0 -and $expectedItems.Count -eq $nativeItems.Count)
    $seen=@{}
    $expectedSalesAcc=''
    foreach($item in $expectedItems){
        $matches=@($nativeItems | Where-Object { [int]$_.SrNo -eq [int]$item.srNo })
        $match=$null; if ($matches.Count -eq 1){$match=$matches[0]}
        $expectedCode=0;try{$expectedCode=[int]$item.itemCode}catch{}
        $expectAlt=[decimal]$item.altQty
        if ($expectAlt -le 0 -and ([string]$item.unit).Trim() -eq ([string]$item.altUnit).Trim()) { $expectAlt=[decimal]$item.qty }
        $cf=0; $af=0; try{$cf=[decimal]$item.conFactor}catch{}; try{$af=[decimal]$item.altQtyConFactor}catch{}
        if ($null -eq $match -or $seen.ContainsKey([string]$item.srNo) -or $expectedCode -le 0 -or
            $cf -notin @(0,1) -or $af -notin @(0,1) -or
            [int]$match.MasterCode1 -ne $expectedCode -or
            -not ([string]$match.MasterName).Trim().Equals(([string]$item.itemName).Trim(),[System.StringComparison]::OrdinalIgnoreCase) -or
            [math]::Abs([math]::Abs([decimal]$match.Value1)-[decimal]$item.qty) -gt [decimal]0.0001 -or
            [math]::Abs([math]::Abs([decimal]$match.Value2)-$expectAlt) -gt [decimal]0.0001 -or
            [math]::Abs([decimal]$match.D2-[decimal]$item.price) -gt [decimal]0.02 -or
            [math]::Abs([decimal]$match.D5-[decimal]$item.amount) -gt [decimal]0.02 -or
            [math]::Abs([decimal]$match.Value3+[decimal]$item.amount) -gt [decimal]0.02) {
            $itemsOK=$false
        }
        $seen[[string]$item.srNo]=$true
        $gross += [decimal]$item.amount
        $salesName=([string]$item.salesAccount).Trim()
        if ($salesName.Length -eq 0) {$salesName='Sales'}
        if ($expectedSalesAcc.Length -eq 0){$expectedSalesAcc=$salesName}
        elseif ($expectedSalesAcc -ine $salesName){$itemsOK=$false}
    }
    $gross=[math]::Round($gross,2,[System.MidpointRounding]::AwayFromZero)
    $gift=[math]::Round($gift,2,[System.MidpointRounding]::AwayFromZero)
    $net=$gross-$gift
    if (-not $itemsOK) { [void]$reasons.Add('Native items/units/qty/rate/gross do not match local payload.') }
    if ($nativeSundries.Count -ne 1 -or $bs.Count -ne 1) {
        [void]$reasons.Add('Native Bill Sundry row count mismatch.')
    } elseif ([int]$nativeSundries[0].MasterCode1 -ne 2931 -or
        [int]$nativeSundries[0].SrNo -ne [int]$bs[0].srNo -or
        [math]::Abs([decimal]$nativeSundries[0].Value3-$gift) -gt [decimal]0.02 -or
        [math]::Abs([decimal]$nativeSundries[0].Value1) -gt [decimal]0.02 -or
        [math]::Abs([decimal]$nativeSundries[0].Value2) -gt [decimal]0.02) {
        [void]$reasons.Add('Native GIFT VOUCHER master, sign or amount mismatch.')
    }
    $nativeNet=[math]::Abs([decimal]$Header.VchAmtBaseCur)
    if ($net -le 0 -or [math]::Abs($nativeNet-$net) -gt [decimal]0.02) {
        [void]$reasons.Add('Native header net does not equal gross minus gift.')
    }
    # Three exact signed native ledger entries, no accidental extra accounts.
    $partyRows=@($ledgers | Where-Object { [int]$_.MasterCode1 -eq [int]$Header.MasterCode1 })
    $giftRows=@($ledgers | Where-Object { [int]$_.MasterCode1 -eq 2930 })
    $salesRows=@($ledgers | Where-Object { [int]$_.MasterCode1 -ne 2930 -and [int]$_.MasterCode1 -ne [int]$Header.MasterCode1 })
    $ledgerOK=($ledgers.Count -eq 3 -and $partyRows.Count -eq 1 -and $giftRows.Count -eq 1 -and $salesRows.Count -eq 1)
    if ($ledgerOK) {
        $ledgerOK=([math]::Abs([decimal]$partyRows[0].Value1+$gross) -le [decimal]0.02 -and
            [math]::Abs([decimal]$giftRows[0].Value1-$gift) -le [decimal]0.02 -and
            [math]::Abs([decimal]$salesRows[0].Value1-$net) -le [decimal]0.02 -and
            [math]::Abs(([decimal]$partyRows[0].Value1+[decimal]$giftRows[0].Value1+[decimal]$salesRows[0].Value1)) -le [decimal]0.02 -and
            ([string]$salesRows[0].MasterName).Trim().Equals($expectedSalesAcc,[System.StringComparison]::OrdinalIgnoreCase))
    }
    if (-not $ledgerOK) { [void]$reasons.Add('Native party/gross, Sales/net or GIFT expense postings do not match.') }
    $refRows=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT RecType,MasterCode1,Method,TranType,RefCode,[No] AS RefNo,Value1,Status
FROM Tran3 WHERE VchType=9 AND VchCode=@Code
'@ -Parameters @{Code=$code})
    $refOK=($refRows.Count -eq 1)
    if ($refOK) {
        $ref=$refRows[0]
        $refOK=([int]$ref.RecType -eq 1 -and [int]$ref.MasterCode1 -eq [int]$Header.MasterCode1 -and
            [int]$ref.Method -eq 1 -and [int]$ref.TranType -eq 0 -and
            [int]$ref.RefCode -gt 0 -and [int]$ref.Status -eq 2 -and
            ([string]$ref.RefNo).Trim().Equals($no,[System.StringComparison]::OrdinalIgnoreCase) -and
            [math]::Abs([decimal]$ref.Value1+$gross) -le [decimal]0.02)
    }
    if (-not $refOK) { [void]$reasons.Add('Native gross customer New Reference (Tran3) mismatch.') }
    return @{
        success=$true; complete=($reasons.Count -eq 0); vchCode=$code; vchNo=$no
        actualParty=$party; actualSeries=$series; voucherDate=(Get-OfflineSyncDateKey -Value $Header.Date)
        expectedItemCount=$expectedItems.Count;actualItemCount=$nativeItems.Count
        expectedSundryCount=$bs.Count;actualSundryCount=$nativeSundries.Count
        itemsMatch=$itemsOK;headerAmountMatches=([math]::Abs($nativeNet-$net) -le [decimal]0.02)
        detailAmountMatches=($nativeSundries.Count -eq 1);expectedTotal=[double]$net
        headerAmount=[double]$nativeNet;detailTotal=[double]$nativeNet
        detailReadable=$true;headerFound=$true;verifiedBy='C74_NATIVE_TRAN2_TRAN3_READONLY'
        reasons=@($reasons.ToArray())
    }
}

function Test-OfflineC64ScopedNativeUniqueness {
    param($Connection, $Header, [string]$LocalId, [string]$InstanceId, [string]$CompanyCode,[bool]$IsSqlServer=$true)
    $sameVoucherCount=Invoke-OfflineSyncQuerySingle -Connection $Connection -IsSqlServer $IsSqlServer -Sql @"
SELECT COUNT(*) AS [Total] FROM [Tran1]
WHERE [VchType]=9 AND [VchSeriesCode]=@Series AND LTRIM(RTRIM([VchNo]))=@No
"@ -Parameters @{Series=[int]$Header.VchSeriesCode; No=([string]$Header.VchNo).Trim()}
    if ([int]$sameVoucherCount.Total -ne 1) { return $false }
    $claims=Invoke-OfflineSyncQuerySingle -Connection $Connection -IsSqlServer $IsSqlServer -Sql @"
SELECT COUNT(*) AS [Total] FROM [BusyCloudOfflineVoucherSync]
WHERE [InstanceId]=@Instance AND [CompanyCode]=@Company AND [LocalId]<>@Local
  AND [Status]='SYNCED' AND [FinalVchCode]=@Code
"@ -Parameters @{Instance=$InstanceId;Company=$CompanyCode;Local=$LocalId;Code=[int]$Header.VchCode}
    return ([int]$claims.Total -eq 0)
}

# C246: An existing REVIEW_REQUIRED Sale can be positively reconciled only
# when no OTHER unresolved/current LOCAL claim points at the same native
# series+number. This is read-only, company scoped and provider neutral.
# Checking both requested and posting numbers deliberately errs on the side
# of manual review rather than assigning one BUSY voucher to two local IDs.
function Test-OfflineC246UnambiguousLocalClaim {
    param($Connection,[bool]$IsSqlServer,[string]$InstanceId,
        [string]$CompanyCode,[string]$LocalId,$Header)
    $code=[int]$Header.VchCode
    if($code -le 0 -or [string]::IsNullOrWhiteSpace([string]$LocalId)){return $false}
    $seriesName=Get-OfflineSyncMasterName -Connection $Connection `
        -IsSqlServer $IsSqlServer -Code ([int]$Header.VchSeriesCode)
    $nativeSeries=Normalize-OfflineSyncSeriesName -Value $seriesName -VchType 9
    $nativeNo=([string]$Header.VchNo).Trim()
    if([string]::IsNullOrWhiteSpace($nativeSeries) -or
       [string]::IsNullOrWhiteSpace($nativeNo)){return $false}
    $otherClaims=@(Get-C192NativeReadRows -Connection $Connection `
        -IsSqlServer $IsSqlServer -Sql @'
SELECT [LocalId],[VchSeries],[RequestedVchNo],[PostingVchNo],[FinalVchNo],
       [FinalVchCode],[Status]
FROM [BusyCloudOfflineVoucherSync]
WHERE [InstanceId]=@Instance AND [CompanyCode]=@Company AND [VchType]=9
  AND [LocalId]<>@Local
  AND [Status] IN ('SYNCED','REVIEW_REQUIRED','PROCESSING')
'@ -Parameters @{Instance=$InstanceId;Company=$CompanyCode;Local=$LocalId})
    foreach($claim in $otherClaims){
        if($null -ne $claim.FinalVchCode -and
           [string]$claim.FinalVchCode -ne '' -and
           [int]$claim.FinalVchCode -eq $code){return $false}
        $otherSeries=Normalize-OfflineSyncSeriesName -Value `
            ([string]$claim.VchSeries).Trim() -VchType 9
        if($otherSeries -ine $nativeSeries){continue}
        foreach($candidateNo in @($claim.PostingVchNo,$claim.RequestedVchNo,
                                  $claim.FinalVchNo)){
            if(-not [string]::IsNullOrWhiteSpace([string]$candidateNo) -and
               ([string]$candidateNo).Trim() -ceq $nativeNo){return $false}
        }
    }
    return $true
}

function Set-OfflineC64ReconciledWithLedgerLock {
    param($Connection, [string]$LocalId, [string]$InstanceId, [string]$CompanyCode, [int]$VchCode, [string]$VchNo)
    # Serializes claims within the existing ledger table, no schema changes.
    $tx=$Connection.BeginTransaction([System.Data.IsolationLevel]::Serializable)
    try {
        $check=New-OfflineSyncDbCommand -Connection $Connection -IsSqlServer $true -Sql @"
SELECT COUNT(*) AS [Total] FROM [BusyCloudOfflineVoucherSync] WITH (TABLOCKX, HOLDLOCK)
WHERE [InstanceId]=@Instance AND [CompanyCode]=@Company AND [LocalId]<>@Local
  AND [Status]='SYNCED' AND [FinalVchCode]=@Code
"@ -Parameters @{Instance=$InstanceId;Company=$CompanyCode;Local=$LocalId;Code=$VchCode}
        $check.Transaction=$tx
        try { $claimedCount=[int]$check.ExecuteScalar() } finally { $check.Dispose() }
        if ($claimedCount -ne 0) { $tx.Rollback(); return $false }
        $update=New-OfflineSyncDbCommand -Connection $Connection -IsSqlServer $true -Sql @"
UPDATE [BusyCloudOfflineVoucherSync]
SET [Status]='SYNCED',[Phase]='COMPLETED',[FinalVchNo]=@No,[FinalVchCode]=@Code,
    [ErrorMessage]=@Message,[CanRetry]=0,[ProcessingToken]=NULL,
    [UpdatedAt]=@UpdatedAt,[SyncedAt]=@UpdatedAt
WHERE [InstanceId]=@Instance AND [CompanyCode]=@Company AND [LocalId]=@Local
  AND [Status]='REVIEW_REQUIRED' AND [VchType]=9
"@ -Parameters @{Instance=$InstanceId;Company=$CompanyCode;Local=$LocalId;Code=$VchCode;No=$VchNo;Message='C64 native SQL item, Discount and accounting reconciliation confirmed.';UpdatedAt=(Get-Date)}
        $update.Transaction=$tx
        try { $affected=[int]$update.ExecuteNonQuery() } finally { $update.Dispose() }
        if ($affected -ne 1) { $tx.Rollback(); return $false }
        $tx.Commit()
        return $true
    }
    catch { try { $tx.Rollback() } catch {}; throw }
    finally { $tx.Dispose() }
}

# C86 read-only SQL native verifier. The pilot NEVER uses generic integrity approval.
function Test-OfflineC86LcServiceSaleIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,[string]$ExpectedSeries)

    # C122 candidate: make the READBACK verifier payload-driven while keeping
    # the existing C86 pre-save pilot restrictions unchanged elsewhere.
    # This function still performs READ-ONLY SQL against native BUSY tables.
    $reasons=New-Object System.Collections.ArrayList
    $code=[int]$Header.VchCode
    $no=([string]$Header.VchNo).Trim()

    $expectedPartyName=([string]$ExpectedPayload.party).Trim()
    $actualParty=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.MasterCode1)
    if ([string]::IsNullOrWhiteSpace($expectedPartyName) -or
        [string]::IsNullOrWhiteSpace($actualParty) -or
        $actualParty -ine $expectedPartyName) {
        [void]$reasons.Add('Native customer does not match the expected payload customer.')
    }
    $expectedPartyCode=[int]$Header.MasterCode1

    $series=Normalize-OfflineSyncSeriesName -Value (
        Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.VchSeriesCode)
    ) -VchType 9
    $expectedSeriesName=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    if ([string]::IsNullOrWhiteSpace($expectedSeriesName) -or
        $series -ine $expectedSeriesName -or $series -ine 'TAX_OTHERS') {
        [void]$reasons.Add('Native voucher series mismatch.')
    }
    if ((Get-OfflineSyncDateKey -Value $Header.Date) -ne (Get-OfflineSyncDateKey -Value $VoucherDate)) {
        [void]$reasons.Add('Native voucher date mismatch.')
    }
    if (([string]$ExpectedPayload.saleType).Trim() -ine 'Services') {
        [void]$reasons.Add('Payload sale type is not Services.')
    }

    $bs=@($ExpectedPayload.billSundries | Where-Object { $null -ne $_ })
    $expectedItems=@($ExpectedPayload.items | Where-Object {
        $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)
    })
    if ($bs.Count -ne 1 -or ([string]$bs[0].name).Trim() -ine 'LC Chargers') {
        [void]$reasons.Add('Payload does not contain exactly one LC Chargers sundry.')
    }
    if ($expectedItems.Count -lt 1) {
        [void]$reasons.Add('Payload contains no valid Sale item rows.')
    }

    foreach($expected in $expectedItems) {
        $suppliedIncome=([string]$expected.salesAccount).Trim()
        if ($suppliedIncome.Length -gt 0 -and
            $suppliedIncome -ine 'Sales' -and
            $suppliedIncome -ine 'Service Charges Receipts') {
            [void]$reasons.Add('Payload has an unexpected income-account field.')
        }
    }

    [decimal]$gross=0
    foreach($expected in $expectedItems) {
        $gross += [decimal]$expected.amount
    }
    $gross=[decimal]::Round($gross,2,[System.MidpointRounding]::AwayFromZero)

    [decimal]$charge=0
    if ($bs.Count -eq 1) {
        $charge=[decimal]::Round([decimal]$bs[0].amount,2,[System.MidpointRounding]::AwayFromZero)
    }
    $net=$gross+$charge
    if ($gross -le 0 -or $charge -le 0) {
        [void]$reasons.Add('Expected gross/LC amounts are invalid.')
    }

    $detail=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT T.RecType,T.SrNo,T.MasterCode1,T.Value1,T.Value2,T.Value3,T.D2,T.D5,M.Name AS MasterName
FROM dbo.Tran2 T LEFT JOIN dbo.Master1 M ON M.Code=T.MasterCode1
WHERE T.VchType=9 AND T.VchCode=@Code AND T.RecType IN (1,2,3)
ORDER BY T.RecType,T.SrNo
'@ -Parameters @{Code=$code})

    $items=@($detail | Where-Object { [int]$_.RecType -eq 2 })
    $sundries=@($detail | Where-Object { [int]$_.RecType -eq 3 })
    $ledgers=@($detail | Where-Object { [int]$_.RecType -eq 1 })

    $itemsOK=($items.Count -eq $expectedItems.Count -and $expectedItems.Count -gt 0)
    if ($itemsOK) {
        foreach($expected in $expectedItems) {
            $expectedSr=[int]$expected.srNo
            $nativeRows=@($items | Where-Object { [int]$_.SrNo -eq $expectedSr })
            if ($nativeRows.Count -ne 1) { $itemsOK=$false; break }

            $native=$nativeRows[0]
            $expectedItemCode=[int]$expected.itemCode
            $expectedItemName=([string]$expected.itemName).Trim()
            [decimal]$expectedQty=[decimal]$expected.qty
            [decimal]$expectedAlt=[decimal]$expected.altQty
            if ($expectedAlt -le 0 -and ([string]$expected.unit).Trim() -eq ([string]$expected.altUnit).Trim()) {
                $expectedAlt=$expectedQty
            }
            [decimal]$expectedRate=[decimal]$expected.price
            [decimal]$expectedGross=[decimal]::Round([decimal]$expected.amount,2,[System.MidpointRounding]::AwayFromZero)

            $rowOK=($expectedItemCode -gt 0 -and
                [int]$native.MasterCode1 -eq $expectedItemCode -and
                ([string]$native.MasterName).Trim() -ieq $expectedItemName -and
                [math]::Abs([decimal]$native.Value1+$expectedQty) -le [decimal]0.0001 -and
                [math]::Abs([decimal]$native.Value2+$expectedAlt) -le [decimal]0.0001 -and
                [math]::Abs([decimal]$native.D2-$expectedRate) -le [decimal]0.02 -and
                [math]::Abs([decimal]$native.D5-$expectedGross) -le [decimal]0.02 -and
                [math]::Abs([decimal]$native.Value3+$expectedGross) -le [decimal]0.02)
            if (-not $rowOK) { $itemsOK=$false; break }
        }
    }
    if (-not $itemsOK) {
        [void]$reasons.Add('Native item identity, quantity, rate, gross or item-net parity mismatch.')
    }

    $sundriesOK=($sundries.Count -eq 1 -and $bs.Count -eq 1)
    if ($sundriesOK) {
        $native=$sundries[0]
        $sundriesOK=([int]$native.SrNo -eq 1 -and [int]$native.MasterCode1 -eq 1630 -and
            [math]::Abs([decimal]$native.Value1) -le [decimal]0.02 -and
            [math]::Abs([decimal]$native.Value2) -le [decimal]0.02 -and
            [math]::Abs([decimal]$native.Value3-$charge) -le [decimal]0.02)
    }
    if (-not $sundriesOK) { [void]$reasons.Add('Native LC Chargers (1630) row mismatch.') }

    $headerOK=($net -gt 0 -and
        [math]::Abs([decimal]$Header.VchAmtBaseCur-$net) -le [decimal]0.02)
    if (-not $headerOK) { [void]$reasons.Add('Header does not equal item gross plus LC Chargers.') }

    # Current verified C86 accounting still requires Service Charges Receipts (1088).
    # C122 deliberately does NOT generalize that accounting decision.
    $ledgerOK=($ledgers.Count -eq 2 -and $expectedPartyCode -gt 0)
    if ($ledgerOK) {
        $partyRows=@($ledgers | Where-Object { [int]$_.MasterCode1 -eq $expectedPartyCode })
        $incomeRows=@($ledgers | Where-Object { [int]$_.MasterCode1 -eq 1088 })
        $ledgerOK=($partyRows.Count -eq 1 -and $incomeRows.Count -eq 1)
        if ($ledgerOK) {
            $ledgerOK=([math]::Abs([decimal]$partyRows[0].Value1+$net) -le [decimal]0.02 -and
                [math]::Abs([decimal]$incomeRows[0].Value1-$net) -le [decimal]0.02)
        }
    }
    if (-not $ledgerOK) {
        [void]$reasons.Add('Customer -total and Service Charges Receipts +total ledger parity mismatch.')
    }

    $refs=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT RecType,MasterCode1,Method,TranType,RefCode,[No] AS RefNo,Value1,Status,[Date],DueDate
FROM dbo.Tran3 WHERE VchType=9 AND VchCode=@Code
'@ -Parameters @{Code=$code})

    $refOK=($refs.Count -eq 1 -and $expectedPartyCode -gt 0)
    if ($refOK) {
        $r=$refs[0]
        $refOK=([int]$r.RecType -eq 1 -and [int]$r.MasterCode1 -eq $expectedPartyCode -and
            [int]$r.Method -eq 1 -and [int]$r.TranType -eq 0 -and
            [int]$r.RefCode -gt 0 -and [int]$r.Status -eq 2 -and
            ([string]$r.RefNo).Trim() -ieq $no -and
            (Get-OfflineSyncDateKey -Value $r.Date) -eq (Get-OfflineSyncDateKey -Value $VoucherDate) -and
            (Get-OfflineSyncDateKey -Value $r.DueDate) -eq (Get-OfflineSyncDateKey -Value $VoucherDate) -and
            [math]::Abs([decimal]$r.Value1+$net) -le [decimal]0.02)
    }
    if (-not $refOK) { [void]$reasons.Add('Native customer New Reference amount/identity mismatch.') }

    return @{
        success=$true;complete=($reasons.Count -eq 0);vchCode=$code;vchNo=$no
        actualParty=$actualParty;actualSeries=$series;voucherDate=(Get-OfflineSyncDateKey -Value $Header.Date)
        expectedItemCount=$expectedItems.Count;actualItemCount=$items.Count
        expectedSundryCount=$bs.Count;actualSundryCount=$sundries.Count
        itemsMatch=$itemsOK;headerAmountMatches=$headerOK;detailAmountMatches=$sundriesOK
        expectedTotal=[double]$net;headerAmount=[double]$Header.VchAmtBaseCur
        detailTotal=[double]$net;detailReadable=$true;headerFound=$true
        verifiedBy='C122_LC_SERVICES_DYNAMIC_NATIVE_TRAN2_TRAN3_READONLY'
        reasons=@($reasons)
    }
}


# C143 exact three-sundry native SQL verification. Any mismatch -> manual review.
#requires -Version 5.1
# C152: A reusable PURE readback comparator for the C151 additive planner.
# This file does not connect to SQL/COM, install a module, save vouchers, or
# make any plan write-authorized. A caller must gather native rows independently.
# All comparisons are scoped to flat additive Services Sales with an approved
# consolidated Service Charges Receipts profile; no tax, discounts, settlements.

function ConvertTo-C152ReadbackDecimal {
    param($Value, [string]$Field)
    if ($null -eq $Value) { throw ('C152 missing native amount: ' + $Field) }
    $raw = [string]$Value
    if ($raw -cnotmatch '\A-?(?:0|[1-9][0-9]*)(?:\.[0-9]{1,4})?\z') {
        throw ('C152 noncanonical native amount: ' + $Field)
    }
    return [decimal]::Parse($raw, [System.Globalization.NumberStyles]::AllowLeadingSign -bor [System.Globalization.NumberStyles]::AllowDecimalPoint, [System.Globalization.CultureInfo]::InvariantCulture)
}

function Test-C152NativeAdditiveSaleSnapshot {
    param($Plan, $Native, [string]$ExpectedVoucherNo, [string]$ExpectedDate, [string]$ExpectedSeries = 'TAX_OTHERS')

    # This function is a comparator, not a source of write permission.
    if ($null -eq $Plan -or [string]$Plan.Profile -cne 'C151_FLAT_ADDITIVE_CONSOLIDATED_PREVIEW' -or
        [bool]$Plan.NativeWriteAuthorized -or $null -eq $Native) {
        throw 'C152 expects an unapproved C151 preview plan and a native snapshot.'
    }
    if ([string]::IsNullOrWhiteSpace($ExpectedVoucherNo) -or [string]::IsNullOrWhiteSpace($ExpectedDate)) {
        throw 'C152 exact voucher identity required.'
    }
    $issues = New-Object System.Collections.ArrayList
    $headers = @($Native.Headers | Where-Object { $null -ne $_ })
    if ($headers.Count -ne 1) {
        [void]$issues.Add('Expected exactly one native Sales header.')
    } else {
        $h = $headers[0]
        if ([int]$h.VchType -ne 9 -or ([string]$h.VchNo).Trim() -cne $ExpectedVoucherNo -or
            ([string]$h.Date).Trim() -cne $ExpectedDate -or
            ([string]$h.Series).Trim() -cne $ExpectedSeries -or
            [int]$h.MasterCode1 -ne [int]$Plan.PartyCode) {
            [void]$issues.Add('Native header identity, date, series or party mismatch.')
        }
        if ([math]::Abs((ConvertTo-C152ReadbackDecimal $h.VchAmtBaseCur 'header amount') - [decimal]$Plan.Net) -gt [decimal]0.02) {
            [void]$issues.Add('Native header amount mismatch.')
        }
    }

    $items = @($Native.Items | Where-Object { $null -ne $_ })
    $expectedItems = @($Plan.Items | Where-Object { $null -ne $_ })
    if ($items.Count -ne $expectedItems.Count) {
        [void]$issues.Add('Native item row count mismatch.')
    }
    foreach ($expected in $expectedItems) {
        $sr = [int]$expected.SrNo
        $rows = @($items | Where-Object { [int]$_.SrNo -eq $sr })
        if ($rows.Count -ne 1) { [void]$issues.Add(('Native item SrNo missing or duplicated: ' + $sr)); continue }
        $r = $rows[0]
        if ([int]$r.MasterCode1 -ne [int]$expected.Code -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value1 ('item qty ' + $sr)) + [decimal]$expected.Qty) -gt [decimal]0.0001 -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value3 ('item value ' + $sr)) + [decimal]$expected.Gross) -gt [decimal]0.02 -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.D5 ('item D5 ' + $sr)) - [decimal]$expected.Gross) -gt [decimal]0.02) {
            [void]$issues.Add(('Native item amount/code mismatch: SrNo ' + $sr))
        }
    }

    $sundries = @($Native.Sundries | Where-Object { $null -ne $_ })
    $expectedSundries = @($Plan.Sundries | Where-Object { $null -ne $_ })
    if ($sundries.Count -ne $expectedSundries.Count) {
        [void]$issues.Add('Native sundry row count mismatch.')
    }
    foreach ($expected in $expectedSundries) {
        $sr = [int]$expected.SrNo
        $rows = @($sundries | Where-Object { [int]$_.SrNo -eq $sr })
        if ($rows.Count -ne 1) { [void]$issues.Add(('Native sundry SrNo missing or duplicated: ' + $sr)); continue }
        $r = $rows[0]
        if ([int]$r.MasterCode1 -ne [int]$expected.Code -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value3 ('sundry amount ' + $sr)) - [decimal]$expected.Amount) -gt [decimal]0.02 -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value1 ('sundry Value1 ' + $sr))) -gt [decimal]0.02 -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value2 ('sundry Value2 ' + $sr))) -gt [decimal]0.02) {
            [void]$issues.Add(('Native sundry code/amount mismatch: SrNo ' + $sr))
        }
    }

    $accounts = @($Native.Accounts | Where-Object { $null -ne $_ })
    if ($accounts.Count -ne 2) { [void]$issues.Add('Expected exactly two consolidated native accounting entries.') }
    $partyRows = @($accounts | Where-Object { [int]$_.MasterCode1 -eq [int]$Plan.PartyCode })
    $incomeRows = @($accounts | Where-Object { [int]$_.MasterCode1 -eq [int]$Plan.IncomeCode })
    if ($partyRows.Count -ne 1 -or $incomeRows.Count -ne 1 -or [int]$Plan.PartyCode -eq [int]$Plan.IncomeCode) {
        [void]$issues.Add('Native customer/income accounts missing or repeated.')
    } else {
        if ([math]::Abs((ConvertTo-C152ReadbackDecimal $partyRows[0].Value1 'customer ledger') + [decimal]$Plan.Net) -gt [decimal]0.02 -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $incomeRows[0].Value1 'income ledger') - [decimal]$Plan.Net) -gt [decimal]0.02) {
            [void]$issues.Add('Native customer or income amount mismatch.')
        }
    }

    $refs = @($Native.References | Where-Object { $null -ne $_ })
    if ($refs.Count -ne 1) { [void]$issues.Add('Expected exactly one native New Reference.') }
    else {
        $r = $refs[0]
        if ([int]$r.RecType -ne 1 -or [int]$r.MasterCode1 -ne [int]$Plan.PartyCode -or
            [int]$r.Method -ne 1 -or [int]$r.TranType -ne 0 -or
            ([string]$r.RefNo).Trim() -cne $ExpectedVoucherNo -or
            ([string]$r.Date).Trim() -cne $ExpectedDate -or
            [math]::Abs((ConvertTo-C152ReadbackDecimal $r.Value1 'bill reference') + [decimal]$Plan.Net) -gt [decimal]0.02) {
            [void]$issues.Add('Native New Reference mismatch.')
        }
    }
    $reasons = @($issues.ToArray())
    return [pscustomobject]@{
        Complete = ($reasons.Count -eq 0)
        Reasons = $reasons
        VerifiedBy = 'C152_NATIVE_SNAPSHOT_COMPARATOR_PREVIEW_ONLY'
        NativeWriteAuthorized = $false
        ExpectedAmount = [decimal]$Plan.Net
        ExpectedItemRows = $expectedItems.Count
        ExpectedSundryRows = $expectedSundries.Count
    }
}


# C153: Assemble the independently read native header/Tran2/Tran3 into a C152
# snapshot and COMPARE every expected row. This is READ-ONLY and fail-closed.
function Test-OfflineC153GeneralizedSaleIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,
          [string]$ExpectedSeries,$ExpectedPlan=$null)
    $problems=New-Object System.Collections.ArrayList
    if ($null -eq $Header -or $null -eq $Connection -or
        ([string]$ExpectedPayload.narration).Trim() -cne 'C153-BILL-SUNDRY-TEST' -or
        (-not (Test-C153StartupGate)) -or
        ([string]$Connection.Database) -cne 'BusyComp0005_db12026') {
        return @{success=$true;complete=$false;detailReadable=$false;
            verifiedBy='C153_DISABLED_OR_WRONG_DB';reasons=@('C153 native readback scope or gate mismatch.')}
    }
    $code=[int]$Header.VchCode
    if($code -le 0){throw 'C153 native voucher code missing.'}
    $plan=$ExpectedPlan
    if($null -eq $plan){
        $items=@($ExpectedPayload.items | Where-Object {$null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName)})
        $catalog=Get-C151TrustedCatalogFromFiscalSql -InstanceId 'instance_2' -CompanyCode 'Comp0005' `
            -PartyName ([string]$ExpectedPayload.party) `
            -ItemCodes @($items | ForEach-Object { [int]$_.itemCode })
        $plan=New-C151GeneralizedAdditiveSalePlan -Data $ExpectedPayload -Catalog $catalog
    }
    if ($null -eq $plan -or [bool]$plan.NativeWriteAuthorized -or
        ([string]$plan.Profile) -cne 'C151_FLAT_ADDITIVE_CONSOLIDATED_PREVIEW') {
        throw 'C153 expected plan does not come from the read-only C151 planner.'
    }
    $dateKey=Get-OfflineSyncDateKey -Value $VoucherDate
    $actualDate=Get-OfflineSyncDateKey -Value $Header.Date
    $storedSeries=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true `
        -Code ([int]$Header.VchSeriesCode)
    $series=Normalize-OfflineSyncSeriesName -Value $storedSeries -VchType 9
    $wantSeries=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    if([string]::IsNullOrWhiteSpace($dateKey) -or [string]::IsNullOrWhiteSpace($actualDate) -or
       [string]::IsNullOrWhiteSpace($series) -or $series -ine $wantSeries){
       [void]$problems.Add('C153 native voucher date or series unreadable/mismatch.')
    }
    $detail=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT T.RecType,T.SrNo,T.MasterCode1,T.Value1,T.Value2,T.Value3,T.D5
FROM dbo.Tran2 T WHERE T.VchType=9 AND T.VchCode=@Code AND T.RecType IN (1,2,3)
ORDER BY T.RecType,T.SrNo
'@ -Parameters @{Code=$code})
    $refs=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT RecType,MasterCode1,Method,TranType,[No] AS RefNo,Value1,[Date]
FROM dbo.Tran3 WHERE VchType=9 AND VchCode=@Code
'@ -Parameters @{Code=$code})
    $normalizedRefs=@(foreach($r in $refs){
        [pscustomobject]@{RecType=$r.RecType;MasterCode1=$r.MasterCode1;
            Method=$r.Method;TranType=$r.TranType;RefNo=$r.RefNo;Value1=$r.Value1;
            Date=(Get-OfflineSyncDateKey -Value $r.Date)}
    })
    $native=[pscustomobject]@{
        Headers=@([pscustomobject]@{VchType=9;VchNo=([string]$Header.VchNo).Trim();
            Date=$actualDate;Series=$series;MasterCode1=$Header.MasterCode1;
            VchAmtBaseCur=$Header.VchAmtBaseCur})
        Items=@($detail | Where-Object { [int]$_.RecType -eq 2 })
        Sundries=@($detail | Where-Object { [int]$_.RecType -eq 3 })
        Accounts=@($detail | Where-Object { [int]$_.RecType -eq 1 })
        References=$normalizedRefs
    }
    $check=Test-C152NativeAdditiveSaleSnapshot -Plan $plan -Native $native `
        -ExpectedVoucherNo ([string]$Header.VchNo).Trim() -ExpectedDate $dateKey `
        -ExpectedSeries $wantSeries
    foreach($reason in @($check.Reasons)){[void]$problems.Add([string]$reason)}
    $complete=($problems.Count -eq 0 -and [bool]$check.Complete)
    return @{success=$true;complete=$complete;vchCode=$code;vchNo=([string]$Header.VchNo).Trim();
        headerFound=$true;detailReadable=$true;expectedTotal=[double]$plan.Net;
        headerAmount=[double]$Header.VchAmtBaseCur;
        headerAmountMatches=([math]::Abs([decimal]$Header.VchAmtBaseCur-[decimal]$plan.Net) -le [decimal]0.02);
        detailAmountMatches=([bool]$check.Complete);verifiedBy='C153_SQL_TRAN1_TRAN2_TRAN3_C152';
        reasons=@($problems.ToArray())}
}

function Test-OfflineC143ConsolidatedSaleIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,[string]$ExpectedSeries)
    $issues=New-Object System.Collections.ArrayList
    $shape=Get-C143TargetShape -Data $ExpectedPayload
    if ([string]::IsNullOrWhiteSpace($shape)) {
        return @{success=$true;complete=$false;reasons=@('C143 target shape mismatch.')}
    }
    $code=[int]$Header.VchCode; $no=([string]$Header.VchNo).Trim()
    $expected=@{'LC CHARGERS'=1630;'OTHER CLEARING CHARGES'=1632;
        'PAL'=1624;'SLSI CHARGES'=1637}
    $rows=@($ExpectedPayload.billSundries | Where-Object { $null -ne $_ })
    $itemsExpected=@($ExpectedPayload.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
    [decimal]$gross=0; [decimal]$charges=0
    foreach($item in $itemsExpected){$gross += [decimal]$item.amount}
    foreach($row in $rows){$charges += [decimal]$row.amount}
    $net=[decimal]::Round($gross+$charges,2,[System.MidpointRounding]::AwayFromZero)
    if ($itemsExpected.Count -ne 1 -or $rows.Count -ne 3 -or $gross -ne [decimal]3419.49 -or
        ($shape -ceq 'LOCAL_OTHER_PAL_SLSI' -and $charges -ne [decimal]211) -or
        ($shape -ceq 'LIVE_LC_OTHER_PAL' -and $charges -ne [decimal]143)) {
        [void]$issues.Add('C143 payload identity/amount mismatch.')
    }
    if ([math]::Abs([decimal]$Header.VchAmtBaseCur-$net) -gt [decimal]0.02) {
        [void]$issues.Add('C143 native header total mismatch.')
    }
    if ((Get-OfflineSyncDateKey -Value $Header.Date) -ne (Get-OfflineSyncDateKey -Value $VoucherDate)) {
        [void]$issues.Add('C143 native voucher date mismatch.')
    }
    $storedSeries=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code ([int]$Header.VchSeriesCode)
    $series=Normalize-OfflineSyncSeriesName -Value $storedSeries -VchType 9
    $expectedSeries=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    if ($series -ine $expectedSeries -or $series -ine 'TAX_OTHERS') {
        [void]$issues.Add('C143 native voucher series mismatch.')
    }
    $partyCode=[int]$Header.MasterCode1
    $partyName=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $true -Code $partyCode
    if ($partyCode -ne 4212 -or $partyName -ine ([string]$ExpectedPayload.party).Trim()) {
        [void]$issues.Add('C143 native party mismatch.')
    }
    $details=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT T.RecType,T.SrNo,T.MasterCode1,T.Value1,T.Value2,T.Value3,T.D2,T.D5,M.Name AS MasterName
FROM dbo.Tran2 T LEFT JOIN dbo.Master1 M ON M.Code=T.MasterCode1
WHERE T.VchType=9 AND T.VchCode=@Code AND T.RecType IN (1,2,3)
ORDER BY T.RecType,T.SrNo
'@ -Parameters @{Code=$code})
    $nativeItems=@($details | Where-Object { [int]$_.RecType -eq 2 })
    $nativeSundries=@($details | Where-Object { [int]$_.RecType -eq 3 })
    $nativeAccounts=@($details | Where-Object { [int]$_.RecType -eq 1 })
    if ($nativeItems.Count -ne 1 -or [int]$nativeItems[0].MasterCode1 -ne 1178 -or
        [math]::Abs([decimal]$nativeItems[0].Value3+[decimal]3419.49) -gt [decimal]0.02 -or
        [math]::Abs([decimal]$nativeItems[0].D5-[decimal]3419.49) -gt [decimal]0.02 -or
        [math]::Abs([decimal]$nativeItems[0].Value1+[decimal]1) -gt [decimal]0.0001) {
        [void]$issues.Add('C143 native item identity/quantity/gross mismatch.')
    }
    $sundryOK=($nativeSundries.Count -eq 3)
    if ($sundryOK) {
        foreach($row in $rows) {
            $name=([string]$row.name).Trim().ToUpperInvariant()
            $n=[int]$row.srNo
            $matches=@($nativeSundries | Where-Object { [int]$_.SrNo -eq $n })
            if ($matches.Count -ne 1 -or
                [int]$matches[0].MasterCode1 -ne [int]$expected[$name] -or
                [math]::Abs([decimal]$matches[0].Value3-[decimal]$row.amount) -gt [decimal]0.02 -or
                [math]::Abs([decimal]$matches[0].Value1) -gt [decimal]0.02 -or
                [math]::Abs([decimal]$matches[0].Value2) -gt [decimal]0.02) {
                $sundryOK=$false; break
            }
        }
    }
    if (-not $sundryOK) { [void]$issues.Add('C143 native sundry count, codes, order or amounts mismatch.') }
    $accountOK=($nativeAccounts.Count -eq 2)
    if ($accountOK) {
        $party=@($nativeAccounts | Where-Object { [int]$_.MasterCode1 -eq 4212 })
        $income=@($nativeAccounts | Where-Object { [int]$_.MasterCode1 -eq 1088 })
        $accountOK=($party.Count -eq 1 -and $income.Count -eq 1)
        if ($accountOK) {
            $accountOK=([math]::Abs([decimal]$party[0].Value1+$net) -le [decimal]0.02 -and
                [math]::Abs([decimal]$income[0].Value1-$net) -le [decimal]0.02)
        }
    }
    if (-not $accountOK) { [void]$issues.Add('C143 native customer/income ledger mismatch.') }
    $refs=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT RecType,MasterCode1,Method,TranType,RefCode,[No] AS RefNo,Value1,Status,[Date],DueDate
FROM dbo.Tran3 WHERE VchType=9 AND VchCode=@Code
'@ -Parameters @{Code=$code})
    $refOK=($refs.Count -eq 1)
    if ($refOK) {
        $r=$refs[0]
        $refOK=([int]$r.RecType -eq 1 -and [int]$r.MasterCode1 -eq 4212 -and
            [int]$r.Method -eq 1 -and [int]$r.TranType -eq 0 -and
            ([string]$r.RefNo).Trim() -ieq $no -and
            (Get-OfflineSyncDateKey -Value $r.Date) -eq (Get-OfflineSyncDateKey -Value $VoucherDate) -and
            [math]::Abs([decimal]$r.Value1+$net) -le [decimal]0.02)
    }
    if (-not $refOK) { [void]$issues.Add('C143 native New Reference mismatch.') }
    return @{success=$true;complete=($issues.Count -eq 0);vchCode=$code;vchNo=$no;
        headerFound=$true;detailReadable=$true;expectedTotal=[double]$net;
        headerAmount=[double]$Header.VchAmtBaseCur;
        headerAmountMatches=([math]::Abs([decimal]$Header.VchAmtBaseCur-$net) -le [decimal]0.02);
        detailAmountMatches=($sundryOK -and $accountOK -and $refOK);
        verifiedBy='C143_EXACT_CLONE_NATIVE_TRAN2_TRAN3';reasons=@($issues)}
}

# C176: LOCAL Discount verification under an explicit test-only marker.
# This adds Sales Type income-ledger and bill-by-bill identity checks to C64's
# existing strict item, Discount and balanced-accounts native readback.
# Never authorizes a COM save. Any uncertainty => incomplete / REVIEW_REQUIRED.
function Test-OfflineC176DiscountIntegrity {
    param($Connection, $Header, $ExpectedPayload, [string]$VoucherDate,
          [string]$ExpectedSeries)

    $base = Test-OfflineC64DiscountSaleIntegrity -Connection $Connection `
        -Header $Header -ExpectedPayload $ExpectedPayload `
        -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
    $issues = New-Object System.Collections.ArrayList
    foreach ($reason in @($base.reasons)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$reason)) { [void]$issues.Add([string]$reason) }
    }

    try {
        $code = [int]$Header.VchCode
        $net = [decimal]$base.expectedTotal
        $sundries = @($ExpectedPayload.billSundries | Where-Object {
            $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
        })
        if ($sundries.Count -ne 1 -or
            ([string]$sundries[0].name).Trim() -cne 'Discount' -or
            [int]$sundries[0].masterCode -ne 1103) {
            [void]$issues.Add('C176 test requires exactly one Discount MasterCode 1103.')
        }
        else {
            $rate = [decimal]$sundries[0].percentVal
            $gross = [decimal]0
            foreach ($item in @($ExpectedPayload.items)) {
                if ($null -ne $item -and -not [string]::IsNullOrWhiteSpace([string]$item.itemName)) {
                    $gross += [decimal]$item.amount
                }
            }
            $expectedDiscount = [decimal]::Round($gross * $rate / [decimal]100,
                2,[System.MidpointRounding]::AwayFromZero)
            if ($rate -le 0 -or $rate -gt 100 -or
                [math]::Abs($expectedDiscount - [decimal]$sundries[0].amount) -gt [decimal]0.01) {
                [void]$issues.Add('C176 native Discount rate/base/amount mismatch.')
            }
        }
        $discountMasters=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT Code FROM dbo.Master1 WHERE Code=1103 AND MasterType=9
AND LTRIM(RTRIM(Name))='Discount' AND I1=0 AND I2=1
AND ISNULL(BlockedMaster,0)=0 AND ISNULL(DeactiveMaster,0)=0
'@
        )
        if ($discountMasters.Count -ne 1) {
            [void]$issues.Add('C176 Discount master identity/configuration changed.')
        }

        $incomeMasters=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT S.CM1 AS IncomeCode FROM dbo.Master1 S
INNER JOIN dbo.Master1 L ON L.Code=S.CM1 AND L.MasterType=2
WHERE S.MasterType=13 AND LTRIM(RTRIM(S.Name))='Services'
AND ISNULL(S.BlockedMaster,0)=0 AND ISNULL(S.DeactiveMaster,0)=0
AND ISNULL(L.BlockedMaster,0)=0 AND ISNULL(L.DeactiveMaster,0)=0
'@
        )
        if ($incomeMasters.Count -ne 1) {
            [void]$issues.Add('C176 unique Services income ledger cannot be verified.')
        }
        else {
            $accountRows=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT MasterCode1,Value1 FROM dbo.Tran2
WHERE VchType=9 AND VchCode=@Code AND RecType=1
'@ -Parameters @{Code=$code})
            $partyRows=@($accountRows|Where-Object {
                [int]$_.MasterCode1 -eq [int]$Header.MasterCode1 -and
                [math]::Abs([decimal]$_.Value1 + $net) -le [decimal]0.02
            })
            $incomeRows=@($accountRows|Where-Object {
                [int]$_.MasterCode1 -eq [int]$incomeMasters[0].IncomeCode -and
                [math]::Abs([decimal]$_.Value1 - $net) -le [decimal]0.02
            })
            if ($accountRows.Count -ne 2 -or $partyRows.Count -ne 1 -or
                $incomeRows.Count -ne 1) {
                [void]$issues.Add('C176 native party/Services income ledger allocation mismatch.')
            }
        }
        $refs=@(Get-OfflineC64SqlRows -Connection $Connection -Sql @'
SELECT RecType,Method,NewRefVchType,NewRefVchCode,[No] AS RefNo,Value1
FROM dbo.Tran3 WHERE VchType=9 AND VchCode=@Code AND RecType=1
'@ -Parameters @{Code=$code})
        if ($refs.Count -ne 1 -or
            [int]$refs[0].Method -ne 1 -or
            [int]$refs[0].NewRefVchType -ne 9 -or
            [int]$refs[0].NewRefVchCode -ne $code -or
            ([string]$refs[0].RefNo).Trim() -cne ([string]$Header.VchNo).Trim() -or
            [math]::Abs([decimal]$refs[0].Value1 + $net) -gt [decimal]0.02) {
            [void]$issues.Add('C176 native new-reference identity/amount mismatch.')
        }
    }
    catch {
        [void]$issues.Add('C176 native readback exception: '+$_.Exception.Message)
    }
    $base.complete = ($issues.Count -eq 0)
    $base.detailAmountMatches = [bool]$base.complete
    $base.verifiedBy = 'C176_LOCAL_C64_DISCOUNT_PLUS_INCOME_AND_TRAN3'
    $base.reasons = @($issues.ToArray())
    return $base
}

function Test-OfflineVoucherIntegrity {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)]$Header,
        [Parameter(Mandatory = $true)]$ExpectedPayload,
        [Parameter(Mandatory = $true)][string]$VoucherDate,
        [Parameter(Mandatory = $true)][string]$ExpectedSeries,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    $vchCode = 0
    $vchType = 9
    $vchNo = ''
    $masterCode1 = 0
    $seriesCode = 0
    $headerAmount = 0.0

    try { $vchCode = [int]$Header.VchCode } catch {}
    try { $vchNo = ([string]$Header.VchNo).Trim() } catch {}
    try { $masterCode1 = [int]$Header.MasterCode1 } catch {}
    try { $seriesCode = [int]$Header.VchSeriesCode } catch {}
    try { $headerAmount = [Math]::Abs([double]$Header.VchAmtBaseCur) } catch {}

    $actualParty = Get-OfflineSyncMasterName `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Code $masterCode1

    $storedSeries = Get-OfflineSyncMasterName `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Code $seriesCode

    $actualSeries = Normalize-OfflineSyncSeriesName `
        -Value $storedSeries `
        -VchType $vchType

    $expectedParty = ''
    try { $expectedParty = ([string]$ExpectedPayload.party).Trim() } catch {}

    $partyMatches = (
        -not [string]::IsNullOrWhiteSpace($expectedParty) -and
        $actualParty.Trim().Equals(
            $expectedParty,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    )

    $expectedDateKey = Get-OfflineSyncDateKey -Value $VoucherDate
    $actualDateKey = Get-OfflineSyncDateKey -Value $Header.Date
    $dateMatches = (
        -not [string]::IsNullOrWhiteSpace($expectedDateKey) -and
        $expectedDateKey -eq $actualDateKey
    )

    $seriesMatches = $true
    $normalizedExpectedSeries = Normalize-OfflineSyncSeriesName `
        -Value $ExpectedSeries `
        -VchType $vchType

    if (
        -not [string]::IsNullOrWhiteSpace($normalizedExpectedSeries) -and
        -not [string]::IsNullOrWhiteSpace($actualSeries)
    ) {
        $seriesMatches = $actualSeries.Equals(
            $normalizedExpectedSeries,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    }

    # C192: all companies in instances.json use the same provider-aware,
    # native-master-driven comparison. No Bill Sundry name/code whitelist.
    if([int]$ExpectedPayload.vchType -eq 9 -and
       @($ExpectedPayload.billSundries|Where-Object{$null -ne $_ -and $_.name}).Count -gt 0 -and
       (Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode)){
        return Test-OfflineC156MasterDrivenIntegrity -Connection $Connection -Header $Header `
            -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries `
            -IsSqlServer $IsSqlServer -InstanceId $InstanceId -CompanyCode $CompanyCode
    }

    # C176: exact LOCAL Discount-only experimental readback. C175 itself
    # already independently verified COM creation; the LOCAL ledger must also
    # verify under this same strict profile during success and crash recovery.
    # Never let this marker fall through to generic or C156 verification.
    if (([string]$ExpectedPayload.narration).Trim() -ceq 'C176-LOCAL-DISCOUNT-COM-TEST') {
        $c176Bs = @($ExpectedPayload.billSundries | Where-Object {
            $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
        })
        if (-not $IsSqlServer -or
            $InstanceId -cne 'instance_2' -or $CompanyCode -cne 'Comp0005' -or
            ([string]$Connection.Database) -cne 'BusyComp0005_db12026' -or
            ([string]$ExpectedPayload.vchSeries).Trim() -cne 'TAX_OTHERS' -or
            ([string]$ExpectedPayload.saleType).Trim() -cne 'Services' -or
            $c176Bs.Count -ne 1 -or
            ([string]$c176Bs[0].name).Trim() -cne 'Discount' -or
            [int]$c176Bs[0].masterCode -ne 1103) {
            return @{success=$true;complete=$false;headerFound=$true;
                detailReadable=$false;verifiedBy='C176_SCOPE_REJECTED';
                reasons=@('C176 marker/profile/company/fiscal mismatch. Manual review required; do not retry.')}
        }
        return Test-OfflineC176DiscountIntegrity -Connection $Connection -Header $Header `
            -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
    }

    # C186 always requires the special guarded C156 native comparator, even
    # after a restart or a manual Check BUSY. Never fall back to amount-only.
    if (([string]$ExpectedPayload.narration).Trim() -ceq 'C186-NATIVE-MULTI-SUNDRY-TEST' -and
        (-not $IsSqlServer -or $InstanceId -cne 'instance_2' -or
         $CompanyCode -cne 'Comp0005' -or
         ([string]$Connection.Database) -cne 'BusyComp0005_db12026' -or
         -not (Test-C186LocalExperimentGate) -or -not (Test-C156MasterTestGate))) {
        return @{success=$true;complete=$false;headerFound=$true;
          detailReadable=$false;verifiedBy='C186_EXPERIMENT_GATE_MISSING';
          reasons=@('C186 native fiscal master reconciliation requires the original gated test environment. Do not repost.')}
    }
    # C156: strict, resolved-master native verification for LIVE and LOCAL.
    # A gated master-driven voucher must never use the legacy amount-only path.
    if ([int]$ExpectedPayload.vchType -eq 9 -and
        @($ExpectedPayload.billSundries|Where-Object{$null -ne $_}).Count -gt 0 -and
        (Test-C156MasterTestGate) -and
        $InstanceId -ceq 'instance_2' -and $CompanyCode -ceq 'Comp0005' -and
        ([string]$Connection.Database) -ceq 'BusyComp0005_db12026' -and
        ([string]$ExpectedPayload.narration).Trim() -notin @('C145-BILL-SUNDRY-TEST','C153-BILL-SUNDRY-TEST')) {
        return Test-OfflineC156MasterDrivenIntegrity -Connection $Connection -Header $Header `
            -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
    }
    # C153: generalized additive test vouchers NEVER pass through generic
    # amount-only checks. Invalid gate/SQL/master details => REVIEW_REQUIRED.
    if (([string]$ExpectedPayload.narration).Trim() -ceq 'C153-BILL-SUNDRY-TEST' -and
        @($ExpectedPayload.billSundries | Where-Object {$null -ne $_}).Count -gt 0) {
        if ($IsSqlServer -and $InstanceId -ceq 'instance_2' -and
            $CompanyCode -ceq 'Comp0005' -and
            ([string]$Connection.Database) -ceq 'BusyComp0005_db12026' -and
            (Test-C153StartupGate)) {
            return Test-OfflineC153GeneralizedSaleIntegrity -Connection $Connection -Header $Header `
                -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
        }
        return @{success=$true;complete=$false;headerFound=$true;
            detailReadable=$false;verifiedBy='C153_NATIVE_READBACK_UNAUTHORIZED';
            reasons=@('C153 test gate, company or fiscal database mismatch. Do not retry native save.')}
    }

    # C145: exact mixed profile must not fall through generic verification.
    # An authorized Comp0005 pilot needs the same explicit gate, SQL database,
    # and narration marker as the pre-save path. No other case is accepted.
    $c143Shape=Get-C143TargetShape -Data $ExpectedPayload
    if (-not [string]::IsNullOrWhiteSpace($c143Shape)) {
        if ($IsSqlServer -and $InstanceId -ceq 'instance_2' -and
            $CompanyCode -ceq 'Comp0005' -and
            ([string]$Connection.Database) -ceq 'BusyComp0005_db12026' -and
            ([string]$ExpectedPayload.narration).Trim() -ceq 'C145-BILL-SUNDRY-TEST' -and
            (Test-C148C145StartupGate)) {
            return Test-OfflineC143ConsolidatedSaleIntegrity -Connection $Connection -Header $Header `
                -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
        }
        return @{success=$true;complete=$false;headerFound=$true;
            detailReadable=$false;verifiedBy='C145_MIXED_SUNDRY_UNAUTHORIZED';
            reasons=@('C145 exact test sundries cannot use the generic verifier; verified test database, marker and gate required.')}
    }

    # C64: verified SQL-native Sale detail comparison for subtractive Discount.
    # Avoid BUSY COM voucher-number lookups that miss leading spaces and
    # positive-amount XML sundries that were previously added instead of deducted.
    if ($IsSqlServer) {
        $c64Sundries = @($ExpectedPayload.billSundries | Where-Object { $null -ne $_ -and [decimal]$_.amount -ne 0 })
        $c64Items = @($ExpectedPayload.items | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.itemName) })
        $c64DiscountOnly = ($c64Sundries.Count -gt 0 -and $c64Items.Count -gt 0)
        foreach ($bs in $c64Sundries) {
            if (-not ([string]$bs.name).Trim().Equals('Discount',[System.StringComparison]::OrdinalIgnoreCase)) { $c64DiscountOnly=$false }
        }
        foreach ($item in $c64Items) {
            $itemCode = 0
            try { $itemCode = [int]$item.itemCode } catch {}
            if ($itemCode -le 0) { $c64DiscountOnly = $false }
        }
        if ($c64DiscountOnly) {
            return Test-OfflineC64DiscountSaleIntegrity -Connection $Connection -Header $Header `
                -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
        }
        # C86: strict profile selection is required EVEN if the pilot write gate is off.
        # A voucher that might already exist must never pass generic verification.
        if ($InstanceId -ieq 'instance_2' -and $CompanyCode -ieq 'Comp0005' -and
            $c64Sundries.Count -eq 1 -and
            ([string]$c64Sundries[0].name).Trim() -ieq 'LC Chargers') {
            return Test-OfflineC86LcServiceSaleIntegrity -Connection $Connection -Header $Header `
                -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
        }
        # C74: exact test-company native GIFT VOUCHER posting, including Tran3 gross reference.
        if ($InstanceId -ieq 'instance_2' -and $CompanyCode -ieq 'Comp0005' -and
            $c64Sundries.Count -eq 1 -and $c64Items.Count -gt 0 -and
            ([string]$c64Sundries[0].name).Trim() -ieq 'GIFT VOUCHER') {
            return Test-OfflineC74GiftSaleIntegrity -Connection $Connection -Header $Header `
                -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate -ExpectedSeries $ExpectedSeries
        }
    }

    # C237: No company-specific Bill Sundry allowlist during reconciliation.
    # Continue with generic native identity/detail verification below.

    $detail = $null

    if (Get-Command Get-VoucherDetail -ErrorAction SilentlyContinue) {
        try {
            $detail = Get-VoucherDetail `
                -VchType $vchType `
                -VchNo $vchNo `
                -VchSeries $actualSeries `
                -VchDate $VoucherDate `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode
        }
        catch {
            $detail = @{
                success = $false
                error = $_.Exception.Message
            }
        }
    }
    else {
        $detail = @{
            success = $false
            error = 'Get-VoucherDetail is not loaded.'
        }
    }

    $detailReadable = (
        $null -ne $detail -and
        $detail.success -eq $true -and
        $null -ne $detail.data
    )

    $expectedItems = @()
    $actualItems = @()

    try {
        $expectedItems = @(
            @($ExpectedPayload.items) |
            Where-Object {
                $null -ne $_ -and
                -not [string]::IsNullOrWhiteSpace([string]$_.itemName)
            }
        )
    }
    catch {}

    if ($detailReadable) {
        try {
            $actualItems = @(
                @($detail.data.items) |
                Where-Object {
                    $null -ne $_ -and
                    -not [string]::IsNullOrWhiteSpace([string]$_.itemName)
                }
            )
        }
        catch {}
    }

    $expectedSignatures = @(
        $expectedItems |
        ForEach-Object { Get-OfflineSyncItemSignature -Item $_ } |
        Sort-Object
    )

    $actualSignatures = @(
        $actualItems |
        ForEach-Object { Get-OfflineSyncItemSignature -Item $_ } |
        Sort-Object
    )

    $itemsMatch = $false
    if ($detailReadable -and $expectedSignatures.Count -eq $actualSignatures.Count) {
        $itemsMatch = (($expectedSignatures -join '||') -eq ($actualSignatures -join '||'))
    }

    $expectedTotal = Get-OfflineSyncExpectedTotal -Payload $ExpectedPayload

    $detailTotal = 0.0
    if ($detailReadable) {
        try {
            foreach ($item in $actualItems) {
                try { $detailTotal += [double]$item.amount } catch {}
            }

            foreach ($bs in @($detail.data.billSundries)) {
                try { $detailTotal += [double]$bs.amount } catch {}
            }
        }
        catch {}

        $detailTotal = [Math]::Round([Math]::Abs($detailTotal), 2)
    }

    $headerAmountRounded = [Math]::Round($headerAmount, 2)

    $headerAmountMatches = $true
    $detailAmountMatches = $true

    if ($expectedTotal -gt 0) {
        $headerAmountMatches = ([Math]::Abs($headerAmountRounded - $expectedTotal) -le 0.02)
        $detailAmountMatches = ($detailReadable -and [Math]::Abs($detailTotal - $expectedTotal) -le 0.02)
    }

    $identityMatches = ($partyMatches -and $dateMatches -and $seriesMatches)

    $complete = (
        $identityMatches -and
        $detailReadable -and
        $itemsMatch -and
        $headerAmountMatches -and
        $detailAmountMatches
    )

    $reasons = @()

    if (-not $partyMatches) {
        $reasons += "Party does not match the local transaction."
    }

    if (-not $dateMatches) {
        $reasons += "Voucher date does not match the local transaction."
    }

    if (-not $seriesMatches) {
        $reasons += "Voucher series does not match the local transaction."
    }

    if (-not $detailReadable) {
        $detailError = ''
        try { $detailError = ([string]$detail.error).Trim() } catch {}
        if ([string]::IsNullOrWhiteSpace($detailError)) {
            $detailError = 'BUSY voucher detail could not be loaded.'
        }

        $reasons += $detailError
    }
    elseif (-not $itemsMatch) {
        $reasons += "BUSY voucher item lines do not match the local transaction."
    }

    if (-not $headerAmountMatches) {
        $reasons += "BUSY voucher header amount does not match the local transaction."
    }

    if ($detailReadable -and -not $detailAmountMatches) {
        $reasons += "BUSY voucher detail amount does not match the local transaction."
    }

    return @{
        success = $true
        complete = $complete
        vchCode = $vchCode
        vchNo = $vchNo
        actualParty = $actualParty
        actualSeries = $actualSeries
        voucherDate = $actualDateKey
        expectedItemCount = $expectedItems.Count
        actualItemCount = $actualItems.Count
        expectedItemSignatures = @($expectedSignatures)
        actualItemSignatures = @($actualSignatures)
        itemsMatch = $itemsMatch
        expectedTotal = $expectedTotal
        headerAmount = $headerAmountRounded
        detailTotal = $detailTotal
        headerAmountMatches = $headerAmountMatches
        detailAmountMatches = $detailAmountMatches
        detailReadable = $detailReadable
        headerFound = $true
        reasons = @($reasons)
    }
}

function Set-OfflineSyncLedgerFailedFromReview {
    param(
        [Parameter(Mandatory = $true)]$Connection,
        [Parameter(Mandatory = $true)][bool]$IsSqlServer,
        [Parameter(Mandatory = $true)][string]$LocalId,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][string]$ErrorMessage
    )

    $table = $script:OfflineSyncLedgerTable

    return Invoke-OfflineSyncNonQuery `
        -Connection $Connection `
        -IsSqlServer $IsSqlServer `
        -Sql @"
UPDATE [$table]
SET [Status] = 'FAILED',
    [Phase] = 'FAILED',
    [ErrorMessage] = @ErrorMessage,
    [CanRetry] = 1,
    [ProcessingToken] = NULL,
    [UpdatedAt] = @UpdatedAt
WHERE [LocalId] = @LocalId
  AND [InstanceId] = @InstanceId
  AND [CompanyCode] = @CompanyCode
  AND [Status] = 'REVIEW_REQUIRED'
"@ `
        -Parameters @{
            ErrorMessage = $ErrorMessage
            UpdatedAt = Get-Date
            LocalId = $LocalId
            InstanceId = $InstanceId
            CompanyCode = $CompanyCode
        }
}

function Invoke-OfflineVoucherReconciliation {
    param(
        [Parameter(Mandatory = $true)][string]$LocalId,
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    if ([string]::IsNullOrWhiteSpace($LocalId)) {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'LOCAL_ID_REQUIRED'
            error = 'localId is required.'
        }
    }

    if ($null -eq $AuthResult -or $null -eq $AuthResult.user) {
        return @{
            success = $false
            httpStatus = 401
            errorCode = 'AUTH_REQUIRED'
            error = 'Authentication is required.'
        }
    }

    $ctx = $null
    $connection = $null

    try {
        $ctx = Get-BusyCloudFastConfigDbContext `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return @{
                success = $false
                httpStatus = 500
                errorCode = 'BUSY_DATABASE_UNAVAILABLE'
                error = 'Could not open the current BUSY company database.'
            }
        }

        $connection = $ctx.connection
        $isSqlServer = ([int]$ctx.dbType -eq 1)

        Ensure-OfflineSyncLedger `
            -Connection $connection `
            -IsSqlServer $isSqlServer

        $record = Get-OfflineSyncLedgerRecord `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -LocalId $LocalId.Trim() `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $record) {
            return @{
                success = $false
                httpStatus = 404
                errorCode = 'OFFLINE_SYNC_RECORD_NOT_FOUND'
                error = 'No server-side synchronization record exists for this localId.'
            }
        }

        $status = ([string]$record.Status).Trim().ToUpperInvariant()
        $recordOwner = ([string]$record.UserName).Trim()
        $activeUser = ([string]$AuthResult.user.name).Trim()
        if ([string]::IsNullOrWhiteSpace($recordOwner) -or
            -not $recordOwner.Equals($activeUser,[System.StringComparison]::OrdinalIgnoreCase)) {
            return @{success=$false;httpStatus=403;errorCode='OFFLINE_SYNC_OWNER_MISMATCH';
                error='Only the original BUSY user can reconcile this local transaction.'}
        }

        # E19F2U: a Web Approval reservation is NOT a native posting attempt.
        # Never run native-number reconciliation or overwrite its Phase.
        if (([string]$record.Phase).Trim().StartsWith('WEB_APPROVAL', [System.StringComparison]::OrdinalIgnoreCase) -or
            $status -eq 'WEB_QUEUED') {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='WEB_APPROVAL_HANDOFF_NOT_NATIVE';nativeCreateAttempted=$false;
                error='This local identity was reserved for Web Approval, not native posting. Use the read-only Check Web Approval action. Do not Sync, Repair, or recreate it.'}
        }

        if ([int]$record.VchType -in @(14,19)) {
            return Invoke-C257AccountingReconcile -Record $record -LocalId $LocalId.Trim()
        }

        # C226: type-specific Return/Delivery/GRN readback. The historical
        # Sale integrity/retry path is NEVER applied to these documents.
        if ([int]$record.VchType -in @(3,4,10,11)) {
            return Invoke-C226ReconcileRecord -Connection $connection -IsSqlServer $isSqlServer `
                -Record $record -LocalId $LocalId.Trim() `
                -InstanceId $InstanceId -CompanyCode $CompanyCode
        }

        if ($status -eq 'SYNCED') {
            return @{
                success = $true
                reconciliationStatus = 'SYNCED'
                localId = $LocalId.Trim()
                finalVchNo = ([string]$record.FinalVchNo).Trim()
                finalVchCode = if ($null -ne $record.FinalVchCode) { [int]$record.FinalVchCode } else { $null }
                message = 'This transaction was already confirmed as synchronized.'
            }
        }

        # C60: the C59 client marks an ambiguous transport/server response
        # REVIEW_REQUIRED, but the server can have an explicitly retryable
        # FAILED ledger record. Only the known pre-native COM series-lookup
        # failure may be recovered this way. All other FAILED cases retain
        # their existing safeguards and must not be promoted blindly.
        if ($status -eq 'FAILED') {
            $serverError = ([string]$record.ErrorMessage).Trim()
            $retryAllowed = $false
            try { $retryAllowed = ([int]$record.CanRetry -eq 1) } catch {}
            $isKnownPreSaveError = (
                $serverError -match 'Duplicate voucher check failed:.*Voucher series .* was not found'
            )
            $recordOwner = ([string]$record.UserName).Trim()
            $activeUser = ([string]$AuthResult.user.name).Trim()
            if (-not $recordOwner.Equals($activeUser, [System.StringComparison]::OrdinalIgnoreCase)) {
                return @{success=$false; httpStatus=403; errorCode='OFFLINE_SYNC_OWNER_MISMATCH';
                    error='Only the original user can recover this failed local voucher.'}
            }

            if ($retryAllowed -and $isKnownPreSaveError -and [int]$record.VchType -eq 9) {
                $postingNo = ([string]$record.PostingVchNo).Trim()
                $seriesName = ([string]$record.VchSeries).Trim()
                if (-not [string]::IsNullOrWhiteSpace($postingNo) -and
                    -not [string]::IsNullOrWhiteSpace($seriesName)) {
                    # Recheck the current fiscal DB, not the browser or COM
                    # series cache. Any found header blocks automatic retry.
                    $possibleHeader = Find-OfflinePostedVoucher `
                        -Connection $connection -IsSqlServer $isSqlServer `
                        -VchType 9 -VchNo $postingNo -SeriesName $seriesName
                    if ($null -eq $possibleHeader) {
                        $possibleHeader = Find-OfflinePostedVoucher `
                            -Connection $connection -IsSqlServer $isSqlServer `
                            -VchType 9 -VchNo $postingNo
                    }
                    if ($null -eq $possibleHeader) {
                        return @{
                            success = $false
                            httpStatus = 200
                            localId = $LocalId.Trim()
                            reconciliationStatus = 'FAILED'
                            canRetry = $true
                            error = 'The server recorded a pre-native-save series lookup failure and no matching BUSY Sale header was found. The original Local ID can be retried once after the C60 backend fix.'
                        }
                    }
                    return @{
                        success = $false
                        httpStatus = 409
                        reconciliationStatus = 'REVIEW_REQUIRED'
                        reviewRequired = $true
                        errorCode = 'OFFLINE_SYNC_POSSIBLE_EXISTING_SALE'
                        error = 'A Sale header with the candidate number exists in BUSY. Do not retry. The record needs manual identity and integrity verification.'
                    }
                }
            }
        }

        # C87: One-record recovery of a proven pre-native-save C86 pilot rejection.
        # The browser shows REVIEW_REQUIRED but the server stores FAILED/CanRetry=1.
        # Never alter a ledger row here. This endpoint only checks the exact
        # existing candidate number and may return FAILED to unlock the same
        # immutable browser localId. The normal sync endpoint still verifies
        # idempotency hash, permissions, number collisions, and native readback.
        $isC87Target = (
            $InstanceId -eq 'instance_2' -and
            $CompanyCode -eq 'Comp0005' -and
            ([string]$record.LocalId).Trim().ToLowerInvariant() -eq 'bd8e649c-3c49-41ba-9074-83a70f6b6fe8' -and
            $status -eq 'FAILED' -and
            ([string]$record.Phase).Trim().ToUpperInvariant() -eq 'FAILED' -and
            [int]$record.CanRetry -eq 1 -and
            [int]$record.VchType -eq 9 -and
            [int]$record.AttemptCount -eq 1 -and
            ([string]$record.VchSeries).Trim() -eq 'TAX_OTHERS' -and
            ([string]$record.RequestedVchNo).Trim() -eq 'NOV-260005' -and
            ([string]$record.PostingVchNo).Trim() -eq 'NOV-26260003' -and
            [string]::IsNullOrWhiteSpace([string]$record.FinalVchNo) -and
            ($null -eq $record.FinalVchCode -or [string]::IsNullOrWhiteSpace([string]$record.FinalVchCode)) -and
            -not [string]::IsNullOrWhiteSpace([string]$record.RequestHash) -and
            -not [string]::IsNullOrWhiteSpace([string]$record.RequestPayload) -and
            ([string]$record.ErrorMessage).Trim() -eq 'No BUSY voucher was saved. Native Bill Sundry preflight refused: C86 LC Chargers pilot is DISABLED; no native Sale will be created.' -and
            $env:BUSYCLOUD_C86_LC_SERVICES_PILOT -eq '1'
        )
        if ($isC87Target) {
            # No exception handler should convert an uncertain DB lookup into
            # retry eligibility. Fail closed on missing metadata or any match.
            $candidateNo = ([string]$record.PostingVchNo).Trim()
            $candidateSeries = ([string]$record.VchSeries).Trim()
            $candidateHeader = Find-OfflinePostedVoucher `
                -Connection $connection -IsSqlServer $isSqlServer `
                -VchType 9 -VchNo $candidateNo -SeriesName $candidateSeries
            if ($null -eq $candidateHeader) {
                $candidateHeader = Find-OfflinePostedVoucher `
                    -Connection $connection -IsSqlServer $isSqlServer `
                    -VchType 9 -VchNo $candidateNo
            }
            if ($null -ne $candidateHeader) {
                return @{
                    success = $false
                    httpStatus = 409
                    reconciliationStatus = 'REVIEW_REQUIRED'
                    reviewRequired = $true
                    errorCode = 'C87_CANDIDATE_NUMBER_OCCUPIED'
                    error = 'The previous posting number now exists in BUSY. Automatic retry is blocked until manual voucher identity verification.'
                }
            }
            return @{
                success = $false
                httpStatus = 200
                localId = ([string]$record.LocalId).Trim()
                reconciliationStatus = 'FAILED'
                canRetry = $true
                errorCode = 'C87_VERIFIED_PRE_NATIVE_RETRY'
                error = 'C87 verified the exact C86 disabled-pilot pre-save rejection and found no native Sale with the recorded posting number. Retry only this SAME local transaction once with the C86 pilot enabled.'
            }
        }

        if ($status -ne 'REVIEW_REQUIRED') {
            return @{
                success = $false
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_NOT_IN_REVIEW'
                error = "This transaction is in server state '$status', not REVIEW_REQUIRED."
            }
        }

        $storedData = $null
        try {
            $storedData = ([string]$record.RequestPayload) | ConvertFrom-Json
        }
        catch {
            return @{
                success = $false
                reviewRequired = $true
                reconciliationStatus = 'REVIEW_REQUIRED'
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_PAYLOAD_INVALID'
                error = 'The server-side review record cannot read its original local payload.'
            }
        }

        $payload = $storedData.payload

        if ($null -eq $payload) {
            return @{
                success = $false
                reviewRequired = $true
                reconciliationStatus = 'REVIEW_REQUIRED'
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_PAYLOAD_MISSING'
                error = 'The original local voucher payload is missing from the review record.'
            }
        }

        $candidateNo = ([string]$record.PostingVchNo).Trim()

        if ([string]::IsNullOrWhiteSpace($candidateNo)) {
            $candidateNo = ([string]$record.RequestedVchNo).Trim()
        }

        $expectedSeries = ([string]$record.VchSeries).Trim()

        $voucherDate = ''
        try { $voucherDate = ([string]$storedData.voucherDate).Trim() } catch {}
        if ([string]::IsNullOrWhiteSpace($voucherDate)) {
            try { $voucherDate = ([string]$payload.date).Trim() } catch {}
        }

        # First try the original strict series lookup.
        $header = Find-OfflinePostedVoucher `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -VchType ([int]$record.VchType) `
            -VchNo $candidateNo `
            -SeriesName $expectedSeries

        # Some BUSY companies store/return series names differently. If the
        # strict series lookup misses, search the exact voucher number without
        # the series filter, then validate date/party/series/items/amount below.
        if ($null -eq $header) {
            $header = Find-OfflinePostedVoucher `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -VchType ([int]$record.VchType) `
                -VchNo $candidateNo
        }

        if ($null -eq $header) {
            # We still do NOT blindly retry here. A prior Create-Voucher call
            # had already reached the dangerous posting phase. The safest
            # outcome is to keep REVIEW_REQUIRED until a human confirms that
            # BUSY truly contains no corresponding voucher.
            $message = "No BUSY header could be found for candidate voucher '$candidateNo'. Automatic retry remains blocked because the previous create reached the BUSY posting phase."

            [void](Set-OfflineSyncLedgerReviewRequired `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data @{ localId = $LocalId.Trim() } `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ErrorMessage $message)

            return @{
                success = $false
                reviewRequired = $true
                reconciliationStatus = 'REVIEW_REQUIRED'
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_NOT_FOUND'
                localId = $LocalId.Trim()
                error = $message
                diagnostics = @{
                    headerFound = $false
                    candidateVchNo = $candidateNo
                }
            }
        }

        $integrity = Test-OfflineVoucherIntegrity `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Header $header `
            -ExpectedPayload $payload `
            -VoucherDate $voucherDate `
            -ExpectedSeries $expectedSeries `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        # C246: provider-neutral uniqueness AND no competing LOCAL claim.
        # Especially important for Access: Main./2389 had two unresolved
        # LOCAL candidates but only one actual BUSY voucher.
        if (-not (Test-OfflineC64ScopedNativeUniqueness `
            -Connection $connection -IsSqlServer $isSqlServer `
            -Header $header -LocalId $LocalId.Trim() `
            -InstanceId $InstanceId -CompanyCode $CompanyCode) -or
            -not (Test-OfflineC246UnambiguousLocalClaim `
            -Connection $connection -IsSqlServer $isSqlServer `
            -Header $header -LocalId $LocalId.Trim() `
            -InstanceId $InstanceId -CompanyCode $CompanyCode)) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                reconciliationStatus='REVIEW_REQUIRED';errorCode='C246_NATIVE_IDENTITY_CLAIM_CONFLICT';
                error='Another LOCAL record may claim this native series/number or its voucher code. No status change or native save. Manual ownership review required.'}
        }

        if ($integrity.complete -eq $true) {
            $finalCode = 0
            try { $finalCode = [int]$integrity.vchCode } catch {}

            if ($isSqlServer -and $integrity.verifiedBy -in @(
                'C64_NATIVE_TRAN2_READONLY',
                'C176_LOCAL_C64_DISCOUNT_PLUS_INCOME_AND_TRAN3')) {
                $claimed=Set-OfflineC64ReconciledWithLedgerLock -Connection $connection `
                    -LocalId $LocalId.Trim() -InstanceId $InstanceId -CompanyCode $CompanyCode `
                    -VchCode $finalCode -VchNo ([string]$integrity.vchNo).Trim()
                if (-not $claimed) {
                    return @{success=$false;httpStatus=409;reviewRequired=$true;
                        reconciliationStatus='REVIEW_REQUIRED';errorCode='C64_LEDGER_CLAIM_CONFLICT';
                        error='The native Sale has already been claimed or this review record changed. Nothing was modified.'}
                }
            }
            else {
                [void](Set-OfflineSyncLedgerSynced `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Data @{ localId = $LocalId.Trim() } `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -ExpectedStatus 'REVIEW_REQUIRED' `
                    -FinalVchNo ([string]$integrity.vchNo).Trim() `
                    -FinalVchCode $finalCode `
                    -WarningMessage 'Confirmed by manual reconciliation check.')
            }

            return @{
                success = $true
                reconciliationStatus = 'SYNCED'
                localId = $LocalId.Trim()
                finalVchNo = ([string]$integrity.vchNo).Trim()
                finalVchCode = if ($finalCode -gt 0) { $finalCode } else { $null }
                message = 'BUSY voucher header, item lines and amount were confirmed.'
                diagnostics = $integrity
            }
        }

        $reasonText = (@($integrity.reasons) -join ' ')
        if ([string]::IsNullOrWhiteSpace($reasonText)) {
            $reasonText = 'The BUSY voucher exists, but its contents could not be confirmed as complete.'
        }

        $reviewMessage = "BUSY voucher '$candidateNo' exists, but reconciliation found an integrity problem. $reasonText"

        [void](Set-OfflineSyncLedgerReviewRequired `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data @{ localId = $LocalId.Trim() } `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ErrorMessage $reviewMessage)

        return @{
            success = $false
            reviewRequired = $true
            reconciliationStatus = 'REVIEW_REQUIRED'
            httpStatus = 409
            errorCode = 'OFFLINE_SYNC_REVIEW_INTEGRITY_MISMATCH'
            localId = $LocalId.Trim()
            error = $reviewMessage
            diagnostics = $integrity
        }
    }
    catch {
        return @{
            success = $false
            reviewRequired = $true
            reconciliationStatus = 'REVIEW_REQUIRED'
            httpStatus = 500
            errorCode = 'OFFLINE_SYNC_RECONCILIATION_FAILED'
            localId = $LocalId.Trim()
            error = $_.Exception.Message
        }
    }
    finally {
        if ($null -ne $connection) {
            try { $connection.Close() } catch {}
            try { $connection.Dispose() } catch {}
        }
    }
}


function Invoke-OfflineVoucherRepair {
    param(
        [Parameter(Mandatory = $true)][string]$LocalId,
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    if ([string]::IsNullOrWhiteSpace($LocalId)) {
        return @{ success=$false; httpStatus=400; errorCode='LOCAL_ID_REQUIRED'; error='localId is required.' }
    }

    if ($null -eq $AuthResult -or $null -eq $AuthResult.user) {
        return @{ success=$false; httpStatus=401; errorCode='AUTH_REQUIRED'; error='Authentication is required.' }
    }

    if (-not (Get-Command Modify-Voucher -ErrorAction SilentlyContinue)) {
        return @{ success=$false; httpStatus=500; errorCode='MODIFY_VOUCHER_NOT_LOADED'; error='Modify-Voucher is not loaded.' }
    }

    $ctx = $null
    $connection = $null

    try {
        $ctx = Get-BusyCloudFastConfigDbContext `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return @{ success=$false; httpStatus=500; errorCode='BUSY_DATABASE_UNAVAILABLE'; error='Could not open the current BUSY company database.' }
        }

        $connection = $ctx.connection
        $isSqlServer = ([int]$ctx.dbType -eq 1)

        Ensure-OfflineSyncLedger -Connection $connection -IsSqlServer $isSqlServer

        $record = Get-OfflineSyncLedgerRecord `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -LocalId $LocalId.Trim() `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $record) {
            return @{ success=$false; httpStatus=404; errorCode='OFFLINE_SYNC_RECORD_NOT_FOUND'; error='No server-side synchronization record exists for this localId.' }
        }

        $status = ([string]$record.Status).Trim().ToUpperInvariant()
        if ([int]$record.VchType -in @(14,19)) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;errorCode='C257_REPAIR_DISABLED';error='Accounting Repair is unavailable; inspect the original BUSY posting. Never retry.'}
        }
        # C226 never allows a financial/stock mutation through the historical
        # Sale-specific Repair endpoint. Use type-aware Check BUSY only.
        if ([int]$record.VchType -in @(3,4,10,11)) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='C226_REPAIR_NOT_SUPPORTED';
                error='Repair BUSY is disabled for Return/Delivery/GRN; use type-specific Check BUSY.'}
        }
        # E19F2U: never reinterpret a Web Approval queue claim as a native
        # repair candidate. This endpoint must perform no native modification.
        if (([string]$record.Phase).Trim().StartsWith('WEB_APPROVAL', [System.StringComparison]::OrdinalIgnoreCase) -or
            $status -eq 'WEB_QUEUED') {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='WEB_APPROVAL_HANDOFF_NOT_NATIVE';nativeCreateAttempted=$false;
                error='This voucher belongs to Web Approval. Repair BUSY is unavailable; check the Web Approval queue and reconcile manually.'}
        }
        if ($status -eq 'SYNCED') {
            return @{
                success=$true
                repaired=$false
                alreadyProcessed=$true
                reconciliationStatus='SYNCED'
                localId=$LocalId.Trim()
                finalVchNo=([string]$record.FinalVchNo).Trim()
                finalVchCode=if ($null -ne $record.FinalVchCode) { [int]$record.FinalVchCode } else { $null }
                message='This transaction is already synchronized.'
            }
        }

        if ($status -ne 'REVIEW_REQUIRED') {
            return @{ success=$false; httpStatus=409; errorCode='OFFLINE_SYNC_NOT_IN_REVIEW'; error="This transaction is in server state '$status', not REVIEW_REQUIRED." }
        }

        # A normal user may repair only his/her own local transaction.
        $isAdmin = $false
        if (Get-Command Test-IsPermissionAdminUser -ErrorAction SilentlyContinue) {
            $isAdmin = Test-IsPermissionAdminUser -User $AuthResult.user
        }

        $activeUser = ([string]$AuthResult.user.name).Trim()
        $recordUser = ([string]$record.UserName).Trim()

        if (
            -not $isAdmin -and
            -not [string]::IsNullOrWhiteSpace($recordUser) -and
            -not $recordUser.Equals($activeUser, [System.StringComparison]::OrdinalIgnoreCase)
        ) {
            return @{ success=$false; httpStatus=403; errorCode='OFFLINE_REPAIR_USER_MISMATCH'; error='This local transaction belongs to another BUSY user.' }
        }

        $storedData = $null
        try { $storedData = ([string]$record.RequestPayload) | ConvertFrom-Json }
        catch {
            return @{ success=$false; reviewRequired=$true; httpStatus=409; errorCode='OFFLINE_REPAIR_PAYLOAD_INVALID'; error='The server cannot read the original local transaction payload.' }
        }

        if ($null -eq $storedData -or $null -eq $storedData.payload) {
            return @{ success=$false; reviewRequired=$true; httpStatus=409; errorCode='OFFLINE_REPAIR_PAYLOAD_MISSING'; error='The original local transaction payload is missing.' }
        }

        # C179 (test-only): a C176 Discount LOCAL voucher must NEVER reach
        # the legacy Modify-Voucher repair writer. That path builds accounting
        # from a default 'Sales' ledger and can change the Services income
        # ledger without a verified master-driven account override.
        # This is a fail-closed guard, not a reconciliation shortcut.
        # No SQL, COM, or sync-ledger writes occur in this branch.
        if ((Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode) -and
            [int]$record.VchType -eq 9 -and
            @($storedData.payload.billSundries | Where-Object {
                $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
            }).Count -gt 0) {
            return @{
                success=$false
                reviewRequired=$true
                httpStatus=409
                errorCode='C179_UNSAFE_LEGACY_REPAIR_BLOCKED'
                error=('C193 blocked legacy Repair BUSY for a native-master-driven LOCAL Sale. '+
                       'Repair cannot safely reproduce the selected company accounting. '+
                       'Preserve the record in REVIEW_REQUIRED. Correct native accounting through a '+
                       'separately verified BUSY21 modification, then use Check BUSY. '+
                       'Do not Sync, Repair, or recreate the voucher.')
            }
        }

        $candidateNo = ([string]$record.PostingVchNo).Trim()
        if ([string]::IsNullOrWhiteSpace($candidateNo)) {
            $candidateNo = ([string]$record.RequestedVchNo).Trim()
        }

        $expectedSeries = ([string]$record.VchSeries).Trim()
        $voucherDate = ''
        try { $voucherDate = ([string]$storedData.voucherDate).Trim() } catch {}
        if ([string]::IsNullOrWhiteSpace($voucherDate)) {
            try { $voucherDate = ([string]$storedData.payload.date).Trim() } catch {}
        }

        $header = Find-OfflinePostedVoucher `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -VchType ([int]$record.VchType) `
            -VchNo $candidateNo `
            -SeriesName $expectedSeries

        if ($null -eq $header) {
            $header = Find-OfflinePostedVoucher `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -VchType ([int]$record.VchType) `
                -VchNo $candidateNo
        }

        if ($null -eq $header) {
            return @{
                success=$false
                reviewRequired=$true
                httpStatus=409
                errorCode='OFFLINE_REPAIR_HEADER_NOT_FOUND'
                error="The BUSY voucher '$candidateNo' cannot be found. Repair was not attempted."
            }
        }

        # Before modifying anything, prove that this is the same voucher identity.
        $before = Test-OfflineVoucherIntegrity `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Header $header `
            -ExpectedPayload $storedData.payload `
            -VoucherDate $voucherDate `
            -ExpectedSeries $expectedSeries `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        $identitySafe = $true
        if (-not ([string]$before.actualParty).Trim().Equals(([string]$storedData.payload.party).Trim(), [System.StringComparison]::OrdinalIgnoreCase)) {
            $identitySafe = $false
        }
        if ((Get-OfflineSyncDateKey -Value $voucherDate) -ne ([string]$before.voucherDate).Trim()) {
            $identitySafe = $false
        }

        if (-not $identitySafe) {
            return @{
                success=$false
                reviewRequired=$true
                httpStatus=409
                errorCode='OFFLINE_REPAIR_IDENTITY_MISMATCH'
                error='Repair was blocked because the BUSY voucher party/date does not match the original local transaction.'
                diagnostics=$before
            }
        }

        $payload = Normalize-OfflineVoucherPostingPayload -Payload $storedData.payload
        $payload | Add-Member -MemberType NoteProperty -Name 'vchType' -Value 9 -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'vchNo' -Value ([string]$header.VchNo).Trim() -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'vchSeries' -Value $(if (-not [string]::IsNullOrWhiteSpace([string]$before.actualSeries)) { [string]$before.actualSeries } else { $expectedSeries }) -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'date' -Value $voucherDate -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'bridgeUserName' -Value $activeUser -Force

        # Re-run current permissions/salesman rules. Admins retain the explicit bypass.
        $accessResult = Invoke-OfflineVoucherCurrentAccessChecks `
            -AuthResult $AuthResult `
            -Payload $payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if (-not $accessResult.success) {
            return $accessResult
        }

        $payload = Normalize-OfflineVoucherPostingPayload -Payload $accessResult.data

        # Preserve the current BUSY approval state while repairing the line data.
        if (Get-Command Get-VoucherApprovalStateByIdentity -ErrorAction SilentlyContinue) {
            try {
                $approvalState = Get-VoucherApprovalStateByIdentity `
                    -VchType 9 `
                    -VchNo ([string]$payload.vchNo) `
                    -VchDate ([string]$payload.date) `
                    -VchSeries ([string]$payload.vchSeries) `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode

                if ($approvalState.success -and $approvalState.found) {
                    $payload | Add-Member -MemberType NoteProperty -Name 'preserveApprovalStatus' -Value ([int]$approvalState.approvalStatus) -Force
                    $payload | Add-Member -MemberType NoteProperty -Name 'preserveApprovedState' -Value ([int]$approvalState.approvalStatus -eq 1) -Force
                }
            }
            catch {}
        }

        Write-Host (
            "  [OFFLINE-REPAIR] localId={0} vchNo='{1}' series='{2}' normalizedItems={3}" -f `
            $LocalId.Trim(),
            [string]$payload.vchNo,
            [string]$payload.vchSeries,
            @($payload.items).Count
        ) -ForegroundColor Yellow

        $modifyResult = Modify-Voucher `
            -Data $payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $modifyResult -or $modifyResult.success -ne $true) {
            $message = if ($null -ne $modifyResult -and $modifyResult.error) { [string]$modifyResult.error } else { 'BUSY did not confirm the repair.' }

            [void](Set-OfflineSyncLedgerReviewRequired `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data @{ localId=$LocalId.Trim() } `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ErrorMessage "Repair attempt failed. $message")

            return @{ success=$false; reviewRequired=$true; httpStatus=409; errorCode='OFFLINE_REPAIR_MODIFY_FAILED'; error="Repair attempt failed. $message" }
        }

        # Re-read by exact voucher identity after Modify-Voucher.
        $afterHeader = Find-OfflinePostedVoucher `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -VchType 9 `
            -VchNo ([string]$payload.vchNo) `
            -SeriesName ([string]$payload.vchSeries)

        if ($null -eq $afterHeader) {
            $afterHeader = Find-OfflinePostedVoucher `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -VchType 9 `
                -VchNo ([string]$payload.vchNo)
        }

        if ($null -eq $afterHeader) {
            return @{ success=$false; reviewRequired=$true; httpStatus=409; errorCode='OFFLINE_REPAIR_RECHECK_NOT_FOUND'; error='BUSY accepted the repair call, but the voucher could not be re-read for verification.' }
        }

        $after = Test-OfflineVoucherIntegrity `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Header $afterHeader `
            -ExpectedPayload $payload `
            -VoucherDate $voucherDate `
            -ExpectedSeries ([string]$payload.vchSeries) `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if (-not $after.complete) {
            $reasonText = (@($after.reasons) -join ' ')
            if ([string]::IsNullOrWhiteSpace($reasonText)) { $reasonText = 'The repaired voucher still failed integrity verification.' }

            [void](Set-OfflineSyncLedgerReviewRequired `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data @{ localId=$LocalId.Trim() } `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ErrorMessage "Repair completed but verification still failed. $reasonText")

            return @{
                success=$false
                reviewRequired=$true
                httpStatus=409
                errorCode='OFFLINE_REPAIR_VERIFY_FAILED'
                error="Repair completed but verification still failed. $reasonText"
                diagnostics=$after
            }
        }

        $finalCode = 0
        try { $finalCode = [int]$after.vchCode } catch {}

        [void](Set-OfflineSyncLedgerSynced `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data @{ localId=$LocalId.Trim() } `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ExpectedStatus 'REVIEW_REQUIRED' `
            -FinalVchNo ([string]$after.vchNo).Trim() `
            -FinalVchCode $finalCode `
            -WarningMessage 'Existing BUSY voucher was repaired from the original local payload and verified.')

        return @{
            success=$true
            repaired=$true
            reconciliationStatus='SYNCED'
            localId=$LocalId.Trim()
            finalVchNo=([string]$after.vchNo).Trim()
            finalVchCode=if ($finalCode -gt 0) { $finalCode } else { $null }
            message='Existing BUSY voucher was repaired and verified successfully.'
            diagnostics=$after
        }
    }
    catch {
        return @{ success=$false; reviewRequired=$true; httpStatus=500; errorCode='OFFLINE_REPAIR_FAILED'; error=$_.Exception.Message }
    }
    finally {
        if ($null -ne $connection) {
            try { $connection.Close() } catch {}
            try { $connection.Dispose() } catch {}
        }
    }
}

function Invoke-OfflineVoucherCurrentAccessChecks {
    param(
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)]$Payload,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    $isAdmin = $false
    if (Get-Command Test-IsPermissionAdminUser -ErrorAction SilentlyContinue) {
        $isAdmin = Test-IsPermissionAdminUser -User $AuthResult.user
    }

    # Keep the existing Salesman business helper in the same flow. For admins
    # its current implementation already bypasses assignment restrictions.
    if (Get-Command Apply-SalesmanAssignmentToVoucherData -ErrorAction SilentlyContinue) {
        $salesmanCheck = Apply-SalesmanAssignmentToVoucherData `
            -AuthResult $AuthResult `
            -Data $Payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -RequireAuth $true

        if (-not $salesmanCheck.success) {
            return @{
                success = $false
                httpStatus = 500
                errorCode = 'SALESMAN_VALIDATION_FAILED'
                error = if ($salesmanCheck.error) { [string]$salesmanCheck.error } else { 'Could not validate Salesman assignment.' }
            }
        }

        if (-not $salesmanCheck.allowed) {
            return @{
                success = $false
                httpStatus = 403
                errorCode = if ($salesmanCheck.errorCode) { [string]$salesmanCheck.errorCode } else { 'SALESMAN_ACCESS_DENIED' }
                error = if ($salesmanCheck.error) { [string]$salesmanCheck.error } else { 'Salesman access denied.' }
            }
        }

        if ($null -ne $salesmanCheck.data) {
            $Payload = $salesmanCheck.data
        }
    }

    # The user asked not to apply normal permission restrictions to
    # superuser/admin accounts. Existing LIVE behavior already gives admins a
    # bypass; we make that explicit here and still let Create-Voucher perform
    # normal BUSY/business validation.
    if ($isAdmin) {
        return @{ success = $true; data = $Payload; adminBypass = $true }
    }

    if (Get-Command Test-VoucherPartyAccountAccess -ErrorAction SilentlyContinue) {
        $partyCheck = Test-VoucherPartyAccountAccess `
            -AuthResult $AuthResult `
            -Data $Payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -RequireAuth $true

        if (-not $partyCheck.success) {
            return @{ success = $false; httpStatus = 500; errorCode = 'PARTY_ACCOUNT_VALIDATION_FAILED'; error = if ($partyCheck.error) { [string]$partyCheck.error } else { 'Could not validate Party Account Access.' } }
        }

        if (-not $partyCheck.allowed) {
            return @{ success = $false; httpStatus = 403; errorCode = 'PARTY_ACCOUNT_ACCESS_DENIED'; error = 'The selected Party/account is not allowed for this user and voucher type.'; deniedAccounts = @($partyCheck.deniedAccounts) }
        }
    }

    if (Get-Command Test-VoucherDebitCreditAccountAccess -ErrorAction SilentlyContinue) {
        $dcCheck = Test-VoucherDebitCreditAccountAccess `
            -AuthResult $AuthResult `
            -Data $Payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -RequireAuth $true

        if (-not $dcCheck.success) {
            return @{ success = $false; httpStatus = 500; errorCode = 'ACCOUNT_SIDE_ACCESS_VALIDATION_FAILED'; error = if ($dcCheck.error) { [string]$dcCheck.error } else { 'Could not validate Debit/Credit Account Access.' } }
        }

        if (-not $dcCheck.allowed) {
            return @{ success = $false; httpStatus = 403; errorCode = 'ACCOUNT_SIDE_ACCESS_DENIED'; error = 'One or more accounts are not allowed for their Debit/Credit side.'; deniedAccounts = @($dcCheck.deniedAccounts) }
        }
    }

    if (Get-Command Test-VoucherItemGroupAccess -ErrorAction SilentlyContinue) {
        $itemCheck = Test-VoucherItemGroupAccess `
            -AuthResult $AuthResult `
            -Data $Payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -RequireAuth $true

        if (-not $itemCheck.success) {
            return @{ success = $false; httpStatus = 500; errorCode = 'ITEM_GROUP_ACCESS_VALIDATION_FAILED'; error = if ($itemCheck.error) { [string]$itemCheck.error } else { 'Could not validate Item Group Access.' } }
        }

        if (-not $itemCheck.allowed) {
            return @{ success = $false; httpStatus = 403; errorCode = 'ITEM_GROUP_ACCESS_DENIED'; error = 'One or more Items are outside the Item Group branches allowed for this user and voucher type.'; deniedItems = @($itemCheck.deniedItems) }
        }
    }

    return @{ success = $true; data = $Payload; adminBypass = $false }
}

# -----------------------------------------------------------------------------
# Main orchestration function called by routes.ps1
# -----------------------------------------------------------------------------

# E19F1: Read the CURRENT authenticated company approval policy; never infer NONE.
# This is informational for the GET route and authoritative for the sync guard.
# No COM calls, voucher creation, or approval submissions happen here.
function Get-OfflineSaleApprovalPolicyE19F1 {
    param(
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )

    if (-not (Get-Command Get-VoucherApprovalConfig -CommandType Function -ErrorAction SilentlyContinue)) {
        return @{ success=$false; httpStatus=503;
            errorCode='OFFLINE_APPROVAL_CONFIG_NOT_LOADED';
            error='Current BUSY Sale approval settings could not be verified.' }
    }

    try {
        $config = Get-VoucherApprovalConfig -VchType 9 -InstanceId $InstanceId -CompanyCode $CompanyCode
    }
    catch {
        return @{ success=$false; httpStatus=503;
            errorCode='OFFLINE_APPROVAL_CONFIG_READ_FAILED';
            error='Current BUSY Sale approval settings could not be read.' }
    }

    if ($null -eq $config -or -not $config.success -or $null -eq $config.data) {
        return @{ success=$false; httpStatus=503;
            errorCode='OFFLINE_APPROVAL_CONFIG_READ_FAILED';
            error='Current BUSY Sale approval settings are unavailable.' }
    }

    # Explicit 0 is a valid value. Missing, null, nonnumeric and unknown values
    # must NEVER silently fall back to No Approval.
    $rawMode = Get-OfflineSyncPropertyValue -Object $config.data -Names @('approval_mode_value') -DefaultValue $null
    $mode = -1
    if ($null -eq $rawMode -or
        -not [int]::TryParse(([string]$rawMode).Trim(), [ref]$mode) -or
        $mode -notin @(0,1,2,3)) {
        return @{ success=$false; httpStatus=409;
            errorCode='OFFLINE_APPROVAL_MODE_UNVERIFIED';
            error='BUSY Sale approval mode is missing or invalid. Native posting refused.' }
    }

    $names = @('NONE','BUSY','WEB','BOTH')
    return @{
        success = $true
        vchType = 9
        approvalModeValue = $mode
        approvalMode = $names[$mode]
        capturedAtUtc = ([datetime]::UtcNow.ToString('o'))
        currentCompanyVerified = $true
        directNativeSyncAllowed = ($mode -in @(0,1))
        requiresWebApproval = ($mode -in @(2,3))
        # Live Web Approval exists, but a separate idempotent LOCAL handoff is
        # not yet implemented or authorized by E19F1.
        offlineWebHandoffEnabled = $false
    }
}

# E19F2: Web Approval handoff is separate from native BUSY posting.
# Authenticated company/user is supplied by the Main route, never by the browser.
function Get-OfflineWebApprovalStateE19F2 {
    param(
        [Parameter(Mandatory=$true)][string]$LocalId,
        [Parameter(Mandatory=$true)][string]$UserName,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    $parsed = [guid]::Empty
    if (-not [guid]::TryParse($LocalId, [ref]$parsed)) {
        return @{success=$false; httpStatus=400; errorCode='INVALID_LOCAL_GUID';error='A GUID localId is required for Web Approval.'}
    }
    if (-not (Get-Command Get-WebApprovalFiscalDbContext -CommandType Function -ErrorAction SilentlyContinue)) {
        return @{success=$false;httpStatus=503;errorCode='WEB_APPROVAL_STORAGE_NOT_LOADED';error='Web Approval storage is unavailable.'}
    }
    $ctx = $null
    try {
        $ctx = Get-WebApprovalFiscalDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        $row = Get-WebApprovalExistingSubmission -Context $ctx -Id $parsed.ToString()
        if ($null -eq $row) { return @{success=$true;exists=$false;localId=$parsed.ToString()} }
        if (-not ([string]$row.submittedBy).Trim().Equals($UserName.Trim(), [System.StringComparison]::OrdinalIgnoreCase)) {
            return @{success=$false;httpStatus=409;errorCode='WEB_APPROVAL_OWNER_MISMATCH';error='This approval identity belongs to another authenticated user.'}
        }
        return @{success=$true;exists=$true;localId=$parsed.ToString();
            webApprovalId=$parsed.ToString();
            webApprovalReference=('WA-'+$parsed.ToString('N').Substring(0,8).ToUpperInvariant());
            approvalStatus=[string]$row.approvalStatus;
            syncStatus=[string]$row.syncStatus;
            payloadHash=[string]$row.payloadHash}
    }
    catch {
        return @{success=$false;httpStatus=503;errorCode='WEB_APPROVAL_LOOKUP_FAILED';error='Could not verify whether this local voucher already entered Web Approval.'}
    }
    finally { if ($null -ne $ctx) { Close-WebApprovalDbContext -Context $ctx } }
}

function Set-OfflineWebApprovalLedgerStateE19F2 {
    param(
        [Parameter(Mandatory=$true)]$Connection,
        [Parameter(Mandatory=$true)][bool]$IsSqlServer,
        [Parameter(Mandatory=$true)][string]$LocalId,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode,
        [Parameter(Mandatory=$true)][string]$ProcessingToken,
        [ValidateSet('WEB_QUEUED','REVIEW_REQUIRED')][string]$NewStatus,
        [string]$ErrorMessage = ''
    )
    $phase = if ($NewStatus -eq 'WEB_QUEUED') {'WEB_APPROVAL_QUEUED'} else {'WEB_APPROVAL_REVIEW'}
    $sql = @"
UPDATE [$script:OfflineSyncLedgerTable]
SET [Status]=@Status,[Phase]=@Phase,[ProcessingToken]=NULL,
    [CanRetry]=0,[ErrorMessage]=@ErrorMessage,[UpdatedAt]=@UpdatedAt
WHERE [LocalId]=@LocalId AND [InstanceId]=@InstanceId AND [CompanyCode]=@CompanyCode
  AND [Status]='PROCESSING' AND [ProcessingToken]=@ProcessingToken
"@
    $safeMessage = if ($ErrorMessage) { [string]$ErrorMessage } else { $null }
    return Invoke-OfflineSyncNonQuery -Connection $Connection -IsSqlServer $IsSqlServer -Sql $sql -Parameters @{
        Status=$NewStatus;Phase=$phase;ErrorMessage=$safeMessage;
        UpdatedAt=Get-Date;LocalId=$LocalId;InstanceId=$InstanceId;
        CompanyCode=$CompanyCode;ProcessingToken=$ProcessingToken
    }
}

# Atomic reservation: the FIRST ledger INSERT is already tagged Web Approval.
# A crash at any point can never leave an ordinary native-retryable VALIDATING row.
function Add-OfflineWebApprovalLedgerReservationE19F2 {
    param(
        [Parameter(Mandatory=$true)]$Connection,
        [Parameter(Mandatory=$true)][bool]$IsSqlServer,
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode,
        [Parameter(Mandatory=$true)][string]$UserName,
        [Parameter(Mandatory=$true)][string]$RequestHash,
        [Parameter(Mandatory=$true)][string]$ProcessingToken
    )
    $sql=@"
INSERT INTO [$script:OfflineSyncLedgerTable]
([LocalId],[InstanceId],[CompanyCode],[UserName],[VchType],[VchSeries],
 [RequestedVchNo],[Status],[Phase],[ProcessingToken],[RequestHash],
 [RequestPayload],[CanRetry],[AttemptCount],[CreatedAt],[UpdatedAt])
VALUES (@LocalId,@InstanceId,@CompanyCode,@UserName,9,@VchSeries,
 @RequestedVchNo,'PROCESSING','WEB_APPROVAL_HANDOFF',@ProcessingToken,@RequestHash,
 @RequestPayload,0,1,@CreatedAt,@UpdatedAt)
"@
    $now=Get-Date
    return Invoke-OfflineSyncNonQuery -Connection $Connection -IsSqlServer $IsSqlServer -Sql $sql -Parameters @{
        LocalId=([string]$Data.localId).Trim();InstanceId=$InstanceId;CompanyCode=$CompanyCode;
        UserName=$UserName;VchSeries=([string]$Data.requestedVchSeries).Trim();
        RequestedVchNo=([string]$Data.requestedVchNo).Trim();
        ProcessingToken=$ProcessingToken;RequestHash=$RequestHash;
        RequestPayload=($Data | ConvertTo-Json -Depth 100 -Compress);
        CreatedAt=$now;UpdatedAt=$now
    }
}

function Invoke-OfflineSaleWebApprovalHandoffE19F2 {
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    $userName=([string]$AuthResult.user.name).Trim()
    if (-not $userName) {return @{success=$false;httpStatus=401;errorCode='AUTH_REQUIRED';error='BUSY login is required.'}}
    $localId=([string]$Data.localId).Trim()
    $guid=[guid]::Empty
    if (-not [guid]::TryParse($localId,[ref]$guid)) {
        return @{success=$false;httpStatus=400;errorCode='INVALID_LOCAL_GUID';error='Only immutable GUID local voucher identities can enter Web Approval.'}
    }
    $localId=$guid.ToString()
    if (([string]$Data.localId).Trim() -cne $localId) {
        return @{success=$false;httpStatus=400;errorCode='NONCANONICAL_LOCAL_GUID';error='localId must use the original canonical UUID format.'}
    }
    # Require scope hints to EXACTLY match the authenticated server context.
    # They never select the database; they only prevent stale-tab cross-company
    # posting while the global browser token changes.
    $clientInstance=([string]$Data.instanceId).Trim()
    $clientCompany=([string]$Data.companyCode).Trim()
    $claimedUser=([string]$Data.userName).Trim()
    if (-not $clientInstance -or -not $clientCompany -or -not $claimedUser -or
        -not $clientInstance.Equals($InstanceId,[System.StringComparison]::OrdinalIgnoreCase) -or
        -not $clientCompany.Equals($CompanyCode,[System.StringComparison]::OrdinalIgnoreCase) -or
        -not $claimedUser.Equals($userName,[System.StringComparison]::OrdinalIgnoreCase)) {
        return @{success=$false;httpStatus=403;errorCode='LOCAL_SCOPE_MISMATCH';error='Local voucher does not match the active verified BUSY instance, company and user.'}
    }
    $validation=Test-OfflineVoucherSyncRequest -Data $Data
    if (-not $validation.success) {return $validation}
    $policy=Get-OfflineSaleApprovalPolicyE19F1 -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $policy.success) {return $policy}
    if ([int]$policy.approvalModeValue -notin @(2,3)) {
        return @{success=$false;httpStatus=409;errorCode='WEB_APPROVAL_MODE_NOT_ACTIVE';error='The current authoritative Sale policy does not require Web Approval. No submission was created.'}
    }
    $requestHash=Get-OfflineSyncRequestHash -Data $Data
    $prior=Get-OfflineWebApprovalStateE19F2 -LocalId $localId -UserName $userName -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $prior.success) {return $prior}

    $ctx=$null
    $connection=$null
    $token=[guid]::NewGuid().ToString('N')
    $claimed=$false
    $ledgerRow=$null
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection) {throw 'Current company database unavailable.'}
        $connection=$ctx.connection
        $isSqlServer=([int]$ctx.dbType -eq 1)
        Ensure-OfflineSyncLedger -Connection $connection -IsSqlServer $isSqlServer
        $ledgerRow=Get-OfflineSyncLedgerRecord -Connection $connection -IsSqlServer $isSqlServer `
            -LocalId $localId -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -ne $ledgerRow) {
            $ledgerHash=([string]$ledgerRow.RequestHash).Trim()
            $ledgerUser=([string]$ledgerRow.UserName).Trim()
            if ($ledgerHash -ne $requestHash -or -not $ledgerUser.Equals($userName,[System.StringComparison]::OrdinalIgnoreCase)) {
                return @{success=$false;httpStatus=409;errorCode='LOCAL_IDENTITY_CONFLICT';error='Existing native/approval ledger identity differs from this request. Manual review required.'}
            }
            if ($prior.exists -and ([string]$ledgerRow.Phase).StartsWith('WEB_APPROVAL')) {
                return @{success=$true;queuedForWebApproval=$true;duplicate=$true;
                    webApprovalId=$prior.webApprovalId;webApprovalReference=$prior.webApprovalReference;
                    approvalStatus=$prior.approvalStatus;syncStatus=$prior.syncStatus;
                    nativeCreateAttempted=$false;localId=$localId}
            }
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='LOCAL_NATIVE_LEDGER_ALREADY_USED';
                error='This local identity has an existing native synchronization or unresolved handoff ledger. No Web Approval submission was attempted.'}
        }
        if ($prior.exists) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='WEB_QUEUE_WITHOUT_LEDGER';error='Web Approval already contains this identity but no matching offline ledger exists. Check the approval record before proceeding.'}
        }

        # Preflight BEFORE reserving the irreversible cross-workflow identity.
        $role=Get-WebApprovalUserRole -UserName $userName -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $role.success) {return @{success=$false;httpStatus=503;errorCode='WEB_ROLE_UNAVAILABLE';error='Current Web Approval role could not be verified.'}}
        if ([int]$role.data.role -ne $script:WebApprovalRoleSalesman) {
            return @{success=$false;httpStatus=403;errorCode='WEB_SALESMAN_REQUIRED';error='LIVE Web Approval requires this account to have the SALESMAN workflow role.'}
        }
        $managers=Get-WebApprovalManagersForSalesman -SalesmanUserName $userName -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $managers.success -or @($managers.data.managers | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -eq 0) {
            return @{success=$false;httpStatus=409;errorCode='WEB_MANAGERS_REQUIRED';error='At least one assigned Sales Manager is required.'}
        }
        $location=Get-WebApprovalSubmissionLocation -Data $Data -MaximumAccuracyMetres 150 -EnforceMaximumAccuracy $false
        if (-not $location.success) {return $location}

        # E19F2U: Mirror LIVE's mandatory BUSY Salesman lookup BEFORE any
        # cross-workflow ledger reservation. An unassigned SALES-role user
        # must receive a deterministic permission denial, not a durable
        # REVIEW_REQUIRED ledger that falsely implies a posting attempt.
        if (-not (Get-Command Get-SalesmanAssignmentForAuthUser -CommandType Function -ErrorAction SilentlyContinue) -or
            -not (Get-Command Resolve-LiveSalesmanMaster -CommandType Function -ErrorAction SilentlyContinue)) {
            return @{success=$false;httpStatus=503;errorCode='WEB_SALESMAN_PREFLIGHT_UNAVAILABLE';
                error='BUSY Salesman assignment verification is unavailable. Web Approval was not attempted.'}
        }
        $assigned=Get-SalesmanAssignmentForAuthUser -AuthResult $AuthResult -VchType 9 `
            -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
        if (-not $assigned.success) {
            return @{success=$false;httpStatus=503;errorCode='WEB_APPROVAL_SALESMAN_ASSIGNMENT_READ_FAILED';
                error='Could not verify this BUSY user Salesman assignment. Web Approval was not attempted.'}
        }
        if ($null -eq $assigned.assignment) {
            return @{success=$false;httpStatus=403;errorCode='WEB_APPROVAL_SALESMAN_ASSIGNMENT_REQUIRED';
                error='A BUSY Salesman must be assigned to the signed-in user for Sales vouchers before Web Approval submission. Web Approval was not attempted.'}
        }
        $nativeSalesman=Resolve-LiveSalesmanMaster -Code ([int]$assigned.assignment.code) `
            -Name ([string]$assigned.assignment.name) -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $nativeSalesman.success) {
            return @{success=$false;httpStatus=503;errorCode='WEB_APPROVAL_SALESMAN_MASTER_READ_FAILED';
                error='Assigned BUSY Salesman master could not be verified. Web Approval was not attempted.'}
        }
        if (-not $nativeSalesman.found) {
            return @{success=$false;httpStatus=409;errorCode='WEB_APPROVAL_SALESMAN_ASSIGNMENT_INVALID';
                error='Assigned BUSY Salesman no longer exists. Ask an administrator to update the assignment. No approval submission was attempted.'}
        }

        $payload=Copy-OfflineSyncObject -Object $Data.payload
        $payload | Add-Member -MemberType NoteProperty -Name 'vchType' -Value 9 -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'vchSeries' -Value ([string]$validation.series) -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'date' -Value ([string]$validation.voucherDate) -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'bridgeUserName' -Value $userName -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'clientRequestId' -Value $localId -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'location' -Value $Data.location -Force
        $access=Invoke-OfflineVoucherCurrentAccessChecks -AuthResult $AuthResult -Payload $payload `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $access.success) {return $access}
        $payload=Normalize-OfflineVoucherPostingPayload -Payload $access.data

        # Claim the SAME native idempotency ledger used by /sync. This makes a
        # concurrent native create and approval submission mutually exclusive.
        try {
            $reservation=Add-OfflineWebApprovalLedgerReservationE19F2 -Connection $connection -IsSqlServer $isSqlServer `
                -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode -UserName $userName `
                -RequestHash $requestHash -ProcessingToken $token
            if ([int]$reservation -ne 1) {throw 'Web Approval ledger reservation did not insert exactly one identity.'}
            $claimed=$true
        }
        catch {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='WEB_HANDOFF_IDENTITY_CLAIM_CONFLICT';error='Another native or Web Approval operation claimed this voucher identity. Review its result before retrying.'}
        }

        # Reuses LIVE's role/assignment/manager checks and its atomic Web
        # Approval + action + notification transaction. NO Create-Voucher call.
        $routing=Invoke-WebApprovalVoucherCreateRouting -AuthResult $AuthResult -Data $payload `
            -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
        if (-not $routing.handled -or -not $routing.success -or -not $routing.result.success -or
            -not $routing.result.queuedForWebApproval) {
            $details='Web Approval was not confirmed by the LIVE routing service.'
            if ($null -ne $routing.result -and $routing.result.error) {$details=[string]$routing.result.error}
            [void](Set-OfflineWebApprovalLedgerStateE19F2 -Connection $connection -IsSqlServer $isSqlServer `
                -LocalId $localId -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -ProcessingToken $token -NewStatus 'REVIEW_REQUIRED' -ErrorMessage $details)
            return @{success=$false;httpStatus=409;reviewRequired=$true;nativeCreateAttempted=$false;
                errorCode='WEB_APPROVAL_HANDOFF_UNCONFIRMED';error=$details}
        }
        $committed=Set-OfflineWebApprovalLedgerStateE19F2 -Connection $connection -IsSqlServer $isSqlServer `
            -LocalId $localId -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ProcessingToken $token -NewStatus 'WEB_QUEUED'
        if ([int]$committed -ne 1) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;nativeCreateAttempted=$false;
                webApprovalId=[string]$routing.result.webApprovalId;
                errorCode='WEB_QUEUE_LEDGER_ACK_UNCERTAIN';
                error='Web Approval accepted the voucher, but the offline ledger acknowledgement was not saved. Use Check Web Approval. Do not resubmit.'}
        }
        return @{success=$true;queuedForWebApproval=$true;duplicate=[bool]$routing.result.duplicate;
            localId=$localId;webApprovalId=[string]$routing.result.webApprovalId;
            webApprovalReference=[string]$routing.result.webApprovalReference;
            approvalStatus=[string]$routing.result.approvalStatus;
            syncStatus=[string]$routing.result.syncStatus;
            nativeCreateAttempted=$false;
            message='LOCAL Sale queued for Web Approval. No native BUSY voucher created.'}
    }
    catch {
        if ($claimed) {
            try {
                [void](Set-OfflineWebApprovalLedgerStateE19F2 -Connection $connection `
                    -IsSqlServer ([int]$ctx.dbType -eq 1) -LocalId $localId -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode -ProcessingToken $token -NewStatus 'REVIEW_REQUIRED' `
                    -ErrorMessage 'Web Approval handoff encountered an unknown outcome; investigate by localId.')
            } catch {}
        }
        return @{success=$false;httpStatus=503;reviewRequired=[bool]$claimed;nativeCreateAttempted=$false;
            errorCode='WEB_HANDOFF_UNCERTAIN';
            error='Web Approval submission could not be verified. Do not resubmit without checking the approval queue.'}
    }
    finally {
        if ($null -ne $connection) {try {$connection.Close()}catch{};try {$connection.Dispose()}catch{}}
    }
}

function Invoke-OfflineVoucherSync {
    param(
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    # C257: independent native accounting writer.
    if ([int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0) -in @(14,19)) {
        return Invoke-C257AccountingSync -Data $Data -AuthResult $AuthResult -InstanceId $InstanceId -CompanyCode $CompanyCode
    }

    # C226: separate manual-only Return, Delivery and GRN one-attempt path.
    # Never send these types through Sale/Purchase or Order/Quotation writers.
    if ([int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0) -in @(3,4,10,11)) {
        return Invoke-OfflineNewDocumentSyncC226 -Data $Data -AuthResult $AuthResult `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
    }

    # E12 native-company Purchase path; Sale remains unchanged.
    if ([int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0) -eq 2) {
        return Invoke-OfflinePurchaseFastTrackE5 -Data $Data -AuthResult $AuthResult `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
    }

    # C212 dedicated non-financial document writer. Orders/Quotations never
    # fall through to the Sale writer or inherit its accounting assumptions.
    if ([int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0) -in @(12,13,26,27)) {
        return Invoke-OfflineDocumentSyncC212 -Data $Data -AuthResult $AuthResult `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
    }

    $validation = Test-OfflineVoucherSyncRequest -Data $Data
    if (-not $validation.success) {
        return $validation
    }

    if (
        $null -eq $AuthResult -or
        $null -eq $AuthResult.user -or
        [string]::IsNullOrWhiteSpace([string]$AuthResult.user.name)
    ) {
        return @{
            success = $false
            httpStatus = 401
            errorCode = 'AUTH_REQUIRED'
            error = 'An authenticated BUSY user is required to synchronize a local voucher.'
        }
    }

    if ([string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode)) {
        return @{
            success = $false
            httpStatus = 400
            errorCode = 'BUSY_CONTEXT_REQUIRED'
            error = 'Current BUSY instance and company are required.'
        }
    }

    $userName = ([string]$AuthResult.user.name).Trim()
    $requestHash = Get-OfflineSyncRequestHash -Data $Data
    $processingToken = [guid]::NewGuid().ToString('N')

    $ctx = $null
    $connection = $null
    $isSqlServer = $false
    $ledgerClaimed = $false
    $nativeReadConnection = $null

    try {
        if (-not (Get-Command Get-BusyCloudFastConfigDbContext -ErrorAction SilentlyContinue)) {
            return @{
                success = $false
                httpStatus = 500
                errorCode = 'OFFLINE_SYNC_DB_RESOLVER_NOT_LOADED'
                error = 'Direct BUSY company database resolver is not loaded.'
            }
        }

        $ctx = Get-BusyCloudFastConfigDbContext `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return @{
                success = $false
                httpStatus = 500
                errorCode = 'BUSY_DATABASE_UNAVAILABLE'
                error = 'Could not open the current BUSY company database.'
            }
        }

        $connection = $ctx.connection
        $isSqlServer = ([int]$ctx.dbType -eq 1)

        # C176: test-only fail-closed fiscal gate BEFORE creation/claiming of
        # any LOCAL sync ledger record. Never stage test voucher in another DB.
        if (([string]$Data.payload.narration).Trim() -ceq 'C176-LOCAL-DISCOUNT-COM-TEST') {
            if ($InstanceId -cne 'instance_2' -or $CompanyCode -cne 'Comp0005' -or
                -not $isSqlServer -or ([string]$connection.Database) -cne 'BusyComp0005_db12026') {
                return @{success=$false;created=$false;httpStatus=409;
                    errorCode='C176_WRONG_FISCAL_CONTEXT';
                    error='C176 LOCAL Discount experiment is restricted to instance_2/Comp0005 fiscal DB 2026. No sync ledger or native voucher created.'}
            }
        }

        Ensure-OfflineSyncLedger `
            -Connection $connection `
            -IsSqlServer $isSqlServer

        $record = Get-OfflineSyncLedgerRecord `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -LocalId ([string]$Data.localId).Trim() `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        # E19F2: never use this permanent localId to create a native voucher
        # once it has been reserved for Web Approval, regardless of later policy
        # changes, expired UI state, or a second browser tab.
        if ($null -ne $record -and (
            ([string]$record.Phase).StartsWith('WEB_APPROVAL') -or
            ([string]$record.Status) -eq 'WEB_QUEUED')) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;
                errorCode='LOCAL_ID_RESERVED_FOR_WEB_APPROVAL';
                error='This local voucher identity belongs to Web Approval. Native sync is forbidden. Check its approval record.';
                nativeCreateAttempted=$false}
        }
        if ($null -eq $record) {
            $webState=Get-OfflineWebApprovalStateE19F2 -LocalId ([string]$Data.localId).Trim() `
                -UserName $userName -InstanceId $InstanceId -CompanyCode $CompanyCode
            if (-not $webState.success) {return $webState}
            if ($webState.exists) {
                return @{success=$false;httpStatus=409;reviewRequired=$true;
                    errorCode='LOCAL_WEB_APPROVAL_ALREADY_EXISTS';
                    error='A Web Approval request already exists for this local ID. Never create a second native voucher.';
                    nativeCreateAttempted=$false}
            }
        }

        if ($null -eq $record) {
            try {
                [void](Add-OfflineSyncLedgerRecord `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Data $Data `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -UserName $userName `
                    -RequestHash $requestHash `
                    -ProcessingToken $processingToken)

                $ledgerClaimed = $true
            }
            catch {
                # Most commonly this is a unique-key race. Re-read and treat it
                # exactly like any other existing idempotency record.
                $record = Get-OfflineSyncLedgerRecord `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -LocalId ([string]$Data.localId).Trim() `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode

                if ($null -eq $record) {
                    throw
                }
            }
        }

        if (-not $ledgerClaimed) {
            $claim = Claim-OfflineSyncExistingRecord `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Record $record `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -RequestHash $requestHash `
                -ProcessingToken $processingToken

            if ($claim.success -and $claim.alreadyProcessed) {
                return $claim
            }

            if (-not $claim.success -and $claim.stalePosting) {
                # Safe crash recovery: if the previous attempt had already
                # entered POSTING_TO_BUSY, first look for the exact candidate
                # voucher before refusing a retry.
                $postingNo = ([string]$record.PostingVchNo).Trim()
                $series = ([string]$record.VchSeries).Trim()

                if (-not [string]::IsNullOrWhiteSpace($postingNo)) {
                    $found = Find-OfflinePostedVoucher `
                        -Connection $connection `
                        -IsSqlServer $isSqlServer `
                        -VchType ([int]$record.VchType) `
                        -VchNo $postingNo `
                        -SeriesName $series

                    if ($null -ne $found) {
                        $foundCode = 0
                        try { $foundCode = [int]$found.VchCode } catch {}

                        # A Tran1 header alone is not enough. A partially-created
                        # BUSY voucher can have a header while its item lines / amount
                        # are missing. Verify the full voucher before marking SYNCED.
                        $integrity = Test-OfflineVoucherIntegrity `
                            -Connection $connection `
                            -IsSqlServer $isSqlServer `
                            -Header $found `
                            -ExpectedPayload $Data.payload `
                            -VoucherDate ([string]$validation.voucherDate) `
                            -ExpectedSeries $series `
                            -InstanceId $InstanceId `
                            -CompanyCode $CompanyCode

                        if ($integrity.complete -eq $true) {
                            [void](Set-OfflineSyncLedgerSynced `
                                -Connection $connection `
                                -IsSqlServer $isSqlServer `
                                -Data $Data `
                                -InstanceId $InstanceId `
                                -CompanyCode $CompanyCode `
                                -ExpectedStatus 'PROCESSING' `
                                -ProcessingToken ([string]$record.ProcessingToken) `
                                -FinalVchNo ([string]$found.VchNo).Trim() `
                                -FinalVchCode $foundCode `
                                -WarningMessage 'Recovered after an interrupted synchronization. BUSY voucher contents were verified before returning success.')

                            return @{
                                success = $true
                                alreadyProcessed = $true
                                recovered = $true
                                localId = ([string]$Data.localId).Trim()
                                finalVchNo = ([string]$found.VchNo).Trim()
                                finalVchCode = if ($foundCode -gt 0) { $foundCode } else { $null }
                                syncedAt = (Get-Date).ToString('o')
                                warning = 'Recovered a previously created BUSY voucher after an interrupted synchronization.'
                                diagnostics = $integrity
                            }
                        }

                        $reasonText = (@($integrity.reasons) -join ' ')
                        $message = "A previous synchronization created BUSY voucher '$postingNo', but its contents are incomplete or do not match the local transaction. $reasonText"

                        [void](Set-OfflineSyncLedgerReviewRequired `
                            -Connection $connection `
                            -IsSqlServer $isSqlServer `
                            -Data $Data `
                            -InstanceId $InstanceId `
                            -CompanyCode $CompanyCode `
                            -ErrorMessage $message)

                        return @{
                            success = $false
                            conflict = $true
                            reviewRequired = $true
                            httpStatus = 409
                            errorCode = 'OFFLINE_SYNC_REVIEW_INTEGRITY_MISMATCH'
                            error = $message
                            diagnostics = $integrity
                        }
                    }
                }

                $message = 'A previous synchronization stopped while BUSY creation may have been in progress. No automatic second create will be attempted. Reconciliation is required.'

                [void](Set-OfflineSyncLedgerReviewRequired `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Data $Data `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -ErrorMessage $message)

                return @{
                    success = $false
                    conflict = $true
                    reviewRequired = $true
                    httpStatus = 409
                    errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
                    error = $message
                }
            }

            if (-not $claim.success) {
                return $claim
            }

            $ledgerClaimed = $true
        }

        # -----------------------------------------------------------------
        # Build a fresh posting payload from the immutable local snapshot.
        # -----------------------------------------------------------------
        $payload = Copy-OfflineSyncObject -Object $Data.payload

        $payload | Add-Member `
            -MemberType NoteProperty `
            -Name 'vchType' `
            -Value 9 `
            -Force

        $payload | Add-Member `
            -MemberType NoteProperty `
            -Name 'vchSeries' `
            -Value ([string]$validation.series) `
            -Force

        $payload | Add-Member `
            -MemberType NoteProperty `
            -Name 'date' `
            -Value ([string]$validation.voucherDate) `
            -Force

        $payload | Add-Member `
            -MemberType NoteProperty `
            -Name 'bridgeUserName' `
            -Value $userName `
            -Force

        # Current access checks. Admin/superuser permission restrictions are
        # intentionally bypassed; normal users are revalidated against current
        # server-side permissions at sync time.
        $accessResult = Invoke-OfflineVoucherCurrentAccessChecks `
            -AuthResult $AuthResult `
            -Payload $payload `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if (-not $accessResult.success) {
            [void](Set-OfflineSyncLedgerFailed `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage ([string]$accessResult.error) `
                -CanRetry $true)

            return $accessResult
        }

        $payload = Normalize-OfflineVoucherPostingPayload `
            -Payload $accessResult.data

        # E19F1: resolve the current authenticated company approval policy
        # before numbering or the native Create-Voucher boundary. No fallback
        # to mode NONE is permitted when the policy resolver fails.
        $approval = Get-OfflineSaleApprovalPolicyE19F1 -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $approval.success) {
            [void](Set-OfflineSyncLedgerFailed `
                -Connection $connection -IsSqlServer $isSqlServer `
                -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage ([string]$approval.error) -CanRetry $true)
            return @{
                success=$false; httpStatus=[int]$approval.httpStatus
                errorCode=[string]$approval.errorCode; error=[string]$approval.error
                approvalVerified=$false; nativeCreateAttempted=$false
            }
        }

        $approvalMode = [int]$approval.approvalModeValue
        if ($approvalMode -in @(2,3)) {
            # Offline Web Approval routing is NOT implemented: never convert
            # this local Sale into a native BUSY voucher and never pretend it
            # was queued for manager approval. Keep the immutable local data.
            $modeName = if ($approvalMode -eq 3) { 'Web + BUSY Approval' } else { 'Web Approval' }
            $message = "Sale currently uses $modeName. The LOCAL-to-Web-Approval handoff has not been verified; native creation is blocked. Preserve the LOCAL voucher for a future reviewed handoff."
            [void](Set-OfflineSyncLedgerFailed `
                -Connection $connection -IsSqlServer $isSqlServer `
                -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken -ErrorMessage $message `
                -CanRetry $true)
            return @{
                success=$false; httpStatus=409; canRetry=$true
                webApprovalRequired=$true; approvalMode=$approvalMode
                approvalModeName=[string]$approval.approvalMode
                errorCode='OFFLINE_SYNC_WEB_APPROVAL_REQUIRED'
                error=$message; nativeCreateAttempted=$false
            }
        }
        # Mode NONE and BUSY use the pre-existing Create-Voucher path, where
        # BUSY's native approval state must still be independently verified.

        Write-Host (
            "  [OFFLINE-SYNC ROWS] normalized items={0} sundries={1}" -f `
            @($payload.items).Count,
            @($payload.billSundries).Count
        ) -ForegroundColor DarkCyan

        # C237: No custom Bill Sundry pre-save approval/rejection gate.
        # Native fiscal identity and accounting stay with the BUSY21 writer;
        # durable scope, authorization, idempotency and numbering remain.

        [void](Set-OfflineSyncLedgerPhase `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data $Data `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ProcessingToken $processingToken `
            -Phase 'NUMBERING')

        # Resolve numbering immediately before posting. For auto-number series,
        # the stale number stored in IndexedDB is deliberately replaced by the
        # current next number from the same numbering engine used by the app.
        $numberResult = Resolve-OfflineVoucherPostingNumber `
            -Data $Data `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -SeriesName ([string]$validation.series) `
            -VoucherDate ([string]$validation.voucherDate)

        if (-not $numberResult.success) {
            [void](Set-OfflineSyncLedgerFailed `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage ([string]$numberResult.error) `
                -CanRetry $true)

            return $numberResult
        }

        $postingVchNo = ([string]$numberResult.vchNo).Trim()

        # C240: Occupancy is keyed by fiscal company/type/NATIVE SERIES/number.
        # A voucher with the same number in a DIFFERENT series is not a collision.
        # If native series resolution is missing/ambiguous, the resolver throws
        # BEFORE the one-attempt COM creation boundary. No all-series fallback.
        $alreadyPosted=Find-OfflinePostedVoucher -Connection $connection `
            -IsSqlServer $isSqlServer -VchType 9 -VchNo $postingVchNo `
            -SeriesName ([string]$validation.series)
        if ($null -ne $alreadyPosted) {
            $existingReason="BUSY Sale '$postingVchNo' already exists (VchCode $([int]$alreadyPosted.VchCode)). Native create refused to prevent duplicate or overwrite. Use Check BUSY."
            [void](Set-OfflineSyncLedgerReviewRequired -Connection $connection `
                -IsSqlServer $isSqlServer -Data $Data -InstanceId $InstanceId `
                -CompanyCode $CompanyCode -ProcessingToken $processingToken `
                -ErrorMessage $existingReason)
            return @{success=$false;conflict=$true;reviewRequired=$true;httpStatus=409;
                errorCode='C64_NATIVE_VOUCHER_NUMBER_OCCUPIED';error=$existingReason}
        }

        # C76 Sales offline: a prepared offline draft may have shown an old
        # provisional next number. The server always assigns the actual number
        # on synchronization. Update ONLY the auto-generated New Reference
        # pointing to that provisional number; never modify a user-selected
        # Against Reference, split BBA row, or a manual-number voucher.
        $previousDraftNumber = ([string]$payload.vchNo).Trim()
        $payload | Add-Member `
            -MemberType NoteProperty `
            -Name 'vchNo' `
            -Value $postingVchNo `
            -Force
        # C193: after BUSY assigns an AUTO number, update ONLY its autogenerated
        # New Reference for ANY configured company. Against/split refs unchanged.
        if ((Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode) `
            -and [bool]$numberResult.isAuto -and $null -ne $payload.refEntries) {
            foreach ($ref in @($payload.refEntries)) {
                if ($null -eq $ref) { continue }
                $refNumber = ([string]$ref.refNo).Trim()
                if ([int]$ref.refType -eq 1 -and (
                    [string]::IsNullOrWhiteSpace($refNumber) -or
                    $refNumber -eq 'AUTO' -or
                    (-not [string]::IsNullOrWhiteSpace($previousDraftNumber) -and
                     $refNumber -eq $previousDraftNumber)
                )) {
                    $ref | Add-Member -MemberType NoteProperty -Name 'refNo' -Value $postingVchNo -Force
                }
            }
        }

        # IMPORTANT CRASH BOUNDARY:
        # Persist the exact candidate number and POSTING_TO_BUSY state BEFORE
        # calling Create-Voucher. A retry after a process crash will reconcile
        # this exact number rather than blindly creating another voucher.
        $phaseRows = Set-OfflineSyncLedgerPhase `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data $Data `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ProcessingToken $processingToken `
            -Phase 'POSTING_TO_BUSY' `
            -PostingVchNo $postingVchNo

        if ($phaseRows -ne 1) {
            return @{
                success = $false
                conflict = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_LOST_OWNERSHIP'
                error = 'This synchronization no longer owns the server-side processing record.'
            }
        }

        if (-not (Get-Command Create-Voucher -ErrorAction SilentlyContinue)) {
            [void](Set-OfflineSyncLedgerFailed `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage 'Create-Voucher is not loaded.' `
                -CanRetry $true)

            return @{ success = $false; httpStatus = 500; errorCode = 'CREATE_VOUCHER_NOT_LOADED'; error = 'Create-Voucher is not loaded.' }
        }

        $createResult = $null

        try {
            $createResult = Create-Voucher `
                -Data $payload `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -OfflineSyncSale $true
        }
        catch {
            # At this point BUSY creation may have happened before the exception.
            # Never downgrade this directly to retryable FAILED. First reconcile
            # the exact candidate voucher number.
            $foundAfterException = Find-OfflinePostedVoucher `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -VchType 9 `
                -VchNo $postingVchNo `
                -SeriesName ([string]$validation.series)

            if ($null -ne $foundAfterException) {
                $foundCode = 0
                try { $foundCode = [int]$foundAfterException.VchCode } catch {}

                $integrityAfterException = Test-OfflineVoucherIntegrity `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Header $foundAfterException `
                    -ExpectedPayload $payload `
                    -VoucherDate ([string]$validation.voucherDate) `
                    -ExpectedSeries ([string]$validation.series) `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode

                if ($integrityAfterException.complete -eq $true) {
                    # C193: same strict native-identity claim check after a
                    # COM exception for SQL Server AND Access/BDS companies.
                    if ((Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode) -and
                        @($payload.billSundries | Where-Object {
                            $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
                        }).Count -gt 0 -and
                        -not (Test-OfflineC64ScopedNativeUniqueness -Connection $connection `
                            -Header $foundAfterException -LocalId ([string]$Data.localId).Trim() `
                            -InstanceId $InstanceId -CompanyCode $CompanyCode -IsSqlServer $isSqlServer)) {
                        $reviewMessage = 'C176 native voucher identity is ambiguous or already claimed by another localId. No automatic retry.'
                        [void](Set-OfflineSyncLedgerReviewRequired -Connection $connection `
                            -IsSqlServer $isSqlServer -Data $Data -InstanceId $InstanceId `
                            -CompanyCode $CompanyCode -ProcessingToken $processingToken `
                            -ErrorMessage $reviewMessage)
                        return @{success=$false;reviewRequired=$true;httpStatus=409;
                            errorCode='C176_NATIVE_IDENTITY_CONFLICT';error=$reviewMessage}
                    }
                    [void](Set-OfflineSyncLedgerSynced `
                        -Connection $connection `
                        -IsSqlServer $isSqlServer `
                        -Data $Data `
                        -InstanceId $InstanceId `
                        -CompanyCode $CompanyCode `
                        -ProcessingToken $processingToken `
                        -ExpectedStatus 'PROCESSING' `
                        -FinalVchNo ([string]$foundAfterException.VchNo).Trim() `
                        -FinalVchCode $foundCode `
                        -WarningMessage "Create-Voucher raised an error after BUSY creation, but the complete voucher was confirmed: $($_.Exception.Message)")

                    return @{
                        success = $true
                        created = $true
                        recovered = $true
                        localId = ([string]$Data.localId).Trim()
                        finalVchNo = ([string]$foundAfterException.VchNo).Trim()
                        finalVchCode = if ($foundCode -gt 0) { $foundCode } else { $null }
                        syncedAt = (Get-Date).ToString('o')
                        warning = $_.Exception.Message
                        diagnostics = $integrityAfterException
                    }
                }

                $reasonText = (@($integrityAfterException.reasons) -join ' ')
                $reviewMessage = "Create-Voucher raised an exception and BUSY voucher '$postingVchNo' exists, but its contents did not pass integrity verification. $reasonText Error: $($_.Exception.Message)"

                [void](Set-OfflineSyncLedgerReviewRequired `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Data $Data `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -ProcessingToken $processingToken `
                    -ErrorMessage $reviewMessage)

                return @{
                    success = $false
                    conflict = $true
                    reviewRequired = $true
                    httpStatus = 409
                    errorCode = 'OFFLINE_SYNC_REVIEW_INTEGRITY_MISMATCH'
                    error = $reviewMessage
                    diagnostics = $integrityAfterException
                }
            }

            $reviewMessage = "Create-Voucher raised an exception after the server entered the BUSY posting phase. A second create is blocked until reconciliation. Error: $($_.Exception.Message)"

            [void](Set-OfflineSyncLedgerReviewRequired `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage $reviewMessage)

            return @{
                success = $false
                conflict = $true
                reviewRequired = $true
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
                error = $reviewMessage
            }
        }

        [void](Set-OfflineSyncLedgerPhase `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data $Data `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ProcessingToken $processingToken `
            -Phase 'COMPLETING' `
            -PostingVchNo $postingVchNo)

        # C245: New OLEDB/SQL connection after BUSY native save. The original
        # connection remains reserved for one-attempt ledger state transitions.
        $nativeReadContext = Open-C245NativeReadbackContext -OriginalContext $ctx `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        $nativeReadConnection = $nativeReadContext.connection
        $resultInfo = Get-OfflineCreateResultInfo -Result $createResult
        $candidateToCheck = if (-not [string]::IsNullOrWhiteSpace([string]$resultInfo.vchNo)) {
            [string]$resultInfo.vchNo
        }
        else {
            $postingVchNo
        }

        # Prefer the VchCode returned by Create-Voucher. It is a much stronger
        # identity than voucher number + series text.
        $confirmedVoucher = Find-OfflinePostedVoucher `
            -Connection $nativeReadConnection `
            -IsSqlServer $isSqlServer `
            -VchType 9 `
            -VchNo $candidateToCheck `
            -SeriesName ([string]$validation.series) `
            -VchCode ([int]$resultInfo.vchCode)

        # C240: Never select a voucher from a different series for native
        # completion. A returned VchCode is strongest; otherwise the candidate
        # must belong to the exact resolved native series above. A missed
        # post-save lookup remains REVIEW_REQUIRED, not an automatic retry.

        if ($null -ne $confirmedVoucher) {
            $confirmedCode = 0
            try { $confirmedCode = [int]$confirmedVoucher.VchCode } catch {}

            $integrity = Test-OfflineVoucherIntegrity `
                -Connection $nativeReadConnection `
                -IsSqlServer $isSqlServer `
                -Header $confirmedVoucher `
                -ExpectedPayload $payload `
                -VoucherDate ([string]$validation.voucherDate) `
                -ExpectedSeries ([string]$validation.series) `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode

            if (-not $integrity.complete) {
                $reasonText = (@($integrity.reasons) -join ' ')
                if ([string]::IsNullOrWhiteSpace($reasonText)) {
                    $reasonText = 'The created BUSY voucher could not be verified as complete.'
                }

                $reviewMessage = "BUSY voucher '$candidateToCheck' was found after creation, but its saved contents did not pass integrity verification. $reasonText"

                [void](Set-OfflineSyncLedgerReviewRequired `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -Data $Data `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode `
                    -ProcessingToken $processingToken `
                    -ErrorMessage $reviewMessage)

                return @{
                    success = $false
                    conflict = $true
                    reviewRequired = $true
                    created = $true
                    httpStatus = 409
                    errorCode = 'OFFLINE_SYNC_REVIEW_INTEGRITY_MISMATCH'
                    error = $reviewMessage
                    diagnostics = $integrity
                }
            }

            # C176: native uniqueness is checked before marking LOCAL SYNCED.
            if (@($payload.billSundries | Where-Object {
                    $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.name)
                }).Count -gt 0 -and
                -not (Test-OfflineC64ScopedNativeUniqueness -Connection $nativeReadConnection `
                    -Header $confirmedVoucher -LocalId ([string]$Data.localId).Trim() `
                    -InstanceId $InstanceId -CompanyCode $CompanyCode -IsSqlServer $isSqlServer)) {
                $reviewMessage='C176 native voucher identity is ambiguous or already linked to another localId. Do not retry.'
                [void](Set-OfflineSyncLedgerReviewRequired -Connection $connection `
                    -IsSqlServer $isSqlServer -Data $Data -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode -ProcessingToken $processingToken `
                    -ErrorMessage $reviewMessage)
                return @{success=$false;created=$true;reviewRequired=$true;httpStatus=409;
                    errorCode='C176_NATIVE_IDENTITY_CONFLICT';error=$reviewMessage}
            }

            $warning = ''
            if (-not $resultInfo.success) {
                $warning = if (-not [string]::IsNullOrWhiteSpace([string]$resultInfo.error)) {
                    [string]$resultInfo.error
                }
                else {
                    'BUSY voucher was created, but post-create processing returned a warning/error.'
                }
            }

            [void](Set-OfflineSyncLedgerSynced `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ExpectedStatus 'PROCESSING' `
                -FinalVchNo ([string]$confirmedVoucher.VchNo).Trim() `
                -FinalVchCode $confirmedCode `
                -WarningMessage $warning)

            return @{
                success = $true
                created = $true
                alreadyProcessed = $false
                localId = ([string]$Data.localId).Trim()
                finalVchNo = ([string]$confirmedVoucher.VchNo).Trim()
                finalVchCode = if ($confirmedCode -gt 0) { $confirmedCode } else { $null }
                syncedAt = (Get-Date).ToString('o')
                warning = if ([string]::IsNullOrWhiteSpace($warning)) { $null } else { $warning }
                diagnostics = $integrity
            }
        }

        # If Create-Voucher explicitly says the voucher was created, but direct
        # reconciliation cannot find it, automatic retry is still unsafe.
        if ($resultInfo.created -or $resultInfo.success) {
            $reviewMessage = if (-not [string]::IsNullOrWhiteSpace([string]$resultInfo.error)) {
                "BUSY creation may have succeeded but could not be reconciled automatically. $($resultInfo.error)"
            }
            else {
                'BUSY creation reported success/created, but the voucher could not be reconciled automatically. A second create is blocked.'
            }

            [void](Set-OfflineSyncLedgerReviewRequired `
                -Connection $connection `
                -IsSqlServer $isSqlServer `
                -Data $Data `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode `
                -ProcessingToken $processingToken `
                -ErrorMessage $reviewMessage)

            return @{
                success = $false
                conflict = $true
                reviewRequired = $true
                created = [bool]$resultInfo.created
                httpStatus = 409
                errorCode = 'OFFLINE_SYNC_REVIEW_REQUIRED'
                error = $reviewMessage
            }
        }

        # E4A: Create-Voucher has already been invoked in POSTING_TO_BUSY.
        # A failure/false/created=null response does not prove that the native
        # SaveVchFromXML call was never made. The exact candidate was queried
        # above and was not confirmed. Therefore never grant an automatic retry.
        # This intentionally also conservatively blocks some pre-COM rejections
        # until a separate positive no-save contract can be verified.
        $createError = if (-not [string]::IsNullOrWhiteSpace([string]$resultInfo.error)) {
            [string]$resultInfo.error
        }
        else {
            'BUSY returned an unsuccessful/unconfirmed create result.'
        }

        $reviewMessage = 'E4A UNCONFIRMED NATIVE OUTCOME: Create-Voucher was invoked; no exact complete BUSY voucher was confirmed. The voucher may exist. Do not retry automatically. Reconcile by company, voucher type, series, number and original localId before any further action. Details: ' + $createError

        [void](Set-OfflineSyncLedgerReviewRequired `
            -Connection $connection `
            -IsSqlServer $isSqlServer `
            -Data $Data `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode `
            -ProcessingToken $processingToken `
            -ErrorMessage $reviewMessage)

        return @{
            success = $false
            created = $null
            conflict = $true
            reviewRequired = $true
            retryable = $false
            httpStatus = 409
            errorCode = 'OFFLINE_SYNC_POST_ATTEMPT_UNCONFIRMED'
            error = $reviewMessage
        }
    }
    catch {
        # If we own a ledger row and an unexpected error happened BEFORE
        # POSTING_TO_BUSY, make it retryable. If the row already reached posting,
        # protect against duplicates by moving it to REVIEW_REQUIRED.
        if ($ledgerClaimed -and $null -ne $connection) {
            try {
                $current = Get-OfflineSyncLedgerRecord `
                    -Connection $connection `
                    -IsSqlServer $isSqlServer `
                    -LocalId ([string]$Data.localId).Trim() `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode

                $phase = if ($null -ne $current) { ([string]$current.Phase).Trim().ToUpperInvariant() } else { '' }

                if ($phase -in @('POSTING_TO_BUSY', 'COMPLETING')) {
                    [void](Set-OfflineSyncLedgerReviewRequired `
                        -Connection $connection `
                        -IsSqlServer $isSqlServer `
                        -Data $Data `
                        -InstanceId $InstanceId `
                        -CompanyCode $CompanyCode `
                        -ProcessingToken $processingToken `
                        -ErrorMessage "Unexpected server error after entering BUSY posting phase. Automatic retry blocked: $($_.Exception.Message)")
                }
                else {
                    [void](Set-OfflineSyncLedgerFailed `
                        -Connection $connection `
                        -IsSqlServer $isSqlServer `
                        -Data $Data `
                        -InstanceId $InstanceId `
                        -CompanyCode $CompanyCode `
                        -ProcessingToken $processingToken `
                        -ErrorMessage $_.Exception.Message `
                        -CanRetry $true)
                }
            }
            catch {
            }
        }

        return @{
            success = $false
            httpStatus = 500
            errorCode = 'OFFLINE_SYNC_SERVER_ERROR'
            error = $_.Exception.Message
        }
    }
    finally {
        if ($null -ne $nativeReadConnection) {
            try { $nativeReadConnection.Close() } catch {}
            try { $nativeReadConnection.Dispose() } catch {}
        }
        if ($null -ne $connection) {
            try { $connection.Close() } catch {}
            try { $connection.Dispose() } catch {}
        }
    }
}


# C155 master-driven comparator (unauthorized plan, read-only comparison)
#requires -Version 5.1
# C155 - Master-driven native SQL readback comparator (SOURCE ONLY).
# Consumes a C154 server-resolved plan and trusted Tran1/Tran2/Tran3 rows.
# NO COM, SQL, file mutation, network, or native SAVE calls. NEVER authorizes a native write.

function ConvertTo-C155Decimal {
    param($Value, [string]$Field)
    if ($null -eq $Value) { throw ('C155 missing amount: ' + $Field) }
    $raw=([string]$Value).Trim()
    if ($raw -cnotmatch '\A-?(?:0|[1-9][0-9]*)(?:\.[0-9]{1,6})?\z') {
        throw ('C155 noncanonical number in ' + $Field)
    }
    return [decimal]::Parse($raw,
        [System.Globalization.NumberStyles]::AllowLeadingSign -bor [System.Globalization.NumberStyles]::AllowDecimalPoint,
        [System.Globalization.CultureInfo]::InvariantCulture)
}
# C189: derives BUSY's native header amount from the customer/party account.
# A third-ledger sundry can make this differ from the UI net-after-adjustment.
# This check uses ledger identity from the CURRENT fiscal master-driven plan,
# never a hardcoded Bill Sundry name/code or a fixed difference/amount.
function Get-C189NativeCustomerHeaderAmount {
    param($Plan)
    if ($null -eq $Plan) { throw 'C189 missing native accounting plan.' }
    $partyCode = [int]$Plan.PartyCode
    $partyRows = @($Plan.Accounting | Where-Object { [int]$_.Code -eq $partyCode })
    if ($partyRows.Count -ne 1) { throw 'C189 expected one customer account in native accounting plan.' }
    $amount = [decimal]$partyRows[0].Amount
    if ($amount -ge [decimal]0) { throw 'C189 customer account must have a negative Sales amount.' }
    $expected = -$amount
    if ($expected -le [decimal]0) { throw 'C189 invalid native voucher header amount.' }
    return $expected
}

function Test-C155Near {
    param($Actual,$Expected,[decimal]$Tolerance=[decimal]0.005)
    return ([math]::Abs((ConvertTo-C155Decimal $Actual 'actual') - (ConvertTo-C155Decimal $Expected 'expected')) -le $Tolerance)
}
function Test-C155MasterDrivenSaleSnapshot {
    param($Plan,$Native,[string]$ExpectedVoucherNo,[string]$ExpectedVoucherDate,[string]$ExpectedSeries)
    if($null -eq $Plan -or [string]$Plan.Version -cne 'C154' -or
       -not [bool]$Plan.MasterDriven -or [bool]$Plan.NativeWriteAuthorized -or
       $null -eq $Native) {throw 'C155 expects an UNAUTHORIZED C154 master-driven plan and trusted SQL snapshot.'}
    if([string]::IsNullOrWhiteSpace($ExpectedVoucherNo) -or
       [string]::IsNullOrWhiteSpace($ExpectedVoucherDate) -or
       [string]::IsNullOrWhiteSpace($ExpectedSeries)) {throw 'C155 voucher identity/series/date required.'}
    $issues=New-Object System.Collections.ArrayList

    # Exactly one native Sales header: prevent confusing a duplicated save with a match.
    $headers=@($Native.Headers | Where-Object {$null -ne $_})
    if($headers.Count -ne 1){[void]$issues.Add('Native Sales header count must be exactly one.')}
    else {
        $h=$headers[0]
        if([int]$h.VchType -ne 9 -or
           ([string]$h.VchNo).Trim() -cne $ExpectedVoucherNo -or
           ([string]$h.Date).Trim() -cne $ExpectedVoucherDate -or
           ([string]$h.Series).Trim() -cne $ExpectedSeries -or
           [int]$h.MasterCode1 -ne [int]$Plan.PartyCode){
            [void]$issues.Add('Native header voucher/type/date/series/customer mismatch.')
        }
        if(-not (Test-C155Near $h.VchAmtBaseCur (Get-C189NativeCustomerHeaderAmount -Plan $Plan) ([decimal]0.02))){
            [void]$issues.Add('Native header monetary total mismatch.')
        }
    }

    # Item rows follow the exact C154 input ordinal; never match only on aggregate amount.
    $items=@($Native.Items | Where-Object {$null -ne $_})
    $wantItems=@($Plan.Items | Where-Object {$null -ne $_})
    if($items.Count -ne $wantItems.Count){[void]$issues.Add('Native item row count mismatch.')}
    for($i=0;$i -lt $wantItems.Count;$i++){
        $wanted=$wantItems[$i]; $sr=$i+1
        $matches=@($items | Where-Object {[int]$_.SrNo -eq $sr})
        if($matches.Count -ne 1){[void]$issues.Add("Item serial $sr missing or duplicated.");continue}
        $found=$matches[0]
        if([int]$found.MasterCode1 -ne [int]$wanted.Code -or
           -not (Test-C155Near $found.Value1 (-[decimal]$wanted.Qty) ([decimal]0.0001)) -or
           -not (Test-C155Near $found.Value3 ([decimal]$wanted.ExpectedTran2Value3) ([decimal]0.02)) -or
           -not (Test-C155Near $found.D5 ([decimal]$wanted.Amount) ([decimal]0.02))){
            [void]$issues.Add("Item serial $sr code/quantity/gross mismatch.")
        }
    }

    $sundries=@($Native.Sundries | Where-Object {$null -ne $_})
    $wantSundries=@($Plan.Sundries | Where-Object {$null -ne $_})
    if($sundries.Count -ne $wantSundries.Count){[void]$issues.Add('Native sundry row count mismatch.')}
    for($i=0;$i -lt $wantSundries.Count;$i++){
        $wanted=$wantSundries[$i]; $sr=$i+1
        $matches=@($sundries | Where-Object {[int]$_.SrNo -eq $sr})
        if($matches.Count -ne 1){[void]$issues.Add("Sundry serial $sr missing or duplicated.");continue}
        $found=$matches[0]
        # Native flat sundries store (Value1,Value2)=(0,0). Native
        # native percentage examples store (rate, operated-on base) instead.
        # Treat the percentage shape as a candidate requiring independent
        # BUSY evidence for this exact method before any native authorization.
        $wantV1=[decimal]0; $wantV2=[decimal]0
        # C194: verify the actual XML encoding, not a rule-derived assumption.
        # An amount-only percentage-configured native master was deliberately
        # sent without PercentVal or PercentOperatedOn.
        if([bool]$wanted.EmitPercentFields){
            $wantV1=[decimal]$wanted.Percent; $wantV2=[decimal]$Plan.ItemGross
        }
        if([int]$found.MasterCode1 -ne [int]$wanted.Code -or
           -not (Test-C155Near $found.Value3 ([decimal]$wanted.Amount) ([decimal]0.02)) -or
           -not (Test-C155Near $found.Value1 $wantV1 ([decimal]0.02)) -or
           -not (Test-C155Near $found.Value2 $wantV2 ([decimal]0.02))){
            [void]$issues.Add("Sundry serial $sr identity/amount mismatch.")
        }
    }

    # Native accounts: dynamic expected ledger set, not exactly two fixed rows.
    # C154 emits party/income/tax entries; duplicate account codes are aggregated.
    $expected=@{}
    foreach($a in @($Plan.Accounting)){
        $code=[int]$a.Code; if($code -le 0){throw 'C155 invalid plan account code.'}
        if(-not $expected.ContainsKey($code)){$expected[$code]=[decimal]0}
        $expected[$code]+=[decimal]$a.Amount
    }
    $accounts=@($Native.Accounts | Where-Object {$null -ne $_})
    if($accounts.Count -ne $expected.Count){[void]$issues.Add('Native account row count mismatch.')}
    $seen=@{}
    foreach($a in $accounts){
        $code=[int]$a.MasterCode1
        if($seen.ContainsKey($code)) {[void]$issues.Add("Duplicated native ledger row $code.");continue}
        $seen[$code]=$true
        if(-not $expected.ContainsKey($code)){
            [void]$issues.Add("Unexpected native ledger account $code.")
            continue
        }
        if(-not (Test-C155Near $a.Value1 $expected[$code] ([decimal]0.02))){
            [void]$issues.Add("Native ledger amount mismatch for account $code.")
        }
    }
    foreach($code in @($expected.Keys)){
        if(-not $seen.ContainsKey([int]$code)){[void]$issues.Add("Missing native ledger account $code.")}
    }

    # Exactly one New Reference; its amount must follow the customer ledger.
    # This can differ from displayed net after a third-ledger gift adjustment.
    $refs=@($Native.References | Where-Object {$null -ne $_})
    if($refs.Count -ne 1){[void]$issues.Add('Native New Reference count must be exactly one.')}
    else {
        $r=$refs[0]
        if([int]$r.RecType -ne 1 -or [int]$r.MasterCode1 -ne [int]$Plan.PartyCode -or
           [int]$r.Method -ne 1 -or [int]$r.TranType -ne 0 -or
           ([string]$r.RefNo).Trim() -cne $ExpectedVoucherNo -or
           ([string]$r.Date).Trim() -cne $ExpectedVoucherDate -or
           -not (Test-C155Near $r.Value1 (-(Get-C189NativeCustomerHeaderAmount -Plan $Plan)) ([decimal]0.02))){
            [void]$issues.Add('Native customer New Reference identity/amount mismatch.')
        }
    }
    $reasons=@($issues.ToArray())
    return [pscustomobject]@{
        Complete=($reasons.Count -eq 0)
        Reasons=$reasons
        Verification='C155_MASTER_DRIVEN_NATIVE_READBACK_PREVIEW_ONLY'
        NativeWriteAuthorized=$false
        ExpectedNet=[decimal]$Plan.Net
        ExpectedNativeHeaderAmount=(Get-C189NativeCustomerHeaderAmount -Plan $Plan)
        ExpectedItemRows=$wantItems.Count
        ExpectedSundryRows=$wantSundries.Count
        ExpectedAccountCodes=$expected.Count
    }
}


function Get-C192NativeReadRows {
    param($Connection,[bool]$IsSqlServer,[string]$Sql,[hashtable]$Parameters=@{})
    $cmd=New-OfflineSyncDbCommand -Connection $Connection -IsSqlServer $IsSqlServer -Sql $Sql -Parameters $Parameters
    $reader=$null
    try{
        $reader=$cmd.ExecuteReader()
        while($reader.Read()){
            $o=[ordered]@{}
            for($i=0;$i -lt $reader.FieldCount;$i++){
                $o[$reader.GetName($i)]=if($reader.IsDBNull($i)){$null}else{$reader.GetValue($i)}
            }
            [pscustomobject]$o
        }
    }finally{
        if($reader){$reader.Close();$reader.Dispose()}
        $cmd.Dispose()
    }
}

# C247: Verification after BUSY21 has ALREADY saved a Sale. This is not a
# posting calculator, Bill Sundry rule, or permission gate. It compares the
# immutable request with the actual native fiscal Tran1/Tran2/Tran3 rows.
# It is intentionally fail-closed on missing/ambiguous identity or financial
# data; it NEVER invokes Create-Voucher or writes a database record.
function Test-OfflineC247ObservedNativeSaleIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,
        [string]$ExpectedSeries,[bool]$IsSqlServer=$true)
    $issues=New-Object System.Collections.ArrayList
    $code=0; $number=''
    try{$code=[int]$Header.VchCode}catch{}
    try{$number=([string]$Header.VchNo).Trim()}catch{}
    $base=@{success=$true;complete=$false;vchCode=$code;vchNo=$number;
        headerFound=($null -ne $Header);detailReadable=$false;
        verifiedBy='C247_NATIVE_OBSERVED_TRAN1_TRAN2_TRAN3';
        reasons=@('Native comparison could not be completed; no status change or retry.')}
    if($null -eq $Connection -or $null -eq $Header -or $code -le 0 -or
       [string]::IsNullOrWhiteSpace($number)) {return $base}
    try {
        $dt=Get-OfflineSyncDateKey -Value $VoucherDate
        $hd=Get-OfflineSyncDateKey -Value $Header.Date
        $wantedSeries=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
        $nativeSeries=Normalize-OfflineSyncSeriesName -VchType 9 -Value (
            Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer `
                -Code ([int]$Header.VchSeriesCode))
        $partyName=Get-OfflineSyncMasterName -Connection $Connection `
            -IsSqlServer $IsSqlServer -Code ([int]$Header.MasterCode1)
        if(-not $dt -or $dt -cne $hd -or -not $wantedSeries -or
           $nativeSeries -ine $wantedSeries -or -not $partyName -or
           -not $partyName.Trim().Equals(([string]$ExpectedPayload.party).Trim(),
              [StringComparison]::OrdinalIgnoreCase)) {
            [void]$issues.Add('Native Sale party, fiscal date, or series differs from immutable request.')
        }
        $heads=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [VchCode],[VchType],[VchNo],[VchSeriesCode],[Date],[MasterCode1],
       [VchAmtBaseCur],[Cancelled],[VchCancelled]
FROM [Tran1] WHERE [VchCode]=@Code AND [VchType]=9
'@ -Parameters @{Code=$code})
        if($heads.Count -ne 1) { [void]$issues.Add('Native Sale header is missing or ambiguous.') }
        else {
            $h=$heads[0]
            if([int]$h.VchSeriesCode -ne [int]$Header.VchSeriesCode -or
               ([string]$h.VchNo).Trim() -cne $number -or
               [int]$h.MasterCode1 -ne [int]$Header.MasterCode1 -or
               [bool]$h.Cancelled -or [bool]$h.VchCancelled -or
               (Get-OfflineSyncDateKey -Value $h.Date) -cne $dt) {
                [void]$issues.Add('Native Sale header changed or is cancelled.')
            }
        }
        $unique=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [VchCode] FROM [Tran1] WHERE [VchType]=9 AND
 [VchSeriesCode]=@Series AND LTRIM(RTRIM([VchNo]))=@No
'@ -Parameters @{Series=([int]$Header.VchSeriesCode);No=$number})
        if($unique.Count -ne 1 -or [int]$unique[0].VchCode -ne $code) {
            [void]$issues.Add('Native Sale series/number is not unique.')
        }
        $rows=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [RecType],[SrNo],[MasterCode1],[Value1],[Value2],[Value3],[D5]
FROM [Tran2] WHERE [VchType]=9 AND [VchCode]=@Code
ORDER BY [RecType],[SrNo]
'@ -Parameters @{Code=$code})
        $unexpected=@($rows|Where-Object{[int]$_.RecType -notin @(1,2,3)})
        if($unexpected.Count -gt 0){[void]$issues.Add('Native Sale has an unrecognized Tran2 row classification.')}
        $nativeItems=@($rows|Where-Object{[int]$_.RecType -eq 2})
        $nativeSundries=@($rows|Where-Object{[int]$_.RecType -eq 3})
        $accounts=@($rows|Where-Object{[int]$_.RecType -eq 1})
        $items=@($ExpectedPayload.items|Where-Object{$null -ne $_ -and
            -not [string]::IsNullOrWhiteSpace([string]$_.itemName)})
        $sundries=@($ExpectedPayload.billSundries|Where-Object{$null -ne $_ -and
            -not [string]::IsNullOrWhiteSpace([string]$_.name)})
        if($items.Count -eq 0 -or $items.Count -ne $nativeItems.Count){
            [void]$issues.Add('Native item count disagrees with immutable Sale.')
        }
        if($sundries.Count -eq 0 -or $sundries.Count -ne $nativeSundries.Count){
            [void]$issues.Add('Native Bill Sundry count disagrees with immutable Sale.')
        }
        [decimal]$gross=0
        for($i=0;$i -lt $items.Count;$i++){
            $it=$items[$i]; $sr=$i+1
            if([decimal]$it.discVal -ne 0){
                [void]$issues.Add("Item $sr has a discount requiring separate native verification.")
            }
            $amount=[decimal]$it.amount; $qty=[decimal]$it.qty
            if($qty -le 0 -or $amount -le 0){[void]$issues.Add("Item $sr has invalid immutable quantity/amount.")}
            if([decimal]$it.price -gt 0 -and
               [math]::Abs(([decimal]$it.price*$qty)-$amount) -gt [decimal]0.02){
                [void]$issues.Add("Item $sr source amount differs from source quantity times price.")
            }
            $gross+=$amount
            if($i -ge $nativeItems.Count){continue}
            $nr=$nativeItems[$i]
            $master=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [Code],[Name],[MasterType] FROM [Master1] WHERE [Code]=@Code
'@ -Parameters @{Code=([int]$nr.MasterCode1)})
            if($master.Count -ne 1 -or [int]$master[0].MasterType -ne 6 -or
               [int]$it.itemCode -le 0 -or [int]$it.itemCode -ne [int]$nr.MasterCode1 -or
               -not ([string]$master[0].Name).Trim().Equals(([string]$it.itemName).Trim(),
                  [StringComparison]::OrdinalIgnoreCase) -or
               [int]$nr.SrNo -ne $sr -or
               [math]::Abs([math]::Abs([decimal]$nr.Value1)-$qty) -gt [decimal]0.0001 -or
               [math]::Abs([decimal]$nr.D5-$amount) -gt [decimal]0.02){
                [void]$issues.Add("Native item $sr code/name/quantity/amount mismatch.")
            }
        }
        # I1 is used solely to compare the observed native net with the
        # immutable monetary adjustment. Never classify a sundry as permitted
        # or forbidden by its name, CM1/CM2, status or an app-maintained list.
        [decimal]$net=$gross
        for($i=0;$i -lt $sundries.Count;$i++){
            $s=$sundries[$i]; $sr=$i+1
            if($i -ge $nativeSundries.Count){continue}
            $r=$nativeSundries[$i]
            $m=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [Code],[Name],[MasterType],[I1] FROM [Master1] WHERE [Code]=@Code
'@ -Parameters @{Code=([int]$r.MasterCode1)})
            $amt=[decimal]$s.amount
            if($m.Count -ne 1 -or [int]$m[0].MasterType -ne 9 -or
               [int]$s.masterCode -le 0 -or [int]$s.masterCode -ne [int]$r.MasterCode1 -or
               -not ([string]$m[0].Name).Trim().Equals(([string]$s.name).Trim(),
                    [StringComparison]::OrdinalIgnoreCase) -or
               [int]$r.SrNo -ne $sr -or $amt -lt 0 -or
               [math]::Abs([decimal]$r.Value3-$amt) -gt [decimal]0.02){
                [void]$issues.Add("Native sundry $sr code/name/amount mismatch.")
            }
            if($m.Count -eq 1 -and [int]$m[0].I1 -in @(0,1)){
                $net += $(if([int]$m[0].I1 -eq 1){$amt}else{-$amt})
            } else { [void]$issues.Add("Native sundry $sr signed effect is not independently readable.") }
            $percent=[decimal]$s.percentVal
            if($percent -gt 0 -and
               [math]::Abs([decimal]$r.Value1-$percent) -gt [decimal]0.02){
                [void]$issues.Add("Native sundry $sr percentage differs from immutable request.")
            }
        }
        if($net -le 0 -or [math]::Abs([decimal]$Header.VchAmtBaseCur-$net) -gt [decimal]0.02){
            [void]$issues.Add('Native Sale total differs from immutable item and signed sundry amounts.')
        }
        $partyCode=[int]$Header.MasterCode1
        $seen=@{}; [decimal]$balance=0; [decimal]$partyBalance=0
        if($accounts.Count -lt 2){[void]$issues.Add('Native Sale is missing essential accounting rows.')}
        foreach($a in $accounts){
            $accountCode=[int]$a.MasterCode1
            if($accountCode -le 0 -or $seen.ContainsKey($accountCode)){
                [void]$issues.Add('Native Sale contains a missing or duplicate accounting ledger code.')
                continue
            }
            $seen[$accountCode]=$true
            $am=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [Code],[MasterType] FROM [Master1] WHERE [Code]=@Code
'@ -Parameters @{Code=$accountCode})
            if($am.Count -ne 1 -or [int]$am[0].MasterType -ne 2){
                [void]$issues.Add('Native accounting row does not resolve to an accounting ledger.')
            }
            $value=[decimal]$a.Value1
            $balance+=$value
            if($accountCode -eq $partyCode){$partyBalance=$value}
        }
        if(-not $seen.ContainsKey($partyCode) -or
           [math]::Abs($partyBalance+$net) -gt [decimal]0.02 -or
           [math]::Abs($balance) -gt [decimal]0.02){
            [void]$issues.Add('Native Sale party allocation or total accounting balance is inconsistent.')
        }
        $refs=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [RecType],[MasterCode1],[Method],[TranType],[No] AS [RefNo],
       [Value1],[Date],[NewRefVchType],[NewRefVchCode]
FROM [Tran3] WHERE [VchType]=9 AND [VchCode]=@Code
'@ -Parameters @{Code=$code})
        if($refs.Count -ne 1){[void]$issues.Add('Native Sale must have exactly one independently verified New Reference.')}
        else{
            $ref=$refs[0]
            if([int]$ref.RecType -ne 1 -or [int]$ref.MasterCode1 -ne $partyCode -or
               [int]$ref.Method -ne 1 -or [int]$ref.TranType -ne 0 -or
               ([string]$ref.RefNo).Trim() -cne $number -or
               (Get-OfflineSyncDateKey -Value $ref.Date) -cne $dt -or
               [int]$ref.NewRefVchType -ne 9 -or [int]$ref.NewRefVchCode -ne $code -or
               [math]::Abs([decimal]$ref.Value1+$net) -gt [decimal]0.02){
                [void]$issues.Add('Native Sale New Reference identity or signed amount mismatch.')
            }
        }
        $base.detailReadable=$true
        $base.headerAmount=[double]$Header.VchAmtBaseCur
        $base.expectedTotal=[double]$net
        $base.headerAmountMatches=([math]::Abs([decimal]$Header.VchAmtBaseCur-$net) -le [decimal]0.02)
        $base.complete=($issues.Count -eq 0)
        $base.detailAmountMatches=[bool]$base.complete
        $base.reasons=@($issues.ToArray())
    } catch {
        [void]$issues.Add('C247 readback incomplete: '+$_.Exception.Message)
        $base.complete=$false
        $base.reasons=@($issues.ToArray())
    }
    return $base
}

function Test-OfflineC156MasterDrivenIntegrity {
    param($Connection,$Header,$ExpectedPayload,[string]$VoucherDate,
        [string]$ExpectedSeries,$ExpectedPlan=$null,[bool]$IsSqlServer=$true,
        [string]$InstanceId,[string]$CompanyCode)
    $issues=New-Object System.Collections.ArrayList
    if($null -eq $Header -or $null -eq $Connection -or
       -not (Test-C192ConfiguredCompanySundryMode -InstanceId $InstanceId -CompanyCode $CompanyCode)){
        return @{success=$true;complete=$false;headerFound=($null -ne $Header);
            detailReadable=$false;reasons=@('C192 unknown company or missing native header. No retry.')}
    }
    $code=[int]$Header.VchCode
    if($code -le 0){throw 'C192 native voucher code missing.'}
    $plan=$ExpectedPlan
    if($null -eq $plan){
        # C247: A native voucher may be valid when the old C186 accounting
        # projection cannot model its current Master1 CM1/CM2 settings. The
        # optional MODEL must not reject an already-saved BUSY voucher. Perform
        # strict observed fiscal Tran1/2/3 readback; never call Create-Voucher.
        try {
            $scope=Get-C156MasterDrivenContext -Data $ExpectedPayload -InstanceId $InstanceId `
                -CompanyCode $CompanyCode -OfflineSyncSale $true -NativeReadbackOnly
            if($null -eq $scope){throw 'C192 fiscal projection unavailable.'}
            $plan=$scope.Plan
        } catch {
            Write-Host '  [C247 NATIVE READBACK] Optional accounting model unavailable; verifying actual BUSY21 voucher rows.' -ForegroundColor DarkCyan
            return Test-OfflineC247ObservedNativeSaleIntegrity -Connection $Connection `
                -Header $Header -ExpectedPayload $ExpectedPayload -VoucherDate $VoucherDate `
                -ExpectedSeries $ExpectedSeries -IsSqlServer $IsSqlServer
        }
    }
    if([string]$plan.Version -cne 'C154' -or -not [bool]$plan.MasterDriven -or
       [bool]$plan.NativeWriteAuthorized){throw 'C192 expected plan invalid.'}
    $dateKey=Get-OfflineSyncDateKey -Value $VoucherDate
    $actualDate=Get-OfflineSyncDateKey -Value $Header.Date
    $storedSeries=Get-OfflineSyncMasterName -Connection $Connection -IsSqlServer $IsSqlServer `
        -Code ([int]$Header.VchSeriesCode)
    $series=Normalize-OfflineSyncSeriesName -Value $storedSeries -VchType 9
    $wantSeries=Normalize-OfflineSyncSeriesName -Value $ExpectedSeries -VchType 9
    if([string]::IsNullOrWhiteSpace($dateKey) -or [string]::IsNullOrWhiteSpace($actualDate) -or
       [string]::IsNullOrWhiteSpace($series) -or $series -ine $wantSeries){
        [void]$issues.Add('C192 native date or series mismatch.')
    }
    # E19F6: E19F5 converts SQL native To-Be-Approved Sale rows 1/2/3 to
    # 8/9/10 BEFORE this verifier executes. Do not mislabel valid pending
    # rows as missing simply because the old readback queried 1/2/3 only.
    # Scope this new classification to the exact E19F5 TEST fiscal company.
    $e19f6Pilot=($IsSqlServer -and
        $InstanceId -ieq 'instance_2' -and $CompanyCode -ieq 'Comp0005' -and
        ([string]$Connection.Database) -ieq 'BusyComp0005_db12026')
    $c156AccountKind=1; $c156ItemKind=2; $c156SundryKind=3
    if($e19f6Pilot){
        $approvalRows=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $true -Sql @'
SELECT [ApprovalStatus] FROM [Tran1] WHERE [VchType]=9 AND [VchCode]=@Code
'@ -Parameters @{Code=$code})
        if($approvalRows.Count -ne 1){
            [void]$issues.Add('E19F6 native Sale approval header not uniquely readable; do not confirm posting.')
        }else{
            $nativeStatus=[int]$approvalRows[0].ApprovalStatus
            if($nativeStatus -eq 2){
                $c156AccountKind=8; $c156ItemKind=9; $c156SundryKind=10
            }elseif($nativeStatus -notin @(0,1)){
                [void]$issues.Add("E19F6 unexpected native Sale approval status $nativeStatus; do not confirm posting.")
            }
        }
    }
    # Collect all classifications in this verified fiscal context, then
    # reject mixed/unknown forms instead of quietly dropping bad rows.
    $detailSql=if($e19f6Pilot){@'
SELECT [RecType],[SrNo],[MasterCode1],[Value1],[Value2],[Value3],[D5]
FROM [Tran2] WHERE [VchType]=9 AND [VchCode]=@Code
ORDER BY [RecType],[SrNo]
'@}else{@'
SELECT [RecType],[SrNo],[MasterCode1],[Value1],[Value2],[Value3],[D5]
FROM [Tran2] WHERE [VchType]=9 AND [VchCode]=@Code AND [RecType] IN (1,2,3)
ORDER BY [RecType],[SrNo]
'@}
    $detail=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer `
        -Sql $detailSql -Parameters @{Code=$code})
    if($e19f6Pilot){
        $unexpected=@($detail | Where-Object {
            [int]$_.RecType -notin @($c156AccountKind,$c156ItemKind,$c156SundryKind)
        })
        if($unexpected.Count -gt 0){
            $actualKinds=@($detail|ForEach-Object{[int]$_.RecType}|Sort-Object -Unique)
            [void]$issues.Add('E19F6 mixed or unexpected native Sale record types: '+($actualKinds -join ',')+'. Do not confirm posting.')
        }
        # Require all essential sections. The downstream C155 verifier also
        # checks every ordinal, quantity, amount, code, reference and ledger.
        foreach($kind in @($c156AccountKind,$c156ItemKind)){
            if(@($detail|Where-Object{[int]$_.RecType -eq $kind}).Count -eq 0){
                [void]$issues.Add("E19F6 missing essential Tran2 RecType $kind")
            }
        }
    }
    $refs=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [RecType],[MasterCode1],[Method],[TranType],[No] AS [RefNo],[Value1],[Date]
FROM [Tran3] WHERE [VchType]=9 AND [VchCode]=@Code
'@ -Parameters @{Code=$code})
    $normalizedRefs=@(foreach($r in $refs){
        [pscustomobject]@{RecType=$r.RecType;MasterCode1=$r.MasterCode1;
            Method=$r.Method;TranType=$r.TranType;RefNo=$r.RefNo;Value1=$r.Value1;
            Date=(Get-OfflineSyncDateKey -Value $r.Date)}
    })
    $native=[pscustomobject]@{
        Headers=@([pscustomobject]@{VchType=9;VchNo=([string]$Header.VchNo).Trim();
            Date=$actualDate;Series=$series;MasterCode1=$Header.MasterCode1;
            VchAmtBaseCur=$Header.VchAmtBaseCur})
        Items=@($detail|Where-Object{[int]$_.RecType -eq $c156ItemKind})
        Sundries=@($detail|Where-Object{[int]$_.RecType -eq $c156SundryKind})
        Accounts=@($detail|Where-Object{[int]$_.RecType -eq $c156AccountKind})
        References=$normalizedRefs
    }
    $result=Test-C155MasterDrivenSaleSnapshot -Plan $plan -Native $native `
        -ExpectedVoucherNo ([string]$Header.VchNo).Trim() -ExpectedVoucherDate $dateKey `
        -ExpectedSeries $wantSeries
    foreach($issue in @($result.Reasons)){[void]$issues.Add([string]$issue)}
    $complete=($issues.Count -eq 0 -and [bool]$result.Complete)
    return @{success=$true;complete=$complete;vchCode=$code;vchNo=([string]$Header.VchNo).Trim();
        headerFound=$true;detailReadable=$true;expectedTotal=[double]$plan.Net;
        headerAmount=[double]$Header.VchAmtBaseCur;
        headerAmountMatches=([math]::Abs([decimal]$Header.VchAmtBaseCur-(Get-C189NativeCustomerHeaderAmount -Plan $plan)) -le [decimal]0.02);
        expectedNativeHeaderAmount=[double](Get-C189NativeCustomerHeaderAmount -Plan $plan);
        detailAmountMatches=[bool]$result.Complete;
        verifiedBy=$(if($IsSqlServer){'C192_SQL_TRAN1_TRAN2_TRAN3'}else{'C192_BDS_TRAN1_TRAN2_TRAN3'});
        reasons=@($issues.ToArray())}
}


# -----------------------------------------------------------------------------
# E1: PURCHASE LOCAL DRAFT STRUCTURE PREVIEW (NO NATIVE WRITE)
#
# This is deliberately NOT wired into /busy/offline-vouchers/sync. That
# endpoint remains Sale-only, and no Purchase record may be marked SYNCING,
# SYNCED, or submitted to COM based on the results of this function.
#
# The caller supplies the authenticated server-side context. The payload's
# own company/user fields, if present, are checked, never trusted to select
# a target company. This helper does not open a database, claim a ledger row,
# resolve a voucher number, build native XML, or invoke SaveVchFromXML.
# -----------------------------------------------------------------------------
function Test-OfflinePurchaseDraftPreviewE1 {
    param(
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    $errors = New-Object 'System.Collections.Generic.List[string]'
    $warnings = New-Object 'System.Collections.Generic.List[string]'

    $authUser = Get-OfflineSyncPropertyValue -Object $AuthResult -Names @('user') -DefaultValue $null
    $userName = ([string](Get-OfflineSyncPropertyValue -Object $authUser -Names @('name') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($userName)) {
        [void]$errors.Add('AUTH_REQUIRED: a server-verified BUSY user is required.')
    }
    if ([string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode)) {
        [void]$errors.Add('COMPANY_REQUIRED: authenticated instance and company are required.')
    }

    # Check optional copied scope fields for accidental cross-user/company
    # mixing. Never use those client-provided values to choose a database.
    $requestInstance = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('instanceId') -DefaultValue '')).Trim()
    $requestCompany = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('companyCode') -DefaultValue '')).Trim()
    $requestUser = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('userName') -DefaultValue '')).Trim()
    if ($requestInstance -and $requestInstance -ine $InstanceId) {
        [void]$errors.Add('INSTANCE_MISMATCH: local draft belongs to another instance.')
    }
    if ($requestCompany -and $requestCompany -ine $CompanyCode) {
        [void]$errors.Add('COMPANY_MISMATCH: local draft belongs to another company.')
    }
    if ($requestUser -and $requestUser -ine $userName) {
        [void]$errors.Add('USER_MISMATCH: local draft belongs to another user.')
    }

    $localId = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($localId)) {
        [void]$errors.Add('LOCAL_ID_REQUIRED: the original idempotency identity is missing.')
    }

    $outerType = 0
    $outerTypeText = [string](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue '')
    if (-not [int]::TryParse($outerTypeText, [ref]$outerType) -or $outerType -ne 2) {
        [void]$errors.Add('VOUCHER_TYPE_UNSUPPORTED: preview accepts Purchase (type 2) only.')
    }

    $payload = Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
    $payloadType = 0
    if ($null -eq $payload) {
        [void]$errors.Add('PAYLOAD_REQUIRED: original LOCAL draft snapshot is missing.')
    }
    else {
        $payloadTypeText = [string](Get-OfflineSyncPropertyValue -Object $payload -Names @('vchType') -DefaultValue '')
        if (-not [int]::TryParse($payloadTypeText, [ref]$payloadType) -or $payloadType -ne 2) {
            [void]$errors.Add('PAYLOAD_TYPE_MISMATCH: payload.vchType must equal 2.')
        }
    }

    $series = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchSeries') -DefaultValue '')).Trim()
    $payloadSeries = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('vchSeries') -DefaultValue '')).Trim()
    if (-not $series) { $series = $payloadSeries }
    if (-not $series) {
        [void]$errors.Add('VOUCHER_SERIES_REQUIRED: Purchase series is missing.')
    }
    elseif ($payloadSeries -and $series -cne $payloadSeries) {
        [void]$errors.Add('VOUCHER_SERIES_MISMATCH: stored series differs from snapshot.')
    }

    $requestedNo = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchNo') -DefaultValue '')).Trim()
    $payloadNo = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('vchNo') -DefaultValue '')).Trim()
    if ($requestedNo -and $payloadNo -and $requestedNo -cne $payloadNo) {
        [void]$warnings.Add('Voucher number differs between local record and snapshot; native numbering must be resolved afresh.')
    }
    # A missing number is allowed for preview; actual native numbering can
    # ONLY be selected by the authoritative server after approval checks.

    $dateText = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('voucherDate') -DefaultValue '')).Trim()
    $payloadDate = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('date') -DefaultValue '')).Trim()
    if (-not $dateText) { $dateText = $payloadDate }
    $isoDate = ''
    try {
        if (-not $dateText) { throw 'missing date' }
        $isoDate = ConvertTo-OfflineSyncNumberingDate -Value $dateText
    }
    catch {
        [void]$errors.Add('INVALID_VOUCHER_DATE: Purchase date is missing or invalid.')
    }
    if ($isoDate -and $payloadDate) {
        try {
            $payloadIsoDate = ConvertTo-OfflineSyncNumberingDate -Value $payloadDate
            if ($payloadIsoDate -cne $isoDate) {
                [void]$errors.Add('VOUCHER_DATE_MISMATCH: stored date differs from snapshot.')
            }
        }
        catch {
            [void]$errors.Add('INVALID_PAYLOAD_DATE: payload.date is invalid.')
        }
    }

    $party = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('party') -DefaultValue '')).Trim()
    $purchaseType = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('purchaseType') -DefaultValue '')).Trim()
    if (-not $party) { [void]$errors.Add('PARTY_REQUIRED: supplier account is missing.') }
    if (-not $purchaseType) { [void]$errors.Add('PURCHASE_TYPE_REQUIRED: purchase type is missing.') }

    $rawItems = Get-OfflineSyncPropertyValue -Object $payload -Names @('items') -DefaultValue $null
    $items = @($rawItems | Where-Object { $null -ne $_ })
    if ($items.Count -eq 0) {
        [void]$errors.Add('ITEMS_REQUIRED: at least one Purchase item is required.')
    }
    $line = 0
    foreach ($item in $items) {
        $line++
        $itemName = ([string](Get-OfflineSyncPropertyValue -Object $item -Names @('itemName') -DefaultValue '')).Trim()
        if (-not $itemName) {
            [void]$errors.Add("ITEM_NAME_REQUIRED: Purchase item $line is missing a native item name.")
        }
        $qtyValue = Get-OfflineSyncPropertyValue -Object $item -Names @('qty') -DefaultValue 0
        $qty = [decimal]0
        if (-not [decimal]::TryParse([string]$qtyValue,
            [System.Globalization.NumberStyles]::Number,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [ref]$qty) -or $qty -le [decimal]0) {
            [void]$errors.Add("ITEM_QTY_INVALID: Purchase item $line must have positive quantity.")
        }
        $amountValue = Get-OfflineSyncPropertyValue -Object $item -Names @('amount') -DefaultValue $null
        $amount = [decimal]0
        if ($null -eq $amountValue -or -not [decimal]::TryParse([string]$amountValue,
            [System.Globalization.NumberStyles]::Number,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [ref]$amount)) {
            [void]$errors.Add("ITEM_AMOUNT_INVALID: Purchase item $line has no valid amount.")
        }
    }

    $sundries = @((Get-OfflineSyncPropertyValue -Object $payload -Names @('billSundries') -DefaultValue $null) |
        Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string](Get-OfflineSyncPropertyValue -Object $_ -Names @('name') -DefaultValue '')) })
    $references = @((Get-OfflineSyncPropertyValue -Object $payload -Names @('refEntries') -DefaultValue $null) |
        Where-Object { $null -ne $_ })
    if ($sundries.Count -gt 0) {
        [void]$warnings.Add('Purchase Bill Sundries require native master-driven accounting and SQL readback; Sale-only parity is insufficient.')
    }
    if ($references.Count -gt 0) {
        [void]$warnings.Add('Purchase bill-by-bill references require independent native Tran3 verification.')
    }
    if (-not (Get-OfflineSyncPropertyValue -Object $payload -Names @('supplierBillNo') -DefaultValue '')) {
        [void]$warnings.Add('Supplier bill number is blank; check the selected Purchase series native requirements.')
    }

    # Return descriptive structural preview ONLY. Never claim that native
    # posting is permitted, regardless of how many in-memory checks pass.
    return @{
        success = ($errors.Count -eq 0)
        readOnly = $true
        nativePostingAuthorized = $false
        status = 'STRUCTURE_PREVIEW_ONLY'
        vchType = 2
        itemCount = $items.Count
        sundryCount = $sundries.Count
        referenceCount = $references.Count
        series = $series
        voucherDate = $isoDate
        errors = @($errors.ToArray())
        warnings = @($warnings.ToArray())
        outstandingNativeChecks = @(
            'SERVER_SIDE_VOUCHER_PERMISSIONS',
            'NATIVE_PURCHASE_TYPE_AND_SERIES',
            'NATIVE_PARTY_ITEM_AND_BILL_SUNDRY_MASTERS',
            'NUMBERING_AND_APPROVAL_POLICY',
            'PURCHASE_TRAN1_TRAN2_TRAN3_ACCOUNTING_PARITY',
            'DURABLE_SINGLE_ATTEMPT_RECONCILIATION'
        )
    }
}


# -----------------------------------------------------------------------------
# E2: READ-ONLY NATIVE PURCHASE READINESS (VchType 2 ONLY)
# This is NOT an HTTP route and is NEVER a native posting authorization.
# It reads the authenticated company's CURRENT fiscal Master1 and numbering
# configuration, then rechecks the current server-side party/item permissions.
# No offline ledger claim/update, no voucher number reservation, no BUSY COM
# save, and no Tran1/Tran2/Tran3 writes are performed here.
# -----------------------------------------------------------------------------
function Test-OfflinePurchaseNativeReadinessE2 {
    param(
        [Parameter(Mandatory = $true)]$Data,
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode
    )

    $errors = New-Object 'System.Collections.Generic.List[string]'
    $warnings = New-Object 'System.Collections.Generic.List[string]'
    $masterChecks = New-Object 'System.Collections.Generic.List[object]'
    $numberingSource = ''
    $permissionsVerified = $false
    $nativeMastersVerified = $false
    $numberingVerified = $false
    $connection = $null

    $structure = Test-OfflinePurchaseDraftPreviewE1 -Data $Data `
        -AuthResult $AuthResult -InstanceId $InstanceId -CompanyCode $CompanyCode

    if (-not $structure.success) {
        foreach ($message in @($structure.errors)) { [void]$errors.Add([string]$message) }
    }
    foreach ($message in @($structure.warnings)) { [void]$warnings.Add([string]$message) }

    if ($errors.Count -eq 0) {
        try {
            $payload = Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
            $series = ([string]$structure.series).Trim()
            $dateText = ([string]$structure.voucherDate).Trim()

            if ($series.Length -gt 128 -or $series -match '[\x00-\x1f]') {
                throw 'INVALID_SERIES: series contains unsupported characters or exceeds 128 characters.'
            }

            foreach ($required in @('Get-BusyCloudFastConfigDbContext',
                                   'Get-WebNumberingConfig',
                                   'Get-VoucherSeries',
                                   'Test-VoucherPartyAccountAccess',
                                   'Test-VoucherItemGroupAccess')) {
                if (-not (Get-Command $required -CommandType Function -ErrorAction SilentlyContinue)) {
                    throw ('DEPENDENCY_MISSING: ' + $required)
                }
            }

            # The resolver chooses the fiscal database from authenticated server
            # context, never from payload fields. All queries are SELECT-only.
            $ctx = Get-BusyCloudFastConfigDbContext `
                -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -eq $ctx -or $null -eq $ctx.connection) {
                throw 'CURRENT_FISCAL_DATABASE_UNAVAILABLE'
            }
            $connection = $ctx.connection
            $isSql = ([int]$ctx.dbType -eq 1)

            $masters = New-Object 'System.Collections.Generic.List[object]'
            [void]$masters.Add(@{ kind = 'SUPPLIER'; type = 2; name = ([string]$payload.party).Trim() })
            [void]$masters.Add(@{ kind = 'PURCHASE_TYPE'; type = 14; name = ([string]$payload.purchaseType).Trim() })
            $line = 0
            foreach ($item in @($payload.items)) {
                $line++
                [void]$masters.Add(@{ kind = ('ITEM_' + $line); type = 6; name = ([string]$item.itemName).Trim() })
            }
            foreach ($sundry in @($payload.billSundries)) {
                if ($null -eq $sundry) { continue }
                $sundryName = ([string](Get-OfflineSyncPropertyValue -Object $sundry -Names @('name') -DefaultValue '')).Trim()
                if ($sundryName) {
                    [void]$masters.Add(@{ kind = 'BILL_SUNDRY'; type = 9; name = $sundryName })
                }
            }

            $masterValid = $true
            foreach ($master in $masters) {
                $name = ([string]$master.name).Trim()
                $kind = [string]$master.kind
                $type = [int]$master.type
                if (-not $name -or $name.Length -gt 256 -or $name -match '[\x00-\x1f]') {
                    $masterValid = $false
                    [void]$errors.Add('INVALID_MASTER_NAME: ' + $kind)
                    continue
                }
                $row = Invoke-OfflineSyncQuerySingle -Connection $connection `
                    -IsSqlServer $isSql `
                    -Sql 'SELECT COUNT(*) AS MatchCount FROM Master1 WHERE MasterType = @MasterType AND LTRIM(RTRIM([Name])) = @Name' `
                    -Parameters @{ MasterType = $type; Name = $name }
                $count = 0
                if ($null -ne $row) { $count = [int]$row.MatchCount }
                [void]$masterChecks.Add(@{ kind = $kind; name = $name; masterType = $type; matches = $count })
                if ($count -ne 1) {
                    $masterValid = $false
                    [void]$errors.Add('MASTER_NOT_UNIQUE_OR_MISSING: ' + $kind + ' (' + $name + '), matches=' + $count)
                }
            }
            $nativeMastersVerified = $masterValid

            # A numbering lookup alone can accept a bare series name that
            # belongs to a different voucher type. Require an explicitly typed
            # Purchase (2) series from the active voucher-series lookup.
            $seriesResult = Get-VoucherSeries -VchType 2 -InstanceId $InstanceId -CompanyCode $CompanyCode
            $exactPurchaseSeries = $false
            if ($null -ne $seriesResult -and $seriesResult.success) {
                foreach ($knownSeries in @($seriesResult.data)) {
                    if ($null -eq $knownSeries) { continue }
                    $knownType = 0
                    [void][int]::TryParse([string]$knownSeries.vchType, [ref]$knownType)
                    $knownName = Normalize-OfflineSyncSeriesName -Value ([string]$knownSeries.name) -VchType 2
                    if ($knownType -eq 2 -and $knownName -ieq $series) {
                        $exactPurchaseSeries = $true
                        break
                    }
                }
            }
            if (-not $exactPurchaseSeries) {
                [void]$errors.Add('PURCHASE_SERIES_TYPE_NOT_VERIFIED')
            }

            # Read-only, authoritative current numbering settings. NEVER copy
            # a previewed next number back into the draft or reserve it here.
            $numbering = Get-WebNumberingConfig -VchType 2 -SeriesName $series `
                -VoucherDate $dateText -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -eq $numbering -or -not $numbering.success -or $null -eq $numbering.data) {
                [void]$errors.Add('PURCHASE_SERIES_OR_NUMBERING_UNAVAILABLE')
            }
            else {
                $numberingSource = ([string]$numbering.data.source).Trim().ToUpperInvariant()
                if (@('WEB','BUSY') -notcontains $numberingSource -or
                    ($numberingSource -eq 'WEB' -and -not [bool]$numbering.data.is_active)) {
                    [void]$errors.Add('PURCHASE_NUMBERING_INACTIVE_OR_UNKNOWN')
                }
                else {
                    $numberingVerified = $exactPurchaseSeries
                }
            }

            # Permission checks are run against the same authenticated company.
            # They are not a substitute for native accounting/approval policy.
            $partyCheck = Test-VoucherPartyAccountAccess -AuthResult $AuthResult `
                -Data $payload -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
            $itemCheck = Test-VoucherItemGroupAccess -AuthResult $AuthResult `
                -Data $payload -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true

            if ($null -eq $partyCheck -or -not $partyCheck.success -or -not $partyCheck.allowed) {
                [void]$errors.Add('CURRENT_SUPPLIER_PERMISSION_NOT_VERIFIED')
            }
            if ($null -eq $itemCheck -or -not $itemCheck.success -or -not $itemCheck.allowed) {
                [void]$errors.Add('CURRENT_ITEM_PERMISSION_NOT_VERIFIED')
            }
            $permissionsVerified = ($null -ne $partyCheck -and $null -ne $itemCheck -and
                $partyCheck.success -and $partyCheck.allowed -and
                $itemCheck.success -and $itemCheck.allowed)
        }
        catch {
            [void]$errors.Add('NATIVE_READINESS_CHECK_FAILED: ' + $_.Exception.Message)
        }
        finally {
            if ($null -ne $connection) {
                try { $connection.Close() } catch {}
                try { $connection.Dispose() } catch {}
            }
        }
    }

    [void]$warnings.Add('Read-only master/numbering values may change before posting. Recheck at posting time.')
    [void]$warnings.Add('Purchase totals, tax, Bill Sundry arithmetic and Tran1/Tran2/Tran3 reconciliation are NOT approved.')
    return @{
        success = ($errors.Count -eq 0)
        readOnly = $true
        nativePostingAuthorized = $false
        status = if ($errors.Count -eq 0) { 'NATIVE_READINESS_PREVIEW_ONLY' } else { 'NATIVE_READINESS_FAILED' }
        vchType = 2
        localId = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
        currentMasterChecks = @($masterChecks.ToArray())
        nativeMastersVerified = $nativeMastersVerified
        numberingVerified = $numberingVerified
        numberingSource = $numberingSource
        permissionsVerified = $permissionsVerified
        errors = @($errors.ToArray())
        warnings = @($warnings.ToArray())
        outstandingChecks = @('SERVER_AUTHENTICATED_HTTP_ROUTE',
            'PURCHASE_BUSINESS_ACCOUNTING_AND_TAX',
            'PURCHASE_TRAN1_TRAN2_TRAN3_READBACK',
            'DURABLE_IDEMPOTENCY_AND_COM_OUTCOME')
    }
}


# -----------------------------------------------------------------------------
# E3B: READ-ONLY SIMPLE PURCHASE NATIVE ROW RECONCILIATION
# Calibrated to a real Comp0005 fixture (14165, VchType=2, Rs.6001).
# This verifies ONLY the simple no-Bill-Sundry Purchase shape seen in that
# fixture. It must NEVER be used to authorize posting, mark a LOCAL voucher as
# SYNCING/SYNCED, or infer correctness of tax/discount/sundry arrangements.
# -----------------------------------------------------------------------------
function Test-OfflinePurchaseSimpleNativeSnapshotE3B {
    param(
        $Headers,
        $Accounts,
        $Items,
        $Sundries,
        $References,
        [int]$ExpectedVchCode = 0
    )

    $errors = New-Object 'System.Collections.Generic.List[string]'
    $warnings = New-Object 'System.Collections.Generic.List[string]'
    $headersFound = @($Headers | Where-Object { $null -ne $_ })
    $accountRows = @($Accounts | Where-Object { $null -ne $_ })
    $itemRows = @($Items | Where-Object { $null -ne $_ })
    $sundryRows = @($Sundries | Where-Object { $null -ne $_ })
    $refRows = @($References | Where-Object { $null -ne $_ })

    $voucherCode = 0
    $headerAmount = [decimal]0
    $accountTotal = [decimal]0
    $itemTotal = [decimal]0
    $partyCode = 0

    if ($headersFound.Count -ne 1) {
        [void]$errors.Add('E3B_HEADER_COUNT_NOT_ONE')
    } else {
        $header = $headersFound[0]
        try {
            $voucherCode = [int]$header.VchCode
            $partyCode = [int]$header.MasterCode1
            $headerAmount = [decimal]$header.VchAmtBaseCur
            if ([int]$header.VchType -ne 2 -or $voucherCode -le 0 -or
                $partyCode -le 0 -or [int]$header.VchSeriesCode -le 0 -or
                $headerAmount -le 0 -or
                [string]::IsNullOrWhiteSpace(([string]$header.VchNo).Trim()) -or
                [string]::IsNullOrWhiteSpace((Get-OfflineSyncDateKey -Value $header.Date))) {
                [void]$errors.Add('E3B_INVALID_PURCHASE_HEADER')
            }
            if ($ExpectedVchCode -gt 0 -and $voucherCode -ne $ExpectedVchCode) {
                [void]$errors.Add('E3B_VOUCHER_CODE_MISMATCH')
            }
        } catch {
            [void]$errors.Add('E3B_INVALID_HEADER_AMOUNT_OR_IDENTITY')
        }
    }

    # Do not extrapolate a no-sundry fixture to purchases containing VAT,
    # freight, discounts or third-ledger adjustments. Those need native samples.
    if ($sundryRows.Count -gt 0) {
        [void]$errors.Add('E3B_BILL_SUNDRY_PURCHASE_NOT_YET_VERIFIED')
    }
    if ($accountRows.Count -ne 2) {
        [void]$errors.Add('E3B_SIMPLE_PURCHASE_REQUIRES_TWO_ACCOUNT_ROWS')
    } else {
        try {
            $supplierRows = @($accountRows | Where-Object { [int]$_.MasterCode1 -eq $partyCode })
            $purchaseRows = @($accountRows | Where-Object { [int]$_.MasterCode1 -ne $partyCode })
            if ($supplierRows.Count -ne 1 -or $purchaseRows.Count -ne 1) {
                [void]$errors.Add('E3B_ACCOUNT_IDENTITY_MISMATCH')
            } else {
                $supplierAmount = [decimal]$supplierRows[0].Value1
                $purchaseAmount = [decimal]$purchaseRows[0].Value1
                $accountTotal = $supplierAmount + $purchaseAmount
                if ([math]::Abs($supplierAmount - $headerAmount) -gt [decimal]0.02 -or
                    [math]::Abs($purchaseAmount + $headerAmount) -gt [decimal]0.02 -or
                    [math]::Abs($accountTotal) -gt [decimal]0.02) {
                    [void]$errors.Add('E3B_ACCOUNT_AMOUNT_OR_SIGN_MISMATCH')
                }
            }
        } catch {
            [void]$errors.Add('E3B_ACCOUNT_AMOUNT_NOT_READABLE')
        }
    }

    if ($itemRows.Count -lt 1) {
        [void]$errors.Add('E3B_NO_PURCHASE_ITEM_ROWS')
    } else {
        try {
            $seenNumbers = @{}
            foreach ($item in $itemRows) {
                $number = [int]$item.SrNo
                if ($number -le 0 -or $seenNumbers.ContainsKey($number) -or
                    [int]$item.MasterCode1 -le 0 -or
                    [decimal]$item.Value1 -le 0 -or [decimal]$item.D5 -le 0) {
                    [void]$errors.Add('E3B_ITEM_IDENTITY_QUANTITY_OR_AMOUNT_INVALID')
                    break
                }
                $seenNumbers[$number] = $true
                # Native fixture's D5 contains the item amount, unlike Value3
                # which appears to hold the rate. The E3B scope is limited.
                $itemTotal += [decimal]$item.D5
            }
            if ([math]::Abs($itemTotal - $headerAmount) -gt [decimal]0.02) {
                [void]$errors.Add('E3B_ITEM_AMOUNT_SUM_MISMATCH')
            }
        } catch {
            [void]$errors.Add('E3B_ITEM_AMOUNT_NOT_READABLE')
        }
    }

    if ($refRows.Count -ne 1) {
        [void]$errors.Add('E3B_EXPECTED_ONE_SUPPLIER_NEW_REFERENCE')
    } else {
        try {
            $r = $refRows[0]
            if ([int]$r.RecType -ne 1 -or [int]$r.Method -ne 1 -or
                [int]$r.MasterCode1 -ne $partyCode -or
                [int]$r.NewRefVchType -ne 2 -or
                [int]$r.NewRefVchCode -ne $voucherCode -or
                [math]::Abs([decimal]$r.Value1 - $headerAmount) -gt [decimal]0.02) {
                [void]$errors.Add('E3B_NEW_REFERENCE_IDENTITY_OR_AMOUNT_MISMATCH')
            }
        } catch {
            [void]$errors.Add('E3B_NEW_REFERENCE_NOT_READABLE')
        }
    }

    [void]$warnings.Add('E3B is a read-only SIMPLE Purchase native fixture check; it cannot validate the original LOCAL payload.')
    [void]$warnings.Add('No native Purchase Bill Sundry/discount/tax parity is established by the available historical fixtures.')
    [void]$warnings.Add('A matched fixture does not authorize native COM posting or a SYNCED transition.')

    return @{
        success = ($errors.Count -eq 0)
        readOnly = $true
        nativePostingAuthorized = $false
        syncTransitionAuthorized = $false
        scope = 'SIMPLE_PURCHASE_NATIVE_FIXTURE_NO_SUNDRIES_ONLY'
        vchType = 2
        vchCode = $voucherCode
        headerAmount = [double]$headerAmount
        itemTotal = [double]$itemTotal
        accountBalance = [double]$accountTotal
        accountRows = $accountRows.Count
        itemRows = $itemRows.Count
        sundryRows = $sundryRows.Count
        referenceRows = $refRows.Count
        errors = @($errors.ToArray())
        warnings = @($warnings.ToArray())
    }
}

# Read-only native SQL wrapper for the historical fixture or any other existing
# simple Purchase record in the authenticated TEST company. This function is not
# an HTTP route, and it does not search for or mutate offline ledger records.
function Get-OfflinePurchaseNativeSqlFixtureE3B {
    param(
        [Parameter(Mandatory = $true)]$AuthResult,
        [Parameter(Mandatory = $true)][string]$InstanceId,
        [Parameter(Mandatory = $true)][string]$CompanyCode,
        [Parameter(Mandatory = $true)][int]$VchCode
    )

    $deny = @{
        success = $false; readOnly = $true; nativePostingAuthorized = $false
        syncTransitionAuthorized = $false; vchType = 2; vchCode = $VchCode
        errors = @('E3B_READ_ONLY_NATIVE_LOOKUP_NOT_AVAILABLE')
    }
    $user = Get-OfflineSyncPropertyValue -Object $AuthResult -Names @('user') -DefaultValue $null
    $userName = ([string](Get-OfflineSyncPropertyValue -Object $user -Names @('name') -DefaultValue '')).Trim()
    if ([string]::IsNullOrWhiteSpace($userName) -or $VchCode -le 0 -or
        $InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        $deny.errors = @('E3B_AUTH_OR_TEST_COMPANY_SCOPE_REQUIRED')
        return $deny
    }

    $connection = $null
    try {
        foreach ($required in @('Get-BusyCloudFastConfigDbContext', 'Get-C192NativeReadRows')) {
            if (-not (Get-Command $required -CommandType Function -ErrorAction SilentlyContinue)) {
                throw ('E3B_MISSING_DEPENDENCY: ' + $required)
            }
        }
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection -or [int]$ctx.dbType -ne 1) {
            throw 'E3B_CURRENT_SQL_FISCAL_CONNECTION_UNAVAILABLE'
        }
        $connection = $ctx.connection
        $p = @{ Code = $VchCode }
        $heads = @(Get-C192NativeReadRows -Connection $connection -IsSqlServer $true -Sql @'
SELECT [VchCode],[VchType],[VchNo],[Date],[VchSeriesCode],[MasterCode1],[VchAmtBaseCur]
FROM [Tran1] WHERE [VchType]=2 AND [VchCode]=@Code
'@ -Parameters $p)
        $details = @(Get-C192NativeReadRows -Connection $connection -IsSqlServer $true -Sql @'
SELECT [RecType],[SrNo],[MasterCode1],[Value1],[Value2],[Value3],[D5]
FROM [Tran2] WHERE [VchType]=2 AND [VchCode]=@Code AND [RecType] IN (1,2,3)
ORDER BY [RecType],[SrNo]
'@ -Parameters $p)
        $refs = @(Get-C192NativeReadRows -Connection $connection -IsSqlServer $true -Sql @'
SELECT [RecType],[MasterCode1],[Method],[No],[Value1],[NewRefVchType],[NewRefVchCode]
FROM [Tran3] WHERE [VchType]=2 AND [VchCode]=@Code
'@ -Parameters $p)

        return Test-OfflinePurchaseSimpleNativeSnapshotE3B `
            -Headers @($heads) `
            -Accounts @($details | Where-Object { [int]$_.RecType -eq 1 }) `
            -Items @($details | Where-Object { [int]$_.RecType -eq 2 }) `
            -Sundries @($details | Where-Object { [int]$_.RecType -eq 3 }) `
            -References @($refs) -ExpectedVchCode $VchCode
    } catch {
        $deny.errors = @('E3B_NATIVE_READ_FAILED: ' + $_.Exception.Message)
        return $deny
    } finally {
        if ($null -ne $connection) {
            try { $connection.Close() } catch {}
            try { $connection.Dispose() } catch {}
        }
    }
}


# -----------------------------------------------------------------------------
# E5 FAST-TRACK: MANUAL ONE-SHOT SIMPLE PURCHASE (Comp0005 TEST / fiscal 2026).
# This is NOT enabled by default, not an automatic sync, and not suitable for
# Purchase bills with sundries, Against references, partial payments, or other
# accounting not present in the verified native historical Purchase fixture.
# Keep exactly one native COM attempt and fail closed on ambiguous outcomes.
# -----------------------------------------------------------------------------
# E8M: pure, read-only validation of the original manual voucher number.
# This function performs NO database, ledger, network, or COM actions.
# For auto-numbered series it is not called; the live native next number wins.
function Test-E8OriginalManualPurchaseNumber {
    param([Parameter(Mandatory=$true)]$Data)
    $original = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchNo') -DefaultValue '')).Trim()
    $payload = Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
    $captured = ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('vchNo') -DefaultValue '')).Trim()
    if (-not $original -or -not $captured) {
        return @{ success=$false; errorCode='E8_MANUAL_NUMBER_REQUIRED';
            error='For a native manual-number Purchase series, enter a voucher number when first saving LOCAL.' }
    }
    if ($original.Length -gt 50 -or $original -match '[\x00-\x1f]' -or
        $captured.Length -gt 50 -or $captured -match '[\x00-\x1f]') {
        return @{ success=$false; errorCode='E8_MANUAL_NUMBER_INVALID';
            error='Original manual Purchase voucher number has invalid characters or length.' }
    }
    if ($original -cne $captured) {
        return @{ success=$false; errorCode='E8_MANUAL_NUMBER_CHANGED';
            error='Original manual Purchase number differs from the immutable LOCAL voucher snapshot.' }
    }
    return @{ success=$true; vchNo=$original }
}

function Invoke-OfflinePurchaseFastTrackE5 {
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )

    $localId = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
    $deny = {
        param([string]$Code, [string]$Message, [int]$Status = 422)
        return @{ success=$false; created=$false; nativeSaveAttempted=$false;
            retryable=$false; canRetry=$false; httpStatus=$Status;
            errorCode=$Code; error=$Message; localId=$localId }
    }

    # E12: Universal native Purchase synchronization. Authority comes from the
    # authenticated server-side instance/company/user, live BUY settings and
    # the durable per-company ledger -- NEVER from company code or env flags.
    # Only NEW, explicitly marked LOCAL Purchase records enter auto queue;
    # existing drafts and REVIEW_REQUIRED identities remain ineligible.
    $intent = [string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e5ExplicitOneShot') -DefaultValue '')
    $isE8Auto = ($intent -cin @('PURCHASE_NATIVE_AUTO_V1','PURCHASE_COMP0005_AUTO_V1'))
    if ($isE8Auto) {
        if ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e8NewPurchaseAutoRecord') -DefaultValue '') -cne 'NEW_LOCAL_PURCHASE_V1') {
            return (& $deny 'PURCHASE_NEW_LOCAL_MARKER_REQUIRED' 'Original new-LOCAL-Purchase eligibility marker missing.' 403)
        }
    } elseif ($intent -cnotin @('PURCHASE_NATIVE_MANUAL_V1','PURCHASE_COMP0005_MANUAL')) {
        return (& $deny 'PURCHASE_SYNC_INTENT_REQUIRED' 'New-LOCAL-Purchase auto or explicit manual sync intent required.' 403)
    }
    $previewOnly = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e5PilotPreviewOnly') -DefaultValue '') -ceq 'READ_ONLY')
    if ($localId.Length -lt 8 -or $localId.Length -gt 100 -or $localId -match '[\x00-\x1f]') {
        return (& $deny 'E5_LOCAL_ID_INVALID' 'Original immutable localId is required.' 400)
    }
    $user = Get-OfflineSyncPropertyValue -Object $AuthResult -Names @('user') -DefaultValue $null
    $userName = ([string](Get-OfflineSyncPropertyValue -Object $user -Names @('name') -DefaultValue '')).Trim()
    if (-not $userName) {
        return (& $deny 'AUTH_REQUIRED' 'Log in to the original BUSY user before this manual sync.' 401)
    }
    # The request contains only the immutable local snapshot, not a fresh form.
    # These scope fields are included by our manual browser helper. Never trust
    # them to select a company, but reject a mismatch with the auth context.
    if (([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('instanceId') -DefaultValue '')).Trim() -cne $InstanceId -or
        ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('companyCode') -DefaultValue '')).Trim() -cne $CompanyCode -or
        ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('userName') -DefaultValue '')).Trim() -cne $userName) {
        return (& $deny 'E5_SCOPE_MISMATCH' 'Original LOCAL user/company does not match authenticated context.' 403)
    }
    # E6: existing LOCAL drafts retain their immutable requested series. Only an
    # explicitly selected native Purchase series can be used as a posting
    # destination. Scope and source snapshot are still kept in the ledger.
    $sourceSeries = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('requestedVchSeries') -DefaultValue '')).Trim()
    $nativeSeriesChoice = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e6NativeSeries') -DefaultValue '')).Trim()
    $effectiveData = Copy-OfflineSyncObject -Object $Data
    $explicitNativeNo = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e6NativeVoucherNo') -DefaultValue '')).Trim()
    if ($explicitNativeNo -and -not $nativeSeriesChoice) {
        return (& $deny 'E6_NUMBER_WITHOUT_SERIES' 'Explicit native number requires an explicitly selected native Purchase series.')
    }
    if ($isE8Auto -and ($nativeSeriesChoice -or $explicitNativeNo)) {
        return (& $deny 'E8_SERIES_OVERRIDE_FORBIDDEN' 'Automatic Purchase must use the immutable LOCAL-selected native series; no posting-time override.' 422)
    }
    if ($explicitNativeNo.Length -gt 50 -or $explicitNativeNo -match '[\x00-\x1f]') {
        return (& $deny 'E6_INVALID_NATIVE_NUMBER' 'Invalid native Purchase voucher number.')
    }
    if ($nativeSeriesChoice) {
        if (-not $sourceSeries -or $nativeSeriesChoice.Length -gt 100 -or
            $nativeSeriesChoice -match '[\x00-\x1f]' -or $nativeSeriesChoice -ieq $sourceSeries) {
            return (& $deny 'E6_NATIVE_SERIES_OVERRIDE_INVALID' 'Destination series must be an explicitly different native Purchase series.')
        }
        $effectiveData | Add-Member -MemberType NoteProperty -Name requestedVchSeries -Value $nativeSeriesChoice -Force
        $effectiveData.payload | Add-Member -MemberType NoteProperty -Name vchSeries -Value $nativeSeriesChoice -Force
        if ($explicitNativeNo) {
            $effectiveData | Add-Member -MemberType NoteProperty -Name requestedVchNo -Value $explicitNativeNo -Force
        }
    }
    $structure = Test-OfflinePurchaseDraftPreviewE1 -Data $effectiveData `
        -AuthResult $AuthResult -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $structure.success) {
        return (& $deny 'E5_STRUCTURE_INVALID' (@($structure.errors) -join '; '))
    }
    # E8D: structural / SQL date keys are ISO (yyyy-MM-dd), but BUSY's native
    # SaveVchFromXML Date and new-reference DueDate must use dd-MM-yyyy, as in
    # the successful LIVE Purchase XML. Validate BEFORE any durable ledger claim.
    $nativeBusyDate = ''
    try {
        $parsedBusyDate = [datetime]::ParseExact(
            ([string]$structure.voucherDate).Trim(), 'yyyy-MM-dd',
            [System.Globalization.CultureInfo]::InvariantCulture)
        $nativeBusyDate = $parsedBusyDate.ToString(
            'dd-MM-yyyy', [System.Globalization.CultureInfo]::InvariantCulture)
        if ((ConvertTo-OfflineSyncNumberingDate -Value $nativeBusyDate) -cne
            ([string]$structure.voucherDate).Trim()) {
            throw 'Date roundtrip mismatch'
        }
    } catch {
        return (& $deny 'E8D_NATIVE_PURCHASE_DATE_INVALID' 'Original LOCAL voucher date cannot be represented safely for native BUSY XML. No posting.' 422)
    }
    $payload = Copy-OfflineSyncObject -Object $effectiveData.payload
    # Never drop even one named Bill Sundry. Validate every native master and
    # sign after the authenticated current-fiscal SQL connection is acquired.
    $rawSundries = @((Get-OfflineSyncPropertyValue -Object $payload -Names @('billSundries') -DefaultValue @()) | Where-Object { $null -ne $_ })
    $expectedSundries = @()
    if (@((Get-OfflineSyncPropertyValue -Object $payload -Names @('linkedOrder') -DefaultValue $null) | Where-Object { $null -ne $_ }).Count -gt 0 -or
        @((Get-OfflineSyncPropertyValue -Object $payload -Names @('linkedChallans') -DefaultValue @()) | Where-Object { $null -ne $_ }).Count -gt 0 -or
        ([string](Get-OfflineSyncPropertyValue -Object $payload -Names @('inputType') -DefaultValue '')).Trim() -notin @('', '1')) {
        return (& $deny 'E5_LINKED_DOCUMENT_NOT_SUPPORTED' 'Only direct Purchases without linked documents are supported by this pilot.')
    }
    if (@((Get-OfflineSyncPropertyValue -Object $payload -Names @('settlements') -DefaultValue @()) | Where-Object { $null -ne $_ }).Count -gt 0) {
        return (& $deny 'E5_SETTLEMENTS_UNSUPPORTED' 'Purchase settlement rows are not supported by this simple pilot.')
    }
    $expectedLines = @((Get-OfflineSyncPropertyValue -Object $payload -Names @('items') -DefaultValue @()) | Where-Object { $null -ne $_ })
    if ($expectedLines.Count -lt 1 -or $expectedLines.Count -gt 20) {
        return (& $deny 'E5_ITEM_COUNT_UNSUPPORTED' 'E5 supports one to twenty Purchase item lines.')
    }
    [decimal]$expectedTotal = 0
    foreach ($line in $expectedLines) {
        try {
            $qty = [decimal]$line.qty; $amount = [decimal]$line.amount
            if ($qty -le 0 -or $amount -le 0 -or $amount -gt 999999999) { throw 'invalid quantity or amount' }
            $expectedTotal += $amount
        } catch {
            return (& $deny 'E5_BAD_ITEM_AMOUNT' 'All item quantities and amounts must be positive native values.')
        }
    }
    if ($expectedTotal -le 0) {
        return (& $deny 'E5_EMPTY_TOTAL' 'The Purchase total must be positive.')
    }
    $refs = @((Get-OfflineSyncPropertyValue -Object $payload -Names @('refEntries') -DefaultValue @()) | Where-Object { $null -ne $_ })
    if ($refs.Count -gt 1) {
        return (& $deny 'E5_SPLIT_REFERENCES_UNSUPPORTED' 'Only one full-amount New Reference is supported.')
    }
    # E7: preserve the LOCAL reference amount. Its value must be compared to
    # authenticated native-master-driven NET, not gross items. We can check
    # the reference type here; the amount is checked after the master lookup.
    if ($refs.Count -eq 1) {
        try {
            if ([int]$refs[0].refType -ne 1) { throw 'not a New Reference' }
        } catch {
            return (& $deny 'E7_REFERENCE_TYPE_UNSUPPORTED' 'Only a single New Reference is supported by this test pilot.')
        }
    }

    # Read-only real native masters, current company permissions, and series.
    $readiness = Test-OfflinePurchaseNativeReadinessE2 -Data $effectiveData `
        -AuthResult $AuthResult -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $readiness.success -or -not $readiness.nativeMastersVerified -or
        -not $readiness.permissionsVerified -or -not $readiness.numberingVerified) {
        return (& $deny 'E5_NATIVE_READINESS_FAILED' (@($readiness.errors) -join '; '))
    }
    if (-not (Get-Command Get-VoucherApprovalConfig -CommandType Function -ErrorAction SilentlyContinue)) {
        return (& $deny 'E5_APPROVAL_CHECK_UNAVAILABLE' 'Current Purchase approval configuration cannot be verified.')
    }
    $approval = Get-VoucherApprovalConfig -VchType 2 -InstanceId $InstanceId -CompanyCode $CompanyCode
    if ($null -eq $approval -or -not $approval.success) {
        return (& $deny 'E5_APPROVAL_READ_FAILED' 'Purchase approval configuration was not available.')
    }
    $approvalMode = -1
    try { $approvalMode = [int]$approval.data.approval_mode_value } catch {}
    if ($approvalMode -notin @(0,1,2,3)) {
        return (& $deny 'E5_APPROVAL_MODE_UNKNOWN' 'Native Purchase approval mode is unknown; no posting.' 409)
    }
    if ($approvalMode -in @(2,3)) {
        return (& $deny 'E5_WEB_APPROVAL_REQUIRED' 'Purchase must use the Web Approval workflow. Offline native posting is disabled.' 409)
    }

    $connection = $null
    $ledgerClaimed = $false
    $token = [guid]::NewGuid().ToString('N')
    $postingNo = ''
    $isSql = $false
    $purchaseMutex = $null
    $purchaseMutexHeld = $false
    $sqlAppLockHeld = $false
    $sqlAppLockResource = ''
    $nativeReadConnection = $null
    try {
        # Server-resolved ACTIVE fiscal company, for both SQL and local BDS.
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection -or
            [int]$ctx.dbType -notin @(0,1) -or -not ([string]$ctx.database).Trim()) {
            return (& $deny 'PURCHASE_FISCAL_CONTEXT_UNAVAILABLE' 'Authenticated company current fiscal database cannot be resolved.' 409)
        }
        $connection = $ctx.connection
        $isSql = ([int]$ctx.dbType -eq 1)
        # A shared remote BDS path has no guaranteed cross-host mutex.
        # Fail closed rather than exposing duplicate-posting risk.
        if (-not $isSql -and ([string]$ctx.database).StartsWith('\\')) {
            return (& $deny 'PURCHASE_REMOTE_BDS_REQUIRES_DISTRIBUTED_LOCK' 'Remote shared Access/BDS Purchase auto posting needs distributed locking.' 409)
        }
        # Serialize all Purchase numbers in one CURRENT company + series.
        # Unlike a per-localId lock, this prevents two different LOCAL records
        # racing to post the same MANUAL number or to claim AUTO next number.
        $lockKey = ([string]$ctx.database).ToUpperInvariant()+'|PURCHASE|'+([string]$structure.series).ToUpperInvariant()
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $keyBytes = [System.Text.Encoding]::UTF8.GetBytes($lockKey)
            $keyHash = -join ($sha.ComputeHash($keyBytes) | ForEach-Object { $_.ToString('x2') })
        } finally { $sha.Dispose() }
        $purchaseMutex = [System.Threading.Mutex]::new($false, ('Global\BusyWeb_Purchase_' + $keyHash.Substring(0,32)))
        try { $purchaseMutexHeld = $purchaseMutex.WaitOne(0) }
        catch [System.Threading.AbandonedMutexException] { $purchaseMutexHeld = $true }
        if (-not $purchaseMutexHeld) {
            return (& $deny 'PURCHASE_SERIES_SYNC_IN_PROGRESS' 'Another Purchase is currently posting to this company/series; no COM attempted.' 409)
        }
        if ($isSql) {
            # SQL session app lock additionally protects multiple Main API hosts
            # sharing a SQL fiscal database (a Windows mutex alone cannot).
            $sqlAppLockResource = 'BusyWeb_OfflinePurchase_' + $keyHash.Substring(0,48)
            # Use ADO directly here: the generic helper interprets every
            # local T-SQL @variable as an externally supplied parameter.
            $appCmd = $connection.CreateCommand()
            try {
                $appCmd.CommandText = @'
DECLARE @Result int;
EXEC @Result = sys.sp_getapplock @Resource=@Resource, @LockMode='Exclusive', @LockOwner='Session', @LockTimeout=0;
SELECT @Result;
'@
                $appParam = $appCmd.Parameters.Add('@Resource',[System.Data.SqlDbType]::NVarChar,255)
                $appParam.Value = $sqlAppLockResource
                $appLockCode = [int]$appCmd.ExecuteScalar()
            } finally { $appCmd.Dispose() }
            if ($appLockCode -lt 0) {
                return (& $deny 'PURCHASE_SQL_APPLOCK_BUSY' 'Purchase series is locked by another process; no COM attempted.' 409)
            }
            $sqlAppLockHeld = $true
        }
        # E9: current-company master identity/active-state validation only.
        # NO code/name/configuration allowlist and NO hardcoded percentage-base
        # or sign mode. Existing LIVE Purchase writer controls native behavior.
        try {
            $expectedSundries = @(Resolve-E9PurchaseSelectedSundries -Connection $connection -IsSqlServer $isSql `
                -Payload $payload -Gross $expectedTotal)
        } catch {
            return (& $deny 'E9_NATIVE_SUNDRY_IDENTITY_INVALID' $_.Exception.Message)
        }
        # Net amount is the immutable LOCAL form's New Reference amount,
        # not an I1-based guess. Actual BUSY net must match after COM.
        # Never invent a total for masters with independent accounting ledgers.
        [decimal]$expectedNet=$expectedTotal
        if ($refs.Count -eq 1) {
            try { $expectedNet=[decimal]$refs[0].amount } catch { $expectedNet=0 }
        } elseif ($expectedSundries.Count -gt 0) {
            return (& $deny 'E9_NET_SOURCE_REQUIRED' `
                'Purchase with Bill Sundries needs an original LOCAL New Reference amount for generic reconciliation.')
        }
        $expectedNet=[decimal]::Round($expectedNet,2,[System.MidpointRounding]::AwayFromZero)
        if ($expectedNet -le 0 -or $expectedNet -gt 999999999) {
            return (& $deny 'E9_INVALID_LOCAL_NET' 'Original LOCAL net amount is invalid.')
        }
        # E5 previews never create or update the SQL sync ledger.
        # A real posting must claim its immutable identity before COM.
        $number = Get-EffectiveNumberingConfig -VchType 2 `
            -SeriesName ([string]$structure.series) -VoucherDate ([string]$structure.voucherDate) `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $number -or -not $number.success) {
            return (& $deny 'E5_NUMBERING_FAILED' 'Current Purchase number cannot be resolved.')
        }
        $numData = Get-OfflineSyncPropertyValue -Object $number -Names @('data') -DefaultValue $number
        $auto = ConvertTo-OfflineSyncBool (Get-OfflineSyncPropertyValue -Object $numData -Names @('is_auto','isAuto') -DefaultValue $false)
        # E8M: both native AUTO and MANUAL numbering are allowed for the same
        # new-LOCAL-Purchase automatic queue. Manual numbers must be the exact
        # immutable number entered at original LOCAL save, not a generated,
        # substituted, or subsequently edited posting destination.
        $validatedE8ManualNo = ''
        if ($isE8Auto -and -not $auto) {
            $manualCheck = Test-E8OriginalManualPurchaseNumber -Data $Data
            if (-not $manualCheck.success) {
                return (& $deny ([string]$manualCheck.errorCode) ([string]$manualCheck.error) 422)
            }
            $validatedE8ManualNo = [string]$manualCheck.vchNo
        }
        if ($auto) {
            $postingNo = ([string](Get-OfflineSyncPropertyValue -Object $numData -Names @('next_vch_no','nextVchNo') -DefaultValue '')).Trim()
        } else {
            # An offline provisional number is NOT a valid native number for a
            # different series. Operator must explicitly select a destination no.
            $explicitNativeNo = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('e6NativeVoucherNo') -DefaultValue '')).Trim()
            if ($nativeSeriesChoice -and -not $explicitNativeNo) {
                return (& $deny 'E6_MANUAL_NATIVE_NUMBER_REQUIRED' 'Native series uses manual numbering. Select a new native Purchase number explicitly.')
            }
            $postingNo = if ($validatedE8ManualNo) { $validatedE8ManualNo } elseif ($explicitNativeNo) { $explicitNativeNo } else { ([string]$Data.requestedVchNo).Trim() }
            if (-not $postingNo) { $postingNo = ([string]$payload.vchNo).Trim() }
        }
        if (-not $postingNo -or $postingNo.Length -gt 50) {
            return (& $deny 'E5_VOUCHER_NUMBER_MISSING' 'No valid native Purchase number is available.')
        }
        $occupied = Find-OfflinePostedVoucher -Connection $connection -IsSqlServer $isSql `
            -VchType 2 -VchNo $postingNo -SeriesName ([string]$structure.series)
        if ($null -ne $occupied) {
            return (& $deny 'E5_NATIVE_NUMBER_OCCUPIED' 'Purchase number already exists. Refusing a duplicate.' 409)
        }
        if ($previewOnly) {
            return @{ success=$true; httpStatus=200; previewOnly=$true; localId=$localId;
                nativePostingAuthorized=$false; nativeSaveAttempted=$false;
                vchType=2; proposedVchNo=$postingNo; series=([string]$structure.series);
                expectedItemCount=$expectedLines.Count; expectedAmount=[double]$expectedNet;
                expectedGross=[double]$expectedTotal; expectedNet=[double]$expectedNet;
                expectedSundryCount=$expectedSundries.Count; originalLocalSeries=$sourceSeries;
                message='E9 native-master-driven TEST preview passed. No COM, ledger, or voucher write.' }
        }
        # Hash the chosen posting destination AND immutable underlying payload.
        # Original source snapshot remains preserved in RequestPayload.
        $requestHash = Get-OfflineSyncRequestHash -Data $effectiveData
        Ensure-OfflineSyncLedger -Connection $connection -IsSqlServer $isSql
        $existing = Get-OfflineSyncLedgerRecord -Connection $connection -IsSqlServer $isSql `
            -LocalId $localId -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -ne $existing) {
            if ([string]$existing.RequestHash -cne $requestHash) {
                return (& $deny 'IDEMPOTENCY_PAYLOAD_MISMATCH' 'localId already exists with a different payload.' 409)
            }
            # One-shot only: no re-creation after any prior ledger entry.
            return @{ success=$false; reviewRequired=$true; retryable=$false; canRetry=$false;
                httpStatus=409; errorCode='E5_LEDGER_ALREADY_EXISTS'; localId=$localId;
                error=('E5 will never post the same localId twice. Ledger state: ' + [string]$existing.Status) }
        }
        $oldDraftNo = ([string]$payload.vchNo).Trim()
        $payload | Add-Member -MemberType NoteProperty -Name 'vchNo' -Value $postingNo -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'vchSeries' -Value ([string]$structure.series) -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'date' -Value $nativeBusyDate -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'vchType' -Value 2 -Force
        $payload | Add-Member -MemberType NoteProperty -Name 'bridgeUserName' -Value $userName -Force
        # The native fixture requires one full-value supplier New Reference.
        # Never silently convert an Against or split reference.
        $refDate = $nativeBusyDate
        if ($refs.Count -eq 0) {
            $payload | Add-Member -MemberType NoteProperty -Name 'refEntries' -Value @(@{
                srNo=1; refType=1; refNo=$postingNo; amount=[double]$expectedNet; dueDate=$refDate
            }) -Force
        } else {
            $r = @($payload.refEntries)[0]
            $r | Add-Member -MemberType NoteProperty -Name 'refNo' -Value $postingNo -Force
        }

        # Durable unique-key idempotency claim: no native COM call if this fails.
        try {
            $rows = Add-OfflineSyncLedgerRecord -Connection $connection -IsSqlServer $isSql `
                -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -UserName $userName -RequestHash $requestHash -ProcessingToken $token
            if ([int]$rows -ne 1) { throw 'E5 ledger insertion did not affect exactly one row' }
        } catch {
            return (& $deny 'E5_LEDGER_CLAIM_FAILED' 'A concurrent/local prior claim exists. No COM call made.' 409)
        }
        $ledgerClaimed = $true
        $phaseRows = Set-OfflineSyncLedgerPhase -Connection $connection -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ProcessingToken $token -Phase 'POSTING_TO_BUSY' -PostingVchNo $postingNo
        if ([int]$phaseRows -ne 1) { throw 'E5 lost durable ledger ownership before COM call' }

        # Exactly one native call. -OfflineSyncSale is an existing internal
        # flag that sets Create-Voucher maxAttempts=1 also for vchType=2.
        $save = Create-Voucher -Data $payload -InstanceId $InstanceId `
            -CompanyCode $CompanyCode -OfflineSyncSale $true
        if ($null -eq $save -or -not $save.success) {
            throw ('E5_NATIVE_CREATE_OUTCOME_UNCONFIRMED: ' + [string]$save.error)
        }
        if ([bool]$save.data.approvalRequired) {
            throw 'E5 native result still requires approval; cannot mark SYNCED.'
        }
        $nativeNo = ([string]$save.data.vchNo).Trim()
        $nativeCode = 0
        try { $nativeCode = [int]$save.data.vchCode } catch {}
        if (-not $nativeNo -or $nativeCode -le 0 -or $nativeNo -cne $postingNo) {
            throw 'E5 native voucher number/code changed or missing; inspect BUSY manually.'
        }
        # C245: refresh native fiscal observation after COM; do not re-save.
        $nativeReadContext = Open-C245NativeReadbackContext -OriginalContext $ctx `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        $nativeReadConnection = $nativeReadContext.connection
        # Same generic Tran1/Tran2/Tran3 readback for SQL or Access/BDS and
        # with or without Bill Sundries: no SQL-only fixture dependency.
        $snapshot = Get-E9PurchaseNativeSnapshot -Connection $nativeReadConnection -IsSqlServer $isSql `
            -VchCode $nativeCode -ExpectedSundries $expectedSundries `
            -ExpectedGross $expectedTotal -ExpectedNet $expectedNet
        if ($null -eq $snapshot -or -not $snapshot.success -or
            [math]::Abs([decimal]$snapshot.headerAmount - $expectedNet) -gt [decimal]0.02 -or
            [math]::Abs([decimal]$snapshot.itemTotal - $expectedTotal) -gt [decimal]0.02 -or
            [int]$snapshot.itemRows -ne $expectedLines.Count) {
            throw ('E5 native accounting verification failed: ' + (@($snapshot.errors) -join '; '))
        }

        # Compare the ACTUAL posted voucher to the immutable local supplier,
        # series, Purchase Type, item identity, order, quantity and line amount.
        # E3B by itself checks only native internal balance, not draft parity.
        $p = @{ Code=$nativeCode }
        $identity = @(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT H.VchCode,H.VchType,H.VchNo,H.[Date],H.VchAmtBaseCur,
    H.MasterCode1 AS SupplierCode,H.VchSeriesCode AS SeriesCode
FROM Tran1 H
WHERE H.VchType=2 AND H.VchCode=@Code
'@ -Parameters $p)
        $nativeSupplierName=''
        $nativePurchaseSeries=''
        if ($identity.Count -eq 1) {
            $nativeSupplierName=Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$identity[0].SupplierCode)
            $nativePurchaseSeries=Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$identity[0].SeriesCode)
        }
        if ($identity.Count -ne 1 -or
            $nativeSupplierName -cne ([string]$payload.party).Trim() -or
            (Normalize-OfflineSyncSeriesName -Value $nativePurchaseSeries -VchType 2) -ine
                (Normalize-OfflineSyncSeriesName -Value ([string]$structure.series).Trim() -VchType 2) -or
            ([string]$identity[0].VchNo).Trim() -cne $postingNo -or
            (Get-OfflineSyncDateKey -Value $identity[0].Date) -cne ([string]$structure.voucherDate) -or
            [math]::Abs([decimal]$identity[0].VchAmtBaseCur - $expectedNet) -gt [decimal]0.02) {
            throw 'E5 native header identity differs from immutable LOCAL Purchase.'
        }
        # C217: The chosen Purchase Type was already resolved as exactly one
        # MasterType=14 in the authenticated company's current fiscal masters
        # by Test-OfflinePurchaseNativeReadinessE2 BEFORE the single COM save.
        # BUSY's GetVchXML may omit STPTName on readback. A genuinely different
        # exposed type still fails closed. Only that specifically missing XML
        # element is nonfatal; unavailable/invalid XML and other errors fail.
        # This is a limited verification fallback, NOT independent proof that
        # the native Purchase Type was persisted. Surface the limitation.
        $nativePurchaseType = ''
        $purchaseTypeReadbackVerified = $false
        $purchaseTypeReadbackWarning = ''
        try {
            $nativePurchaseType = Get-C216NativePurchaseTypeFromXml `
                -VchCode $nativeCode -InstanceId $InstanceId -CompanyCode $CompanyCode
            $purchaseTypeReadbackVerified = $true
        } catch {
            if ($_.Exception.Message -cne 'C216 native voucher XML does not expose STPTName.') {
                throw
            }
            $purchaseTypeReadbackWarning = 'BUSY GetVchXML omitted STPTName; Purchase Type master was validated before posting but cannot be independently confirmed in native XML.'
            Write-Warning ('[C217 PURCHASE TYPE READBACK LIMIT] VchCode=' + $nativeCode + ' ' + $purchaseTypeReadbackWarning)
        }
        if ($purchaseTypeReadbackVerified -and
            $nativePurchaseType -cne ([string]$payload.purchaseType).Trim()) {
            throw 'E5 native XML Purchase Type differs from immutable LOCAL Purchase.'
        }
        $nativeItems = @(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT I.SrNo,I.Value1,I.D5,I.MasterCode1 AS ItemCode
FROM Tran2 I
WHERE I.VchType=2 AND I.VchCode=@Code AND I.RecType=2
ORDER BY I.SrNo
'@ -Parameters $p)
        if ($nativeItems.Count -ne $expectedLines.Count) {
            throw 'E5 native Purchase item count differs from the LOCAL draft.'
        }
        for ($i=0; $i -lt $nativeItems.Count; $i++) {
            if ([int]$nativeItems[$i].SrNo -ne ($i+1) -or
                (Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$nativeItems[$i].ItemCode)) -cne ([string]$expectedLines[$i].itemName).Trim() -or
                [math]::Abs([decimal]$nativeItems[$i].Value1 - [decimal]$expectedLines[$i].qty) -gt [decimal]0.001 -or
                [math]::Abs([decimal]$nativeItems[$i].D5 - [decimal]$expectedLines[$i].amount) -gt [decimal]0.02) {
                throw ('E5 native item mismatch at line ' + ($i+1))
            }
        }
        $syncedRows = Set-OfflineSyncLedgerSynced -Connection $connection -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ProcessingToken $token -ExpectedStatus 'PROCESSING' `
            -FinalVchNo $nativeNo -FinalVchCode $nativeCode
        if ([int]$syncedRows -ne 1) {
            throw 'E7 durable ledger finalization did not affect exactly one row; manual review required.'
        }
        return @{ success=$true; created=$true; httpStatus=200; localId=$localId;
            reconciliationStatus='SYNCED'; finalVchNo=$nativeNo; finalVchCode=$nativeCode;
            alreadyProcessed=$false;
            purchaseTypeReadbackVerified=[bool]$purchaseTypeReadbackVerified;
            purchaseTypeReadbackWarning=[string]$purchaseTypeReadbackWarning;
            message=('Native Purchase posted once; verified native balanced accounts, header, selected sundries, reference and LOCAL item payload.' +
                $(if ($purchaseTypeReadbackWarning) { ' WARNING: ' + $purchaseTypeReadbackWarning } else { ' Purchase Type matched native XML.' })) }
    }
    catch {
        if (-not $ledgerClaimed) {
            # No native posting attempt or durable claim occurred.
            return (& $deny 'PURCHASE_PRE_COM_FAILED' $_.Exception.Message 409)
        }
        $reason = 'E5_CREATE_OR_RECONCILIATION_UNCERTAIN: ' + $_.Exception.Message
        if ($ledgerClaimed -and $null -ne $connection) {
            try {
                [void](Set-OfflineSyncLedgerReviewRequired -Connection $connection -IsSqlServer $isSql `
                    -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
                    -ProcessingToken $token -ErrorMessage $reason)
            } catch {}
        }
        return @{ success=$false; reviewRequired=$true; conflict=$true; retryable=$false;
            canRetry=$false; httpStatus=409; localId=$localId;
            errorCode='E5_MANUAL_RECONCILIATION_REQUIRED'; error=$reason }
    }
    finally {
        if ($null -ne $nativeReadConnection) {
            try { $nativeReadConnection.Close() } catch {}
            try { $nativeReadConnection.Dispose() } catch {}
        }
        if ($sqlAppLockHeld -and $null -ne $connection) {
            try {
                $releaseCmd = $connection.CreateCommand()
                try {
                    $releaseCmd.CommandText = "EXEC sys.sp_releaseapplock @Resource=@Resource, @LockOwner='Session';"
                    $releaseParam = $releaseCmd.Parameters.Add('@Resource',[System.Data.SqlDbType]::NVarChar,255)
                    $releaseParam.Value = $sqlAppLockResource
                    [void]$releaseCmd.ExecuteNonQuery()
                } finally { $releaseCmd.Dispose() }
            } catch {} # Session close also releases the SQL application lock.
        }
        if ($null -ne $connection) {
            try { $connection.Close() } catch {}
            try { $connection.Dispose() } catch {}
        }
        if ($purchaseMutexHeld -and $null -ne $purchaseMutex) {
            try { $purchaseMutex.ReleaseMutex() } catch {}
        }
        if ($null -ne $purchaseMutex) { try { $purchaseMutex.Dispose() } catch {} }
    }
}


# -----------------------------------------------------------------------------
# E7 TEST ONLY: master-driven net-aware Purchase evidence for Comp0005.
# Distinguishes native Purchase gross item/account entries from net header
# and bill-by-bill reference. Evidence: native VchCode 14301 and 14302 on
# 2026-12-09. Amounts/percentages are validated against current fiscal masters.
# This is a limited TEST pilot; does not authorize general/automatic Purchase.
# -----------------------------------------------------------------------------
# E9: Purchase Bill Sundries are not approved or rejected by name, code,
# hardcoded configuration profiles, I1/I2 mode lists, or narration markers.
# Resolve ALL selected rows to current, active BUSY21 fiscal Master1 entries.
# BUSY's same live Purchase writer owns native accounting.
function Resolve-E9PurchaseSelectedSundries {
    param($Connection,[bool]$IsSqlServer=$true,$Payload,[decimal]$Gross)
    $raw = @((Get-OfflineSyncPropertyValue -Object $Payload -Names @('billSundries') -DefaultValue @()) |
        Where-Object { $null -ne $_ })
    $result = New-Object 'System.Collections.Generic.List[object]'
    $ordinal = 0
    foreach ($entry in $raw) {
        $ordinal++
        $name = ([string](Get-OfflineSyncPropertyValue -Object $entry -Names @('name') -DefaultValue '')).Trim()
        if (-not $name -or $name.Length -gt 256 -or $name -match '[\x00-\x1f]') {
            throw ('E9 Bill Sundry name missing/invalid at row '+$ordinal)
        }
        [decimal]$amount=0; [decimal]$percent=0
        $numStyles=[System.Globalization.NumberStyles]::Number
        $culture=[System.Globalization.CultureInfo]::InvariantCulture
        if (-not [decimal]::TryParse([string]$entry.amount,$numStyles,$culture,[ref]$amount) -or
            $amount -lt 0 -or $amount -gt 999999999) {
            throw ('E9 non-finite/invalid Bill Sundry amount at row '+$ordinal)
        }
        $pctText=[string](Get-OfflineSyncPropertyValue -Object $entry -Names @('percentVal') -DefaultValue 0)
        if (-not [decimal]::TryParse($pctText,$numStyles,$culture,[ref]$percent) -or
            $percent -lt 0) {
            throw ('E9 invalid Bill Sundry percentage at row '+$ordinal)
        }
        $native = @(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT Code,Name,I1,I2,I3,I5,I7,B1,B2,B7,CM1,CM2,CM3,BlockedMaster,DeactiveMaster
FROM Master1 WHERE MasterType=9 AND LTRIM(RTRIM(Name))=@Name
'@ -Parameters @{Name=$name})
        if ($native.Count -ne 1) {
            throw ('E9 selected Bill Sundry master missing or ambiguous: '+$name)
        }
        $m=$native[0]; $code=[int]$m.Code
        # Current native Master1 is read for XML construction only;
        # BUSY21 alone owns Bill Sundry posting validity.
        # C238: current native master used for reading and posting construction;
        # do not reject the selected Bill Sundry because an offline cached
        # code differs. BUSY21 owns the posting decision, native readback
        # still verifies the immutable row identity and amount after COM.
        # IMPORTANT: do not invent a per-sundry sign/percentage/ledger rule.
        # Live BUSY21 receives unchanged name, amount, percentage, and order.
        [void]$result.Add(@{srNo=$ordinal;code=$code;name=$name;amount=$amount;
            percent=$percent;nativeMaster=$m})
    }
    return @($result.ToArray())
}

# E9: Generic post-COM readback. No special Bill Sundry code/name or
# accounting-mode allowlist, and no assumption that Purchases have only two
# ledger rows. The actual BUSY21 write must agree with the immutable draft.
function Get-E9PurchaseNativeSnapshot {
    param($Connection,[bool]$IsSqlServer=$true,[int]$VchCode,$ExpectedSundries,
        [decimal]$ExpectedGross,[decimal]$ExpectedNet)
    $errors=New-Object 'System.Collections.Generic.List[string]'
    $p=@{Code=$VchCode}
    $head=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT VchCode,VchType,VchNo,Date,VchSeriesCode,MasterCode1,VchAmtBaseCur
FROM Tran1 WHERE VchType=2 AND VchCode=@Code
'@ -Parameters $p)
    $accounts=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT SrNo,MasterCode1,Value1 FROM Tran2
WHERE VchType=2 AND VchCode=@Code AND RecType=1 ORDER BY SrNo
'@ -Parameters $p)
    $items=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT SrNo,MasterCode1,Value1,D5 FROM Tran2
WHERE VchType=2 AND VchCode=@Code AND RecType=2 ORDER BY SrNo
'@ -Parameters $p)
    $sundries=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT SrNo,MasterCode1,Value1,Value2,Value3 FROM Tran2
WHERE VchType=2 AND VchCode=@Code AND RecType=3 ORDER BY SrNo
'@ -Parameters $p)
    $refs=@(Get-C192NativeReadRows -Connection $Connection -IsSqlServer $IsSqlServer -Sql @'
SELECT [RecType],[MasterCode1],[Method],[No] AS [NativeReferenceNumber],
       [Value1],[NewRefVchType],[NewRefVchCode]
FROM [Tran3] WHERE [VchType]=2 AND [VchCode]=@Code
'@ -Parameters $p)
    [decimal]$headerAmount=0;[decimal]$itemTotal=0;[decimal]$balance=0
    $supplier=0
    if ($head.Count -ne 1) { [void]$errors.Add('E9_HEADER_NOT_UNIQUE') }
    else {
        $supplier=[int]$head[0].MasterCode1
        $headerAmount=[decimal]$head[0].VchAmtBaseCur
        if ([int]$head[0].VchType -ne 2 -or $VchCode -le 0 -or
            $supplier -le 0 -or [int]$head[0].VchSeriesCode -le 0 -or
            [math]::Abs($headerAmount-$ExpectedNet) -gt [decimal]0.02) {
            [void]$errors.Add('E9_HEADER_NET_OR_IDENTITY_MISMATCH')
        }
    }
    # BUSY may post extra accounting ledgers for selected native Bill Sundries.
    # Verify native balance rather than assuming fixed two-row gross accounts.
    $supplierRows=@($accounts | Where-Object { [int]$_.MasterCode1 -eq $supplier })
    $otherRows=@($accounts | Where-Object { [int]$_.MasterCode1 -ne $supplier })
    foreach ($a in $accounts) {
        if ([int]$a.MasterCode1 -le 0) { [void]$errors.Add('E9_ACCOUNT_MASTER_INVALID') }
        $balance += [decimal]$a.Value1
    }
    if ($accounts.Count -lt 2 -or $supplierRows.Count -lt 1 -or
        $otherRows.Count -lt 1 -or [math]::Abs($balance) -gt [decimal]0.02) {
        [void]$errors.Add('E9_NATIVE_ACCOUNTS_MISSING_OR_UNBALANCED')
    }
    foreach ($i in $items) { $itemTotal += [decimal]$i.D5 }
    if ($items.Count -lt 1 -or [math]::Abs($itemTotal-$ExpectedGross) -gt [decimal]0.02) {
        [void]$errors.Add('E9_NATIVE_ITEM_GROSS_MISMATCH')
    }
    $expected=@($ExpectedSundries)
    if ($sundries.Count -ne $expected.Count) {
        [void]$errors.Add('E9_NATIVE_SUNDRY_ROWCOUNT_MISMATCH')
    } else {
        for($n=0;$n -lt $sundries.Count;$n++) {
            $r=$sundries[$n];$s=$expected[$n]
            if ([int]$r.SrNo -ne [int]$s.srNo -or
                [int]$r.MasterCode1 -ne [int]$s.code -or
                [math]::Abs([decimal]$r.Value3-[decimal]$s.amount) -gt [decimal]0.02) {
                [void]$errors.Add('E9_NATIVE_SUNDRY_IDENTITY_OR_AMOUNT_LINE_'+($n+1))
            }
            # Check an explicitly entered percentage if native BUSY records it.
            # Other master modes can populate Value1/Value2 differently, so
            # do not reject them based on a hardcoded configuration profile.
            if ([decimal]$s.percent -gt 0 -and
                [math]::Abs([decimal]$r.Value1-[decimal]$s.percent) -gt [decimal]0.02) {
                [void]$errors.Add('E9_NATIVE_SUNDRY_PERCENT_LINE_'+($n+1))
            }
        }
    }
    # Reference structure remains generic and must be traceable to supplier.
    if ($refs.Count -ne 1) { [void]$errors.Add('E9_REFERENCE_ROWS_NOT_ONE') }
    elseif ($head.Count -eq 1) {
        $r=$refs[0];$refAmount=[math]::Abs([decimal]$r.Value1)
        if ([int]$r.RecType -ne 1 -or [int]$r.MasterCode1 -ne $supplier -or
            [int]$r.Method -notin @(1,3) -or
            ([string]$r.NativeReferenceNumber).Trim() -cne ([string]$head[0].VchNo).Trim() -or
            # In native BUSY certain third-ledger adjustments retain a gross
            # supplier reference; other masters use NET. Both are compared
            # against values derived from the immutable LOCAL source.
            ([math]::Abs($refAmount-$ExpectedNet) -gt [decimal]0.02 -and
             [math]::Abs($refAmount-$ExpectedGross) -gt [decimal]0.02)) {
            $referenceDiscrepancy = ('E9_NATIVE_SUPPLIER_REFERENCE_MISMATCH: expected supplier={0}, native account={1}, RecType={2}, Method={3}, refNoMatches={4}, refAbs={5}, expectedNet={6}, expectedGross={7}' -f `
                $supplier,[int]$r.MasterCode1,[int]$r.RecType,[int]$r.Method, `
                ([string]$r.NativeReferenceNumber).Trim().Equals(([string]$head[0].VchNo).Trim(),[System.StringComparison]::Ordinal), `
                $refAmount,$ExpectedNet,$ExpectedGross)
            [void]$errors.Add($referenceDiscrepancy)
        }
        if ([int]$r.Method -eq 1 -and
            ([int]$r.NewRefVchType -ne 2 -or [int]$r.NewRefVchCode -ne $VchCode)) {
            [void]$errors.Add('E9_LINKED_REF_POINTER_MISMATCH')
        }
        if ([int]$r.Method -eq 3 -and
            ([int]$r.NewRefVchType -ne 0 -or [int]$r.NewRefVchCode -ne 0)) {
            [void]$errors.Add('E9_UNLINKED_REF_POINTER_MISMATCH')
        }
    }
    return @{success=($errors.Count -eq 0);headerAmount=$headerAmount;
        itemTotal=$itemTotal;itemRows=$items.Count;errors=@($errors.ToArray());
        accountBalance=$balance;accountRows=$accounts.Count;
        sundryRows=$sundries.Count;referenceRows=$refs.Count}
}


# C216: Exact native Purchase Type cannot be read from Tran1.CM1.
# GetVchXML is an EXISTING BUSY read-only COM method; it is never a Save.
# Require a nonempty STPTName, otherwise fail closed. Never return a type
# inferred from a code, company, Bill Sundry or accounting amount.
function Get-C216NativePurchaseTypeFromXml {
    param(
        [Parameter(Mandatory=$true)][int]$VchCode,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    if ($VchCode -le 0) { throw 'C216 invalid native VchCode.' }
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
    if ($null -eq $fi) { throw 'C216 could not open native voucher XML reader.' }
    $errMsg = ''
    $rawXml = ''
    try {
        $rawXml = [string]$fi.GetVchXML($VchCode,[ref]$errMsg)
    } catch {
        # Keep compatibility with older BUSY COM installations that do not
        # accept the optional error-reference parameter.
        $rawXml = [string]$fi.GetVchXML($VchCode)
    }
    if ([string]::IsNullOrWhiteSpace($rawXml)) {
        throw ('C216 native voucher XML unavailable for VchCode ' + $VchCode + '.')
    }
    $doc = [xml]$rawXml
    if ($null -eq $doc.DocumentElement) {
        throw 'C216 native voucher XML has no root element.'
    }
    $typeName = ([string]$doc.DocumentElement.STPTName).Trim()
    if (-not $typeName) {
        throw 'C216 native voucher XML does not expose STPTName.'
    }
    return $typeName
}

# C211 - Read-only diagnosis for an EXISTING immutable LOCAL Purchase.
# BUSY GetVchXML is read-only COM: NO COM SAVE, no SQL writes, and no
# sync-ledger transitions. The server uses the authenticated fiscal scope.
# the browser supplies ONLY the permanent localId.
function Get-C211PurchaseReviewDiagnostics {
    param(
        [Parameter(Mandatory=$true)][string]$LocalId,
        [Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    $id=$LocalId.Trim()
    if ($id -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') {
        return @{success=$false;httpStatus=400;errorCode='C211_LOCAL_ID_INVALID';error='A permanent LOCAL UUID is required.'}
    }
    $userName=([string](Get-OfflineSyncPropertyValue -Object $AuthResult.user -Names @('name') -DefaultValue '')).Trim()
    if (-not $userName) {
        return @{success=$false;httpStatus=401;errorCode='AUTH_REQUIRED';error='Current authenticated BUSY user required.'}
    }
    $conn=$null
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return @{success=$false;httpStatus=503;errorCode='C211_FISCAL_DB_UNAVAILABLE';error='Current fiscal database cannot be opened.'}
        }
        $conn=$ctx.connection
        $sqlDb=([int]$ctx.dbType -eq 1)
        # IMPORTANT: do NOT call Ensure-OfflineSyncLedger (it can CREATE TABLE).
        # Existing ledger is required for proof of immutable LOCAL origin.
        $r=Get-OfflineSyncLedgerRecord -Connection $conn -IsSqlServer $sqlDb `
            -LocalId $id -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $r) {
            return @{success=$false;httpStatus=404;errorCode='C211_LEDGER_NOT_FOUND';error='No matching LOCAL ledger record exists.'}
        }
        if ([int]$r.VchType -ne 2) {
            return @{success=$false;httpStatus=422;errorCode='C211_NOT_PURCHASE';error='This inspection is for Purchase (type 2) only.'}
        }
        if (-not ([string]$r.UserName).Trim().Equals($userName,[System.StringComparison]::OrdinalIgnoreCase)) {
            return @{success=$false;httpStatus=403;errorCode='C211_OWNER_MISMATCH';error='Only the original BUSY user may inspect this LOCAL Purchase.'}
        }
        if (-not ([string]$r.Status).Trim().Equals('REVIEW_REQUIRED',[System.StringComparison]::OrdinalIgnoreCase)) {
            return @{success=$false;httpStatus=409;errorCode='C211_NOT_REVIEW_REQUIRED';error='Purchase inspection is available only for an existing Needs Review record.'}
        }
        $stored=$null
        try {$stored=([string]$r.RequestPayload | ConvertFrom-Json)} catch {}
        $p=Get-OfflineSyncPropertyValue -Object $stored -Names @('payload') -DefaultValue $null
        if ($null -eq $p -or [int](Get-OfflineSyncPropertyValue -Object $stored -Names @('vchType') -DefaultValue 0) -ne 2) {
            return @{success=$false;httpStatus=409;errorCode='C211_IMMUTABLE_SNAPSHOT_MISSING';error='The saved immutable LOCAL Purchase snapshot is missing or invalid.'}
        }
        $candidate=([string]$r.PostingVchNo).Trim()
        $series=([string]$r.VchSeries).Trim()
        if (-not $candidate -or -not $series) {
            return @{success=$true;httpStatus=200;readOnly=$true;localId=$id;ledgerStatus='REVIEW_REQUIRED';
                nativeCandidates=0;nativeConfirmed=$false;manualReviewRequired=$true;
                differences=@('Ledger posting number or series was never recorded.');
                message='No safe candidate identity is available. Do not retry creation.'}
        }
        # Query ALL exact-number candidates in this authenticated fiscal DB.
        # Never use TOP 1 to silently choose between two BUSY records.
        $headsSql=@'
SELECT [VchCode],[VchType],[VchNo],[Date],[VchSeriesCode],[MasterCode1],
       [VchAmtBaseCur],[CM1]
FROM [Tran1]
WHERE [VchType]=@Type AND LTRIM(RTRIM([VchNo]))=@Number
ORDER BY [VchCode]
'@
        $heads=@(Get-C192NativeReadRows -Connection $conn -IsSqlServer $sqlDb -Sql $headsSql -Parameters @{Type=2;Number=$candidate})
        $expectedDate=Get-OfflineSyncDateKey -Value ([string]$stored.voucherDate)
        $expectedParty=([string]$p.party).Trim()
        $expectedType=([string]$p.purchaseType).Trim()
        $expectedSeries=Normalize-OfflineSyncSeriesName -Value $series -VchType 2
        $refs=@((Get-OfflineSyncPropertyValue -Object $p -Names @('refEntries') -DefaultValue @()) | Where-Object {$null -ne $_})
        $expectedNet=$null
        if ($refs.Count -eq 1) {try {$expectedNet=[decimal]$refs[0].amount} catch {}}
        $expectedLines=@((Get-OfflineSyncPropertyValue -Object $p -Names @('items') -DefaultValue @()) | Where-Object {$null -ne $_})
        $expectedSundries=@((Get-OfflineSyncPropertyValue -Object $p -Names @('billSundries') -DefaultValue @()) | Where-Object {$null -ne $_})
        $summary=@{localId=$id;ledgerStatus=[string]$r.Status;phase=[string]$r.Phase;
            requestedVchNo=[string]$r.RequestedVchNo;postingVchNo=$candidate;
            expectedSeries=$expectedSeries;expectedDate=$expectedDate;
            expectedParty=$expectedParty;expectedPurchaseType=$expectedType;
            expectedItemCount=$expectedLines.Count;expectedSundryCount=$expectedSundries.Count;
            expectedNet=$(if($null -ne $expectedNet){[double]$expectedNet}else{$null});
            nativeCandidates=$heads.Count;readOnly=$true;manualReviewRequired=$true;
            ledgerUnchanged=$true;nativeSaveAttempted=$false}
        if ($heads.Count -ne 1) {
            $why=if($heads.Count -eq 0){'No exact-number Purchase header was found in this fiscal database.'}else{'Multiple exact-number native Purchase headers exist; identity is ambiguous.'}
            return (@{success=$true;httpStatus=200;nativeConfirmed=$false;
                differences=@($why);message='READ ONLY: preserve Needs Review; never retry this LOCAL identity.'} + $summary)
        }
        $h=$heads[0]
        $code=[int]$h.VchCode
        $actualParty=Get-OfflineSyncMasterName -Connection $conn -IsSqlServer $sqlDb -Code ([int]$h.MasterCode1)
        $actualSeries=Normalize-OfflineSyncSeriesName -Value (
            Get-OfflineSyncMasterName -Connection $conn -IsSqlServer $sqlDb -Code ([int]$h.VchSeriesCode)) -VchType 2
        # E5's current Purchase Type comparison reads Master1 using Tran1.CM1.
        # Report its raw value AND derived name; SQL-derived type alone is NOT
        # an authoritative proof of the XML STPTName field.
        $typeFromCm1=''
        if([int]$h.CM1 -gt 0){
            $typeSql=@'
SELECT TOP 1 [Name] FROM [Master1]
WHERE [Code]=@Code AND [MasterType]=14
'@
            $typeRow=Get-C192NativeReadRows -Connection $conn -IsSqlServer $sqlDb -Sql $typeSql -Parameters @{Code=([int]$h.CM1)}
            if (@($typeRow).Count -eq 1) {$typeFromCm1=([string]$typeRow.Name).Trim()}
        }
        $actualDate=Get-OfflineSyncDateKey -Value $h.Date
        # C216: independently read the exact existing voucher's native XML.
        # Never infer Purchase Type from CM1 and never invoke a native SAVE.
        $nativeXmlType=''
        $nativeXmlTypeError=''
        try {
            $nativeXmlType=Get-C216NativePurchaseTypeFromXml `
                -VchCode $code -InstanceId $InstanceId -CompanyCode $CompanyCode
        } catch {
            $nativeXmlTypeError=$_.Exception.Message
        }
        $issues=New-Object 'System.Collections.Generic.List[string]'
        if (([string]$h.VchNo).Trim() -cne $candidate){$issues.Add('VchNo')}
        if ($actualSeries -ine $expectedSeries){$issues.Add('Series')}
        if ($actualDate -cne $expectedDate){$issues.Add('VoucherDate')}
        if ($actualParty -cne $expectedParty){$issues.Add('Supplier')}
        if ($nativeXmlTypeError) {
            $issues.Add('PurchaseTypeFromNativeXml_UNVERIFIED')
        } elseif ($nativeXmlType -cne $expectedType) {
            $issues.Add('PurchaseTypeFromNativeXml_DIFFERS')
        }
        if ($null -ne $expectedNet -and [math]::Abs([decimal]$h.VchAmtBaseCur-$expectedNet) -gt [decimal]0.02){$issues.Add('HeaderNet')}
        $itemsSql=@'
SELECT [SrNo],[MasterCode1],[Value1],[D5] FROM [Tran2]
WHERE [VchType]=2 AND [VchCode]=@Code AND [RecType]=2 ORDER BY [SrNo]
'@
        $items=@(Get-C192NativeReadRows -Connection $conn -IsSqlServer $sqlDb -Sql $itemsSql -Parameters @{Code=$code})
        if($items.Count -ne $expectedLines.Count){$issues.Add('ItemCount')}
        else {
            for($i=0;$i -lt $items.Count;$i++){
                $line=$expectedLines[$i];$row=$items[$i]
                $name=Get-OfflineSyncMasterName -Connection $conn -IsSqlServer $sqlDb -Code ([int]$row.MasterCode1)
                try{
                    if([int]$row.SrNo -ne $i+1 -or $name -cne ([string]$line.itemName).Trim() -or
                       [math]::Abs([decimal]$row.Value1-[decimal]$line.qty) -gt [decimal]0.001 -or
                       [math]::Abs([decimal]$row.D5-[decimal]$line.amount) -gt [decimal]0.02) {
                        $issues.Add('ItemLine_'+($i+1))
                    }
                }catch {$issues.Add('ItemLine_'+($i+1)+'_unreadable')}
            }
        }
        $sundrySql=@'
SELECT [SrNo],[MasterCode1],[Value1],[Value2],[Value3] FROM [Tran2]
WHERE [VchType]=2 AND [VchCode]=@Code AND [RecType]=3 ORDER BY [SrNo]
'@
        $nativeSundries=@(Get-C192NativeReadRows -Connection $conn -IsSqlServer $sqlDb -Sql $sundrySql -Parameters @{Code=$code})
        if($nativeSundries.Count -ne $expectedSundries.Count){$issues.Add('SundryCount')}
        $summary['nativeVchCode']=$code
        $summary['actualSeries']=$actualSeries
        $summary['actualDate']=$actualDate
        $summary['actualParty']=$actualParty
        $summary['actualPurchaseTypeFromCM1']=$typeFromCm1
        $summary['rawCM1']=[int]$h.CM1
        $summary['actualPurchaseTypeFromNativeXml']=$nativeXmlType
        $summary['nativeXmlPurchaseTypeVerified']=(-not [bool]$nativeXmlTypeError -and [bool]$nativeXmlType)
        $summary['nativeXmlPurchaseTypeError']=$nativeXmlTypeError
        $summary['nativeHeaderNet']=[double]$h.VchAmtBaseCur
        $summary['actualItemCount']=$items.Count
        $summary['actualSundryCount']=$nativeSundries.Count
        $summary['differences']=@($issues.ToArray())
        return (@{success=$true;httpStatus=200;nativeCandidateMatched=($issues.Count -eq 0);
            nativeConfirmed=$false;message='READ ONLY: diagnostic comparison only. Full native accounting and references are not certified. No ledger transition.'} + $summary)
    }catch {
        return @{success=$false;httpStatus=500;errorCode='C211_READONLY_INSPECTION_FAILED';
            error=('Read-only Purchase inspection could not complete: '+$_.Exception.Message);
            ledgerUnchanged=$true;nativeSaveAttempted=$false}
    }finally{
        if($null -ne $conn){try{$conn.Close()}catch{};try{$conn.Dispose()}catch{}}
    }
}

# C212: Durable, single-attempt native synchronization of non-financial documents.
# VchType 12/13/26/27. Kept separate from the proven Sale (9) and Purchase (2)
# routes. No Bill Sundry allowlist or custom accounting-mode rejection.
# The original browser snapshot remains unchanged in the sync ledger.
function Invoke-OfflineDocumentSyncC212 {
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)]$AuthResult,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode
    )
    $type = [int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0)
    $id = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('localId') -DefaultValue '')).Trim()
    $fail = {
        param([string]$Code,[string]$Message,[int]$Status=422)
        return @{success=$false;created=$false;nativeSaveAttempted=$false;
            httpStatus=$Status;errorCode=$Code;error=$Message;localId=$id;
            retryable=$false;canRetry=$false}
    }
    if ($type -notin @(12,13,26,27)) {
        return (& $fail 'C212_INVALID_DOCUMENT_TYPE' 'Only Orders and Quotations are supported here.' 400)
    }
    if ($id -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') {
        return (& $fail 'C212_LOCAL_UUID_REQUIRED' 'A permanent LOCAL UUID is required.' 400)
    }
    $intent=([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('documentSyncIntent') -DefaultValue '')).Trim()
    $auto=($intent -ceq 'DOCUMENT_NATIVE_AUTO_V1')
    if ($auto -and ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('documentNewLocalMarker') -DefaultValue '') -cne 'NEW_LOCAL_DOCUMENT_V1')) {
        return (& $fail 'C212_AUTO_MARKER_REQUIRED' 'Existing drafts cannot be silently promoted into automatic posting.' 403)
    }
    if (-not $auto -and $intent -cne 'DOCUMENT_NATIVE_MANUAL_V1') {
        return (& $fail 'C212_EXPLICIT_INTENT_REQUIRED' 'Document synchronization must be explicitly authorized.' 403)
    }
    $preview = ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @('documentPreview') -DefaultValue '') -ceq 'READ_ONLY')
    $user=([string](Get-OfflineSyncPropertyValue -Object $AuthResult.user -Names @('name') -DefaultValue '')).Trim()
    if (-not $user) { return (& $fail 'AUTH_REQUIRED' 'Current BUSY login required.' 401) }
    if (([string]$Data.instanceId).Trim() -cne $InstanceId -or
        ([string]$Data.companyCode).Trim() -cne $CompanyCode -or
        ([string]$Data.userName).Trim() -cne $user) {
        return (& $fail 'C212_SCOPE_MISMATCH' 'Original LOCAL user/company must match current authenticated session.' 403)
    }
    $original=Get-OfflineSyncPropertyValue -Object $Data -Names @('payload') -DefaultValue $null
    if ($null -eq $original -or [int]$original.vchType -ne $type) {
        return (& $fail 'C212_IMMUTABLE_TYPE_MISMATCH' 'Original LOCAL payload/type missing or changed.' 422)
    }
    $series=([string]$Data.requestedVchSeries).Trim()
    if (-not $series -or $series -cne ([string]$original.vchSeries).Trim()) {
        return (& $fail 'C212_IMMUTABLE_SERIES_MISMATCH' 'Original LOCAL series must match the saved snapshot.' 422)
    }
    $date=''
    try {
        $date=ConvertTo-OfflineSyncNumberingDate -Value ([string]$Data.voucherDate)
        if ($date -cne (ConvertTo-OfflineSyncNumberingDate -Value ([string]$original.date))) {
            throw 'Date differs from snapshot.'
        }
    } catch {return (& $fail 'C212_IMMUTABLE_DATE_MISMATCH' $_.Exception.Message 422)}
    if (-not ([string]$original.party).Trim()) {
        return (& $fail 'C212_PARTY_MISSING' 'The original document party is required.')
    }
    $items=@($original.items | Where-Object {$null -ne $_})
    if ($items.Count -lt 1 -or $items.Count -gt 100) {
        return (& $fail 'C212_ITEM_COUNT_INVALID' 'Document requires 1-100 item lines.')
    }
    foreach($item in $items) {
        [decimal]$quantity=0;[decimal]$amount=0
        if (-not ([string]$item.itemName).Trim() -or
            -not [decimal]::TryParse([string]$item.qty,[Globalization.NumberStyles]::Number,
                [Globalization.CultureInfo]::InvariantCulture,[ref]$quantity) -or $quantity -le 0 -or
            -not [decimal]::TryParse([string]$item.amount,[Globalization.NumberStyles]::Number,
                [Globalization.CultureInfo]::InvariantCulture,[ref]$amount)) {
            return (& $fail 'C212_INVALID_ITEM' 'The original document has an invalid item quantity or amount.')
        }
    }
    $payload=Copy-OfflineSyncObject -Object $original
    # Match the online writer's current approval policy. Never bypass WEB/BOTH.
    $approval=Get-VoucherApprovalConfig -VchType $type -InstanceId $InstanceId -CompanyCode $CompanyCode
    if ($null -eq $approval -or $approval.success -ne $true) {
        return (& $fail 'C212_APPROVAL_UNAVAILABLE' 'Current native document approval policy cannot be verified.' 409)
    }
    $approvalMode=-1
    try {$approvalMode=[int]$approval.data.approval_mode_value} catch {}
    if ($approvalMode -notin @(0,1,2,3)) {
        return (& $fail 'C212_APPROVAL_UNKNOWN' 'Current document approval mode is unknown.' 409)
    }
    if ($approvalMode -in @(2,3)) {
        return (& $fail 'C212_WEB_APPROVAL_REQUIRED' 'This document requires a Web Approval handoff, not native auto sync.' 409)
    }
    $access=Invoke-OfflineVoucherCurrentAccessChecks -AuthResult $AuthResult -Payload $payload `
        -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $access.success) {return $access}
    $payload=$access.data
    if ($null -eq $script:VoucherConfig[$type]) {
        return (& $fail 'C212_NATIVE_TYPE_UNAVAILABLE' 'BUSY document type is not configured.' 422)
    }
    $validation=Validate-VoucherData $payload $script:VoucherConfig[$type]
    if ($validation) {return (& $fail 'C212_NATIVE_PAYLOAD_INVALID' ([string]$validation) 422)}

    $ctx=$null;$db=$null;$isSql=$false;$mutex=$null;$mutexHeld=$false
    $appLockHeld=$false;$appLockResource='';$ledgerClaimed=$false;$token=[guid]::NewGuid().ToString('N');$fileLock=$null
    $nativeReadConnection=$null
    try {
        $ctx=Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection) {
            return (& $fail 'C212_FISCAL_DB_UNAVAILABLE' 'Current company fiscal DB unavailable.' 503)
        }
        $db=$ctx.connection
        $isSql=([int]$ctx.dbType -eq 1)
        # Cross-host serialization: SQL uses a session-level application lock.
        # Access/BDS uses an exclusive file lock next to the exact active BDS
        # database, which is shared across SMB hosts. A failed lock is a safe
        # pre-save rejection, not permission to race with another writer.
        if (-not $isSql -and -not $preview) {
            $dbFile=([string]$ctx.database).Trim()
            if (-not (Test-Path -LiteralPath $dbFile -PathType Leaf)) {
                return (& $fail 'C212_ACCESS_DB_PATH_INVALID' 'Active BDS fiscal database path unavailable.' 409)
            }
            try {
                $fileLock=[IO.File]::Open(($dbFile+'.BusyWebDocSync.lock'),
                    [IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
            } catch {
                return (& $fail 'C212_ACCESS_LOCK_BUSY' 'Shared company document lock unavailable; no native save.' 409)
            }
        }
        $lockText=([string]$ctx.database).ToUpperInvariant()+'|'+$type+'|'+$series.ToUpperInvariant()
        $sha=[Security.Cryptography.SHA256]::Create()
        try {
            $bytes=[Text.Encoding]::UTF8.GetBytes($lockText)
            $lockKey=(-join ($sha.ComputeHash($bytes) | ForEach-Object {$_.ToString('x2')}))
        } finally {$sha.Dispose()}
        $mutex=[Threading.Mutex]::new($false,('Global\BusyWeb_Doc_'+$lockKey.Substring(0,32)))
        try {$mutexHeld=$mutex.WaitOne(0)} catch [Threading.AbandonedMutexException] {$mutexHeld=$true}
        if (-not $mutexHeld) {return (& $fail 'C212_SERIES_BUSY' 'Another document is posting in this company/series.' 409)}
        if ($isSql) {
            $appLockResource='BusyWeb_OfflineDoc_'+$lockKey.Substring(0,48)
            $cmd=$db.CreateCommand()
            try {
                $cmd.CommandText=@'
DECLARE @Result int;
EXEC @Result = sys.sp_getapplock @Resource=@Resource, @LockMode='Exclusive', @LockOwner='Session', @LockTimeout=0;
SELECT @Result;
'@
                $param=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255)
                $param.Value=$appLockResource
                $lockResult=[int]$cmd.ExecuteScalar()
            } finally {$cmd.Dispose()}
            if ($lockResult -lt 0) {return (& $fail 'C212_SQL_LOCK_BUSY' 'Native series posting is busy.' 409)}
            $appLockHeld=$true
        }

        # A server ledger claim is unique by LOCAL UUID/company. Any previous
        # claim, including PROCESSING/REVIEW_REQUIRED, blocks a second COM save.
        # PREVIEW does NOT create the ledger table or mutate any SQL state.
        $ledgerExists=0
        if ($isSql) {
            $probe=$db.CreateCommand()
            try {
                $probe.CommandText="SELECT CASE WHEN OBJECT_ID('dbo.BusyCloudOfflineVoucherSync','U') IS NULL THEN 0 ELSE 1 END"
                $ledgerExists=[int]$probe.ExecuteScalar()
            } finally {$probe.Dispose()}
        } elseif (Test-OfflineSyncAccessTableExists -Connection $db -TableName $script:OfflineSyncLedgerTable) {
            $ledgerExists=1
        }
        if (-not $preview) {Ensure-OfflineSyncLedger -Connection $db -IsSqlServer $isSql}
        $existing=$null
        if ($ledgerExists -ne 0 -or -not $preview) {
            $existing=Get-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql `
                -LocalId $id -InstanceId $InstanceId -CompanyCode $CompanyCode
        }
        if ($null -ne $existing) {
            return @{success=$false;httpStatus=409;reviewRequired=$true;canRetry=$false;
                errorCode='C212_LOCAL_ID_ALREADY_CLAIMED';localId=$id;
                error=('Existing server status: '+[string]$existing.Status+'. Never repost the same local identity.')}
        }
        $num=Get-EffectiveNumberingConfig -VchType $type -SeriesName $series `
            -VoucherDate $date -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $num -or -not $num.success) {
            return (& $fail 'C212_NUMBERING_UNAVAILABLE' 'Native numbering cannot be verified.' 409)
        }
        $config=Get-OfflineSyncPropertyValue -Object $num -Names @('data') -DefaultValue $num
        $isAuto=ConvertTo-OfflineSyncBool (Get-OfflineSyncPropertyValue -Object $config -Names @('is_auto','isAuto') -DefaultValue $false)
        $postingNo=if($isAuto) {
            ([string](Get-OfflineSyncPropertyValue -Object $config -Names @('next_vch_no','nextVchNo') -DefaultValue '')).Trim()
        } else {
            ([string]$Data.requestedVchNo).Trim()
        }
        if (-not $isAuto -and $postingNo -cne ([string]$original.vchNo).Trim()) {
            return (& $fail 'C212_MANUAL_NO_CHANGED' 'Native manual document number must match the original LOCAL snapshot.' 422)
        }
        if (-not $postingNo -or $postingNo.Length -gt 100 -or $postingNo -match '[\x00-\x1f]') {
            return (& $fail 'C212_POSTING_NUMBER_INVALID' 'Native number missing or invalid.' 409)
        }
        $taken=Find-OfflinePostedVoucher -Connection $db -IsSqlServer $isSql `
            -VchType $type -VchNo $postingNo -SeriesName $series
        if ($null -ne $taken) {
            return (& $fail 'C212_NUMBER_ALREADY_OCCUPIED' 'Native document number already exists; do not post.' 409)
        }
        if ($preview) {
            return @{success=$true;httpStatus=200;previewOnly=$true;nativeSaveAttempted=$false;
                localId=$id;documentType=$type;series=$series;proposedVchNo=$postingNo;
                expectedItemCount=$items.Count;message='Read-only preview passed. No native save or ledger claim.'}
        }
        $hash=Get-OfflineSyncRequestHash -Data $Data
        $count=Add-OfflineSyncLedgerRecord -Connection $db -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -UserName $user -RequestHash $hash -ProcessingToken $token
        if ([int]$count -ne 1) {return (& $fail 'C212_CLAIM_FAILED' 'Could not claim the immutable LOCAL identity.' 409)}
        $ledgerClaimed=$true
        $changed=Set-OfflineSyncLedgerPhase -Connection $db -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ProcessingToken $token -Phase 'POSTING_TO_BUSY' -PostingVchNo $postingNo
        if ([int]$changed -ne 1) {throw 'Server lost ledger ownership before native save.'}
        # Existing online BUSY writer owns document XML and Bill Sundry masters.
        # -OfflineSyncSale forces maxAttempts=1 for ALL voucher types.
        $payload | Add-Member -MemberType NoteProperty -Name vchNo -Value $postingNo -Force
        $payload | Add-Member -MemberType NoteProperty -Name vchSeries -Value $series -Force
        $payload | Add-Member -MemberType NoteProperty -Name date -Value ([datetime]::ParseExact($date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture).ToString('dd-MM-yyyy')) -Force
        $payload | Add-Member -MemberType NoteProperty -Name bridgeUserName -Value $user -Force
        $save=Create-Voucher -Data $payload -InstanceId $InstanceId -CompanyCode $CompanyCode -OfflineSyncSale $true
        if ($null -eq $save -or $save.success -ne $true) {
            throw ('Native document save unsuccessful/uncertain: '+[string]$save.error)
        }
        $code=0
        try {$code=[int]$save.data.vchCode} catch {}
        $nativeNo=([string]$save.data.vchNo).Trim()
        if ($code -le 0 -or $nativeNo -cne $postingNo -or [bool]$save.data.approvalRequired) {
            throw 'Native document code/number/approval outcome is not proven.'
        }
        # C245: fresh fiscal connection for native COM observation. Ledger,
        # mutex, SQL app lock and file lock stay on the original context.
        $nativeReadContext=Open-C245NativeReadbackContext -OriginalContext $ctx `
            -InstanceId $InstanceId -CompanyCode $CompanyCode
        $nativeReadConnection=$nativeReadContext.connection
        # Non-financial document verification: type, company, party, series,
        # voucher date, every item and every selected Bill Sundry, plus any
        # native item-linked order references. No custom Bill Sundry posting gate.
        $p=@{Code=$code;Type=$type}
        $heads=@(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT VchCode,VchType,VchNo,[Date],VchSeriesCode,MasterCode1
FROM Tran1 WHERE VchCode=@Code AND VchType=@Type
'@ -Parameters $p)
        if ($heads.Count -ne 1) {throw 'Native document header missing or ambiguous.'}
        $head=$heads[0]
        $actualParty=Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$head.MasterCode1)
        $actualSeries=Normalize-OfflineSyncSeriesName -Value (
            Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$head.VchSeriesCode)) -VchType $type
        if (([string]$head.VchNo).Trim() -cne $postingNo -or
            $actualSeries -ine (Normalize-OfflineSyncSeriesName -Value $series -VchType $type) -or
            $actualParty -cne ([string]$original.party).Trim() -or
            (Get-OfflineSyncDateKey -Value $head.Date) -cne $date) {
            throw 'Native document header differs from immutable LOCAL snapshot.'
        }
        # C214: Native Orders/Quotations do NOT store item lines with the
        # Sale/Purchase RecType=2. Observed Comp0004 physical rows:
        # Orders 12/13 -> RecType=4; Sales Quotation 26 -> RecType=20.
        # Pending rows can use 15/21. The quotation family (including 27)
        # remains fail-closed unless its native rows match the expected family.
        # Resolve Item masters (MasterType=6) so sundry/account rows are never
        # accidentally counted as document items. Observe ALL item-coded rows;
        # any unexpected RecType below forces manual review, not SYNCED.
        # C244: Query the native document rows first, then resolve each
        # Master1 item identity with a separate SELECT. Jet/Access does not
        # support every SQL Server JOIN shape. Do not filter by guessed RecType:
        # all item-master rows must be observed to detect unexpected types.
        $allNativeRows=@(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT I.RecType,I.SrNo,I.MasterCode1,I.Value1,I.D5
FROM Tran2 I
WHERE I.VchCode=@Code AND I.VchType=@Type
ORDER BY I.SrNo,I.RecType
'@ -Parameters $p)
        $confirmedItems=New-Object System.Collections.ArrayList
        foreach($candidate in $allNativeRows) {
            $candidateCode=[int]$candidate.MasterCode1
            if($candidateCode -le 0) {continue}
            $itemMasterRows=@(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT [Name] FROM [Master1]
WHERE [MasterType]=6 AND [Code]=@ItemCode
'@ -Parameters @{ItemCode=$candidateCode})
            if($itemMasterRows.Count -gt 1) {
                throw ('Native document item master is ambiguous: Code '+$candidateCode)
            }
            if($itemMasterRows.Count -eq 1) {
                $candidate | Add-Member -MemberType NoteProperty -Name VerifiedItemName `
                    -Value (([string]$itemMasterRows[0].Name).Trim()) -Force
                [void]$confirmedItems.Add($candidate)
            }
        }
        $nativeItems=@($confirmedItems.ToArray())
        if ($nativeItems.Count -ne $items.Count) {
            throw ('Native document item count mismatch: expected '+$items.Count+
                ', found '+$nativeItems.Count+' item-master rows.')
        }
        $expectedItemKinds=if($type -in @(12,13)) {@(4,15)} else {@(20,21)}
        foreach($nativeItem in $nativeItems) {
            if([int]$nativeItem.RecType -notin $expectedItemKinds) {
                throw ('Unexpected native document item RecType '+[int]$nativeItem.RecType+
                    ' for voucher type '+$type+'.')
            }
        }
        for($n=0;$n -lt $items.Count;$n++) {
            $row=$nativeItems[$n];$src=$items[$n]
            $nativeName=([string]$row.VerifiedItemName).Trim()
            if ([int]$row.SrNo -ne ($n+1) -or $nativeName -cne ([string]$src.itemName).Trim() -or
                [math]::Abs([decimal]$row.Value1-[decimal]$src.qty) -gt [decimal]0.001 -or
                [math]::Abs([decimal]$row.D5-[decimal]$src.amount) -gt [decimal]0.02) {
                throw ('Native document item mismatch at line '+($n+1))
            }
        }
        $expectedSundries=@($original.billSundries | Where-Object {$null -ne $_ -and ([string]$_.name).Trim()})
        $nativeSundries=@(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT SrNo,MasterCode1,Value3 FROM Tran2
WHERE VchCode=@Code AND VchType=@Type AND RecType=3 ORDER BY SrNo
'@ -Parameters $p)
        if ($nativeSundries.Count -ne $expectedSundries.Count) {throw 'Native document Bill Sundry row count mismatch.'}
        for($n=0;$n -lt $expectedSundries.Count;$n++) {
            $row=$nativeSundries[$n];$src=$expectedSundries[$n]
            $nativeName=Get-OfflineSyncMasterName -Connection $nativeReadConnection -IsSqlServer $isSql -Code ([int]$row.MasterCode1)
            if ($nativeName -cne ([string]$src.name).Trim() -or
                [math]::Abs([decimal]$row.Value3-[decimal]$src.amount) -gt [decimal]0.02) {
                throw ('Native document Bill Sundry mismatch at line '+($n+1))
            }
        }
        # C244: Native BUSY21 may write item-linked order references in Tran3.
        # Confirmed Access Sale Order 12 has one RecType=4 reference per item,
        # including ItemSrNo, item identity, party, quantity and NewRefAmount.
        # These are NOT grounds for a blanket rejection. Quotations with
        # unverified reference layouts remain review-required, never retried.
        $refs=@(Get-C192NativeReadRows -Connection $nativeReadConnection -IsSqlServer $isSql -Sql @'
SELECT RecType,ItemSrNo,MasterCode1,MasterCode2,Value1,
       NewRefAmount,NewRefVchType,NewRefVchCode
FROM Tran3 WHERE VchCode=@Code AND VchType=@Type
ORDER BY ItemSrNo,SrNo
'@ -Parameters $p)
        if($refs.Count -gt 0) {
            if($type -notin @(12,13)) {
                throw ('Native quotation reference layout requires review: '+$refs.Count+' reference row(s).')
            }
            if($refs.Count -ne $items.Count) {
                throw ('Native order item-reference count mismatch: expected '+$items.Count+
                    ', found '+$refs.Count+'.')
            }
            for($n=0;$n -lt $items.Count;$n++) {
                $ref=$refs[$n];$item=$items[$n];$nativeItem=$nativeItems[$n]
                if([int]$ref.RecType -ne 4 -or
                   [int]$ref.ItemSrNo -ne ($n+1) -or
                   [int]$ref.MasterCode1 -ne [int]$nativeItem.MasterCode1 -or
                   [int]$ref.MasterCode2 -ne [int]$head.MasterCode1 -or
                   [int]$ref.NewRefVchType -ne $type -or
                   [int]$ref.NewRefVchCode -ne $code -or
                   [math]::Abs([math]::Abs([decimal]$ref.Value1)-[decimal]$item.qty) -gt [decimal]0.001 -or
                   [math]::Abs([decimal]$ref.NewRefAmount-[decimal]$item.amount) -gt [decimal]0.02) {
                    throw ('Native order item-linked reference mismatch at line '+($n+1)+'.')
                }
            }
        }
        $finished=Set-OfflineSyncLedgerSynced -Connection $db -IsSqlServer $isSql `
            -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
            -ProcessingToken $token -ExpectedStatus 'PROCESSING' `
            -FinalVchNo $nativeNo -FinalVchCode $code
        if ([int]$finished -ne 1) {throw 'Native document posted, but ledger finalization was not confirmed.'}
        return @{success=$true;created=$true;httpStatus=200;localId=$id;
            reconciliationStatus='SYNCED';finalVchNo=$nativeNo;finalVchCode=$code;
            message='Document posted once and verified against native document rows.'}
    } catch {
        if (-not $ledgerClaimed) {
            return (& $fail 'C212_PRE_COM_FAILED' $_.Exception.Message 409)
        }
        $reason='C212_NATIVE_OUTCOME_UNCERTAIN: '+$_.Exception.Message
        if ($null -ne $db) {
            try {[void](Set-OfflineSyncLedgerReviewRequired -Connection $db -IsSqlServer $isSql `
                -Data $Data -InstanceId $InstanceId -CompanyCode $CompanyCode `
                -ProcessingToken $token -ErrorMessage $reason)} catch {}
        }
        return @{success=$false;httpStatus=409;localId=$id;reviewRequired=$true;
            canRetry=$false;retryable=$false;errorCode='C212_MANUAL_REVIEW_REQUIRED';error=$reason}
    } finally {
        if ($null -ne $nativeReadConnection) {
            try { $nativeReadConnection.Close() } catch {}
            try { $nativeReadConnection.Dispose() } catch {}
        }
        if ($appLockHeld -and $null -ne $db) {
            try {
                $cmd=$db.CreateCommand()
                try {
                    $cmd.CommandText="EXEC sys.sp_releaseapplock @Resource=@Resource, @LockOwner='Session';"
                    $param=$cmd.Parameters.Add('@Resource',[Data.SqlDbType]::NVarChar,255)
                    $param.Value=$appLockResource
                    [void]$cmd.ExecuteNonQuery()
                } finally {$cmd.Dispose()}
            } catch {}
        }
        if ($null -ne $db) {try {$db.Close()}catch{}}
        if ($null -ne $fileLock) {try {$fileLock.Dispose()}catch{}}
        if ($mutexHeld -and $null -ne $mutex) {try {$mutex.ReleaseMutex()}catch{}}
        if ($null -ne $mutex) {$mutex.Dispose()}
    }
}

# C226 companion is loaded AFTER common ledger and readback functions.
. (Join-Path $PSScriptRoot 'offline_new_document_sync_c226.ps1')

# C257 companion is load-only; no startup posting.
. (Join-Path $PSScriptRoot 'offline_accounting_sync_c257.ps1')
