# E19B: authenticated, append-only, encrypted recovery snapshots.
# No native BUSY calls, no SQL writes, no COM, no sync or voucher posting.
# Designed for Windows PowerShell 5.1, same Windows account on Main restarts.
$backupHome = [Environment]::GetFolderPath([System.Environment+SpecialFolder]::LocalApplicationData)
if ([string]::IsNullOrWhiteSpace($backupHome)) { $backupHome = $env:ProgramData }
if ([string]::IsNullOrWhiteSpace($backupHome)) { $backupHome = $PSScriptRoot }
$script:BusyWebOfflineBackupRoot = Join-Path $backupHome 'BusyWeb\OfflineBackupSnapshots'
$script:BusyWebOfflineBackupMaxBytes = 40 * 1024 * 1024

function Get-BWBHash([string]$Text) {
    $algorithm = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
        return ([System.BitConverter]::ToString($algorithm.ComputeHash($bytes))).Replace('-', '').ToLowerInvariant()
    } finally { $algorithm.Dispose() }
}

function Assert-BWBBackupScope([string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    if ($InstanceId -notmatch '^[a-zA-Z0-9_-]{1,64}$' -or
        $CompanyCode -notmatch '^[a-zA-Z0-9_-]{1,64}$' -or
        [string]::IsNullOrWhiteSpace($UserName) -or $UserName.Length -gt 128) {
        throw 'Invalid authenticated offline backup scope.'
    }
}
function Get-BWBBackupDirectory([string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    Assert-BWBBackupScope $InstanceId $CompanyCode $UserName
    $identity = (@($InstanceId, $CompanyCode, $UserName) | ForEach-Object { $_.Trim().ToLowerInvariant() }) -join '|'
    return (Join-Path $script:BusyWebOfflineBackupRoot (Get-BWBHash $identity))
}
function Get-BWBEntropy([string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    return [System.Text.Encoding]::UTF8.GetBytes(('BusyWeb E19B v1|' + $InstanceId.Trim().ToLowerInvariant() + '|' + $CompanyCode.Trim().ToLowerInvariant() + '|' + $UserName.Trim().ToLowerInvariant()))
}
function Protect-BWBData([byte[]]$Plain, [string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    return [System.Security.Cryptography.ProtectedData]::Protect($Plain, (Get-BWBEntropy $InstanceId $CompanyCode $UserName), [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
}
function Unprotect-BWBData([byte[]]$Cipher, [string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    return [System.Security.Cryptography.ProtectedData]::Unprotect($Cipher, (Get-BWBEntropy $InstanceId $CompanyCode $UserName), [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
}
function Read-BWBBackupRequestBody($request) {
    $limit = $script:BusyWebOfflineBackupMaxBytes + 5 * 1024 * 1024
    if ($request.ContentLength64 -gt $limit) { throw 'E19B request exceeds upload limit.' }
    $stream = New-Object System.IO.MemoryStream
    $chunk = New-Object byte[] 65536
    try {
        while ($true) {
            $count = $request.InputStream.Read($chunk, 0, $chunk.Length)
            if ($count -le 0) { break }
            if ($stream.Length + $count -gt $limit) { throw 'E19B request exceeds upload limit.' }
            $stream.Write($chunk, 0, $count)
        }
        return [System.Text.Encoding]::UTF8.GetString($stream.ToArray())
    } finally { $stream.Dispose() }
}
function Assert-BWBBackupEnvelope([string]$RawBackup, [string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    $payload = $RawBackup | ConvertFrom-Json -ErrorAction Stop
    if ([string]$payload.format -ne 'BUSYWEB_OFFLINE_RECOVERY' -or [int]$payload.schemaVersion -ne 1 -or
        [string]$payload.checksumSha256 -cnotmatch '^[a-f0-9]{64}$') {
        throw 'A valid E19A checksum-bearing recovery envelope is required.'
    }
    if ([string]$payload.scope.instanceId -ine $InstanceId -or
        [string]$payload.scope.companyCode -ine $CompanyCode -or
        [string]$payload.scope.userName -ine $UserName) {
        throw 'Backup envelope scope does not match authenticated BUSY identity.'
    }
    if (-not $payload.origin -or $payload.origin -notmatch '^https?://[^\s/]+(?::\d+)?$' -or
        [string]::IsNullOrWhiteSpace([string]$payload.exportedAt)) {
        throw 'Backup origin or export date is invalid.'
    }
    if ($null -eq $payload.records -or $null -eq $payload.catalogs) {
        throw 'Backup records or catalog manifest missing.'
    }
    # E19A JSON.stringify appends checksumSha256 as the final top-level property.
    # Validate its original canonical bytes rather than trusting only a declared hash.
    $suffix = ',"checksumSha256":"' + [string]$payload.checksumSha256 + '"}'
    if (-not $RawBackup.EndsWith($suffix, [System.StringComparison]::Ordinal)) {
        throw 'Recovery envelope checksum has unexpected canonical structure.'
    }
    $canonicalPayload = $RawBackup.Substring(0, $RawBackup.Length - $suffix.Length) + '}'
    if ((Get-BWBHash $canonicalPayload) -cne [string]$payload.checksumSha256) {
        throw 'E19A recovery envelope checksum verification failed.'
    }
    $records = @($payload.records)
    if ($records.Count -gt 200000) { throw 'Too many voucher records.' }
    $seen = @{}
    foreach ($row in $records) {
        if ([string]$row.instanceId -ine $InstanceId -or
            [string]$row.companyCode -ine $CompanyCode -or
            [string]$row.userName -ine $UserName -or
            [string]::IsNullOrWhiteSpace([string]$row.localId) -or
            $seen.ContainsKey(([string]$row.localId).ToLowerInvariant())) {
            throw 'Backup contains conflicting or cross-company voucher identities.'
        }
        $seen[([string]$row.localId).ToLowerInvariant()] = $true
    }
    foreach ($kind in @('sales', 'purchase')) {
        $catalog = $payload.catalogs.$kind
        if ($null -eq $catalog) { continue }
        if ([string]$catalog.instanceId -ine $InstanceId -or
            [string]$catalog.companyCode -ine $CompanyCode -or
            [string]$catalog.userName -ine $UserName) {
            throw ('Backup ' + $kind + ' catalog has a different company/user scope.')
        }
    }
    return @{ vouchers=$records.Count; salesCatalog=($null -ne $payload.catalogs.sales); purchaseCatalog=($null -ne $payload.catalogs.purchase) }
}
function Get-BWBBackupIndex([string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    $dir = Get-BWBBackupDirectory $InstanceId $CompanyCode $UserName
    if (!(Test-Path -LiteralPath $dir -PathType Container)) { return @() }
    $result = @()
    foreach ($file in @(Get-ChildItem -LiteralPath $dir -Filter '*.meta.json' -File -ErrorAction Stop)) {
        try {
            $meta = Get-Content -LiteralPath $file.FullName -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            $id = [string]$meta.snapshotId
            if ($id -cmatch '^[a-f0-9]{32}$' -and (Test-Path -LiteralPath (Join-Path $dir ($id + '.bwbackup')) -PathType Leaf)) {
                $result += $meta
            }
        } catch { Write-Warning 'Unreadable E19B metadata entry was ignored.' }
    }
    return @($result | Sort-Object -Property createdAt -Descending | Select-Object -First 50)
}
function Save-BWBBackup([string]$RawBackup, [string]$ReceivedSHA256, [string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    if ($ReceivedSHA256 -cnotmatch '^[a-f0-9]{64}$') { throw 'Client upload checksum missing.' }
    $rawBytes = [System.Text.Encoding]::UTF8.GetBytes($RawBackup)
    if ($rawBytes.Length -eq 0 -or $rawBytes.Length -gt $script:BusyWebOfflineBackupMaxBytes) { throw 'Recovery snapshot size unsupported.' }
    $actualSHA256 = Get-BWBHash $RawBackup
    if ($ReceivedSHA256 -cne $actualSHA256) { throw 'Recovery upload SHA256 mismatch.' }
    $counts = Assert-BWBBackupEnvelope $RawBackup $InstanceId $CompanyCode $UserName
    $dir = Get-BWBBackupDirectory $InstanceId $CompanyCode $UserName
    New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop | Out-Null
    $existing = @(Get-BWBBackupIndex $InstanceId $CompanyCode $UserName)
    $matching = @($existing | Where-Object { [string]$_.sha256 -ceq $actualSHA256 } | Select-Object -First 1)
    if ($matching.Count -eq 1) {
        $stored = Read-BWBBackup -SnapshotId ([string]$matching[0].snapshotId) -InstanceId $InstanceId -CompanyCode $CompanyCode -UserName $UserName
        if ([string]$stored.sha256 -cne $actualSHA256) { throw 'Existing backup snapshot could not be verified.' }
        return @{success=$true;durable=$true;alreadyStored=$true;snapshotId=[string]$matching[0].snapshotId;sha256=$actualSHA256;vouchers=[int]$matching[0].vouchers}
    }
    if (@(Get-ChildItem -LiteralPath $dir -Filter '*.meta.json' -File).Count -ge 1000) {
        throw 'Backup retention capacity reached. No old snapshot was deleted; administrator action required.'
    }
    $id = ([guid]::NewGuid().ToString('N')).ToLowerInvariant()
    $cipher = Protect-BWBData $rawBytes $InstanceId $CompanyCode $UserName
    $tmp = Join-Path $dir ($id + '.tmp')
    $dataPath = Join-Path $dir ($id + '.bwbackup')
    $metaPath = Join-Path $dir ($id + '.meta.json')
    try {
        [System.IO.File]::WriteAllBytes($tmp, $cipher)
        [System.IO.File]::Move($tmp, $dataPath)
        $verify = Unprotect-BWBData ([System.IO.File]::ReadAllBytes($dataPath)) $InstanceId $CompanyCode $UserName
        if ((Get-BWBHash ([System.Text.Encoding]::UTF8.GetString($verify))) -cne $actualSHA256) {
            throw 'Encrypted recovery snapshot readback failed.'
        }
        $meta = [ordered]@{
            snapshotId = $id; createdAt = ([DateTime]::UtcNow.ToString('o'));
            sha256 = $actualSHA256; vouchers=[int]$counts.vouchers;
            salesCatalog=[bool]$counts.salesCatalog; purchaseCatalog=[bool]$counts.purchaseCatalog;
            sizeBytes=[int]$rawBytes.Length
        }
        $metaTemp = Join-Path $dir ($id + '.meta.tmp')
        [System.IO.File]::WriteAllText($metaTemp, ($meta | ConvertTo-Json -Compress), [System.Text.Encoding]::UTF8)
        [System.IO.File]::Move($metaTemp, $metaPath)
        return @{success=$true;durable=$true;alreadyStored=$false;snapshotId=$id;sha256=$actualSHA256;vouchers=[int]$counts.vouchers}
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}
function Read-BWBBackup([string]$SnapshotId, [string]$InstanceId, [string]$CompanyCode, [string]$UserName) {
    if ($SnapshotId -cnotmatch '^[a-f0-9]{32}$') { throw 'Invalid snapshot identity.' }
    $dir = Get-BWBBackupDirectory $InstanceId $CompanyCode $UserName
    $metaPath = Join-Path $dir ($SnapshotId + '.meta.json')
    if (!(Test-Path -LiteralPath $metaPath -PathType Leaf)) { throw 'Snapshot does not exist.' }
    $entry = @(Get-Content -LiteralPath $metaPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop)
    if ([string]$entry[0].snapshotId -cne $SnapshotId) { throw 'Snapshot metadata does not match its identifier.' }
    if ($entry.Count -ne 1) { throw 'Snapshot unavailable for authenticated scope.' }
    $cipher = [System.IO.File]::ReadAllBytes((Join-Path $dir ($SnapshotId + '.bwbackup')))
    $plain = Unprotect-BWBData $cipher $InstanceId $CompanyCode $UserName
    $raw = [System.Text.Encoding]::UTF8.GetString($plain)
    if ((Get-BWBHash $raw) -cne [string]$entry[0].sha256) { throw 'Stored snapshot checksum mismatch.' }
    $null = Assert-BWBBackupEnvelope $raw $InstanceId $CompanyCode $UserName
    return @{success=$true;snapshotId=$SnapshotId;sha256=[string]$entry[0].sha256;backupJson=$raw}
}
