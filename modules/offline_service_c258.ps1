# C258: shared admission control; no accounting or native writer logic.
function Test-C258OfflineRoute([string]$Method,[string]$Path) {
    if($Method -eq 'GET') {
        return ($Path -in @(
        '/health',
        '/auth/me',
        '/busy/offline/approval-policy',
        '/busy/offline-vouchers/web-approval-status',
        '/busy/offline-vouchers/purchase-inspect',
        '/busy/offline/catalog-scope',
        '/busy/offline/sales/items',
        '/busy/offline/purchase/items',
        '/busy/offline/documents/items',
        '/busy/offline/items/native-details',
        '/busy/parties',
        '/busy/cash-bank-accounts',
        '/busy/bill-sundries',
        '/busy/material-centers',
        '/busy/voucher-series',
        '/busy/voucher-types',
        '/busy/salesmen',
        '/busy/input-types',
        '/busy/numbering-config',
        '/busy/voucher/optional-fields-config',
        '/busy/voucher/optional-fields-values',
        '/busy/column-config',
        '/busy/permissions/my',
        '/busy/offline-backups'
        ) -or $Path -cmatch '^/busy/offline-backups/[a-f0-9]{32}$')
    }
    return ($Method -eq 'POST' -and $Path -in @(
        '/busy/offline-vouchers/sync',
        '/busy/offline-vouchers/reconcile',
        '/busy/offline-vouchers/repair',
        '/busy/offline-vouchers/web-approval',
        '/busy/offline-backups'
    ))
}
function New-C258DeferredResponse {
    return @{success=$false;errorCode='C258_FOREGROUND_BUSY';error='LIVE service is busy. LOCAL work was deferred before dispatch.';serviceMode='Offline';nativeSaveAttempted=$false;ledgerClaimed=$false;dispatchStarted=$false;retryable=$true}
}
function New-C258ReadDeferredResponse {
    return @{success=$false;errorCode='C258_READ_DEFERRED';error='LIVE activity interrupted a background read; no catalog should be replaced.';serviceMode='Offline';retryable=$true}
}
function Enter-C258Mutex([string]$Name,[int]$WaitMs) {
    $m=New-Object System.Threading.Mutex($false, "Global\BusyWeb_C258_$Name")
    try {
        try {$ok=$m.WaitOne($WaitMs)} catch [System.Threading.AbandonedMutexException] {$ok=$true}
        if($ok){return $m}
        $m.Dispose()
        return $null
    } catch {$m.Dispose();throw}
}
function Exit-C258Mutex($Mutex) {
    if($null -ne $Mutex){try {$Mutex.ReleaseMutex()} finally {$Mutex.Dispose()}}
}
# Main announces intent before waiting. Offline never waits while holding intent.
function Enter-C258OfflineNative {
    if($null -ne $script:C258Native){return $true}
    $intent=Enter-C258Mutex 'Foreground' 0
    if($null -eq $intent){return $false}
    try {$script:C258Native=Enter-C258Mutex 'Native' 0}
    finally {Exit-C258Mutex $intent}
    return ($null -ne $script:C258Native)
}
# Only direct-read catalog routes may bypass native admission; any COM fallback
# must obtain the same native lock before accessing the COM object.
function Enter-C258NativeForRequest {
    if($script:BusyBridgeServiceMode -eq 'Main' -and $script:C258RequestActive -and $null -eq $script:C258Native){
        $script:C258Native=Enter-C258Mutex 'Native' 30000
        if($null -eq $script:C258Native){throw 'BUSY native operation is still active; LIVE native read not started.'}
    }
    if($script:BusyBridgeServiceMode -eq 'Offline' -and $script:C258RequestActive) {
        if(-not (Enter-C258OfflineNative)){$script:C258ReadDeferred=$true;throw 'C258: LIVE activity; background native read deferred.'}
    }
}
function Test-C258DirectRead([string]$Method,[string]$Path) {
    return ($Method -eq 'GET' -and $Path -in @(
        '/busy/parties','/busy/cash-bank-accounts','/busy/offline/catalog-scope',
        '/busy/offline/sales/items','/busy/offline/purchase/items','/busy/offline/documents/items'
    ))
}
# Process-local caches must not retain a previous generation after another
# process attempted a financial/configuration mutation. Marker contains no data.
$script:C258GenerationPath=Join-Path (Split-Path $PSScriptRoot -Parent) 'auth-sessions\c258-cache-generation.runtime'
$script:C258GenerationSeen=''
function Update-C258CacheGeneration {
    try {
        if([IO.File]::Exists($script:C258GenerationPath)){
            $generation=[IO.File]::ReadAllText($script:C258GenerationPath)
            if($generation -ne $script:C258GenerationSeen){Clear-Cache;$script:C258GenerationSeen=$generation}
        }
    } catch {Clear-Cache}
}
function Publish-C258CacheGeneration {
    try {
        $generation=[guid]::NewGuid().ToString('N')
        [void][IO.Directory]::CreateDirectory((Split-Path $script:C258GenerationPath -Parent))
        [IO.File]::WriteAllText($script:C258GenerationPath,$generation)
        Clear-Cache
        $script:C258GenerationSeen=$generation
    } catch {Write-Warning 'C258 cache notification failed; existing cache TTL still applies.'}
}

# C259: recognize ONLY the read-only intent actually honored by each existing
# native writer. An arbitrary marker on Sale must never suppress invalidation.
function Test-C259SyncRequestPreview($Data) {
    try {
        $type=[int](Get-OfflineSyncPropertyValue -Object $Data -Names @('vchType') -DefaultValue 0)
        if($type -in @(14,19)){$field='accountingPreview'}
        elseif($type -eq 2){$field='e5PilotPreviewOnly'}
        elseif($type -in @(3,4,10,11,12,13,26,27)){$field='documentPreview'}
        else{return $false}
        return ([string](Get-OfflineSyncPropertyValue -Object $Data -Names @($field) -DefaultValue '') -ceq 'READ_ONLY')
    } catch {return $false}
}
function Test-C259SyncCachePublication([bool]$Invoked,[bool]$ReadOnly,$Result) {
    if(-not $Invoked){return $false}
    # For any contradictory native-write/review evidence, invalidate even if
    # the request carried a preview marker. Do not infer failure from HTTP status.
    foreach($name in @('nativeSaveAttempted','created','ledgerClaimed','alreadyProcessed','repaired','recovered','reviewRequired')){
        if((Get-OfflineSyncPropertyValue -Object $Result -Names @($name) -DefaultValue $false) -eq $true){return $true}
    }
    if([string](Get-OfflineSyncPropertyValue -Object $Result -Names @('finalVchNo') -DefaultValue '') -ne '' -or
       [string](Get-OfflineSyncPropertyValue -Object $Result -Names @('finalVchCode') -DefaultValue '') -ne '' -or
       [string](Get-OfflineSyncPropertyValue -Object $Result -Names @('reconciliationStatus') -DefaultValue '') -eq 'SYNCED'){return $true}
    if($ReadOnly){return $false}
    # Non-preview requests remain conservative: even an unsuccessful response
    # might have changed the native database or its durable ledger.
    return $true
}
