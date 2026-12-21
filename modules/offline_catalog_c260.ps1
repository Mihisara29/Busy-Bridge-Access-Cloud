# C260: READ-ONLY catalog equivalence. No voucher write or permission override.
function Get-C260CatalogHash([string]$Value) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Value)))).Replace('-','').ToLowerInvariant() }
    finally { $sha.Dispose() }
}
function Get-C260CatalogFiscalKey($Context) {
    $identity = "fiscal:v1|"+[string]$Context.dbType+"|"+[string]$Context.connection.DataSource+"|"+[string]$Context.database
    return (Get-C260CatalogHash ($identity.ToLowerInvariant()))
}
function Get-C260CatalogAccessKey([string]$Kind, $Access, [bool]$IsAdmin=$false) {
    # Exact same inputs used by Get-OfflineVoucherItemPage / Get-Parties.
    # Different group sets must not share a permission-scoped listing.
    $groups = (@($Access.groupCodes | ForEach-Object { [int]$_ } | Sort-Object -Unique) -join ',')
    if ($Kind -eq 'items') {
        return (Get-C260CatalogHash "items:v1|all=$IsAdmin|groups=$groups")
    }
    if ($Kind -eq 'parties') {
        return (Get-C260CatalogHash "parties:v1|enforce=$([bool]$Access.enforce)|all=$([bool]$Access.allEligibleRoots)|groups=$groups")
    }
    throw 'Unsupported catalog access kind.'
}
function Get-C260CatalogScope($AuthResult, [int]$VchType, [string]$InstanceId, [string]$CompanyCode) {
    if ($null -eq $AuthResult -or $null -eq $AuthResult.user -or
        [string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode) -or
        $VchType -notin @(2,3,4,9,10,11,12,13,26,27)) {
        return @{success=$false;error='Authenticated supported document catalog scope required.'}
    }
    $ctx=$null
    try {
        $items = Get-ItemGroupAccessForAuthUser -AuthResult $AuthResult -VchType $VchType -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
        $parties = Get-PartyGroupAccessForAuthUser -AuthResult $AuthResult -VchType $VchType -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
        $admin = Test-IsPermissionAdminUser -User $AuthResult.user
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection -or [string]::IsNullOrWhiteSpace([string]$ctx.database) -or [int]$ctx.dbType -notin @(0,1)) {
            throw 'Current fiscal catalog connection unavailable.'
        }
        $fiscalKey = Get-C260CatalogFiscalKey $ctx
        return @{success=$true;data=@{
            vchType=$VchType;fiscalKey=$fiscalKey
            itemKey=(Get-C260CatalogAccessKey -Kind items -Access $items -IsAdmin $admin)
            partyKey=(Get-C260CatalogAccessKey -Kind parties -Access $parties)
        }}
    } catch { return @{success=$false;error=$_.Exception.Message} }
    finally { if ($null -ne $ctx -and $null -ne $ctx.connection) { try { $ctx.connection.Close();$ctx.connection.Dispose() } catch {} } }
}
