. "$PSScriptRoot\executive_jobs.ps1"
. "$PSScriptRoot\dashboard.ps1"
. "$PSScriptRoot\offline_backup_store.ps1"
. "$PSScriptRoot\offline_catalog_c260.ps1"
# modules/routes.ps1
# HTTP Route Handlers — Targeted Native Auth & Audit Trail Integration

function Read-RequestBody {
    param($request)
    $reader = New-Object System.IO.StreamReader($request.InputStream, [System.Text.Encoding]::UTF8)
    return $reader.ReadToEnd()
}

function Send-Response {
    param($response, $data, $statusCode = $null)
    try {
        if ($null -ne $statusCode) { $response.StatusCode = $statusCode }
        $serializeWatch = $null
        if ($null -ne $script:LedgerHttpTiming) { $serializeWatch = [System.Diagnostics.Stopwatch]::StartNew() }
        $json   = $data | ConvertTo-Json -Depth 10
        $buffer = [System.Text.Encoding]::UTF8.GetBytes($json)
        if ($null -ne $serializeWatch) { $serializeWatch.Stop() }
        $sendWatch = $null
        if ($null -ne $script:LedgerHttpTiming) {
            $script:LedgerHttpTiming.HttpStatus = [int]$response.StatusCode
            $sendWatch = [System.Diagnostics.Stopwatch]::StartNew()
        }
        $response.OutputStream.Write($buffer, 0, $buffer.Length)
        $response.OutputStream.Close()
        if ($null -ne $sendWatch) {
            $sendWatch.Stop()
            $script:LedgerHttpTiming.SerializerMs = [long]$serializeWatch.ElapsedMilliseconds
            $script:LedgerHttpTiming.SendMs = [long]$sendWatch.ElapsedMilliseconds
            $script:LedgerHttpTiming.ResponseBytes = $buffer.Length
        }
    } catch {
        if ($null -ne $script:LedgerHttpTiming) {
            Write-Host ('[LEDGER-HTTP] RESPONSE ERROR: ' + $_.Exception.Message) -ForegroundColor Red
        }
    } finally {
        if ($null -ne $script:LedgerHttpTiming) {
            $perf = $script:LedgerHttpTiming
            $perf.Watch.Stop()
            Write-Host ('[LEDGER-HTTP] {0}  {1}  status={2}  total={3:N0} ms ({4:N2} s)' -f `
                (Get-Date -Format 'HH:mm:ss.fff'), $perf.Path, $perf.HttpStatus,
                $perf.Watch.ElapsedMilliseconds, ($perf.Watch.ElapsedMilliseconds / 1000.0)) -ForegroundColor Magenta
            Write-Host ('[LEDGER-HTTP]    JSON serialize+encode : {0:N0} ms' -f $perf.SerializerMs) -ForegroundColor Gray
            Write-Host ('[LEDGER-HTTP]    HTTP output write    : {0:N0} ms' -f $perf.SendMs) -ForegroundColor Gray
            Write-Host ('[LEDGER-HTTP]    Payload bytes        : {0:N0}' -f $perf.ResponseBytes) -ForegroundColor Gray
            Write-Host '[LEDGER-HTTP] Browser wait also includes network transfer and JSON parsing. Use the benchmark script.' -ForegroundColor DarkGray
            $script:LedgerHttpTiming = $null
        }
    }
}

function Get-QueryStringValue {
    param($queryString, [string]$key, [string]$defaultValue = "")
    $value = $queryString[$key]
    if ($value -and $value -ne "") { return $value }
    return $defaultValue
}

function Get-ServerId {
    return "busy-server-native-unified"
}

# ===============================================================
# VOUCHER PARTY ACCOUNT ACCESS PERMISSIONS
# ===============================================================

function Test-IsPartyAccessVoucherType {
    param([int]$VchType)

    return @(
        9, 26, 12, 11, 3, 14,
        2, 27, 13, 4, 10, 19
    ) -contains $VchType
}

function Test-IsPermissionAdminUser {
    param($User)

    if ($null -eq $User) {
        return $false
    }

    $role = ([string]$User.role).Trim().ToLowerInvariant()
    return ($role -eq "superadmin")
}

function Get-PartyGroupAccessForAuthUser {
    param(
        $AuthResult,
        [int]$VchType,
        [string]$InstanceId = "",
        [string]$CompanyCode = "",
        [bool]$RequireAuth = $true
    )

    # Trusted bridge-secret/internal calls keep the existing unrestricted path.
    if (-not $RequireAuth) {
        return @{ enforce = $false; groupCodes = @(); allEligibleRoots = $false }
    }

    if (-not (Test-IsPartyAccessVoucherType -VchType $VchType)) {
        return @{ enforce = $false; groupCodes = @(); allEligibleRoots = $false }
    }

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        (Test-IsPermissionAdminUser -User $AuthResult.user)
    ) {
        # Admins bypass user branch assignments, but the Party field itself is
        # still limited to the three eligible BUSY roots required by the business.
        return @{ enforce = $true; groupCodes = @(); allEligibleRoots = $true }
    }

    # IMPORTANT:
    # Always read the normal user's CURRENT MobileUserPreference row from the
    # selected BUSY company. Do not trust only the permission snapshot embedded
    # in an existing auth token: the administrator may have changed M2 after the
    # token was issued. Using the live row also makes permission changes effective
    # immediately without requiring a new token.
    $groupCodes = @()
    $m2 = "{}"
    $liveProfileFound = $false

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        -not [string]::IsNullOrWhiteSpace([string]$AuthResult.user.name)
    ) {
        try {
            $permissionResult = Get-UserPermissions `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode

            if ($permissionResult.success) {
                $activeName = ([string]$AuthResult.user.name).Trim().ToLowerInvariant()
                $profile = @($permissionResult.data) |
                    Where-Object {
                        ([string]$_.name).Trim().ToLowerInvariant() -eq $activeName
                    } |
                    Select-Object -First 1

                if ($null -ne $profile) {
                    $liveProfileFound = $true

                    if ($null -ne $profile.M2) {
                        $m2 = [string]$profile.M2
                    }
                }
            }
        }
        catch {
            # Fail closed below. We deliberately do not turn a DB read problem
            # into unrestricted Party access.
            $liveProfileFound = $false
            $m2 = "{}"
        }
    }

    # Compatibility fallback only when the live profile genuinely cannot be
    # found. This supports older/native tokens while still preferring the DB.
    if (
        -not $liveProfileFound -and
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        $null -ne $AuthResult.user.permissions -and
        $null -ne $AuthResult.user.permissions.M2
    ) {
        $m2 = [string]$AuthResult.user.permissions.M2
    }

    try {
        $fieldsMap = $m2 | ConvertFrom-Json
        $prop = $fieldsMap.PSObject.Properties["$VchType"]

        if ($null -ne $prop -and $null -ne $prop.Value) {
            $voucherConfig = $prop.Value

            if ($null -ne $voucherConfig.partyGroupCodes) {
                foreach ($rawCode in @($voucherConfig.partyGroupCodes)) {
                    $code = 0
                    if ([int]::TryParse([string]$rawCode, [ref]$code) -and $code -gt 0) {
                        if ($groupCodes -notcontains $code) {
                            $groupCodes += $code
                        }
                    }
                }
            }
        }
    }
    catch {
        $groupCodes = @()
    }

    return @{
        enforce          = $true
        groupCodes       = @($groupCodes)
        allEligibleRoots = $false
    }
}

function Test-VoucherPartyAccountAccess {
    param(
        $AuthResult,
        $Data,
        [string]$InstanceId,
        [string]$CompanyCode,
        [bool]$RequireAuth = $true
    )

    if (-not $RequireAuth) {
        return @{ success = $true; allowed = $true; deniedAccounts = @() }
    }

    if ($null -eq $Data -or $null -eq $Data.vchType) {
        return @{ success = $true; allowed = $true; deniedAccounts = @() }
    }

    $vchType = [int]$Data.vchType

    if (-not (Test-IsPartyAccessVoucherType -VchType $vchType)) {
        return @{ success = $true; allowed = $true; deniedAccounts = @() }
    }

    $access = Get-PartyGroupAccessForAuthUser `
        -AuthResult $AuthResult `
        -VchType $vchType `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode `
        -RequireAuth $RequireAuth

    $accountNames = @()

    if ($vchType -eq 14 -or $vchType -eq 19) {
        # Receipt: Credit rows are the counterparty side.
        # Payment: Debit rows are the counterparty side.
        foreach ($account in @($Data.accounts)) {
            if ($null -eq $account) { continue }

            $dc = ([string]$account.dc).Trim().ToUpperInvariant()
            $isPartySide =
                ($vchType -eq 14 -and $dc -eq "C") -or
                ($vchType -eq 19 -and $dc -eq "D")

            if ($isPartySide) {
                $name = ([string]$account.accountName).Trim()
                if (-not [string]::IsNullOrWhiteSpace($name)) {
                    $accountNames += $name
                }
            }
        }
    }
    else {
        $partyName = ([string]$Data.party).Trim()
        if (-not [string]::IsNullOrWhiteSpace($partyName)) {
            $accountNames += $partyName
        }
    }

    return Test-PartyAccountsAllowed `
        -AccountNames @($accountNames) `
        -AllowedGroupCodes @($access.groupCodes) `
        -AllowAllEligibleRoots ([bool]$access.allEligibleRoots) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode
}


# ===============================================================
# JOURNAL / CONTRA DEBIT/CREDIT ACCOUNT ACCESS
# ===============================================================

function Test-IsDebitCreditAccessVoucherType {
    param([int]$VchType)
    return @(15, 16) -contains $VchType
}

function Get-AccountSideAccessForAuthUser {
    param(
        $AuthResult,
        [int]$VchType,
        [string]$Dc,
        [string]$InstanceId = "",
        [string]$CompanyCode = "",
        [bool]$RequireAuth = $true
    )

    if (-not $RequireAuth) {
        return @{ enforce = $false; groupCodes = @(); accountCodes = @(); allAccounts = $true }
    }

    if (-not (Test-IsDebitCreditAccessVoucherType -VchType $VchType)) {
        return @{ enforce = $false; groupCodes = @(); accountCodes = @(); allAccounts = $false }
    }

    $side = ([string]$Dc).Trim().ToUpperInvariant()
    if ($side -ne "D" -and $side -ne "C") {
        return @{ enforce = $true; groupCodes = @(); accountCodes = @(); allAccounts = $false; invalidSide = $true }
    }

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        (Test-IsPermissionAdminUser -User $AuthResult.user)
    ) {
        return @{ enforce = $true; groupCodes = @(); accountCodes = @(); allAccounts = $true }
    }

    $m2 = "{}"
    $liveProfileFound = $false

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        -not [string]::IsNullOrWhiteSpace([string]$AuthResult.user.name)
    ) {
        try {
            $permissionResult = Get-UserPermissions `
                -InstanceId $InstanceId `
                -CompanyCode $CompanyCode

            if ($permissionResult.success) {
                $activeName = ([string]$AuthResult.user.name).Trim().ToLowerInvariant()
                $profile = @($permissionResult.data) |
                    Where-Object { ([string]$_.name).Trim().ToLowerInvariant() -eq $activeName } |
                    Select-Object -First 1

                if ($null -ne $profile) {
                    $liveProfileFound = $true
                    if ($null -ne $profile.M2) { $m2 = [string]$profile.M2 }
                }
            }
        }
        catch {
            $liveProfileFound = $false
            $m2 = "{}"
        }
    }

    if (
        -not $liveProfileFound -and
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        $null -ne $AuthResult.user.permissions -and
        $null -ne $AuthResult.user.permissions.M2
    ) {
        $m2 = [string]$AuthResult.user.permissions.M2
    }

    $groupCodes = @()

    try {
        $fieldsMap = $m2 | ConvertFrom-Json
        $prop = $fieldsMap.PSObject.Properties["$VchType"]

        if ($null -ne $prop -and $null -ne $prop.Value) {
            $voucherConfig = $prop.Value
            $groupProperty = if ($side -eq "D") { "debitGroupCodes" } else { "creditGroupCodes" }

            $groupProp = $voucherConfig.PSObject.Properties[$groupProperty]
            if ($null -ne $groupProp -and $null -ne $groupProp.Value) {
                foreach ($rawCode in @($groupProp.Value)) {
                    $code = 0
                    if ([int]::TryParse([string]$rawCode, [ref]$code) -and $code -gt 0 -and $groupCodes -notcontains $code) {
                        $groupCodes += $code
                    }
                }
            }
        }
    }
    catch {
        $groupCodes = @()
    }

    # V4 Journal/Contra policy is GROUP-ONLY. Legacy debitAccountCodes /
    # creditAccountCodes values are intentionally ignored server-side so an
    # old V3 profile cannot continue granting an individual ledger.
    return @{
        enforce      = $true
        groupCodes   = @($groupCodes)
        accountCodes = @()
        allAccounts  = $false
    }
}

function Test-VoucherDebitCreditAccountAccess {
    param(
        $AuthResult,
        $Data,
        [string]$InstanceId,
        [string]$CompanyCode,
        [bool]$RequireAuth = $true
    )

    if (-not $RequireAuth -or $null -eq $Data -or $null -eq $Data.vchType) {
        return @{ success = $true; allowed = $true; deniedAccounts = @() }
    }

    $vchType = [int]$Data.vchType
    if (-not (Test-IsDebitCreditAccessVoucherType -VchType $vchType)) {
        return @{ success = $true; allowed = $true; deniedAccounts = @() }
    }

    $debitNames = @()
    $creditNames = @()
    $invalidSideAccounts = @()

    foreach ($account in @($Data.accounts)) {
        if ($null -eq $account) { continue }
        $name = ([string]$account.accountName).Trim()
        if ([string]::IsNullOrWhiteSpace($name)) { continue }

        $dc = ([string]$account.dc).Trim().ToUpperInvariant()
        if ($dc -eq "D") { $debitNames += $name }
        elseif ($dc -eq "C") { $creditNames += $name }
        else { $invalidSideAccounts += $name }
    }

    if ($invalidSideAccounts.Count -gt 0) {
        return @{ success=$true; allowed=$false; deniedAccounts=@($invalidSideAccounts); deniedDebitAccounts=@(); deniedCreditAccounts=@() }
    }

    $debitAccess = Get-AccountSideAccessForAuthUser `
        -AuthResult $AuthResult -VchType $vchType -Dc "D" `
        -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $RequireAuth

    $creditAccess = Get-AccountSideAccessForAuthUser `
        -AuthResult $AuthResult -VchType $vchType -Dc "C" `
        -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $RequireAuth

    $debitCheck = Test-AccountsAllowedByCodes `
        -AccountNames @($debitNames) `
        -AllowedGroupCodes @($debitAccess.groupCodes) `
        -AllowedAccountCodes @($debitAccess.accountCodes) `
        -AllowAllAccounts ([bool]$debitAccess.allAccounts) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $debitCheck.success) {
        return @{ success=$false; allowed=$false; error=$debitCheck.error; deniedAccounts=@($debitCheck.deniedAccounts) }
    }

    $creditCheck = Test-AccountsAllowedByCodes `
        -AccountNames @($creditNames) `
        -AllowedGroupCodes @($creditAccess.groupCodes) `
        -AllowedAccountCodes @($creditAccess.accountCodes) `
        -AllowAllAccounts ([bool]$creditAccess.allAccounts) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $creditCheck.success) {
        return @{ success=$false; allowed=$false; error=$creditCheck.error; deniedAccounts=@($creditCheck.deniedAccounts) }
    }

    $denied = @($debitCheck.deniedAccounts) + @($creditCheck.deniedAccounts)
    return @{
        success              = $true
        allowed              = ($denied.Count -eq 0)
        deniedAccounts       = @($denied)
        deniedDebitAccounts  = @($debitCheck.deniedAccounts)
        deniedCreditAccounts = @($creditCheck.deniedAccounts)
    }
}


# ===============================================================
# VOUCHER ITEM GROUP ACCESS PERMISSIONS
# ===============================================================

function Test-IsItemGroupAccessVoucherType {
    param([int]$VchType)

    return @(
        9, 2, 12, 13, 26, 27, 3, 10, 11, 4
    ) -contains $VchType
}

function Get-LiveItemPermissionM2Fast {
    param(
        [string]$UserName = "",
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    $trimmedUserName = ([string]$UserName).Trim()
    if ([string]::IsNullOrWhiteSpace($trimmedUserName)) {
        return @{ success = $true; found = $false; m2 = "{}" }
    }

    $conn = $null

    try {
        $found = Get-InstanceForCompany `
            -CompanyCode $CompanyCode `
            -InstanceId $InstanceId

        if (-not $found) {
            return @{
                success = $false
                found   = $false
                m2      = "{}"
                error   = "Company not found in instances.json"
            }
        }

        $inst = $found.instance
        $dbType = if ($null -ne $inst.dbType) { [int]$inst.dbType } else { 0 }

        if ($dbType -eq 1) {
            $sqlDb = Get-SqlDatabaseName `
                -CompanyCode $CompanyCode `
                -InstanceId $inst.id

            $conn = Open-SqlConnection `
                -SqlServer $inst.sqlServer `
                -Database $sqlDb `
                -SqlUser $inst.sqlUser `
                -SqlPassword $inst.sqlPassword

            $cmd = $conn.CreateCommand()
            $cmd.CommandText = @"
SELECT TOP 1
    CASE
        WHEN M2 IS NULL THEN '{}'
        ELSE CAST(M2 AS NVARCHAR(MAX))
    END
FROM MobileUserPreference
WHERE [Name] = @userName
"@
            $cmd.Parameters.AddWithValue("@userName", $trimmedUserName) | Out-Null

            $rawM2 = $cmd.ExecuteScalar()

            if ($null -eq $rawM2 -or $rawM2 -eq [System.DBNull]::Value) {
                return @{ success = $true; found = $false; m2 = "{}" }
            }

            return @{
                success = $true
                found   = $true
                m2      = [string]$rawM2
            }
        }

        $permissionResult = Get-UserPermissions `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if (-not $permissionResult.success) {
            return @{
                success = $false
                found   = $false
                m2      = "{}"
                error   = $permissionResult.error
            }
        }

        $activeName = $trimmedUserName.ToLowerInvariant()
        $profile = @($permissionResult.data) |
            Where-Object {
                ([string]$_.name).Trim().ToLowerInvariant() -eq $activeName
            } |
            Select-Object -First 1

        if ($null -eq $profile) {
            return @{ success = $true; found = $false; m2 = "{}" }
        }

        $m2 = "{}"
        if ($null -ne $profile.M2) {
            $m2 = [string]$profile.M2
        }

        return @{ success = $true; found = $true; m2 = $m2 }
    }
    catch {
        return @{
            success = $false
            found   = $false
            m2      = "{}"
            error   = $_.Exception.Message
        }
    }
    finally {
        if ($null -ne $conn) {
            try { $conn.Close() } catch {}
        }
    }
}


function Get-NewPermissionProfileDefaultAccess {
    param(
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    # NEW profiles start with full branch access for:
    # - Party Account Groups
    # - Item Groups
    # - Journal/Contra Debit Account Groups
    # - Journal/Contra Credit Account Groups
    #
    # Voucher Add/Modify permissions remain separate and are not enabled here.

    $partyResult = Get-PartyAccountGroups `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $partyResult.success) {
        return @{
            success = $false
            error = "Could not load Party Account Group roots: $($partyResult.error)"
        }
    }

    $itemResult = Get-AllItemGroupPermissionNodes `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $itemResult.success) {
        return @{
            success = $false
            error = "Could not load Item Group roots: $($itemResult.error)"
        }
    }

    $accountResult = Get-AllAccountPermissionNodes `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $accountResult.success) {
        return @{
            success = $false
            error = "Could not load Chart of Accounts roots: $($accountResult.error)"
        }
    }

    $partyRootCodes = @(
        @($partyResult.data) |
        ForEach-Object { [int]$_.rootCode } |
        Where-Object { $_ -gt 0 } |
        Sort-Object -Unique
    )

    $itemRootCodes = @(
        @($itemResult.data) |
        ForEach-Object { [int]$_.rootCode } |
        Where-Object { $_ -gt 0 } |
        Sort-Object -Unique
    )

    $accountRootCodes = @(
        @($accountResult.data) |
        ForEach-Object { [int]$_.rootCode } |
        Where-Object { $_ -gt 0 } |
        Sort-Object -Unique
    )

    if ($partyRootCodes.Count -eq 0) {
        return @{ success = $false; error = "No eligible Party Account Group roots were found." }
    }

    if ($itemRootCodes.Count -eq 0) {
        return @{ success = $false; error = "No Item Group roots were found." }
    }

    if ($accountRootCodes.Count -eq 0) {
        return @{ success = $false; error = "No Chart of Accounts roots were found." }
    }

    $permissionMap = [ordered]@{}

    $partyVoucherTypes = @(9, 26, 12, 11, 3, 14, 2, 27, 13, 4, 10, 19)
    $itemVoucherTypes = @(9, 2, 12, 13, 26, 27, 3, 10, 11, 4)
    $debitCreditVoucherTypes = @(15, 16)

    foreach ($vchType in $partyVoucherTypes) {
        $key = [string]$vchType

        if (-not $permissionMap.Contains($key)) {
            $permissionMap[$key] = [ordered]@{}
        }

        $permissionMap[$key]["partyGroupCodes"] = @($partyRootCodes)
    }

    foreach ($vchType in $itemVoucherTypes) {
        $key = [string]$vchType

        if (-not $permissionMap.Contains($key)) {
            $permissionMap[$key] = [ordered]@{}
        }

        $permissionMap[$key]["itemGroupCodes"] = @($itemRootCodes)
    }

    foreach ($vchType in $debitCreditVoucherTypes) {
        $key = [string]$vchType

        if (-not $permissionMap.Contains($key)) {
            $permissionMap[$key] = [ordered]@{}
        }

        $permissionMap[$key]["debitGroupCodes"] = @($accountRootCodes)
        $permissionMap[$key]["creditGroupCodes"] = @($accountRootCodes)

        # Current Journal/Contra model is GROUP-ONLY.
        $permissionMap[$key]["debitAccountCodes"] = @()
        $permissionMap[$key]["creditAccountCodes"] = @()
    }

    $m2Json = $permissionMap | ConvertTo-Json -Depth 20 -Compress

    Write-Host (
        "   [PERMISSION DEFAULT ACCESS] company={0} partyRoots={1} itemRoots={2} accountRoots={3}" -f `
        $CompanyCode,
        $partyRootCodes.Count,
        $itemRootCodes.Count,
        $accountRootCodes.Count
    ) -ForegroundColor Green

    return @{
        success = $true
        data = @{
            M2 = $m2Json
            partyRootCodes = @($partyRootCodes)
            itemRootCodes = @($itemRootCodes)
            accountRootCodes = @($accountRootCodes)
        }
    }
}

function Get-ItemGroupAccessForAuthUser {
    param(
        $AuthResult,
        [int]$VchType,
        [string]$InstanceId = "",
        [string]$CompanyCode = "",
        [bool]$RequireAuth = $true
    )

    # Trusted bridge-secret/internal calls keep the existing unrestricted path.
    if (-not $RequireAuth) {
        return @{ enforce = $false; groupCodes = @(); allItems = $true }
    }

    if (-not (Test-IsItemGroupAccessVoucherType -VchType $VchType)) {
        return @{ enforce = $false; groupCodes = @(); allItems = $false }
    }

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        (Test-IsPermissionAdminUser -User $AuthResult.user)
    ) {
        return @{ enforce = $true; groupCodes = @(); allItems = $true }
    }

    # Read the CURRENT MobileUserPreference.M2 row so changes made by an
    # administrator take effect immediately without requiring a new login token.
    #
    # SQL Server hot path: read only this user's M2 instead of loading all
    # MobileUserPreference rows on every item-search request.
    $groupCodes = @()
    $m2 = "{}"
    $liveProfileFound = $false

    if (
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        -not [string]::IsNullOrWhiteSpace([string]$AuthResult.user.name)
    ) {
        $liveM2 = Get-LiveItemPermissionM2Fast `
            -UserName ([string]$AuthResult.user.name) `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if ($liveM2.success -and $liveM2.found) {
            $liveProfileFound = $true
            $m2 = [string]$liveM2.m2
        }
    }

    # Compatibility fallback for older/native tokens only when the live row
    # genuinely cannot be found.
    if (
        -not $liveProfileFound -and
        $null -ne $AuthResult -and
        $null -ne $AuthResult.user -and
        $null -ne $AuthResult.user.permissions -and
        $null -ne $AuthResult.user.permissions.M2
    ) {
        $m2 = [string]$AuthResult.user.permissions.M2
    }

    try {
        $fieldsMap = $m2 | ConvertFrom-Json
        $prop = $fieldsMap.PSObject.Properties["$VchType"]

        if ($null -ne $prop -and $null -ne $prop.Value) {
            $voucherConfig = $prop.Value
            $groupProp = $voucherConfig.PSObject.Properties["itemGroupCodes"]

            if ($null -ne $groupProp -and $null -ne $groupProp.Value) {
                foreach ($rawCode in @($groupProp.Value)) {
                    $code = 0
                    if (
                        [int]::TryParse([string]$rawCode, [ref]$code) -and
                        $code -gt 0 -and
                        $groupCodes -notcontains $code
                    ) {
                        $groupCodes += $code
                    }
                }
            }
        }
    }
    catch {
        $groupCodes = @()
    }

    return @{
        enforce    = $true
        groupCodes = @($groupCodes)
        allItems   = $false
    }
}

function Get-AllItemGroupPermissionNodes {
    param(
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    # Read-only permission master. Never initialize BUSY COM here.
    if ($null -eq $script:BusyCloudItemGroupTreeCache) {
        $script:BusyCloudItemGroupTreeCache = @{}
    }

    $cacheKey = (
        "{0}|{1}|item-group-tree" -f
        $InstanceId,
        $CompanyCode
    ).ToLowerInvariant()

    if ($script:BusyCloudItemGroupTreeCache.ContainsKey($cacheKey)) {
        $entry = $script:BusyCloudItemGroupTreeCache[$cacheKey]

        if (
            $entry -and
            $entry.expires -and
            (Get-Date) -lt $entry.expires
        ) {
            Write-Host (
                "  [ITEM-GROUP-TREE-FAST] cache HIT {0}/{1} rows={2}" -f
                $InstanceId,
                $CompanyCode,
                @($entry.data).Count
            ) -ForegroundColor DarkCyan

            return @{
                success = $true
                count = @($entry.data).Count
                data = @($entry.data)
            }
        }

        try {
            $script:BusyCloudItemGroupTreeCache.Remove($cacheKey)
        }
        catch {
        }
    }

    $startedAt = Get-Date
    $ctx = $null
    $reader = $null

    try {
        $resolver = Get-Command `
            Get-BusyCloudFastConfigDbContext `
            -ErrorAction SilentlyContinue

        if ($null -eq $resolver) {
            throw "Fast fiscal database resolver is unavailable."
        }

        $ctx = Get-BusyCloudFastConfigDbContext `
            -InstanceId $InstanceId `
            -CompanyCode $CompanyCode

        if (
            $null -eq $ctx -or
            $null -eq $ctx.connection
        ) {
            throw "Direct fiscal database connection is unavailable."
        }

        $cmd = $ctx.connection.CreateCommand()
        try {
            $cmd.CommandTimeout = 5
        }
        catch {
        }

        $cmd.CommandText = @"
SELECT
    Code,
    Name,
    Alias,
    ParentGrp
FROM Master1
WHERE MasterType = 5
ORDER BY Name
"@

        $reader = $cmd.ExecuteReader()

        $rows = @()
        $byCode = @{}

        while ($reader.Read()) {
            $code = 0
            $parentCode = 0
            $name = ""
            $alias = ""

            try {
                if (-not $reader.IsDBNull(0)) {
                    $code = [int]$reader.GetValue(0)
                }
            }
            catch {
                $code = 0
            }

            try {
                if (-not $reader.IsDBNull(1)) {
                    $name = ([string]$reader.GetValue(1)).Trim()
                }
            }
            catch {
                $name = ""
            }

            try {
                if (-not $reader.IsDBNull(2)) {
                    $alias = ([string]$reader.GetValue(2)).Trim()
                }
            }
            catch {
                $alias = ""
            }

            try {
                if (-not $reader.IsDBNull(3)) {
                    $parentCode = [int]$reader.GetValue(3)
                }
            }
            catch {
                $parentCode = 0
            }

            if ($code -gt 0) {
                $row = [pscustomobject]@{
                    code = $code
                    name = $name
                    alias = $alias
                    parentCode = $parentCode
                }

                $rows += $row
                $byCode[$code] = $row
            }
        }

        try { $reader.Close() } catch {}
        try { $reader.Dispose() } catch {}
        $reader = $null

        $nodes = @()

        foreach ($row in @($rows)) {
            $chain = @()
            $current = [int]$row.code
            $visited = @{}

            for ($guard = 0; $guard -lt 100; $guard++) {
                if (
                    $current -le 0 -or
                    -not $byCode.ContainsKey($current) -or
                    $visited.ContainsKey($current)
                ) {
                    break
                }

                $visited[$current] = $true
                $chain += $byCode[$current]
                $current = [int]$byCode[$current].parentCode
            }

            $ordered = @()

            for ($i = $chain.Count - 1; $i -ge 0; $i--) {
                $ordered += $chain[$i]
            }

            $pathNames = @(
                $ordered |
                ForEach-Object { [string]$_.name }
            )

            $rootCode = if ($ordered.Count -gt 0) {
                [int]$ordered[0].code
            }
            else {
                [int]$row.code
            }

            $rootName = if ($ordered.Count -gt 0) {
                [string]$ordered[0].name
            }
            else {
                [string]$row.name
            }

            $nodes += [pscustomobject]@{
                rootCode = $rootCode
                rootName = $rootName
                nodeType = "GROUP"
                code = [int]$row.code
                name = [string]$row.name
                alias = [string]$row.alias
                parentCode = [int]$row.parentCode
                level = [Math]::Max(0, $ordered.Count - 1)
                pathText = ($pathNames -join " > ")
            }
        }

        $sorted = @(
            $nodes |
            Sort-Object pathText, name
        )

        $script:BusyCloudItemGroupTreeCache[$cacheKey] = @{
            expires = (Get-Date).AddMinutes(30)
            data = @($sorted)
        }

        $elapsedMs = [int](
            ((Get-Date) - $startedAt).TotalMilliseconds
        )

        Write-Host (
            "  [ITEM-GROUP-TREE-FAST] {0}/{1} db={2} rows={3} elapsedMs={4}" -f
            $InstanceId,
            $CompanyCode,
            [string]$ctx.database,
            $sorted.Count,
            $elapsedMs
        ) -ForegroundColor DarkCyan

        return @{
            success = $true
            count = $sorted.Count
            data = @($sorted)
        }
    }
    catch {
        $elapsedMs = [int](
            ((Get-Date) - $startedAt).TotalMilliseconds
        )

        Write-Host (
            "  [ITEM-GROUP-TREE-FAST FAIL] {0}/{1} elapsedMs={2} error={3}" -f
            $InstanceId,
            $CompanyCode,
            $elapsedMs,
            $_.Exception.Message
        ) -ForegroundColor Red

        return @{
            success = $false
            error = $_.Exception.Message
            data = @()
        }
    }
    finally {
        if ($reader) {
            try { $reader.Close() } catch {}
            try { $reader.Dispose() } catch {}
        }

        if (
            $ctx -and
            $ctx.connection
        ) {
            try { $ctx.connection.Close() } catch {}
            try { $ctx.connection.Dispose() } catch {}
        }
    }
}

function Get-ItemPermissionSnapshot {
    param(
        [int[]]$AllowedGroupCodes,
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $fi) {
        return @{ success = $false; error = "BUSY connection failed" }
    }

    try {
        $rst = $fi.GetRecordset(@"
SELECT
    Code,
    MasterType,
    Name,
    Alias,
    ParentGrp
FROM Master1
WHERE MasterType = 5 OR MasterType = 6
"@)

        $groups = @()
        $items = @()
        $groupByCode = @{}
        $itemByCode = @{}
        $itemByName = @{}

        if ($rst -and -not $rst.EOF) {
            try { $rst.MoveFirst() } catch {}

            while (-not $rst.EOF) {
                $code = 0
                $masterType = 0
                $parentCode = 0
                $name = ""
                $alias = ""

                try {
                    $raw = $rst.Fields.Item("Code").Value
                    if ($null -ne $raw -and $raw -ne [System.DBNull]::Value) {
                        $code = [int]$raw
                    }
                } catch {}

                try {
                    $raw = $rst.Fields.Item("MasterType").Value
                    if ($null -ne $raw -and $raw -ne [System.DBNull]::Value) {
                        $masterType = [int]$raw
                    }
                } catch {}

                try {
                    $raw = $rst.Fields.Item("ParentGrp").Value
                    if ($null -ne $raw -and $raw -ne [System.DBNull]::Value) {
                        $parentCode = [int]$raw
                    }
                } catch {}

                try {
                    $raw = $rst.Fields.Item("Name").Value
                    if ($null -ne $raw -and $raw -ne [System.DBNull]::Value) {
                        $name = $raw.ToString().Trim()
                    }
                } catch {}

                try {
                    $raw = $rst.Fields.Item("Alias").Value
                    if ($null -ne $raw -and $raw -ne [System.DBNull]::Value) {
                        $alias = $raw.ToString().Trim()
                    }
                } catch {}

                if ($code -gt 0 -and $masterType -eq 5) {
                    $row = [pscustomobject]@{
                        code       = $code
                        parentCode = $parentCode
                        name       = $name
                    }
                    $groups += $row
                    $groupByCode[$code] = $row
                }
                elseif ($code -gt 0 -and $masterType -eq 6) {
                    $row = [pscustomobject]@{
                        code       = $code
                        parentCode = $parentCode
                        name       = $name
                        alias      = $alias
                    }
                    $items += $row
                    $itemByCode[$code] = $row

                    $nameKey = $name.Trim().ToLowerInvariant()
                    if (-not [string]::IsNullOrWhiteSpace($nameKey)) {
                        $itemByName[$nameKey] = $row
                    }
                }

                $rst.MoveNext()
            }

            try { $rst.Close() } catch {}
        }

        $allowedGroupMap = @{}

        foreach ($rawCode in @($AllowedGroupCodes)) {
            $code = 0
            if (
                [int]::TryParse([string]$rawCode, [ref]$code) -and
                $code -gt 0 -and
                $groupByCode.ContainsKey($code)
            ) {
                $allowedGroupMap[$code] = $true
            }
        }

        # Expand every selected Item Group recursively.
        $changed = $true
        while ($changed) {
            $changed = $false

            foreach ($group in $groups) {
                $code = [int]$group.code
                $parentCode = [int]$group.parentCode

                if (
                    -not $allowedGroupMap.ContainsKey($code) -and
                    $allowedGroupMap.ContainsKey($parentCode)
                ) {
                    $allowedGroupMap[$code] = $true
                    $changed = $true
                }
            }
        }

        $allowedItemCodeMap = @{}

        foreach ($item in $items) {
            if ($allowedGroupMap.ContainsKey([int]$item.parentCode)) {
                $allowedItemCodeMap[[int]$item.code] = $true
            }
        }

        return @{
            success            = $true
            groupByCode        = $groupByCode
            itemByCode         = $itemByCode
            itemByName         = $itemByName
            allowedGroupMap    = $allowedGroupMap
            allowedItemCodeMap = $allowedItemCodeMap
        }
    }
    catch {
        return @{ success = $false; error = $_.Exception.Message }
    }
    finally {
        Disconnect-BUSY $fi
    }
}

function Test-ItemsAllowedByGroupCodes {
    param(
        $Items,
        [int[]]$AllowedGroupCodes,
        [bool]$AllowAllItems = $false,
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    if ($AllowAllItems) {
        return @{ success = $true; allowed = $true; deniedItems = @() }
    }

    $submittedItems = @($Items)
    if ($submittedItems.Count -eq 0) {
        return @{ success = $true; allowed = $true; deniedItems = @() }
    }

    if (@($AllowedGroupCodes).Count -eq 0) {
        $denied = @(
            $submittedItems |
            ForEach-Object {
                $name = ([string]$_.itemName).Trim()
                if ([string]::IsNullOrWhiteSpace($name)) { $name = ([string]$_.name).Trim() }
                if ([string]::IsNullOrWhiteSpace($name)) { $name = "Unknown Item" }
                $name
            }
        )

        return @{ success = $true; allowed = $false; deniedItems = @($denied) }
    }

    $snapshot = Get-ItemPermissionSnapshot `
        -AllowedGroupCodes @($AllowedGroupCodes) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $snapshot.success) {
        return @{
            success     = $false
            allowed     = $false
            error       = $snapshot.error
            deniedItems = @()
        }
    }

    $deniedItems = @()

    foreach ($item in $submittedItems) {
        if ($null -eq $item) { continue }

        $itemCode = 0

        foreach ($propName in @("itemCode", "code", "masterCode")) {
            try {
                $raw = $item.PSObject.Properties[$propName]
                if ($null -ne $raw -and $null -ne $raw.Value) {
                    $candidate = 0
                    if (
                        [int]::TryParse([string]$raw.Value, [ref]$candidate) -and
                        $candidate -gt 0
                    ) {
                        $itemCode = $candidate
                        break
                    }
                }
            }
            catch {}
        }

        $itemName = ([string]$item.itemName).Trim()
        if ([string]::IsNullOrWhiteSpace($itemName)) {
            $itemName = ([string]$item.name).Trim()
        }

        $resolved = $null

        if ($itemCode -gt 0 -and $snapshot.itemByCode.ContainsKey($itemCode)) {
            $resolved = $snapshot.itemByCode[$itemCode]
        }
        elseif (-not [string]::IsNullOrWhiteSpace($itemName)) {
            $nameKey = $itemName.ToLowerInvariant()
            if ($snapshot.itemByName.ContainsKey($nameKey)) {
                $resolved = $snapshot.itemByName[$nameKey]
                $itemCode = [int]$resolved.code
            }
        }

        if (
            $null -eq $resolved -or
            -not $snapshot.allowedItemCodeMap.ContainsKey([int]$resolved.code)
        ) {
            if ([string]::IsNullOrWhiteSpace($itemName) -and $itemCode -gt 0) {
                $itemName = "Item #$itemCode"
            }
            if ([string]::IsNullOrWhiteSpace($itemName)) {
                $itemName = "Unknown Item"
            }

            if ($deniedItems -notcontains $itemName) {
                $deniedItems += $itemName
            }
        }
    }

    return @{
        success     = $true
        allowed     = ($deniedItems.Count -eq 0)
        deniedItems = @($deniedItems)
    }
}

function Test-VoucherItemGroupAccess {
    param(
        $AuthResult,
        $Data,
        [string]$InstanceId,
        [string]$CompanyCode,
        [bool]$RequireAuth = $true
    )

    if (-not $RequireAuth -or $null -eq $Data -or $null -eq $Data.vchType) {
        return @{ success = $true; allowed = $true; deniedItems = @() }
    }

    $vchType = [int]$Data.vchType

    if (-not (Test-IsItemGroupAccessVoucherType -VchType $vchType)) {
        return @{ success = $true; allowed = $true; deniedItems = @() }
    }

    $access = Get-ItemGroupAccessForAuthUser `
        -AuthResult $AuthResult `
        -VchType $vchType `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode `
        -RequireAuth $RequireAuth

    return Test-ItemsAllowedByGroupCodes `
        -Items @($Data.items) `
        -AllowedGroupCodes @($access.groupCodes) `
        -AllowAllItems ([bool]$access.allItems) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode
}


function Filter-VoucherItemSearchResultByAccess {
    param(
        $SearchResult,
        [int[]]$AllowedGroupCodes,
        [bool]$AllowAllItems = $false,
        [string]$InstanceId = "",
        [string]$CompanyCode = ""
    )

    if ($null -eq $SearchResult) {
        return @{ success = $true; total = 0; data = @() }
    }

    if ($AllowAllItems) {
        return $SearchResult
    }

    if (@($AllowedGroupCodes).Count -eq 0) {
        return @{ success = $true; total = 0; data = @() }
    }

    if ($SearchResult.success -eq $false) {
        return $SearchResult
    }

    $snapshot = Get-ItemPermissionSnapshot `
        -AllowedGroupCodes @($AllowedGroupCodes) `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $snapshot.success) {
        return @{
            success = $false
            error   = $snapshot.error
            total   = 0
            data    = @()
        }
    }

    $sourceData = @()
    try {
        if ($null -ne $SearchResult.data) {
            $sourceData = @($SearchResult.data)
        }
    }
    catch {}

    $filtered = @()

    foreach ($item in $sourceData) {
        $code = 0
        try {
            $raw = $item.code
            if ($null -ne $raw) {
                [void][int]::TryParse([string]$raw, [ref]$code)
            }
        }
        catch {}

        if ($code -gt 0 -and $snapshot.allowedItemCodeMap.ContainsKey($code)) {
            $filtered += $item
        }
    }

    return @{
        success = $true
        total   = $filtered.Count
        data    = @($filtered)
    }
}


# ===============================================================
# BUSYCLOUD APPROVED-VOUCHER MODIFY GUARD
# ===============================================================
# Approved vouchers are more restrictive than normal vouchers:
#   normal user -> normal Modify permission AND approval permission
#   superadmin -> allowed
# Non-approved vouchers continue through the existing permission checks.
function Test-ApprovedVoucherModifyAccess {
    param(
        $AuthResult,
        $Data,
        [string]$InstanceId = "",
        [string]$CompanyCode = "",
        [bool]$RequireAuth = $true
    )

    $vchType = 0
    try { $vchType = [int]$Data.vchType } catch {}
    $vchNo = ([string]$Data.vchNo).Trim()
    $vchDate = ([string]$Data.date).Trim()
    $vchSeries = ([string]$Data.vchSeries).Trim()

    if ($vchType -le 0 -or [string]::IsNullOrWhiteSpace($vchNo)) {
        return @{ success=$true; allowed=$true; preserveApprovedState=$false; preserveApprovalStatus=$null }
    }

    $state = Get-VoucherApprovalStateByIdentity `
        -VchType $vchType `
        -VchNo $vchNo `
        -VchDate $vchDate `
        -VchSeries $vchSeries `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $state.success) {
        return @{ success=$false; allowed=$false; error=$state.error }
    }

    if (-not $state.found) {
        return @{ success=$true; allowed=$true; preserveApprovedState=$false; preserveApprovalStatus=$null; state=$state }
    }

    # Every existing voucher keeps its current BUSY approval state after a
    # modification. This prevents SaveVchFromXML from auto-approving a pending
    # voucher or turning an Approval-Not-Required voucher into another state.
    if ([int]$state.approvalStatus -ne 1) {
        return @{
            success=$true
            allowed=$true
            preserveApprovedState=$false
            preserveApprovalStatus=[int]$state.approvalStatus
            state=$state
        }
    }

    # Trusted bridge-secret/internal calls keep existing behavior, but preserve
    # the Approved status after the save.
    if (-not $RequireAuth) {
        return @{ success=$true; allowed=$true; preserveApprovedState=$true; preserveApprovalStatus=1; state=$state }
    }

    if ($null -eq $AuthResult -or $null -eq $AuthResult.user) {
        return @{ success=$true; allowed=$false; preserveApprovedState=$true; error="Authenticated user is required to modify an approved voucher." }
    }

    $isAdmin = Test-IsPermissionAdminUser -User $AuthResult.user
    if ($isAdmin) {
        return @{ success=$true; allowed=$true; preserveApprovedState=$true; preserveApprovalStatus=1; state=$state; isAdmin=$true }
    }

    $userName = ([string]$AuthResult.user.name).Trim()
    $modify = Test-VoucherModifyPermissionForUser `
        -UserName $userName `
        -VchType $vchType `
        -IsAdmin:$false `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $modify.success) { return @{ success=$false; allowed=$false; error=$modify.error } }

    $approver = Test-VoucherApprover `
        -UserName $userName `
        -VchType $vchType `
        -IsAdmin:$false `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    if (-not $approver.success) { return @{ success=$false; allowed=$false; error=$approver.error } }

    $allowed = ([bool]$modify.allowed -and [bool]$approver.allowed)
    return @{
        success = $true
        allowed = $allowed
        preserveApprovedState = $true
        preserveApprovalStatus = 1
        hasModifyPermission = [bool]$modify.allowed
        hasApprovalPermission = [bool]$approver.allowed
        state = $state
        error = if ($allowed) { "" } else { "Approved vouchers require both normal Modify permission and approval permission for this voucher type." }
    }
}


# C39: scoped in-memory authorization, set only inside the authenticated
# Receipt Modify conversion request and always cleared in finally.
$script:BCPdcC39AutoReceiptCode = 0
$script:BCPdcC39AutoSaleCode = 0

function Test-BCPdcC39ReceiptModifyAccess {
 param($AuthResult,[bool]$RequireAuth,[string]$InstanceId,[string]$CompanyCode,
       [string]$ReceiptNo,[string]$Series,[string]$VoucherDate)
 if(-not $RequireAuth -or $null -eq $AuthResult -or $null -eq $AuthResult.user -or
    [string]::IsNullOrWhiteSpace([string]$AuthResult.user.name)) {
   return @{success=$true;allowed=$false;status='C39_LOGIN_REQUIRED';httpStatus=403}
 }
 $user=([string]$AuthResult.user.name).Trim()
 $admin=Test-IsPermissionAdminUser -User $AuthResult.user
 $edit=Test-VoucherModifyPermissionForUser -UserName $user -VchType 14 `
    -IsAdmin:$admin -InstanceId $InstanceId -CompanyCode $CompanyCode
 if(-not $edit.success){return @{success=$false;allowed=$false;status='C39_RECEIPT_PERMISSION_LOOKUP_FAILED';httpStatus=503}}
 if(-not $edit.allowed){return @{success=$true;allowed=$false;status='C39_RECEIPT_MODIFY_PERMISSION_REQUIRED';httpStatus=403}}
 $lock=Get-WebApprovalVoucherEditLock -VchType 14 -VchNo $ReceiptNo `
    -UserName $user -InstanceId $InstanceId -CompanyCode $CompanyCode
 if(-not $lock.success){return @{success=$false;allowed=$false;status='C39_EDIT_LOCK_LOOKUP_FAILED';httpStatus=503}}
 if($lock.locked){return @{success=$true;allowed=$false;status='C39_EXISTING_WEB_APPROVAL_EDIT_LOCK';httpStatus=409}}
 # Match the existing normal Receipt Modify rule for approved vouchers.
 # This introduces NO conversion-specific approval or user role.
 $identity=[pscustomobject]@{vchType=14;vchNo=$ReceiptNo;date=$VoucherDate;vchSeries=$Series}
 $approved=Test-ApprovedVoucherModifyAccess -AuthResult $AuthResult -Data $identity `
    -InstanceId $InstanceId -CompanyCode $CompanyCode -RequireAuth $true
 if(-not $approved.success){return @{success=$false;allowed=$false;status='C39_APPROVED_EDIT_CHECK_FAILED';httpStatus=503}}
 if(-not $approved.allowed){return @{success=$true;allowed=$false;status='C39_EXISTING_APPROVED_VOUCHER_EDIT_RESTRICTION';httpStatus=403}}
 return @{success=$true;allowed=$true;actor=$user}
}

function Start-BUSYServer {
    param(
        [int]$Port = 8081
    )

    $listener = New-Object System.Net.HttpListener
    try {
        if ($script:BusyBridgeServiceMode -eq 'Offline') {
            $listener.Prefixes.Add("http://localhost:$Port/")
            $listener.Prefixes.Add("http://127.0.0.1:$Port/")
        } else {
            $listener.Prefixes.Add("http://*:$Port/")
            Write-Host "  Added wildcard binding: http://*:$Port" -ForegroundColor Green
        }
    } catch {
        Write-Host "  Could not add wildcard - run as Administrator" -ForegroundColor Yellow
        $listener = New-Object System.Net.HttpListener
        $listener.Prefixes.Add("http://localhost:$Port/")
        $listener.Prefixes.Add("http://127.0.0.1:$Port/")
    }

    try {
        $listener.Start()
        Write-Host "  Server started successfully!" -ForegroundColor Green
    } catch {
        Write-Host "  ERROR: $($_.Exception.Message)" -ForegroundColor Red
        return
    }

    $config = Get-Config
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "  BUSY 21 Enterprise API Bridge v4.5"   -ForegroundColor Green
    Write-Host "  Targeted Login + Audit Trail Engine"   -ForegroundColor Green
    Write-Host "  Server ID : $(Get-ServerId)"           -ForegroundColor Yellow
    Write-Host "  Port      : $Port"                     -ForegroundColor Yellow
    Write-Host "  Press Ctrl+C to stop."                 -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Cyan

    while ($listener.IsListening) {
        $context  = $listener.GetContext()
        $request  = $context.Request
        $response = $context.Response

        $response.Headers.Add("Content-Type",                 "application/json")
        $response.Headers.Add("Access-Control-Allow-Origin",  "*")
        $response.Headers.Add("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        $response.Headers.Add("Access-Control-Allow-Headers", "Content-Type, Authorization, X-Bridge-Secret, X-Instance-ID, X-Company-Code, Idempotency-Key, X-BC-PDC-Request-Key, X-BC-PDC-Create-Confirmation")

        if ($request.HttpMethod -eq "OPTIONS") {
            $response.StatusCode = 200
            $response.OutputStream.Close()
            continue
        }

        $path   = $request.Url.LocalPath
        $method = $request.HttpMethod
        if ($script:BusyBridgeServiceMode -eq 'Offline' -and -not (Test-C258OfflineRoute $method $path)) {
            Send-Response $response @{success=$false;error='This listener serves authenticated offline operations only.'} 404
            continue
        }
        # BUSYWEB_REPORT_GUARD_8085_V1
        if ($script:BusyBridgeServiceMode -eq 'Reports') {
            $isReportRead = ($method -eq 'GET' -and (
                $path -eq '/health' -or $path -eq '/auth/me' -or
                $path -match '^/busy/(?:reports|dashboard)(?:/|$)'
            ))
            if (-not $isReportRead) {
                Send-Response $response @{success=$false;error='This listener serves read-only reports only.'} 404
                continue
            }
        }
        Write-Host "[$method] $path" -ForegroundColor Yellow
        # Per-request server wall-clock timer; reset for every request.
        $script:LedgerHttpTiming = $null
        if ($method -eq 'GET' -and $path -match '^/busy/reports/account-ledger(?:/(?:group|all|warm-openings))?$') {
            $script:LedgerHttpTiming = [pscustomobject]@{
                Path = $path
                Watch = [System.Diagnostics.Stopwatch]::StartNew()
                SerializerMs = [long]0
                SendMs = [long]0
                ResponseBytes = [int]0
                HttpStatus = [int]200
            }
        }

        $c258Foreground=$null
        $c258Backup=$null
        $script:C258Native=$null
        $script:C258RequestActive=$true
        $script:C258ReadDeferred=$false
        $c258Dispatch=$false
        $c259SyncInvoked=$false
        $c259SyncPreview=$false
        try {
            $result = $null
            $authResult = $null
            $c258IsBackup=($path -match '^/busy/offline-backups(?:/|$)')
            if ($script:BusyBridgeServiceMode -eq 'Main' -and $path -notin @('/health','/auth/me') -and -not $c258IsBackup) {
                $c258Foreground=Enter-C258Mutex 'Foreground' 30000
                $c258MainDirect=(Test-C258DirectRead $method $path) -or ($method -eq 'GET' -and $path -eq '/busy/vouchers/items')
                if($null -ne $c258Foreground -and -not $c258MainDirect){$script:C258Native=Enter-C258Mutex 'Native' 30000}
                if($null -eq $c258Foreground -or (-not $c258MainDirect -and $null -eq $script:C258Native)){
                    Send-Response $response @{success=$false;error='BUSY native operation in progress; this LIVE request was not dispatched.';nativeSaveAttempted=$false;dispatchStarted=$false} 503
                    continue
                }
                Update-C258CacheGeneration
                $c258Dispatch=$true
            }

            # ════════════════════════════════════════════════
            #  PUBLIC ENDPOINTS (no auth required)
            # ════════════════════════════════════════════════

            if ($path -eq "/health" -and $method -eq "GET") {
                $result = @{ success = $true; status = "BUSY Bridge is running"; version = "4.5"; serverId = Get-ServerId; serviceMode=$script:BusyBridgeServiceMode; port=$Port; offlineProtocol="C258_OFFLINE_V1"; stabilizationVersion="C259"; catalogProtocol="C260_SHARED_V1" }
                Send-Response $response $result
                Write-Host "  [OK] $path" -ForegroundColor Green
                continue
            }

            # ── LEGACY TARGETED LOGIN (company required) ──
            if ($path -eq "/auth/login" -and $method -eq "POST") {
                $body = Read-RequestBody $request | ConvertFrom-Json

                if (-not $body.company -or -not $body.username -or -not $body.password) {
                    Send-Response $response @{success=$false; error="company, username, and password required"} 400
                    continue
                }

                $loginResult = Invoke-BusyLogin -CompanyIdentifier $body.company -Username $body.username -Password $body.password

                if ($loginResult.success) {
                    Send-Response $response @{ success=$true; token=$loginResult.token; user=$loginResult.user }
                    Write-Host "  [LOGIN SUCCESS] $($body.username) connected to $($body.company)" -ForegroundColor Green
                } else {
                    Send-Response $response @{ success=$false; error=$loginResult.error } 401
                    Write-Host "  [LOGIN FAIL] $($body.username) - $($loginResult.error)" -ForegroundColor Red
                }
                continue
            }

            # ── SCAN LOGIN (auto-detect company from credentials) ──
            if ($path -eq "/auth/scan-login" -and $method -eq "POST") {
                $body = Read-RequestBody $request | ConvertFrom-Json

                if (-not $body.username) {
                    Send-Response $response @{ success=$false; error="username is required" } 400
                    continue
                }

                $scanResult = Invoke-ScanLogin `
                    -Username      $body.username `
                    -Password      ([string]$body.password)

                if ($scanResult.success) {
                    Send-Response $response @{ success=$true; token=$scanResult.token; user=$scanResult.user }
                    Write-Host "  [SCAN LOGIN SUCCESS] $($body.username)" -ForegroundColor Green
                } else {
                    $status = if ($scanResult.error -eq "AMBIGUOUS_CREDENTIALS") { 409 } else { 401 }
                    Send-Response $response @{ success=$false; error=$scanResult.error; detail=$scanResult.detail } $status
                    Write-Host "  [SCAN LOGIN FAIL] $($body.username) - $($scanResult.error)" -ForegroundColor Red
                }
                continue
            }

            if ($path -eq "/auth/me" -and $method -eq "GET") {
                if ($script:BusyBridgeServiceMode -eq 'Offline') {
                    $sessionInstance=$request.Headers['X-Instance-ID']
                    $sessionCompany=$request.Headers['X-Company-Code']
                    if(-not $sessionInstance -or -not $sessionCompany){
                        Send-Response $response @{success=$false;error='Offline session scope required.'} 400
                        continue
                    }
                    $authResult=Invoke-AuthCheck -Request $request -InstanceId $sessionInstance -CompanyCode $sessionCompany
                } else {
                    $authResult = Invoke-AuthCheck -Request $request
                }
                if (-not $authResult.allowed) {
                    Send-Response $response @{success=$false; error=$authResult.reason} 401
                    Write-Host "  [AUTH FAIL] $($authResult.reason)" -ForegroundColor Red
                    continue
                }
                $user = $authResult.user

                $instArray = @()
                if ($null -ne $user.instances) { $instArray = @($user.instances) }

                $result = @{
                    success  = $true;
                    user     = @{ uid = $user.uid; name = $user.name; role = $user.role; permissions = $user.permissions };
                    instances = $instArray;
                    serverId = Get-ServerId
                }
                Send-Response $response $result
                Write-Host "  [OK] /auth/me ($($user.name))" -ForegroundColor Green
                continue
            }

            # ════════════════════════════════════════════════
            #  INTERNAL WEB PUSH WORKER ENDPOINTS
            #
            #  - localhost only
            #  - protected by X-BusyCloud-Push-Worker secret
            #  - intentionally handled before normal user authentication
            # ════════════════════════════════════════════════

            if ($path -eq "/busy/push-worker/jobs" -and $method -eq "GET") {
                if (-not (Test-WebPushWorkerAuthorized -Request $request)) {
                    Send-Response $response @{success=$false; error="Push worker authorization failed."} 403
                    continue
                }

                $limitRaw = Get-QueryStringValue $request.QueryString "limit" "50"
                $limit = 50
                try { $limit = [int]$limitRaw } catch {}

                $result = Get-WebPushPendingJobsAllCompanies -Limit $limit

                if ($result.success -eq $false) {
                    $response.StatusCode = 500
                }

                Send-Response $response $result
                continue
            }

            if ($path -eq "/busy/push-worker/result" -and $method -eq "POST") {
                if (-not (Test-WebPushWorkerAuthorized -Request $request)) {
                    Send-Response $response @{success=$false; error="Push worker authorization failed."} 403
                    continue
                }

                try {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Complete-WebPushDelivery `
                        -InstanceId ([string]$data.instanceId) `
                        -CompanyCode ([string]$data.companyCode) `
                        -DeliveryId ([string]$data.deliveryId) `
                        -SubscriptionId ([string]$data.subscriptionId) `
                        -Succeeded ([bool]$data.succeeded) `
                        -Gone ([bool]$data.gone) `
                        -HttpStatus ([int]$data.httpStatus) `
                        -ErrorMessage ([string]$data.error)

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            500
                        }
                    }
                }
                catch {
                    $result = @{ success=$false; error=$_.Exception.Message }
                    $response.StatusCode = 400
                }

                Send-Response $response $result
                continue
            }

            # ════════════════════════════════════════════════
            #  PROTECTED ENDPOINTS (Auth & Headers required)
            # ════════════════════════════════════════════════

            $instanceId   = $request.Headers["X-Instance-ID"]
            $companyCode  = $request.Headers["X-Company-Code"]
            $bridgeSecret = $request.Headers["X-Bridge-Secret"]
            $cfg          = Get-Config
            $requireAuth  = $true

            # Reports listener must never accept the internal bridge-secret bypass.
            if ($script:BusyBridgeServiceMode -in @('Reports','Offline') -and (-not $instanceId -or -not $companyCode)) {
                Send-Response $response @{success=$false;error='Authenticated report company scope is required.'} 400
                continue
            }
            if ($script:BusyBridgeServiceMode -ne 'Offline' -and $bridgeSecret -eq $cfg.BRIDGE_SECRET -and -not $instanceId) {
                $requireAuth = $false
                $instanceId  = $cfg.INSTANCE_ID
                $companyCode = $cfg.COMP_CODE
            }

            if ($requireAuth) {
                if (-not $instanceId -or -not $companyCode) {
                    Send-Response $response @{success=$false; error="X-Instance-ID and X-Company-Code headers are required"} 400
                    continue
                }
                $authResult = Invoke-AuthCheck -Request $request -InstanceId $instanceId -CompanyCode $companyCode
                if (-not $authResult.allowed) {
                    Send-Response $response @{success=$false; error=$authResult.reason} 403
                    Write-Host "  [DENIED] $($authResult.reason)" -ForegroundColor Red
                    continue
                }
            }

            if ($script:BusyBridgeServiceMode -eq 'Offline' -and -not $c258IsBackup) {
                if (-not (Test-C258DirectRead $method $path) -and -not (Enter-C258OfflineNative)) {
                    Send-Response $response (New-C258DeferredResponse) 503
                    continue
                }
                Update-C258CacheGeneration
                $c258Dispatch=$true
            }
            # E19B: authenticated backup storage, never native financial posting.
            if ($path -match '^/busy/offline-backups(?:/|$)') {
                if (($script:BusyBridgeServiceMode -notin @('Main','Offline') -or $Port -notin @(8081,8086)) -or
                    -not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)) {
                    Send-Response $response @{success=$false;error='Authenticated backup API required.'} 403
                    continue
                }
                $c258Backup=Enter-C258Mutex 'Backup' 0
                if($null -eq $c258Backup){
                    Send-Response $response @{success=$false;error='Another backup is in progress; try again later.'} 503
                    continue
                }
                $backupUser = ([string]$authResult.user.name).Trim()
                try {
                    if ($path -eq '/busy/offline-backups' -and $method -eq 'POST') {
                        $upload = Read-BWBBackupRequestBody $request | ConvertFrom-Json -ErrorAction Stop
                        $result = Save-BWBBackup -RawBackup ([string]$upload.backupJson) `
                            -ReceivedSHA256 ([string]$upload.sha256) -InstanceId $instanceId `
                            -CompanyCode $companyCode -UserName $backupUser
                        Send-Response $response $result 200
                    } elseif ($path -eq '/busy/offline-backups' -and $method -eq 'GET') {
                        $entries = @(Get-BWBBackupIndex $instanceId $companyCode $backupUser)
                        Send-Response $response @{success=$true;snapshots=$entries} 200
                    } elseif ($method -eq 'GET' -and $path -cmatch '^/busy/offline-backups/([a-f0-9]{32})$') {
                        $snapshotId = $Matches[1]
                        $result = Read-BWBBackup $snapshotId $instanceId $companyCode $backupUser
                        Send-Response $response $result 200
                    } else {
                        Send-Response $response @{success=$false;error='Invalid backup route.'} 404
                    }
                } catch {
                    Write-Host ('[E19B BACKUP] Refused: ' + $_.Exception.Message) -ForegroundColor Yellow
                    Send-Response $response @{success=$false;error='Backup read/write refused. See backup API log; no BUSY voucher was posted.'} 422
                }
                continue
            }

            # BUSYWEB_WHATSAPP_PORTLESS_V1: only Main, authenticated BUSY Super Admin.
            if ($path -match '^/busy/whatsapp(?:/|$)') {
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or $Port -ne 8081) {
                    Send-Response $response @{success=$false;error='WhatsApp actions are Main API only.'} 404
                    continue
                }
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{success=$false;error='WhatsApp sending requires a BUSY Super Admin.'} 403
                    continue
                }
                try {
                    if ($path -eq '/busy/whatsapp/status' -and $method -eq 'GET') {
                        $wa=Get-BusyWhatsAppConnectionStatus
                    } elseif ($path -eq '/busy/whatsapp/job' -and $method -eq 'GET') {
                        $wa=Get-BusyWhatsAppStoredStatus -JobId ([string]$request.QueryString['jobId']) -InstanceId $instanceId -CompanyCode $companyCode -UserName ([string]$authResult.user.name)
                    } elseif ($path -eq '/busy/whatsapp/recipient' -and $method -eq 'POST') {
                        $b=Read-BusyWhatsAppBoundedBody -Request $request -MaxBytes 8192 | ConvertFrom-Json -ErrorAction Stop
                        $wa=Get-BusyWhatsAppRecipient -Body $b -InstanceId $instanceId -CompanyCode $companyCode
                    } elseif ($path -eq '/busy/whatsapp/send' -and $method -eq 'POST') {
                        $b=Read-BusyWhatsAppBoundedBody -Request $request -MaxBytes 12000000 | ConvertFrom-Json -ErrorAction Stop
                        $wa=Add-BusyWhatsAppInvoiceJob -Body $b -InstanceId $instanceId -CompanyCode $companyCode -UserName ([string]$authResult.user.name)
                    } else {
                        $wa=@{success=$false;error='WhatsApp endpoint not found';httpStatus=404}
                    }
                    Send-Response $response $wa $(if($wa.httpStatus){[int]$wa.httpStatus}else{200})
                } catch {
                    Write-Warning ('[WA] Request rejected: '+$_.Exception.Message)
                    Send-Response $response @{success=$false;error=$_.Exception.Message} 400
                }
                continue
            }

            # BUSYWEB_DASHBOARD_PERMISSIONS_V1_START
            # Per-user/per-company dashboard access. All writes remain on Main 8081.
            if ($path -eq '/busy/dashboard-permissions/my' -and $method -eq 'GET') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    Send-Response $response @{success=$false;error='Authenticated user required.'} 403
                    continue
                }
                try {
                    $grants = Get-BusyDashboardGrants -InstanceId $instanceId -CompanyCode $companyCode -User $authResult.user
                    $result = @{success=$true;data=@{grants=$grants}}
                } catch {
                    Send-Response $response @{success=$false;error='Dashboard permissions unavailable; access denied.'} 503
                    continue
                }

            } elseif ($path -eq '/busy/dashboard-permissions/users' -and $method -eq 'GET') {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{success=$false;error='Super User permission required.'} 403
                    continue
                }
                $result = Get-CompanyUsers -InstanceId $instanceId -CompanyCode $companyCode

            } elseif ($path -eq '/busy/dashboard-permissions/user' -and $method -eq 'GET') {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{success=$false;error='Super User permission required.'} 403
                    continue
                }
                $targetName = (Get-QueryStringValue $request.QueryString 'name' '').Trim()
                try {
                    $record = Read-BusyDashboardGrantRecord -InstanceId $instanceId -CompanyCode $companyCode -UserName $targetName
                    $grants = New-BusyDashboardGrants
                    if ($null -ne $record) {
                        foreach ($key in $script:BusyDashboardPermissionKeys) {
                            $raw = Get-BusyDashboardValue $record.grants $key $false
                            $grants[$key] = ($raw -is [bool] -and $raw -eq $true)
                        }
                    }
                    $recordVersion = if ($null -eq $record) { '' } else { [string]$record.version }
                    $result = @{success=$true;data=@{name=$targetName;grants=$grants;version=$recordVersion}}
                } catch {
                    Send-Response $response @{success=$false;error='Could not read company dashboard permissions.'} 400
                    continue
                }

            } elseif ($path -eq '/busy/dashboard-permissions/user' -and $method -eq 'POST') {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{success=$false;error='Super User permission required.'} 403
                    continue
                }
                if ($request.ContentLength64 -gt 16384) {
                    Send-Response $response @{success=$false;error='Permission update too large.'} 413
                    continue
                }
                try {
                    $body = Read-RequestBody $request | ConvertFrom-Json
                    $targetName = ([string]$body.name).Trim()
                    $knownResult = Get-CompanyUsers -InstanceId $instanceId -CompanyCode $companyCode
                    if (-not $knownResult.success) { throw 'Could not verify company user directory.' }
                    $verifiedName = @($knownResult.data | Where-Object { ([string]$_).Equals($targetName,[StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1)
                    if ($verifiedName.Count -ne 1) {
                        Send-Response $response @{success=$false;error='Target user not found in this BUSY company.'} 400
                        continue
                    }
                    $result = Set-BusyDashboardGrants -InstanceId $instanceId -CompanyCode $companyCode `
                        -UserName ([string]$verifiedName[0]) -Submitted $body.grants `
                        -ExpectedVersion ([string]$body.version) -UpdatedBy ([string]$authResult.user.name)
                    if (-not $result.success) {
                        Send-Response $response $result ([int]$result.httpStatus)
                        continue
                    }
                } catch {
                    Write-Warning ('[DASH-PERMS] Save failed: ' + $_.Exception.Message)
                    Send-Response $response @{success=$false;error='Dashboard permissions could not be saved.'} 500
                    continue
                }

            # --- EXECUTIVE DASHBOARD (per-section, filtered BEFORE response serialization) ---
            } elseif (($path -eq '/busy/dashboard/core' -or $path -eq '/busy/dashboard/exposure') -and $method -eq 'GET') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    Send-Response $response @{success=$false;error='Authenticated Dashboard access required.'} 403
                    continue
                }
                try {
                    $grants = Get-BusyDashboardGrants -InstanceId $instanceId -CompanyCode $companyCode -User $authResult.user
                } catch {
                    Send-Response $response @{success=$false;error='Dashboard grants unavailable; access denied.'} 503
                    continue
                }
                $section = if ($path -eq '/busy/dashboard/core') { 'core' } else { 'exposure' }
                $requestedKeys = if ($section -eq 'core') {
                    @('netSales','netPurchases','receipts','payments','performance','distribution')
                } else { @('inventoryLandscape','workingCapital') }
                if (-not (Test-BusyDashboardAny -Grants $grants -Keys $requestedKeys)) {
                    Send-Response $response @{success=$false;error='Not permitted to access this dashboard section.'} 403
                    continue
                }
                $asOf = Get-QueryStringValue $request.QueryString 'asOf' ''
                $refresh = Get-QueryStringValue $request.QueryString 'refresh' 'false'
                $jobResponse = Get-ExecutiveDashboardAsync -InstanceId $instanceId -CompanyCode $companyCode `
                    -AsOf $asOf -Section $section -ForceRefresh ($refresh -eq 'true')
                $response.StatusCode = [int]$jobResponse.httpStatus
                $result = if ($jobResponse.httpStatus -eq 200) {
                    if (Test-BusyDashboardAdmin $authResult.user) { $jobResponse.data }
                    else { Protect-BusyDashboardResult -Section $section -Payload $jobResponse.data -Grants $grants }
                } elseif ($jobResponse.httpStatus -eq 202) { $jobResponse.data }
                else { @{success=$false;error=$jobResponse.error} }

            } elseif ($path -eq '/busy/dashboard/insights' -and $method -eq 'GET') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    Send-Response $response @{success=$false;error='Authenticated Dashboard access required.'} 403
                    continue
                }
                try {
                    $grants = Get-BusyDashboardGrants -InstanceId $instanceId -CompanyCode $companyCode -User $authResult.user
                } catch {
                    Send-Response $response @{success=$false;error='Dashboard grants unavailable; access denied.'} 503
                    continue
                }
                if (-not (Test-BusyDashboardAny -Grants $grants -Keys @('customerIntelligence','productIntelligence'))) {
                    Send-Response $response @{success=$false;error='Not permitted to access sales insights.'} 403
                    continue
                }
                $insightPeriod = Get-QueryStringValue $request.QueryString 'period' 'mtd'
                if ($insightPeriod -notin @('today','mtd')) {
                    Send-Response $response @{success=$false;error='period must be today or mtd.'} 400
                    continue
                }
                $insightAsOf = Get-QueryStringValue $request.QueryString 'asOf' ''
                $insightRefresh = Get-QueryStringValue $request.QueryString 'refresh' 'false'
                $jobResponse = Get-ExecutiveDashboardAsync -InstanceId $instanceId -CompanyCode $companyCode `
                    -AsOf $insightAsOf -Section ('insights_'+$insightPeriod) -ForceRefresh ($insightRefresh -eq 'true')
                $response.StatusCode = [int]$jobResponse.httpStatus
                $result = if ($jobResponse.httpStatus -eq 200) {
                    if (Test-BusyDashboardAdmin $authResult.user) { $jobResponse.data }
                    else { Protect-BusyDashboardResult -Section 'insights' -Payload $jobResponse.data -Grants $grants }
                } elseif ($jobResponse.httpStatus -eq 202) { $jobResponse.data }
                else { @{success=$false;error=$jobResponse.error} }
            # BUSYWEB_DASHBOARD_PERMISSIONS_V1_END
            } elseif ($path -eq "/busy/sales-commission/config" -and $method -eq "GET") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result = @{ success=$false; error='Super User permission is required.' }; $response.StatusCode=403
                } else {
                    $result = Get-BCCommissionConfiguration -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            # BUSYCLOUD_PARTIAL_COMMISSION_V1_3: explicit, admin-only fiscal schema upgrade.
            } elseif ($path -eq "/busy/sales-commission/settlement-schema" -and $method -in @("GET","POST")) {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    if($method -eq 'GET'){
                        $result=Get-BCCommissionSettlementSchemaStatus -InstanceId $instanceId -CompanyCode $companyCode
                    }else{
                        $result=Initialize-BCCommissionSettlementSchema -InstanceId $instanceId -CompanyCode $companyCode
                    }
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/initialize" -and $method -eq "POST") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $result=Initialize-BCCommissionTables -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/config" -and $method -eq "POST") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $data=Read-RequestBody $request | ConvertFrom-Json
                    $result=Save-BCCommissionConfiguration -Data $data -Actor ([string]$authResult.user.name) -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/preview" -and $method -eq "POST") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $data=Read-RequestBody $request | ConvertFrom-Json
                    $result=Get-BCCommissionPreview -Data $data -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/entries" -and $method -eq "GET") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $result=Get-BCCommissionEntries -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/admin-ledger" -and $method -eq "GET") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $result=Get-BCCommissionAdminLedger -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/admin-history" -and $method -eq "GET") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $saleCode=0
                    [void][int]::TryParse((Get-QueryStringValue $request.QueryString 'saleVchCode' ''),[ref]$saleCode)
                    $entryId=Get-QueryStringValue $request.QueryString 'entryId' ''
                    $result=Get-BCCommissionAdminHistory -SaleVchCode $saleCode -EntryId $entryId -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/sales-commission/admin-action" -and $method -eq "POST") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $data=Read-RequestBody $request | ConvertFrom-Json
                    $result=Invoke-BCCommissionAdminAction -Data $data -Actor ([string]$authResult.user.name) -InstanceId $instanceId -CompanyCode $companyCode
                    if(-not $result.success){$response.StatusCode=409}
                }
            } elseif ($path -eq "/busy/sales-commission/reconcile" -and $method -eq "POST") {
                if (-not $requireAuth -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result=@{success=$false;error='Super User permission is required.'};$response.StatusCode=403
                } else {
                    $data=Read-RequestBody $request | ConvertFrom-Json
                    $vchCode=0;[void][int]::TryParse([string]$data.saleVchCode,[ref]$vchCode)
                    $result=Sync-BCCommissionSale -SaleVchCode $vchCode -InstanceId $instanceId -CompanyCode $companyCode -Actor ([string]$authResult.user.name)
                    if(-not $result.success){$response.StatusCode=400}
                }
            } elseif ($path -eq "/busy/company" -and $method -eq "GET") {
                $result = Get-CompanyDetails -InstanceId $instanceId -CompanyCode $companyCode

            # --- VOUCHER MANAGEMENT ---
            } elseif ($path -eq "/busy/voucher" -and $method -eq "POST") {
                $bodyObj = Read-RequestBody $request | ConvertFrom-Json
                # C27 safety: generic create must never quietly turn an intended PDC into Regular.
                if ([string]$bodyObj.vchType -eq '14') {
                    # When the test CHQ pilot is active, prevent the preview-only UI
                    # from silently saving its intended PDC as an ordinary Regular.
                    $pilotChq = ($instanceId -ieq 'instance_2' -and $companyCode -ieq 'Comp0005' -and
                        [string]$bodyObj.vchSeries -ieq 'CHQ' -and
                        [string]$env:BUSYCLOUD_PDC_PILOT_NATIVE_WRITES -ceq 'I_ENABLE_PDC_PILOT_NATIVE_SAVES')
                    $pdcIntent = (($pilotChq -and ([string]$bodyObj.plannedType).Trim() -ine 'REGULAR') -or
                                  -not [string]::IsNullOrWhiteSpace([string]$bodyObj.pdcDate) -or
                                  ([string]$bodyObj.plannedType).Trim() -ieq 'PDC' -or
                                  ([string]$bodyObj.receiptType).Trim() -ieq 'PDC' -or
                                  [string]$bodyObj.isPdc -ieq 'true')
                    if ($pdcIntent) {
                        Send-Response $response @{success=$false;errorCode='C27_PDC_SEPARATE_ROUTE_REQUIRED';
                            error='PDC intent cannot be saved by ordinary Receipt create. Use the authorized pilot route.'} 409
                        continue
                    }
                }

                $salesmanCheck = Apply-SalesmanAssignmentToVoucherData `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $salesmanCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "SALESMAN_VALIDATION_FAILED"
                        error     = if ($salesmanCheck.error) { $salesmanCheck.error } else { "Could not validate Salesman assignment." }
                    } 500
                    continue
                }

                if (-not $salesmanCheck.allowed) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = if ($salesmanCheck.errorCode) { $salesmanCheck.errorCode } else { "SALESMAN_ACCESS_DENIED" }
                        error     = if ($salesmanCheck.error) { $salesmanCheck.error } else { "Salesman access denied." }
                    } 403
                    continue
                }

                $bodyObj = $salesmanCheck.data

                $partyAccessCheck = Test-VoucherPartyAccountAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $partyAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "PARTY_ACCOUNT_VALIDATION_FAILED"
                        error     = if ($partyAccessCheck.error) { $partyAccessCheck.error } else { "Could not validate Party Account Access." }
                    } 500
                    continue
                }

                if (-not $partyAccessCheck.allowed) {
                    Send-Response $response @{
                        success        = $false
                        errorCode      = "PARTY_ACCOUNT_ACCESS_DENIED"
                        error          = "The selected Party/account is not allowed for this user and voucher type."
                        deniedAccounts = @($partyAccessCheck.deniedAccounts)
                    } 403
                    continue
                }

                $dcAccessCheck = Test-VoucherDebitCreditAccountAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $dcAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "ACCOUNT_SIDE_ACCESS_VALIDATION_FAILED"
                        error     = if ($dcAccessCheck.error) { $dcAccessCheck.error } else { "Could not validate Debit/Credit Account Access." }
                    } 500
                    continue
                }

                if (-not $dcAccessCheck.allowed) {
                    Send-Response $response @{
                        success              = $false
                        errorCode            = "ACCOUNT_SIDE_ACCESS_DENIED"
                        error                = "One or more Journal/Contra accounts are not allowed for their Debit/Credit side."
                        deniedAccounts       = @($dcAccessCheck.deniedAccounts)
                        deniedDebitAccounts  = @($dcAccessCheck.deniedDebitAccounts)
                        deniedCreditAccounts = @($dcAccessCheck.deniedCreditAccounts)
                    } 403
                    continue
                }

                $itemAccessCheck = Test-VoucherItemGroupAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $itemAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "ITEM_GROUP_ACCESS_VALIDATION_FAILED"
                        error     = if ($itemAccessCheck.error) { $itemAccessCheck.error } else { "Could not validate Item Group Access." }
                    } 500
                    continue
                }

                if (-not $itemAccessCheck.allowed) {
                    Send-Response $response @{
                        success     = $false
                        errorCode   = "ITEM_GROUP_ACCESS_DENIED"
                        error       = "One or more Items are outside the Item Group branches allowed for this user and voucher type."
                        deniedItems = @($itemAccessCheck.deniedItems)
                    } 403
                    continue
                }

                if ($null -ne $authResult -and $null -ne $authResult.user -and $authResult.user.name) {
                    $bodyObj | Add-Member -MemberType NoteProperty -Name "bridgeUserName" -Value $authResult.user.name -Force
                }

                # Sales Tracking v3: location is required for EVERY new ONLINE
                # voucher created by a user with the SALESMAN workflow role,
                # independently of NONE / BUSY / WEB / BOTH approval mode.
                # Validate BEFORE accounting/Web Approval creation so malformed/missing
                # coordinates are still caught. Browser-reported accuracy is never
                # used to reject a Salesman voucher; it is stored as metadata.
                $salesTrackingContext = $null
                if (
                    $requireAuth -and
                    $null -ne $authResult -and
                    $null -ne $authResult.user -and
                    -not [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $trackingUserName = ([string]$authResult.user.name).Trim()
                    $trackingRoleResult = Get-WebApprovalUserRole `
                        -UserName $trackingUserName `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if (-not $trackingRoleResult.success) {
                        Send-Response $response @{ success=$false; error="Could not resolve Sales Workflow role for transaction tracking." } 500
                        continue
                    }

                    $trackingRole = 0
                    try { $trackingRole = [int]$trackingRoleResult.data.role } catch {}

                    if ($trackingRole -eq $script:WebApprovalRoleSalesman) {
                        $trackingVchType = 0
                        try { $trackingVchType = [int]$bodyObj.vchType } catch {}

                        # Current Sales Tracking scope remains the six customer-facing
                        # Salesman vouchers: SQ, SO, Sale, Sale Return, Receipt, DO.
                        if (-not (Test-WebApprovalSupportedVoucherType -VchType $trackingVchType)) {
                            $trackingVchType = 0
                        }

                        if ($trackingVchType -gt 0) {
                        $modeResult = Get-SalesTrackingApprovalMode `
                            -VchType $trackingVchType `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode

                        if (-not $modeResult.success) {
                            Send-Response $response @{ success=$false; error=if ($modeResult.error) { $modeResult.error } else { "Could not resolve voucher approval mode." } } 500
                            continue
                        }

                        $trackingLocation = Get-WebApprovalSubmissionLocation `
                            -Data $bodyObj `
                            -MaximumAccuracyMetres 150 `
                            -EnforceMaximumAccuracy $false

                        if (-not $trackingLocation.success) {
                            $trackingHttpStatus = 400
                            if ($trackingLocation.httpStatus) { $trackingHttpStatus = [int]$trackingLocation.httpStatus }
                            Send-Response $response @{
                                success = $false
                                errorCode = $trackingLocation.errorCode
                                error = $trackingLocation.error
                            } $trackingHttpStatus
                            continue
                        }

                        $salesTrackingContext = @{
                            salesmanUserName = $trackingUserName
                            approvalMode = [string]$modeResult.data.approvalMode
                        }
                        }
                    }
                }

                # PHASE 3 WEB APPROVAL ROUTING:
                # For RecType=203 / I1=2, the voucher is stored as a PENDING
                # BusyCloud Web Approval transaction and Create-Voucher is NOT called.
                # BUSY / NONE modes continue through the existing COM create pipeline.
                $webApprovalRouting = Invoke-WebApprovalVoucherCreateRouting `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if ($webApprovalRouting.handled) {
                    $result = $webApprovalRouting.result

                    if ($result.success -eq $false) {
                        if ($result.httpStatus) {
                            $response.StatusCode = [int]$result.httpStatus
                        }
                        else {
                            $response.StatusCode = 400
                        }
                    }
                }
                else {
                    $result = Create-Voucher `
                        -Data $bodyObj `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    # BUSYCLOUD_C24_TRUSTED_CREATE_SHADOW_V1
                    # True native CREATE only: never observe a pending Web Approval
                    # request, a voucher modification, or a desktop-only conversion.
                    # Any shadow failure is review-only; never make a saved BUSY
                    # Receipt look like a failed, retryable accounting operation.
                    if ([int]$bodyObj.vchType -eq 14 -and $result.success -eq $true -and
                        $instanceId -ieq 'instance_2' -and $companyCode -ieq 'Comp0005') {
                        try {
                            $shadowCode=[int]$result.data.vchCode
                            $shadowNumber=([string]$result.data.vchNo).Trim()
                            if ($shadowCode -le 0 -or -not $shadowNumber) {
                                Write-Warning '[BC-C24 SHADOW] Native Receipt saved but exact identity was unavailable; manual lifecycle review required.'
                            } else {
                                $shadowResult=Invoke-BCShadowObserveCreatedReceiptC24 `
                                    -ReceiptVchCode $shadowCode -ExpectedReceiptNo $shadowNumber `
                                    -InstanceId $instanceId -CompanyCode $companyCode
                                if (-not $shadowResult.success) {
                                    Write-Warning ('[BC-C24 SHADOW] Receipt ' + $shadowCode + ': ' + $shadowResult.status + '; ' + $shadowResult.error)
                                } else {
                                    Write-Host ('[BC-C24 SHADOW] Receipt {0}: {1}; no commission.' -f $shadowCode,$shadowResult.status)
                                }
                            }
                        } catch {
                            Write-Warning ('[BC-C24 SHADOW] BUSY Receipt already saved; shadow observation failed: ' + $_.Exception.Message)
                        }
                    }

                    # Only after BUSY reports success; commission failure must never
                    # change the voucher response or trigger duplicate posting.
                    if ([int]$bodyObj.vchType -eq 9 -and $result.success -eq $true -and [int]$result.data.vchCode -gt 0) {
                        try {
                            $commissionResult=Sync-BCCommissionSale -SaleVchCode ([int]$result.data.vchCode) -InstanceId $instanceId -CompanyCode $companyCode -Actor 'voucher-save'
                            if(-not $commissionResult.success){Write-Warning ('Commission reconcile warning: '+$commissionResult.error)}
                        } catch { Write-Warning ('Commission reconcile exception after BUSY save: '+$_.Exception.Message) }
                    }
                }

                    # BUSYCLOUD_COMMISSION_RECEIPT_EVENT_V1_2
                    # BUSY has already created the Receipt. Only commission-owned
                    # tables are affected; do not turn a successful financial
                    # transaction into a retryable failure.
                    if ([int]$bodyObj.vchType -eq 14 -and $result.success -eq $true) {
                        $completedCode = 0
                        try { $completedCode = [int]$result.data.vchCode } catch {}
                        if ($completedCode -gt 0) {
                            try {
                                $commissionEvent = Invoke-BCCommissionAfterVoucherSaved `
                                    -VchCode $completedCode -InstanceId $instanceId `
                                    -CompanyCode $companyCode -Actor 'receipt-save'
                                if (-not $commissionEvent.success) {
                                    Write-Warning ('[BC-COMMISSION EVENT] Receipt ' + $completedCode + ': ' + ($commissionEvent.error -join '; '))
                                } else {
                                    Write-Host ('[BC-COMMISSION EVENT] Receipt {0}: {1}; linked={2}; earned={3}; pending={4}' -f $completedCode,$commissionEvent.status,$commissionEvent.linkedSales,$commissionEvent.earned,$commissionEvent.notYet)
                                    foreach ($detail in @($commissionEvent.details)) { Write-Host ('[BC-COMMISSION EVENT] ' + $detail) }
                                }
                            } catch {
                                Write-Warning ('[BC-COMMISSION EVENT] Receipt processing failed AFTER BUSY save: ' + $_.Exception.Message)
                            }
                        } else {
                            Write-Warning '[BC-COMMISSION EVENT] Receipt saved but VchCode was unavailable; commission event not executed.'
                        }
                    }

                # Persist one generic transaction-location row only after the
                # underlying operation succeeded. Tracking persistence is
                # best-effort at this point: once BUSY/Web Approval creation has
                # succeeded, a tracking DB warning must never make the client
                # retry and accidentally duplicate an accounting transaction.
                if ($null -ne $salesTrackingContext -and $null -ne $result -and $result.success -ne $false) {
                    $webApprovalId = ""
                    try { $webApprovalId = ([string]$result.webApprovalId).Trim() } catch {}

                    $trackingCreateResult = $null
                    if (-not $webApprovalRouting.handled) { $trackingCreateResult = $result }

                    $trackingSave = Save-SalesmanTransactionLocation `
                        -Data $bodyObj `
                        -SalesmanUserName ([string]$salesTrackingContext.salesmanUserName) `
                        -ApprovalMode ([string]$salesTrackingContext.approvalMode) `
                        -WebApprovalId $webApprovalId `
                        -CreateResult $trackingCreateResult `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if (-not $trackingSave.success) {
                        Write-Host "  [SALES-TRACKING WARNING] Voucher succeeded but transaction location could not be stored: $($trackingSave.error)" -ForegroundColor DarkYellow
                    }
                }

            # E19F2: explicit authenticated LOCAL Sale -> existing LIVE Web Approval
            # handoff. This does NOT call Create-Voucher or /offline-vouchers/sync.
            } elseif ($path -eq '/busy/offline-vouchers/web-approval' -and $method -eq 'POST') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result=@{success=$false;errorCode='AUTH_REQUIRED';error='Login required.'}
                    $response.StatusCode=401
                }
                else {
                    $bodyObj=$null
                    try {$bodyObj=(Read-RequestBody $request) | ConvertFrom-Json} catch {}
                    if ($null -eq $bodyObj) {
                        $result=@{success=$false;errorCode='INVALID_JSON';error='Valid local Sale submission payload required.'}
                        $response.StatusCode=400
                    }
                    else {
                        $bodyKey=([string]$bodyObj.localId).Trim()
                        $headerKey=([string]$request.Headers['Idempotency-Key']).Trim()
                        if ($headerKey -and $headerKey -cne $bodyKey) {
                            $result=@{success=$false;errorCode='IDEMPOTENCY_KEY_MISMATCH';error='Idempotency-Key must equal localId.'}
                            $response.StatusCode=400
                        }
                        else {
                            $result=Invoke-OfflineSaleWebApprovalHandoffE19F2 -Data $bodyObj `
                                -AuthResult $authResult -InstanceId ([string]$instanceId) -CompanyCode ([string]$companyCode)
                            if (-not $result.success) {
                                $response.StatusCode=if ($result.httpStatus) {[int]$result.httpStatus} else {409}
                            }
                        }
                    }
                }

            # E19F2: read-only server-side queue reconciliation for a permanent
            # localId, scoped to the authenticated BUSY user and company.
            } elseif ($path -eq '/busy/offline-vouchers/web-approval-status' -and $method -eq 'GET') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result=@{success=$false;errorCode='AUTH_REQUIRED';error='Login required.'}
                    $response.StatusCode=401
                }
                else {
                    $id=Get-QueryStringValue $request.QueryString 'localId' ''
                    $result=Get-OfflineWebApprovalStateE19F2 -LocalId ([string]$id) `
                        -UserName ([string]$authResult.user.name) `
                        -InstanceId ([string]$instanceId) -CompanyCode ([string]$companyCode)
                    if (-not $result.success) {
                        $response.StatusCode=if ($result.httpStatus) {[int]$result.httpStatus} else {409}
                    }
                }

            # C211: inspect an EXISTING REVIEW_REQUIRED Purchase using only
            # immutable server ledger and native SELECTs. No COM or mutations.
            } elseif ($path -eq '/busy/offline-vouchers/purchase-inspect' -and $method -eq 'GET') {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result=@{success=$false;errorCode='AUTH_REQUIRED';error='Login required.'}
                    $response.StatusCode=401
                }
                else {
                    $id=Get-QueryStringValue $request.QueryString 'localId' ''
                    $result=Get-C211PurchaseReviewDiagnostics -LocalId ([string]$id) `
                        -AuthResult $authResult -InstanceId ([string]$instanceId) `
                        -CompanyCode ([string]$companyCode)
                    if ($null -ne $result.httpStatus) {$response.StatusCode=[int]$result.httpStatus}
                }

            # --- LOCAL VOUCHER SYNCHRONIZATION (NEW IMPLEMENTATION) ---
            } elseif ($path -eq "/busy/offline-vouchers/sync" -and $method -eq "POST") {
                if (-not (Get-Command Invoke-OfflineVoucherSync -ErrorAction SilentlyContinue)) {
                    $result = @{
                        success   = $false
                        errorCode = "OFFLINE_SYNC_NOT_LOADED"
                        error     = "The new local voucher synchronization module is not loaded."
                    }
                    $response.StatusCode = 503
                }
                elseif (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{
                        success   = $false
                        errorCode = "AUTH_REQUIRED"
                        error     = "An authenticated BUSY user is required to synchronize local vouchers."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $bodyText = Read-RequestBody $request

                    if ([string]::IsNullOrWhiteSpace($bodyText)) {
                        $result = @{
                            success   = $false
                            errorCode = "EMPTY_REQUEST"
                            error     = "Local voucher payload is required."
                        }
                        $response.StatusCode = 400
                    }
                    else {
                        $bodyObj = $null

                        try {
                            $bodyObj = $bodyText | ConvertFrom-Json
                        }
                        catch {
                            $result = @{
                                success   = $false
                                errorCode = "INVALID_JSON"
                                error     = "The local voucher request body is not valid JSON."
                            }
                            $response.StatusCode = 400
                        }

                        if ($null -ne $bodyObj) {
                            if ($script:BusyBridgeServiceMode -eq 'Offline' -and (
                                [string]$bodyObj.instanceId -ine [string]$instanceId -or
                                [string]$bodyObj.companyCode -ine [string]$companyCode -or
                                [string]$bodyObj.userName -ine [string]$authResult.user.name)) {
                                Send-Response $response @{success=$false;errorCode='OFFLINE_SCOPE_MISMATCH';error='LOCAL voucher scope and authenticated session do not match.';nativeSaveAttempted=$false} 409
                                continue
                            }
                            # localId is the permanent idempotency identity. The browser must
                            # send the SAME localId on every retry.
                            $headerKey = ([string]$request.Headers["Idempotency-Key"]).Trim()
                            $bodyKey = ([string]$bodyObj.localId).Trim()

                            if ([string]::IsNullOrWhiteSpace($headerKey)) {
                                $headerKey = $bodyKey
                            }

                            if ([string]::IsNullOrWhiteSpace($headerKey)) {
                                $result = @{
                                    success   = $false
                                    errorCode = "IDEMPOTENCY_KEY_REQUIRED"
                                    error     = "Idempotency-Key header or localId is required."
                                }
                                $response.StatusCode = 400
                            }
                            elseif (
                                -not [string]::IsNullOrWhiteSpace($bodyKey) -and
                                $bodyKey -ne $headerKey
                            ) {
                                $result = @{
                                    success   = $false
                                    errorCode = "IDEMPOTENCY_KEY_MISMATCH"
                                    error     = "Idempotency-Key must match localId."
                                }
                                $response.StatusCode = 400
                            }
                            else {
                                $bodyObj | Add-Member `
                                    -MemberType NoteProperty `
                                    -Name "localId" `
                                    -Value $headerKey `
                                    -Force

                                # IMPORTANT:
                                # Instance/company/user are NEVER trusted from IndexedDB.
                                # The endpoint uses the current authenticated request context.
                                # C259: capture actual writer dispatch and its exact read-only
                                # request intent before the result (including a rejection) exists.
                                $c259SyncPreview=Test-C259SyncRequestPreview $bodyObj
                                $c259SyncInvoked=$true
                                $result = Invoke-OfflineVoucherSync `
                                    -Data $bodyObj `
                                    -AuthResult $authResult `
                                    -InstanceId ([string]$instanceId) `
                                    -CompanyCode ([string]$companyCode)

                                if ($null -eq $result) {
                                    $result = @{
                                        success   = $false
                                        localId   = $headerKey
                                        errorCode = "EMPTY_SYNC_RESULT"
                                        error     = "Local voucher synchronization returned no result."
                                    }
                                    $response.StatusCode = 500
                                }
                                elseif ($null -ne $result.httpStatus) {
                                    try {
                                        $response.StatusCode = [int]$result.httpStatus
                                    }
                                    catch {
                                        $response.StatusCode = if ($result.success -eq $true) { 200 } else { 500 }
                                    }
                                }
                                elseif ($result.success -eq $true) {
                                    $response.StatusCode = 200
                                }
                                elseif ($result.conflict -eq $true) {
                                    $response.StatusCode = 409
                                }
                                else {
                                    $response.StatusCode = 400
                                }
                            }
                        }
                    }
                }


            # --- LOCAL VOUCHER REVIEW / RECONCILIATION ---
            } elseif ($path -eq "/busy/offline-vouchers/reconcile" -and $method -eq "POST") {
                if (-not (Get-Command Invoke-OfflineVoucherReconciliation -ErrorAction SilentlyContinue)) {
                    $result = @{
                        success   = $false
                        errorCode = "OFFLINE_RECONCILIATION_NOT_LOADED"
                        error     = "Local voucher reconciliation functions are not loaded."
                    }
                    $response.StatusCode = 503
                }
                elseif (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{
                        success   = $false
                        errorCode = "AUTH_REQUIRED"
                        error     = "An authenticated BUSY user is required to reconcile local vouchers."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $bodyText = Read-RequestBody $request

                    if ([string]::IsNullOrWhiteSpace($bodyText)) {
                        $result = @{
                            success   = $false
                            errorCode = "EMPTY_REQUEST"
                            error     = "localId is required."
                        }
                        $response.StatusCode = 400
                    }
                    else {
                        $bodyObj = $null

                        try {
                            $bodyObj = $bodyText | ConvertFrom-Json
                        }
                        catch {
                            $result = @{
                                success   = $false
                                errorCode = "INVALID_JSON"
                                error     = "The reconciliation request body is not valid JSON."
                            }
                            $response.StatusCode = 400
                        }

                        if ($null -ne $bodyObj) {
                            $localId = ([string]$bodyObj.localId).Trim()

                            if ([string]::IsNullOrWhiteSpace($localId)) {
                                $result = @{
                                    success   = $false
                                    errorCode = "LOCAL_ID_REQUIRED"
                                    error     = "localId is required."
                                }
                                $response.StatusCode = 400
                            }
                            else {
                                $result = Invoke-OfflineVoucherReconciliation `
                                    -LocalId $localId `
                                    -AuthResult $authResult `
                                    -InstanceId ([string]$instanceId) `
                                    -CompanyCode ([string]$companyCode)

                                if ($null -eq $result) {
                                    $result = @{
                                        success   = $false
                                        localId   = $localId
                                        errorCode = "EMPTY_RECONCILIATION_RESULT"
                                        error     = "Local voucher reconciliation returned no result."
                                    }
                                    $response.StatusCode = 500
                                }
                                elseif ($null -ne $result.httpStatus) {
                                    try {
                                        $response.StatusCode = [int]$result.httpStatus
                                    }
                                    catch {
                                        $response.StatusCode = if ($result.success -eq $true) { 200 } else { 500 }
                                    }
                                }
                                elseif ($result.success -eq $true) {
                                    $response.StatusCode = 200
                                }
                                elseif ($result.reviewRequired -eq $true) {
                                    $response.StatusCode = 409
                                }
                                else {
                                    $response.StatusCode = 400
                                }
                            }
                        }
                    }
                }


            # --- LOCAL VOUCHER SAFE REPAIR ---
            } elseif ($path -eq "/busy/offline-vouchers/repair" -and $method -eq "POST") {
                if (-not (Get-Command Invoke-OfflineVoucherRepair -ErrorAction SilentlyContinue)) {
                    $result = @{
                        success   = $false
                        errorCode = "OFFLINE_REPAIR_NOT_LOADED"
                        error     = "Local voucher repair functions are not loaded."
                    }
                    $response.StatusCode = 503
                }
                elseif (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{
                        success   = $false
                        errorCode = "AUTH_REQUIRED"
                        error     = "An authenticated BUSY user is required to repair a local voucher."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $bodyText = Read-RequestBody $request
                    $bodyObj = $null

                    if ([string]::IsNullOrWhiteSpace($bodyText)) {
                        $result = @{ success=$false; errorCode="EMPTY_REQUEST"; error="localId is required." }
                        $response.StatusCode = 400
                    }
                    else {
                        try { $bodyObj = $bodyText | ConvertFrom-Json }
                        catch {
                            $result = @{ success=$false; errorCode="INVALID_JSON"; error="The repair request body is not valid JSON." }
                            $response.StatusCode = 400
                        }
                    }

                    if ($null -ne $bodyObj) {
                        $localId = ([string]$bodyObj.localId).Trim()

                        if ([string]::IsNullOrWhiteSpace($localId)) {
                            $result = @{ success=$false; errorCode="LOCAL_ID_REQUIRED"; error="localId is required." }
                            $response.StatusCode = 400
                        }
                        else {
                            $result = Invoke-OfflineVoucherRepair `
                                -LocalId $localId `
                                -AuthResult $authResult `
                                -InstanceId ([string]$instanceId) `
                                -CompanyCode ([string]$companyCode)

                            if ($null -eq $result) {
                                $result = @{ success=$false; localId=$localId; errorCode="EMPTY_REPAIR_RESULT"; error="Local voucher repair returned no result." }
                                $response.StatusCode = 500
                            }
                            elseif ($null -ne $result.httpStatus) {
                                try { $response.StatusCode = [int]$result.httpStatus }
                                catch { $response.StatusCode = if ($result.success -eq $true) { 200 } else { 500 } }
                            }
                            elseif ($result.success -eq $true) {
                                $response.StatusCode = 200
                            }
                            elseif ($result.reviewRequired -eq $true) {
                                $response.StatusCode = 409
                            }
                            else {
                                $response.StatusCode = 400
                            }
                        }
                    }
                }

            } elseif ($path -eq "/busy/voucher/modify" -and $method -eq "POST") {
                $bodyObj = Read-RequestBody $request | ConvertFrom-Json

                # C32 fail-closed native PDC Modify guard. Never feed a live PDC
                # through the generic Modify-Voucher serializer. Pilot scope only.
                if ($instanceId -ieq 'instance_2' -and $companyCode -ieq 'Comp0005' -and
                    [int]$bodyObj.vchType -eq 14) {
                    $id=Get-VoucherApprovalStateByIdentity -VchType 14 `
                        -VchNo ([string]$bodyObj.vchNo) -VchDate ([string]$bodyObj.date) `
                        -VchSeries ([string]$bodyObj.vchSeries) -InstanceId $instanceId -CompanyCode $companyCode
                    if (-not $id.success -or -not $id.found -or [int]$id.vchCode -le 0) {
                        Send-Response $response @{success=$false;errorCode='C32_RECEIPT_IDENTITY_UNVERIFIED';error='Receipt identity could not be verified. Modify refused.'} 409
                        continue
                    }
                    $statusModule=Join-Path $PSScriptRoot 'vouchers\15-pdc-status-readonly.ps1'
                    if (-not (Test-Path -LiteralPath $statusModule -PathType Leaf)) {
                        Send-Response $response @{success=$false;errorCode='C32_STATUS_MODULE_MISSING';error='PDC status module missing. Modify refused.'} 503
                        continue
                    }
                    . $statusModule
                    $native=Get-BCPdcReceiptStatusReadOnly -VchCode ([int]$id.vchCode) `
                        -InstanceId $instanceId -CompanyCode $companyCode -IncludeXml $false
                    if (-not $native.success -or $native.data.status -ne 'Regular') {
                        Send-Response $response @{success=$false;errorCode='C32_PDC_GENERIC_MODIFY_BLOCKED';error='Native Receipt is PDC or status is unverified. Use the dedicated verified PDC workflow.'} 409
                        continue
                    }
                }

                # Web Approval workflow state overrides ordinary Modify permission.
                # SALESMAN: locked after APPROVED or SYNCED.
                # SALES_MANAGER: locked after SYNCED.
                if (
                    $requireAuth -and
                    $null -ne $authResult -and
                    $null -ne $authResult.user -and
                    -not [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $webApprovalEditLock = Get-WebApprovalVoucherEditLock `
                        -VchType ([int]$bodyObj.vchType) `
                        -VchNo ([string]$bodyObj.vchNo) `
                        -UserName ([string]$authResult.user.name) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if (-not $webApprovalEditLock.success) {
                        $webApprovalLockStatus = 500
                        if ($webApprovalEditLock.httpStatus) {
                            $webApprovalLockStatus = [int]$webApprovalEditLock.httpStatus
                        }

                        Send-Response $response @{
                            success = $false
                            errorCode = if ($webApprovalEditLock.errorCode) { $webApprovalEditLock.errorCode } else { "WEB_APPROVAL_EDIT_LOCK_CHECK_FAILED" }
                            error = if ($webApprovalEditLock.error) { $webApprovalEditLock.error } else { "Could not validate Web Approval edit state." }
                        } $webApprovalLockStatus
                        continue
                    }

                    if ($webApprovalEditLock.locked) {
                        Send-Response $response @{
                            success = $false
                            errorCode = $webApprovalEditLock.errorCode
                            error = $webApprovalEditLock.reason
                            webApprovalId = $webApprovalEditLock.webApprovalId
                            approvalStatus = $webApprovalEditLock.approvalStatus
                            syncStatus = $webApprovalEditLock.syncStatus
                        } 409
                        continue
                    }
                }

                # Approved vouchers require BOTH the normal Modify permission
                # and approval permission for the voucher type (admins bypass).
                $approvedModifyCheck = Test-ApprovedVoucherModifyAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $approvedModifyCheck.success) {
                    Send-Response $response @{
                        success = $false
                        errorCode = "APPROVED_VOUCHER_MODIFY_VALIDATION_FAILED"
                        error = if ($approvedModifyCheck.error) { $approvedModifyCheck.error } else { "Could not validate approved voucher modification access." }
                    } 500
                    continue
                }

                if (-not $approvedModifyCheck.allowed) {
                    Send-Response $response @{
                        success = $false
                        errorCode = "APPROVED_VOUCHER_MODIFY_ACCESS_DENIED"
                        error = if ($approvedModifyCheck.error) { $approvedModifyCheck.error } else { "You cannot modify this approved voucher." }
                        hasModifyPermission = $approvedModifyCheck.hasModifyPermission
                        hasApprovalPermission = $approvedModifyCheck.hasApprovalPermission
                    } 403
                    continue
                }

                $bodyObj | Add-Member -MemberType NoteProperty -Name "preserveApprovedState" -Value ([bool]$approvedModifyCheck.preserveApprovedState) -Force
                $bodyObj | Add-Member -MemberType NoteProperty -Name "preserveApprovalStatus" -Value $approvedModifyCheck.preserveApprovalStatus -Force

                $salesmanCheck = Apply-SalesmanAssignmentToVoucherData `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $salesmanCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "SALESMAN_VALIDATION_FAILED"
                        error     = if ($salesmanCheck.error) { $salesmanCheck.error } else { "Could not validate Salesman assignment." }
                    } 500
                    continue
                }

                if (-not $salesmanCheck.allowed) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = if ($salesmanCheck.errorCode) { $salesmanCheck.errorCode } else { "SALESMAN_ACCESS_DENIED" }
                        error     = if ($salesmanCheck.error) { $salesmanCheck.error } else { "Salesman access denied." }
                    } 403
                    continue
                }

                $bodyObj = $salesmanCheck.data

                $partyAccessCheck = Test-VoucherPartyAccountAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $partyAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "PARTY_ACCOUNT_VALIDATION_FAILED"
                        error     = if ($partyAccessCheck.error) { $partyAccessCheck.error } else { "Could not validate Party Account Access." }
                    } 500
                    continue
                }

                if (-not $partyAccessCheck.allowed) {
                    Send-Response $response @{
                        success        = $false
                        errorCode      = "PARTY_ACCOUNT_ACCESS_DENIED"
                        error          = "The selected Party/account is not allowed for this user and voucher type."
                        deniedAccounts = @($partyAccessCheck.deniedAccounts)
                    } 403
                    continue
                }

                $dcAccessCheck = Test-VoucherDebitCreditAccountAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $dcAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "ACCOUNT_SIDE_ACCESS_VALIDATION_FAILED"
                        error     = if ($dcAccessCheck.error) { $dcAccessCheck.error } else { "Could not validate Debit/Credit Account Access." }
                    } 500
                    continue
                }

                if (-not $dcAccessCheck.allowed) {
                    Send-Response $response @{
                        success              = $false
                        errorCode            = "ACCOUNT_SIDE_ACCESS_DENIED"
                        error                = "One or more Journal/Contra accounts are not allowed for their Debit/Credit side."
                        deniedAccounts       = @($dcAccessCheck.deniedAccounts)
                        deniedDebitAccounts  = @($dcAccessCheck.deniedDebitAccounts)
                        deniedCreditAccounts = @($dcAccessCheck.deniedCreditAccounts)
                    } 403
                    continue
                }

                $itemAccessCheck = Test-VoucherItemGroupAccess `
                    -AuthResult $authResult `
                    -Data $bodyObj `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode `
                    -RequireAuth $requireAuth

                if (-not $itemAccessCheck.success) {
                    Send-Response $response @{
                        success   = $false
                        errorCode = "ITEM_GROUP_ACCESS_VALIDATION_FAILED"
                        error     = if ($itemAccessCheck.error) { $itemAccessCheck.error } else { "Could not validate Item Group Access." }
                    } 500
                    continue
                }

                if (-not $itemAccessCheck.allowed) {
                    Send-Response $response @{
                        success     = $false
                        errorCode   = "ITEM_GROUP_ACCESS_DENIED"
                        error       = "One or more Items are outside the Item Group branches allowed for this user and voucher type."
                        deniedItems = @($itemAccessCheck.deniedItems)
                    } 403
                    continue
                }

                if ($null -ne $authResult -and $null -ne $authResult.user -and $authResult.user.name) {
                    $bodyObj | Add-Member -MemberType NoteProperty -Name "bridgeUserName" -Value $authResult.user.name -Force
                }

                $result = Modify-Voucher -Data $bodyObj -InstanceId $instanceId -CompanyCode $companyCode
                # BUSYCLOUD_PARTIAL_COMMISSION_V1_3 Sale modify cap / Sales Ref check.
                if ([int]$bodyObj.vchType -eq 9 -and $result.success -eq $true) {
                    try {
                        $saleIdentity=Get-VoucherApprovalStateByIdentity -VchType 9 -VchNo ([string]$bodyObj.vchNo) -VchDate ([string]$bodyObj.date) -VchSeries ([string]$bodyObj.vchSeries) -InstanceId $instanceId -CompanyCode $companyCode
                        if($saleIdentity.success -and $saleIdentity.found -and [int]$saleIdentity.vchCode -gt 0){
                            $cr=Sync-BCCommissionSale -SaleVchCode ([int]$saleIdentity.vchCode) -InstanceId $instanceId -CompanyCode $companyCode -Actor 'sale-modify'
                            if(-not $cr.success){Write-Warning ('[BC-COMMISSION] Sale modify: '+$cr.error)}
                        }
                    }catch{Write-Warning ('[BC-COMMISSION] Sale modify commission check: '+$_.Exception.Message)}
                }

                # BUSYCLOUD_COMMISSION_RECEIPT_MODIFY_EVENT_V1_2
                # Modify-Voucher does not return VchCode. Resolve the exact BUSY
                # voucher by identity AFTER a successful modify, then process it.
                if ([int]$bodyObj.vchType -eq 14 -and $result.success -eq $true) {
                    try {
                        $receiptIdentity = Get-VoucherApprovalStateByIdentity `
                            -VchType 14 -VchNo ([string]$bodyObj.vchNo) `
                            -VchDate ([string]$bodyObj.date) `
                            -VchSeries ([string]$bodyObj.vchSeries) `
                            -InstanceId $instanceId -CompanyCode $companyCode
                        if ($receiptIdentity.success -and $receiptIdentity.found -and [int]$receiptIdentity.vchCode -gt 0) {
                            $commissionEvent = Invoke-BCCommissionAfterVoucherSaved `
                                -VchCode ([int]$receiptIdentity.vchCode) `
                                -InstanceId $instanceId -CompanyCode $companyCode -Actor 'receipt-modify'
                            if (-not $commissionEvent.success) {
                                Write-Warning ('[BC-COMMISSION EVENT] Receipt modify: ' + ($commissionEvent.error -join '; '))
                            } else {
                                Write-Host ('[BC-COMMISSION EVENT] Receipt modify {0}: {1}; earned={2}' -f $receiptIdentity.vchCode,$commissionEvent.status,$commissionEvent.earned)
                                foreach ($detail in @($commissionEvent.details)) { Write-Host ('[BC-COMMISSION EVENT] ' + $detail) }
                            }
                        } else {
                            Write-Warning '[BC-COMMISSION EVENT] Modified Receipt identity could not be verified; commission event skipped.'
                        }
                    } catch {
                        Write-Warning ('[BC-COMMISSION EVENT] Receipt modify post-save processing failed: ' + $_.Exception.Message)
                    }
                }

            } elseif ($path -eq "/busy/voucher" -and $method -eq "DELETE") {
                # BUSYCLOUD_PARTIAL_COMMISSION_V1_3 Receipt deletion hook.
                $body = Read-RequestBody $request
                $deleting = $body | ConvertFrom-Json
                $deletedReceiptCode = 0
                if([int]$deleting.vchType -eq 14) {
                    try {
                        $identity = Get-VoucherApprovalStateByIdentity -VchType 14 -VchNo ([string]$deleting.vchNo) -VchDate ([string]$deleting.vchDate) -VchSeries ([string]$deleting.vchSeries) -InstanceId $instanceId -CompanyCode $companyCode
                        if($identity.success -and $identity.found){$deletedReceiptCode=[int]$identity.vchCode}
                    }catch{Write-Warning ('[BC-COMMISSION] Receipt deletion lookup failed: '+$_.Exception.Message)}
                }
                $result = Delete-Voucher -Data $deleting -InstanceId $instanceId -CompanyCode $companyCode
                if($result.success -and $deletedReceiptCode -gt 0) {
                    try {
                        $cr=Invoke-BCCommissionAfterVoucherSaved -VchCode $deletedReceiptCode -InstanceId $instanceId -CompanyCode $companyCode -Actor 'receipt-delete'
                        if(-not $cr.success){Write-Warning ('[BC-COMMISSION] Receipt delete reconciliation failed: '+$cr.error)}
                    }catch{Write-Warning ('[BC-COMMISSION] Receipt delete reconciliation exception: '+$_.Exception.Message)}
                }

            } elseif ($path -eq "/busy/vouchers" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                if (-not $vchTypeStr) {
                    $result = @{ success=$true; count=0; data=@() }
                } else {
                    $partyVal = Get-QueryStringValue $request.QueryString "party" ""
                    if ($partyVal -eq "") { $partyVal = Get-QueryStringValue $request.QueryString "params[party]" "" }

                    $fromVal = Get-QueryStringValue $request.QueryString "from" ""
                    if ($fromVal -eq "") { $fromVal = Get-QueryStringValue $request.QueryString "params[from]" "" }

                    $toVal = Get-QueryStringValue $request.QueryString "to" ""
                    if ($toVal -eq "") { $toVal = Get-QueryStringValue $request.QueryString "params[to]" "" }

                    $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                    if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                    $result = Get-Vouchers `
                        -VchType     ([int]$vchTypeStr) `
                        -From        $fromVal `
                        -To          $toVal `
                        -Party       $partyVal `
                        -Search      $searchVal `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/voucher/detail" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $vchNo = Get-QueryStringValue $request.QueryString "vchNo" ""
                if ($vchNo -eq "") { $vchNo = Get-QueryStringValue $request.QueryString "params[vchNo]" "" }

                $vchSeries = Get-QueryStringValue $request.QueryString "vchSeries" "Main"
                if ($vchSeries -eq "Main" -or $vchSeries -eq "") {
                    $pSeries = Get-QueryStringValue $request.QueryString "params[vchSeries]" ""
                    if ($pSeries -ne "") { $vchSeries = $pSeries }
                }

                $vchDate = Get-QueryStringValue $request.QueryString "vchDate" ""
                if ($vchDate -eq "") { $vchDate = Get-QueryStringValue $request.QueryString "params[vchDate]" "" }

                if (-not $vchTypeStr -or $vchNo -eq "" -or $vchDate -eq "") {
                    $result = @{success=$false; error="vchType, vchNo, and vchDate required"}; $response.StatusCode=400
                } else {
                    $result = Get-VoucherDetail `
                        -VchType     ([int]$vchTypeStr) `
                        -VchNo       $vchNo `
                        -VchSeries   $vchSeries `
                        -VchDate     $vchDate `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/pdc/receipt-status" -and $method -eq "GET") {
                # BUSYCLOUD_PDC_STAGE_A_READONLY_V1: admin-only, test-company-only.
                # Isolated route: no changes to normal voucher read/write paths.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result = @{ success=$false; error='Authenticated BUSY Super Admin on Main API required.' }
                    $response.StatusCode = 403
                } elseif ($instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005') {
                    $result = @{ success=$false; error='Stage A pilot is restricted to instance_2/Comp0005.' }
                    $response.StatusCode = 403
                } else {
                    $rawCode = Get-QueryStringValue $request.QueryString 'vchCode' ''
                    $receiptCode = 0
                    if (-not [int]::TryParse([string]$rawCode,[ref]$receiptCode) -or $receiptCode -le 0) {
                        $result = @{ success=$false; error='A positive integer vchCode query parameter is required.' }
                        $response.StatusCode = 400
                    } else {
                        $includeXml = (Get-QueryStringValue $request.QueryString 'includeXml' 'false') -ieq 'true'
                        $modulePath = Join-Path $PSScriptRoot 'vouchers\15-pdc-status-readonly.ps1'
                        if (-not (Test-Path -LiteralPath $modulePath)) {
                            $result = @{ success=$false; error='Read-only PDC status module is not installed.' }
                            $response.StatusCode = 503
                        } else {
                            . $modulePath
                            $result = Get-BCPdcReceiptStatusReadOnly `
                                -VchCode $receiptCode -InstanceId $instanceId `
                                -CompanyCode $companyCode -IncludeXml ([bool]$includeXml)
                            if (-not $result.success) {
                                $response.StatusCode = $(if ($result.errorCode -eq 'NOT_FOUND') { 404 } elseif ($result.errorCode -eq 'READ_FAILED') { 503 } else { 400 })
                            }
                        }
                    }
                }

            } elseif ($path -eq "/busy/pdc/edit-metadata" -and $method -eq "GET") {
                # C32 test-company-only read-only native PDC metadata lookup.
                # Resolve exact voucher identity, then classify all posting
                # rows and verify the native XML PDC Date. No SQL or COM save.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    $instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005') {
                    $result = @{ success=$false; readOnly=$true; error='Authenticated Receipt user on test Main API required.' }
                    $response.StatusCode=403
                } else {
                    try {
                        $number=(Get-QueryStringValue $request.QueryString 'vchNo' '').Trim()
                        $series=(Get-QueryStringValue $request.QueryString 'vchSeries' '').Trim()
                        $date=(Get-QueryStringValue $request.QueryString 'vchDate' '').Trim()
                        $requestedCode=0
                        $codeText=(Get-QueryStringValue $request.QueryString 'vchCode' '').Trim()
                        if ($codeText -ne '' -and
                            (-not [int]::TryParse($codeText,[ref]$requestedCode) -or $requestedCode -le 0)) {
                            throw 'BAD_RECEIPT_CODE'
                        }
                        if ($series.Length -lt 1 -or $series.Length -gt 100 -or
                            $date.Length -lt 8 -or $date.Length -gt 20 -or $number.Length -gt 100 -or
                            ($requestedCode -eq 0 -and $number.Length -lt 1)) {
                            throw 'BAD_RECEIPT_IDENTITY'
                        }
                        $verifiedByCode=$null
                        if ($requestedCode -gt 0) {
                            $verifiedByCode=Resolve-BCPdcC51ReceiptByCode `
                                -VchCode $requestedCode -VchNo $number -VchSeries $series -VchDate $date `
                                -InstanceId $instanceId -CompanyCode $companyCode
                            if (-not $verifiedByCode.success) { throw 'C51_CODE_IDENTITY_MISMATCH' }
                            $number=[string]$verifiedByCode.vchNo
                        }
                        if ($number -ne '') {
                            # Existing normal Receipt Modify authorization and edit lock.
                            $access=Test-BCPdcC39ReceiptModifyAccess -AuthResult $authResult `
                                -RequireAuth ([bool]$requireAuth) -InstanceId $instanceId -CompanyCode $companyCode `
                                -ReceiptNo $number -Series $series -VoucherDate $date
                        } else {
                            # Read-only metadata ONLY for genuinely numberless receipts.
                            # Conversion/modify remains blocked in C51: the existing
                            # Web Approval lock is NUMBER-based and cannot safely check blanks.
                            $user=([string]$authResult.user.name).Trim()
                            $admin=Test-IsPermissionAdminUser -User $authResult.user
                            $permission=Test-VoucherModifyPermissionForUser -UserName $user -VchType 14 `
                                -IsAdmin:$admin -InstanceId $instanceId -CompanyCode $companyCode
                            $allowRead=($permission.success -and $permission.allowed -and
                                $null -ne $verifiedByCode -and [int]$verifiedByCode.approvalStatus -eq 0)
                            $access=@{allowed=$allowRead;status='C51_NUMBERLESS_RECEIPT_RESTRICTED';httpStatus=403}
                        }
                        if(-not $access.allowed){
                            $result=@{success=$false;readOnly=$true;errorCode=[string]$access.status;error='Receipt Modify access or verified approval status is required.'}
                            $response.StatusCode=[int]$access.httpStatus
                            continue
                        }
                        $resolved=if ($null -ne $verifiedByCode) {
                            @{success=$true;found=$true;vchCode=[int]$verifiedByCode.vchCode}
                        } else {
                            Get-VoucherApprovalStateByIdentity -VchType 14 `
                                -VchNo $number -VchDate $date -VchSeries $series `
                                -InstanceId $instanceId -CompanyCode $companyCode
                        }
                        if (-not $resolved.success -or -not $resolved.found -or
                            [int]$resolved.vchCode -le 0) {
                            $result=@{ success=$false; readOnly=$true; error='Exact Receipt identity could not be resolved.' }
                            $response.StatusCode=409
                        } else {
                            $statusModule=Join-Path $PSScriptRoot 'vouchers\15-pdc-status-readonly.ps1'
                            if (-not (Test-Path -LiteralPath $statusModule -PathType Leaf)) {
                                throw 'PDC_STATUS_MODULE_MISSING'
                            }
                            . $statusModule
                            $native=Get-BCPdcReceiptStatusReadOnly -VchCode ([int]$resolved.vchCode) `
                                -InstanceId $instanceId -CompanyCode $companyCode -IncludeXml $true
                            if (-not $native.success -or
                                [string]$native.data.vchNo -cne $number -or
                                $native.data.status -notin @('PDC','Regular') -or
                                $native.data.xmlConsistent -ne $true) {
                                $result=@{ success=$false; readOnly=$true; error='Native PDC classification/XML verification unavailable or inconsistent.' }
                                $response.StatusCode=409
                            } else {
                                $typ=if ($native.data.status -eq 'PDC') { 'PDC' } else { 'REGULAR' }
                                $pdcDate=if ($typ -eq 'PDC') { [string]$native.data.nativeXml.pdcDate } else { '' }
                                if ($typ -eq 'PDC' -and -not $native.data.nativeXml.pdcDateValid) {
                                    $result=@{ success=$false; readOnly=$true; error='Native PDC Date is invalid.' }
                                    $response.StatusCode=409
                                } else {
                                    $result=@{ success=$true; readOnly=$true; data=@{
                                        vchCode=[int]$resolved.vchCode; vchNo=$number;
                                        voucherDate=[string]$native.data.voucherDate;
                                        type=$typ; pdcDate=$pdcDate
                                    } }
                                }
                            }
                        }
                    } catch {
                        Write-Warning ('[C32 PDC EDIT-METADATA] '+$_.Exception.Message)
                        $result=@{ success=$false; readOnly=$true; error='Unable to verify native Receipt metadata. See Main API log.' }
                        $response.StatusCode=409
                    }
                }

            } elseif ($path -eq "/busy/pdc/create-pilot" -and $method -eq "POST") {
                # C29 gated test-company-only native PDC pilot. Server write flags default OFF.
                # This branch requires explicit create confirmation and authenticated admin.
                # The chosen configured Receipt series is verified by native preflight.
                $confirmHeader=[string]$request.Headers['X-BC-PDC-Create-Confirmation']
                if ($request.ContentLength64 -gt 65536) {
                    $result=@{success=$false;errorCode='C27_BODY_TOO_LARGE'}; $response.StatusCode=413
                } else {
                    try {
                        $raw=Read-RequestBody $request
                        if ([string]::IsNullOrWhiteSpace($raw) -or $raw.Length -gt 65536) {
                            throw 'A single PDC Receipt JSON body is required, max 64 KB.'
                        }
                        $bodyObj=$raw | ConvertFrom-Json -ErrorAction Stop
                        $gate=Test-BCPdcPilotGateC27 -AuthResult $authResult `
                            -RequireAuth ([bool]$requireAuth) -InstanceId $instanceId `
                            -CompanyCode $companyCode -ServiceMode $script:BusyBridgeServiceMode `
                            -ServerWriteFlag ([string]$env:BUSYCLOUD_PDC_PILOT_NATIVE_WRITES) `
                            -OperatorConfirmation $confirmHeader -Data $bodyObj
                        if (-not $gate.allowed) {
                            $result=@{success=$false;saveEnabled=$false;errorCode=$gate.code;
                                error='PDC pilot write refused by server gate.'}
                            $response.StatusCode=403
                        } else {
                            # Never accept a client-supplied creator/audit identity.
                            $bodyObj | Add-Member -MemberType NoteProperty -Name 'bridgeUserName' `
                                -Value ([string]$authResult.user.name) -Force
                            # Read-only builder and bank/party/numbering preflight must pass.
                            $preflight=Test-BCPdcReceiptCreatePreflight -Data $bodyObj `
                                -AuthResult $authResult -InstanceId $instanceId -CompanyCode $companyCode
                            if (-not $preflight.success) {
                                $result=@{success=$false;saveEnabled=$false;errorCode='C27_PREFLIGHT_REJECTED';
                                    error=[string]$preflight.error}
                                $response.StatusCode=400
                            } else {
                                # C29: A durable reservation must exist BEFORE native save.
                                # The key must be a client-owned, stable UUID for this one request.
                                $requestText=([string]$request.Headers['X-BC-PDC-Request-Key']).Trim()
                                $requestUuid=[guid]::Empty
                                if (-not [guid]::TryParse($requestText,[ref]$requestUuid) -or
                                    $requestUuid -eq [guid]::Empty) {
                                    $result=@{success=$false;doNotRetry=$true;errorCode='C29_REQUEST_UUID_REQUIRED';
                                        error='A unique stable X-BC-PDC-Request-Key UUID is required.'}
                                    $response.StatusCode=400
                                } else {
                                    $claim=Invoke-BCPdcCreateAttemptC29 -Mode Claim `
                                        -RequestKey $requestUuid -RawJson $raw `
                                        -ReceiptSeries ([string]$bodyObj.vchSeries) `
                                        -ReceiptNo ([string]$preflight.data.proposedVchNo) `
                                        -InstanceId $instanceId -CompanyCode $companyCode
                                    if (-not $claim.success) {
                                        $result=@{success=$false;doNotRetry=$true;errorCode=[string]$claim.code;
                                            error='PDC creation request already reserved or unavailable. Do not retry with a new key.'}
                                        $response.StatusCode=409
                                    } else {
                                        # The attempt state is committed before the COM call.
                                        $attempt=Invoke-BCPdcCreateAttemptC29 -Mode MarkSaveAttempted `
                                            -RequestKey $requestUuid -RawJson $raw `
                                            -InstanceId $instanceId -CompanyCode $companyCode
                                        if (-not $attempt.success) {
                                            $result=@{success=$false;doNotRetry=$true;errorCode=[string]$attempt.code;
                                                error='Durable pre-save state could not be established. No COM save initiated.'}
                                            $response.StatusCode=409
                                        } else {
                                            # One and only one BUSY native save attempt; no route-level retries.
                                            $result=Create-Voucher -Data $bodyObj -InstanceId $instanceId `
                                                -CompanyCode $companyCode `
                                                -ValidatedPdcDate ([string]$preflight.data.pdcDate) `
                                                -ExpectedPdcVoucherNo ([string]$preflight.data.proposedVchNo)
                                            $result['doNotRetry']=$true
                                            $codeSaved=0
                                            try { $codeSaved=[int]$result.data.vchCode } catch {}
                                            $finalState=if ($result.success -eq $true -and $codeSaved -gt 0) {
                                                'SAVED_VERIFIED'
                                            } else { 'REVIEW_REQUIRED' }
                                            $final=Invoke-BCPdcCreateAttemptC29 -Mode Resolve `
                                                -RequestKey $requestUuid -RawJson $raw `
                                                -FinalState $finalState -ReceiptVchCode $codeSaved `
                                                -InstanceId $instanceId -CompanyCode $companyCode
                                            if (-not $final.success) {
                                                $result['ledgerReviewRequired']=$true
                                                $result['doNotRetry']=$true
                                                Write-Warning '[BC-C29] Ledger resolution failed; NEVER retry the saved voucher.'
                                            }
                                            if ($result.success -eq $true -and $codeSaved -gt 0) {
                                                $observe=Invoke-BCShadowObserveCreatedReceiptC24 `
                                                    -ReceiptVchCode $codeSaved `
                                                    -ExpectedReceiptNo ([string]$result.data.vchNo) `
                                                    -InstanceId $instanceId -CompanyCode $companyCode
                                                if (-not $observe.success) {
                                                    $result['shadowReviewRequired']=$true
                                                    Write-Warning ('[BC-C29] PDC shadow registration requires review: '+[string]$observe.status)
                                                } else {
                                                    $result['shadowStatus']=[string]$observe.status
                                                }
                                            } else { $response.StatusCode=409 }
                                        }
                                    }
                                }
                                # C23.1 pauses TIME_TIER writes; this pilot does not reconcile commission.
                            }
                        }
                    } catch {
                        # Pre-save validation errors only. Create-Voucher handles any
                        # uncertain post-save exception with created/no-retry response.
                        $result=@{success=$false;doNotRetry=$true;errorCode='C27_PILOT_REVIEW_REQUIRED';
                            error='PDC pilot request refused or outcome needs manual review.'}
                        $response.StatusCode=409
                        Write-Warning ('[BC-C27 PILOT] '+$_.Exception.Message)
                    }
                }

            } elseif ($path -eq "/busy/pdc/convert" -and $method -eq "POST") {
                # C39: SINGLE-ACTION Receipt Modify conversion. No new approval role.
                # Test fiscal Comp0005 ONLY. The editor click is the realization
                # action; C30 records the verified native conversion time, not due date.
                # Never reuse the generic Receipt Modify serialization path.
                if($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                   $null -eq $authResult -or $null -eq $authResult.user -or
                   $instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005'){
                    $result=@{success=$false;errorCode='C39_TEST_COMPANY_LOGIN_REQUIRED'}
                    $response.StatusCode=403
                } else {
                    $previousNativeGate = [bool]$script:BCPdcC11NativeSaveEnabled
                    try {
                        if($request.ContentLength64 -gt 4096){throw 'C39_REQUEST_TOO_LARGE'}
                        $obj=Read-RequestBody $request | ConvertFrom-Json -ErrorAction Stop
                        $vchNo=([string]$obj.receiptNo).Trim()
                        $series=([string]$obj.vchSeries).Trim()
                        $date=([string]$obj.vchDate).Trim()
                        $code=0
                        if(-not [int]::TryParse([string]$obj.receiptVchCode,[ref]$code) -or $code -le 0 -or
                           $vchNo.Length -lt 1 -or $vchNo.Length -gt 100 -or
                           $series.Length -lt 1 -or $series.Length -gt 100 -or
                           $date -cnotmatch '^\d{2}-\d{2}-\d{4}$') {throw 'C39_BAD_RECEIPT_IDENTITY'}
                        $access=Test-BCPdcC39ReceiptModifyAccess -AuthResult $authResult `
                          -RequireAuth ([bool]$requireAuth) -InstanceId $instanceId -CompanyCode $companyCode `
                          -ReceiptNo $vchNo -Series $series -VoucherDate $date
                        if(-not $access.allowed){
                            $result=@{success=$false;errorCode=[string]$access.status}
                            $response.StatusCode=[int]$access.httpStatus
                        } else {
                            $identity=Get-VoucherApprovalStateByIdentity -VchType 14 -VchNo $vchNo `
                              -VchDate $date -VchSeries $series -InstanceId $instanceId -CompanyCode $companyCode
                            if(-not $identity.success -or -not $identity.found -or [int]$identity.vchCode -ne $code){
                                $result=@{success=$false;errorCode='C39_EXACT_NATIVE_IDENTITY_CHANGED';doNotRetry=$true}
                                $response.StatusCode=409
                            } else {
                                $preview=Invoke-BCPdcC30ConvertAndRegister -Mode Preview `
                                  -VchCode $code -VchNo $vchNo -InstanceId $instanceId -CompanyCode $companyCode `
                                  -Actor ([string]$access.actor)
                                if(-not $preview.success -or -not $preview.readOnly -or
                                   [bool]$preview.nativeSavePerformed -or
                                   [string]$preview.sourceSha256 -cnotmatch '^[a-f0-9]{64}$'){
                                    $result=@{success=$false;errorCode='C39_NATIVE_CONVERSION_PREVIEW_REFUSED';
                                      nativeStatus=[string]$preview.status;doNotRetry=$true}
                                    $response.StatusCode=409
                                } else {
                                    # The same authenticated Receipt Modify request itself
                                    # is the authorization. C11's native gate remains OFF
                                    # for every other route and is restored even on failure.
                                    $oldSaveGate=[bool]$script:BCPdcC11NativeSaveEnabled
                                    try {
                                        $script:BCPdcC11NativeSaveEnabled=$true
                                        $converted=Invoke-BCPdcC30ConvertAndRegister -Mode Commit `
                                          -VchCode $code -VchNo $vchNo `
                                          -ExpectedSha256 ([string]$preview.sourceSha256) `
                                          -ExplicitConfirmation ('CONVERT-'+$code+'-'+$vchNo) `
                                          -InstanceId $instanceId -CompanyCode $companyCode -Actor ([string]$access.actor)
                                    } finally {
                                        $script:BCPdcC11NativeSaveEnabled=$oldSaveGate
                                    }
                                    if(-not $converted.success){
                                        # The durable attempt ledger owns uncertain outcomes.
                                        # NEVER call native COM again from this request.
                                        $result=@{success=$false;errorCode='C39_NATIVE_CONVERSION_REVIEW';
                                          status=[string]$converted.status;doNotRetry=$true;
                                          nativeConversionSucceeded=[bool]$converted.nativeConversionSucceeded}
                                        $response.StatusCode=409
                                    } else {
                                        $commissionResults=@()
                                        $commissionStatus='NO_LINKED_SALE'
                                        $sqlctx=$null
                                        try {
                                            $sqlctx=Open-BCCommissionContext -InstanceId $instanceId -CompanyCode $companyCode
                                            if(-not $sqlctx -or [int]$sqlctx.dbType -ne 1 -or
                                               [string]$sqlctx.database -cne 'BusyComp0005_db12026'){
                                                throw 'C39_WRONG_FISCAL_DATABASE'
                                            }
                                            # Discover linked Sales ONLY from native fiscal bill references.
                                            $linked=@(Get-BCCommissionRows -Context $sqlctx -Sql @'
SELECT DISTINCT S.VchCode AS SaleVchCode
FROM dbo.Tran3 R
JOIN dbo.Tran3 S ON S.RefCode=R.RefCode AND S.MasterCode1=R.MasterCode1
WHERE R.VchCode=@p0 AND R.VchType=14 AND R.RecType=1 AND R.Method IN (2,3)
 AND S.VchType=9 AND S.RecType=1 AND S.Method=1
'@ -Values @($code))
                                            if($linked.Count -gt 0){$commissionStatus='REVIEW'}
                                            foreach($ref in $linked){
                                                $saleCode=[int]$ref.SaleVchCode
                                                if($saleCode -le 0){throw 'C39_INVALID_LINKED_SALE'}
                                                $plan=Invoke-BCPdcC30CommissionForSale -Mode Preview -SaleVchCode $saleCode `
                                                  -ConvertedReceiptVchCode $code -InstanceId $instanceId -CompanyCode $companyCode `
                                                  -Actor ([string]$access.actor)
                                                if(-not $plan.success -or [string]$plan.status -cne 'C30_PLAN_READY'){
                                                    $commissionResults+=@{saleVchCode=$saleCode;status='REVIEW';reason=[string]$plan.status}
                                                    continue
                                                }
                                                if([int]$plan.newInstallmentCount -eq 0){
                                                    $commissionResults+=@{saleVchCode=$saleCode;status='ALREADY_EARNED';newInstallments=0}
                                                    continue
                                                }
                                                # Scoped server-only capability. This cannot be set
                                                # by a user header, token field, or another API route.
                                                try {
                                                    $script:BCPdcC39AutoReceiptCode=$code
                                                    $script:BCPdcC39AutoSaleCode=$saleCode
                                                    $commit=Invoke-BCPdcC30CommissionForSale -Mode Commit -SaleVchCode $saleCode `
                                                      -ConvertedReceiptVchCode $code -InstanceId $instanceId -CompanyCode $companyCode `
                                                      -Actor ([string]$access.actor)
                                                } finally {
                                                    $script:BCPdcC39AutoReceiptCode=0
                                                    $script:BCPdcC39AutoSaleCode=0
                                                }
                                                if(-not $commit.success -or [string]$commit.status -cne 'C30_SCOPED_INSTALLMENTS_COMMITTED'){
                                                    $commissionResults+=@{saleVchCode=$saleCode;status='REVIEW';reason=[string]$commit.status}
                                                    continue
                                                }
                                                $duplicate=Invoke-BCPdcC30CommissionForSale -Mode Preview -SaleVchCode $saleCode `
                                                  -ConvertedReceiptVchCode $code -InstanceId $instanceId -CompanyCode $companyCode `
                                                  -Actor ([string]$access.actor)
                                                if(-not $duplicate.success -or [int]$duplicate.newInstallmentCount -ne 0){
                                                    $commissionResults+=@{saleVchCode=$saleCode;status='REVIEW';reason='POST_COMMIT_CHECK_REQUIRED'}
                                                } else {
                                                    $commissionResults+=@{saleVchCode=$saleCode;status='EARNED';
                                                      newInstallments=[int]$commit.created;amount=[decimal]$commit.commissionPreview}
                                                }
                                            }
                                            if($commissionResults.Count -gt 0){
                                                $bad=@($commissionResults|Where-Object {$_.status -eq 'REVIEW'})
                                                if($bad.Count -eq 0){
                                                    $earned=@($commissionResults|Where-Object {$_.status -eq 'EARNED'})
                                                    $commissionStatus=if($earned.Count -gt 0){'EARNED'}else{'ALREADY_EARNED'}
                                                }
                                            }
                                        } catch {
                                            $commissionResults+=@{status='REVIEW';reason='COMMISSION_DISCOVERY_OR_PROCESSING_ERROR'}
                                            $commissionStatus='REVIEW'
                                            Write-Warning ('[C39 post-conversion commission] '+$_.Exception.GetType().Name)
                                        } finally {
                                            $script:BCPdcC39AutoReceiptCode=0
                                            $script:BCPdcC39AutoSaleCode=0
                                            if($sqlctx){Close-WebApprovalDbContext -Context $sqlctx}
                                        }
                                        # Native conversion has ALREADY succeeded. Reply success;
                                        # commission review is NOT a reason to repeat conversion.
                                        $newInstallments=0
                                        foreach($cr in $commissionResults){
                                            if([string]$cr.status -ceq 'EARNED'){$newInstallments += [int]$cr.newInstallments}
                                        }
                                        $result=@{success=$true;converted=$true;vchNo=$vchNo;receiptVchCode=$code;
                                          effectiveSettlementDate=[string]$converted.effectiveSettlementDate;
                                          status='C39_CONVERTED_AND_REGISTERED';doNotRetry=$true;
                                          commission=@{status=$commissionStatus;details=@($commissionResults);
                                            newInstallments=$newInstallments}}
                                    }
                                }
                            }
                        }
                    } catch {
                        $result=@{success=$false;errorCode='C39_CONVERSION_REQUEST_REVIEW';doNotRetry=$true}
                        $response.StatusCode=409
                        Write-Warning ('[C39 conversion] '+$_.Exception.Message)
                    } finally {
                        $script:BCPdcC11NativeSaveEnabled=$previousNativeGate
                        $script:BCPdcC39AutoReceiptCode=0
                        $script:BCPdcC39AutoSaleCode=0
                    }
                }

            } elseif ($path -eq "/busy/pdc/convert-test" -and $method -eq "POST") {
                # C30 test-company-only controlled conversion. No native save unless private server gate set.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user) -or
                    $instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005') {
                    $result=@{success=$false;errorCode='C30_ADMIN_TEST_SCOPE_REQUIRED'}
                    $response.StatusCode=403
                } else {
                    try {
                        if($request.ContentLength64 -gt 8192){throw 'CONVERSION_BODY_TOO_LARGE'}
                        $obj=Read-RequestBody $request | ConvertFrom-Json -ErrorAction Stop
                        $code=0
                        if(-not [int]::TryParse([string]$obj.receiptVchCode,[ref]$code) -or $code -le 0){throw 'BAD_RECEIPT_CODE'}
                        $number=([string]$obj.receiptNo).Trim()
                        if($number.Length -lt 1 -or $number.Length -gt 100){throw 'BAD_RECEIPT_NUMBER'}
                        $mode=if(([string]$obj.mode) -ceq 'Commit'){'Commit'}else{'Preview'}
                        if($mode -eq 'Commit' -and [string]$env:BUSYCLOUD_PDC_C30_CONVERSION_WRITES -cne 'I_ENABLE_TEST_PDC_CONVERSION'){
                            $result=@{success=$false;errorCode='C30_CONVERSION_GATE_DISABLED'};$response.StatusCode=403
                        } else {
                            $result=Invoke-BCPdcC30ConvertAndRegister -Mode $mode -VchCode $code -VchNo $number `
                                -ExpectedSha256 ([string]$obj.sourceSha256) `
                                -ExplicitConfirmation ([string]$request.Headers['X-BC-PDC-Convert-Confirmation']) `
                                -InstanceId $instanceId -CompanyCode $companyCode -Actor ([string]$authResult.user.name)
                            if(-not $result.success){$response.StatusCode=409}
                        }
                    } catch {
                        $result=@{success=$false;errorCode='C30_CONVERSION_REQUEST_REJECTED';doNotRetry=$true}
                        $response.StatusCode=400
                    }
                }

            } elseif ($path -eq "/busy/pdc/finalize-registration-test" -and $method -eq "POST") {
                # C30: replays stored native conversion evidence; no SaveVchFromXML.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user) -or
                    $instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005' -or
                    [string]$env:BUSYCLOUD_PDC_C30_REGISTRATION_WRITES -cne 'I_ENABLE_TEST_PDC_REGISTRATION') {
                    $result=@{success=$false;errorCode='C30_REGISTRATION_GATE_DISABLED'};$response.StatusCode=403
                } else {
                    try {
                        if($request.ContentLength64 -gt 2048){throw 'BODY_TOO_LARGE'}
                        $obj=Read-RequestBody $request | ConvertFrom-Json -ErrorAction Stop
                        $code=0
                        if(-not [int]::TryParse([string]$obj.receiptVchCode,[ref]$code) -or $code -le 0){throw 'BAD_CODE'}
                        $num=([string]$obj.receiptNo).Trim()
                        if([string]$request.Headers['X-BC-PDC-Register-Confirmation'] -cne ('REGISTER_C30_RECEIPT_'+$code+'_'+$num)){
                            throw 'REGISTER_CONFIRMATION_REQUIRED'
                        }
                        $result=Invoke-BCPdcC30FinalizeStoredConversion -VchCode $code -VchNo $num `
                           -InstanceId $instanceId -CompanyCode $companyCode -Actor ([string]$authResult.user.name)
                        if(-not $result.success){$response.StatusCode=409}
                    } catch {
                        $result=@{success=$false;errorCode='C30_REGISTER_REQUEST_REFUSED'};$response.StatusCode=400
                    }
                }

            } elseif ($path -eq "/busy/pdc/commission-test" -and $method -eq "POST") {
                # C30 explicit single-Sale commission, global C23.1 interlock stays active.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user) -or
                    $instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005') {
                    $result=@{success=$false;errorCode='C30_ADMIN_TEST_SCOPE_REQUIRED'};$response.StatusCode=403
                } else {
                    try {
                        if($request.ContentLength64 -gt 8192){throw 'COMMISSION_BODY_TOO_LARGE'}
                        $obj=Read-RequestBody $request | ConvertFrom-Json -ErrorAction Stop
                        $sale=0;$receipt=0
                        if(-not [int]::TryParse([string]$obj.saleVchCode,[ref]$sale) -or $sale -le 0 -or
                           -not [int]::TryParse([string]$obj.convertedReceiptVchCode,[ref]$receipt) -or $receipt -le 0){throw 'BAD_VOUCHER_CODES'}
                        $mode=if(([string]$obj.mode) -ceq 'Commit'){'Commit'}else{'Preview'}
                        $result=Invoke-BCPdcC30CommissionForSale -SaleVchCode $sale `
                            -ConvertedReceiptVchCode $receipt -Mode $mode `
                            -Consent ([string]$request.Headers['X-BC-PDC-Commission-Confirmation']) `
                            -InstanceId $instanceId -CompanyCode $companyCode -Actor ([string]$authResult.user.name)
                        if(-not $result.success){$response.StatusCode=409}
                    } catch {
                        $result=@{success=$false;errorCode='C30_COMMISSION_REQUEST_REJECTED'};$response.StatusCode=400
                    }
                }

            } elseif ($path -eq "/busy/pdc/create-preflight" -and $method -eq "POST") {
                # BUSYCLOUD_PDC_STAGE_C2_PREFLIGHT_V1: READ-ONLY simulation.
                # No native save, no Web Approval action, no commission or DB write.
                if ($script:BusyBridgeServiceMode -eq 'Reports' -or -not $requireAuth -or
                    $null -eq $authResult -or $null -eq $authResult.user -or
                    -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result = @{success=$false;readOnly=$true;error='Authenticated BUSY Super Admin on Main API required.'}
                    $response.StatusCode = 403
                } elseif ($instanceId -ine 'instance_2' -or $companyCode -ine 'Comp0005') {
                    $result = @{success=$false;readOnly=$true;error='Only instance_2/Comp0005 is enabled for PDC preflight.'}
                    $response.StatusCode = 403
                } else {
                    $transformPath=Join-Path $PSScriptRoot 'vouchers\16-pdc-create-xml-preview.ps1'
                    $preflightPath=Join-Path $PSScriptRoot 'vouchers\17-pdc-create-preflight.ps1'
                    if(-not (Test-Path -LiteralPath $transformPath) -or -not (Test-Path -LiteralPath $preflightPath)) {
                        $result=@{success=$false;readOnly=$true;error='PDC Stage C2 preflight components are missing.'}
                        $response.StatusCode=503
                    } else {
                        try {
                            $bodyText=Read-RequestBody $request
                            if([string]::IsNullOrWhiteSpace($bodyText) -or $bodyText.Length -gt 65536) {
                                throw 'A PDC Receipt request of at most 64 KB is required.'
                            }
                            $bodyObj=$bodyText | ConvertFrom-Json -ErrorAction Stop
                            . $transformPath
                            . $preflightPath
                            $result=Test-BCPdcReceiptCreatePreflight -Data $bodyObj -AuthResult $authResult -InstanceId $instanceId -CompanyCode $companyCode
                            if(-not $result.success){$response.StatusCode=400}
                        } catch {
                            $result=@{success=$false;readOnly=$true;saveEnabled=$false;error=$_.Exception.Message}
                            $response.StatusCode=400
                        }
                    }
                }

            } elseif ($path -eq "/busy/account-voucher/detail" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $vchNo = Get-QueryStringValue $request.QueryString "vchNo" ""
                if ($vchNo -eq "") { $vchNo = Get-QueryStringValue $request.QueryString "params[vchNo]" "" }

                $vchSeries = Get-QueryStringValue $request.QueryString "vchSeries" "Main"
                if ($vchSeries -eq "Main" -or $vchSeries -eq "") {
                    $pSeries = Get-QueryStringValue $request.QueryString "params[vchSeries]" ""
                    if ($pSeries -ne "") { $vchSeries = $pSeries }
                }

                $vchDate = Get-QueryStringValue $request.QueryString "vchDate" ""
                if ($vchDate -eq "") { $vchDate = Get-QueryStringValue $request.QueryString "params[vchDate]" "" }

                # C51: a blank visible number is valid only with a positive
                # internal code on the isolated Receipt test company.
                $codeString=Get-QueryStringValue $request.QueryString 'vchCode' ''
                $requestedCode=0
                $codeSupplied=([string]$codeString -ne '')
                $validCode=(-not $codeSupplied -or
                    ([int]::TryParse([string]$codeString,[ref]$requestedCode) -and $requestedCode -gt 0))
                $codeAllowed=($requestedCode -eq 0 -or
                    ([int]$vchTypeStr -eq 14 -and $instanceId -ieq 'instance_2' -and $companyCode -ieq 'Comp0005'))
                if (-not $vchTypeStr -or $vchDate -eq '' -or -not $validCode -or
                    -not $codeAllowed -or ($vchNo -eq '' -and $requestedCode -le 0)) {
                    $result = @{success=$false; error='Exact voucher identity requires number, or a verified test Receipt VchCode.'}; $response.StatusCode=400
                } else {
                    $result = Get-AccountVoucherDetail `
                        -VchType     ([int]$vchTypeStr) `
                        -VchNo       $vchNo `
                        -VchSeries   $vchSeries `
                        -VchDate     $vchDate `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode -RequestedVchCode $requestedCode
                }

            # --- VOUCHER WORKFLOW (ORDERS & RETURNS) ---
            } elseif ($path -eq "/busy/pending-orders" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $party      = Get-QueryStringValue $request.QueryString "party" ""
                if ($party -eq "") { $party = Get-QueryStringValue $request.QueryString "params[party]" "" }

                if (-not $vchTypeStr -or $party -eq "") {
                    $result = @{ success=$true; count=0; data=@() }
                } else {
                    $result = Get-PendingOrders `
                        -VchType     ([int]$vchTypeStr) `
                        -Party       $party `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/pending-challans" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $party      = Get-QueryStringValue $request.QueryString "party" ""
                if ($party -eq "") { $party = Get-QueryStringValue $request.QueryString "params[party]" "" }

                if (-not $vchTypeStr -or $party -eq "") {
                    $result = @{ success=$true; count=0; data=@() }
                } else {
                    $result = Get-PendingChallans `
                        -VchType     ([int]$vchTypeStr) `
                        -Party       $party `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/search-for-return" -and $method -eq "GET") {
                # Used by:
                #   - Sale/Purchase return original-voucher search
                #   - Receipt F11 pending bills
                #   - Payment F11 pending bills
                #
                # Supported parent voucher types:
                #   2  = Purchase
                #   3  = Sale Return
                #   9  = Sale
                #   10 = Purchase Return

                $vchTypeStr = Get-QueryStringValue $request.QueryString "vchType" ""
                if ($vchTypeStr -eq "") {
                    $vchTypeStr = Get-QueryStringValue $request.QueryString "params[vchType]" ""
                }

                $parsedVchType = 0
                $validVchType = $false

                if (-not [string]::IsNullOrWhiteSpace($vchTypeStr)) {
                    $validVchType = [int]::TryParse(
                        $vchTypeStr.ToString(),
                        [ref]$parsedVchType
                    )
                }

                if (-not $validVchType -or $parsedVchType -notin @(2, 3, 9, 10)) {
                    $result = @{
                        success = $false
                        error   = "A valid vchType is required. Supported values are 2, 3, 9, and 10."
                        count   = 0
                        data    = @()
                    }
                    $response.StatusCode = 400
                } else {
                    $vchNoVal = Get-QueryStringValue $request.QueryString "vchNo" ""
                    if ($vchNoVal -eq "") {
                        $vchNoVal = Get-QueryStringValue $request.QueryString "params[vchNo]" ""
                    }

                    $partyVal = Get-QueryStringValue $request.QueryString "party" ""
                    if ($partyVal -eq "") {
                        $partyVal = Get-QueryStringValue $request.QueryString "params[party]" ""
                    }

                    $fromVal = Get-QueryStringValue $request.QueryString "from" ""
                    if ($fromVal -eq "") {
                        $fromVal = Get-QueryStringValue $request.QueryString "params[from]" ""
                    }

                    $toVal = Get-QueryStringValue $request.QueryString "to" ""
                    if ($toVal -eq "") {
                        $toVal = Get-QueryStringValue $request.QueryString "params[to]" ""
                    }

                    # Return the complete enriched result from Search-OriginalVouchers.
                    # The response includes:
                    #   transactionType
                    #   parentAmount
                    #   saleReturnedAmount
                    #   purchaseReturnedAmount
                    #   alreadyReceivedAmount
                    #   alreadyPaidAmount
                    #   pendingAmount
                    #   totalAmt / returnedAmt / netAmt compatibility fields
                    $result = Search-OriginalVouchers `
                        -VchType     $parsedVchType `
                        -VchNo       $vchNoVal `
                        -Party       $partyVal `
                        -FromDate    $fromVal `
                        -ToDate      $toVal `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode

                    if ($null -eq $result) {
                        $result = @{
                            success = $false
                            error   = "Search-OriginalVouchers returned no response."
                            count   = 0
                            data    = @()
                        }
                        $response.StatusCode = 500
                    }
                    elseif ($result.success -eq $false) {
                        $response.StatusCode = 500
                    }
                    else {
                        # Ensure predictable response structure without removing
                        # any of the enriched fields returned by vouchers.ps1.
                        if ($null -eq $result.data) {
                            $result.data = @()
                        }

                        if ($null -eq $result.count) {
                            $result.count = @($result.data).Count
                        }
                    }
                }

            } elseif ($path -eq "/busy/return-history" -and $method -eq "GET") {
                $vchTypeStr  = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $vchCodeStr  = $request.QueryString["vchCode"]
                if (-not $vchCodeStr) { $vchCodeStr = $request.QueryString["params[vchCode]"] }

                if (-not $vchTypeStr -or -not $vchCodeStr) {
                    $result = @{ success=$true; count=0; data=@() }
                } else {
                    $result = Get-ReturnHistory `
                        -OrigVchType  ([int]$vchTypeStr) `
                        -OrigVchCode  ([int]$vchCodeStr) `
                        -InstanceId   $instanceId `
                        -CompanyCode  $companyCode
                }

            # ── DATABASE PERSISTENCE ENDPOINTS ──
            } elseif ($path -eq "/busy/column-config" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $deviceTypeStr = $request.QueryString["deviceType"]
                if (-not $deviceTypeStr) { $deviceTypeStr = $request.QueryString["params[deviceType]"] }

                if (-not $vchTypeStr -or $null -eq $deviceTypeStr) {
                    $result = @{ success = $false; error = "vchType and deviceType required" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-ColumnConfig -VchType ([int]$vchTypeStr) -DeviceType ([int]$deviceTypeStr) -InstanceId $instanceId -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/column-config" -and $method -eq "POST") {
                if (-not $requireAuth -or $null -eq $authResult -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $response.StatusCode = 403
                    $result = @{ success = $false; error = "Only a BUSY Super Admin can update voucher UI settings." }
                } else {
                    $rawColumnBody = Read-RequestBody $request
                    if ([string]::IsNullOrWhiteSpace($rawColumnBody)) {
                        $response.StatusCode = 400
                        $result = @{ success = $false; error = "Voucher UI settings body required." }
                    } else {
                        try {
                            $data = $rawColumnBody | ConvertFrom-Json -ErrorAction Stop
                            if ([int]$data.vch_type -le 0 -or ([int]$data.device_type -notin @(0, 1))) {
                                $response.StatusCode = 400
                                $result = @{ success = $false; error = "Valid voucher type and device_type (0 or 1) required." }
                            } else {
                                $result = Save-ColumnConfig -Data $data -InstanceId $instanceId -CompanyCode $companyCode
                            }
                        } catch {
                            $response.StatusCode = 400
                            $result = @{ success = $false; error = "Invalid voucher settings payload." }
                        }
                    }
                }

            # --- SALESMAN TRANSACTION LOCATION POLICY (AUTHENTICATED USER) ---
            # Safe minimal endpoint used by voucher-entry screens. A user with
            # Sales Workflow role SALESMAN must provide GPS for every new ONLINE
            # voucher, regardless of NONE / BUSY / WEB / BOTH approval mode.
            } elseif ($path -eq "/busy/web-approval/submission-policy" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $vchTypeText = Get-QueryStringValue $request.QueryString "vchType" ""
                    if ([string]::IsNullOrWhiteSpace($vchTypeText)) {
                        $vchTypeText = Get-QueryStringValue $request.QueryString "params[vchType]" ""
                    }

                    $policyVchType = 0
                    [void][int]::TryParse([string]$vchTypeText, [ref]$policyVchType)

                    if ($policyVchType -le 0) {
                        $result = @{ success=$false; error="vchType is required." }
                        $response.StatusCode = 400
                    }
                    else {
                        $requester = ([string]$authResult.user.name).Trim()
                        $roleResult = Get-WebApprovalUserRole `
                            -UserName $requester `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode

                        if (-not $roleResult.success) {
                            $result = @{
                                success = $false
                                error = if ($roleResult.error) { [string]$roleResult.error } else { "Could not read Sales Workflow role." }
                            }
                            $response.StatusCode = 500
                        }
                        else {
                            $modeResult = Get-SalesTrackingApprovalMode `
                                -VchType $policyVchType `
                                -InstanceId $instanceId `
                                -CompanyCode $companyCode

                            if (-not $modeResult.success) {
                                $result = @{ success=$false; error=$modeResult.error }
                                $response.StatusCode = 500
                            }
                            else {
                                $role = 0
                                try { $role = [int]$roleResult.data.role } catch {}
                                $isSalesman = ($role -eq $script:WebApprovalRoleSalesman)

                                $trackableSalesVoucher = Test-WebApprovalSupportedVoucherType -VchType $policyVchType
                                $result = @{
                                    success = $true
                                    data = @{
                                        vchType = $policyVchType
                                        approvalMode = [string]$modeResult.data.approvalMode
                                        approvalModeValue = [int]$modeResult.data.approvalModeValue
                                        webApprovalRequired = [bool]$modeResult.data.webApprovalRequired
                                        salesmanSubmission = [bool]$isSalesman
                                        locationRequired = [bool]($isSalesman -and $trackableSalesVoucher)
                                        # Accuracy is informational for transaction submissions.
                                        # Route breadcrumbs still enforce their separate 100m policy.
                                        maxAccuracyMetres = 0
                                        accuracyBlocksSubmission = $false
                                    }
                                }
                            }
                        }
                    }
                }

            # E19F1: authenticated read-only Sale policy for automatic offline
            # preparation and status display. NEVER accepts browser company IDs.
            } elseif ($path -eq "/busy/offline/approval-policy" -and $method -eq "GET") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)) {
                    $result = @{success=$false;errorCode='AUTH_REQUIRED';error='Log in to read the Sale approval policy.'}
                    $response.StatusCode = 401
                }
                elseif (-not (Get-Command Get-OfflineSaleApprovalPolicyE19F1 -CommandType Function -ErrorAction SilentlyContinue)) {
                    $result = @{success=$false;errorCode='OFFLINE_APPROVAL_MODULE_UNAVAILABLE';error='Sale policy reader is not loaded.'}
                    $response.StatusCode = 503
                }
                else {
                    $policy = Get-OfflineSaleApprovalPolicyE19F1 -InstanceId ([string]$instanceId) -CompanyCode ([string]$companyCode)
                    if (-not $policy.success) {
                        $result = $policy
                        $response.StatusCode = [int]$policy.httpStatus
                    }
                    else {
                        $result = @{success=$true;data=$policy}
                    }
                }

            # --- BUSYCLOUD VOUCHER APPROVAL CONFIGURATION (ADMIN) ---
            } elseif ($path -eq "/busy/voucher-approval-config" -and $method -eq "GET") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result = @{ success=$false; error="Super User permission is required." }
                    $response.StatusCode = 403
                } else {
                    $vchTypeStr = Get-QueryStringValue $request.QueryString "vchType" ""
                    if ([string]::IsNullOrWhiteSpace($vchTypeStr)) { $vchTypeStr = Get-QueryStringValue $request.QueryString "params[vchType]" "" }
                    $approvalVchType = 0
                    [void][int]::TryParse([string]$vchTypeStr, [ref]$approvalVchType)
                    if ($approvalVchType -le 0) {
                        $result = @{ success=$false; error="vchType is required." }
                        $response.StatusCode = 400
                    } else {
                        $result = Get-VoucherApprovalConfig -VchType $approvalVchType -InstanceId $instanceId -CompanyCode $companyCode
                        if ($result.success -eq $false) { $response.StatusCode = 400 }
                    }
                }

            } elseif ($path -eq "/busy/voucher-approval-config" -and $method -eq "POST") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    $result = @{ success=$false; error="Super User permission is required." }
                    $response.StatusCode = 403
                } else {
                    $data = Read-RequestBody $request | ConvertFrom-Json
                    $result = Save-VoucherApprovalConfig -Data $data -InstanceId $instanceId -CompanyCode $companyCode
                    if ($result.success -eq $false) { $response.StatusCode = 400 }
                }

            # --- APPROVAL INBOX / APPROVED LIST / BUSYCLOUD HISTORY ---
            } elseif ($path -eq "/busy/voucher-approvals" -and $method -eq "GET") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                } else {
                    $statusFilter = Get-QueryStringValue $request.QueryString "status" "pending"
                    $typeStr = Get-QueryStringValue $request.QueryString "vchType" ""
                    $searchText = Get-QueryStringValue $request.QueryString "search" ""
                    $fromDate = Get-QueryStringValue $request.QueryString "from" ""
                    $toDate = Get-QueryStringValue $request.QueryString "to" ""
                    $pageStr = Get-QueryStringValue $request.QueryString "page" "1"
                    $pageSizeStr = Get-QueryStringValue $request.QueryString "pageSize" "50"

                    # Backward-compatible support for older axios/query wrappers.
                    if ([string]::IsNullOrWhiteSpace($statusFilter)) { $statusFilter = Get-QueryStringValue $request.QueryString "params[status]" "pending" }
                    if ([string]::IsNullOrWhiteSpace($typeStr)) { $typeStr = Get-QueryStringValue $request.QueryString "params[vchType]" "" }
                    if ([string]::IsNullOrWhiteSpace($searchText)) { $searchText = Get-QueryStringValue $request.QueryString "params[search]" "" }
                    if ([string]::IsNullOrWhiteSpace($fromDate)) { $fromDate = Get-QueryStringValue $request.QueryString "params[from]" "" }
                    if ([string]::IsNullOrWhiteSpace($toDate)) { $toDate = Get-QueryStringValue $request.QueryString "params[to]" "" }
                    if ([string]::IsNullOrWhiteSpace($pageStr)) { $pageStr = Get-QueryStringValue $request.QueryString "params[page]" "1" }
                    if ([string]::IsNullOrWhiteSpace($pageSizeStr)) { $pageSizeStr = Get-QueryStringValue $request.QueryString "params[pageSize]" "50" }

                    $listType = 0; $page = 1; $pageSize = 50
                    if ($typeStr) { [void][int]::TryParse([string]$typeStr, [ref]$listType) }
                    if ($pageStr) { [void][int]::TryParse([string]$pageStr, [ref]$page) }
                    if ([string]$pageSizeStr -ieq "all") {
                        $pageSize = 0
                    } else {
                        [void][int]::TryParse([string]$pageSizeStr, [ref]$pageSize)
                    }
                    if ($page -lt 1) { $page = 1 }
                    if ($pageSize -notin @(0,50,100,200,300,500)) { $pageSize = 50 }

                    $isApprovalAdmin = Test-IsPermissionAdminUser -User $authResult.user

                    $result = Get-VoucherApprovalQueue `
                        -UserName ([string]$authResult.user.name) `
                        -IsAdmin:$isApprovalAdmin `
                        -Status $statusFilter `
                        -VchType $listType `
                        -Search ([string]$searchText) `
                        -FromDate ([string]$fromDate) `
                        -ToDate ([string]$toDate) `
                        -Page $page `
                        -PageSize $pageSize `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) { $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 } }
                }

            } elseif ($path -eq "/busy/voucher/approve" -and $method -eq "POST") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                } else {
                    $data = Read-RequestBody $request | ConvertFrom-Json
                    $vchCode = 0
                    [void][int]::TryParse([string]$data.vchCode, [ref]$vchCode)
                    $isApprovalAdmin = Test-IsPermissionAdminUser -User $authResult.user
                    $result = Approve-Voucher `
                        -VchCode $vchCode `
                        -UserName ([string]$authResult.user.name) `
                        -IsAdmin:$isApprovalAdmin `
                        -Remarks ([string]$data.remarks) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    if ($result.success -eq $false) { $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 } }
                    elseif($vchCode -gt 0) {
                        try {
                            $cr=Invoke-BCCommissionAfterVoucherSaved -VchCode $vchCode -InstanceId $instanceId -CompanyCode $companyCode -Actor 'busy-approval'
                            if(-not $cr.success){Write-Warning ('Commission approval reconcile: '+$cr.error)}
                        } catch {Write-Warning ('Commission approval reconcile exception: '+$_.Exception.Message)}
                    }
                }

            } elseif ($path -eq "/busy/voucher/unapprove" -and $method -eq "POST") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                } else {
                    $data = Read-RequestBody $request | ConvertFrom-Json
                    $vchCode = 0
                    [void][int]::TryParse([string]$data.vchCode, [ref]$vchCode)
                    $isApprovalAdmin = Test-IsPermissionAdminUser -User $authResult.user
                    $result = Unapprove-Voucher `
                        -VchCode $vchCode `
                        -UserName ([string]$authResult.user.name) `
                        -IsAdmin:$isApprovalAdmin `
                        -Reason ([string]$data.reason) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    if ($result.success -eq $false) { $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 } }
                }


            # --- VOUCHER NUMBERING ADMIN CONFIGURATION ---
            } elseif ($path -eq "/busy/voucher-numbering-admin" -and $method -eq "GET") {
                $vchTypeStr = Get-QueryStringValue $request.QueryString "vchType" ""
                if ([string]::IsNullOrWhiteSpace($vchTypeStr)) {
                    $vchTypeStr = Get-QueryStringValue $request.QueryString "params[vchType]" ""
                }

                $seriesName = Get-QueryStringValue $request.QueryString "seriesName" ""
                if ([string]::IsNullOrWhiteSpace($seriesName)) {
                    $seriesName = Get-QueryStringValue $request.QueryString "params[seriesName]" ""
                }

                $voucherDate = Get-QueryStringValue $request.QueryString "voucherDate" ""
                if ([string]::IsNullOrWhiteSpace($voucherDate)) {
                    $voucherDate = Get-QueryStringValue $request.QueryString "params[voucherDate]" ""
                }

                if (
                    [string]::IsNullOrWhiteSpace($vchTypeStr) -or
                    [string]::IsNullOrWhiteSpace($seriesName)
                ) {
                    $result = @{
                        success = $false
                        error   = "vchType and seriesName are required"
                    }
                    $response.StatusCode = 400
                }
                elseif (
                    -not [string]::IsNullOrWhiteSpace($voucherDate) -and
                    -not (
                        $voucherDate -match '^\d{4}-\d{2}-\d{2}$' -or
                        $voucherDate -match '^\d{2}-\d{2}-\d{4}$'
                    )
                ) {
                    $result = @{
                        success = $false
                        error   = "voucherDate must use yyyy-MM-dd or dd-MM-yyyy format"
                    }
                    $response.StatusCode = 400
                }
                else {
                    $result = Get-WebNumberingConfig `
                        -VchType ([int]$vchTypeStr) `
                        -SeriesName $seriesName.Trim() `
                        -VoucherDate $voucherDate `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/voucher-numbering-admin" -and $method -eq "POST") {
                $normalRole = ""

                if (
                    $requireAuth -and
                    $null -ne $authResult -and
                    $null -ne $authResult.user
                ) {
                    $normalRole = ([string]$authResult.user.role).Trim().ToLower()
                    $normalRole = $normalRole.Replace(" ", "").Replace("_", "").Replace("-", "")
                }

                if ($normalRole -ne "superadmin") {
                    $result = @{
                        success = $false
                        error   = "Only Super Admin can change voucher numbering configuration."
                    }
                    $response.StatusCode = 403
                }
                else {
                    $rawBody = Read-RequestBody $request

                    if ([string]::IsNullOrWhiteSpace($rawBody)) {
                        $result = @{
                            success = $false
                            error   = "Voucher numbering configuration payload is required."
                        }
                        $response.StatusCode = 400
                    }
                    else {
                        $data = $null

                        try {
                            $data = $rawBody | ConvertFrom-Json
                        }
                        catch {
                            $result = @{
                                success = $false
                                error   = "The request body is not valid JSON."
                            }
                            $response.StatusCode = 400
                        }

                        if ($null -ne $data) {
                            $effectiveInstanceId = $instanceId
                            $effectiveCompanyCode = $companyCode

                            if (
                                [string]::IsNullOrWhiteSpace($effectiveInstanceId) -and
                                $data.instance_id
                            ) {
                                $effectiveInstanceId = [string]$data.instance_id
                            }

                            if (
                                [string]::IsNullOrWhiteSpace($effectiveCompanyCode) -and
                                $data.company_code
                            ) {
                                $effectiveCompanyCode = [string]$data.company_code
                            }

                            $dateBasis = "VOUCHER_DATE"
                            $dateBasisProperty = $data.PSObject.Properties["date_basis"]

                            if ($null -ne $dateBasisProperty) {
                                $candidateDateBasis = ([string]$dateBasisProperty.Value).Trim().ToUpperInvariant()

                                if (
                                    $candidateDateBasis -notin @(
                                        "VOUCHER_DATE",
                                        "REAL_TIME"
                                    )
                                ) {
                                    $result = @{
                                        success = $false
                                        error   = "date_basis must be VOUCHER_DATE or REAL_TIME."
                                    }
                                    $response.StatusCode = 400
                                }
                                else {
                                    $dateBasis = $candidateDateBasis
                                }
                            }

                            if ($null -eq $result) {
                                $data |
                                    Add-Member `
                                        -MemberType NoteProperty `
                                        -Name "date_basis" `
                                        -Value $dateBasis `
                                        -Force

                                $updatedBy = ""

                                if (
                                    $null -ne $authResult -and
                                    $null -ne $authResult.user
                                ) {
                                    $updatedBy = [string]$authResult.user.name
                                }

                                $result = Save-WebNumberingConfig `
                                    -Data $data `
                                    -UpdatedBy $updatedBy `
                                    -InstanceId $effectiveInstanceId `
                                    -CompanyCode $effectiveCompanyCode

                                if ($result.success -eq $false) {
                                    $response.StatusCode = 400
                                }
                            }
                        }
                    }
                }

            # --- USER PERMISSIONS (db.bds OLEDB Integration) ---
            } elseif ($path -eq "/busy/permissions" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }
                $result = Get-UserPermissions -InstanceId $instanceId -CompanyCode $companyCode

            } elseif ($path -eq "/busy/permissions/my" -and $method -eq "GET") {
                $userRes = Get-UserPermissions -InstanceId $instanceId -CompanyCode $companyCode
                if ($userRes.success) {
                    $activeName = $authResult.user.name
                    $myPerm = $userRes.data | Where-Object { $_.name.Trim().ToLower() -eq $activeName.Trim().ToLower() }
                    if ($myPerm) {
                        $result = @{ success = $true; data = $myPerm }
                    } else {
                        $defaultPermissionValue = if (Test-IsPermissionAdminUser -User $authResult.user) { 1 } else { 0 }
                        $result = @{ success = $true; data = @{
                            name = $activeName
                            C1=$defaultPermissionValue;C2=$defaultPermissionValue;C3=$defaultPermissionValue;C4=$defaultPermissionValue;C5=$defaultPermissionValue;C6=$defaultPermissionValue;C7=$defaultPermissionValue;C8=$defaultPermissionValue;C9=$defaultPermissionValue;C10=$defaultPermissionValue
                            I1=$defaultPermissionValue;I2=$defaultPermissionValue;I3=$defaultPermissionValue;I4=$defaultPermissionValue;I5=$defaultPermissionValue;I6=$defaultPermissionValue;I7=$defaultPermissionValue;I8=$defaultPermissionValue;I9=$defaultPermissionValue;I10=$defaultPermissionValue;I11=$defaultPermissionValue;I12=$defaultPermissionValue;I13=$defaultPermissionValue;I14=$defaultPermissionValue;I15=$defaultPermissionValue;I16=$defaultPermissionValue;I17=$defaultPermissionValue;I18=$defaultPermissionValue;I19=$defaultPermissionValue;I20=$defaultPermissionValue;I21=$defaultPermissionValue;I22=$defaultPermissionValue
                            B33=$defaultPermissionValue;B34=$defaultPermissionValue;M1="{}";M2="{}"
                        } }
                    }
                } else {
                    $result = $userRes
                }

            } elseif ($path -eq "/busy/permissions/default-access" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-NewPermissionProfileDefaultAccess `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    Send-Response $response $result 500
                    continue
                }

            } elseif ($path -eq "/busy/permissions/save" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json

                # Sales Managers may manage Salesmen but may not themselves be
                # assigned to a BUSY Salesman master. Normalize M2 server-side
                # so this rule cannot be bypassed through DevTools/API calls.
                $permissionRoleResult = Get-WebApprovalUserRole `
                    -UserName ([string]$data.name) `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if (-not $permissionRoleResult.success) {
                    Send-Response $response @{
                        success=$false
                        error="Could not validate the user's Sales Workflow role before saving permissions."
                    } 500
                    continue
                }

                $permissionWorkflowRole = 0
                try { $permissionWorkflowRole = [int]$permissionRoleResult.data.role } catch {}
                if ($permissionWorkflowRole -eq $script:WebApprovalRoleSalesManager) {
                    $cleanM2Result = Remove-WebApprovalSalesmanAssignmentsFromM2 -M2Json ([string]$data.M2)
                    if (-not $cleanM2Result.success) {
                        Send-Response $response @{ success=$false; error=$cleanM2Result.error } 400
                        continue
                    }
                    $data.M2 = [string]$cleanM2Result.m2
                }

                $result = Save-UserPermissions -Data $data -InstanceId $instanceId -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    Send-Response $response $result 500
                    continue
                }

            } elseif ($path -eq "/busy/permissions/profile" -and $method -eq "DELETE") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json
                $targetUserName = ([string]$data.name).Trim()

                if ([string]::IsNullOrWhiteSpace($targetUserName)) {
                    Send-Response $response @{ success=$false; error="User Name is required." } 400
                    continue
                }

                $currentAdminName = ""
                if ($authResult -and $authResult.user) {
                    $currentAdminName = ([string]$authResult.user.name).Trim()
                }

                if (
                    $currentAdminName -and
                    $currentAdminName.Equals(
                        $targetUserName,
                        [System.StringComparison]::OrdinalIgnoreCase
                    )
                ) {
                    Send-Response $response @{
                        success=$false
                        error="You cannot delete your own active web user profile."
                    } 409
                    continue
                }

                $result = Remove-WebUserProfile `
                    -UserName $targetUserName `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $status = 500
                    try {
                        if ([int]$result.httpStatus -gt 0) {
                            $status = [int]$result.httpStatus
                        }
                    } catch {}

                    Send-Response $response $result $status
                    continue
                }

            } elseif ($path -eq "/busy/users" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }
                $result = Get-CompanyUsers -InstanceId $instanceId -CompanyCode $companyCode

            # --- BUSYCLOUD WEB APPROVAL FOUNDATION (PHASE 1) ---
            } elseif ($path -eq "/busy/web-approval/storage" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-WebApprovalStorageStatus `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = 500
                }

            } elseif ($path -eq "/busy/web-approval/users" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-WebApprovalRoleDirectory `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = 500
                }

            } elseif ($path -eq "/busy/web-approval/me" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user
                ) {
                    Send-Response $response @{ success=$false; error="Authenticated BUSY user is required." } 401
                    continue
                }

                $result = Get-WebApprovalUserRole `
                    -UserName ([string]$authResult.user.name) `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = 500
                }

            } elseif ($path -eq "/busy/web-approval/mine" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{
                        success = $false
                        error = "Authenticated BUSY user is required."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $status = Get-QueryStringValue $request.QueryString "status" "ALL"
                    $search = Get-QueryStringValue $request.QueryString "search" ""
                    $fromDate = Get-QueryStringValue $request.QueryString "from" ""
                    $toDate = Get-QueryStringValue $request.QueryString "to" ""
                    $vchTypeText = Get-QueryStringValue $request.QueryString "vchType" "0"
                    $pageText = Get-QueryStringValue $request.QueryString "page" "1"
                    $pageSizeText = Get-QueryStringValue $request.QueryString "pageSize" "50"
                    $vchType = 0; $page = 1; $pageSize = 50
                    try { $vchType = [int]$vchTypeText } catch {}
                    try { $page = [int]$pageText } catch {}
                    try { $pageSize = [int]$pageSizeText } catch {}

                    $result = Get-WebApprovalMySubmissions `
                        -UserName ([string]$authResult.user.name) `
                        -Status $status `
                        -Search $search `
                        -VchType $vchType `
                        -FromDate $fromDate `
                        -ToDate $toDate `
                        -Page $page `
                        -PageSize $pageSize `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            500
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/my-detail" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $id = Get-QueryStringValue $request.QueryString "id" ""
                    $result = Get-WebApprovalDetailForSubmitter `
                        -Id $id `
                        -UserName ([string]$authResult.user.name) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                    }
                }

            } elseif ($path -eq "/busy/push/config" -and $method -eq "GET") {
                $result = Get-WebPushPublicConfig

            } elseif ($path -eq "/busy/push/status" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Get-WebPushSubscriptionStatus `
                        -UserName ([string]$authResult.user.name) `
                        -Endpoint ([string]$data.endpoint) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/push/subscribe" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Save-WebPushSubscription `
                        -UserName ([string]$authResult.user.name) `
                        -Data $data `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/push/unsubscribe" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Disable-WebPushSubscription `
                        -UserName ([string]$authResult.user.name) `
                        -Endpoint ([string]$data.endpoint) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/notifications/read" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated BUSY user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json
                    $readAll = $false

                    try {
                        $readAll = (
                            $data.readAll -eq $true -or
                            ([string]$data.readAll).Trim().ToLowerInvariant() -eq "true"
                        )
                    }
                    catch {}

                    $result = Set-WebApprovalNotificationRead `
                        -UserName ([string]$authResult.user.name) `
                        -NotificationId ([string]$data.notificationId) `
                        -ReadAll $readAll `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/notifications" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{
                        success = $false
                        error = "Authenticated BUSY user is required."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $result = Get-WebApprovalNotifications `
                        -UserName ([string]$authResult.user.name) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            500
                        }
                    }
                }

            # --- WEB APPROVAL MANAGER INBOX / DECISIONS / SYNC ---
            } elseif ($path -eq "/busy/web-approval/assigned" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager is required." }
                    $response.StatusCode = 401
                }
                else {
                    $status = Get-QueryStringValue $request.QueryString "status" "PENDING"
                    $search = Get-QueryStringValue $request.QueryString "search" ""
                    $salesman = Get-QueryStringValue $request.QueryString "salesman" ""
                    $fromDate = Get-QueryStringValue $request.QueryString "from" ""
                    $toDate = Get-QueryStringValue $request.QueryString "to" ""
                    $vchTypeText = Get-QueryStringValue $request.QueryString "vchType" "0"
                    $pageText = Get-QueryStringValue $request.QueryString "page" "1"
                    $pageSizeText = Get-QueryStringValue $request.QueryString "pageSize" "50"
                    $vchType = 0; $page = 1; $pageSize = 50
                    try { $vchType = [int]$vchTypeText } catch {}
                    try { $page = [int]$pageText } catch {}
                    try { $pageSize = [int]$pageSizeText } catch {}

                    $result = Get-WebApprovalAssignedQueue `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -Status $status `
                        -Search $search `
                        -VchType $vchType `
                        -Salesman $salesman `
                        -FromDate $fromDate `
                        -ToDate $toDate `
                        -Page $page `
                        -PageSize $pageSize `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false -or $result.allowed -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/detail" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager is required." }
                    $response.StatusCode = 401
                }
                else {
                    $id = Get-QueryStringValue $request.QueryString "id" ""

                    if ([string]::IsNullOrWhiteSpace($id)) {
                        $result = @{ success=$false; error="Web Approval id is required." }
                        $response.StatusCode = 400
                    }
                    else {
                        $result = Get-WebApprovalDetailForManager `
                            -Id $id `
                            -ManagerUserName ([string]$authResult.user.name) `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode

                        if ($result.success -eq $false -or $result.allowed -eq $false) {
                            $response.StatusCode = if ($result.httpStatus) {
                                [int]$result.httpStatus
                            } else {
                                400
                            }
                        }
                    }
                }


            } elseif ($path -eq "/busy/web-approval/voucher-list" -and $method -eq "GET") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or [string]::IsNullOrWhiteSpace([string]$authResult.user.name)) {
                    $result=@{success=$false;errorCode="AUTH_REQUIRED";error="Authenticated BUSY user is required."}
                    $response.StatusCode=401
                } else {
                    $vchType=0
                    [void][int]::TryParse([string](Get-QueryStringValue $request.QueryString "vchType" "0"),[ref]$vchType)
                    $fromDate=Get-QueryStringValue $request.QueryString "from" ""
                    $toDate=Get-QueryStringValue $request.QueryString "to" ""
                    $result=Get-WebApprovalVoucherListForUser -UserName ([string]$authResult.user.name) -VchType $vchType -FromDate $fromDate -ToDate $toDate -InstanceId $instanceId -CompanyCode $companyCode
                    if($result.success -eq $false){$response.StatusCode=if($result.httpStatus){[int]$result.httpStatus}else{500}}
                }

            } elseif ($path -eq "/busy/web-approval/update-my-pending" -and $method -eq "POST") {
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user -or [string]::IsNullOrWhiteSpace([string]$authResult.user.name)) {
                    $result=@{success=$false;errorCode="AUTH_REQUIRED";error="Authenticated BUSY user is required."}
                    $response.StatusCode=401
                } else {
                    $data=Read-RequestBody $request | ConvertFrom-Json
                    $result=Update-WebApprovalPendingSubmissionBySalesman -Id ([string]$data.id) -SalesmanUserName ([string]$authResult.user.name) -Payload $data.payload -InstanceId $instanceId -CompanyCode $companyCode
                    if($result.success -eq $false){$response.StatusCode=if($result.httpStatus){[int]$result.httpStatus}else{400}}
                }


            } elseif ($path -eq "/busy/web-approval/update-manager-pending" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{
                        success = $false
                        errorCode = "AUTH_REQUIRED"
                        error = "Authenticated Sales Manager is required."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Update-WebApprovalPendingSubmissionByManager `
                        -Id ([string]$data.id) `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -Payload $data.payload `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false -or $result.allowed -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/voucher-edit-lock" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{
                        success = $false
                        errorCode = "AUTH_REQUIRED"
                        error = "Authenticated BUSY user is required."
                    }
                    $response.StatusCode = 401
                }
                else {
                    $vchType = 0
                    [void][int]::TryParse(
                        [string](Get-QueryStringValue $request.QueryString "vchType" "0"),
                        [ref]$vchType
                    )

                    $vchNo = Get-QueryStringValue $request.QueryString "vchNo" ""

                    $result = Get-WebApprovalVoucherEditLock `
                        -VchType $vchType `
                        -VchNo $vchNo `
                        -UserName ([string]$authResult.user.name) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            500
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/edit-item" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json
                    $result = Edit-WebApprovalPendingItem `
                        -Id ([string]$data.id) `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -ItemIndex ([int]$data.itemIndex) `
                        -Action ([string]$data.action) `
                        -Quantity $data.quantity `
                        -Reason ([string]$data.reason) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false -or $result.allowed -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/approve" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Approve-WebApprovalVoucher `
                        -Id ([string]$data.id) `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -Remarks ([string]$data.remarks) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    # E19F6 TEST-only: the successful, AUTHORIZED Web manager
                    # approval is the trigger for exactly one native sync.
                    # Never auto-sync PENDING, REJECTED, FAILED, REVIEW_REQUIRED,
                    # previously approved, or non-Sale requests. The existing
                    # Sync-WebApprovalVoucher CAS ledger remains the sole writer.
                    if ($result.success -eq $true -and
                        ([string]$result.data.approvalStatus) -ceq 'APPROVED' -and
                        $instanceId -ieq 'instance_2' -and $companyCode -ieq 'Comp0005') {
                        $pilotRecord=$null; $pilotContext=$null
                        try {
                            $pilotContext=Get-WebApprovalFiscalDbContext -InstanceId $instanceId -CompanyCode $companyCode
                            if ([int]$pilotContext.dbType -eq 1) {
                                $pilotRecord=Get-WebApprovalRecordByIdInternal -Context $pilotContext -Id ([string]$data.id)
                            }
                        } catch {
                            Write-Warning ('E19F6 approval committed, but auto-sync preflight failed (no native attempt): '+$_.Exception.Message)
                        } finally {
                            if ($pilotContext) { Close-WebApprovalDbContext -Context $pilotContext }
                        }
                        if ($null -ne $pilotRecord -and [int]$pilotRecord.VoucherType -eq 9 -and
                            ([string]$pilotRecord.ApprovalStatus).Trim().ToUpperInvariant() -ceq 'APPROVED' -and
                            ([string]$pilotRecord.SyncStatus).Trim().ToUpperInvariant() -ceq 'READY') {
                            try {
                                $auto=Sync-WebApprovalVoucher -Id ([string]$data.id) `
                                    -ManagerUserName ([string]$authResult.user.name) `
                                    -InstanceId $instanceId -CompanyCode $companyCode `
                                    -AllowAdministrativeOverride $false
                                $result['automaticSync']=@{
                                    attempted=$true
                                    success=($auto.success -eq $true)
                                    errorCode=([string]$auto.errorCode)
                                    reviewRequired=([bool]$auto.reviewRequired)
                                    message=([string]$auto.error)
                                }
                                if ($auto.success -eq $true) {
                                    $result.message='Approved and automatically synchronized to BUSY.'
                                    if ([int]$auto.data.busyVoucherCode -gt 0) {
                                        try {
                                            $commission=Invoke-BCCommissionAfterVoucherSaved `
                                                -VchCode ([int]$auto.data.busyVoucherCode) `
                                                -InstanceId $instanceId -CompanyCode $companyCode `
                                                -Actor 'web-approval-auto-sync'
                                            if(-not $commission.success){Write-Warning ('E19F6 commission reconcile: '+$commission.error)}
                                        } catch { Write-Warning ('E19F6 commission reconcile exception: '+$_.Exception.Message) }
                                    }
                                } else {
                                    $result.message='Manager approved. Automatic BUSY sync was not confirmed; inspect the request status. Do NOT retry if review is required.'
                                    Write-Warning ('E19F6 automatic sync not confirmed; request '+[string]$data.id+'; code='+[string]$auto.errorCode)
                                }
                            } catch {
                                # Exception may follow COM. Fail closed, no retry.
                                $result['automaticSync']=@{attempted=$true;success=$false;reviewRequired=$true;errorCode='E19F6_OUTCOME_UNCERTAIN'}
                                $result.message='Approved; automatic native sync outcome uncertain. Inspect BUSY and ledger; do not retry.'
                                Write-Warning ('E19F6 automatic sync outcome uncertain: '+$_.Exception.Message)
                            }
                        } else {
                            $result['automaticSync']=@{attempted=$false;success=$false;errorCode='E19F6_NOT_ELIGIBLE'}
                        }
                    }

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/reject" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $result = Reject-WebApprovalVoucher `
                        -Id ([string]$data.id) `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -Reason ([string]$data.reason) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/sync" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated Sales Manager or Super User is required." }
                    $response.StatusCode = 401
                }
                else {
                    $data = Read-RequestBody $request | ConvertFrom-Json

                    $adminSyncOverride = Test-IsPermissionAdminUser -User $authResult.user
                    $result = Sync-WebApprovalVoucher `
                        -Id ([string]$data.id) `
                        -ManagerUserName ([string]$authResult.user.name) `
                        -ManualVoucherNo ([string]$data.manualVoucherNo) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode `
                        -AllowAdministrativeOverride $adminSyncOverride

                    if ($result.success -eq $true -and [int]$result.data.busyVoucherCode -gt 0) {
                        try {
                            $cr=Invoke-BCCommissionAfterVoucherSaved -VchCode ([int]$result.data.busyVoucherCode) -InstanceId $instanceId -CompanyCode $companyCode -Actor 'web-approval-sync'
                            if(-not $cr.success){Write-Warning ('Commission Web sync reconcile: '+$cr.error)}
                        } catch {Write-Warning ('Commission Web sync reconcile exception: '+$_.Exception.Message)}
                    }
                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) {
                            [int]$result.httpStatus
                        } else {
                            400
                        }
                    }
                }

            } elseif ($path -eq "/busy/web-approval/manager-edit-permission" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json
                $canEdit = $false
                try { $canEdit = [System.Convert]::ToBoolean($data.canEditItems) } catch {}
                $actionBy = if ($null -ne $authResult -and $null -ne $authResult.user) { [string]$authResult.user.name } else { "" }

                $result = Set-WebApprovalManagerItemEditPermission `
                    -UserName ([string]$data.userName) `
                    -CanEditItems $canEdit `
                    -ActionBy $actionBy `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }

            } elseif ($path -eq "/busy/web-approval/admin/overview" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $status = Get-QueryStringValue $request.QueryString "status" "ALL"
                $search = Get-QueryStringValue $request.QueryString "search" ""
                $salesman = Get-QueryStringValue $request.QueryString "salesman" ""
                $manager = Get-QueryStringValue $request.QueryString "manager" ""
                $fromDate = Get-QueryStringValue $request.QueryString "from" ""
                $toDate = Get-QueryStringValue $request.QueryString "to" ""
                $vchTypeText = Get-QueryStringValue $request.QueryString "vchType" "0"
                $pageText = Get-QueryStringValue $request.QueryString "page" "1"
                $pageSizeText = Get-QueryStringValue $request.QueryString "pageSize" "50"
                $vchType = 0; $page = 1; $pageSize = 50
                try { $vchType = [int]$vchTypeText } catch {}
                try { $page = [int]$pageText } catch {}
                try { $pageSize = [int]$pageSizeText } catch {}

                $result = Get-WebApprovalAdminOverview `
                    -Status $status `
                    -Search $search `
                    -VchType $vchType `
                    -Salesman $salesman `
                    -Manager $manager `
                    -FromDate $fromDate `
                    -ToDate $toDate `
                    -Page $page `
                    -PageSize $pageSize `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 500 }
                }

            } elseif ($path -eq "/busy/web-approval/admin/repair-salesman" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json
                $result = Repair-WebApprovalMissingSalesmanByAdmin `
                    -Id ([string]$data.id) `
                    -SalesmanCode ([int]$data.salesmanCode) `
                    -SalesmanName ([string]$data.salesmanName) `
                    -AdminUserName ([string]$authResult.user.name) `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }

            } elseif ($path -eq "/busy/web-approval/admin/detail" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $id = Get-QueryStringValue $request.QueryString "id" ""
                $result = Get-WebApprovalDetailForAdmin `
                    -Id $id `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 500 }
                }

            } elseif ($path -eq "/busy/web-approval/user-role" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json

                $actionBy = ""
                if ($null -ne $authResult -and $null -ne $authResult.user) {
                    $actionBy = [string]$authResult.user.name
                }

                $result = Set-WebApprovalUserRole `
                    -UserName ([string]$data.userName) `
                    -Role $data.role `
                    -ActionBy $actionBy `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }

            } elseif ($path -eq "/busy/web-approval/managers" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $salesmanUserName = Get-QueryStringValue $request.QueryString "salesmanUserName" ""
                if ([string]::IsNullOrWhiteSpace($salesmanUserName)) {
                    $salesmanUserName = Get-QueryStringValue $request.QueryString "salesman" ""
                }

                if ([string]::IsNullOrWhiteSpace($salesmanUserName)) {
                    $result = @{ success=$false; error="salesmanUserName is required." }
                    $response.StatusCode = 400
                }
                else {
                    $result = Get-WebApprovalManagersForSalesman `
                        -SalesmanUserName $salesmanUserName `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/web-approval/managers" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json

                $actionBy = ""
                if ($null -ne $authResult -and $null -ne $authResult.user) {
                    $actionBy = [string]$authResult.user.name
                }

                $managerNames = @()
                if ($null -ne $data.managerUserNames) {
                    $managerNames = @($data.managerUserNames)
                }
                elseif ($null -ne $data.managers) {
                    $managerNames = @($data.managers)
                }

                $result = Set-WebApprovalManagersForSalesman `
                    -SalesmanUserName ([string]$data.salesmanUserName) `
                    -ManagerUserNames $managerNames `
                    -ActionBy $actionBy `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }


            # --- SALESMAN TRANSACTION LOCATION TRACKING ---
            } elseif ($path -eq "/busy/web-approval/tracking-permissions" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $salesmanUserName = Get-QueryStringValue $request.QueryString "salesmanUserName" ""
                $result = Get-WebApprovalTrackingPermissionsForSalesman `
                    -SalesmanUserName $salesmanUserName `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }

            } elseif ($path -eq "/busy/web-approval/tracking-permission" -and $method -eq "POST") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $data = Read-RequestBody $request | ConvertFrom-Json
                $canTrack = $false
                try { $canTrack = [System.Convert]::ToBoolean($data.canTrackLocation) } catch {}
                $actionBy = if ($null -ne $authResult -and $null -ne $authResult.user) { [string]$authResult.user.name } else { "" }

                $result = Set-WebApprovalManagerTrackingPermission `
                    -SalesmanUserName ([string]$data.salesmanUserName) `
                    -ManagerUserName ([string]$data.managerUserName) `
                    -CanTrackLocation $canTrack `
                    -ActionBy $actionBy `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

                if ($result.success -eq $false) {
                    $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                }

            } elseif ($path -eq "/busy/sales-tracking/location" -and $method -eq "POST") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $requester = ([string]$authResult.user.name).Trim()
                    $roleResult = Get-WebApprovalUserRole `
                        -UserName $requester `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if (-not $roleResult.success) {
                        $result = @{
                            success = $false
                            error = if ($roleResult.error) { [string]$roleResult.error } else { "Could not read Sales Workflow role." }
                        }
                        $response.StatusCode = 500
                    }
                    elseif ([int]$roleResult.data.role -ne $script:WebApprovalRoleSalesman) {
                        $result = @{ success=$false; error="Salesman Web Approval role is required." }
                        $response.StatusCode = 403
                    }
                    else {
                        $data = Read-RequestBody $request | ConvertFrom-Json
                        $result = Add-SalesTrackingForegroundPoint `
                            -SalesmanUserName $requester `
                            -Data $data `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode `
                            -MaximumAccuracyMetres 100 `
                            -MovementThresholdMetres 100 `
                            -HeartbeatSeconds 180

                        if ($result.success -eq $false) {
                            $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 400 }
                        }
                    }
                }

            } elseif ($path -eq "/busy/sales-tracking/salesmen" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $requester = ([string]$authResult.user.name).Trim()
                    $isAdmin = Test-IsPermissionAdminUser -User $authResult.user

                    if (-not $isAdmin) {
                        $roleResult = Get-WebApprovalUserRole -UserName $requester -InstanceId $instanceId -CompanyCode $companyCode
                        if (-not $roleResult.success -or [int]$roleResult.data.role -ne $script:WebApprovalRoleSalesManager) {
                            Send-Response $response @{ success=$false; error="Sales Manager or Super User access is required." } 403
                            continue
                        }
                    }

                    $result = Get-SalesTrackingSalesmen `
                        -RequesterUserName $requester `
                        -IsAdmin ([bool]$isAdmin) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 500 }
                    }
                }

            } elseif ($path -eq "/busy/sales-tracking/day" -and $method -eq "GET") {
                if (
                    -not $requireAuth -or
                    $null -eq $authResult -or
                    $null -eq $authResult.user -or
                    [string]::IsNullOrWhiteSpace([string]$authResult.user.name)
                ) {
                    $result = @{ success=$false; error="Authenticated user is required." }
                    $response.StatusCode = 401
                }
                else {
                    $salesmanUserName = Get-QueryStringValue $request.QueryString "salesmanUserName" ""
                    if ([string]::IsNullOrWhiteSpace($salesmanUserName)) {
                        $salesmanUserName = Get-QueryStringValue $request.QueryString "salesman" ""
                    }
                    $date = Get-QueryStringValue $request.QueryString "date" ""
                    $requester = ([string]$authResult.user.name).Trim()
                    $isAdmin = Test-IsPermissionAdminUser -User $authResult.user

                    if (-not $isAdmin) {
                        $roleResult = Get-WebApprovalUserRole -UserName $requester -InstanceId $instanceId -CompanyCode $companyCode
                        if (-not $roleResult.success -or [int]$roleResult.data.role -ne $script:WebApprovalRoleSalesManager) {
                            Send-Response $response @{ success=$false; error="Sales Manager or Super User access is required." } 403
                            continue
                        }
                    }

                    $result = Get-SalesTrackingDay `
                        -RequesterUserName $requester `
                        -SalesmanUserName $salesmanUserName `
                        -Date $date `
                        -IsAdmin ([bool]$isAdmin) `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = if ($result.httpStatus) { [int]$result.httpStatus } else { 500 }
                    }
                }

            # --- MASTER DATA ---

            # --- PRODUCTION BOM MASTER DATA ---
            } elseif ($path -eq "/busy/boms" -and $method -eq "GET") {
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") {
                    $searchVal = Get-QueryStringValue $request.QueryString "params[search]" ""
                }

                $result = Get-BomList `
                    -Search       $searchVal `
                    -InstanceId   $instanceId `
                    -CompanyCode  $companyCode

            } elseif ($path -eq "/busy/bom/detail" -and $method -eq "GET") {
                $bomCodeStr = Get-QueryStringValue $request.QueryString "code" ""
                if ($bomCodeStr -eq "") {
                    $bomCodeStr = Get-QueryStringValue $request.QueryString "params[code]" ""
                }

                $bomName = Get-QueryStringValue $request.QueryString "name" ""
                if ($bomName -eq "") {
                    $bomName = Get-QueryStringValue $request.QueryString "params[name]" ""
                }

                $bomCode = 0
                $validBomCode = $false

                if (-not [string]::IsNullOrWhiteSpace($bomCodeStr)) {
                    $validBomCode = [int]::TryParse(
                        $bomCodeStr.ToString(),
                        [ref]$bomCode
                    )
                }

                if (
                    (-not $validBomCode -or $bomCode -le 0) -and
                    [string]::IsNullOrWhiteSpace($bomName)
                ) {
                    $result = @{
                        success = $false
                        error   = "BOM code or BOM name is required"
                    }
                    $response.StatusCode = 400
                } else {
                    $result = Get-BomDetail `
                        -BomCode     $bomCode `
                        -BomName     $bomName `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/bom" -and $method -eq "POST") {
                $data = Read-RequestBody $request | ConvertFrom-Json

                if (
                    -not $data.name -or
                    -not ($data.item -or $data.mainItemName) -or
                    -not ($data.unit -or $data.mainUnit)
                ) {
                    $result = @{
                        success = $false
                        error   = "BOM name, Item to Produce and Unit are required"
                    }
                    $response.StatusCode = 400
                }
                else {
                    $result = Create-Bom `
                        -Data        $data `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/bom" -and $method -eq "PUT") {
                $data = Read-RequestBody $request | ConvertFrom-Json

                if (
                    -not $data.name -or
                    -not ($data.item -or $data.mainItemName) -or
                    -not ($data.unit -or $data.mainUnit)
                ) {
                    $result = @{
                        success = $false
                        error   = "BOM name, Item to Produce and Unit are required"
                    }
                    $response.StatusCode = 400
                }
                else {
                    $result = Update-Bom `
                        -Data        $data `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode

                    if ($result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/account-groups" -and $method -eq "GET") {
                $result = Get-AccountGroups -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/account-group" -and $method -eq "POST") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name) { $result = @{success=$false;error="name required"}; $response.StatusCode=400 }
                else {
                    $pGrp = if ($data.parentGroup) { $data.parentGroup } else { "Primary" }
                    $result = Create-AccountGroup -Name $data.name -ParentGroup $pGrp -InstanceId $instanceId -CompanyCode $companyCode
                }
            } elseif ($path -eq "/busy/account-group" -and $method -eq "PUT") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name) { $result = @{success=$false;error="name required"}; $response.StatusCode=400 }
                else {
                    $pGrp = if ($data.parentGroup) { $data.parentGroup } else { "Primary" }
                    $result = Update-AccountGroup -Name $data.name -ParentGroup $pGrp -InstanceId $instanceId -CompanyCode $companyCode
                }
            } elseif ($path -eq "/busy/accounts" -and $method -eq "GET") {
                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                if ($pageVal -eq "") { $pageVal = Get-QueryStringValue $request.QueryString "params[page]" "1" }

                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "30"
                if ($pageSizeVal -eq "") { $pageSizeVal = Get-QueryStringValue $request.QueryString "params[pageSize]" "30" }

                $groupVal = $request.QueryString["group"]
                if ($groupVal -eq "") { $groupVal = Get-QueryStringValue $request.QueryString "params[group]" "" }

                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                $result = Get-Accounts `
                    -GroupName   $groupVal `
                    -Search      $searchVal `
                    -Page        ([int]$pageVal) `
                    -PageSize    ([int]$pageSizeVal) `
                    -InstanceId  $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq "/busy/account" -and $method -eq "GET") {
                $name = $request.QueryString["name"]
                if (-not $name) { $result = @{success=$false;error="name required"}; $response.StatusCode=400 } else { $result = Get-AccountDetail -Name $name -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/account" -and $method -eq "POST") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name -or -not $data.group) { $result = @{success=$false;error="name and group required"}; $response.StatusCode=400 } else { $result = Create-Account -Data $data -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/account" -and $method -eq "PUT") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name -or -not $data.group) { $result = @{success=$false;error="name and group required"}; $response.StatusCode=400 } else { $result = Update-Account -Data $data -InstanceId $instanceId -CompanyCode $companyCode }

} elseif ($path -eq "/busy/reports/account-ledger/warm-openings" -and $method -eq "GET") {
                $batchRaw = Get-QueryStringValue $request.QueryString "batchSize" "60"
                $batchSize = 60
                if (-not [int]::TryParse($batchRaw, [ref]$batchSize) -or $batchSize -lt 1 -or $batchSize -gt 100) {
                    $result = @{ success = $false; error = "batchSize must be between 1 and 100" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-AccountLedgerWarmOpenings `
                        -BatchSize $batchSize -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    if (-not $result.success) { $response.StatusCode = 400 }
                }

            } elseif ($path -eq "/busy/reports/account-ledger/all" -and $method -eq "GET") {
                $fromStr = Get-QueryStringValue $request.QueryString "from" ""
                $toStr = Get-QueryStringValue $request.QueryString "to" ""
                $pdcStr = (Get-QueryStringValue $request.QueryString "includePdc" "true").Trim().ToLowerInvariant()
                $inclusion = Get-QueryStringValue $request.QueryString "accountsToInclude" "moved-or-closing"
                $refreshStr = (Get-QueryStringValue $request.QueryString "refreshOpenings" "false").Trim().ToLowerInvariant()
                $pageStr = Get-QueryStringValue $request.QueryString "page" "1"
                $sizeStr = Get-QueryStringValue $request.QueryString "pageSize" "20"
                $serverPaging = (Get-QueryStringValue $request.QueryString "serverPaging" "false").Trim().ToLowerInvariant() -in @("true", "1")
                $pageValue = 1
                $sizeValue = 20
                if (-not [int]::TryParse($pageStr, [ref]$pageValue)) { $pageValue = 1 }
                if (-not [int]::TryParse($sizeStr, [ref]$sizeValue)) { $sizeValue = 20 }
                if ($pdcStr -notin @("true", "false", "1", "0")) {
                    $result = @{ success = $false; error = "includePdc must be true or false" }
                    $response.StatusCode = 400
                } elseif ($refreshStr -notin @("true", "false", "1", "0")) {
                    $result = @{ success = $false; error = "refreshOpenings must be true or false" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-AccountLedgerAllReport `
                        -From $fromStr -To $toStr `
                        -IncludePdc ($pdcStr -in @("true", "1")) `
                        -AccountsToInclude $inclusion `
                        -RefreshOpenings ($refreshStr -in @("true", "1")) `
                        -UseDatabasePaging $serverPaging `
                        -Page $pageValue -PageSize $sizeValue `
                        -InstanceId $instanceId -CompanyCode $companyCode
                    if (-not $result.success) { $response.StatusCode = 400 }
                }

            } elseif ($path -eq "/busy/reports/account-ledger/group" -and $method -eq "GET") {
                $groupCodeStr = Get-QueryStringValue $request.QueryString "groupCode" "0"
                $groupName = Get-QueryStringValue $request.QueryString "group" ""
                $fromStr = Get-QueryStringValue $request.QueryString "from" ""
                $toStr = Get-QueryStringValue $request.QueryString "to" ""
                $pdcStr = Get-QueryStringValue $request.QueryString "includePdc" "true"
                $childStr = Get-QueryStringValue $request.QueryString "includeChildGroups" "true"
                $inclusion = Get-QueryStringValue $request.QueryString "accountsToInclude" "moved-or-closing"
                $pageStr = Get-QueryStringValue $request.QueryString "page" "1"
                $sizeStr = Get-QueryStringValue $request.QueryString "pageSize" "20"
                $serverPaging = (Get-QueryStringValue $request.QueryString "serverPaging" "false").Trim().ToLowerInvariant() -in @("true", "1")

                $groupCodeValue = 0
                $pageValue = 1
                $sizeValue = 20
                $null = [int]::TryParse($groupCodeStr, [ref]$groupCodeValue)
                if (-not [int]::TryParse($pageStr, [ref]$pageValue)) { $pageValue = 1 }
                if (-not [int]::TryParse($sizeStr, [ref]$sizeValue)) { $sizeValue = 20 }
                $pdcStr = $pdcStr.Trim().ToLowerInvariant()
                $childStr = $childStr.Trim().ToLowerInvariant()
                if ($groupCodeValue -le 0 -and [string]::IsNullOrWhiteSpace($groupName)) {
                    $result = @{ success = $false; error = "groupCode or group is required" }
                    $response.StatusCode = 400
                } elseif ($pdcStr -notin @("true", "false", "1", "0")) {
                    $result = @{ success = $false; error = "includePdc must be true or false" }
                    $response.StatusCode = 400
                } elseif ($childStr -notin @("true", "false", "1", "0")) {
                    $result = @{ success = $false; error = "includeChildGroups must be true or false" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-AccountLedgerGroupReport `
                        -GroupCode $groupCodeValue `
                        -Group $groupName `
                        -From $fromStr `
                        -To $toStr `
                        -IncludeChildGroups ($childStr -in @("true", "1")) `
                        -IncludePdc ($pdcStr -in @("true", "1")) `
                        -AccountsToInclude $inclusion `
                        -Page $pageValue `
                        -UseDatabasePaging $serverPaging `
                        -PageSize $sizeValue `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    if (-not $result.success) { $response.StatusCode = 400 }
                }

            } elseif ($path -eq "/busy/reports/account-ledger" -and $method -eq "GET") {
                $accountCodeString = Get-QueryStringValue $request.QueryString "accountCode" "0"
                $accountName = Get-QueryStringValue $request.QueryString "account" ""
                $fromString = Get-QueryStringValue $request.QueryString "from" ""
                $toString = Get-QueryStringValue $request.QueryString "to" ""
                $pdcString = Get-QueryStringValue $request.QueryString "includePdc" "true"
                $pageString = Get-QueryStringValue $request.QueryString "page" "1"
                $pageSizeString = Get-QueryStringValue $request.QueryString "pageSize" "100"

                $accountCodeNumber = 0
                $pageNumber = 1
                $pageSizeNumber = 100
                $null = [int]::TryParse($accountCodeString, [ref]$accountCodeNumber)
                if (-not [int]::TryParse($pageString, [ref]$pageNumber)) { $pageNumber = 1 }
                if (-not [int]::TryParse($pageSizeString, [ref]$pageSizeNumber)) { $pageSizeNumber = 100 }
                $pdcNormalized = $pdcString.Trim().ToLowerInvariant()
                if ($pdcNormalized -notin @("true", "false", "1", "0")) {
                    $response.StatusCode = 400
                    $result = @{ success = $false; error = "includePdc must be true or false" }
                } elseif ($accountCodeNumber -le 0 -and [string]::IsNullOrWhiteSpace($accountName)) {
                    $response.StatusCode = 400
                    $result = @{ success = $false; error = "accountCode or account is required" }
                } else {
                    $result = Get-AccountLedgerReport `
                        -AccountCode $accountCodeNumber `
                        -Account $accountName `
                        -From $fromString `
                        -To $toString `
                        -IncludePdc ($pdcNormalized -in @("true", "1")) `
                        -Page $pageNumber `
                        -PageSize $pageSizeNumber `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode
                    if (-not $result.success) { $response.StatusCode = 400 }
                }

            } elseif ($path -eq "/busy/reports/outstanding/party-options" -and $method -eq "GET") {
                $result = Get-OutstandingPartyOptions -InstanceId $instanceId -CompanyCode $companyCode
                if (-not $result.success) { $response.StatusCode = 400 }
            } elseif (($path -in @("/busy/reports/outstanding", "/busy/reports/outstanding/summary", "/busy/reports/outstanding/table", "/busy/reports/outstanding/aging", "/busy/reports/outstanding/aging/details")) -and $method -eq "GET") {
                $fromVal = Get-QueryStringValue $request.QueryString "from" ""
                $toVal = Get-QueryStringValue $request.QueryString "to" ""
                $asOfVal = Get-QueryStringValue $request.QueryString "asOf" ""

                $typeVal = Get-QueryStringValue $request.QueryString "type" "all"
                $accountVal = Get-QueryStringValue $request.QueryString "account" ""
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                $groupVal = Get-QueryStringValue $request.QueryString "group" ""
                $accountCodeVal = Get-QueryStringValue $request.QueryString "accountCode" "0"
                $groupCodeVal = Get-QueryStringValue $request.QueryString "groupCode" "0"
                $safeAccountCode = 0
                $safeGroupCode = 0
                try { $safeAccountCode = [Math]::Max(0, [int]$accountCodeVal) } catch { }
                try { $safeGroupCode = [Math]::Max(0, [int]$groupCodeVal) } catch { }
                $statusVal = Get-QueryStringValue $request.QueryString "status" "all"
                $agingVal = Get-QueryStringValue $request.QueryString "aging" "all"

                $voucherTypeVal = Get-QueryStringValue $request.QueryString "voucherType" "0"
                $minAmountVal = Get-QueryStringValue $request.QueryString "minAmount" "0"
                $maxAmountVal = Get-QueryStringValue $request.QueryString "maxAmount" "0"
                $includeZeroVal = Get-QueryStringValue $request.QueryString "includeZero" "false"

                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "50"
                $sortByVal = Get-QueryStringValue $request.QueryString "sortBy" "dueDate"
                $sortDirectionVal = Get-QueryStringValue $request.QueryString "sortDirection" "asc"

                $safePage = 1
                $safePageSize = 50
                $safeVoucherType = 0
                $safeMinAmount = 0.0
                $safeMaxAmount = 0.0

                try {
                    $safePage = [Math]::Max(1, [int]$pageVal)
                }
                catch {
                    $safePage = 1
                }

                try {
                    $requestedPageSize = [int]$pageSizeVal

                    if ($requestedPageSize -eq 0) {
                        # pageSize=0 means "All matching rows".
                        $safePageSize = 0
                    }
                    else {
                        $safePageSize = [Math]::Min(
                            2500,
                            [Math]::Max(1, $requestedPageSize)
                        )
                    }
                }
                catch {
                    $safePageSize = 50
                }

                try {
                    $safeVoucherType = [Math]::Max(
                        0,
                        [int]$voucherTypeVal
                    )
                }
                catch {
                    $safeVoucherType = 0
                }

                    # Supported Outstanding voucher types
                    # 0  = All
                    # 2  = Purchase
                    # 3  = Sale Return
                    # 9  = Sale
                    # 10 = Purchase Return
                    # 14 = Receipt
                    # 16 = Journal
                    # 19 = Payment
                    if (
                        $safeVoucherType -notin @(
                            0,
                            2,
                            3,
                            9,
                            10,
                            14,
                            16,
                            19
                        )
                    ) {
                        $safeVoucherType = 0
                    }

                try {
                    $safeMinAmount = [Math]::Max(
                        0,
                        [double]$minAmountVal
                    )
                }
                catch {
                    $safeMinAmount = 0.0
                }

                try {
                    $safeMaxAmount = [Math]::Max(
                        0,
                        [double]$maxAmountVal
                    )
                }
                catch {
                    $safeMaxAmount = 0.0
                }

                if (
                    $safeMaxAmount -gt 0 -and
                    $safeMinAmount -gt $safeMaxAmount
                ) {
                    $temporaryAmount = $safeMinAmount
                    $safeMinAmount = $safeMaxAmount
                    $safeMaxAmount = $temporaryAmount
                }

                $validTypes = @(
                    "all",
                    "receivable",
                    "payable"
                )

                if ($typeVal -notin $validTypes) {
                    $typeVal = "all"
                }

                $validStatuses = @(
                    "all",
                    "due",
                    "overdue",
                    "not-due",
                    "partially-adjusted",
                    "unadjusted"
                )

                if ($statusVal -notin $validStatuses) {
                    $statusVal = "all"
                }

                $validAgingValues = @(
                    "all",
                    "notDue",
                    "days0To30",
                    "days31To60",
                    "days61To90",
                    "days91To180",
                    "above180"
                )

                if ($agingVal -notin $validAgingValues) {
                    $agingVal = "all"
                }

                $validSortFields = @(
                    "dueDate",
                    "refDate",
                    "account",
                    "pending",
                    "daysOverdue"
                )

                if ($sortByVal -notin $validSortFields) {
                    $sortByVal = "dueDate"
                }

                if ($sortDirectionVal -notin @("asc", "desc")) {
                    $sortDirectionVal = "asc"
                }

                $includeZero = (
                    $includeZeroVal -eq "true" -or
                    $includeZeroVal -eq "1"
                )

                Write-Host (
                    "  [OUTSTANDING-ROUTE] " +
                    "from='$fromVal'; to='$toVal'; asOf='$asOfVal'; " +
                    "type='$typeVal'; status='$statusVal'; aging='$agingVal'; " +
                    "account='$accountVal'; search='$searchVal'; group='$groupVal'; " +
                    "voucherType=$safeVoucherType; min=$safeMinAmount; " +
                    "max=$safeMaxAmount; includeZero=$includeZero; " +
                    "page=$safePage; pageSize=$safePageSize; " +
                    "sortBy='$sortByVal'; direction='$sortDirectionVal'"
                ) -ForegroundColor DarkCyan

                $outstandingArgs = @{
                    From = $fromVal
                    To = $toVal
                    AsOf = $asOfVal
                    Type = $typeVal
                    Account = $accountVal
                    AccountCode = $safeAccountCode
                    Search = $searchVal
                    Group = $groupVal
                    GroupCode = $safeGroupCode
                    Status = $statusVal
                    Aging = $agingVal
                    VoucherType = $safeVoucherType
                    MinAmount = $safeMinAmount
                    MaxAmount = $safeMaxAmount
                    IncludeZero = $includeZero
                    Page = $safePage
                    PageSize = $safePageSize
                    SortBy = $sortByVal
                    SortDirection = $sortDirectionVal
                    InstanceId = $instanceId
                    CompanyCode = $companyCode
                }
                if ($path -eq "/busy/reports/outstanding") {
                    # Original route stays supported for full CSV and old clients.
                    $result = Get-OutstandingReport @outstandingArgs
                }
                elseif ($path -in @("/busy/reports/outstanding/aging", "/busy/reports/outstanding/aging/details")) {
                    $agingMode = if ($path.EndsWith('/details')) { 'details' } else { 'matrix' }
                    $cellAccountRaw = Get-QueryStringValue $request.QueryString 'cellAccountCode' '0'
                    $cellAccount = 0
                    try { $cellAccount = [Math]::Max(0, [int]$cellAccountRaw) } catch { }
                    $snapshotForAging = Get-QueryStringValue $request.QueryString 'snapshotId' ''
                    if ($snapshotForAging.Length -gt 80) { $snapshotForAging = '' }
                    $natureForAging = Get-QueryStringValue $request.QueryString 'nature' ''
                    $bucketForAging = Get-QueryStringValue $request.QueryString 'bucket' ''
                    $result = Get-OutstandingAgingReport -Mode $agingMode `
                        -From $fromVal -To $toVal -AsOf $asOfVal `
                        -Search $searchVal -Account $accountVal -Group $groupVal `
                        -AccountCode $safeAccountCode -GroupCode $safeGroupCode `
                        -VoucherType $safeVoucherType -MinAmount $safeMinAmount -MaxAmount $safeMaxAmount `
                        -InstanceId $instanceId -CompanyCode $companyCode `
                        -SnapshotId $snapshotForAging -CellAccountCode $cellAccount `
                        -Nature $natureForAging -Bucket $bucketForAging `
                        -Page $safePage -PageSize $safePageSize
                }
                else {
                    $mode = if ($path.EndsWith("/summary")) { "summary" } else { "table" }
                    $refreshVal = Get-QueryStringValue $request.QueryString "refresh" "false"
                    $forceRefresh = ($refreshVal -eq "true" -or $refreshVal -eq "1")
                    $snapshotVal = Get-QueryStringValue $request.QueryString "snapshotId" ""
                    if ($snapshotVal.Length -gt 80) { $snapshotVal = "" }
                    $result = Get-OutstandingSeparatedReport @outstandingArgs -Mode $mode -ForceRefresh $forceRefresh -ExpectedSnapshotId $snapshotVal
                }

            } elseif (
                (
                    $path -eq "/busy/reports/stock-status" -or
                    $path -eq "/busy/reports/stock-status/snapshot" -or
                    $path -eq "/busy/reports/stock-status/balances" -or
                    $path -eq "/busy/reports/stock-status/detailed" -or
                    $path -eq "/busy/reports/stock-status/columnar" -or
                    $path -eq "/busy/reports/stock-status/grouped" -or
                    $path -eq "/busy/reports/stock-status/hierarchical"
                ) -and
                $method -eq "GET"
            ) {
                # Lazy Stock Status view endpoints.
                #
                # Each tab now owns its own HTTP request and React Query cache.
                # The legacy /busy/reports/stock-status?view=... route remains
                # supported for backward compatibility.
                $fromVal = Get-QueryStringValue $request.QueryString "from" ""
                $toVal = Get-QueryStringValue $request.QueryString "to" ""
                $asOfVal = Get-QueryStringValue $request.QueryString "asOf" ""
                $viewVal = Get-QueryStringValue $request.QueryString "view" "balances"

                # Dedicated route path wins over the query-string view.
                switch ($path) {
                    "/busy/reports/stock-status/snapshot" {
                        $viewVal = "balances"
                    }
                    "/busy/reports/stock-status/balances" {
                        $viewVal = "balances"
                    }
                    "/busy/reports/stock-status/detailed" {
                        $viewVal = "detailed"
                    }
                    "/busy/reports/stock-status/columnar" {
                        $viewVal = "columnar"
                    }
                    "/busy/reports/stock-status/grouped" {
                        $viewVal = "grouped"
                    }
                    "/busy/reports/stock-status/hierarchical" {
                        $viewVal = "hierarchical"
                    }
                }

                Write-Host (
                    "  [STOCK-VIEW-ROUTE] view='" +
                    $viewVal +
                    "' path='" +
                    $path +
                    "'"
                ) -ForegroundColor DarkCyan

                $materialCentreVal = Get-QueryStringValue $request.QueryString "materialCentre" ""
                $materialCentresVal = Get-QueryStringValue $request.QueryString "materialCentres" ""
                $itemGroupVal = Get-QueryStringValue $request.QueryString "itemGroup" ""
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                $statusVal = Get-QueryStringValue $request.QueryString "status" "all"

                $includeZeroVal = Get-QueryStringValue $request.QueryString "includeZero" "true"
                $lowStockLevelVal = Get-QueryStringValue $request.QueryString "lowStockLevel" "5"
                $valueByVal = Get-QueryStringValue $request.QueryString "valueBy" "busy"
                $unitModeVal = Get-QueryStringValue $request.QueryString "unitMode" "both"
                $showValueVal = Get-QueryStringValue $request.QueryString "showValue" "true"
                $includeTransfersVal = Get-QueryStringValue $request.QueryString "includeStockTransfers" "true"
                $salePurchaseSeparateVal = Get-QueryStringValue $request.QueryString "showSalePurchaseSeparately" "true"
                $mastersModeVal = Get-QueryStringValue $request.QueryString "mastersMode" "moved-closing"
                $showParentGroupVal = Get-QueryStringValue $request.QueryString "showParentGroup" "true"

                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "100"

                $safeLowStockLevel = 5.0
                [double]::TryParse(
                    [string]$lowStockLevelVal,
                    [System.Globalization.NumberStyles]::Any,
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [ref]$safeLowStockLevel
                ) | Out-Null

                $safePage = 1
                [int]::TryParse([string]$pageVal, [ref]$safePage) | Out-Null
                if ($safePage -lt 1) { $safePage = 1 }

                # pageSize=0 means All.  Do not apply a hard-coded upper
                # limit here; Get-StockStatusReport queries the real company
                # item count and normalizes against that value.
                $safePageSize = 100
                [int]::TryParse([string]$pageSizeVal, [ref]$safePageSize) | Out-Null
                if ($safePageSize -lt 0) { $safePageSize = 100 }

                if ($path -eq "/busy/reports/stock-status/snapshot") {
                    # Canonical full snapshot. Only AsOf changes the backend
                    # calculation. All tabs, filters and pagination are local.
                    $viewVal = "balances"
                    $fromVal = ""
                    $toVal = ""
                    # V15 hybrid filtering:
                    # Material Centre, Item Group and Item Search are backend
                    # filters. They are intentionally preserved from the query
                    # string so the fast SQL snapshot can reduce its dataset.
                    # All remaining controls stay frontend-only.
                    $materialCentresVal = ""
                    $statusVal = "all"
                    $includeZeroVal = "true"
                    $lowStockLevelVal = "5"
                    $valueByVal = "busy"
                    $unitModeVal = "both"
                    $showValueVal = "true"
                    $includeTransfersVal = "true"
                    $salePurchaseSeparateVal = "true"
                    $mastersModeVal = "all"
                    $showParentGroupVal = "true"
                    $safePage = 1
                    $safePageSize = 0

                    Write-Host (
                        "  [STOCK-SNAPSHOT] asOf='" +
                        $asOfVal +
                        "'; fast SQL snapshot; mc='" +
                        $materialCentreVal +
                        "'; group='" +
                        $itemGroupVal +
                        "'; search='" +
                        $searchVal +
                        "'; remaining filters local"
                    ) -ForegroundColor Green
                }

                # Keep this log while validating server-side pagination. It proves
                # that the browser actually sent the selected page and pageSize.
                Write-Host (
                    "  [STOCK-PAGING] requested page=$pageVal pageSize=$pageSizeVal -> page=$safePage pageSize=$safePageSize"
                ) -ForegroundColor DarkCyan

                $toBool = {
                    param([string]$Value, [bool]$Default)
                    if ([string]::IsNullOrWhiteSpace($Value)) { return $Default }
                    $v = $Value.Trim().ToLowerInvariant()
                    if ($v -in @("1", "true", "yes", "y", "on")) { return $true }
                    if ($v -in @("0", "false", "no", "n", "off")) { return $false }
                    return $Default
                }

                $result = Get-StockStatusReport `
                    -From                    $fromVal `
                    -To                      $toVal `
                    -AsOf                    $asOfVal `
                    -View                    $viewVal `
                    -MaterialCentre          $materialCentreVal `
                    -MaterialCentres         $materialCentresVal `
                    -ItemGroup               $itemGroupVal `
                    -Search                  $searchVal `
                    -Status                  $statusVal `
                    -IncludeZero             (& $toBool $includeZeroVal $true) `
                    -LowStockLevel           $safeLowStockLevel `
                    -ValueBy                 $valueByVal `
                    -UnitMode                $unitModeVal `
                    -ShowValue               (& $toBool $showValueVal $true) `
                    -IncludeStockTransfers   (& $toBool $includeTransfersVal $true) `
                    -ShowSalePurchaseSeparately (& $toBool $salePurchaseSeparateVal $true) `
                    -MastersMode             $mastersModeVal `
                    -ShowParentGroup         (& $toBool $showParentGroupVal $true) `
                    -Page                    $safePage `
                    -PageSize                $safePageSize `
                    -FastSnapshot            ($path -eq "/busy/reports/stock-status/snapshot") `
                    -InstanceId              $instanceId `
                    -CompanyCode             $companyCode

            } elseif ($path -eq "/busy/item-groups" -and $method -eq "GET") {
                $result = Get-ItemGroups -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/item-group" -and $method -eq "POST") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name) { $result = @{success=$false;error="name required"}; $response.StatusCode=400 } else { $result = Create-ItemGroup -Data $data -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/item-group" -and $method -eq "PUT") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name) { $result = @{success=$false;error="name required"}; $response.StatusCode=400 } else { $result = Update-ItemGroup -Data $data -InstanceId $instanceId -CompanyCode $companyCode }

            } elseif ($path -eq "/busy/items" -and $method -eq "GET") {
                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                if ($pageVal -eq "") { $pageVal = Get-QueryStringValue $request.QueryString "params[page]" "1" }

                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "30"
                if ($pageSizeVal -eq "") { $pageSizeVal = Get-QueryStringValue $request.QueryString "params[pageSize]" "30" }

                $catVal = Get-QueryStringValue $request.QueryString "category" ""
                if ($catVal -eq "") { $catVal = Get-QueryStringValue $request.QueryString "params[category]" "" }

                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                $result = Get-Items `
                    -Category    $catVal `
                    -Search      $searchVal `
                    -Page        ([int]$pageVal) `
                    -PageSize    ([int]$pageSizeVal) `
                    -InstanceId  $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq '/busy/offline/catalog-scope' -and $method -eq 'GET') {
                # C260: current, authenticated fiscal and exact-list access signatures.
                # No masters are returned by this route.
                $catalogTypeText = Get-QueryStringValue $request.QueryString 'vchType' ''
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $response.StatusCode = 401
                    $result = @{success=$false;error='BUSY user authentication is required.'}
                } elseif ($catalogTypeText -notin @('2','3','4','9','10','11','12','13','26','27')) {
                    $response.StatusCode = 400
                    $result = @{success=$false;error='Invalid catalog voucher type.'}
                } else {
                    $result = Get-C260CatalogScope -AuthResult $authResult -VchType ([int]$catalogTypeText) -InstanceId $instanceId -CompanyCode $companyCode
                }

            } elseif ((@('/busy/offline/sales/items', '/busy/offline/purchase/items', '/busy/offline/documents/items') -contains $path) -and $method -eq "GET") {
                # Voucher-specific, authenticated, paginated native-master catalog.
                # Document types have their OWN item-group permissions; never
                # reuse Sale (9) or Purchase (2) access for Orders/Quotations.
                $catalogVchType = if ($path -eq '/busy/offline/purchase/items') { 2 }
                    elseif ($path -eq '/busy/offline/sales/items') { 9 }
                    else {
                        $documentVchType = Get-QueryStringValue $request.QueryString 'vchType' ''
                        if (@('3','4','10','11','12','13','26','27') -contains $documentVchType) { [int]$documentVchType }
                        else { 0 }
                    }
                if ($catalogVchType -eq 0) {
                    $response.StatusCode = 400
                    $result = @{success=$false;error='Offline document item catalog supports Delivery Order (11), Sale Return (3), GRN (4), Purchase Return (10), and Orders/Quotations (12,13,26,27). Rejecting an unsupported type.'}
                }
                elseif (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $response.StatusCode = 401
                    $result = @{success=$false;error='BUSY user authentication is required.'}
                }
                else {
                    $catalogAccess = Get-ItemGroupAccessForAuthUser `
                        -AuthResult $authResult -VchType $catalogVchType `
                        -InstanceId $instanceId -CompanyCode $companyCode `
                        -RequireAuth $true
                    $isAdminCatalog = Test-IsPermissionAdminUser -User $authResult.user
                    $pageText = Get-QueryStringValue $request.QueryString 'page' '1'
                    $sizeText = Get-QueryStringValue $request.QueryString 'pageSize' '200'
                    $catalogPage = 1; $catalogSize = 200
                    [void][int]::TryParse([string]$pageText, [ref]$catalogPage)
                    [void][int]::TryParse([string]$sizeText, [ref]$catalogSize)
                    $c260Expected = Get-QueryStringValue $request.QueryString 'c260Scope' ''
                    if ($c260Expected -and $c260Expected -cne (Get-C260CatalogAccessKey -Kind items -Access $catalogAccess -IsAdmin $isAdminCatalog)) {
                        $response.StatusCode = 409
                        $result = @{success=$false;error='Item catalog permissions changed. Recheck current scope before retrying.'}
                    }
                    elseif (-not $isAdminCatalog -and @($catalogAccess.groupCodes).Count -eq 0) {
                        $result = @{success=$true;data=@();total=0;page=1;pageSize=200;totalPages=1}
                    }
                    else {
                        $result = Get-OfflineVoucherItemPage `
                            -InstanceId $instanceId -CompanyCode $companyCode `
                            -AllowedGroupCodes @($catalogAccess.groupCodes) `
                            -AllowAllItems ([bool]$isAdminCatalog) `
                            -Page $catalogPage -PageSize $catalogSize `
                            -C260FiscalKey (Get-QueryStringValue $request.QueryString 'c260Fiscal' '')
                    }
                }

            } elseif ($path -eq '/busy/offline/items/native-details' -and $method -eq 'GET') {
                # E15: Native READ-ONLY master details in small batches, scoped by
                # authenticated company and voucher-specific item permissions.
                if (-not $requireAuth -or $null -eq $authResult -or $null -eq $authResult.user) {
                    $result = @{success=$false;error='BUSY user authentication is required.'}
                }
                else {
                    $typeText = Get-QueryStringValue $request.QueryString 'vchType' ''
                    $codesText = Get-QueryStringValue $request.QueryString 'codes' ''
                    if ((@('2','3','4','9','10','11','12','13','26','27') -notcontains $typeText) -or
                        $codesText -notmatch '^\d+(,\d+){0,19}$' -or $codesText.Length -gt 220) {
                        $result = @{success=$false;error='Invalid item batch request.'}
                    }
                    else {
                        $itemCodes = @($codesText.Split(',') | ForEach-Object { [int]$_ })
                        $catalogAccess = Get-ItemGroupAccessForAuthUser `
                            -AuthResult $authResult -VchType ([int]$typeText) `
                            -InstanceId $instanceId -CompanyCode $companyCode -RequireAuth $true
                        $isAdminCatalog = Test-IsPermissionAdminUser -User $authResult.user
                        $result = Get-OfflineVoucherNativeItemDetailsBatch `
                            -InstanceId $instanceId -CompanyCode $companyCode `
                            -Codes $itemCodes -AllowedGroupCodes @($catalogAccess.groupCodes) `
                            -AllowAllItems ([bool]$isAdminCatalog) `
                            -C260FiscalKey (Get-QueryStringValue $request.QueryString 'c260Fiscal' '')
                    }
                }

            } elseif ($path -eq "/busy/vouchers/items" -and $method -eq "GET") {
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                if ($pageVal -eq "") { $pageVal = Get-QueryStringValue $request.QueryString "params[page]" "1" }

                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "30"
                if ($pageSizeVal -eq "") { $pageSizeVal = Get-QueryStringValue $request.QueryString "params[pageSize]" "30" }

                $itemPage = 1
                $itemPageSize = 30
                [void][int]::TryParse([string]$pageVal, [ref]$itemPage)
                [void][int]::TryParse([string]$pageSizeVal, [ref]$itemPageSize)
                if ($itemPage -lt 1) { $itemPage = 1 }
                if ($itemPageSize -lt 1) { $itemPageSize = 30 }
                if ($itemPageSize -gt 30) { $itemPageSize = 30 }

                $vchTypeVal = Get-QueryStringValue $request.QueryString "vchType" "0"
                if ($vchTypeVal -eq "") { $vchTypeVal = Get-QueryStringValue $request.QueryString "params[vchType]" "0" }

                $itemVchType = 0
                [void][int]::TryParse([string]$vchTypeVal, [ref]$itemVchType)

                # /busy/vouchers/items is the voucher picker endpoint. A normal
                # authenticated user must send the active voucher type so the
                # server can apply the correct M2.itemGroupCodes permission.
                # Admins and trusted internal calls retain their existing path.
                if (
                    $requireAuth -and
                    $itemVchType -le 0 -and
                    -not (Test-IsPermissionAdminUser -User $authResult.user)
                ) {
                    Write-Host "  [ITEM ACCESS] user=$($authResult.user.name) vchType=0 -> fail closed" -ForegroundColor Yellow
                    $result = @{ success=$true; total=0; data=@() }
                }
                else {
                    $itemAccess = Get-ItemGroupAccessForAuthUser `
                        -AuthResult $authResult `
                        -VchType $itemVchType `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode `
                        -RequireAuth $requireAuth

                    $userNameForLog = ""
                    if ($null -ne $authResult -and $null -ne $authResult.user) {
                        $userNameForLog = [string]$authResult.user.name
                    }

                    Write-Host (
                        "  [ITEM ACCESS] user={0} vchType={1} enforce={2} groups=[{3}] adminAll={4}" -f `
                        $userNameForLog, `
                        $itemVchType, `
                        [bool]$itemAccess.enforce, `
                        (@($itemAccess.groupCodes) -join ","), `
                        [bool]$itemAccess.allItems
                    ) -ForegroundColor DarkCyan

                    if (
                        $itemAccess.enforce -and
                        -not [bool]$itemAccess.allItems -and
                        @($itemAccess.groupCodes).Count -eq 0
                    ) {
                        $result = @{ success=$true; total=0; data=@() }
                    }
                    else {
                        if (
                            $itemAccess.enforce -and
                            -not [bool]$itemAccess.allItems
                        ) {
                            # Item searching belongs in items.ps1. The route only
                            # supplies the already-resolved permission group codes.
                            #
                            # Get-ItemsForVoucher applies the Item Group branch
                            # restriction INSIDE its existing Master1 search before
                            # TOP 30 is applied. This keeps the normal-user path as
                            # close as possible to the already-fast admin path.
                            $itemSearchStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

                            $result = Get-ItemsForVoucher `
                                -Search $searchVal `
                                -AllowedGroupCodes @($itemAccess.groupCodes) `
                                -EnforceGroupAccess $true `
                                -MaxResults $itemPageSize `
                                -InstanceId $instanceId `
                                -CompanyCode $companyCode

                            $itemSearchStopwatch.Stop()

                            Write-Host (
                                "  [ITEM ACCESS RESULT] user={0} vchType={1} search='{2}' returned={3} elapsedMs={4} path=ITEMS_MODULE" -f `
                                $userNameForLog, `
                                $itemVchType, `
                                $searchVal, `
                                @($result.data).Count, `
                                [int]$itemSearchStopwatch.ElapsedMilliseconds
                            ) -ForegroundColor DarkGreen
                        }
                        else {
                            # Admin / trusted internal users are allowed to see
                            # every item. The old path called Get-ItemsForVoucher
                            # without group filtering, which could initialize
                            # BUSY COM for stock-enriched search and freeze this
                            # single-threaded PowerShell server for many seconds.
                            #
                            # Reuse the existing FAST item-module path instead:
                            # resolve every Item Group directly from Master1 and
                            # pass those codes through the same branch already
                            # used successfully for permission-restricted users.
                            $allItemGroups = Get-AllItemGroupPermissionNodes `
                                -InstanceId $instanceId `
                                -CompanyCode $companyCode

                            if (-not $allItemGroups.success) {
                                $result = @{
                                    success = $false
                                    error = if ($allItemGroups.error) {
                                        [string]$allItemGroups.error
                                    }
                                    else {
                                        "Could not load BUSY Item Groups."
                                    }
                                    data = @()
                                }
                            }
                            else {
                                $allItemGroupCodes = @(
                                    @($allItemGroups.data) |
                                    ForEach-Object {
                                        $code = 0
                                        if (
                                            [int]::TryParse(
                                                [string]$_.code,
                                                [ref]$code
                                            ) -and
                                            $code -gt 0
                                        ) {
                                            $code
                                        }
                                    } |
                                    Select-Object -Unique
                                )

                                $itemSearchStopwatch =
                                    [System.Diagnostics.Stopwatch]::StartNew()

                                $result = Get-ItemsForVoucher `
                                    -Search $searchVal `
                                    -AllowedGroupCodes $allItemGroupCodes `
                                    -EnforceGroupAccess $true `
                                    -MaxResults $itemPageSize `
                                    -InstanceId $instanceId `
                                    -CompanyCode $companyCode

                                $itemSearchStopwatch.Stop()

                                Write-Host (
                                    "  [ITEMS-FAST-ADMIN] user={0} vchType={1} search='{2}' groups={3} returned={4} elapsedMs={5}" -f
                                    $userNameForLog,
                                    $itemVchType,
                                    $searchVal,
                                    $allItemGroupCodes.Count,
                                    @($result.data).Count,
                                    [int]$itemSearchStopwatch.ElapsedMilliseconds
                                ) -ForegroundColor DarkGreen
                            }
                        }
                    }
                }

            } elseif ($path -eq "/busy/vouchers/item-cost" -and $method -eq "GET") {
                # ---------------------------------------------------------
                # Material-centre-specific current average inventory cost.
                #
                # Used by consumed rows in Stock Journal and Production.
                # Cost = remaining stock value / remaining stock quantity.
                # ---------------------------------------------------------
                $codeStr = Get-QueryStringValue $request.QueryString "code" ""
                if ($codeStr -eq "") {
                    $codeStr = Get-QueryStringValue $request.QueryString "params[code]" ""
                }

                $materialCentreVal = Get-QueryStringValue $request.QueryString "materialCentre" ""
                if ($materialCentreVal -eq "") {
                    $materialCentreVal = Get-QueryStringValue $request.QueryString "params[materialCentre]" ""
                }

                $asOfVal = Get-QueryStringValue $request.QueryString "asOf" ""
                if ($asOfVal -eq "") {
                    $asOfVal = Get-QueryStringValue $request.QueryString "params[asOf]" ""
                }
                if ($asOfVal -eq "") {
                    $asOfVal = Get-QueryStringValue $request.QueryString "date" ""
                }

                # Optional edit-mode safeguard: exclude the voucher being edited
                # so its already-posted stock movement does not affect the cost
                # calculated immediately before that voucher.
                $excludeVchCodeStr = Get-QueryStringValue $request.QueryString "excludeVchCode" "0"
                if ($excludeVchCodeStr -eq "") {
                    $excludeVchCodeStr = Get-QueryStringValue $request.QueryString "params[excludeVchCode]" "0"
                }
                $excludeVchCode = 0
                $null = [int]::TryParse($excludeVchCodeStr.ToString(), [ref]$excludeVchCode)

                $itemCode = 0
                $isValidCode = $false

                if (-not [string]::IsNullOrWhiteSpace($codeStr)) {
                    $isValidCode = [int]::TryParse(
                        $codeStr.ToString(),
                        [ref]$itemCode
                    )
                }

                if (-not $isValidCode -or $itemCode -le 0) {
                    $result = @{
                        success = $false
                        error   = "Valid item code is required"
                    }
                    $response.StatusCode = 400
                }
                elseif ([string]::IsNullOrWhiteSpace($materialCentreVal)) {
                    $result = @{
                        success = $false
                        error   = "Material centre is required"
                    }
                    $response.StatusCode = 400
                }
                else {
                    $result = Get-ItemMaterialCentreAverageCost `
                        -ItemCode       $itemCode `
                        -MaterialCentre $materialCentreVal `
                        -AsOf           $asOfVal `
                        -ExcludeVchCode $excludeVchCode `
                        -InstanceId     $instanceId `
                        -CompanyCode    $companyCode

                    if ($null -ne $result -and $result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/vouchers/item-detail" -and $method -eq "GET") {
                $codeStr = Get-QueryStringValue $request.QueryString "code" ""
                if ($codeStr -eq "") {
                    $codeStr = Get-QueryStringValue $request.QueryString "params[code]" ""
                }

                $itemCode = 0
                $isValidCode = $false

                if (-not [string]::IsNullOrWhiteSpace($codeStr)) {
                    $isValidCode = [int]::TryParse(
                        $codeStr.ToString(),
                        [ref]$itemCode
                    )
                }

                if (-not $isValidCode -or $itemCode -le 0) {
                    $result = @{
                        success = $false
                        error   = "Valid item code is required"
                    }
                    $response.StatusCode = 400
                } else {
                    $result = Get-VoucherItemDetail `
                        -Code        $itemCode `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/item" -and $method -eq "GET") {
                $codeStr = $request.QueryString["code"]
                if (-not $codeStr) { $result = @{success=$false;error="code required"}; $response.StatusCode=400 } else { $result = Get-ItemByCode -Code ([int]$codeStr) -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/item/detail" -and $method -eq "GET") {
                $codeStr = $request.QueryString["code"]
                if (-not $codeStr) { $result = @{success=$false;error="code required"}; $response.StatusCode=400 } else { $result = Get-ItemDetail -Code ([int]$codeStr) -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/item" -and $method -eq "POST") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name -or -not $data.group) { $result = @{success=$false;error="name and group required"}; $response.StatusCode=400 } else { $result = Create-Item -Data $data -InstanceId $instanceId -CompanyCode $companyCode }
            } elseif ($path -eq "/busy/item" -and $method -eq "PUT") {
                $data = Read-RequestBody $request | ConvertFrom-Json
                if (-not $data.name -or -not $data.group) { $result = @{success=$false;error="name and group required"}; $response.StatusCode=400 } else { $result = Update-Item -Data $data -InstanceId $instanceId -CompanyCode $companyCode }

            } elseif ($path -eq "/busy/item-group-access-tree" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-AllItemGroupPermissionNodes `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq "/busy/account-lookup" -and $method -eq "GET") {
                # Voucher Settings POS account picker. Keep this admin-only because
                # the endpoint exposes the company ledger master.
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") {
                    $searchVal = Get-QueryStringValue $request.QueryString "params[search]" ""
                }

                $limitVal = Get-QueryStringValue $request.QueryString "limit" "50"
                if ($limitVal -eq "") {
                    $limitVal = Get-QueryStringValue $request.QueryString "params[limit]" "50"
                }

                $lookupLimit = 50
                try { $lookupLimit = [int]$limitVal } catch { $lookupLimit = 50 }

                $result = Get-AccountLookup `
                    -Search $searchVal `
                    -Limit $lookupLimit `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq "/busy/account-access-tree" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-AllAccountPermissionNodes `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq "/busy/party-account-groups" -and $method -eq "GET") {
                if ($requireAuth -and -not (Test-IsPermissionAdminUser -User $authResult.user)) {
                    Send-Response $response @{ success=$false; error="Super User permission is required." } 403
                    continue
                }

                $result = Get-PartyAccountGroups `
                    -InstanceId $instanceId `
                    -CompanyCode $companyCode

            } elseif ($path -eq "/busy/parties" -and $method -eq "GET") {
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                $pageVal = Get-QueryStringValue $request.QueryString "page" "1"
                if ($pageVal -eq "") { $pageVal = Get-QueryStringValue $request.QueryString "params[page]" "1" }

                $pageSizeVal = Get-QueryStringValue $request.QueryString "pageSize" "30"
                if ($pageSizeVal -eq "") { $pageSizeVal = Get-QueryStringValue $request.QueryString "params[pageSize]" "30" }

                $cashBankVal = Get-QueryStringValue $request.QueryString "cashBankOnly" "false"
                if ($cashBankVal -eq "") { $cashBankVal = Get-QueryStringValue $request.QueryString "params[cashBankOnly]" "false" }
                $isCashBankOnly = ($cashBankVal -eq "true" -or $cashBankVal -eq "1")

                $vchTypeVal = Get-QueryStringValue $request.QueryString "vchType" "0"
                if ($vchTypeVal -eq "") { $vchTypeVal = Get-QueryStringValue $request.QueryString "params[vchType]" "0" }
                $partyVchType = 0
                [void][int]::TryParse([string]$vchTypeVal, [ref]$partyVchType)

                # Normal authenticated users must never get the generic,
                # unrestricted account list because vchType was accidentally
                # omitted. Admin screens may still use the generic endpoint.
                if (
                    $requireAuth -and
                    $partyVchType -le 0 -and
                    $null -ne $authResult -and
                    $null -ne $authResult.user -and
                    -not (Test-IsPermissionAdminUser -User $authResult.user)
                ) {
                    $result = @{
                        success    = $true
                        total      = 0
                        page       = ([int]$pageVal)
                        pageSize   = ([int]$pageSizeVal)
                        totalPages = 1
                        data       = @()
                    }
                    Send-Response $response $result
                    Write-Host "  [PARTY ACCESS] Blocked generic /busy/parties call for normal user because vchType was missing." -ForegroundColor Yellow
                    continue
                }

                $activePartyUser = if ($null -ne $authResult -and $null -ne $authResult.user) { [string]$authResult.user.name } else { "internal" }

                if (Test-IsDebitCreditAccessVoucherType -VchType $partyVchType) {
                    $dcVal = Get-QueryStringValue $request.QueryString "dc" ""
                    if ($dcVal -eq "") { $dcVal = Get-QueryStringValue $request.QueryString "params[dc]" "" }
                    $dcVal = ([string]$dcVal).Trim().ToUpperInvariant()

                    if (
                        $requireAuth -and
                        $null -ne $authResult -and
                        $null -ne $authResult.user -and
                        -not (Test-IsPermissionAdminUser -User $authResult.user) -and
                        ($dcVal -ne "D" -and $dcVal -ne "C")
                    ) {
                        $result = @{ success=$true; total=0; page=([int]$pageVal); pageSize=([int]$pageSizeVal); totalPages=1; data=@() }
                        Send-Response $response $result
                        Write-Host "  [ACCOUNT SIDE ACCESS] Blocked Journal/Contra account request because dc=D/C was missing." -ForegroundColor Yellow
                        continue
                    }

                    # Admins can request either side. If no dc is supplied for an
                    # admin utility screen, default to Debit only because both
                    # sides are unrestricted for admins anyway.
                    if ($dcVal -ne "D" -and $dcVal -ne "C") { $dcVal = "D" }

                    $sideAccess = Get-AccountSideAccessForAuthUser `
                        -AuthResult $authResult `
                        -VchType $partyVchType `
                        -Dc $dcVal `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode `
                        -RequireAuth $requireAuth

                    Write-Host "  [ACCOUNT SIDE ACCESS] user=$activePartyUser vchType=$partyVchType dc=$dcVal groups=[$(@($sideAccess.groupCodes) -join ',')] accounts=[$(@($sideAccess.accountCodes) -join ',')] adminAll=$($sideAccess.allAccounts)" -ForegroundColor DarkCyan

                    $result = Get-Parties `
                        -Search       $searchVal `
                        -CashBankOnly $isCashBankOnly `
                        -Page         ([int]$pageVal) `
                        -PageSize     ([int]$pageSizeVal) `
                        -InstanceId   $instanceId `
                        -CompanyCode  $companyCode `
                        -AllowedGroupCodes @($sideAccess.groupCodes) `
                        -AllowedAccountCodes @($sideAccess.accountCodes) `
                        -EnforceAllAccountAccess ([bool]$sideAccess.enforce) `
                        -AllowAllAccounts ([bool]$sideAccess.allAccounts)
                }
                else {
                    $partyAccess = Get-PartyGroupAccessForAuthUser `
                        -AuthResult $authResult `
                        -VchType $partyVchType `
                        -InstanceId $instanceId `
                        -CompanyCode $companyCode `
                        -RequireAuth $requireAuth

                    $activePartyGroups = (@($partyAccess.groupCodes) -join ",")
                    Write-Host "  [PARTY ACCESS] user=$activePartyUser vchType=$partyVchType enforce=$($partyAccess.enforce) groups=[$activePartyGroups] adminAll=$($partyAccess.allEligibleRoots)" -ForegroundColor DarkCyan

                    $c260Expected = Get-QueryStringValue $request.QueryString 'c260Scope' ''
                    if ($c260Expected -and ($isCashBankOnly -or $searchVal -ne '' -or -not $requireAuth -or $c260Expected -cne (Get-C260CatalogAccessKey -Kind parties -Access $partyAccess))) {
                        $response.StatusCode = 409
                        $result = @{success=$false;error='Party catalog permissions changed. Recheck current scope before retrying.'}
                    } else {
                        $result = Get-Parties `
                            -Search       $searchVal `
                            -CashBankOnly $isCashBankOnly `
                            -Page         ([int]$pageVal) `
                            -PageSize     ([int]$pageSizeVal) `
                            -InstanceId   $instanceId `
                            -CompanyCode  $companyCode `
                            -AllowedGroupCodes @($partyAccess.groupCodes) `
                            -EnforceGroupAccess ([bool]$partyAccess.enforce) `
                            -AllowAllEligibleRoots ([bool]$partyAccess.allEligibleRoots) `
                            -C260FiscalKey (Get-QueryStringValue $request.QueryString 'c260Fiscal' '')
                    }
                }

            } elseif ($path -eq "/busy/cash-bank-accounts" -and $method -eq "GET") {
                $searchVal = Get-QueryStringValue $request.QueryString "search" ""
                if ($searchVal -eq "") { $searchVal = Get-QueryStringValue $request.QueryString "params[search]" "" }

                $result = Get-CashBankAccounts `
                    -Search      $searchVal `
                    -InstanceId  $instanceId `
                    -CompanyCode $companyCode
             }elseif ($path -eq "/busy/units" -and $method -eq "GET") {
                $result = Get-Units -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/tax-categories" -and $method -eq "GET") {
                $result = Get-TaxCategories -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/bill-sundries" -and $method -eq "GET") {
                $result = Get-BillSundries -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/salesmen" -and $method -eq "GET") {
                $result = Get-Salesmen -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/material-centers" -and $method -eq "GET") {
                $result = Get-MaterialCenters -InstanceId $instanceId -CompanyCode $companyCode

            # --- MISC UTILITIES & CONFIGURATIONS ---
            } elseif ($path -eq "/busy/numbering-config" -and $method -eq "GET") {
                $vchTypeStr = Get-QueryStringValue $request.QueryString "vchType" ""
                if ([string]::IsNullOrWhiteSpace($vchTypeStr)) {
                    $vchTypeStr = Get-QueryStringValue $request.QueryString "params[vchType]" ""
                }

                $seriesName = Get-QueryStringValue $request.QueryString "seriesName" ""
                if ([string]::IsNullOrWhiteSpace($seriesName)) {
                    $seriesName = Get-QueryStringValue $request.QueryString "params[seriesName]" ""
                }

                $voucherDate = Get-QueryStringValue $request.QueryString "voucherDate" ""
                if ([string]::IsNullOrWhiteSpace($voucherDate)) {
                    $voucherDate = Get-QueryStringValue $request.QueryString "params[voucherDate]" ""
                }

                if (
                    [string]::IsNullOrWhiteSpace($vchTypeStr) -or
                    [string]::IsNullOrWhiteSpace($seriesName)
                ) {
                    $result = @{
                        success = $false
                        error   = "vchType and seriesName required"
                    }
                    $response.StatusCode = 400
                } else {
                    $numberingUserName = ""

                    try {
                        if (
                            $requireAuth -and
                            $null -ne $authResult -and
                            $null -ne $authResult.user
                        ) {
                            $numberingUserName =
                                ([string]$authResult.user.name).Trim()
                        }
                    }
                    catch {}

                    if (
                        Get-Command Get-WebApprovalAwareNumberingConfig `
                            -ErrorAction SilentlyContinue
                    ) {
                        $result = Get-WebApprovalAwareNumberingConfig `
                            -VchType ([int]$vchTypeStr) `
                            -SeriesName $seriesName.Trim() `
                            -VoucherDate $voucherDate `
                            -UserName $numberingUserName `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode
                    }
                    else {
                        # Safe compatibility fallback if the Web Approval
                        # module is not installed.
                        $result = Get-EffectiveNumberingConfig `
                            -VchType ([int]$vchTypeStr) `
                            -SeriesName $seriesName.Trim() `
                            -VoucherDate $voucherDate `
                            -InstanceId $instanceId `
                            -CompanyCode $companyCode
                    }

                    if ($result.success -eq $false) {
                        $response.StatusCode = 400
                    }
                }

            } elseif ($path -eq "/busy/voucher-series" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $vchType = 0
                if ($vchTypeStr) { try { $vchType = [int]$vchTypeStr } catch {} }
                $result = Get-VoucherSeries -VchType $vchType -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/voucher-types" -and $method -eq "GET") {
                $typeParam = Get-QueryStringValue $request.QueryString "type" "All"
                $result = Get-VoucherTypes -Type $typeParam -InstanceId $instanceId -CompanyCode $companyCode
            } elseif ($path -eq "/busy/input-types" -and $method -eq "GET") {
                $result = Get-VoucherInputTypes
            } elseif ($path -eq "/busy/cache/clear" -and $method -eq "POST") {
                Clear-Cache
                $result = @{success=$true; message="All caches cleared"}

            # --- OPTIONAL FIELDS ROUTING ---
            } elseif ($path -eq "/busy/voucher/optional-fields-config" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $seriesName = Get-QueryStringValue $request.QueryString "seriesName" ""
                if ($seriesName -eq "") { $seriesName = Get-QueryStringValue $request.QueryString "params[seriesName]" "" }

                if (-not $vchTypeStr -or $seriesName -eq "") {
                    $result = @{ success = $false; error = "vchType and seriesName required" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-VoucherOptionalFields `
                        -VchType     ([int]$vchTypeStr) `
                        -SeriesName  $seriesName `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }

            } elseif ($path -eq "/busy/voucher/optional-fields-values" -and $method -eq "GET") {
                $vchTypeStr = $request.QueryString["vchType"]
                if (-not $vchTypeStr) { $vchTypeStr = $request.QueryString["params[vchType]"] }

                $seriesName = Get-QueryStringValue $request.QueryString "seriesName" ""
                if ($seriesName -eq "") { $seriesName = Get-QueryStringValue $request.QueryString "params[seriesName]" "" }

                $fieldKeyStr = Get-QueryStringValue $request.QueryString "fieldNo" ""
                if ($fieldKeyStr -eq "") { $fieldKeyStr = Get-QueryStringValue $request.QueryString "params[fieldNo]" "" }
                
                $fieldNo = 1
                if ($fieldKeyStr -match "OptionField(\d+)") {
                    $fieldNo = [int]$Matches[1]
                } elseif ($fieldKeyStr -ne "") {
                    $fieldNo = [int]$fieldKeyStr
                }

                if (-not $vchTypeStr -or $seriesName -eq "" -or $fieldNo -eq 0) {
                    $result = @{ success = $false; error = "vchType, seriesName, and fieldNo required" }
                    $response.StatusCode = 400
                } else {
                    $result = Get-OptionalFieldMasterValues `
                        -VchType     ([int]$vchTypeStr) `
                        -SeriesName  $seriesName `
                        -FieldNo     $fieldNo `
                        -InstanceId  $instanceId `
                        -CompanyCode $companyCode
                }
            } else {
                $result = @{success=$false; error="Endpoint not found: $method $path"}
                $response.StatusCode = 404
            }

            if ($script:BusyBridgeServiceMode -eq 'Offline' -and $method -eq 'GET' -and $script:C258ReadDeferred) {
                Send-Response $response (New-C258ReadDeferredResponse) 503
                continue
            }
            Send-Response $response $result

            if ($result -and $result.success -eq $true) { Write-Host "[OK] $path" -ForegroundColor Green }
            else { Write-Host "  [FAIL] $($result.error)" -ForegroundColor Red }

        } catch {
            Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
            if ($script:BusyBridgeServiceMode -eq 'Offline' -and $method -eq 'GET' -and $script:C258ReadDeferred) {
                Send-Response $response (New-C258ReadDeferredResponse) 503
            } else {
                Send-Response $response @{success=$false; error=$_.Exception.Message} 500
            }
        } finally {
            try {
                if($c258Dispatch -and $null -ne $script:C258Native -and $method -in @('POST','PUT','PATCH','DELETE') -and $path -like '/busy/*'){
                    if($path -eq '/busy/offline-vouchers/sync' -and $method -eq 'POST'){
                        if(Test-C259SyncCachePublication $c259SyncInvoked $c259SyncPreview $result){
                            Publish-C258CacheGeneration
                        }
                    } elseif((Get-OfflineSyncPropertyValue -Object $result -Names @('previewOnly') -DefaultValue $false) -ne $true){
                        # Other mutation paths retain the C258 policy.
                        Publish-C258CacheGeneration
                    }
                }
            } finally {
                $script:C258RequestActive=$false
                Exit-C258Mutex $script:C258Native
                $script:C258Native=$null
                Exit-C258Mutex $c258Foreground
                Exit-C258Mutex $c258Backup
            }
        }
    }
}