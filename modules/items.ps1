# modules/items.ps1
# Item & Item Group Management (Access & SQL Server Dialect Compatible)

. "$PSScriptRoot\connection.ps1"
. "$PSScriptRoot\utils.ps1"

function ConvertTo-ItemXmlSafe {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return "" }
    $Value = $Value -replace '&',  '&amp;' -replace '<',  '&lt;' -replace '>',  '&gt;' -replace '"',  '&quot;' -replace "'",  '&apos;'
    return $Value
}

function Clear-ItemCaches {
    param([string]$InstanceId = "", [string]$CompanyCode = "")
    $prefix = "$InstanceId|$CompanyCode|"
    Clear-Cache "${prefix}item-groups"; Clear-Cache "${prefix}items-all"
    if ($null -ne $script:_cache) {
        $keysToRemove = @(); foreach ($k in $script:_cache.Keys) { if ($k -like "${prefix}items|*" -or $k -like "${prefix}item|*") { $keysToRemove += $k } }
        foreach ($k in $keysToRemove) { $script:_cache.Remove($k) }
    }

    # Item-group permissions use a lightweight hierarchy cache so voucher
    # searches do not have to reload the Item Group tree on every keystroke.
    if ($null -ne $script:VoucherItemGroupHierarchyCache) {
        $cacheKey = "$InstanceId|$CompanyCode".ToLowerInvariant()
        if ($script:VoucherItemGroupHierarchyCache.ContainsKey($cacheKey)) {
            $script:VoucherItemGroupHierarchyCache.Remove($cacheKey)
        }
    }
}

function Get-Items {
    param(
        [string]$Category    = "",
        [string]$Search      = "",
        [string]$InstanceId  = "",
        [string]$CompanyCode = "",
        [int]$Page           = 1,
        [int]$PageSize       = 30
    )

    if ($Page -lt 1)     { $Page = 1 }
    if ($PageSize -lt 1) { $PageSize = 30 }

    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
    if (-not $fi) { return @{ success = $false; error = "BUSY connection failed" } }

    try {
        # Dynamically resolve dialect wildcard matching (% for SQL, * for Access)
        $dbType = 0
        if ($script:ActiveConnection -ne $null) {
            $instance = Get-InstanceConfig -InstanceId $script:ActiveInstanceId
            if ($null -ne $instance -and $null -ne $instance.dbType) {
                $dbType = [int]$instance.dbType
            }
        }
        $wildcard = if ($dbType -eq 1) { "%" } else { "*" }

        $where = "MasterType = 6"
        if ($Category -ne "") {
            $safeCat = $Category -replace "'", "''"
            $where += " AND ParentGrp = (SELECT Code FROM Master1 WHERE Name = '$safeCat' AND MasterType = 5)"
        }
        if ($Search -ne "") {
            $safeSearch = $Search -replace "'", "''"
            $where += " AND (Name LIKE '$wildcard$safeSearch$wildcard' OR Alias LIKE '$wildcard$safeSearch$wildcard')"
        }

        $countRst = $fi.GetRecordset("SELECT COUNT(*) AS TotalCount FROM Master1 WHERE $where")
        $totalRecords = 0
        if ($countRst -and -not $countRst.EOF) {
            $totalRecords = [int]$countRst.Fields.Item("TotalCount").Value
            try { $countRst.Close() } catch {}
        }
        $totalPages = [Math]::Max(1, [Math]::Ceiling($totalRecords / $PageSize))

        if ($totalRecords -eq 0) {
            return @{ success = $true; total = 0; page = $Page; pageSize = $PageSize; totalPages = 1; data = @() }
        }

        $offset  = ($Page - 1) * $PageSize
        $pageQry = "SELECT TOP $($offset + $PageSize) Master1.Code FROM Master1 WHERE $where ORDER BY Master1.Name"
        $pageRst = $fi.GetRecordset($pageQry)

        $pageCodes = [System.Collections.Generic.List[int]]::new()
        if ($pageRst -and $pageRst.RecordCount -gt 0) {
            $pageRst.MoveFirst()
            $skip = 0
            while (-not $pageRst.EOF) {
                if ($skip -lt $offset) { $skip++; $pageRst.MoveNext(); continue }
                $cRaw = $pageRst.Fields.Item("Code").Value
                if ($cRaw -ne [System.DBNull]::Value) { $pageCodes.Add([int][string]$cRaw) }
                $pageRst.MoveNext()
            }
            try { $pageRst.Close() } catch {}
        }

        if ($pageCodes.Count -eq 0) {
            return @{ success = $true; total = $totalRecords; page = $Page; pageSize = $PageSize; totalPages = $totalPages; data = @() }
        }

        $inList = $pageCodes -join ","

        $mcNameMap = @{}
        try {
            $mcRst = $fi.GetRecordset("SELECT Code, Name FROM Master1 WHERE MasterType = 11")
            if ($mcRst -and $mcRst.RecordCount -gt 0) {
                $mcRst.MoveFirst()
                while (-not $mcRst.EOF) {
                    $c = $mcRst.Fields.Item("Code").Value
                    $n = $mcRst.Fields.Item("Name").Value
                    if ($c -ne [System.DBNull]::Value) {
                        $mcNameMap[$c.ToString().Trim()] = if ($n -ne [System.DBNull]::Value) { $n.ToString().Trim() } else { "" }
                    }
                    $mcRst.MoveNext()
                }
                try { $mcRst.Close() } catch {}
            }
        } catch {}

        $opStockMap = @{}
        try {
            $opRst = $fi.GetRecordset(
                "SELECT MasterCode1 AS ItemCode, MasterCode2 AS MCCode, D1 AS OpQty FROM Tran4 WHERE RecType = 0 AND MasterCode1 IN ($inList)"
            )
            if ($opRst -and $opRst.RecordCount -gt 0) {
                $opRst.MoveFirst()
                while (-not $opRst.EOF) {
                    $iRaw = $opRst.Fields.Item("ItemCode").Value
                    if ($iRaw -ne [System.DBNull]::Value) {
                        $iCode  = [int][string]$iRaw
                        $mcCode = ""
                        $mcRaw  = $opRst.Fields.Item("MCCode").Value
                        if ($mcRaw -ne [System.DBNull]::Value) { $mcCode = $mcRaw.ToString().Trim() }
                        $mcName = if ($mcNameMap.ContainsKey($mcCode)) { $mcNameMap[$mcCode] } else { "Default" }
                        if ([string]::IsNullOrEmpty($mcName)) { $mcName = "Default" }
                        $qty = 0.0
                        $qRaw = $opRst.Fields.Item("OpQty").Value
                        if ($qRaw -ne [System.DBNull]::Value) {
                            [double]::TryParse($qRaw.ToString(), [System.Globalization.NumberStyles]::Any,
                                [System.Globalization.CultureInfo]::InvariantCulture, [ref]$qty) | Out-Null
                        }
                        if (-not $opStockMap.ContainsKey($iCode)) { $opStockMap[$iCode] = @{ total = 0.0; mcMap = @{} } }
                        $opStockMap[$iCode].total += $qty
                        if (-not $opStockMap[$iCode].mcMap.ContainsKey($mcName)) { $opStockMap[$iCode].mcMap[$mcName] = 0.0 }
                        $opStockMap[$iCode].mcMap[$mcName] += $qty
                    }
                    $opRst.MoveNext()
                }
                try { $opRst.Close() } catch {}
            }
        } catch {}

        $txnMap = @{}
        try {
            $txnRst = $fi.GetRecordset(
                "SELECT MasterCode1 AS ItemCode, MasterCode2 AS MCCode, SUM(Value1) AS NetQty FROM Tran2 WHERE RecType = 2 AND MasterCode1 IN ($inList) GROUP BY MasterCode1, MasterCode2"
            )
            if ($txnRst -and $txnRst.RecordCount -gt 0) {
                $txnRst.MoveFirst()
                while (-not $txnRst.EOF) {
                    $iRaw = $txnRst.Fields.Item("ItemCode").Value
                    if ($iRaw -ne [System.DBNull]::Value) {
                        $iCode  = [int][string]$iRaw
                        $mcCode = ""
                        $mcRaw  = $txnRst.Fields.Item("MCCode").Value
                        if ($mcRaw -ne [System.DBNull]::Value) { $mcCode = $mcRaw.ToString().Trim() }
                        $mcName = if ($mcNameMap.ContainsKey($mcCode)) { $mcNameMap[$mcCode] } else { "Unknown" }
                        if ([string]::IsNullOrEmpty($mcName)) { $mcName = "Unknown" }
                        $qty = 0.0
                        $qRaw = $txnRst.Fields.Item("NetQty").Value
                        if ($qRaw -ne [System.DBNull]::Value) {
                            [double]::TryParse($qRaw.ToString(), [System.Globalization.NumberStyles]::Any,
                                [System.Globalization.CultureInfo]::InvariantCulture, [ref]$qty) | Out-Null
                        }
                        if (-not $txnMap.ContainsKey($iCode)) { $txnMap[$iCode] = @{} }
                        if (-not $txnMap[$iCode].ContainsKey($mcName)) { $txnMap[$iCode][$mcName] = 0.0 }
                        $txnMap[$iCode][$mcName] += $qty
                    }
                    $txnRst.MoveNext()
                }
                try { $txnRst.Close() } catch {}
            }
        } catch {}

        $altUnitCodes = [System.Collections.Generic.HashSet[int]]::new()
        try {
            $auRst = $fi.GetRecordset(
                "SELECT Code FROM Master1 WHERE MasterType = 6 AND CM2 IS NOT NULL AND CM2 <> 0 AND Code IN ($inList)"
            )
            if ($auRst -and $auRst.RecordCount -gt 0) {
                $auRst.MoveFirst()
                while (-not $auRst.EOF) {
                    $cRaw = $auRst.Fields.Item("Code").Value
                    if ($cRaw -ne [System.DBNull]::Value) { [void]$altUnitCodes.Add([int][string]$cRaw) }
                    $auRst.MoveNext()
                }
                try { $auRst.Close() } catch {}
            }
        } catch {}

        $detailQry = "SELECT Master1.Code, Master1.Name, Master1.Alias,
                        Master1.D2 AS MRP,
                        Master1.D3 AS SalePrice,
                        Master1.D4 AS PurchasePrice,
                        (SELECT M1.Name FROM Master1 M1 WHERE M1.Code = Master1.ParentGrp) AS GroupName,
                        (SELECT M1.Name FROM Master1 M1 WHERE M1.Code = Master1.CM1) AS UnitName
                      FROM Master1
                      WHERE Master1.Code IN ($inList)
                      ORDER BY Master1.Name"

        $rst   = $fi.GetRecordset($detailQry)
        $items = [System.Collections.Generic.List[object]]::new()

        if ($rst -and $rst.RecordCount -gt 0) {
            $rst.MoveFirst()
            while (-not $rst.EOF) {
                $codeRaw = $rst.Fields.Item("Code").Value
                $codeOut = [int][string]$codeRaw

                $altUnitReq      = $false
                $altUnit         = ""
                $convFactor      = 1.0
                $convType        = 1
                $salePriceDU     = 0.0
                $purchasePriceDU = 0.0

                if ($altUnitCodes.Contains($codeOut)) {
                    try {
                        $xmlStr = $fi.GetMasterXML($codeOut)
                        if ($xmlStr) {
                            $xmlDoc = [xml]$xmlStr
                            if ([string]$xmlDoc.Item.AltUnitReq -eq "True") {
                                $altUnitReq  = $true
                                $altUnit     = [string]$xmlDoc.Item.AltUnit
                                $convType    = [int]$xmlDoc.Item.ConFactorType
                                $convFactor  = [Convert]::ToDouble(
                                    $xmlDoc.Item.ConversionFactor.ToString(),
                                    [System.Globalization.CultureInfo]::InvariantCulture
                                )
                                if ($xmlDoc.Item.SalePriceDU -and [string]$xmlDoc.Item.SalePriceDU -ne "") {
                                    $salePriceDU = [double]$xmlDoc.Item.SalePriceDU
                                }
                                if ($xmlDoc.Item.PurchasePriceDU -and [string]$xmlDoc.Item.PurchasePriceDU -ne "") {
                                    $purchasePriceDU = [double]$xmlDoc.Item.PurchasePriceDU
                                }
                            }
                        }
                    } catch {}
                }

                $itemMcMap = @{}
                $opTotal   = 0.0
                if ($opStockMap.ContainsKey($codeOut)) {
                    $opTotal = $opStockMap[$codeOut].total
                    foreach ($k in $opStockMap[$codeOut].mcMap.Keys) {
                        $itemMcMap[$k] = $opStockMap[$codeOut].mcMap[$k]
                    }
                }
                $netTxn = 0.0
                if ($txnMap.ContainsKey($codeOut)) {
                    foreach ($mName in $txnMap[$codeOut].Keys) {
                        $q = $txnMap[$codeOut][$mName]
                        $netTxn += $q
                        if (-not $itemMcMap.ContainsKey($mName)) { $itemMcMap[$mName] = 0.0 }
                        $itemMcMap[$mName] += $q
                    }
                }

                $mcStockArr = foreach ($k in $itemMcMap.Keys) {
                    @{ mcName = $k; stock = [Math]::Round($itemMcMap[$k], 3) }
                }

                $mrpOut = 0.0; $spOut = 0.0; $ppOut = 0.0

                $mrpVal = $rst.Fields.Item("MRP").Value
                $spVal  = $rst.Fields.Item("SalePrice").Value
                $ppVal  = $rst.Fields.Item("PurchasePrice").Value

                if ($mrpVal -ne [System.DBNull]::Value) {
                    [double]::TryParse($mrpVal.ToString(), [System.Globalization.NumberStyles]::Any,
                        [System.Globalization.CultureInfo]::InvariantCulture, [ref]$mrpOut) | Out-Null
                }
                if ($spVal -ne [System.DBNull]::Value) {
                    [double]::TryParse($spVal.ToString(), [System.Globalization.NumberStyles]::Any,
                        [System.Globalization.CultureInfo]::InvariantCulture, [ref]$spOut) | Out-Null
                }
                if ($ppVal -ne [System.DBNull]::Value) {
                    [double]::TryParse($ppVal.ToString(), [System.Globalization.NumberStyles]::Any,
                        [System.Globalization.CultureInfo]::InvariantCulture, [ref]$ppOut) | Out-Null
                }

                $nameVal  = $rst.Fields.Item("Name").Value
                $aliasVal = $rst.Fields.Item("Alias").Value
                $grpVal   = $rst.Fields.Item("GroupName").Value
                $unitVal  = $rst.Fields.Item("UnitName").Value

                $items.Add(@{
                    code             = $codeOut
                    name             = if ($nameVal  -ne [System.DBNull]::Value) { $nameVal.ToString()  } else { "" }
                    alias            = if ($aliasVal -ne [System.DBNull]::Value) { $aliasVal.ToString() } else { "" }
                    group            = if ($grpVal   -ne [System.DBNull]::Value) { $grpVal.ToString()   } else { "" }
                    unit             = if ($unitVal  -ne [System.DBNull]::Value) { $unitVal.ToString()  } else { "Pcs." }
                    salePrice        = $spOut
                    mrp              = $mrpOut
                    purchasePrice    = $ppOut
                    stock            = [Math]::Round($opTotal + $netTxn, 3)
                    mcStock          = @($mcStockArr)
                    altUnitReq       = $altUnitReq
                    altUnit          = $altUnit
                    conversionFactor = $convFactor
                    conversionType   = $convType
                    salePriceDU      = $salePriceDU
                    purchasePriceDU  = $purchasePriceDU
                })

                $rst.MoveNext()
            }
            try { $rst.Close() } catch {}
        }

        return @{
            success    = $true
            total      = $totalRecords
            page       = $Page
            pageSize   = $PageSize
            totalPages = $totalPages
            data       = $items.ToArray()
        }

    } catch {
        return @{ success = $false; error = $_.Exception.Message }
    } finally {
        Disconnect-BUSY $fi
    }
}


# ═══════════════════════════════════════════════════════
# VOUCHER ITEM GROUP PERMISSION HIERARCHY
#
# BUSY item groups are MasterType=5 and items are MasterType=6.
# This cache contains ONLY the small Item Group tree (not all items).
# It lets a selected parent group grant every descendant branch without
# loading thousands of Item rows into PowerShell for each search.
# ═══════════════════════════════════════════════════════
if ($null -eq $script:VoucherItemGroupHierarchyCache) {
    $script:VoucherItemGroupHierarchyCache = @{}
}

function Get-VoucherItemGroupHierarchy {
    param(
        $Fi,
        [string]$InstanceId  = "",
        [string]$CompanyCode = ""
    )

    $cacheKey = "$InstanceId|$CompanyCode".ToLowerInvariant()
    $now = [DateTime]::UtcNow

    if ($script:VoucherItemGroupHierarchyCache.ContainsKey($cacheKey)) {
        $cached = $script:VoucherItemGroupHierarchyCache[$cacheKey]

        if (
            $null -ne $cached -and
            $null -ne $cached.expiresAt -and
            $cached.expiresAt -gt $now
        ) {
            return $cached
        }

        $script:VoucherItemGroupHierarchyCache.Remove($cacheKey)
    }

    $validCodes = @{}
    $childrenByParent = @{}

    $rst = $Fi.GetRecordset(@"
SELECT
    Code,
    ParentGrp
FROM Master1
WHERE MasterType = 5
"@)

    if ($rst -and -not $rst.EOF) {
        try { $rst.MoveFirst() } catch {}

        while (-not $rst.EOF) {
            $code = 0
            $parentCode = 0

            try {
                $rawCode = $rst.Fields.Item("Code").Value
                if ($null -ne $rawCode -and $rawCode -ne [System.DBNull]::Value) {
                    $code = [int][string]$rawCode
                }
            }
            catch {}

            try {
                $rawParent = $rst.Fields.Item("ParentGrp").Value
                if ($null -ne $rawParent -and $rawParent -ne [System.DBNull]::Value) {
                    $parentCode = [int][string]$rawParent
                }
            }
            catch {}

            if ($code -gt 0) {
                $validCodes[$code] = $true

                if (-not $childrenByParent.ContainsKey($parentCode)) {
                    $childrenByParent[$parentCode] = [System.Collections.Generic.List[int]]::new()
                }

                $childrenByParent[$parentCode].Add($code)
            }

            $rst.MoveNext()
        }

        try { $rst.Close() } catch {}
    }

    $entry = @{
        validCodes       = $validCodes
        childrenByParent = $childrenByParent
        expiresAt        = $now.AddMinutes(5)
    }

    $script:VoucherItemGroupHierarchyCache[$cacheKey] = $entry
    return $entry
}

function Resolve-VoucherAllowedItemGroupCodes {
    param(
        $Fi,
        [int[]]$AllowedGroupCodes,
        [string]$InstanceId  = "",
        [string]$CompanyCode = ""
    )

    $hierarchy = Get-VoucherItemGroupHierarchy `
        -Fi $Fi `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    $resolved = @{}
    $queue = [System.Collections.Generic.Queue[int]]::new()

    foreach ($rawCode in @($AllowedGroupCodes)) {
        $code = 0

        if (
            [int]::TryParse([string]$rawCode, [ref]$code) -and
            $code -gt 0 -and
            $hierarchy.validCodes.ContainsKey($code) -and
            -not $resolved.ContainsKey($code)
        ) {
            $resolved[$code] = $true
            $queue.Enqueue($code)
        }
    }

    while ($queue.Count -gt 0) {
        $parentCode = $queue.Dequeue()

        if (-not $hierarchy.childrenByParent.ContainsKey($parentCode)) {
            continue
        }

        foreach ($childCode in $hierarchy.childrenByParent[$parentCode]) {
            $child = [int]$childCode

            if (-not $resolved.ContainsKey($child)) {
                $resolved[$child] = $true
                $queue.Enqueue($child)
            }
        }
    }

    return @(
        $resolved.Keys |
        ForEach-Object { [int]$_ } |
        Sort-Object
    )
}

# ═══════════════════════════════════════════════════════
# VOUCHER ITEM SEARCH
# Returns only the information required by the dropdown:
# code, name, total stock, and material-centre stock.
# ═══════════════════════════════════════════════════════

# Direct-DB equivalent of the existing voucher item-group hierarchy loader.
# It deliberately keeps the SAME 5-minute hierarchy TTL as the original logic.
function Get-VoucherItemGroupHierarchyDirect {
    param(
        $Connection,
        [string]$InstanceId  = "",
        [string]$CompanyCode = ""
    )

    $cacheKey = "$InstanceId|$CompanyCode".ToLowerInvariant()
    $now = [DateTime]::UtcNow

    if ($script:VoucherItemGroupHierarchyCache.ContainsKey($cacheKey)) {
        $cached = $script:VoucherItemGroupHierarchyCache[$cacheKey]

        if (
            $null -ne $cached -and
            $null -ne $cached.expiresAt -and
            $cached.expiresAt -gt $now
        ) {
            return $cached
        }

        $script:VoucherItemGroupHierarchyCache.Remove($cacheKey)
    }

    $validCodes = @{}
    $childrenByParent = @{}
    $reader = $null
    $cmd = $null

    try {
        $cmd = $Connection.CreateCommand()
        try { $cmd.CommandTimeout = 5 } catch {}

        $cmd.CommandText = @"
SELECT
    Code,
    ParentGrp
FROM Master1
WHERE MasterType = 5
"@

        $reader = $cmd.ExecuteReader()

        while ($reader.Read()) {
            $code = 0
            $parentCode = 0

            try {
                if (-not $reader.IsDBNull(0)) {
                    $code = [int][string]$reader.GetValue(0)
                }
            }
            catch {}

            try {
                if (-not $reader.IsDBNull(1)) {
                    $parentCode = [int][string]$reader.GetValue(1)
                }
            }
            catch {}

            if ($code -gt 0) {
                $validCodes[$code] = $true

                if (-not $childrenByParent.ContainsKey($parentCode)) {
                    $childrenByParent[$parentCode] =
                        [System.Collections.Generic.List[int]]::new()
                }

                $childrenByParent[$parentCode].Add($code)
            }
        }
    }
    finally {
        if ($reader) {
            try { $reader.Close() } catch {}
            try { $reader.Dispose() } catch {}
        }

        if ($cmd) {
            try { $cmd.Dispose() } catch {}
        }
    }

    $entry = @{
        validCodes       = $validCodes
        childrenByParent = $childrenByParent
        expiresAt        = $now.AddMinutes(5)
    }

    $script:VoucherItemGroupHierarchyCache[$cacheKey] = $entry
    return $entry
}

function Resolve-VoucherAllowedItemGroupCodesDirect {
    param(
        $Connection,
        [int[]]$AllowedGroupCodes,
        [string]$InstanceId  = "",
        [string]$CompanyCode = ""
    )

    $hierarchy = Get-VoucherItemGroupHierarchyDirect `
        -Connection $Connection `
        -InstanceId $InstanceId `
        -CompanyCode $CompanyCode

    $resolved = @{}
    $queue = [System.Collections.Generic.Queue[int]]::new()

    foreach ($rawCode in @($AllowedGroupCodes)) {
        $code = 0

        if (
            [int]::TryParse([string]$rawCode, [ref]$code) -and
            $code -gt 0 -and
            $hierarchy.validCodes.ContainsKey($code) -and
            -not $resolved.ContainsKey($code)
        ) {
            $resolved[$code] = $true
            $queue.Enqueue($code)
        }
    }

    while ($queue.Count -gt 0) {
        $parentCode = $queue.Dequeue()

        if (-not $hierarchy.childrenByParent.ContainsKey($parentCode)) {
            continue
        }

        foreach ($childCode in $hierarchy.childrenByParent[$parentCode]) {
            $child = [int]$childCode

            if (-not $resolved.ContainsKey($child)) {
                $resolved[$child] = $true
                $queue.Enqueue($child)
            }
        }
    }

    return @(
        $resolved.Keys |
        ForEach-Object { [int]$_ } |
        Sort-Object
    )
}

function Get-ItemsForVoucher {
    param(
        [string]$Search      = "",
        [string]$InstanceId  = "",
        [string]$CompanyCode = "",
        [int[]]$AllowedGroupCodes = @(),
        [bool]$EnforceGroupAccess = $false,
        [int]$MaxResults = 0
    )

    # Preserve the exact original dropdown limits.
    $limit = if ($MaxResults -gt 0) {
        [Math]::Max(1, [Math]::Min(30, $MaxResults))
    }
    elseif ([string]::IsNullOrWhiteSpace($Search)) {
        30
    }
    else {
        20
    }

    $startedAt = [System.Diagnostics.Stopwatch]::StartNew()
    # C70: the voucher-form item list establishes the global BUSY connection
    # once, before users select their first item. The direct fiscal item list
    # still works even if native COM initialization is temporarily unavailable.
    # Subsequent item detail, Sale and Receipt operations reuse the same object.
    if ($InstanceId -eq 'instance_2' -and $CompanyCode -eq 'Comp0005') {
        if ($null -eq $script:ActiveConnection -or
            $script:ActiveInstanceId -ne $InstanceId -or
            $script:ActiveCompanyCode -ne $CompanyCode) {
            try {
                $sharedWarm = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
                if ($null -ne $sharedWarm) {
                    Write-Host ('  [C70 SHARED COM FORM WARM] company={0}' -f $CompanyCode) -ForegroundColor DarkCyan
                }
            }
            catch {
                Write-Host ('  [C70 SHARED COM WARM WARNING] {0}' -f $_.Exception.Message) -ForegroundColor DarkYellow
            }
        }
    }
    $ctx = $null
    $reader = $null
    $cmd = $null

    try {
        # PERFORMANCE CHANGE ONLY:
        # Replace Connect-BUSY/GetRecordset with a direct connection to the
        # same active fiscal database. The item/stock SQL below is intentionally
        # kept equivalent to the original function.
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

        $conn = $ctx.connection
        $dbType = [int]$ctx.dbType
        $wildcard = "%"  # Both SqlClient and Jet OleDb use ANSI-92 LIKE wildcards here.

        $where = "Master1.MasterType = 6"

        if ($EnforceGroupAccess) {
            $resolvedGroupCodes = @(
                Resolve-VoucherAllowedItemGroupCodesDirect `
                    -Connection $conn `
                    -AllowedGroupCodes @($AllowedGroupCodes) `
                    -InstanceId $InstanceId `
                    -CompanyCode $CompanyCode
            )

            if ($resolvedGroupCodes.Count -eq 0) {
                return @{
                    success = $true
                    total   = 0
                    data    = @()
                }
            }

            $groupInList = (
                $resolvedGroupCodes |
                ForEach-Object { [string][int]$_ }
            ) -join ","

            $where += " AND Master1.ParentGrp IN ($groupInList)"
        }

        if (-not [string]::IsNullOrWhiteSpace($Search)) {
            $safeSearch = $Search.Trim() -replace "'", "''"

            $where += @"
 AND (
    Master1.Name LIKE '$wildcard$safeSearch$wildcard'
    OR Master1.Alias LIKE '$wildcard$safeSearch$wildcard'
 )
"@
        }

        # Same item query as the original function.
        $itemQuery = @"
SELECT TOP $limit
    Master1.Code,
    Master1.Name,
    Master1.Alias
FROM Master1
WHERE $where
ORDER BY Master1.Name
"@

        $cmd = $conn.CreateCommand()
        # E14: SQL Server may be busy with background offline master snapshots.
        # The former 5-second limit left the LIVE dropdown empty under load.
        # This is READ ONLY; keep the query and permission filter unchanged.
        try { $cmd.CommandTimeout = 20 } catch {}
        $cmd.CommandText = $itemQuery
        $reader = $cmd.ExecuteReader()

        $items = [System.Collections.Generic.List[object]]::new()

        while (-not $reader.IsClosed -and $reader.Read() -and $items.Count -lt $limit) {
            $codeRaw = $reader.GetValue(0)
            $nameRaw = $reader.GetValue(1)
            $aliasRaw = $reader.GetValue(2)

            if ($codeRaw -ne [System.DBNull]::Value) {
                $items.Add(@{
                    code = [int][string]$codeRaw
                    name = if ($nameRaw -ne [System.DBNull]::Value) {
                        $nameRaw.ToString()
                    } else {
                        ""
                    }
                    alias = if ($aliasRaw -ne [System.DBNull]::Value) {
                        $aliasRaw.ToString()
                    } else {
                        ""
                    }
                    stock   = 0.0
                    mcStock = @()
                })
            }
        }

        try { $reader.Close() } catch {}
        try { $reader.Dispose() } catch {}
        $reader = $null
        try { $cmd.Dispose() } catch {}
        $cmd = $null

        if ($items.Count -eq 0) {
            return @{
                success = $true
                total   = 0
                data    = @()
            }
        }

        $itemCodes = $items | ForEach-Object { [int]$_.code }
        $inList = $itemCodes -join ","

        # Same material-centre lookup and same error behavior as the original:
        # failure here does NOT fail the item dropdown.
        $mcNameMap = @{}

        try {
            $cmd = $conn.CreateCommand()
            try { $cmd.CommandTimeout = 5 } catch {}
            $cmd.CommandText =
                "SELECT Code, Name FROM Master1 WHERE MasterType = 11"
            $reader = $cmd.ExecuteReader()

            while ($reader.Read()) {
                $mcCodeRaw = $reader.GetValue(0)
                $mcNameRaw = $reader.GetValue(1)

                if ($mcCodeRaw -ne [System.DBNull]::Value) {
                    $mcCode = $mcCodeRaw.ToString().Trim()
                    $mcNameMap[$mcCode] = if (
                        $mcNameRaw -ne [System.DBNull]::Value
                    ) {
                        $mcNameRaw.ToString().Trim()
                    } else {
                        ""
                    }
                }
            }
        }
        catch {
        }
        finally {
            if ($reader) {
                try { $reader.Close() } catch {}
                try { $reader.Dispose() } catch {}
                $reader = $null
            }
            if ($cmd) {
                try { $cmd.Dispose() } catch {}
                $cmd = $null
            }
        }

        $stockMap = @{}

        foreach ($code in $itemCodes) {
            $stockMap[$code] = @{
                total = 0.0
                byMc  = @{}
            }
        }

        # Same opening-stock query and same swallowed-error behavior.
        try {
            $openingQuery = @"
SELECT
    MasterCode1 AS ItemCode,
    MasterCode2 AS MCCode,
    D1 AS Quantity
FROM Tran4
WHERE RecType = 0
  AND MasterCode1 IN ($inList)
"@

            $cmd = $conn.CreateCommand()
            try { $cmd.CommandTimeout = 5 } catch {}
            $cmd.CommandText = $openingQuery
            $reader = $cmd.ExecuteReader()

            while ($reader.Read()) {
                $itemCodeRaw = $reader.GetValue(0)

                if ($itemCodeRaw -ne [System.DBNull]::Value) {
                    $itemCode = [int][string]$itemCodeRaw

                    $mcCode = ""
                    $mcCodeRaw = $reader.GetValue(1)
                    if ($mcCodeRaw -ne [System.DBNull]::Value) {
                        $mcCode = $mcCodeRaw.ToString().Trim()
                    }

                    $mcName = if ($mcNameMap.ContainsKey($mcCode)) {
                        $mcNameMap[$mcCode]
                    } else {
                        "Default"
                    }

                    if ([string]::IsNullOrWhiteSpace($mcName)) {
                        $mcName = "Default"
                    }

                    $quantity = 0.0
                    $quantityRaw = $reader.GetValue(2)

                    if ($quantityRaw -ne [System.DBNull]::Value) {
                        [double]::TryParse(
                            $quantityRaw.ToString(),
                            [System.Globalization.NumberStyles]::Any,
                            [System.Globalization.CultureInfo]::InvariantCulture,
                            [ref]$quantity
                        ) | Out-Null
                    }

                    if ($stockMap.ContainsKey($itemCode)) {
                        $stockMap[$itemCode].total += $quantity

                        if (
                            -not $stockMap[$itemCode].byMc.ContainsKey($mcName)
                        ) {
                            $stockMap[$itemCode].byMc[$mcName] = 0.0
                        }

                        $stockMap[$itemCode].byMc[$mcName] += $quantity
                    }
                }
            }
        }
        catch {
        }
        finally {
            if ($reader) {
                try { $reader.Close() } catch {}
                try { $reader.Dispose() } catch {}
                $reader = $null
            }
            if ($cmd) {
                try { $cmd.Dispose() } catch {}
                $cmd = $null
            }
        }

        # Same transaction-stock query and same swallowed-error behavior.
        try {
            $transactionQuery = @"
SELECT
    MasterCode1 AS ItemCode,
    MasterCode2 AS MCCode,
    SUM(Value1) AS Quantity
FROM Tran2
WHERE RecType = 2
  AND MasterCode1 IN ($inList)
GROUP BY
    MasterCode1,
    MasterCode2
"@

            $cmd = $conn.CreateCommand()
            try { $cmd.CommandTimeout = 5 } catch {}
            $cmd.CommandText = $transactionQuery
            $reader = $cmd.ExecuteReader()

            while ($reader.Read()) {
                $itemCodeRaw = $reader.GetValue(0)

                if ($itemCodeRaw -ne [System.DBNull]::Value) {
                    $itemCode = [int][string]$itemCodeRaw

                    $mcCode = ""
                    $mcCodeRaw = $reader.GetValue(1)
                    if ($mcCodeRaw -ne [System.DBNull]::Value) {
                        $mcCode = $mcCodeRaw.ToString().Trim()
                    }

                    $mcName = if ($mcNameMap.ContainsKey($mcCode)) {
                        $mcNameMap[$mcCode]
                    } else {
                        "Unknown"
                    }

                    if ([string]::IsNullOrWhiteSpace($mcName)) {
                        $mcName = "Unknown"
                    }

                    $quantity = 0.0
                    $quantityRaw = $reader.GetValue(2)

                    if ($quantityRaw -ne [System.DBNull]::Value) {
                        [double]::TryParse(
                            $quantityRaw.ToString(),
                            [System.Globalization.NumberStyles]::Any,
                            [System.Globalization.CultureInfo]::InvariantCulture,
                            [ref]$quantity
                        ) | Out-Null
                    }

                    if ($stockMap.ContainsKey($itemCode)) {
                        $stockMap[$itemCode].total += $quantity

                        if (
                            -not $stockMap[$itemCode].byMc.ContainsKey($mcName)
                        ) {
                            $stockMap[$itemCode].byMc[$mcName] = 0.0
                        }

                        $stockMap[$itemCode].byMc[$mcName] += $quantity
                    }
                }
            }
        }
        catch {
        }
        finally {
            if ($reader) {
                try { $reader.Close() } catch {}
                try { $reader.Dispose() } catch {}
                $reader = $null
            }
            if ($cmd) {
                try { $cmd.Dispose() } catch {}
                $cmd = $null
            }
        }

        # Exact original response attachment.
        foreach ($item in $items) {
            $itemCode = [int]$item.code
            $mcStock = @()

            if ($stockMap.ContainsKey($itemCode)) {
                foreach ($mcName in $stockMap[$itemCode].byMc.Keys) {
                    $mcStock += @{
                        mcName = $mcName
                        stock  = [Math]::Round(
                            $stockMap[$itemCode].byMc[$mcName],
                            3
                        )
                    }
                }

                $item.stock = [Math]::Round(
                    $stockMap[$itemCode].total,
                    3
                )

                $item.mcStock = @($mcStock)
            }
        }

        $startedAt.Stop()

        Write-Host (
            "  [ITEMS-DIRECT-SAFE] {0}/{1} search='{2}' rows={3} elapsedMs={4}" -f
            $InstanceId,
            $CompanyCode,
            $Search,
            $items.Count,
            [int]$startedAt.ElapsedMilliseconds
        ) -ForegroundColor DarkCyan

        return @{
            success = $true
            total   = $items.Count
            data    = $items.ToArray()
        }
    }
    catch {
        if ($startedAt.IsRunning) {
            $startedAt.Stop()
        }

        Write-Host (
            "  [ITEMS-DIRECT-SAFE FAIL] {0}/{1} search='{2}' elapsedMs={3} error={4}" -f
            $InstanceId,
            $CompanyCode,
            $Search,
            [int]$startedAt.ElapsedMilliseconds,
            $_.Exception.Message
        ) -ForegroundColor Red

        return @{
            success = $false
            error   = $_.Exception.Message
        }
    }
    finally {
        if ($reader) {
            try { $reader.Close() } catch {}
            try { $reader.Dispose() } catch {}
        }

        if ($cmd) {
            try { $cmd.Dispose() } catch {}
        }

        if ($ctx -and $ctx.connection) {
            try { $ctx.connection.Close() } catch {}
            try { $ctx.connection.Dispose() } catch {}
        }
    }
}


# C61: Read-only main-unit item fallback when BUSY COM GetMasterXML fails.
# It is deliberately refused for dual/alternate-unit items: the exact conversion
# factor and price unit must be sourced from a working native BUSY master API.
function Get-C61VoucherItemDetailFiscalFallback {
    param([int]$Code, [string]$InstanceId = '', [string]$CompanyCode = '')
    $ctx = $null
    $cmd = $null
    $reader = $null
    try {
        if ($Code -le 0) { throw 'Invalid item code.' }
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if (-not $ctx -or -not $ctx.connection) { throw 'Fiscal company database unavailable.' }
        $conn = $ctx.connection
        $cmd = $conn.CreateCommand()
        try { $cmd.CommandTimeout = 8 } catch {}
        $cmd.CommandText = @"
SELECT Master1.Code, Master1.Name, Master1.Alias,
       (SELECT M1.Name FROM Master1 M1 WHERE M1.Code = Master1.ParentGrp) AS GroupName,
       (SELECT M1.Name FROM Master1 M1 WHERE M1.Code = Master1.CM1) AS UnitName,
       Master1.CM2, Master1.D2, Master1.D3, Master1.D4
FROM Master1
WHERE Master1.Code = $Code AND Master1.MasterType = 6
"@
        $reader = $cmd.ExecuteReader()
        if (-not $reader.Read()) { throw 'Selected item is not present in fiscal Master1.' }
        $raw = @()
        for ($i = 0; $i -lt 9; $i++) {
            if ($reader.IsDBNull($i)) { $raw += $null }
            else { $raw += $reader.GetValue($i) }
        }
        $reader.Close(); $reader.Dispose(); $reader = $null
        $cmd.Dispose(); $cmd = $null
        $name = ([string]$raw[1]).Trim()
        $unit = ([string]$raw[4]).Trim()
        if (-not $name -or -not $unit) { throw 'Item name or main unit was not available; cannot safely fill voucher.' }
        $altCode = 0
        if ($null -ne $raw[5] -and ([string]$raw[5]).Trim()) {
            if (-not [int]::TryParse(([string]$raw[5]).Trim(), [ref]$altCode)) {
                throw 'Item alternate-unit code was unreadable; native master details required.'
            }
        }
        if ($altCode -ne 0) {
            throw 'Selected item has alternate-unit configuration; native master detail is required. No guessing of conversion or price.'
        }
        $toNumber = {
            param($value)
            $parsed = 0.0
            if ($null -ne $value -and ([string]$value).Trim()) {
                if (-not [double]::TryParse(
                    ([string]$value).Trim(),
                    [System.Globalization.NumberStyles]::Any,
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [ref]$parsed)) {
                    throw 'Invalid numeric item master value.'
                }
            }
            return $parsed
        }
        $mcNames = @{}
        $cmd = $conn.CreateCommand()
        try { $cmd.CommandTimeout = 8 } catch {}
        $cmd.CommandText = 'SELECT Code, Name FROM Master1 WHERE MasterType = 11'
        $reader = $cmd.ExecuteReader()
        while ($reader.Read()) {
            if (-not $reader.IsDBNull(0)) {
                $mcNames[([string]$reader.GetValue(0)).Trim()] = if ($reader.IsDBNull(1)) { '' } else { ([string]$reader.GetValue(1)).Trim() }
            }
        }
        $reader.Close(); $reader.Dispose(); $reader = $null
        $cmd.Dispose(); $cmd = $null
        $byMc = @{}
        foreach ($sql in @(
            "SELECT MasterCode2, SUM(D1) FROM Tran4 WHERE RecType=0 AND MasterCode1=$Code GROUP BY MasterCode2",
            "SELECT MasterCode2, SUM(Value1) FROM Tran2 WHERE RecType=2 AND MasterCode1=$Code GROUP BY MasterCode2"
        )) {
            $cmd = $conn.CreateCommand()
            try { $cmd.CommandTimeout = 8 } catch {}
            $cmd.CommandText = $sql
            $reader = $cmd.ExecuteReader()
            while ($reader.Read()) {
                $mcCode = if ($reader.IsDBNull(0)) { '' } else { ([string]$reader.GetValue(0)).Trim() }
                $mcName = if ($mcNames.ContainsKey($mcCode)) { $mcNames[$mcCode] } else { 'Default' }
                if (-not $mcName) { $mcName = 'Default' }
                $amount = if ($reader.IsDBNull(1)) { 0.0 } else { & $toNumber ($reader.GetValue(1)) }
                if (-not $byMc.ContainsKey($mcName)) { $byMc[$mcName] = 0.0 }
                $byMc[$mcName] += $amount
            }
            $reader.Close(); $reader.Dispose(); $reader = $null
            $cmd.Dispose(); $cmd = $null
        }
        $mcStock = @()
        $stock = 0.0
        foreach ($mcName in $byMc.Keys) {
            $stock += [double]$byMc[$mcName]
            $mcStock += @{ mcName=$mcName; stock=[Math]::Round([double]$byMc[$mcName],3) }
        }
        Write-Host ("  [C61 ITEM DETAIL READONLY] {0}/{1} code={2} main-unit only" -f $InstanceId,$CompanyCode,$Code) -ForegroundColor Yellow
        return @{ success=$true; data=@{
            code=$Code; name=$name; alias=[string]$raw[2]; group=[string]$raw[3]; unit=$unit;
            salePrice=(& $toNumber ($raw[7])); purchasePrice=(& $toNumber ($raw[8])); mrp=(& $toNumber ($raw[6]));
            minSalePrice=0.0; salesDiscount=0.0; purchaseDiscount=0.0;
            stock=[Math]::Round($stock,3); mcStock=@($mcStock);
            altUnitReq=$false; altUnit=''; conversionFactor=1.0; conversionType=1;
            salePriceDU=0.0; purchasePriceDU=0.0; source='C61_FISCAL_READONLY'; requiresNativeVerification=$true
        }}
    }
    catch {
        return @{ success=$false; error=$_.Exception.Message }
    }
    finally {
        if ($reader) { try { $reader.Close(); $reader.Dispose() } catch {} }
        if ($cmd) { try { $cmd.Dispose() } catch {} }
        if ($ctx -and $ctx.connection) { try { $ctx.connection.Close(); $ctx.connection.Dispose() } catch {} }
    }
}

# C70 - use connection.ps1's application-wide BUSY COM object.
# This module MUST NOT create a separate item-only COM object.
# Read-only native item retrieval may replace the existing shared object
# only after a failed native read or failed fiscal-context verification.
function Test-C70SharedBusyFiscalContext {
    param($Fi)
    $rst = $null
    try {
        if ($null -eq $Fi) { return $false }
        $rst = $Fi.GetRecordset('SELECT DB_NAME() AS ActiveDB')
        if ($null -eq $rst -or [bool]$rst.EOF) { return $false }
        $dbValue = $rst.Fields.Item('ActiveDB').Value
        if ($null -eq $dbValue -or $dbValue -eq [System.DBNull]::Value) {
            return $false
        }
        return ([string]$dbValue).Trim() -ieq 'BusyComp0005_db12026'
    }
    catch { return $false }
    finally {
        if ($null -ne $rst) {
            try { $rst.Close() } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($rst) } catch {}
        }
    }
}

function Reset-C70SharedBusyConnection {
    param($ExpectedConnection)
    # The Main API dispatches in one synchronous PowerShell runspace. Never
    # dispose another request's or another company's connection accidentally.
    if ($null -eq $script:ActiveConnection) { return }
    if ($null -ne $ExpectedConnection -and
        -not [object]::ReferenceEquals($script:ActiveConnection, $ExpectedConnection)) {
        throw 'Shared BUSY connection changed before read-only recovery.'
    }
    $old = $script:ActiveConnection
    $script:ActiveConnection = $null
    $script:ActiveInstanceId = ''
    $script:ActiveCompanyCode = ''
    try { $old.CloseDB() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($old) } catch {}
    # Do not GC.Collect here; it would add avoidable latency for item lookups.
}

function Get-C70SharedItemMasterXml {
    param(
        [int]$Code,
        [string]$InstanceId,
        [string]$CompanyCode
    )
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
    if ($null -eq $fi) { throw 'Application-wide BUSY COM connection is unavailable.' }

    $testFiscal = ($InstanceId -eq 'instance_2' -and $CompanyCode -eq 'Comp0005')
    $attempts = 0
    while ($attempts -lt 2) {
        $attempts++
        try {
            if ($testFiscal -and -not (Test-C70SharedBusyFiscalContext -Fi $fi)) {
                throw 'Shared BUSY COM does not verify the expected fiscal database.'
            }
            # Native read only; never retry SaveVchFromXML/Create/Modify.
            $masterXml = $fi.GetMasterXML($Code)
            # A missing item is not evidence of a broken COM connection.
            # Do not reconnect merely because BUSY returned no master XML.
            if ($attempts -eq 1) {
                Write-Host ('  [C70 GLOBAL COM REUSE] code={0} company={1}' -f $Code,$CompanyCode) -ForegroundColor DarkCyan
            }
            return @{ fi=$fi; xml=[string]$masterXml }
        }
        catch {
            if (-not $testFiscal -or $attempts -ge 2) { throw }
            Write-Host ('  [C70 GLOBAL COM RECOVER] code={0}; shared read failed: {1}' -f $Code,$_.Exception.Message) -ForegroundColor DarkYellow
            Reset-C70SharedBusyConnection -ExpectedConnection $fi
            $fi = $null
            # Exactly one replacement, via the existing application-wide manager.
            $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -eq $fi) { throw 'Shared BUSY COM reconnection failed.' }
        }
    }
}

function Get-VoucherItemDetail {
    param(
        [int]$Code,
        [string]$InstanceId  = "",
        [string]$CompanyCode = ""
    )

    # C70: use the SAME application-wide ActiveConnection as all other BUSY
    # services. The voucher item search prewarms this shared object if needed.
    $c70Watch = [System.Diagnostics.Stopwatch]::StartNew()
    $fi = $null
    $c70XmlMs = 0
    if ($Code -le 0) {
        return @{ success=$false; error='Invalid item master code.' }
    }

    $c68Stage = 'GetMasterXML'
    try {
        # C70: share existing BUSY COM; reopen only if it fails to read.
        $readResult = Get-C70SharedItemMasterXml -Code $Code -InstanceId $InstanceId -CompanyCode $CompanyCode
        $fi = $readResult.fi
        $xmlString = $readResult.xml
        $c70XmlMs = $c70Watch.ElapsedMilliseconds

        if (-not $xmlString) {
            return @{
                success = $false
                error   = "Item not found"
            }
        }

        $c68Stage = 'ParseMasterXML'
        $xml = [xml]$xmlString

        $altUnitRequired =
            [string]$xml.Item.AltUnitReq -eq "True"

        $conversionFactor = 1.0
        $conversionType = 1

        if ($altUnitRequired) {
            $conversionType =
                [int]$xml.Item.ConFactorType

            $rawFactor =
                [double]$xml.Item.ConversionFactor

            # Keep backend's real factor for voucher calculations.
            $conversionFactor = $rawFactor
        }

        $c68Stage = 'ReadItemStock'
        $stock = 0.0
        $mcStockMap = @{}
        $mcCodeNameMap = @{}

        # Load material-centre names.
        try {
            $mcRst = $null
            $mcRst = $fi.GetRecordset(
                "SELECT Code, Name FROM Master1 WHERE MasterType = 11"
            )

            if ($mcRst -and $mcRst.RecordCount -gt 0) {
                $mcRst.MoveFirst()

                while (-not $mcRst.EOF) {
                    $mcCodeRaw =
                        $mcRst.Fields.Item("Code").Value

                    $mcNameRaw =
                        $mcRst.Fields.Item("Name").Value

                    if ($mcCodeRaw -ne [System.DBNull]::Value) {
                        $mcCodeNameMap[
                            $mcCodeRaw.ToString().Trim()
                        ] = if (
                            $mcNameRaw -ne [System.DBNull]::Value
                        ) {
                            $mcNameRaw.ToString().Trim()
                        } else {
                            ""
                        }
                    }

                    $mcRst.MoveNext()
                }

                try { $mcRst.Close() } catch {}
            }
        } catch {} finally {
            if ($null -ne $mcRst) {
                try { $mcRst.Close() } catch {}
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($mcRst) } catch {}
            }
        }

        # Opening stock for the selected item.
        try {
            $openingQuery = @"
SELECT
    MasterCode2 AS MCCode,
    D1 AS Quantity
FROM Tran4
WHERE RecType = 0
  AND MasterCode1 = $Code
"@

            $opRst = $null
            $opRst = $fi.GetRecordset($openingQuery)

            if ($opRst -and $opRst.RecordCount -gt 0) {
                $opRst.MoveFirst()

                while (-not $opRst.EOF) {
                    $mcCode = ""
                    $mcCodeRaw =
                        $opRst.Fields.Item("MCCode").Value

                    if ($mcCodeRaw -ne [System.DBNull]::Value) {
                        $mcCode = $mcCodeRaw.ToString().Trim()
                    }

                    $mcName = if (
                        $mcCodeNameMap.ContainsKey($mcCode)
                    ) {
                        $mcCodeNameMap[$mcCode]
                    } else {
                        "Default"
                    }

                    $quantity = 0.0
                    $quantityRaw =
                        $opRst.Fields.Item("Quantity").Value

                    if ($quantityRaw -ne [System.DBNull]::Value) {
                        [double]::TryParse(
                            $quantityRaw.ToString(),
                            [System.Globalization.NumberStyles]::Any,
                            [System.Globalization.CultureInfo]::InvariantCulture,
                            [ref]$quantity
                        ) | Out-Null
                    }

                    $stock += $quantity

                    if (-not $mcStockMap.ContainsKey($mcName)) {
                        $mcStockMap[$mcName] = 0.0
                    }

                    $mcStockMap[$mcName] += $quantity
                    $opRst.MoveNext()
                }

                try { $opRst.Close() } catch {}
            }
        } catch {} finally {
            if ($null -ne $opRst) {
                try { $opRst.Close() } catch {}
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($opRst) } catch {}
            }
        }

        # Transactions for only the selected item.
        try {
            $transactionQuery = @"
SELECT
    MasterCode2 AS MCCode,
    SUM(Value1) AS Quantity
FROM Tran2
WHERE RecType = 2
  AND MasterCode1 = $Code
GROUP BY MasterCode2
"@

            $txnRst = $null
            $txnRst = $fi.GetRecordset($transactionQuery)

            if ($txnRst -and $txnRst.RecordCount -gt 0) {
                $txnRst.MoveFirst()

                while (-not $txnRst.EOF) {
                    $mcCode = ""
                    $mcCodeRaw =
                        $txnRst.Fields.Item("MCCode").Value

                    if ($mcCodeRaw -ne [System.DBNull]::Value) {
                        $mcCode = $mcCodeRaw.ToString().Trim()
                    }

                    $mcName = if (
                        $mcCodeNameMap.ContainsKey($mcCode)
                    ) {
                        $mcCodeNameMap[$mcCode]
                    } else {
                        "Unknown"
                    }

                    $quantity = 0.0
                    $quantityRaw =
                        $txnRst.Fields.Item("Quantity").Value

                    if ($quantityRaw -ne [System.DBNull]::Value) {
                        [double]::TryParse(
                            $quantityRaw.ToString(),
                            [System.Globalization.NumberStyles]::Any,
                            [System.Globalization.CultureInfo]::InvariantCulture,
                            [ref]$quantity
                        ) | Out-Null
                    }

                    $stock += $quantity

                    if (-not $mcStockMap.ContainsKey($mcName)) {
                        $mcStockMap[$mcName] = 0.0
                    }

                    $mcStockMap[$mcName] += $quantity
                    $txnRst.MoveNext()
                }

                try { $txnRst.Close() } catch {}
            }
        } catch {} finally {
            if ($null -ne $txnRst) {
                try { $txnRst.Close() } catch {}
                try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($txnRst) } catch {}
            }
        }

        $mcStock = foreach ($mcName in $mcStockMap.Keys) {
            @{
                mcName = $mcName
                stock  = [Math]::Round(
                    $mcStockMap[$mcName],
                    3
                )
            }
        }

        $c68Stage = 'MapItemMasterFields'
        $data = @{
            code              = $Code
            name              = [string]$xml.Item.Name
            alias             = [string]$xml.Item.Alias
            group             = [string]$xml.Item.ParentGroup
            unit              = [string]$xml.Item.MainUnit

            salePrice         = [double]$xml.Item.SalePrice
            purchasePrice     = [double]$xml.Item.PurchasePrice
            mrp               = [double]$xml.Item.MRP
            minSalePrice      = [double]$xml.Item.MinSalePrice
            salesDiscount     = [double]$xml.Item.SalesDiscount
            purchaseDiscount  = [double]$xml.Item.PurcDiscount

            stock             = [Math]::Round($stock, 3)
            mcStock           = @($mcStock)

            altUnitReq        = $altUnitRequired
            altUnit           = [string]$xml.Item.AltUnit
            conversionFactor  = $conversionFactor
            conversionType    = $conversionType
            salePriceDU       = [double]$xml.Item.SalePriceDU
            purchasePriceDU   = [double]$xml.Item.PurchasePriceDU

            taxCategory       = [string]$xml.Item.TaxCategory
            taxRateLocal      = [double]$xml.Item.TaxRateLocal
        }

        Write-Host ('  [C70 ITEM READY] code={0} nativeReadMs={1} totalMs={2}' -f $Code,$c70XmlMs,$c70Watch.ElapsedMilliseconds) -ForegroundColor DarkGreen
        return @{
            success = $true
            data    = $data
        }
    }
    catch {
        $nativeError = $_.Exception.Message
        Write-Host ("  [C70 ITEM DETAIL ERROR] code={0} stage={1}: {2}" -f $Code,$c68Stage,$nativeError) -ForegroundColor Yellow
        $fallback = Get-C61VoucherItemDetailFiscalFallback -Code $Code -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($fallback.success) { return $fallback }
        return @{
            success = $false
            error = "Native item details unavailable ($nativeError). Fiscal read-only fallback blocked: $($fallback.error)"
        }
    }
    finally {
        # Disconnect-BUSY intentionally does not close the shared connection.
        # Its lifecycle belongs to connection.ps1 and is used by all modules.
        if ($null -ne $fi) { Disconnect-BUSY $fi }
    }
}
function Get-ItemDetail {
    param([int]$Code, [string]$InstanceId = "",[string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "BUSY failed" } }
    try {
        $xmlStr = $fi.GetMasterXML($Code); if (-not $xmlStr) { return @{ success = $false; error = "Not found" } }
        $xml = [xml]$xmlStr

        $altReq = $(if ([string]$xml.Item.AltUnitReq -eq "True") { $true } else { $false })
        $convF = 1.0; $convT = 1
        if ($altReq) {
            $convT = [int]$xml.Item.ConFactorType; $rawF =[double]$xml.Item.ConversionFactor
            $convF = [Math]::Round($(if ($convT -eq 2 -and $rawF -gt 0) { 1 / $rawF } else { $rawF }), 3)
        }

        $mcLvlMap = @{}
        if ($xml.Item.MCWiseCriticalLevel -and $xml.Item.MCWiseCriticalLevel.MCWiseCriticalInfo) {
            foreach ($mci in $xml.Item.MCWiseCriticalLevel.MCWiseCriticalInfo) {
                $mcLvlMap[[string]$mci.MCNameCL] = @{ minL = $mci.MinimumLevelMCWise; minD = $mci.MinimumDaysMCWise; reoL = $mci.ReorderLevelMCWise; reoD = $mci.ReorderDaysMCWise; maxL = $mci.MaximumLevelMCWise; maxD = $mci.MaximumDaysMCWise }
            }
        }

        $mcs = @()
        if ($xml.Item.OPStockDetails) {
            foreach ($d in $xml.Item.OPStockDetails.OPMCStockDetail) {
                $mname = [string]$d.MCName; $lvls = $mcLvlMap[$mname]
                $mcs += @{ name = $mname; opStock = [double]$d.OPStockMainUnit; opAmount = [double]$d.Amount; minimumLevel = $lvls.minL; minimumDays = $lvls.minD; reorderLevel = $lvls.reoL; reorderDays = $lvls.reoD; maximumLevel = $lvls.maxL; maximumDays = $lvls.maxD }
            }
        }

        $data = @{
            code = $Code; name =[string]$xml.Item.Name; printName = [string]$xml.Item.PrintName; alias =[string]$xml.Item.Alias; group = [string]$xml.Item.ParentGroup; unit =[string]$xml.Item.MainUnit
            opStock = [double]$xml.Item.OPStockInMainUnit; opAmount = [double]$xml.Item.OPAmount
            salePrice = [double]$xml.Item.SalePrice; purchasePrice = [double]$xml.Item.PurchasePrice; mrp = [double]$xml.Item.MRP
            minSalePrice = [double]$xml.Item.MinSalePrice; salesDiscount = [double]$xml.Item.SalesDiscount; purcDiscount = [double]$xml.Item.PurcDiscount; stockValPrice =[double]$xml.Item.StockValPrice
            altUnitReq = $altReq; altUnit =[string]$xml.Item.AltUnit; conversionFactor = $convF; conversionType = $convT; salePriceDU =[double]$xml.Item.SalePriceDU; purchasePriceDU = [double]$xml.Item.PurchasePriceDU
            taxCategory = [string]$xml.Item.TaxCategory; taxRateLocal = [double]$xml.Item.TaxRateLocal; taxInclSalePrice = ([string]$xml.Item.TaxInclSalePrice -eq "True"); taxInclPurcPrice = ([string]$xml.Item.TaxInclPurcPrice -eq "True")
            hsnCode = [string]$xml.Item.HSNCode; description = "$($xml.Item.Address.Address1)`n$($xml.Item.Address.Address2)`n$($xml.Item.Address.Address3)".Trim()
            purchaseAccount = [string]$xml.Item.PurchaseAccount; salesAccount = [string]$xml.Item.SalesAccount
            minimumLevel = $xml.Item.MinimumLevel; minimumDays = $xml.Item.MinimumDays; reorderLevel = $xml.Item.ReorderLevel; reorderDays = $xml.Item.ReorderDays; maximumLevel = $xml.Item.MaximumLevel; maximumDays = $xml.Item.MaximumDays
            materialCenters = @($mcs)
        }
        return @{ success = $true; data = $data }
    } catch { return @{ success = $false; error = $_.Exception.Message } } finally { Disconnect-BUSY $fi }
}

function Build-ItemXml {
    param($Data, [string]$OriginalName = "")
    $itemName = ConvertTo-ItemXmlSafe $(if ($OriginalName -ne "") { $OriginalName } else { [string]$Data.name })
    $altReq = $(if ($Data.altUnitReq -eq $true -or [string]$Data.altUnitReq -eq "True") { $true } else { $false })
    $apiF = 1.0; $cType = 1
    if ($altReq) { $cType = [int]$Data.conversionType; $uiF = [double]$Data.conversionFactor; $apiF = $(if ($cType -eq 2 -and $uiF -gt 0) { 1 / $uiF } else { $uiF }) }
    $gStock = [double]$Data.opStock; $gAlt = [Math]::Round($gStock * $apiF, 3)

    $xml = "<Item><Name>$itemName</Name><PrintName>$(ConvertTo-ItemXmlSafe $Data.printName)</PrintName><Alias>$(ConvertTo-ItemXmlSafe $Data.alias)</Alias><ParentGroup>$(ConvertTo-ItemXmlSafe $Data.group)</ParentGroup><MainUnit>$(ConvertTo-ItemXmlSafe $Data.unit)</MainUnit><OPStockInMainUnit>$gStock</OPStockInMainUnit><OPAmount>$([double]$Data.opAmount)</OPAmount>"
    if ($altReq) { $xml += "<AltUnitReq>True</AltUnitReq><AltUnit>$(ConvertTo-ItemXmlSafe $Data.altUnit)</AltUnit><OPStockInAltUnit>$gAlt</OPStockInAltUnit><ConversionFactor>$apiF</ConversionFactor><ConFactorType>$cType</ConFactorType><SalePriceDU>$([double]$Data.salePriceDU)</SalePriceDU><PurchasePriceDU>$([double]$Data.purchasePriceDU)</PurchasePriceDU><DefaultPricesAppliedOnSales>2</DefaultPricesAppliedOnSales><DefaultPricesAppliedOnPurc>2</DefaultPricesAppliedOnPurc>" }
    $xml += "<SalePrice>$([double]$Data.salePrice)</SalePrice><PurchasePrice>$([double]$Data.purchasePrice)</PurchasePrice><MRP>$([double]$Data.mrp)</MRP><MinSalePrice>$([double]$Data.minSalePrice)</MinSalePrice><SalesDiscount>$([double]$Data.salesDiscount)</SalesDiscount><PurcDiscount>$([double]$Data.purcDiscount)</PurcDiscount><StockValPrice>$([double]$Data.stockValPrice)</StockValPrice><PackingUnitName>$(ConvertTo-ItemXmlSafe $Data.unit)</PackingUnitName><ConFactorPU>1</ConFactorPU><StockValMethod>5</StockValMethod><ItemSrNoType>1</ItemSrNoType><OPStockDetails>"
    
    $sr = 1; $sumAlt = 0.0; $mcCount = $Data.materialCenters.Count
    foreach ($mc in $Data.materialCenters) {
        $s = [double]$mc.opStock; $altVal = [Math]::Round($s * $apiF, 3)
        if ($sr -eq $mcCount) { $altVal =[Math]::Round($gAlt - $sumAlt, 3) } else { $sumAlt += $altVal }
        $xml += "<OPMCStockDetail><SrNo>$sr</SrNo><MCName>$($mc.name)</MCName><OPStockMainUnit>$s</OPStockMainUnit><OPStockAltUnit>$altVal</OPStockAltUnit><Amount>$([double]$mc.opAmount)</Amount></OPMCStockDetail>"
        $sr++
    }
    $xml += "</OPStockDetails>"

    if ($Data.minimumLevel -ne $null -and $Data.minimumLevel -ne "") { $xml += "<CriticalLevels>True</CriticalLevels><MinimumLevel>$([double]$Data.minimumLevel)</MinimumLevel><MinimumDays>$([int]$Data.minimumDays)</MinimumDays><ReorderLevel>$([double]$Data.reorderLevel)</ReorderLevel><ReorderDays>$([int]$Data.reorderDays)</ReorderDays><MaximumLevel>$([double]$Data.maximumLevel)</MaximumLevel><MaximumDays>$([int]$Data.maximumDays)</MaximumDays>" }
    $xml += "<MCWiseCriticalLevel>"
    foreach ($mc in $Data.materialCenters) {
        if ($mc.minimumLevel -ne $null -and $mc.minimumLevel -ne "") { $xml += "<MCWiseCriticalInfo><MCNameCL>$($mc.name)</MCNameCL><MinimumLevelMCWise>$([double]$mc.minimumLevel)</MinimumLevelMCWise><MinimumDaysMCWise>$([int]$mc.minimumDays)</MinimumDaysMCWise><ReorderLevelMCWise>$([double]$mc.reorderLevel)</ReorderLevelMCWise><ReorderDaysMCWise>$([int]$mc.reorderDays)</ReorderDaysMCWise><MaximumLevelMCWise>$([double]$mc.maximumLevel)</MaximumLevelMCWise><MaximumDaysMCWise>$([int]$mc.maximumDays)</MaximumDaysMCWise></MCWiseCriticalInfo>" }
    }
    $xml += "</MCWiseCriticalLevel><TaxCategory>$(ConvertTo-ItemXmlSafe $Data.taxCategory)</TaxCategory><TaxRateLocal>$([double]$Data.taxRateLocal)</TaxRateLocal><PercentOfAmount>100</PercentOfAmount><TaxInclSalePrice>$(if($Data.taxInclSalePrice){'True'}else{'False'})</TaxInclSalePrice><TaxInclPurcPrice>$(if($Data.taxInclPurcPrice){'True'}else{'False'})</TaxInclPurcPrice><HSNCode>$(ConvertTo-ItemXmlSafe $Data.hsnCode)</HSNCode><SpecifySalesAcc>True</SpecifySalesAcc><SalesAccount>$(ConvertTo-ItemXmlSafe $Data.salesAccount)</SalesAccount><SpecifyPurcAcc>True</SpecifyPurcAcc><PurchaseAccount>$(ConvertTo-ItemXmlSafe $Data.purchaseAccount)</PurchaseAccount></Item>"
    return $xml
}

function Create-Item {
    param($Data,[string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "Connect Fail" } }
    try { $xml = Build-ItemXml -Data $Data; $err = ""; $saved = $fi.SaveMasterFromXML(6, $xml,[ref]$err, $false)
        if ($saved) { Clear-ItemCaches -InstanceId $InstanceId -CompanyCode $CompanyCode; return @{ success = $true } }
        return @{ success = $false; error = $(if($err){$err}else{"Save Fail"}) }
    } catch {
        $script:ActiveConnection = $null 
        try {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
        return @{success = $false; error = "Database error. Connection reset."}
    } finally { Disconnect-BUSY $fi }
}

function Update-Item {
    param($Data, [string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "Connect Fail" } }
    try { $orig = $(if($Data._originalName){$Data._originalName}else{$Data.name}); $xml = Build-ItemXml -Data $Data -OriginalName $orig; $err = ""; $saved = $fi.SaveMasterFromXML(6, $xml,[ref]$err, $true)
        if ($saved) { Clear-ItemCaches -InstanceId $InstanceId -CompanyCode $CompanyCode; return @{ success = $true } }
        return @{ success = $false; error = $(if($err){$err}else{"Update Fail"}) }
    } catch {
        $script:ActiveConnection = $null 
        try {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
        return @{success = $false; error = "Database error. Connection reset."}
    } finally { Disconnect-BUSY $fi }
}

function Get-Units {
    param([string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "BUSY failed" } }
    try {
        $rst = $fi.GetRecordset("SELECT Name, Code FROM Master1 WHERE MasterType = 8 ORDER BY Name")
        $units = @()
        if ($rst -and $rst.RecordCount -ne 0) {
            $rst.MoveFirst()
            while (-not $rst.EOF) { $units += @{ code = [int][string]$rst.Fields.Item("Code").Value; name = [string]$rst.Fields.Item("Name").Value }; $rst.MoveNext() }
            try { $rst.Close() } catch {} 
        }
        return @{ success = $true; data = @($units) }
    } finally { Disconnect-BUSY $fi }
}

function Get-ItemGroups {
    param([string]$InstanceId = "",[string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "BUSY failed" } }
    try {
        $rst = $fi.GetRecordset("SELECT M1.Name, M1.Code, M1.Alias, (SELECT P.Name FROM Master1 P WHERE P.Code = M1.ParentGrp) AS ParentName FROM Master1 M1 WHERE M1.MasterType = 5 ORDER BY M1.Name")
        $groups = @()
        if ($rst -and $rst.RecordCount -gt 0) {
            $rst.MoveFirst()
            while (-not $rst.EOF) { 
                $aliasVal = $rst.Fields.Item("Alias").Value
                $parentVal = $rst.Fields.Item("ParentName").Value
                
                $groups += @{ 
                    code = [int][string]$rst.Fields.Item("Code").Value; 
                    name = [string]$rst.Fields.Item("Name").Value;
                    alias = if ($aliasVal -ne [System.DBNull]::Value -and $null -ne $aliasVal) { $aliasVal.ToString() } else { "" };
                    parent = if ($parentVal -ne [System.DBNull]::Value -and $null -ne $parentVal) { $parentVal.ToString() } else { "General" }
                }
                $rst.MoveNext() 
            }
            try { $rst.Close() } catch {} 
        }
        return @{ success = $true; data = @($groups) }
    } finally { Disconnect-BUSY $fi }
}

function Build-ItemGroupXml {
    param($Data, [string]$OriginalName = "")
    $name = if ($OriginalName -ne "") { $OriginalName } else { [string]$Data.name }
    $parent = $Data.parentGroup
    if ([string]::IsNullOrEmpty($parent) -or $parent.ToLower() -eq "general" -or $parent -eq "__GENERAL__") {
        return "<ItemGroup><Name>$(ConvertTo-ItemXmlSafe $name)</Name><Alias>$(ConvertTo-ItemXmlSafe $Data.alias)</Alias><PrimaryGroup>True</PrimaryGroup></ItemGroup>"
    } else {
        return "<ItemGroup><Name>$(ConvertTo-ItemXmlSafe $name)</Name><Alias>$(ConvertTo-ItemXmlSafe $Data.alias)</Alias><ParentGroupName>$(ConvertTo-ItemXmlSafe $parent)</ParentGroupName></ItemGroup>"
    }
}

function Get-TaxCategories {
    param([string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "BUSY failed" } }
    try {
        $rst = $fi.GetRecordset("SELECT Name, Code FROM Master1 WHERE MasterType = 25 ORDER BY Name")
        $cats = @()
        if ($rst -and $rst.RecordCount -ne 0) {
            $rst.MoveFirst()
            while (-not $rst.EOF) { $cats += @{ code = [int][string]$rst.Fields.Item("Code").Value; name =[string]$rst.Fields.Item("Name").Value }; $rst.MoveNext() }
            try { $rst.Close() } catch {}
        }
        return @{ success = $true; data = @($cats) }
    } finally { Disconnect-BUSY $fi }
}

function Create-ItemGroup {
    param($Data, [string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "Fail" } }
    try {
        $xml = Build-ItemGroupXml -Data $Data
        $err = ""; $saved = $fi.SaveMasterFromXML(5, $xml,[ref]$err, $false)
        if ($saved) { Clear-ItemCaches -InstanceId $InstanceId -CompanyCode $CompanyCode; return @{ success = $true } }
        return @{ success = $false; error = $err }
    } catch {
        $script:ActiveConnection = $null 
        try {[System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
        return @{success = $false; error = "Database error. Connection reset."}
    } finally { Disconnect-BUSY $fi }
}

function Update-ItemGroup {
    param($Data, [string]$InstanceId = "", [string]$CompanyCode = "")
    $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode; if (-not $fi) { return @{ success = $false; error = "Fail" } }
    try {
        $orig = if ($Data._originalName) { $Data._originalName } else { $Data.name }
        $xml = Build-ItemGroupXml -Data $Data -OriginalName $orig
        $err = ""; $saved = $fi.SaveMasterFromXML(5, $xml, [ref]$err, $true)
        if ($saved) { Clear-ItemCaches -InstanceId $InstanceId -CompanyCode $CompanyCode; return @{ success = $true } }
        return @{ success = $false; error = $err }
    } catch {
        $script:ActiveConnection = $null 
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($fi) | Out-Null } catch {}
        return @{success = $false; error = "Database error. Connection reset."}
    } finally { Disconnect-BUSY $fi }
}

# E14: Company-neutral SQL fiscal catalogue of AUTHORIZED item masters for
# Sale (9) or Purchase (2). No COM, native writes or company/name allowlists.
# The route resolves the authenticated user, company and voucher permissions.
function Get-OfflineVoucherItemPage {
    param(
        [string]$InstanceId = '',
        [string]$CompanyCode = '',
        [int[]]$AllowedGroupCodes = @(),
        [bool]$AllowAllItems = $false,
        [int]$Page = 1,
        [int]$PageSize = 200,
        [string]$C260FiscalKey = ''
    )
    if ([string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode)) {
        return @{success=$false;error='Authenticated company scope required for offline item catalog.'}
    }
    $Page = [Math]::Max(1, $Page)
    $PageSize = [Math]::Max(1, [Math]::Min(200, $PageSize))
    $ctx = $null; $cmd = $null; $reader = $null
    try {
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection -or @('0','1') -notcontains ([string]$ctx.dbType)) {
            throw 'Authenticated fiscal catalog connection unavailable; no partial cache was written.'
        }
        if ($C260FiscalKey -and $C260FiscalKey -cne (Get-C260CatalogFiscalKey $ctx)) {
            throw 'Fiscal catalog scope changed; retry after verifying the current company.'
        }
        $conn = $ctx.connection
        $accessFiscal = ([int]$ctx.dbType -eq 0)
        if ($accessFiscal) {
            # The fiscal BDS path is derived by the native company resolver,
            # not from a browser query or a different company's shared cache.
            $fiscalPath = [string]$ctx.database
            if (-not [System.IO.Path]::IsPathRooted($fiscalPath) -or
                -not [System.IO.File]::Exists($fiscalPath) -or
                -not [string]::Equals([string]$conn.DataSource, $fiscalPath, [StringComparison]::OrdinalIgnoreCase)) {
                throw 'Access fiscal database identity could not be verified. Catalog refused.'
            }
        }
        else {
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = 'SELECT DB_NAME()'
            $databaseName = [string]$cmd.ExecuteScalar()
            $cmd.Dispose(); $cmd = $null
            if (-not [string]::Equals($databaseName, [string]$ctx.database, [StringComparison]::OrdinalIgnoreCase)) { throw 'Fiscal database does not match authenticated company context. Refusing offline catalog.' }
        }
        $groupFilter = ''
        if (-not $AllowAllItems) {
            if (@($AllowedGroupCodes).Count -eq 0) {
                return @{success=$true;data=@();total=0;page=$Page;pageSize=$PageSize;totalPages=1}
            }
            $validCodes = @(
                Resolve-VoucherAllowedItemGroupCodesDirect -Connection $conn `
                    -AllowedGroupCodes @($AllowedGroupCodes) `
                    -InstanceId $InstanceId -CompanyCode $CompanyCode |
                Where-Object { [int]$_ -gt 0 } | Sort-Object -Unique
            )
            if ($validCodes.Count -eq 0) {
                return @{success=$true;data=@();total=0;page=$Page;pageSize=$PageSize;totalPages=1}
            }
            $inList = (@($validCodes) | ForEach-Object { [string][int]$_ }) -join ','
            $groupFilter = ' AND ParentGrp IN (' + $inList + ')'
        }
        $where = 'MasterType = 6' + $groupFilter
        $cmd = $conn.CreateCommand()
        $cmd.CommandText = 'SELECT COUNT(*) FROM Master1 WHERE ' + $where
        $cmd.CommandTimeout = 45
        $total = [int]$cmd.ExecuteScalar()
        $cmd.Dispose(); $cmd = $null
        $offset = ($Page - 1) * $PageSize
        if ($offset -gt 25000) { throw 'Catalog paging limit exceeded.' }
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 45
        if ($accessFiscal) {
            # Jet/Access does not implement SQL Server OFFSET/FETCH. Fetch only
            # the stable prefix required for this page; discard preceding rows.
            $fetchCount = $offset + $PageSize
            $cmd.CommandText = "SELECT TOP $fetchCount Code, Name, Alias FROM Master1 WHERE $where ORDER BY Name, Code"
        }
        else {
            $cmd.CommandText = @"
SELECT Code, Name, Alias FROM Master1
WHERE $where
ORDER BY Name, Code
OFFSET $offset ROWS FETCH NEXT $PageSize ROWS ONLY
"@
        }
        $reader = $cmd.ExecuteReader()
        $rows = New-Object 'System.Collections.Generic.List[object]'
        $seen = 0
        while ($reader.Read()) {
            $seen++
            if ($accessFiscal -and $seen -le $offset) { continue }
            $code = [int]$reader.GetValue(0)
            $name = if ($reader.IsDBNull(1)) { '' } else { [string]$reader.GetValue(1) }
            $alias = if ($reader.IsDBNull(2)) { '' } else { [string]$reader.GetValue(2) }
            $rows.Add(@{code=$code;name=$name;alias=$alias})
        }
        return @{
            success = $true; data = @($rows.ToArray()); total = $total
            page=$Page;pageSize=$PageSize
            totalPages=[Math]::Max(1,[Math]::Ceiling($total/[double]$PageSize))
        }
    }
    catch { return @{success=$false;error=$_.Exception.Message} }
    finally {
        if ($null -ne $reader) { try { $reader.Close(); $reader.Dispose() } catch {} }
        if ($null -ne $cmd) { try { $cmd.Dispose() } catch {} }
        if ($null -ne $ctx -and $null -ne $ctx.connection) { try { $ctx.connection.Close();$ctx.connection.Dispose() } catch {} }
    }
}


# E15: Fetch small, authorized batches of NATIVE item details for offline
# preparation. A 4,496-item company must not execute three stock queries and
# another HTTP round-trip for EACH selected item.  Master properties still come
# from BUSY GetMasterXML (not guessed from SQL). The shared COM manager remains
# the sole owner of the native connection. No voucher creates or mutations.
function Get-OfflineVoucherNativeItemDetailsBatch {
    param(
        [string]$InstanceId,
        [string]$CompanyCode,
        [int[]]$Codes,
        [int[]]$AllowedGroupCodes = @(),
        [bool]$AllowAllItems = $false,
        [string]$C260FiscalKey = ''
    )
    $codesUnique = @($Codes | Where-Object { [int]$_ -gt 0 } | Sort-Object -Unique)
    if ($codesUnique.Count -lt 1 -or $codesUnique.Count -gt 20 -or $codesUnique.Count -ne @($Codes).Count) {
        return @{ success=$false; error='Request 1 through 20 distinct positive item codes.' }
    }
    if ([string]::IsNullOrWhiteSpace($InstanceId) -or [string]::IsNullOrWhiteSpace($CompanyCode)) {
        return @{ success=$false; error='Authenticated company scope required.' }
    }
    $ctx = $null; $cmd = $null; $reader = $null; $fi = $null
    try {
        $ctx = Get-BusyCloudFastConfigDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or $null -eq $ctx.connection -or @('0','1') -notcontains ([string]$ctx.dbType)) {
            throw 'Authenticated fiscal native-detail connection unavailable.'
        }
        if ($C260FiscalKey -and $C260FiscalKey -cne (Get-C260CatalogFiscalKey $ctx)) {
            throw 'Fiscal native item scope changed; no batch returned.'
        }
        $conn = $ctx.connection
        if ([int]$ctx.dbType -eq 0) {
            # Preserve the same verified Access/BDS fiscal identity as paging.
            $fiscalPath = [string]$ctx.database
            if (-not [System.IO.Path]::IsPathRooted($fiscalPath) -or
                -not [System.IO.File]::Exists($fiscalPath) -or
                -not [string]::Equals([string]$conn.DataSource, $fiscalPath, [StringComparison]::OrdinalIgnoreCase)) {
                throw 'Access native-detail fiscal identity could not be verified.'
            }
        }
        else {
            $cmd = $conn.CreateCommand()
            $cmd.CommandText = 'SELECT DB_NAME()'
            $actualDb = [string]$cmd.ExecuteScalar()
            $cmd.Dispose(); $cmd = $null
            if (-not [string]::Equals($actualDb,[string]$ctx.database,[StringComparison]::OrdinalIgnoreCase)) {
                throw 'Native detail fiscal database does not match authenticated context.'
            }
        }
        $groupFilter = ''
        if (-not $AllowAllItems) {
            if (@($AllowedGroupCodes).Count -eq 0) { throw 'No permitted item groups for this user.' }
            $groups = @(Resolve-VoucherAllowedItemGroupCodesDirect -Connection $conn `
                -AllowedGroupCodes @($AllowedGroupCodes) `
                -InstanceId $InstanceId -CompanyCode $CompanyCode |
                Where-Object { [int]$_ -gt 0 } | Sort-Object -Unique)
            if ($groups.Count -eq 0) { throw 'No authorized item groups resolved.' }
            $groupCsv = (@($groups) | ForEach-Object { [string][int]$_ }) -join ','
            $groupFilter = ' AND ParentGrp IN ('+$groupCsv+')'
        }
        $codesCsv = (@($codesUnique) | ForEach-Object { [string][int]$_ }) -join ','
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 35
        $cmd.CommandText = 'SELECT Code, Name FROM Master1 WHERE MasterType=6 AND Code IN ('+$codesCsv+')'+$groupFilter
        $reader = $cmd.ExecuteReader()
        $permittedNames = @{}
        while ($reader.Read()) {
            $permittedNames[[int]$reader.GetValue(0)] = if ($reader.IsDBNull(1)) { '' } else { [string]$reader.GetValue(1) }
        }
        $reader.Close(); $reader.Dispose(); $reader = $null
        $cmd.Dispose(); $cmd = $null
        if ($permittedNames.Count -ne $codesUnique.Count) {
            throw 'At least one selected item is missing or not permitted in this company.'
        }
        # Build a single stock snapshot per 20-item batch instead of repeating
        # opening/transaction/centre queries for each item. These are estimates
        # captured while online; native COM still validates the eventual post.
        $mcNames = @{}
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 35
        $cmd.CommandText = 'SELECT Code, Name FROM Master1 WHERE MasterType=11'
        $reader = $cmd.ExecuteReader()
        while ($reader.Read()) {
            $mcNames[[string]$reader.GetValue(0)] = if ($reader.IsDBNull(1)) { '' } else { [string]$reader.GetValue(1) }
        }
        $reader.Close(); $reader.Dispose(); $reader = $null
        $cmd.Dispose(); $cmd = $null
        $stocks = @{}
        foreach ($code in $codesUnique) { $stocks[[int]$code] = @{} }
        foreach ($query in @(
            ('SELECT MasterCode1 AS Code, MasterCode2 AS MC, SUM(D1) AS Qty FROM Tran4 WHERE RecType=0 AND MasterCode1 IN ('+$codesCsv+') GROUP BY MasterCode1,MasterCode2'),
            ('SELECT MasterCode1 AS Code, MasterCode2 AS MC, SUM(Value1) AS Qty FROM Tran2 WHERE RecType=2 AND MasterCode1 IN ('+$codesCsv+') GROUP BY MasterCode1,MasterCode2')
        )) {
            $cmd = $conn.CreateCommand()
            $cmd.CommandTimeout = 45
            $cmd.CommandText = $query
            $reader = $cmd.ExecuteReader()
            while ($reader.Read()) {
                $code = [int]$reader.GetValue(0)
                $mcKey = if ($reader.IsDBNull(1)) { '' } else { [string]$reader.GetValue(1) }
                $mcName = if ($mcNames.ContainsKey($mcKey)) { [string]$mcNames[$mcKey] } else { 'Default' }
                if ([string]::IsNullOrWhiteSpace($mcName)) { $mcName = 'Default' }
                $quantity = if ($reader.IsDBNull(2)) { 0.0 } else { [double]$reader.GetValue(2) }
                $byCenter = $stocks[$code]
                if (-not $byCenter.ContainsKey($mcName)) { $byCenter[$mcName] = 0.0 }
                $byCenter[$mcName] += $quantity
            }
            $reader.Close(); $reader.Dispose(); $reader = $null
            $cmd.Dispose(); $cmd = $null
        }
        # Release direct SQL BEFORE native COM. Main has a single synchronous
        # request runspace; a shared native COM connection is not created by SQL.
        $ctx.connection.Close(); $ctx.connection.Dispose(); $ctx = $null
        $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $fi) { throw 'Native BUSY master reader unavailable.' }
        if ([string]$script:ActiveInstanceId -ne $InstanceId -or
            [string]$script:ActiveCompanyCode -ne $CompanyCode) {
            throw 'Native BUSY COM company changed during detail preparation.'
        }
        $results = New-Object 'System.Collections.Generic.List[object]'
        foreach ($requestedCode in $codesUnique) {
            $code = [int]$requestedCode
            $xmlText = [string]$fi.GetMasterXML($code)
            if ([string]::IsNullOrWhiteSpace($xmlText)) { throw ('Native item master '+$code+' is unavailable.') }
            $xml = [xml]$xmlText
            if ($null -eq $xml.Item) { throw ('Invalid native Item master XML for '+$code) }
            $name = [string]$xml.Item.Name
            if ([string]::IsNullOrWhiteSpace($name) -or
                -not [string]::Equals($name,[string]$permittedNames[$code],[StringComparison]::OrdinalIgnoreCase)) {
                throw ('Native/SQL item identity differs for '+$code+'. Rebuild later.')
            }
            $unit = [string]$xml.Item.MainUnit
            if ([string]::IsNullOrWhiteSpace($unit)) { throw ('Native unit missing for '+$code) }
            $altRequired = [string]$xml.Item.AltUnitReq -eq 'True'
            $byCenter = $stocks[$code]
            $mcStock = @($byCenter.Keys | ForEach-Object { @{ mcName=[string]$_; stock=[Math]::Round([double]$byCenter[$_],3) } })
            $nativeConversionFactor = if ($altRequired) { [double]$xml.Item.ConversionFactor } else { 1.0 }
            $nativeConversionType = if ($altRequired) { [int]$xml.Item.ConFactorType } else { 1 }
            $totalStock = 0.0
            foreach ($key in $byCenter.Keys) { $totalStock += [double]$byCenter[$key] }
            $results.Add(@{
                code=$code; name=$name; alias=[string]$xml.Item.Alias; group=[string]$xml.Item.ParentGroup
                unit=$unit
                salePrice=[double]$xml.Item.SalePrice; purchasePrice=[double]$xml.Item.PurchasePrice
                mrp=[double]$xml.Item.MRP; minSalePrice=[double]$xml.Item.MinSalePrice
                salesDiscount=[double]$xml.Item.SalesDiscount; purchaseDiscount=[double]$xml.Item.PurcDiscount
                stock=[Math]::Round($totalStock,3); mcStock=$mcStock
                altUnitReq=[bool]$altRequired; altUnit=[string]$xml.Item.AltUnit
                conversionFactor=$nativeConversionFactor
                conversionType=$nativeConversionType
                salePriceDU=[double]$xml.Item.SalePriceDU; purchasePriceDU=[double]$xml.Item.PurchasePriceDU
                taxCategory=[string]$xml.Item.TaxCategory; taxRateLocal=[double]$xml.Item.TaxRateLocal
                source='E15_NATIVE_MASTER_BATCH'
            })
        }
        return @{ success=$true; data=@($results.ToArray()); count=$results.Count }
    }
    catch { return @{ success=$false; error=$_.Exception.Message } }
    finally {
        if ($null -ne $reader) { try {$reader.Close();$reader.Dispose()} catch {} }
        if ($null -ne $cmd) { try {$cmd.Dispose()} catch {} }
        if ($null -ne $ctx -and $null -ne $ctx.connection) { try {$ctx.connection.Close();$ctx.connection.Dispose()} catch {} }
        if ($null -ne $fi) { try { Disconnect-BUSY $fi } catch {} }
    }
}
