# BUSYCLOUD_PDC_STAGE_A_READONLY_V1
# Pilot only: instance_2/Comp0005. Does not write to any database or call BUSY save APIs.
# Loaded lazily by GET /busy/pdc/receipt-status only, after authenticated admin/company checks.

function Convert-BCPdcReceiptXmlReadOnly {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$RawXml)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.MaxCharactersInDocument = 4194304
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $stringReader = New-Object System.IO.StringReader($RawXml)
    $xmlReader = $null
    try {
        $xmlReader = [System.Xml.XmlReader]::Create($stringReader, $settings)
        $doc.Load($xmlReader)
    }
    finally {
        if ($null -ne $xmlReader) { $xmlReader.Close() }
        $stringReader.Dispose()
    }
    if ($null -eq $doc.DocumentElement -or $doc.DocumentElement.LocalName -ne 'Receipt') {
        throw 'Native XML is not a Receipt document.'
    }
    $root = $doc.DocumentElement
    $pdcNode = $root.SelectSingleNode('./PDCDate')
    $rawDate = ''
    if ($null -ne $pdcNode) { $rawDate = ([string]$pdcNode.InnerText).Trim() }
    $pdcDate = $null
    $dateValid = $false
    if ($rawDate -ne '') {
        $parsed = [datetime]::MinValue
        $dateValid = [datetime]::TryParseExact($rawDate,'dd-MM-yyyy', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
        if ($dateValid) { $pdcDate = $parsed.ToString('yyyy-MM-dd') }
    }
    $markers = @($root.SelectNodes('./TranType | ./AccEntries/AccDetail/TranType | ./PendingBillDetails/BillDetail/BillRefs/TranType'))
    return @{
        checked = $true
        pdcDate = $pdcDate
        pdcDatePresent = ($null -ne $pdcNode)
        pdcDateValid = [bool]$dateValid
        pdcMarkerCount = [int]$markers.Count
    }
}

function Get-BCPdcPostingStatusReadOnly {
    param([object[]]$PostingTypes=@())
    $sorted = @($PostingTypes | Sort-Object recType)
    if ($sorted.Count -eq 1 -and [int]$sorted[0].recType -eq 5) { return 'PDC' }
    if ($sorted.Count -eq 1 -and [int]$sorted[0].recType -eq 1) { return 'Regular' }
    return 'Unknown'
}

function Get-BCPdcReceiptStatusReadOnly {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][int]$VchCode,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode,
        [bool]$IncludeXml = $false
    )
    # Both route and function have the same hard pilot boundary.
    if ($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005') {
        return @{ success=$false; error='Pilot is restricted to instance_2/Comp0005.'; errorCode='PILOT_SCOPE' }
    }
    if ($VchCode -le 0) {
        return @{ success=$false; error='vchCode must be a positive integer.'; errorCode='BAD_VCH_CODE' }
    }
    $ctx = $null
    $conn = $null
    $header = $null
    $postingRows = 0L
    $recTypeRows = @()
    try {
        $ctx = Get-BusyCloudApprovalDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if ($null -eq $ctx -or [int]$ctx.dbType -ne 1 -or $null -eq $ctx.connection) {
            throw 'The pilot requires a direct SQL fiscal database connection.'
        }
        # Ensure the resolver did not select the permanent company database.
        $resolvedDb = [string]$ctx.database
        if ($resolvedDb -notmatch '^BusyComp0005_db[0-9]+$') {
            throw 'Unexpected fiscal database selected for Comp0005.'
        }
        $conn = $ctx.connection
        if ($conn.State -ne [System.Data.ConnectionState]::Open) { $conn.Open() }

        $headCmd = $conn.CreateCommand()
        $headCmd.CommandTimeout = 5
        $headCmd.CommandText = 'SELECT TOP (1) [VchCode],[VchType],[VchNo],[VchSeriesCode],[Date] FROM [dbo].[Tran1] WHERE [VchCode]=@vchCode'
        [void]$headCmd.Parameters.Add('@vchCode',[System.Data.SqlDbType]::Int)
        $headCmd.Parameters['@vchCode'].Value = $VchCode
        $rdr = $null
        try {
            $rdr = $headCmd.ExecuteReader()
            if ($rdr.Read()) {
                $header = @{
                    vchCode=[int]$rdr['VchCode']
                    vchType=[int]$rdr['VchType']
                    vchNo=([string]$rdr['VchNo']).Trim()
                    vchSeriesCode=[int]$rdr['VchSeriesCode']
                    voucherDate=([datetime]$rdr['Date']).ToString('yyyy-MM-dd')
                }
            }
        }
        finally { if ($null -ne $rdr) { $rdr.Close(); $rdr.Dispose() }; $headCmd.Dispose() }
        if ($null -eq $header) {
            return @{ success=$false; error='Voucher code not found in the active fiscal database.'; errorCode='NOT_FOUND' }
        }
        if ($header.vchType -ne 14) {
            return @{ success=$false; error='Voucher is not a Receipt (VchType 14).'; errorCode='NOT_RECEIPT' }
        }

        $detailCmd = $conn.CreateCommand()
        $detailCmd.CommandTimeout = 5
        $detailCmd.CommandText = 'SELECT [RecType],COUNT_BIG(*) AS [RowCount] FROM [dbo].[Tran2] WHERE [VchCode]=@vchCode AND [VchType]=14 GROUP BY [RecType]'
        [void]$detailCmd.Parameters.Add('@vchCode',[System.Data.SqlDbType]::Int)
        $detailCmd.Parameters['@vchCode'].Value = $VchCode
        $rdr = $null
        try {
            $rdr = $detailCmd.ExecuteReader()
            while ($rdr.Read()) {
                $kind = [int]$rdr['RecType']
                $rowCount = [long]$rdr['RowCount']
                $postingRows += $rowCount
                $recTypeRows += @{ recType=$kind; rows=$rowCount }
            }
        }
        finally { if ($null -ne $rdr) { $rdr.Close(); $rdr.Dispose() }; $detailCmd.Dispose() }
    }
    catch {
        # Return a controlled error; do not leak connection strings or SQL credentials.
        Write-Warning ('[PDC-STAGE-A] Read-only lookup failed: ' + $_.Exception.Message)
        return @{ success=$false; error='Receipt status is temporarily unavailable. Check Main API logs.'; errorCode='READ_FAILED' }
    }
    finally { if ($null -ne $conn) { try { $conn.Close(); $conn.Dispose() } catch {} } }

    $recTypes = @($recTypeRows | Sort-Object recType)
    $receiptStatus = Get-BCPdcPostingStatusReadOnly -PostingTypes $recTypes

    $xmlInfo = @{ checked=$false; pdcDate=$null; pdcDatePresent=$false; pdcDateValid=$false; pdcMarkerCount=0 }
    $warnings = @()
    $consistent = $null
    if ($IncludeXml) {
        $fi = $null
        try {
            $fi = Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
            if ($null -eq $fi) { throw 'Native BUSY connection unavailable.' }
            $err = ''
            $rawXml = $null
            try { $rawXml = $fi.GetVchXML($VchCode,[ref]$err) }
            catch { $rawXml = $fi.GetVchXML($VchCode) }
            if ([string]::IsNullOrWhiteSpace([string]$rawXml)) { throw 'GetVchXML returned an empty result.' }
            $xmlInfo = Convert-BCPdcReceiptXmlReadOnly -RawXml ([string]$rawXml)
            if ($receiptStatus -eq 'PDC') {
                $consistent = [bool]($xmlInfo.pdcDatePresent -and $xmlInfo.pdcDateValid -and $xmlInfo.pdcMarkerCount -gt 0)
            } elseif ($receiptStatus -eq 'Regular') {
                $consistent = [bool](-not $xmlInfo.pdcDatePresent -and $xmlInfo.pdcMarkerCount -eq 0)
            }
            if ($null -ne $consistent -and -not $consistent) { $warnings += 'SQL status and native XML PDC markers disagree.' }
        }
        catch {
            $warnings += 'Native XML verification could not complete; SQL posting classification remains available.'
            Write-Warning ('[PDC-STAGE-A] Optional native XML read failed: ' + $_.Exception.Message)
        }
        finally { if ($null -ne $fi) { try { Disconnect-BUSY $fi } catch {} } }
    }
    return @{
        success=$true; readOnly=$true; pilotCompany='instance_2/Comp0005'
        data=@{
            vchCode=$VchCode; vchType=14; vchNo=$header.vchNo
            vchSeriesCode=$header.vchSeriesCode; voucherDate=$header.voucherDate
            status=$receiptStatus; postingRowCount=$postingRows
            postingTypes=@($recTypes); nativeXml=$xmlInfo
            xmlConsistent=$consistent; warnings=@($warnings)
        }
    }
}
