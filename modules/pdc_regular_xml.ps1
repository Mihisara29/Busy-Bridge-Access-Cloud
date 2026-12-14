# BusyCloud C9 - DEVELOPMENT REVIEW ONLY
# Pure XML transform. No COM/SQL/HTTP, no SaveVchFromXML. Do NOT install as a route.
# Requires an independently verified native PDC status before invocation.
# PowerShell 5.1 compatible.
function New-BCPdcRegularXmlCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$RawXml,
        [Parameter(Mandatory=$true)][ValidateRange(1,2147483647)][int]$ExpectedVchCode,
        [Parameter(Mandatory=$true)][ValidateNotNullOrEmpty()][string]$ExpectedVchNo,
        [Parameter(Mandatory=$true)][ValidateSet('PDC','Regular','Unknown')][string]$VerifiedPostingStatus,
        [string]$RegularizedDateLocal = ''
    )
    if ($VerifiedPostingStatus -cne 'PDC') { throw 'Native Tran2 posting must be verified as PDC before preparing a conversion.' }
    if ($RawXml.Length -gt 4194304) { throw 'Voucher XML exceeds 4 MB limit.' }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.MaxCharactersInDocument = 4194304
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.PreserveWhitespace = $true
    $sr = New-Object System.IO.StringReader($RawXml)
    $reader = $null
    try {
        $reader = [System.Xml.XmlReader]::Create($sr, $settings)
        $doc.Load($reader)
    } finally {
        if ($null -ne $reader) { $reader.Close() }
        $sr.Dispose()
    }
    $root = $doc.DocumentElement
    if ($null -eq $root -or $root.LocalName -cne 'Receipt' -or $root.NamespaceURI -ne '') {
        throw 'Only an unnamespaced BUSY Receipt XML root is supported.'
    }
    function Get-C9Single([System.Xml.XmlNode]$parent,[string]$path) {
        $nodes = @($parent.SelectNodes($path))
        if ($nodes.Count -ne 1) { throw "Expected exactly one node at $path; found $($nodes.Count)." }
        return ([string]$nodes[0].InnerText).Trim()
    }
    if ((Get-C9Single $root './VchType') -cne '14') { throw 'VchType must be Receipt (14).' }
    if ((Get-C9Single $root './VchNo') -cne $ExpectedVchNo) { throw 'Voucher number mismatch.' }
    if ((Get-C9Single $root './tmpVchCode') -cne ([string]$ExpectedVchCode)) { throw 'Voucher code mismatch.' }
    $dateText = Get-C9Single $root './Date'
    $pdctext = Get-C9Single $root './PDCDate'
    foreach ($date in @($dateText,$pdctext)) {
        $parsed = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($date, 'dd-MM-yyyy', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            throw 'Invalid voucher or PDC date.'
        }
    }
    $originalId = Get-C9Single $root './OriginalID'
    if ($originalId -notlike "*;$ExpectedVchNo;*") { throw 'OriginalID does not contain expected voucher number.' }
    # Observed native conversion removes only these PDC-specific XML nodes.
    $paths = @(
        './PDCDate',
        './TranType',
        './AccEntries/AccDetail/TranType',
        './PendingBillDetails/BillDetail/BillRefs/TranType'
    )
    $nodes = @()
    foreach ($path in $paths) { $nodes += @($root.SelectNodes($path)) }
    $accEntries = @($root.SelectNodes('./AccEntries/AccDetail'))
    if ($accEntries.Count -lt 2 -or $accEntries.Count -gt 30) { throw 'Unexpected accounting entry count.' }
    $pendingRefs = @($root.SelectNodes('./PendingBillDetails/BillDetail/BillRefs'))
    # Fail closed if any accounting entry or pending bill reference lacks its expected marker.
    # The fixture has 1 root TranType, 1 per account entry and 1 per pending reference.
    $required = 2 + $accEntries.Count + $pendingRefs.Count
    if ($nodes.Count -ne $required) { throw "Unsupported PDC XML marker layout: expected $required; found $($nodes.Count)." }
    $allTrans = @($root.SelectNodes('.//TranType'))
    if ($allTrans.Count -ne ($nodes.Count-1)) { throw 'Unexpected nested TranType; refusing conversion.' }
    foreach ($node in $nodes) {
        if ($node.LocalName -eq 'TranType' -and ([string]$node.InnerText).Trim() -cne '1') {
            throw 'Unexpected TranType value.'
        }
    }
    # Financial and identity elements are not recalculated: save the exact XML before/after.
    # Return candidate for INTERNAL REVIEW ONLY. This function does NOT invoke SaveVchFromXML.
    foreach ($node in $nodes) { [void]$node.ParentNode.RemoveChild($node) }
    if (@($root.SelectNodes('.//PDCDate | .//TranType')).Count -ne 0) { throw 'PDC marker remains.' }

    # C58: Narration1 is the visible/main BUSY narration. Narration2 is a
    # correlation marker and MUST remain unchanged. This date is the intended
    # company-local conversion date; the native caller verifies it post-save.
    $expectedNarration1 = $null
    if (-not [string]::IsNullOrWhiteSpace($RegularizedDateLocal)) {
        $localDate = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($RegularizedDateLocal, 'yyyy-MM-dd',
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None, [ref]$localDate)) {
            throw 'C58_INVALID_REGULARIZATION_DATE'
        }
        $infoNodes = @($root.SelectNodes('./VchOtherInfoDetails'))
        if ($infoNodes.Count -ne 1) { throw 'C58_NATIVE_MAIN_NARRATION_CONTAINER_REQUIRED' }
        $narrationNodes = @($infoNodes[0].SelectNodes('./Narration1'))
        if ($narrationNodes.Count -gt 1) { throw 'C58_DUPLICATE_MAIN_NARRATION' }
        $oldNarration = if ($narrationNodes.Count -eq 1) { [string]$narrationNodes[0].InnerText } else { '' }
        if ($oldNarration -match '(?i)PDC Regularized Date\s*:') {
            throw 'C58_EXISTING_REGULARIZATION_MARKER_REVIEW'
        }
        $stamp = 'PDC Regularized Date: ' + $localDate.ToString('dd-MM-yyyy')
        $expectedNarration1 = if ([string]::IsNullOrWhiteSpace($oldNarration)) {
            $stamp
        } else {
            $oldNarration.TrimEnd() + ' | ' + $stamp
        }
        # Never truncate customer narration or silently discard an old value.
        if ($expectedNarration1.Length -gt 1000) { throw 'C58_NARRATION_TOO_LONG_REVIEW' }
        if ($narrationNodes.Count -eq 0) {
            $newNode = $doc.CreateElement('Narration1')
            [void]$infoNodes[0].PrependChild($newNode)
            $narrationNodes = @($newNode)
        }
        $narrationNodes[0].InnerText = $expectedNarration1
    }

    if ((Get-C9Single $root './VchNo') -cne $ExpectedVchNo -or
        (Get-C9Single $root './tmpVchCode') -cne ([string]$ExpectedVchCode) -or
        (Get-C9Single $root './Date') -cne $dateText -or
        (Get-C9Single $root './OriginalID') -cne $originalId) {
        throw 'Unexpected voucher identity change.'
    }
    return @{
        success=$true; readOnly=$true; vchCode=$ExpectedVchCode; vchNo=$ExpectedVchNo
        voucherDate=$dateText; oldPdcDate=$pdctext; removedNodeCount=$nodes.Count
        # This is sensitive account XML: never send in API response or logs.
        expectedNarration1=$expectedNarration1; regularizedDateLocal=$RegularizedDateLocal
        candidateXml=$doc.OuterXml
    }
}


# C58: Read-only verification of the native BUSY main narration after SaveVchFromXML.
function Test-BCPdcC58MainNarrationReadback {
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string]$RawXml,
          [Parameter(Mandatory=$true)][string]$ExpectedNarration1)
    if ($RawXml.Length -gt 4194304) { return $false }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.MaxCharactersInDocument = 4194304
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $sr = New-Object System.IO.StringReader($RawXml)
    $reader = $null
    try {
        $reader = [System.Xml.XmlReader]::Create($sr, $settings)
        $doc.Load($reader)
        if ($null -eq $doc.DocumentElement -or $doc.DocumentElement.LocalName -cne 'Receipt') { return $false }
        $nodes = @($doc.SelectNodes('/Receipt/VchOtherInfoDetails/Narration1'))
        return ($nodes.Count -eq 1 -and [string]$nodes[0].InnerText -ceq $ExpectedNarration1)
    }
    finally {
        if ($null -ne $reader) { $reader.Close() }
        $sr.Dispose()
    }
}
