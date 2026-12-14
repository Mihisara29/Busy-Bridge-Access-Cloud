# BUSYCLOUD_PDC_STAGE_C1_OFFLINE_ONLY
# Isolated PDC creation XML transformer for Receipt VchType 14.
# NO COM, no SQL, no HTTP, no file writes, and NO SaveVchFromXML.
# Input is XML from the CURRENT, UNCHANGED Build-AccountingVoucherXml.

function Convert-BCReceiptCreateXmlToPdcPreview {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$RegularReceiptXml,
        [Parameter(Mandatory=$true)][string]$PdcDate,
        [string]$ExpectedVchNo = ''
    )
    $parsedDate=[datetime]::MinValue
    [string[]]$formats=@('yyyy-MM-dd','dd-MM-yyyy')
    if(-not [datetime]::TryParseExact($PdcDate,$formats,
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None,[ref]$parsedDate)) {
        throw 'PDC Date must be a real date in YYYY-MM-DD or DD-MM-YYYY format.'
    }
    if([string]::IsNullOrWhiteSpace($RegularReceiptXml) -or $RegularReceiptXml.Length -gt 2097152) {
        throw 'Base Receipt XML missing or exceeds 2 MB offline safety limit.'
    }

    $settings=New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing=[System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver=$null
    $settings.MaxCharactersInDocument=2097152
    $sr=New-Object System.IO.StringReader($RegularReceiptXml)
    $reader=$null
    $doc=New-Object System.Xml.XmlDocument
    $doc.XmlResolver=$null
    $doc.PreserveWhitespace=$true
    try {
        $reader=[System.Xml.XmlReader]::Create($sr,$settings)
        $doc.Load($reader)
    } finally {
        if($null -ne $reader){$reader.Close()}
        $sr.Dispose()
    }
    $root=$doc.DocumentElement
    if($null -eq $root -or $root.LocalName -cne 'Receipt') { throw 'Only the Receipt XML root is supported.' }
    $vchType=$root.SelectSingleNode('./VchType')
    if($null -eq $vchType -or ([string]$vchType.InnerText).Trim() -cne '14') {
        throw 'Only VchType 14 Receipt is supported.'
    }
    $numberNode=$root.SelectSingleNode('./VchNo')
    if($null -eq $numberNode -or [string]::IsNullOrWhiteSpace([string]$numberNode.InnerText)) {
        throw 'Base voucher number is missing.'
    }
    if(-not [string]::IsNullOrWhiteSpace($ExpectedVchNo) -and
       ([string]$numberNode.InnerText).Trim() -cne $ExpectedVchNo.Trim()) {
        throw 'Voucher number does not match the expected test identity.'
    }
    # A creation XML must never identify an existing native voucher.
    if($null -ne $root.SelectSingleNode('./tmpVchCode | ./OriginalID | ./tmpOldVchNo')) {
        throw 'Base XML contains existing-voucher identity markers; refusing creation preview.'
    }
    if(@($doc.SelectNodes('//PDCDate | //TranType')).Count -gt 0) {
        throw 'Base XML already contains PDC/TranType markers; refusing duplicate conversion.'
    }
    $accEntries=@($root.SelectNodes('./AccEntries/AccDetail'))
    if($accEntries.Count -lt 2) { throw 'Receipt requires at least two accounting postings.' }
    $debit=0; $credit=0
    foreach($acc in $accEntries) {
        if($null -eq $acc.SelectSingleNode('./AccountName') -or
            $null -eq $acc.SelectSingleNode('./AmountType') -or
            $null -eq $acc.SelectSingleNode('./AmtMainCur')) {
            throw 'An accounting entry lacks AccountName/AmountType/AmtMainCur.'
        }
        $amount=[decimal]0
        if(-not [decimal]::TryParse(([string]$acc.SelectSingleNode('./AmtMainCur').InnerText),
            [Globalization.NumberStyles]::Number,
            [Globalization.CultureInfo]::InvariantCulture,[ref]$amount)) {
            throw 'An accounting amount is not a valid decimal.'
        }
        $kind=([string]$acc.SelectSingleNode('./AmountType').InnerText).Trim()
        if($kind -eq '1') { $debit += 1 }
        elseif($kind -eq '2') { $credit += 1 }
        else { throw 'Unexpected accounting AmountType.' }
    }
    if($debit -lt 1 -or $credit -lt 1) { throw 'Receipt must have debit and credit postings.' }

    # Root PDCDate is located after VchType in native BUSY readback XML.
    $dateElement=$doc.CreateElement('PDCDate')
    $dateElement.InnerText=$parsedDate.ToString('dd-MM-yyyy',[Globalization.CultureInfo]::InvariantCulture)
    [void]$root.InsertAfter($dateElement,$vchType)

    # BUSY native Receipt root TranType=1; the legacy builder omits this tag.
    $rootMarker=$doc.CreateElement('TranType')
    $rootMarker.InnerText='1'
    $tranCur=$root.SelectSingleNode('./TranCurName')
    if($null -ne $tranCur) { [void]$root.InsertAfter($rootMarker,$tranCur) }
    else {
        $accParent=$root.SelectSingleNode('./AccEntries')
        if($null -eq $accParent){throw 'Missing AccEntries.'}
        [void]$root.InsertBefore($rootMarker,$accParent)
    }

    # One TranType=1 on each native accounting entry.
    foreach($acc in $accEntries) {
        $marker=$doc.CreateElement('TranType')
        $marker.InnerText='1'
        $pivot=$acc.SelectSingleNode('./tmpVchCode')
        if($null -eq $pivot) { $pivot=$acc.SelectSingleNode('./AmtMainCur') }
        [void]$acc.InsertAfter($marker,$pivot)
    }
    # Pending Bill-by-Bill references are marked, but AccDetail/BillRefs
    # are NOT changed, matching the native PDC example previously verified.
    $pendingRefs=@($root.SelectNodes('./PendingBillDetails/BillDetail/BillRefs'))
    foreach($billRef in $pendingRefs) {
        $marker=$doc.CreateElement('TranType')
        $marker.InnerText='1'
        $approval=$billRef.SelectSingleNode('./ApprovalStatus')
        if($null -ne $approval) { [void]$billRef.InsertBefore($marker,$approval) }
        else { [void]$billRef.AppendChild($marker) }
    }
    $count=@($root.SelectNodes('./TranType | ./AccEntries/AccDetail/TranType | ./PendingBillDetails/BillDetail/BillRefs/TranType')).Count
    $expected=1+$accEntries.Count+$pendingRefs.Count
    if($count -ne $expected){throw 'Generated XML marker count mismatch.'}
    # Treat this as PREVIEW XML only. This function never saves anything.
    return [pscustomobject]@{
        xml=$doc.OuterXml
        pdcDate=$parsedDate.ToString('yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)
        postingRows=$accEntries.Count
        pendingBbaRefs=$pendingRefs.Count
        pdcMarkers=$count
        readOnly=$true
    }
}
