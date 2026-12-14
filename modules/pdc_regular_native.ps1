# Stage C11 - native PDC->Regular conversion PILOT source, NOT INSTALLED.
# Default native write gate is OFF; no API route; no commission calculation.
# Tested fixture: SQL instance_2 / Comp0005; use disposable vouchers only.
# A developer must explicitly review the source and enable the gate after approval.
$script:BCPdcC11NativeSaveEnabled = ([string]$env:BUSYCLOUD_PDC_C30_CONVERSION_WRITES -ceq 'I_ENABLE_TEST_PDC_CONVERSION')

function Get-BCPdcC11Sha256 {
    param([Parameter(Mandatory=$true)][string]$Value)
    $bytes=[System.Text.Encoding]::UTF8.GetBytes($Value)
    $sha=[System.Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($bytes))).Replace('-','').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-BCPdcC11AccountingFingerprint {
    param([Parameter(Mandatory=$true)][string]$Xml)
    $doc=New-Object System.Xml.XmlDocument
    $doc.XmlResolver=$null
    $doc.PreserveWhitespace=$false
    $settings=New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing=[System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver=$null
    $settings.MaxCharactersInDocument=4194304
    $sr=New-Object System.IO.StringReader($Xml)
    $reader=$null
    try { $reader=[System.Xml.XmlReader]::Create($sr,$settings);$doc.Load($reader) }
    finally { if($reader){$reader.Close()};$sr.Dispose() }
    $root=$doc.DocumentElement
    if(-not $root -or $root.LocalName -cne 'Receipt'){throw 'FINANCIAL_XML_NOT_RECEIPT'}
    foreach($path in @('./VchType','./VchNo','./OriginalID','./Date','./tmpVchCode','./AccEntries','./PendingBillDetails')){
        if(@($root.SelectNodes($path)).Count -ne 1){throw 'FINANCIAL_XML_MISSING_FIELDS'}
    }
    if(@($root.SelectNodes('.//TranType | .//PDCDate')).Count -ne 0){throw 'FINANCIAL_XML_PDC_MARKERS'}
    # Fingerprint only identity and financial/accounting payload, not mutable BUSY display metadata.
    $pieces=New-Object System.Collections.ArrayList
    foreach($path in @('./VchType','./VchNo','./OriginalID','./Date','./tmpVchCode','./VchSeriesName','./MasterName1','./AccEntries','./PendingBillDetails')){
        $n=$root.SelectSingleNode($path)
        if($n){[void]$pieces.Add($path+'='+$n.OuterXml)}
    }
    return Get-BCPdcC11Sha256 -Value ($pieces -join [char]10)
}

function Get-BCPdcC11ReceiptHeader {
    param([int]$VchCode,[string]$InstanceId,[string]$CompanyCode)
    $ctx=$null;$cn=$null
    try {
        if(-not (Get-Command 'Get-BusyCloudApprovalDbContext' -CommandType Function -ErrorAction SilentlyContinue)){
            throw 'MISSING_FISCAL_RESOLVER'
        }
        $ctx=Get-BusyCloudApprovalDbContext -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $ctx -or [int]$ctx.dbType -ne 1 -or
          [string]$ctx.database -notmatch '^BusyComp0005_db[0-9]+$' -or -not $ctx.connection){throw 'WRONG_FISCAL_CONTEXT'}
        $cn=$ctx.connection
        if($cn.State -ne [System.Data.ConnectionState]::Open){$cn.Open()}
        $cmd=$cn.CreateCommand()
        try {
            $cmd.CommandTimeout=6
            $cmd.CommandText='SELECT VchCode,VchType,VchNo,[Date],ApprovalStatus,Cancelled,VchCancelled FROM dbo.Tran1 WHERE VchCode=@id AND VchType=14'
            $p=$cmd.Parameters.Add('@id',[System.Data.SqlDbType]::Int);$p.Value=$VchCode
            $r=$cmd.ExecuteReader()
            try {
                if(-not $r.Read()){throw 'RECEIPT_HEADER_NOT_FOUND'}
                $data=@{vchCode=[int]$r['VchCode'];vchType=[int]$r['VchType'];vchNo=([string]$r['VchNo']).Trim();voucherDate=([datetime]$r['Date']).ToString('yyyy-MM-dd');approvalStatus=[int]$r['ApprovalStatus'];cancelled=[bool]$r['Cancelled'];vchCancelled=[bool]$r['VchCancelled']}
                if($r.Read()){throw 'DUPLICATE_RECEIPT_HEADER'}
                return $data
            }finally{$r.Close();$r.Dispose()}
        }finally{$cmd.Dispose()}
    }finally{if($cn){try{$cn.Close();$cn.Dispose()}catch{}}}
}

function Save-BCPdcC11EncryptedBackup {
    param([string]$RawXml,[int]$VchCode)
    # Local encrypted safety copy. Avoid plaintext XML on disk or in user-visible messages.
    Add-Type -AssemblyName System.Security
    $source=[System.Text.Encoding]::UTF8.GetBytes($RawXml)
    $protected=[System.Security.Cryptography.ProtectedData]::Protect($source,$null,[System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    $dir=Join-Path $env:LOCALAPPDATA 'BusyCloud-PDC-C11-Backups'
    if(-not (Test-Path -LiteralPath $dir)){[void](New-Item -ItemType Directory -Path $dir -Force)}
    $file=Join-Path $dir ('Receipt-'+$VchCode+'-'+[guid]::NewGuid().ToString('N')+'.dpapi')
    $fs=New-Object System.IO.FileStream($file,[System.IO.FileMode]::CreateNew,[System.IO.FileAccess]::Write,[System.IO.FileShare]::None)
    try {$fs.Write($protected,0,$protected.Length);$fs.Flush($true)}finally{$fs.Dispose()}
    # Validate backup can be restored by the same Windows user.
    $bytes=[System.IO.File]::ReadAllBytes($file)
    $restored=[System.Security.Cryptography.ProtectedData]::Unprotect($bytes,$null,[System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    if((Get-BCPdcC11Sha256 -Value ([System.Text.Encoding]::UTF8.GetString($restored))) -cne (Get-BCPdcC11Sha256 -Value $RawXml)){
        throw 'ENCRYPTED_BACKUP_VERIFICATION_FAILED'
    }
    return $file
}

function Invoke-BCPdcC11PilotConversion {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][ValidateRange(1,2147483647)][int]$VchCode,
        [Parameter(Mandatory=$true)][ValidateNotNullOrEmpty()][string]$ExpectedVchNo,
        [Parameter(Mandatory=$true)][string]$InstanceId,
        [Parameter(Mandatory=$true)][string]$CompanyCode,
        [ValidateSet('Preview','Commit')][string]$Mode='Preview',
        [string]$ExpectedSourceSha256='',
        [string]$Confirmation='',
        [int]$ApprovedDisposableVoucherCode=0
    )
    $fi=$null;$saveAttempted=$false;$backup=''
    try {
        if($InstanceId -ine 'instance_2' -or $CompanyCode -ine 'Comp0005'){throw 'PILOT_SCOPE'}
        if($ExpectedVchNo.Length -gt 100){throw 'BAD_NUMBER'}
        foreach($fn in @('Get-BCPdcReceiptStatusReadOnly','Test-BCPdcRegularConversionPreflight','New-BCPdcRegularXmlCandidate','Connect-BUSY','Disconnect-BUSY')){
            if(-not (Get-Command $fn -CommandType Function -ErrorAction SilentlyContinue)){throw 'MISSING_DEPENDENCY'}
        }
        if($Mode -eq 'Commit'){
            if(-not [bool]$script:BCPdcC11NativeSaveEnabled){throw 'NATIVE_SAVE_GATE_DISABLED'}
            if($ApprovedDisposableVoucherCode -ne $VchCode){throw 'DISPOSABLE_TEST_VOUCHER_NOT_CONFIRMED'}
            $expectedConfirmation='CONVERT-'+$VchCode+'-'+$ExpectedVchNo
            if($Confirmation -cne $expectedConfirmation){throw 'EXPLICIT_CONFIRMATION_REQUIRED'}
            if($ExpectedSourceSha256 -cnotmatch '^[0-9a-f]{64}$'){throw 'EXPECTED_HASH_REQUIRED'}
        }
        $preflight=Test-BCPdcRegularConversionPreflight -VchCode $VchCode -ExpectedVchNo $ExpectedVchNo -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $preflight.success){throw 'PREFLIGHT_REJECTED'}
        $header=Get-BCPdcC11ReceiptHeader -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($header.vchCode -ne $VchCode -or $header.vchType -ne 14 -or $header.vchNo -cne $ExpectedVchNo -or
           $header.cancelled -or $header.vchCancelled -or $header.approvalStatus -notin @(0,1,2)){
            throw 'RECEIPT_HEADER_NOT_ELIGIBLE'
        }
        $fi=Connect-BUSY -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $fi){throw 'NATIVE_CONNECTION_FAILED'}
        $err='';$rawXml=$null
        try {$rawXml=$fi.GetVchXML($VchCode,[ref]$err)}catch{$rawXml=$fi.GetVchXML($VchCode)}
        if([string]::IsNullOrWhiteSpace([string]$rawXml)){throw 'NATIVE_XML_EMPTY'}
        $sourceHash=Get-BCPdcC11Sha256 -Value ([string]$rawXml)
        # C58: This is the COMPANY-LOCAL REALIZATION date, never the original
        # Receipt voucher date or the originally planned PDC date.
        $c58LocalDate = ''
        if ($Mode -eq 'Commit') {
            $c58TimeZone = [System.TimeZoneInfo]::FindSystemTimeZoneById('Sri Lanka Standard Time')
            $c58LocalDate = [System.TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $c58TimeZone).ToString('yyyy-MM-dd')
        }
        $candidate=New-BCPdcRegularXmlCandidate -RawXml ([string]$rawXml) -ExpectedVchCode $VchCode -ExpectedVchNo $ExpectedVchNo -VerifiedPostingStatus 'PDC' -RegularizedDateLocal $c58LocalDate
        $fingerprint=Get-BCPdcC11AccountingFingerprint -Xml ([string]$candidate.candidateXml)
        $status=Get-BCPdcReceiptStatusReadOnly -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
        if(-not $status.success -or -not $status.data -or [string]$status.data.status -cne 'PDC' -or
            -not [bool]$status.data.xmlConsistent -or [int]$status.data.postingRowCount -ne [int]$preflight.postingRowCount){
            throw 'PDC_STATE_CHANGED'
        }
        $header2=Get-BCPdcC11ReceiptHeader -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
        if($header2.vchNo -cne $ExpectedVchNo -or $header2.voucherDate -cne $header.voucherDate -or
           $header2.approvalStatus -ne $header.approvalStatus -or $header2.cancelled -or $header2.vchCancelled){
            throw 'RECEIPT_HEADER_CHANGED'
        }
        $err='';$rawAgain=$null
        try{$rawAgain=$fi.GetVchXML($VchCode,[ref]$err)}catch{$rawAgain=$fi.GetVchXML($VchCode)}
        if((Get-BCPdcC11Sha256 -Value ([string]$rawAgain)) -cne $sourceHash){throw 'NATIVE_XML_CHANGED'}
        if($Mode -eq 'Preview'){
            return @{success=$true;mode='Preview';readOnly=$true;vchCode=$VchCode;vchNo=$ExpectedVchNo;sourceSha256=$sourceHash;originalVoucherDate=$header.voucherDate;originalPdcDate=$candidate.oldPdcDate;nativeSavePerformed=$false;commissionCalculated=$false;next='Do not save until approved pilot review, date decision and backup checks.'}
        }
        if($ExpectedSourceSha256 -cne $sourceHash){throw 'SOURCE_HASH_NOT_MATCHED'}
        $backup=Save-BCPdcC11EncryptedBackup -RawXml ([string]$rawXml) -VchCode $VchCode
        # On attempted native save, NEVER auto-retry after timeout/error; outcome may be unknown.
        # A save spanning midnight is not allowed to stamp a stale date.
        if ([System.TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $c58TimeZone).ToString('yyyy-MM-dd') -cne $c58LocalDate) {
            throw 'CONVERSION_DATE_BOUNDARY_REVIEW'
        }
        $saveAttempted=$true;$saveError=''
        $saved=$fi.SaveVchFromXML(14,[string]$candidate.candidateXml,[ref]$saveError,$true)
        if($saved -ne $true){throw 'NATIVE_SAVE_UNCERTAIN'}
        $nativeSaveReturnedAtUtc=[datetime]::UtcNow
        $after=Get-BCPdcReceiptStatusReadOnly -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode -IncludeXml $true
        $postHeader=Get-BCPdcC11ReceiptHeader -VchCode $VchCode -InstanceId $InstanceId -CompanyCode $CompanyCode
        if(-not $after.success -or -not $after.data -or [string]$after.data.status -cne 'Regular' -or
           -not [bool]$after.data.xmlConsistent -or [int]$after.data.postingRowCount -ne [int]$preflight.postingRowCount -or
           $postHeader.vchNo -cne $ExpectedVchNo -or $postHeader.voucherDate -cne $header.voucherDate -or
           $postHeader.approvalStatus -ne $header.approvalStatus -or $postHeader.cancelled -or $postHeader.vchCancelled){
            throw 'POST_SAVE_REVIEW_REQUIRED'
        }
        $xmlErr='';$postXml=$null
        try{$postXml=$fi.GetVchXML($VchCode,[ref]$xmlErr)}catch{$postXml=$fi.GetVchXML($VchCode)}
        if((Get-BCPdcC11AccountingFingerprint -Xml ([string]$postXml)) -cne $fingerprint){throw 'FINANCIAL_PARITY_REVIEW_REQUIRED'}
        if (-not (Test-BCPdcC58MainNarrationReadback -RawXml ([string]$postXml) -ExpectedNarration1 ([string]$candidate.expectedNarration1))) { throw 'C58_NARRATION_READBACK_REVIEW_REQUIRED' }
        if ($nativeSaveReturnedAtUtc.AddMinutes(330).ToString('yyyy-MM-dd') -cne $c58LocalDate) { throw 'CONVERSION_DATE_BOUNDARY_REVIEW' }
        if($nativeSaveReturnedAtUtc.AddMinutes(330).Date -ne ([datetime]::UtcNow).AddMinutes(330).Date){throw 'CONVERSION_MIDNIGHT_BOUNDARY_REVIEW'}
        return @{success=$true;mode='Commit';readOnly=$false;vchCode=$VchCode;vchNo=$ExpectedVchNo;nativeSavePerformed=$true;postStatus='Regular';backupPath=$backup;sourceSha256=$sourceHash;voucherDate=$header.voucherDate;verifiedAtUtc=($nativeSaveReturnedAtUtc.ToString('o'));commissionCalculated=$false;status='CONVERTED_NO_COMMISSION'}
    }catch{
        $reason=[string]$_.Exception.Message
        $allowed=@('PILOT_SCOPE','BAD_NUMBER','MISSING_DEPENDENCY','NATIVE_SAVE_GATE_DISABLED','DISPOSABLE_TEST_VOUCHER_NOT_CONFIRMED','EXPLICIT_CONFIRMATION_REQUIRED','EXPECTED_HASH_REQUIRED','PREFLIGHT_REJECTED','RECEIPT_HEADER_NOT_ELIGIBLE','NATIVE_CONNECTION_FAILED','NATIVE_XML_EMPTY','PDC_STATE_CHANGED','RECEIPT_HEADER_CHANGED','NATIVE_XML_CHANGED','SOURCE_HASH_NOT_MATCHED','NATIVE_SAVE_UNCERTAIN','POST_SAVE_REVIEW_REQUIRED','FINANCIAL_PARITY_REVIEW_REQUIRED','CONVERSION_MIDNIGHT_BOUNDARY_REVIEW','CONVERSION_DATE_BOUNDARY_REVIEW','C58_NARRATION_READBACK_REVIEW_REQUIRED')
        if($reason -notin $allowed){$reason='UNEXPECTED_NATIVE_ERROR'}
        return @{success=$false;mode=$Mode;readOnly=(-not $saveAttempted);nativeSaveAttempted=$saveAttempted;vchCode=$VchCode;errorCode=$reason;status=$(if($saveAttempted){'MANUAL_REVIEW_NO_RETRY'}else{'REJECTED_BEFORE_SAVE'});backupPath=$backup;commissionCalculated=$false}
    }finally{
        if($fi){try{Disconnect-BUSY $fi}catch{}}
    }
}
