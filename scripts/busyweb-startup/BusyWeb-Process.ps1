# BusyWeb process host - Windows PowerShell 5.1 compatible.
# This script runs in its own console; launched by Start-BusyWebAll.ps1.
param(
    [Parameter(Mandatory=$true)][ValidateSet('Main','Reports','Offline','Executive','WhatsApp','Frontend')][string]$Component,
    [string]$BackendRoot = 'C:\Busy-Bridge-Access-Cloud',
    [string]$FrontendRoot = 'C:\busy-bevy - Local',
    [string]$ChromePath = ''
)
$ErrorActionPreference = 'Stop'
try {
    $Host.UI.RawUI.WindowTitle = "BusyWeb - $Component"
    Write-Host "[BUSYWEB] Starting $Component" -ForegroundColor Cyan
    switch ($Component) {
        'Main' {
            # C168: only this child process gets the C166/Comp0005 test flags.
            if ([IntPtr]::Size -ne 4) { throw 'Main requires 32-bit PowerShell for BUSY COM.' }
            $env:BUSYCLOUD_C156_MASTER_DRIVEN_TEST_GATE = '1'
            $env:BUSYCLOUD_C153_COMP0005_ADDITIVE_GATE = '0'
            $env:BUSYCLOUD_C145_COMP0005_TEST_GATE = '0'
            # C230: user approved native auto sync across their TEST companies.
            # Only this Main child receives the switches; all posting still
            # requires authenticated scoped preflight, durable UUID claim and
            # one COM attempt. Restore the C230 backup to disable globally.
            $env:BUSYWEB_C226_NATIVE_POSTING = '1'
            $env:BUSYWEB_C227_AUTO_DOC_SYNC = '1'
            Write-Host '[C168-MAIN] Comp0005 TEST masterDrivenGate=1; C145/C153 gates=0' -ForegroundColor Yellow
            Write-Host '[C230-MAIN] Four-document native/auto posting ENABLED for test companies (3/4/10/11)' -ForegroundColor Yellow
            Set-Location -LiteralPath $BackendRoot
            & (Join-Path $BackendRoot 'busy_api.ps1') -Port 8081 -ServiceMode Main
            break
        }
        'Offline' {
            if ([IntPtr]::Size -ne 4) { throw 'Offline requires 32-bit PowerShell for BUSY COM.' }
            # Preserve the existing native writer configuration; no company-specific additions.
            $env:BUSYCLOUD_C156_MASTER_DRIVEN_TEST_GATE = '1'
            $env:BUSYCLOUD_C153_COMP0005_ADDITIVE_GATE = '0'
            $env:BUSYCLOUD_C145_COMP0005_TEST_GATE = '0'
            $env:BUSYWEB_C226_NATIVE_POSTING = '1'
            $env:BUSYWEB_C227_AUTO_DOC_SYNC = '1'
            Set-Location -LiteralPath $BackendRoot
            & (Join-Path $BackendRoot 'busy_api.ps1') -Port 8086 -ServiceMode Offline
            break
        }
        'Reports' {
            Set-Location -LiteralPath $BackendRoot
            & (Join-Path $BackendRoot 'busy_api.ps1') -Port 8085 -ServiceMode Reports
            break
        }
        'Executive' {
            # Do not silently activate multi-minute Exposure calculations.
            $env:BUSYWEB_EXECUTIVE_ENABLE_EXPOSURE = '0'
            Set-Location -LiteralPath $BackendRoot
            & (Join-Path $BackendRoot 'workers\ExecutiveReportWorker.ps1') -BridgeRoot $BackendRoot
            break
        }
        'WhatsApp' {
            if (-not (Test-Path -LiteralPath $ChromePath -PathType Leaf)) {
                throw 'Google Chrome path is invalid. Edit ChromePath or reinstall Chrome.'
            }
            $env:PUPPETEER_EXECUTABLE_PATH = $ChromePath
            $env:PUPPETEER_SKIP_DOWNLOAD = 'true'
            $workerRoot = Join-Path $BackendRoot 'whatsapp-worker'
            Set-Location -LiteralPath $workerRoot
            $node = Get-Command 'node.exe' -ErrorAction Stop
            Write-Host '[BUSYWEB] WhatsApp: no HTTP port. Keep this window open.' -ForegroundColor Yellow
            & ($node.Source) (Join-Path $workerRoot 'worker.js')
            if ($LASTEXITCODE -ne 0) { throw "WhatsApp worker exited with code $LASTEXITCODE" }
            break
        }
        'Frontend' {
            Set-Location -LiteralPath $FrontendRoot
            $npm = Get-Command 'npm.cmd' -ErrorAction Stop
            & ($npm.Source) run dev
            if ($LASTEXITCODE -ne 0) { throw "Vite exited with code $LASTEXITCODE" }
            break
        }
    }
}
catch {
    Write-Host "[BUSYWEB] $Component stopped with error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'See above for the cause. No other component was stopped.' -ForegroundColor Yellow
    [void](Read-Host 'Press Enter to close this window')
    exit 1
}
