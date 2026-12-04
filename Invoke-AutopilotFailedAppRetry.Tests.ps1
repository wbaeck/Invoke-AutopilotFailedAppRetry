$ErrorActionPreference = 'Stop'
$PSModuleAutoLoadingPreference = 'None'
Import-Module Microsoft.PowerShell.Management, Microsoft.PowerShell.Utility

$path = Join-Path $PSScriptRoot 'Invoke-AutopilotFailedAppRetry.ps1'
$tokens = $null
$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors) { throw ($parseErrors -join "`n") }

# Load only reporting functions. Never execute the retry script's main block.
$functions = $ast.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
        $node.Name -in 'Write-Log', 'Get-ImeAppStatuses', 'Get-RegistryAppNames', 'Write-ImeAppStatuses'
}, $false)
foreach ($function in $functions) {
    . ([scriptblock]::Create($function.Extent.Text))
}

$OutLog = Join-Path ([System.IO.Path]::GetTempPath()) "ime-retry-test-$([guid]::NewGuid()).log"
$ScriptVersion = 'test'
$DisplayTimeZone = [TimeZoneInfo]::FindSystemTimeZoneById('Tokyo Standard Time')
$DebugMode = $false
$GuidRx = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
$installed = '00000000-0000-4000-8000-000000000001'
$failed = '00000000-0000-4000-8000-000000000002'
$other = '00000000-0000-4000-8000-000000000003'
$records = @(
    '<![LOG[Get policies = [{{"Id":"{0}","Name":"Reference App"}},{{"Id":"{1}","Name":"Sample Editor"}}]]LOG]!><time="09:00:00.0000000" date="12-4-2026">' -f $installed, $failed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"EnforcementState":1000}}]LOG]!><time="09:02:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"EnforcementState":5000}}]LOG]!><time="09:01:00.0000001" date="12-4-2026">' -f $failed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"EnforcementState":5000}}]LOG]!><time="09:01:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"EnforcementState":1000}}]LOG]!><time="10:02:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"EnforcementState":2009}}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $failed
    '<![LOG[[Win32App][GRSManager] Found GRS value: 12/02/2026 10:00:00 at key 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}.]LOG]!><time="09:00:01.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App][GRSManager] Saved GRS value: 12/03/2026 07:58:30 to path: 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}]LOG]!><time="09:00:02.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App][GRSManager] Saved GRS value: 01/01/0001 00:00:00 to path: 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}]LOG]!><time="09:00:03.0000000" date="12-4-2026">' -f $failed
    '<![LOG[Management request failed for {0}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $other
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":1,"EnforcementState":1000}}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $other
)
try {
    $WhatIfPreference = $true
    $message = "Test dry-run message $([char]0x00E9)"
    Write-Log $message 'VERBOSE'
    if (-not [System.IO.File]::Exists($OutLog)) { throw 'Dry-run logging did not create the log file.' }
    if ((Get-Content -LiteralPath $OutLog -Raw) -notmatch "\[VERBOSE\].*$([regex]::Escape($message))") {
        throw 'Dry-run message was not written to the log file.'
    }
    $written = [datetime]::ParseExact(([System.IO.File]::ReadAllLines($OutLog)[0]).Substring(0, 23), 'yyyy-MM-dd HH:mm:ss.fff', $null)
    if ([math]::Abs(($written - [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $DisplayTimeZone)).TotalMinutes) -gt 1) {
        throw 'Log line timestamps must use the display time zone.'
    }

    $apps = @(Get-ImeAppStatuses -Lines $records)
    if ($apps.Count -ne 2 -or $apps[0].AppId -ne $installed -or $apps[1].AppId -ne $failed) {
        throw 'Expected two installation results ordered by install time, without unrelated GUIDs.'
    }

    $console = @(Write-ImeAppStatuses -Apps $apps 6>&1)
    if ($console.Count -ne 2 -or $console[0].MessageData.ForegroundColor -ne 'Green' -or
        $console[1].MessageData.ForegroundColor -ne 'Red') {
        throw 'Expected a green installation result followed by a red failure.'
    }
    # GRS values are UTC; status-report times are device-local. Both are shown in the display time zone.
    $grsShown = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]'2026-12-03T07:58:30', $DisplayTimeZone)
    $failedUtc = [datetime]::SpecifyKind([datetime]'2026-12-04T09:01:00', 'Local').ToUniversalTime()
    $failedShown = [TimeZoneInfo]::ConvertTimeFromUtc($failedUtc, $DisplayTimeZone)
    $entries = @([System.IO.File]::ReadAllLines($OutLog) -match '\[(FAILED|INSTALLED)\]')
    if ($entries.Count -ne 2 -or
        -not $entries[0].Contains("[INSTALLED] Installed $($grsShown.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 | Reference App") -or
        -not $entries[1].Contains("[FAILED] Failed $($failedShown.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 (IME status report) | Sample Editor")) {
        throw "Expected install times in the display time zone with its UTC offset. Got:`n$($entries -join "`n")"
    }
    if ($grsShown.ToString('HH:mm:ss') -ne '16:58:30') { throw 'Test setup: Tokyo conversion is wrong.' }

    $selection = @(Get-ImeAppStatuses -Lines $records -AppIds @($other, $failed))
    if ($selection.Count -ne 2 -or $selection[0].AppId -ne $failed -or
        $selection[1].AppId -ne $other -or $selection[1].Timestamp -or $selection[1].Status -ne 'UNKNOWN') {
        throw 'Expected a requested app without a known result to be reported last without an invented timestamp.'
    }

    $names = & {
        $ImeBase = Join-Path $PSScriptRoot 'dummy-registry'
        function Test-Path { param($LiteralPath) $LiteralPath -eq (Join-Path $ImeBase 'ProvisioningProgress') }
        function Get-ItemProperty {
            [CmdletBinding()]
            param($LiteralPath)
            [pscustomobject]@{
                ProvisioningProgress = '{{"Workloads":[{{"WorkloadId":"{0}","FriendlyName":"ESP App"}}]}}' -f $other
            }
        }
        Get-RegistryAppNames -AppIds @($other)
    }
    if ($names[$other] -ne 'ESP App') { throw 'Expected the ESP friendly name when the IME logs lack a name.' }

    $summary = $ast.Find({
        param($node)
        $node -is [System.Management.Automation.Language.CommandAst] -and
            $node.Extent.Text.StartsWith("Write-Log ('Apps selected for retry: '")
    }, $true)
    if (-not $summary) { throw 'Retry summary statement was not found.' }
    $targets = @(
        [pscustomobject]@{ Name = 'Sample Editor'; AppId = $failed }
        [pscustomobject]@{ Name = $null; AppId = $other }
    )
    $summaryOutput = @(& ([scriptblock]::Create($summary.Extent.Text)) 6>&1)
    $expectedSummary = "Apps selected for retry: Sample Editor [$failed]; (name not found) [$other]"
    if ($summaryOutput.Count -ne 1 -or
        -not $summaryOutput[0].MessageData.Message.EndsWith($expectedSummary) -or
        -not [System.IO.File]::ReadAllText($OutLog).Contains($expectedSummary)) {
        throw 'Retry summary must show app names and IDs in both console and log.'
    }
    if ([System.IO.File]::ReadAllText($OutLog) -match '\[vtest\]') {
        throw 'Routine log entries must not include a script version prefix.'
    }
}
finally {
    $WhatIfPreference = $false
    [System.IO.File]::Delete($OutLog)
}

Write-Host 'PASS: dry-run logging and chronological, named app results'
