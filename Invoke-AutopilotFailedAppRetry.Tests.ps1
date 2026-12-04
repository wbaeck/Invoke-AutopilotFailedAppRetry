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
        $node.Name -in 'Write-Log', 'Get-ImeAppStatuses', 'Get-RegistryAppNames', 'Write-ImeAppStatuses', 'Get-ImeAppActivities', 'Write-ImeAppActivities',
            'ConvertFrom-ImeLogTime', 'ConvertTo-ImeUtcTime', 'Format-DisplayTime', 'Get-ImeLogAppStates', 'Get-ImeRegistryAppStates',
            'Get-ImeCodeText', 'Get-ImeAppStateDetails', 'Write-ImeAppStateDetails'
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
$pending = '00000000-0000-4000-8000-000000000004'
$detected = '00000000-0000-4000-8000-000000000005'
$available = '00000000-0000-4000-8000-000000000006'
$policies = '[{{"Id":"{0}","Name":"Pending App","Intent":3,"AppApplicabilityStateDueToAssginmentFilters":0}},{{"Id":"{1}","Name":"Preinstalled App","Intent":3,"AppApplicabilityStateDueToAssginmentFilters":0}},{{"Id":"{2}","Name":"Optional App","Intent":1,"AppApplicabilityStateDueToAssginmentFilters":0}}]' -f $pending, $detected, $available
$records = @(
    '<![LOG[Get policies = {0}]LOG]!><time="08:30:00.0000000" date="12-4-2026">' -f $policies
    '<![LOG[Get policies = {0}]LOG]!><time="09:30:00.0000000" date="12-4-2026">' -f $policies
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"DetectionState":2,"EnforcementState":2000}}]LOG]!><time="08:40:00.0000000" date="12-4-2026">' -f $pending
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"DetectionState":1,"EnforcementState":null}}]LOG]!><time="08:41:00.0000000" date="12-4-2026">' -f $detected
    '<![LOG[Get policies = [{{"Id":"{0}","Name":"Reference App"}},{{"Id":"{1}","Name":"Sample Editor"}}]]LOG]!><time="09:00:00.0000000" date="12-4-2026">' -f $installed, $failed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"EnforcementState":1000}}]LOG]!><time="09:02:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"EnforcementState":5000}}]LOG]!><time="09:01:00.0000001" date="12-4-2026">' -f $failed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"EnforcementState":5000}}]LOG]!><time="09:01:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"EnforcementState":1000}}]LOG]!><time="10:02:00.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":2,"Intent":3,"EnforcementState":2009}}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $failed
    '<![LOG[[Win32App][GRSManager] Found GRS value: 12/02/2026 10:00:00 at key 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}.]LOG]!><time="09:00:01.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App][GRSManager] Saved GRS value: 12/03/2026 07:58:30 to path: 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}]LOG]!><time="09:00:02.0000000" date="12-4-2026">' -f $installed
    '<![LOG[[Win32App][GRSManager] Saved GRS value: 01/01/0001 00:00:00 to path: 00000000-0000-0000-0000-000000000000\GRS\aGFzaA==\{0}]LOG]!><time="09:00:03.0000000" date="12-4-2026">' -f $failed
    '<![LOG[Management request failed for {0}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $other
    '<![LOG[[Win32App] App reporting state. ReportingState: {{"ApplicationId":"{0}","DesiredState":1,"EnforcementState":1000}}]LOG]!><time="09:03:00.0000000" date="12-4-2026">' -f $other
    '<![LOG[[Win32App][DownloadActionHandler] Handler invoked for policy with id: {0} and version: 1]LOG]!><time="08:42:00.0000000" date="12-4-2026">' -f $pending
    '<![LOG[[Win32App][DownloadActionHandler] Handler completed with action status: Success.]LOG]!><time="08:43:00.0000000" date="12-4-2026">'
    '<![LOG[[Win32App][ExecutionActionHandler] Handler invoked with execution type: Install for policy with id: {0} and version: 1.]LOG]!><time="08:44:00.0000000" date="12-4-2026">' -f $pending
    '<![LOG[[Win32App][DownloadActionHandler] Handler invoked for policy with id: {0} and version: 1]LOG]!><time="08:45:00.0000000" date="12-4-2026">' -f $installed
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
    if ($apps.Count -ne 3 -or $apps[0].AppId -ne $installed -or $apps[1].AppId -ne $pending -or $apps[2].AppId -ne $failed) {
        throw "Expected installed, not-yet-installed and failed apps ordered by time, without detected, available or unrelated apps. Got: $($apps.AppId -join ', ')"
    }

    $console = @(Write-ImeAppStatuses -Apps $apps 6>&1)
    if ($console.Count -ne 3 -or $console[0].MessageData.ForegroundColor -ne 'Green' -or
        $console[1].MessageData.ForegroundColor -ne 'DarkGray' -or $console[2].MessageData.ForegroundColor -ne 'Red') {
        throw 'Expected a green installation, a gray not-yet-installed app and a red failure.'
    }
    # GRS values are UTC; status-report times are device-local. Both are shown in the display time zone.
    $grsShown = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]'2026-12-03T07:58:30', $DisplayTimeZone)
    $failedUtc = [datetime]::SpecifyKind([datetime]'2026-12-04T09:01:00', 'Local').ToUniversalTime()
    $failedShown = [TimeZoneInfo]::ConvertTimeFromUtc($failedUtc, $DisplayTimeZone)
    $assignedUtc = [datetime]::SpecifyKind([datetime]'2026-12-04T08:30:00', 'Local').ToUniversalTime()
    $assignedShown = [TimeZoneInfo]::ConvertTimeFromUtc($assignedUtc, $DisplayTimeZone)
    $entries = @([System.IO.File]::ReadAllLines($OutLog) -match '\[(FAILED|INSTALLED|PENDING)\]')
    if ($entries.Count -ne 3 -or
        -not $entries[0].Contains("[INSTALLED] Installed $($grsShown.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 | Reference App") -or
        -not $entries[1].Contains("[PENDING] Assigned $($assignedShown.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 (not yet installed) | Pending App") -or
        -not $entries[2].Contains("[FAILED] Failed $($failedShown.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 (IME status report) | Sample Editor")) {
        throw "Expected install times in the display time zone with its UTC offset. Got:`n$($entries -join "`n")"
    }
    if ($grsShown.ToString('HH:mm:ss') -ne '16:58:30') { throw 'Test setup: Tokyo conversion is wrong.' }

    $activities = @(Get-ImeAppActivities -Lines $records -Apps $apps)
    if ($activities.Count -ne 2 -or $activities[0].AppId -ne $pending -or $activities[0].Action -ne 'Installing' -or
        $activities[1].AppId -ne $installed -or $activities[1].Action -ne 'Downloading') {
        throw 'Expected current install and download activities, excluding the completed download.'
    }
    $activityOutput = @(Write-ImeAppActivities -Activities $activities 6>&1)
    $installSince = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind([datetime]'2026-12-04T08:44:00', 'Local').ToUniversalTime(), $DisplayTimeZone)
    $downloadSince = [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::SpecifyKind([datetime]'2026-12-04T08:45:00', 'Local').ToUniversalTime(), $DisplayTimeZone)
    if ($activityOutput.Count -ne 2 -or $activityOutput[0].MessageData.ForegroundColor -ne 'Cyan' -or
        -not $activityOutput[0].MessageData.Message.Contains("Currently installing since $($installSince.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 | Pending App") -or
        -not $activityOutput[1].MessageData.Message.Contains("Currently downloading since $($downloadSince.ToString('yyyy-MM-dd HH:mm:ss')) +09:00 | Reference App")) {
        throw "Expected named current activity lines in the display time zone. Got:`n$($activityOutput.MessageData -join "`n")"
    }
    $completedActivity = @(
        '<![LOG[[Win32App][ExecutionActionHandler] Handler invoked with execution type: Install for policy with id: {0} and version: 1.]LOG]!><time="08:50:00.0000000" date="12-4-2026">' -f $failed
        '<![LOG[[Win32App][ExecutionActionHandler] Handler completed with action status: Success.]LOG]!><time="08:51:00.0000000" date="12-4-2026">'
    )
    if (@(Get-ImeAppActivities -Lines $completedActivity -Apps @([pscustomobject]@{ AppId = $failed; Name = 'Sample Editor' })).Count) {
        throw 'A completed installation must not be reported as currently active.'
    }

    $retrying = '00000000-0000-4000-8000-000000000007'
    $exhausted = '00000000-0000-4000-8000-000000000008'
    $registryOnly = '00000000-0000-4000-8000-000000000009'
    $stateLines = @(
        '<![LOG[Get policies = [{{"Id":"{0}","Name":"Busy Installer"}},{{"Id":"{1}","Name":"Exhausted App"}},{{"Id":"{2}","Name":"Sample Editor"}}]]LOG]!><time="08:00:00.0000000" date="12-4-2026">' -f $retrying, $exhausted, $failed
        '<![LOG[[Win32App][ExecutionActionHandler] Handler invoked with execution type: Install for policy with id: {0} and version: 1.]LOG]!><time="08:10:00.0000000" date="12-4-2026">' -f $exhausted
        '<![LOG[[Win32App] ===Step=== Execute retry 3]LOG]!><time="08:10:01.0000000" date="12-4-2026">'
        '<![LOG[[Win32App] lpExitCode 1618]LOG]!><time="08:10:05.0000000" date="12-4-2026">'
        '<![LOG[[Win32App] Admin set mapping for lpExitCode: 1618 of app: {0}]LOG]!><time="08:10:05.1000000" date="12-4-2026">' -f $exhausted
        '<![LOG[[Win32App] Setting enforcementState as: Error with lpExitCode: 1618]LOG]!><time="08:10:05.2000000" date="12-4-2026">'
        '<![LOG[[Win32App][ExecutionActionHandler] Handler completed with action status: Failed.]LOG]!><time="08:10:06.0000000" date="12-4-2026">'
        '<![LOG[[Win32App] Sending results to service. session RequestPayload: [{{"AppId":"{0}","ComplianceStateMessage":{{"Applicability":0,"ComplianceState":2,"DesiredState":2,"InstallContext":2}},"EnforcementStateMessage":{{"EnforcementState":5000,"ErrorCode":-2147023278}},"ResultCreatedTimeUTC":"\/Date(1796371806000)\/","ApplicationName":null}},{{"AppId":"{1}","ComplianceStateMessage":{{"Applicability":0,"ComplianceState":2,"DesiredState":2,"InstallContext":2}},"EnforcementStateMessage":{{"EnforcementState":5000,"ErrorCode":-2147023293}},"ResultCreatedTimeUTC":"\/Date(1796371000000)\/"}}]]LOG]!><time="08:10:07.0000000" date="12-4-2026">' -f $exhausted, $failed
        '<![LOG[[Win32App][ExecutionActionHandler] Handler invoked with execution type: Install for policy with id: {0} and version: 1.]LOG]!><time="08:20:00.0000000" date="12-4-2026">' -f $retrying
        '<![LOG[[Win32App] ===Step=== Execute retry 0]LOG]!><time="08:20:01.0000000" date="12-4-2026">'
        '<![LOG[[Win32App] lpExitCode 1618]LOG]!><time="08:20:05.0000000" date="12-4-2026">'
        '<![LOG[[Win32App] Set EnforcementStateMessage.ErrorCode -2147023278]LOG]!><time="08:20:05.1000000" date="12-4-2026">'
        '<![LOG[[Win32App] Admin set mapping for lpExitCode: 1618 of app: {0}]LOG]!><time="08:20:05.2000000" date="12-4-2026">' -f $retrying
        '<![LOG[[Win32App] ===Step=== Execute retry 1]LOG]!><time="08:25:05.0000000" date="12-4-2026">'
    )
    $registryRoot = "HKCU:\Software\IME-Retry-Test-$([guid]::NewGuid())"
    $savedWhatIf = $WhatIfPreference
    $WhatIfPreference = $false
    try {
        $appKey = New-Item -Path "$registryRoot\Win32Apps\S-1-5-21-1-2-3-1001\$($registryOnly)_2" -Force
        New-Item -Path "$registryRoot\Win32Apps\S-1-5-21-1-2-3-1001\$($registryOnly)_1" -Force |
            New-ItemProperty -Name EnforcementStateMessage -Value '{"EnforcementState":1000,"ErrorCode":0}' | Out-Null
        New-ItemProperty -LiteralPath $appKey.PSPath -Name ComplianceStateMessage -Value '{"Applicability":0,"ComplianceState":2,"DesiredState":2,"InstallContext":1}' | Out-Null
        New-ItemProperty -LiteralPath $appKey.PSPath -Name EnforcementStateMessage -Value '{"EnforcementState":2000,"ErrorCode":null}' | Out-Null
        New-Item -Path "$registryRoot\Win32Apps\Reporting\S-1-5-21-1-2-3-1001\$($failed)_1" -Force |
            New-ItemProperty -Name EnforcementStateMessage -Value '{"EnforcementState":1000}' | Out-Null
        $registryStates = Get-ImeRegistryAppStates -Path "$registryRoot\Win32Apps"
    }
    finally {
        Remove-Item -LiteralPath $registryRoot -Recurse -Force -ErrorAction SilentlyContinue
        $WhatIfPreference = $savedWhatIf
    }
    if ($registryStates.Count -ne 1 -or $registryStates[$registryOnly].Revision -ne 2 -or
        $registryStates[$registryOnly].Enforcement.EnforcementState -ne 2000) {
        throw 'Expected the latest app revision from the registry, ignoring Reporting keys.'
    }

    $details = @(Get-ImeAppStateDetails -LogStates (Get-ImeLogAppStates -Lines $stateLines) -RegistryStates $registryStates -Names @{ $registryOnly = 'Registry App' })
    $byId = @{}
    foreach ($detail in $details) { $byId[$detail.AppId] = $detail }
    if ($byId[$retrying].Status -ne 'RETRY' -or $byId[$retrying].RetryAttempt -ne 1 -or $byId[$retrying].Name -ne 'Busy Installer' -or
        $byId[$exhausted].Status -ne 'FAILED' -or $byId[$exhausted].ExitCode -ne 1618 -or
        $byId[$failed].Status -ne 'FAILED' -or $byId[$failed].Source -ne 'IME report' -or
        $byId[$registryOnly].Status -ne 'INPROGRESS' -or $byId[$registryOnly].Source -ne 'Registry' -or $byId[$registryOnly].InstallContext -ne 'User') {
        throw "Expected retry, exhausted retry, reported failure and registry in-progress states. Got: $(($details | ForEach-Object { "$($_.Name)=$($_.Status)/$($_.Source)" }) -join ', ')"
    }
    $detailOutput = @(Write-ImeAppStateDetails -Details $details 6>&1)
    $retryLine = $detailOutput | Where-Object { $_.MessageData.Message -match 'Busy Installer' }
    $exhaustedLine = $detailOutput | Where-Object { $_.MessageData.Message -match 'Exhausted App' }
    $failedLine = $detailOutput | Where-Object { $_.MessageData.Message -match 'Sample Editor' }
    if ($retryLine.MessageData.ForegroundColor -ne 'Magenta' -or
        -not $retryLine.MessageData.Message.Contains('[RETRY] Retry | Busy Installer') -or
        -not $retryLine.MessageData.Message.Contains('| Exit code 1618 (Retry): ') -or
        -not $retryLine.MessageData.Message.Contains('| Retry attempt 1 |') -or
        -not $exhaustedLine.MessageData.Message.Contains('| IME result Error, retries exhausted |') -or
        -not $failedLine.MessageData.Message.Contains('| Enforcement 5000 Error | Error 0x80070643') -or
        -not ($detailOutput | Where-Object { $_.MessageData.Message -match '\[INPROGRESS\] In progress \| Registry App' -and $_.MessageData.ForegroundColor -eq 'Cyan' })) {
        throw "Unexpected app state detail lines:`n$($detailOutput.MessageData -join "`n")"
    }

    $selectionStatement = @($ast.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$targets' -and
            $node.Right.Extent.Text -match 'detailById'
    }, $true))[-1]
    $targetSelection = & {
        $AppIds = @()
        $apps = @(
            [pscustomobject]@{ AppId = $failed; Name = 'Sample Editor'; Status = 'FAILED' }
            [pscustomobject]@{ AppId = $retrying; Name = 'Busy Installer'; Status = 'FAILED' }
            [pscustomobject]@{ AppId = $installed; Name = 'Reference App'; Status = 'FAILED' }
        )
        $details = @($details) + [pscustomobject]@{ AppId = $installed; Status = 'INSTALLED' }
        $detailById = @{}
        foreach ($detail in $details) { $detailById[$detail.AppId] = $detail }
        $stateNames = @{ $exhausted = 'Exhausted App' }
        . ([scriptblock]::Create($selectionStatement.Extent.Text))
        $targets
    }
    if (@($targetSelection).Count -ne 2 -or $targetSelection[0].AppId -ne $failed -or
        $targetSelection[1].AppId -ne $exhausted -or $targetSelection[1].Name -ne 'Exhausted App') {
        throw "Expected failed apps from logs and IME state, excluding retrying and installed apps. Got: $($targetSelection.AppId -join ', ')"
    }

    $selection = @(Get-ImeAppStatuses -Lines $records -AppIds @($other, $failed))
    if ($selection.Count -ne 2 -or $selection[0].AppId -ne $failed -or
        $selection[1].AppId -ne $other -or $selection[1].Timestamp -or $selection[1].Status -ne 'UNKNOWN') {
        throw 'Expected a requested app without a known result to be reported last without an invented timestamp.'
    }
    $requestedPending = @(Get-ImeAppStatuses -Lines $records -AppIds @($pending))
    if ($requestedPending.Count -ne 1 -or $requestedPending[0].Status -ne 'PENDING' -or $requestedPending[0].Timestamp -ne $assignedUtc) {
        throw 'Expected a requested app that is assigned but not yet installed to keep its assignment time.'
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

Write-Host 'PASS: dry-run logging, app outcomes, pending apps, active download/install, detailed IME state, retry and target selection'
