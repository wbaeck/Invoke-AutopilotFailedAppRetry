# Invoke-AutopilotFailedAppRetry

Retry failed Microsoft Intune Win32 app installations during Windows Autopilot
Out-of-Box Experience (OOBE) / Enrollment Status Page (ESP). The script reports
the latest known installation outcome for each app, then clears the matching
local app state and Global Re-evaluation Schedule (GRS) entries for the apps
selected for retry.

![Windows 11 SE OOBE Enrollment Status Page showing a red Device setup error and Apps error 0x80070659](./oobe-failed-installation.png)

Screenshot: [Microsoft Learn, Windows 11 SE Enrollment Status Page](https://learn.microsoft.com/en-us/education/windows/tutorial-deploy-apps-winse/considerations#enrollment-status-page).
Used with permission from Microsoft.

## What the script does

1. Backs up the IME `Win32Apps` registry tree to a `.reg` file when that key exists.
2. Reports each app's latest recognized IME installation outcome, sorted by install time (oldest first),
   with its app name and GUID. **Installed** is green, **failed** is red and
   **not yet installed** is gray in the console; the plain-text log uses
   `[INSTALLED]`, `[FAILED]` and `[PENDING]` labels.
   Installed apps show the installation time, read from IME's GRS (retry
   schedule) entries, which record the UTC time of an app's last install
   attempt. IME's hourly re-checks don't change it. Failed apps show the time
   of the latest failed attempt. All times are shown in the display time zone
   with their UTC offset:

   ```text
   2026-12-04 14:21:34.376 [INSTALLED] Installed 2025-12-02 13:19:23 +01:00 | Monitoring Agent [046f98d8-667e-4463-b776-d69d48a632d3]
   ```

   The first timestamp is when the script wrote the line; the second is the
   installation time. The display time zone is the device's time zone unless
   `-TimeZone` is specified. During OOBE, the device may still use the image's
   default zone, so pass the user's zone, for example
   `-TimeZone 'W. Europe Standard Time'`. If the logs contain no GRS entry for
   an app, the script falls back to IME's status reports: the first success
   after the latest failure, or the latest failure. It then adds
   `(IME status report)` to the line. IME writes those times in the device's
   local time without an offset, so they're only correct if the device's time
   zone hasn't changed since. Because IME logs rotate, that fallback can only
   be as old as the oldest retained log.

   Required apps that are assigned but not yet installed, for example while
   the ESP is still working through them, are listed in gray with a
   `[PENDING]` label. They show their assignment time, which is when IME
   first received the assignment, and are sorted in with the other apps:

   ```text
   2026-12-04 14:21:34.380 [PENDING] Assigned 2026-12-04 13:58:02 +01:00 (not yet installed) | Company Portal [5f1eaad0-585a-4b00-9ee0-891c81435d92]
   ```

   An app counts as not yet installed when IME has no install outcome for it
   and hasn't detected it. Apps that were already present, apps that are only
   available in Company Portal, and apps excluded by requirements or
   assignment filters aren't listed. Pending apps aren't selected for retry by
   default, because IME is still processing them.

   If IME's retained logs show an operation that has started but not completed,
   the report also shows it in cyan, with the app name and start time:

   ```text
   2026-12-04 14:21:34.380 [ACTIVE] Currently installing since 2026-12-04 14:20:02 +01:00 | Company Portal [5f1eaad0-585a-4b00-9ee0-891c81435d92]
   ```

   This is a snapshot from IME's download and execution handler events, not a
   real-time progress indicator. A new log event can arrive just after the
   script reads the files; log rotation can also remove the matching start or
   completion event. When there is no active operation in the retained logs,
   no current-activity line is shown.

   After that, the script prints the **detailed IME state** of each app, one
   line per app, sorted by its last update. It reads IME's own state from the
   registry (`ComplianceStateMessage` and `EnforcementStateMessage` under
   `Win32Apps\<user SID>\<AppId>_<revision>`), or, when that isn't available,
   from the last report IME sent to Intune and the execution steps in the logs
   (`Source IME report` / `Source IME log`):

   ```text
   2026-12-04 14:21:34.390 [INSTALLED] Installed | Monitoring Agent [046f98d8-667e-4463-b776-d69d48a632d3] | Enforcement 1000 Succeeded | Compliance Installed | Applicability Applicable | Desired Install | Context System | Updated 2026-12-04 13:59:55 +01:00 | Source IME report
   2026-12-04 14:21:34.391 [FAILED] Failed | KeePass [a1b2c3d4-1111-4222-8333-444455556666] | Enforcement 5000 Error | Exit code 1603: Fatal error during installation. | IME result Error, no return code mapping | Error 0x80070643: Fatal error during installation. | Compliance Not installed | Detection NotDetected | Applicability Applicable | Desired Install | Context System | Updated 2026-12-04 14:15:00 +01:00 | Source IME report
   2026-12-04 14:21:34.392 [RETRY] Retry | Company Portal [7c9e6679-7425-40de-944b-e07fc1f90ae7] | Exit code 1618 (Retry): Another installation is already in progress. Complete that installation before proceeding with this install. | Retry attempt 1 | Updated 2026-12-04 14:16:05 +01:00 | Source IME log
   ```

   | Label | Color | Meaning |
   | --- | --- | --- |
   | `[INSTALLED]` | Green | Enforcement 1xxx (succeeded), or detected/compliant without an enforcement |
   | `[RETRY]` | Magenta | The installer returned a code mapped to *Retry*, by default **1618** (another installation is in progress). IME retries by itself, by default 3 times, 5 minutes apart |
   | `[INPROGRESS]` | Cyan | Enforcement 2xxx (download or installation in progress) |
   | `[NOTAPPLICABLE]` | Gray | Enforcement 3xxx, or requirements/assignment filters not met |
   | `[FAILED]` | Red | Enforcement 5xxx (error), or IME evaluated the exit code as an error. When the retries are used up, the line says `retries exhausted` |
   | `[NOTATTEMPTED]` | Gray | Enforcement 6xxx (not attempted, for example waiting for a dependency or reboot) |
   | `[UNKNOWN]` | Yellow | No state that the script can classify |

   Each line shows only the fields IME recorded: enforcement state and code,
   installer exit code and its Windows meaning, whether the admin mapped the
   return code, the error code as HRESULT (`0x80070643` is exit code 1603 in
   HRESULT form) with its description, error details, retry attempt,
   compliance, detection, applicability, desired state, install context, last
   update time and source. Apps in the `[RETRY]` state are listed in a
   warning and not selected for reset, because IME is still retrying them.
   Reading the registry requires administrator rights; without them the
   script warns and uses the logs.
3. Selects failed apps by default: apps whose latest install outcome in the
   logs or whose detailed IME state is failed, except apps that IME has since
   installed, is retrying, or is installing. `-AppIds` selects apps explicitly.
   The retry summary includes each app's name and GUID. It asks for
   confirmation unless `-Force` or `-WhatIf` is used.
4. Stops IME, removes the matching app state and identified GRS entries, and
   starts IME again.
5. Starts the usual MDM sync scheduled task to refresh the app list, unless
   `-NoSync` is specified.
6. Reboots after the retry if `-Reboot` is specified.

This resets local retry state; it does not fix the underlying cause of an
installation failure. Investigate the app's requirements, detection rules,
dependencies, assignment, network access, and IME logs if the installation
fails again.

## Requirements

- Windows 10 or Windows 11
- Windows PowerShell 5.1 or later
- Local administrator rights
- The Intune Management Extension and relevant app state on the device

The script is intended for use during OOBE/ESP from the troubleshooting command
prompt (usually **Shift+F10**). Test it on a VM or non-production device first.
Its log parsing, registry layout, and GRS matching are best-effort heuristics
and may not match every Windows or IME version.

## Usage

### Run during OOBE or ESP

1. On the Windows setup or Enrollment Status Page screen, press **Shift+F10**
   to open Command Prompt. Start Windows PowerShell:

   ```cmd
   powershell.exe -NoProfile
   ```

2. Set the execution policy for this PowerShell session only, then install
   the script from the PowerShell Gallery:

   ```powershell
   Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process
   Install-Script -Name Invoke-AutopilotFailedAppRetry -Repository PSGallery -Scope AllUsers -NoPathUpdate
   ```

   This requires internet access and the script to be published in the
   Gallery. If it is unavailable, copy the `.ps1` file to the device and use
   [Run a local copy](#run-a-local-copy) instead.

3. After installation succeeds, preview the retry. Review the results before
   running the second command, which prompts for confirmation:

   ```powershell
   $scriptPath = "$env:ProgramFiles\WindowsPowerShell\Scripts\Invoke-AutopilotFailedAppRetry.ps1"
   & $scriptPath -WhatIf -TimeZone 'W. Europe Standard Time'
   ```

   ```powershell
   & $scriptPath -TimeZone 'W. Europe Standard Time'
   ```

   Replace the time zone with the user's. `Get-TimeZone -ListAvailable` lists
   the valid IDs.

### Run a local copy

Open an elevated PowerShell prompt in the folder containing the script. To
launch it from Command Prompt, for example:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Invoke-AutopilotFailedAppRetry.ps1 -WhatIf
```

`-WhatIf` reports app outcomes and previews the retry without stopping IME,
deleting app state, starting a sync, or rebooting. It still writes the run log
and, if the IME registry key exists, exports the registry backup. With `-Debug`
it also writes a transcript.

The report uses outcomes already recorded in the IME logs; it does not wait
for a new installation to finish. Names are resolved from local IME policy or
registry data when available. If an explicitly selected app has no recognized
result, the report says so without inventing an outcome or timestamp.

After reviewing the dry-run output, run without `-WhatIf` to be prompted before
the retry:

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1
```

Confirm the listed apps when prompted. Use `y`, `yes`, `j`, or `ja` to proceed.

## Examples

### Preview installed and failed apps

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -WhatIf
```

### Retry detected apps after confirmation

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1
```

### Retry without the confirmation prompt

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -Force
```

### Retry a specific app by its GUID

Replace the example GUID with the app ID you want to target:

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -AppIds '12345678-1234-1234-1234-123456789abc'
```

Multiple IDs can be provided as an array:

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -AppIds @(
    '12345678-1234-1234-1234-123456789abc',
    'abcdefab-cdef-abcd-efab-cdefabcdefab'
)
```

### Retry, write detailed diagnostics, and reboot

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -Debug -Reboot
```

The script prompts before proceeding. `-Reboot` schedules a reboot 15 seconds
after the retry finishes.

### Retry without triggering an MDM sync

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -NoSync
```

### Show times in the user's time zone

```powershell
.\Invoke-AutopilotFailedAppRetry.ps1 -WhatIf -TimeZone 'W. Europe Standard Time'
```

## Parameters

| Parameter | Description |
| --- | --- |
| `-AppIds <string[]>` | Limit the report and retry to these app GUIDs, regardless of their recorded outcome. |
| `-Force` | Skip the confirmation prompt. |
| `-NoSync` | Skip starting the MDM sync task. |
| `-Reboot` | Reboot the device 15 seconds after the retry. |
| `-TimeZone <string>` | Windows time zone ID for all displayed times, for example `W. Europe Standard Time`. Defaults to the device's time zone. |
| `-WhatIf` | Preview the planned actions without changing app state. The log is still written, and any available IME registry data is exported. |
| `-Verbose` | Show additional operational details. |
| `-Debug` | Enable debug output and write a full console transcript. |

`-Verbose` and `-Debug` are PowerShell common parameters.

## Output and recovery

Files are written to `%windir%\Temp`:

Log entries include a timestamp and severity; the script version is shown at
startup rather than repeated on every line.

- `IME-Retry-<timestamp>.log` — run log, including the chronological app outcome report
- `IME-Retry-Win32Apps-backup-<timestamp>.reg` — registry backup taken before changes, if the key exists
- `IME-Retry-transcript-<timestamp>.txt` — full console transcript when `-Debug` is used

If you need to restore the exported registry tree, review the `.reg` file and
restore it only with an administrator's guidance. A registry restore does not
resolve the original app-installation issue.

## Safety notes

- Review the detected app list before confirming. `-Force` bypasses that check.
- Keep the `.reg` backup available until the device has completed enrollment.
- Do not use this as a general-purpose registry cleanup tool; it targets IME
  app-state and GRS entries.
- A retry may fail again if the app assignment or installation problem remains.

## Contributors

- [Wolfgang Bäck](https://github.com/wbaeck) — author and maintainer
