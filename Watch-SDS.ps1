<#
  Watch-SDS.ps1
  One intake check, then exit. Looks at the request inboxes, the Forms workbook and the email
  outbox, runs sds-bot.ps1 if there is anything to do, and leaves. Nothing stays resident.

    * a request file (.json / .csv / .txt) waiting in the Box inbox or the extra inbox
    * the Forms responses workbook has been written since the last run
    * an outbox file the email flow never picked up, see the safety net below

  Task Scheduler ("SDS Bot (intake)") calls this once a minute through Run-Hidden.vbs, so no
  console window appears and a check with nothing to do costs about 0.4 s.

  Why not have the form trigger the bot directly? Power Automate already runs the instant the
  form is submitted, but it cannot reach this PC: that would need an inbound port or a paid
  relay, which is exactly the thing that stops a lab from installing this. The file flow 1
  writes *is* the trigger, and the only way to notice a file without a public endpoint is to
  look for it. A minute is far below the ~6 minutes flow 2 takes to send the email anyway.

  Manual test:
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Watch-SDS.ps1 -Force
#>
[CmdletBinding()]
param(
    [string]$Root = '',
    [switch]$Force,
    [int]$SweepMinutes = 20,
    [int]$MaxResend = 2,
    [string]$Outbox = '',
    [switch]$SweepOnly
)

$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
. (Join-Path $here 'SdsConfig.ps1')
$bot = Join-Path $here 'sds-bot.ps1'
$configFile = Join-Path $here 'sds-bot.config.json'
$stateDir = Join-Path $env:LOCALAPPDATA 'SDS-Bot'   # local only: don't churn OneDrive every few minutes
$stateFile = Join-Path $stateDir 'watch.json'
$watchLog = Join-Path $stateDir 'watch.log'

function Write-WatchLog([string]$text) {
    try {
        New-Item -ItemType Directory -Force -Path $stateDir | Out-Null
        Add-Content -LiteralPath $watchLog -Value ("{0}  {1}" -f (Get-Date).ToString('s'), $text) -Encoding UTF8
    } catch {}
}

# keep the log small: it only grows when a run or a sweep does something, so this is just a
# safety valve for a machine that runs for months
function Repair-WatchLog {
    try {
        if ((Get-Item -LiteralPath $watchLog -ErrorAction SilentlyContinue).Length -gt 1MB) {
            Move-Item -LiteralPath $watchLog -Destination (Join-Path $stateDir 'watch.1.log') -Force
        }
    } catch {}
}

# ---------------------------------------------------------------- what are we watching
$ResponsesXlsx = ''
$ExtraInbox = ''
if (Test-Path -LiteralPath $configFile) {
    try {
        $cfg = Get-Content -LiteralPath $configFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($cfg.ResponsesXlsx) { $ResponsesXlsx = [string]$cfg.ResponsesXlsx }
        if ($cfg.ExtraInbox) { $ExtraInbox = [string]$cfg.ExtraInbox }
    } catch { Write-WatchLog "config unreadable: $($_.Exception.Message)" }
}

$Root = Resolve-SdsLibrary -Root $Root -Config $cfg

$inboxDirs = @((Join-Path $Root 'SDS Creator Info\Requests\inbox'))
if (-not $ExtraInbox -and $ResponsesXlsx) {
    $guess = Join-Path (Split-Path $ResponsesXlsx -Parent) 'SDS Requests\inbox'
    if (Test-Path -LiteralPath $guess) { $ExtraInbox = $guess }
}
if ($ExtraInbox -and ($inboxDirs -notcontains $ExtraInbox)) { $inboxDirs += $ExtraInbox }

# ---------------------------------------------------------------- outbox safety net
$OutboxPath = ''
if ($cfg -and $cfg.Email -and $cfg.Email.Outbox) { $OutboxPath = [string]$cfg.Email.Outbox }
if (-not $OutboxPath -and $ExtraInbox) {
    $OutboxPath = Join-Path (Split-Path $ExtraInbox -Parent) 'outbox'
}
if ($Outbox) { $OutboxPath = $Outbox }   # override, used by the self-test below

# The Power Automate trigger polls on a multi-minute cycle, and a file whose run fails (for
# example a *Delete file* step without a valid Id) is never cleared, so it is retried and the
# requester gets the same email again on the following poll. It also fires on creation only, so
# a file that was already waiting when the flow was turned on never sends at all.
# Anything still in the outbox after $SweepMinutes is copied to a name the flow has never
# seen ("<label> [resend N]__<address>.pdf"), which does trigger, and the old copy is removed.
# The attempt number lives in the file name, so restarts and reboots do not lose track of it.
function Invoke-OutboxSweep {
    if (-not $OutboxPath -or -not (Test-Path -LiteralPath $OutboxPath)) { return }
    $cutoff = (Get-Date).AddMinutes(-$SweepMinutes)
    $items = @(Get-ChildItem -LiteralPath $OutboxPath -File -Filter '*.pdf' -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '__(?<addr>[^@]+@[^@]+\.pdf)$' })
    foreach ($it in $items) {
        if ($it.CreationTime -gt $cutoff) { continue }
        $i = $it.Name.IndexOf('__')
        if ($i -lt 1) { continue }
        $label = $it.Name.Substring(0, $i)
        $addr = $it.Name.Substring($i + 2)
        $n = 0
        if ($label -match '^(?<base>.+) \[resend (?<n>\d+)\]$') {
            $label = $Matches['base']
            $n = [int]$Matches['n']
        }
        if ($n -ge $MaxResend) {
            # Park it under outbox\stuck instead of logging the same line every minute forever.
            # It is out of the trigger folder, so a repaired flow can no longer pick it up by
            # itself; drag it back into the outbox to retry by hand.
            $stuckDir = Join-Path $OutboxPath 'stuck'
            try {
                New-Item -ItemType Directory -Force -Path $stuckDir | Out-Null
                Move-Item -LiteralPath $it.FullName -Destination (Join-Path $stuckDir $it.Name) -Force
                Write-WatchLog ("outbox: giving up on '{0}' after {1} resend(s) - moved to outbox\stuck, check the flow" -f $it.Name, $n)
            } catch {
                Write-WatchLog ("outbox: giving up on '{0}' after {1} resend(s) - could not move it: {2}" -f $it.Name, $n, $_.Exception.Message)
            }
            continue
        }
        $n++
        $newName = ('{0} [resend {1}]__{2}' -f $label, $n, $addr)
        $newPath = Join-Path $OutboxPath $newName
        try {
            Copy-Item -LiteralPath $it.FullName -Destination $newPath -Force
            Remove-Item -LiteralPath $it.FullName -Force
            Write-WatchLog ("outbox: '{0}' was still unsent after {1} min - re-staged as '{2}'" -f $it.Name, $SweepMinutes, $newName)
        } catch {
            Write-WatchLog ("outbox: could not re-stage '{0}': {1}" -f $it.Name, $_.Exception.Message)
        }
    }
}

# ---------------------------------------------------------------- one check
# Returns the exit code of the bot (0 when there was nothing to do).
function Invoke-WatchCycle {
    param([switch]$ForceNow)

    $waiting = @()
    $now = Get-Date
    foreach ($d in $inboxDirs) {
        if (-not (Test-Path -LiteralPath $d)) { continue }
        # Do not launch the bot for a file that is still being written, or for one it will
        # only skip as empty - except a stale empty file, which the bot parks after ten
        # minutes and which therefore needs one run to clear it.
        $waiting += @(Get-ChildItem -LiteralPath $d -File -ErrorAction SilentlyContinue | Where-Object {
                if ($_.Extension -notin '.json', '.csv', '.txt') { return $false }
                $age = ($now - $_.LastWriteTime).TotalSeconds
                ($age -ge 3) -and ($_.Length -gt 0 -or $age -ge 600)
            })
    }

    $wbTime = $null
    if ($ResponsesXlsx -and (Test-Path -LiteralPath $ResponsesXlsx)) {
        $wbTime = (Get-Item -LiteralPath $ResponsesXlsx).LastWriteTime
    }
    $lastWb = $null
    if (Test-Path -LiteralPath $stateFile) {
        try {
            $st = Get-Content -LiteralPath $stateFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($st.WorkbookModified) { $lastWb = [datetime]$st.WorkbookModified }
        } catch {}
    }
    $wbChanged = [bool]($wbTime -and (-not $lastWb -or $wbTime -gt $lastWb))

    if (-not $ForceNow -and $waiting.Count -eq 0 -and -not $wbChanged) { return 0 }

    # ------------------------------------------------------------ run
    $reason = @()
    if ($waiting.Count) { $reason += "$($waiting.Count) inbox file(s)" }
    if ($wbChanged) { $reason += "workbook updated $($wbTime.ToString('s'))" }
    if ($ForceNow) { $reason += 'forced' }
    Write-WatchLog ("run: " + ($reason -join '; '))

    $botOut = Join-Path $stateDir 'bot.out'
    $botErr = Join-Path $stateDir 'bot.err'
    $argList = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -Root "{1}"' -f $bot, $Root
    $code = 1
    $busy = $false
    try {
        $p = Start-Process -FilePath 'powershell.exe' -ArgumentList $argList -WindowStyle Hidden `
            -Wait -PassThru -RedirectStandardOutput $botOut -RedirectStandardError $botErr
        $code = $p.ExitCode
        $lines = @()
        if (Test-Path -LiteralPath $botOut) { $lines += @(Get-Content -LiteralPath $botOut) }
        if (Test-Path -LiteralPath $botErr) { $lines += @(Get-Content -LiteralPath $botErr | Where-Object { $_ }) }
        foreach ($line in $lines) {
            Write-WatchLog ("  " + [string]$line)
            if ([string]$line -like 'Another SDS bot run*') { $busy = $true }
        }
    } catch {
        Write-WatchLog ("bot launch failed: " + $_.Exception.Message)
        return 1
    }

    if ($busy) {
        # Another run (the 09:30 sweep, a manual run) holds the bot. Leave the workbook
        # timestamp alone - the next check, a minute from now, picks the work up again.
        Write-WatchLog 'bot held by another run - will retry on the next check'
        return 0
    }
    if ($code -ne 0) {
        # leave the workbook timestamp untouched: a failed run must not swallow a form response
        Write-WatchLog ("bot exited $code - workbook timestamp kept for the next run")
        return $code
    }

    # remember the workbook timestamp we saw *before* the run, so a sync landing mid-run is not lost
    try {
        [pscustomobject][ordered]@{
            WorkbookModified = $(if ($wbTime) { $wbTime.ToString('s') } else { '' })
            LastRun          = (Get-Date).ToString('s')
            LastExitCode     = $code
        } | ConvertTo-Json | Set-Content -LiteralPath $stateFile -Encoding UTF8
    } catch {}

    return $code
}

# ---------------------------------------------------------------- outbox self-test
# powershell -File .\Watch-SDS.ps1 -SweepOnly -Outbox C:\Temp\fakeoutbox -SweepMinutes 0
if ($SweepOnly) {
    if (-not $OutboxPath) { Write-WatchLog 'sweep: no outbox path configured'; exit 2 }
    Invoke-OutboxSweep
    exit 0
}

# ---------------------------------------------------------------- one run
# This is all the scheduled task does: sweep the outbox, check the inboxes, run the bot if
# there is work, exit. No host, no mutex, no stop file, no watchdog - if this run is missed,
# the next one is a minute away.
Repair-WatchLog
try { Invoke-OutboxSweep } catch { Write-WatchLog ("outbox sweep error: " + $_.Exception.Message) }
exit (Invoke-WatchCycle -ForceNow:$Force)
