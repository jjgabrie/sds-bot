<#
  Install-SDS-Task.ps1
  Registers the Scheduled Tasks that make the bot run on its own, in the current user's
  session (Box Drive must be running to sync the new files):

    SDS Bot             monthly full sweep, plus a daily retry of everything that previously
                        failed
    SDS Bot (intake)    checks for new requests once a minute

  The intake task is a short-lived check, not a resident watcher: Task Scheduler starts
  Watch-SDS.ps1 through Run-Hidden.vbs (so no console window appears), it looks at the inbox,
  runs the bot if there is something to do, and exits. A check with nothing to do costs about
  0.4 s. There is no host process to crash, restart, or notice dying.

  Run once:
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1

  Point it at the Microsoft Forms responses workbook and/or a Power Automate inbox:
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1 `
        -LibraryPath "C:\Users\you\Box\Shared Lab Folder\Safety Data Sheets" `
        -ResponsesXlsx "C:\Users\you\OneDrive\SDS Requests.xlsx" `
        -ExtraInbox "C:\Users\you\OneDrive\SDS Requests\inbox"

  The library folder is the Box folder that holds A-C, D-I, J-P and Q-Z. If -LibraryPath is
  omitted, the existing setting is kept, or the one folder under %USERPROFILE%\Box that looks like
  a library is used. That path is saved as LibraryRoot, so the scripts no longer carry anyone's
  home folder in them.

  Paths and the email setting are saved to sds-bot.config.json next to the script, so manual
  runs pick them up too.
#>
param(
    [string]$TaskName = 'SDS Bot',
    [string]$IntakeTaskName = 'SDS Bot (intake)',
    [string]$LibraryPath = '',
    [string]$Time = '09:00',
    [string]$RetryTime = '09:30',
    [int]$DayOfMonth = 1,
    [int]$CheckMinutes = 1,
    [string]$ResponsesXlsx = '',
    [string]$ExtraInbox = '',
    [string]$EmailMode = '',
    [string]$EmailOutbox = ''
)

$bot = Join-Path $PSScriptRoot 'sds-bot.ps1'
$watcher = Join-Path $PSScriptRoot 'Watch-SDS.ps1'
$launcher = Join-Path $PSScriptRoot 'Run-Hidden.vbs'
foreach ($f in @($bot, $watcher, $launcher)) {
    if (-not (Test-Path -LiteralPath $f)) { throw "$(Split-Path $f -Leaf) not found next to this script." }
}
. (Join-Path $PSScriptRoot 'SdsConfig.ps1')

# ---------------------------------------------------------------- persist settings
$config = Join-Path $PSScriptRoot 'sds-bot.config.json'
$cfg = [ordered]@{}
if (Test-Path -LiteralPath $config) {
    try {
        $old = Get-Content -LiteralPath $config -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($p in $old.PSObject.Properties) { $cfg[$p.Name] = $p.Value }
    } catch { Write-Warning "Could not read $config; rewriting it." }
}
if ($ResponsesXlsx) {
    if (-not (Test-Path -LiteralPath $ResponsesXlsx)) { throw "Forms workbook not found: $ResponsesXlsx" }
    $cfg['ResponsesXlsx'] = (Resolve-Path -LiteralPath $ResponsesXlsx).Path
}
if ($ExtraInbox) {
    New-Item -ItemType Directory -Force -Path $ExtraInbox | Out-Null
    $cfg['ExtraInbox'] = (Resolve-Path -LiteralPath $ExtraInbox).Path
}

# The library folder. Explicit -LibraryPath wins; otherwise keep what is configured; otherwise
# use the single Box library we can find. The tasks run without -Root, so this has to end up in
# the config or nothing will work.
if ($LibraryPath) {
    if (-not (Test-SdsLibrary $LibraryPath)) {
        throw "Not an SDS library folder (needs A-C, D-I, J-P and Q-Z): $LibraryPath"
    }
    $cfg['LibraryRoot'] = (Resolve-Path -LiteralPath $LibraryPath).Path
} elseif ($cfg['LibraryRoot'] -and (Test-SdsLibrary ([string]$cfg['LibraryRoot']))) {
    # already configured and still valid
} else {
    $found = Find-SdsLibrary
    if (-not $found) {
        throw ("Could not find the SDS library. Pass -LibraryPath '<folder with A-C, D-I, J-P, Q-Z>'. " +
            "Nothing is registered until this is known, because the scheduled tasks do not pass -Root.")
    }
    $cfg['LibraryRoot'] = $found
}
# normalise the Email block to a hashtable. From JSON it arrives as a PSCustomObject; on a
# fresh install it is missing entirely. Never enumerate it with .PSObject.Properties when it
# is a hashtable - that yields IsReadOnly/Keys/Values/Count, which used to be written to the
# config file as if they were settings.
$emailCfg = @{ Mode = 'outbox'; Outbox = '' }
$oldMail = $cfg['Email']
if ($oldMail -is [System.Collections.IDictionary]) {
    foreach ($k in @($oldMail.Keys)) { $emailCfg[[string]$k] = [string]$oldMail[$k] }
} elseif ($oldMail) {
    foreach ($p in @($oldMail.PSObject.Properties)) { $emailCfg[[string]$p.Name] = [string]$p.Value }
}
if ($EmailMode) { $emailCfg['Mode'] = $EmailMode }
if ($EmailOutbox) { $emailCfg['Outbox'] = $EmailOutbox }
if (-not $emailCfg['Mode']) { $emailCfg['Mode'] = 'outbox' }
if (-not $emailCfg['Outbox'] -and $cfg['ExtraInbox']) {
    $emailCfg['Outbox'] = Join-Path (Split-Path $cfg['ExtraInbox'] -Parent) 'outbox'
}
if ($emailCfg['Mode'] -ne 'off' -and $emailCfg['Outbox']) {
    New-Item -ItemType Directory -Force -Path $emailCfg['Outbox'] | Out-Null
}
$cfg['Email'] = $emailCfg
[pscustomobject]$cfg | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $config -Encoding UTF8
Write-Host "Saved settings to $config"
Write-Host ("  LibraryRoot   = {0}" -f $cfg['LibraryRoot'])
Write-Host ("  ResponsesXlsx = {0}" -f $cfg['ResponsesXlsx'])
Write-Host ("  ExtraInbox    = {0}" -f $cfg['ExtraInbox'])
Write-Host ("  Email.Mode    = {0}" -f $cfg['Email']['Mode'])
Write-Host ("  Email.Outbox  = {0}" -f $cfg['Email']['Outbox'])

# ---------------------------------------------------------------- helpers
$svc = New-Object -ComObject Schedule.Service
$svc.Connect()
$folder = $svc.GetFolder('\')

function New-BaseTask([string]$description) {
    $def = $svc.NewTask(0)
    $def.RegistrationInfo.Description = $description
    $def.RegistrationInfo.Author = "$env:USERDOMAIN\$env:USERNAME"
    # Run in this user's interactive session (Box Drive must be running), no elevation
    $def.Principal.UserId = "$env:USERDOMAIN\$env:USERNAME"
    $def.Principal.LogonType = 3         # TASK_LOGON_INTERACTIVE_TOKEN
    $def.Principal.RunLevel = 0          # least privilege
    $def.Settings.Enabled = $true
    $def.Settings.StartWhenAvailable = $true
    # 2 = IGNORE_NEW. Not 3 (STOP_EXISTING): with a check every minute, stopping the running
    # instance would kill a batch download halfway through as soon as the next minute ticked.
    $def.Settings.MultipleInstances = 2
    $def.Settings.DisallowStartIfOnBatteries = $false
    $def.Settings.StopIfGoingOnBatteries = $false
    return $def
}

# Windows Script Host disabled by policy? Then fall back to powershell.exe directly
# (a console window may flash briefly at logon).
$wshOff = $false
try {
    $wshPolicy = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows Script Host\Settings' -ErrorAction SilentlyContinue
    if ($wshPolicy -and "$($wshPolicy.Enabled)" -eq '0') { $wshOff = $true }
} catch {}
$useLauncher = -not $wshOff

# ---------------------------------------------------------------- monthly full sweep
$clock = [datetime]::ParseExact($Time, 'HH:mm', $null)
$start = Get-Date -Year (Get-Date).Year -Month (Get-Date).Month -Day 1 -Hour $clock.Hour -Minute $clock.Minute -Second 0
$start = $start.AddDays($DayOfMonth - 1)
if ($start -le (Get-Date)) { $start = $start.AddMonths(1) }

$def = New-BaseTask 'SDS intake sweep: files new SDS PDFs into Box and retries failed requests (daily and monthly).'
$def.Settings.ExecutionTimeLimit = 'PT4H'
$trigger = $def.Triggers.Create(4)   # TASK_TRIGGER_MONTHLY
$trigger.StartBoundary = $start.ToString('yyyy-MM-ddTHH:mm:ss')
$trigger.DaysOfMonth = 1 -shl ($DayOfMonth - 1)
$trigger.MonthsOfYear = 0xFFF
$trigger.Enabled = $true

# 2. daily retry, same action: a request that failed because a vendor site was down at 09:01
#    should not wait a month. The bot only touches Requests\failed on this run.
$retryClock = [datetime]::ParseExact($RetryTime, 'HH:mm', $null)
$retryStart = (Get-Date).Date.AddHours($retryClock.Hour).AddMinutes($retryClock.Minute)
if ($retryStart -le (Get-Date)) { $retryStart = $retryStart.AddDays(1) }
$retry = $def.Triggers.Create(2)     # TASK_TRIGGER_DAILY
$retry.StartBoundary = $retryStart.ToString('yyyy-MM-ddTHH:mm:ss')
$retry.DaysInterval = 1
$retry.Enabled = $true
$action = $def.Actions.Create(0)     # TASK_ACTION_EXEC
if ($useLauncher) {
    $action.Path = 'wscript.exe'
    $action.Arguments = '//nologo "{0}" sds-bot.ps1 -IncludeFailed' -f $launcher
} else {
    $action.Path = 'powershell.exe'
    $action.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -IncludeFailed' -f $bot
}
$action.WorkingDirectory = $PSScriptRoot
$null = $folder.RegisterTaskDefinition($TaskName, $def, 6, $null, $null, 3)   # 6 = create or update

# ---------------------------------------------------------------- intake check every minute
$def2 = New-BaseTask 'SDS intake: checks for new requests once a minute and exits. No window, no resident process.'
# a real batch (several downloads) can take a while; a hung run should not block intake forever.
# Overlapping triggers are ignored (MultipleInstances = 2), so nothing piles up.
$def2.Settings.ExecutionTimeLimit = 'PT15M'
if ($CheckMinutes -lt 1) { $CheckMinutes = 1 }

# 1. check once as soon as the user logs on
$login = $def2.Triggers.Create(9)    # TASK_TRIGGER_LOGON
$login.UserId = "$env:USERDOMAIN\$env:USERNAME"
$login.Enabled = $true

# 2. and every $CheckMinutes minutes while the session is up. This is the whole intake
#    mechanism: Power Automate cannot reach this PC, so the file it writes is noticed by
#    looking. One minute is invisible next to the ~6 minutes flow 2 needs to send the email.
$beat = $def2.Triggers.Create(2)     # TASK_TRIGGER_DAILY
$beat.StartBoundary = (Get-Date).AddMinutes(1).ToString('yyyy-MM-ddTHH:mm:ss')
$beat.Repetition.Interval = 'PT{0}M' -f $CheckMinutes
$beat.Repetition.Duration = 'P1D'
$beat.Repetition.StopAtDurationEnd = $false
$beat.Enabled = $true

$a2 = $def2.Actions.Create(0)
if ($useLauncher) {
    $a2.Path = 'wscript.exe'
    $a2.Arguments = '//nologo "{0}" Watch-SDS.ps1' -f $launcher
} else {
    $a2.Path = 'powershell.exe'
    $a2.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $watcher
}
$a2.WorkingDirectory = $PSScriptRoot
$null = $folder.RegisterTaskDefinition($IntakeTaskName, $def2, 6, $null, $null, 3)

# An earlier version of this script registered a resident watcher. Leaving it behind would
# relaunch a -Loop host every 10 minutes, now against a script that has no -Loop.
foreach ($legacy in @('SDS Bot (watch)')) {
    if ($legacy -eq $IntakeTaskName) { continue }
    try {
        $null = $folder.GetTask($legacy)
        $folder.DeleteTask($legacy, 0)
        Write-Host "Removed the old resident watcher task '$legacy'."
    } catch {}
}

# ---------------------------------------------------------------- report
Write-Host ""
foreach ($n in @($TaskName, $IntakeTaskName)) {
    $saved = Get-ScheduledTask -TaskName $n -ErrorAction Stop
    $ti = $saved | Get-ScheduledTaskInfo
    Write-Host "Created task '$n'."
    Write-Host ("  Next:   {0}" -f $ti.NextRunTime)
    Write-Host ("  Action: {0} {1}" -f $saved.Actions[0].Execute, $saved.Actions[0].Arguments)
}
Write-Host ""
if ($wshOff) {
    Write-Host "  NOTE: Windows Script Host is disabled by policy, so a console window may flash on each check."
    Write-Host "        Raise -CheckMinutes (for example 5) if that is distracting."
} else {
    Write-Host "  Both tasks start through Run-Hidden.vbs, so no window appears."
}
Write-Host ("  Full sweep: monthly on day {0} at {1}, plus a daily retry at {2} (both include failed requests)." -f $DayOfMonth, $Time, $RetryTime)
Write-Host ("  Intake:     one short check every {0} minute(s), plus one at logon. Nothing stays running." -f $CheckMinutes)
Write-Host "  Both run only when you are logged on, and catch up on the next opportunity if the PC was off."
Write-Host ""
Write-Host "Test now:      Start-ScheduledTask -TaskName '$IntakeTaskName'"
Write-Host "Check log:     Get-Content ""`$env:LOCALAPPDATA\SDS-Bot\watch.log"" -Tail 20"
Write-Host "Undo both:     Unregister-ScheduledTask -TaskName '$TaskName','$IntakeTaskName' -Confirm:`$false"
