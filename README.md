# SDS Bot

Automated PowerShell pipeline that handles lab SDS requests submitted through a Microsoft Form: validates the CAS number, downloads the PDF (requested vendor first, reputable fallback second), names it `Name (CAS).pdf`, files it into the right alphabetical folder in Box, and emails a copy back to the requester.

```text
Coworker -> Microsoft Form --+-> Power Automate --> OneDrive\SDS Requests\inbox\*.txt
                             |                      |
                             +-> responses workbook (.xlsx)
                                                    |
                 1-min scheduled check (hidden, non-resident)
                                                    |
                                 sds-bot.ps1 --> Box\...\A-C\Name (CAS).pdf
                                                    |
                                                    +--> OneDrive\SDS Requests\outbox\
                                                    |
                                 Power Automate --> email + PDF attachment
```

## Quick start

1. *(Optional)* Copy `sds-bot.config.example.json` to `sds-bot.config.json` and set your local paths if you want to test before installing.
2. Run a dry run:
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -DryRun
   ```
3. Register the scheduled tasks (this also writes `sds-bot.config.json`):
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1 -LibraryPath "<your Box SDS library>"
   ```

## Requirements

- Windows 10/11 with built-in PowerShell 5.1 (no admin rights, Python, or extra modules).
- Box Drive signed in with the shared SDS library synced locally.
- OneDrive (or another folder Power Automate can write to) for request files and the email outbox.
- *Optional:* Microsoft Forms + Power Automate (standard connectors only) for automated intake and email; Excel if reading the Forms `.xlsx` workbook directly.

## Where it runs

**Coworkers don't install anything**—they just submit the Microsoft Form. All download and filing work runs locally on one Windows machine signed into Box Drive and OneDrive.

| Step | Where it runs |
|---|---|
| Form submission & inbox file creation | Microsoft cloud (Forms + Power Automate) |
| Syncing request files down | Local Windows PC (OneDrive) |
| Fetching, naming, and filing the PDF | Local Windows PC (`sds-bot.ps1` + Box Drive) |
| Sending the PDF email | Microsoft cloud (Power Automate) |

If the host PC is asleep or off, requests queue in OneDrive and are picked up automatically when it wakes up. To move the bot off a personal laptop:

1. **Always-on lab PC (recommended):** Copy the `SDS Bot` folder there, sign into Box Drive/OneDrive, and run `Install-SDS-Task.ps1 -LibraryPath "<path>"`. No code edits needed.
2. **Fully cloud:** Replace the local script with an Azure Function + IT-approved Box API app + Power Automate premium connectors.

## Deploying to another lab

No usernames or hardcoded paths live in the scripts—everything comes from `sds-bot.config.json`.

1. Copy the `SDS Bot` folder to the target machine.
2. Sign into Box Drive and make sure the shared library folder contains `A-C`, `D-I`, `J-P`, and `Q-Z`.
3. Recreate the two Power Automate flows below under that lab's account.
4. Run `Install-SDS-Task.ps1` with `-LibraryPath`, `-ResponsesXlsx`, and `-ExtraInbox`.
5. Run `sds-bot.ps1 -DryRun` to confirm it resolves the library and request sources cleanly.

To uninstall the scheduled tasks:
```powershell
Unregister-ScheduledTask -TaskName 'SDS Bot','SDS Bot (intake)' -Confirm:$false
```

## Folder layout

The library root comes from `LibraryRoot` in `sds-bot.config.json` (overridable with `-Root`). If unconfigured and exactly one folder under `%USERPROFILE%\Box` contains `A-C`, `D-I`, `J-P`, and `Q-Z`, the scripts auto-detect it; if multiple match, they stop and ask rather than guess.

```text
Safety Data Sheets\
|-- A-C\  D-I\  J-P\  Q-Z\      SDS PDFs ("Name (CAS).pdf")
`-- SDS Creator Info\
    |-- Logs\
    |   |-- SDS_Log.csv          one row per request
    |   `-- SDS_RunLog.csv       one row per run (including dry/idle runs)
    |-- Requests\
    |   |-- inbox\               drop *.json, *.csv, or *.txt requests here
    |   |-- processed\yyyy-MM\   completed request archive
    |   |-- failed\yyyy-MM\      unresolved requests (retried daily/monthly)
    |   |-- failed\unreadable\   malformed (*.bad) or empty (*.empty) files
    |   `-- SDS_Requests.csv     optional manual request list
    `-- Needs review\            duplicate audit reports
```

In OneDrive: `SDS Requests\inbox` (Flow 1 output) and `SDS Requests\outbox` (Flow 2 input, plus `outbox\stuck\` for files that hit the resend cap). Missing subfolders are created automatically on first run.

## Timing & why Power Automate

| Stage | Typical latency |
|---|---|
| Form -> Power Automate -> PDF filed in Box | Under 1 min (intake task runs every 60 s, ~0.4 s idle) |
| Email delivery to requester | ~10 s to 6 min (Power Automate's OneDrive poll interval) |
| Forms responses `.xlsx` workbook | Only updates when opened in Excel for the web |

Since late 2024, Microsoft Forms only syncs responses to its `.xlsx` workbook when opened in Excel for the web. The bot still reads the workbook (and warns if it's >30 days stale), but **Power Automate Flow 1 is the reliable trigger**.

## Power Automate Flow 1 — Intake

1. At <https://make.powerautomate.com>, create an **Automated cloud flow**.
2. Trigger: **Microsoft Forms – When a new response is submitted** (select your SDS form).
3. Action: **Microsoft Forms – Get response details** (Form Id = same form; Response Id = *Response Id* from dynamic content).
4. Action: **OneDrive for Business – Create file**
   - **Folder Path:** `/SDS Requests/inbox`
   - **File Name:**
     ```text
     @{utcNow('yyyyMMdd_HHmmss')}_@{outputs('Get_response_details')?['body/responseId']}.txt
     ```
   - **File Content** (insert dynamic tokens between `|` delimiters for `Name|CAS|Vendor|RequestedBy`; empty fields are fine):
     ```text
     @{outputs('Get_response_details')?['body/r...chemical name question id...']}|@{outputs('Get_response_details')?['body/r...CAS question id...']}|@{outputs('Get_response_details')?['body/r...vendor question id...']}|@{outputs('Get_response_details')?['body/responder']}
     ```
     JSON (`{"Name":"...","CAS":"...","Vendor":"...","RequestedBy":"..."}`) is also supported.
5. **Save** and submit a test response to verify a `.txt` file lands in OneDrive.

*Note:* If the file contains literal placeholder text like `[Chemical compound name?]`, re-insert those fields using the dynamic content picker.

## Power Automate Flow 2 — Email the PDF

Because the new Outlook client lacks COM automation (and classic Outlook triggers security prompts), the bot stages a copy of each PDF in `OneDrive\SDS Requests\outbox` named `Name (CAS)__address@example.org.pdf`, and Flow 2 sends and deletes it.

```text
Acetone (67-64-1)__user@example.org.pdf
                 ^^ split on "__"
^^^^^^^^^^^^^^^^^  subject & attachment name
                   ^^^^^^^^^^^^^^^^^^^^ recipient (minus .pdf)
```

1. Create an **Automated cloud flow** named `SDS - email the requester`.
2. Trigger: **OneDrive for Business – When a file is created (properties only)** on `/SDS Requests/outbox`.
   - Under trigger **Settings**, confirm **Split On** is **On** (otherwise multiple files in one poll silently drop extras) and **Concurrency Control** is **Off**.
   - *(Optional)* Add a **Trigger condition** to ignore non-PDFs:
     ```text
     @endsWith(triggerOutputs()?['body/Name'], '.pdf')
     ```
3. Action: **OneDrive for Business – Get file content** (`File` = trigger *Id*).
4. Action: **Office 365 Outlook – Send an email (V2)** (do **not** wrap expressions in `decodeUriComponent`):
   - **To:**
     ```text
     @{replace(last(split(triggerOutputs()?['body/Name'], '__')), '.pdf', '')}
     ```
   - **Subject:**
     ```text
     SDS: @{first(split(triggerOutputs()?['body/Name'], '__'))}
     ```
   - **Body:**
     ```text
     Hi,

     The safety data sheet you requested is attached. It has also been filed in the group's shared SDS library in Box.

     This message was sent automatically by the SDS request form.
     ```
   - **Attachments Name - 1:**
     ```text
     @{first(split(triggerOutputs()?['body/Name'], '__'))}.pdf
     ```
   - **Attachments Content - 1:** *File content* from dynamic content (binary output of *Get file content*).
5. Action: **OneDrive for Business – Delete file** using the **trigger's** `Id` (not *Get file content*):
   ```text
   @{triggerOutputs()?['body/Id']}
   ```
6. **Save** and turn the flow on.

To pause email without editing the flow, set `"Mode": "off"` in `sds-bot.config.json` or pass `-NoEmail`.

### Outbox resend safety net

`Watch-SDS.ps1` sweeps the outbox every minute. Any file still sitting there after **20 minutes** is copied to a fresh filename (`... [resend 1]__email.pdf`) and the old copy is removed, since OneDrive's creation trigger ignores overwrites or same-name recreations. After **2** resends, the file is moved to `outbox\stuck\` and logged in `%LOCALAPPDATA%\SDS-Bot\watch.log` (copy it back to `outbox` after fixing the flow).

Tune with `-SweepMinutes` and `-MaxResend`, or test in isolation:
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Watch-SDS.ps1 -SweepOnly -Outbox C:\Temp\fakeoutbox -SweepMinutes 0
```

### Power Automate quirks

- **People picker in New Designer:** If the *To* field rejects the expression, toggle **New designer** off (classic designer accepts expressions) or use the legacy **Send an email** action.
- **Expression syntax:** Use `first(split(...))` in the Expression tab, `@{first(split(...))}` in text fields, and `"inputs": "@{first(split(...))}"` in code view.

| Symptom | Cause / Fix |
|---|---|
| `decodeUriComponent expects a string, got Null` | Remove `decodeUriComponent`—the trigger already returns plain filenames. |
| `character '/' at position 0` | Remove stray leading `/` in the expression. |
| `invalid reference to 'Email Label'` | Delete/update stale `outputs('...')` references. |
| Same email sends every ~6 min forever | *Delete file* is using the wrong `Id` so the run fails and retries; switch to `@{triggerOutputs()?['body/Id']}`. |

## How each request is processed

1. **CAS resolution:** Uses the submitted CAS if PubChem validates it; otherwise resolves from the compound name and tries candidate CAS numbers in order until one yields an SDS. Only an explicit "not found" from PubChem rejects a user-supplied CAS (503/throttling errors keep it).
2. **Duplicate check:** Checks files on disk (not just logs), so manually deleted PDFs are re-downloaded on the next request. Legacy name-only files (e.g., `agar.pdf`) count as present. If two people request the same chemical in one batch, both still get emailed.
3. **Source ranking:** Requested vendor first -> fallback suppliers (bot-blocking vendors like Sigma-Aldrich, Fisher, TCI, Combi-Blocks, and Angene are deprioritized) -> ChemBlink. Isotope-labeled and reference-standard suppliers (Cambridge Isotope, LGC, USP) are excluded, and downloads under 5 KB are rejected.
4. **Filing:** Saves `Name (CAS).pdf` into `A-C`, `D-I`, `J-P`, or `Q-Z`, ignoring chemical locants and stereo prefixes (`N-`, `O-`, digits, `D`/`L`/`DL`, `cis`/`trans`, `o`/`m`/`p`, Greek letters, stereo parentheses).
5. **Email:** Stages a copy in the OneDrive outbox (including for duplicates so the requester still gets the PDF). Failed/missing requests are not emailed.
6. **Logging:** Appends to `SDS_Log.csv` and `SDS_RunLog.csv`.

## Background tasks

`Install-SDS-Task.ps1` registers two Task Scheduler jobs launched via `Run-Hidden.vbs` (no console window flash, no resident daemon, `StartWhenAvailable` enabled for sleeping laptops):

| Task | Schedule | Behavior |
|---|---|---|
| `SDS Bot (intake)` | At logon, then every 1 min | Runs `Watch-SDS.ps1`: checks inboxes/workbook, runs `sds-bot.ps1` if needed, sweeps outbox, exits. |
| `SDS Bot` | Monthly (day 1, 09:00) + daily (09:30) | Full sweep with `-IncludeFailed` so transient vendor outages retry the next day. |

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1 `
  -LibraryPath   "C:\Users\<you>\Box\<Shared Lab Folder>\Safety Data Sheets" `
  -ResponsesXlsx "C:\Users\<you>\OneDrive\SDS Requests.xlsx" `
  -ExtraInbox    "C:\Users\<you>\OneDrive\SDS Requests\inbox"
```

Additional flags: `-CheckMinutes` (default `1`), `-DayOfMonth`, `-Time`, `-RetryTime`, `-TaskName`, `-IntakeTaskName`, `-EmailMode`, `-EmailOutbox`. Re-run if paths move. If Windows Script Host is disabled by policy, the installer falls back to `powershell.exe -WindowStyle Hidden` (raise `-CheckMinutes` to `5` if the brief window flash is distracting).

Useful status commands:
```powershell
Start-ScheduledTask -TaskName 'SDS Bot (intake)'
Get-ScheduledTaskInfo -TaskName 'SDS Bot (intake)'
Get-Content "$env:LOCALAPPDATA\SDS-Bot\watch.log" -Tail 30
Get-ScheduledTaskInfo -TaskName 'SDS Bot'
```

## Manual runs

Double-click `Run-SDS-Bot.cmd`, or run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1                # normal run
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -DryRun        # preview only (writes to %TEMP%\sds-bot, no email)
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -NoEmail       # file only, skip outbox
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -IncludeFailed # retry failed requests
powershell -NoProfile -ExecutionPolicy Bypass -File .\Watch-SDS.ps1 -Force       # force intake check
```

A named mutex (`Local\SDS-Bot-Instance`) prevents overlapping runs; a second instance exits cleanly and the next minute's check picks up remaining work.

## Logs & status codes

`SDS Creator Info\Logs\SDS_Log.csv` columns: `Timestamp, Name, CAS, Vendor, Status, Source, MatchedVendor, Url, File, Note, Request, RequestId, RequestedBy, Emailed`.

| Status | Meaning |
|---|---|
| `found` | Downloaded from any supplier (no vendor requested). |
| `found (vendor)` | Downloaded from the requested vendor. |
| `found (other vendor)` | Requested vendor blocked/unavailable; used a fallback supplier. |
| `duplicate` | PDF for that CAS already exists, or request ID already processed. |
| `missing` | No downloadable SDS found (moved to `Requests\failed`, retried daily). |
| `no CAS` | Could not resolve a CAS number (retried daily). |
| `error` | Unexpected failure (see `Note`). |

`Emailed` values: `queued` (staged for Flow 2), `sent` (Outlook mode), `off`, `no-address`, or `failed: ...`.

`SDS_RunLog.csv` columns: `Timestamp, Kind, Requests, InboxFiles, Workbook, WorkbookModified, Found, FoundVendor, FoundOther, WouldAdd, Duplicate, Missing, NoCas, Error, DurationSec`.

## Auditing legacy duplicates

If a library has older name-only PDFs (e.g., `acetic acid.pdf`) alongside newer CAS-named copies (`Acetic Acid (64-19-7).pdf`), run the read-only duplicate reporter:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Report-SDS-Duplicates.ps1
```

It writes `SDS Creator Info\Needs review\Duplicate compounds <date>.csv` with paths, file sizes, dates, `SizePct`, and a suggested action per pair. Nothing is moved or deleted automatically; deleting unwanted copies in Box is safe because future requests re-download missing CAS files.

## Notes & troubleshooting

- Don't rename generated PDFs—duplicate detection relies on the `(CAS)` suffix.
- To link the form inside Box, add a Box **Web Link** at the top of the SDS folder (Box can't embed live Microsoft Forms).
- Malformed request files are moved to `Requests\failed\unreadable\` as `*.bad`; empty files wait 10 minutes before being parked as `*.empty`.

| Symptom | Fix |
|---|---|
| Nothing happens after form submit | Check Flow 1 run history, `Get-ScheduledTaskInfo -TaskName 'SDS Bot (intake)'`, and `watch.log`. |
| Workbook is missing recent rows | Open the `.xlsx` in Excel for the web once to trigger Forms sync, or rely on Flow 1. |
| PDF filed but no email arrives | Check Flow 2 run history, `SDS Requests\outbox`, and the `Emailed` column in `SDS_Log.csv`. |
| `Emailed = no-address` | Form submission didn't include a valid email (normal for anonymous responses). |
| File exists locally but not in Box web | Make sure Box Drive is running and signed in. |

## Files

| File | Purpose |
|---|---|
| `SdsConfig.ps1` | Shared library-path resolver. |
| `sds-bot.ps1` | Main bot script (PowerShell 5.1, ASCII-only). |
| `Watch-SDS.ps1` | Single-shot intake check and outbox sweep. |
| `Run-Hidden.vbs` | Hidden launcher for scheduled tasks. |
| `Install-SDS-Task.ps1` | Writes config and registers both scheduled tasks. |
| `Report-SDS-Duplicates.ps1` | Read-only audit of legacy name-only vs. CAS-named duplicates. |
| `Run-SDS-Bot.cmd` | Double-click manual runner. |
| `sds-bot.config.example.json` | Config template (copy to gitignored `sds-bot.config.json`). |
| `SDS_Requests.sample.csv` | Header-only fallback request CSV. |
| `%LOCALAPPDATA%\SDS-Bot\watch.json`, `watch.log` | Local intake state and log (not synced). |

## License

MIT — see [`LICENSE`](LICENSE).
