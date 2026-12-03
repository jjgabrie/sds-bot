# SDS Bot

Takes SDS requests from coworkers (Microsoft Form), finds each PDF (requested vendor first, any
reputable supplier second), names it `Name (CAS).pdf`, files it into the right letter folder in
the shared Box folder, and emails a copy back to whoever asked.

```
Coworker -> Microsoft Form --+-> Power Automate --> OneDrive\SDS Requests\inbox\*.txt
                             |                                  |
                             +-> responses workbook (.xlsx)      |
                                                |               |
                       one-minute check (no window, nothing resident)
                                                |
                                        sds-bot.ps1 --> Box\...\A-C\Name (CAS).pdf
                                                |
                                                +--> OneDrive\SDS Requests\outbox\
                                                              |
                                                Power Automate --> email + attachment
```

## Quick start

1. Copy `sds-bot.config.example.json` to `sds-bot.config.json` and edit the paths for your
   machine (library root, Forms workbook, inbox/outbox).
2. Run a dry run: `powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -DryRun`.
3. Register the scheduled tasks:
   `powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1 -LibraryPath "<your library>"`.

The installer writes `sds-bot.config.json` for you, so step 1 is only needed if you want to set
paths by hand or test before installing.

## Requirements

- Windows 10/11 with PowerShell 5.1 (the built-in version).
- Box Drive, signed in, with the shared SDS library folder available on disk.
- OneDrive (or any folder Power Automate can write to) for request files and the email outbox.
- Optional: Microsoft Forms + Power Automate for the automatic intake and email flows.
- Optional: Excel for reading the Forms responses workbook. The bot can also read CSV/JSON
  requests directly, so Excel is not required for a manual setup.

No admin rights, Python, or extra PowerShell modules are needed. Everything is standard-library
PowerShell plus COM for the optional Outlook mode.

## Where does this actually run? (do my coworkers need anything?)

**Coworkers need nothing.** They click the form link, fill in three boxes, and that is the whole
of their involvement. No install, no Box permissions, no add-in.

**The work runs on your laptop.** Everything after the form submission is local:

| Step | Runs where |
|---|---|
| Form submission | Microsoft cloud |
| Power Automate writes the request file | Microsoft cloud (into your OneDrive) |
| OneDrive syncs the file down | your laptop |
| Fetch, name, file the PDF | your laptop |
| Copy into the outbox / Box sync | your laptop + Box |
| Email to the requester | Microsoft cloud (Power Automate) |

So if your laptop is off or asleep, **requests are not lost** - they sit in your OneDrive inbox and
are picked up the next time the machine is awake and you are signed in. The only thing the laptop
is truly required for is the download-and-file step, because Box Drive is the only Box access this
setup uses (no IT-approved Box API app).

### Removing the laptop from the loop

Two options, in order of effort:

1. **Move the bot to an always-on Windows machine** (a lab PC, a spare workstation, anything that
   stays logged in). Copy the `SDS Bot` folder there, install Box Drive, sign in, and run
   `Install-SDS-Task.ps1 -LibraryPath <that machine's Box library>`. Nothing in the code changes -
   every path lives in `sds-bot.config.json`. This is the cheapest way to make it independent of
   you, and it is the same procedure another lab would follow.
2. **Go fully cloud** with an Azure Function that downloads the SDS and calls the Box API, driven
   by Power Automate with premium connectors (HTTP + Box). This needs a Box app approved by IT
   plus a Power Automate premium licence. No laptop involved at all, but it is an IT request, not
   a script change.

## Shipping it to another lab

The code is now portable: no user name, no home folder, no library name is compiled into it.
What a lab has to supply is the environment around it.

1. Copy the `SDS Bot` folder to the new machine (anywhere - `Documents\SDS Bot` is fine).
2. Install Box Drive and sign in, so the shared library folder exists on disk. Copy the four
   letter folders (`A-C`, `D-I`, `J-P`, `Q-Z`) and `SDS Creator Info` as a starting library.
3. Recreate the two Power Automate flows in that lab's own account (see the two flow sections
   above). They point at that lab's OneDrive folders; the flows cannot be shared across accounts.
4. Run `Install-SDS-Task.ps1` with `-LibraryPath`, `-ResponsesXlsx` and `-ExtraInbox`.
5. Run `sds-bot.ps1 -DryRun` once. It should print the library it resolved, the request sources,
   and `(nothing to do)`.

Nothing in step 1-5 edits a script. If a lab's Box folder is named differently, or sits somewhere
other than `%USERPROFILE%\Box\<shared>\Safety Data Sheets`, `-LibraryPath` covers it.

What is still not packaged: flow 1 and flow 2 are rebuilt by hand from the instructions in this
file, and there is no uninstall script (`Unregister-ScheduledTask -TaskName 'SDS Bot','SDS Bot
(intake)' -Confirm:$false` is the whole of it).

## Folder layout

Everything below lives in the shared Box folder - the **library**. Its location is not in the
code: it comes from `LibraryRoot` in `sds-bot.config.json`, which the installer writes. On this
machine that is `%USERPROFILE%\Box\<Shared Lab Folder>\Safety Data Sheets` (Box Drive); another lab's
is whatever folder they passed to `-LibraryPath`.

A folder qualifies as a library when it contains `A-C`, `D-I`, `J-P` and `Q-Z`. If nothing is
configured and exactly one such folder exists under `%USERPROFILE%\Box`, the scripts use it
automatically. If there are two, they stop and ask rather than guess, because filing SDSs into
the wrong lab's folder is worse than not running.

```
Safety Data Sheets\
|-- A-C\  D-I\  J-P\  Q-Z\         SDS PDFs, named "Name (CAS).pdf"
`-- SDS Creator Info\              everything that is not an SDS
    |-- Logs\
    |   |-- SDS_Log.csv           one row per request (found / duplicate / missing / ...)
    |   `-- SDS_RunLog.csv        one row per run, including silent and dry runs
    |-- Requests\
    |   |-- inbox\                drop a *.json / *.csv / *.txt request here
    |   |-- processed\yyyy-MM\    handled request files (archive)
    |   |-- failed\yyyy-MM\       requests that found nothing; retried by the monthly sweep
    |   |-- failed\unreadable\    request files that could not be read (*.bad) or were empty (*.empty)
    |   `-- SDS_Requests.csv      optional manual request list
    `-- Needs review\             (reserved)
```

Outside Box, in OneDrive: `SDS Requests\inbox` (flow 1 puts request files here) and
`SDS Requests\outbox` (staged emails for flow 2, with `outbox\stuck\` holding files the sweep gave
up on).

The bot creates all of these on first run.

## How fast is it?

| Route | Typical latency |
|---|---|
| **Form -> Power Automate -> check -> PDF on disk** | **under a minute** (the check runs every 60 s) |
| Email to the requester | **10 s to 6 min**: waits for the OneDrive trigger's ~6-minute poll |
| Forms responses workbook | only when the workbook is opened in Excel for the web |
| Manual file dropped in `Requests\inbox` | under a minute |

The intake check runs once a minute and costs about 0.4 s when there is nothing to do; nothing
stays resident. That used to be a 4-second loop, which was 0.2% of one core but a whole resident
process to keep alive (mutex, watchdog, stop file). Trading 4 s for 60 s buys a lot of simplicity
and costs nothing a requester can notice, because the email leg is much slower.

The outbox half is slower than the bot because Power Automate polls OneDrive rather than being
pushed to, and that poll runs about every **6 minutes**. A test file was sent and deleted 70
seconds after being staged because it landed just ahead of a poll; the same file shape waited 5.4
minutes in another run. So treat the email as "within six minutes", not "within seconds". If the
delay matters, run the flow manually (**Test** -> **Manually**) instead of waiting - the trigger
still fires normally afterwards.

> Why not let the form trigger the bot directly? Power Automate already runs the instant the form
> is submitted, but it cannot reach this PC: that needs an inbound port or a paid relay, which is
> the thing most likely to stop another lab from installing this. The file flow 1 writes is the
> trigger; noticing it means looking. One minute is far inside the email's six.

### Why not just the workbook?

Since late 2024 Microsoft Forms only writes new submissions into the responses workbook when that
workbook is opened in Excel for the web - there is no background sync, and Microsoft Graph has no
supported Forms-responses endpoint. So an unattended run can find the workbook unchanged even
though responses exist. The bot still reads it (and warns when it has not been written in 30 days),
but **Power Automate is the dependable trigger**.

## Power Automate flow 1 - intake

1. Sign in at <https://make.powerautomate.com> with your work account and choose **Create** ->
   **Automated cloud flow**.
2. Trigger: **Microsoft Forms - When a new response is submitted**, pick the SDS form.
3. Action: **Microsoft Forms - Get response details** - Form Id = the same form,
   Response Id = *Response Id* from the trigger (dynamic content, not typed).
4. Action: **OneDrive for Business - Create file**
   - Folder path: `/SDS Requests/inbox`
   - File name: `@{utcNow('yyyyMMdd_HHmmss')}_@{outputs('Get_response_details')?['body/responseId']}.txt`
   - File content (type the `|` characters, insert dynamic content between them):

     ```
     @{outputs('Get_response_details')?['body/r...chemical name question id...']}|@{outputs('Get_response_details')?['body/r...CAS question id...']}|@{outputs('Get_response_details')?['body/r...vendor question id...']}|@{outputs('Get_response_details')?['body/responder']}
     ```

     That is `Name|CAS|Vendor|RequestedBy`. Empty fields are fine (`Ibuprofen|||me@example.org`).
     JSON works too - one object per file:
     `{"Name":"...","CAS":"...","Vendor":"...","RequestedBy":"..."}`.
5. **Save**, then submit a test response. A `.txt` appears in
   `C:\Users\<you>\OneDrive\SDS Requests\inbox` within seconds and the
   PDF is filed shortly after.

No premium connector is used (Forms, OneDrive, and the built-in expressions are standard).

> If the *File content* box ever writes the literal text `[Chemical compound name?]` instead of the
> answer, the dynamic tokens were not inserted - rebuild that box with the dynamic content picker.

## Power Automate flow 2 - email the PDF to the requester

The bot cannot send mail itself: this machine has the **new Outlook**, which has no COM automation,
and classic Outlook would show a security prompt on every send. So the bot drops a copy of the
finished PDF into `OneDrive\SDS Requests\outbox` named `Name (CAS)__address@example.org.pdf`, and a
second flow sends it. No prompts, no mail profile, works even if Outlook is closed.

1. **Create -> Automated cloud flow**, name it `SDS - email the requester`.
2. Trigger: **OneDrive for Business - When a file is created (properties only)**
   - Folder: `/SDS Requests/outbox`
3. **OneDrive for Business - Get file content**
   - File: *Id* (dynamic content from the trigger)
4. **Office 365 Outlook - Send an email (V2)**
   - **To** (paste the whole line, braces included; no `decodeUriComponent` - the trigger already
     returns the plain name, and wrapping it is what caused the "expects a string, got Null" error):

     ```
     @{replace(last(split(triggerOutputs()?['body/Name'], '__')), '.pdf', '')}
     ```
   - **Subject**:

     ```
     SDS: @{first(split(triggerOutputs()?['body/Name'], '__'))}
     ```
   - **Body**, for example:

     ```
     Hi,

     The safety data sheet you requested is attached. It has also been filed in the
     group's shared SDS library in Box.

     This message was sent automatically by the SDS request form.
     ```
   - **Show advanced options -> Attachments Name - 1**:

     ```
     @{first(split(triggerOutputs()?['body/Name'], '__'))}.pdf
     ```
   - **Attachments Content - 1**: pick **File content** from the dynamic content list. Do not type
     an expression here; the valid value is the binary from *Get file content*.
5. **OneDrive for Business - Delete file**
   - File: *Id* (dynamic content from the trigger) - this clears the outbox.
6. **Save** and turn the flow on.

Four actions, no Compose steps. Do not add `decodeUriComponent` anywhere.

If you would rather the flow not start at all for a stray non-PDF file, open the trigger's
**Settings -> Trigger conditions** and add:

```
@endsWith(triggerOutputs()?['body/Name'], '.pdf')
```

### Trigger settings to check

Open the trigger's **Settings** and confirm:

| Setting | Value | Why |
|---|---|---|
| **Split On** | **On** | with it off, a poll that returns two new files produces one run for one file and silently drops the other; the dropped file then never sends |
| **Trigger conditions** | optional, `.pdf` only | keeps stray files out of the run history |
| **Concurrency control** | leave **Off** | two requests must be able to send at the same time |

### Outbox safety net

Because that trigger polls on a roughly six-minute cycle and can fail in ways that leave a file
sitting in the outbox, the one-minute intake check also sweeps the outbox. Any
staged file still there after **20 minutes** is copied to a name the flow has never seen -
`Acetone (67-64-1) [resend 1]__address@example.org.pdf` - and the stuck copy is deleted. A new
name is the only thing that makes OneDrive treat it as a new item.

The attempt number lives in the file name, so `[resend 1]` becomes `[resend 2]` on the next sweep.
After **2** resends the file is moved to `outbox\stuck\` and logged once - leaving it in place would
only write the same `check the flow` line every minute. `outbox\stuck` sits outside the trigger
folder, so a repaired flow will not pick it up by itself: copy the file back into the outbox (or
re-stage it from the library) to try again. Both cases are logged to
`%LOCALAPPDATA%\SDS-Bot\watch.log`.

The subject and attachment name include the `[resend N]` suffix, which is deliberate: a resend is
then obvious in the recipient's inbox.

Tune it with `-SweepMinutes` and `-MaxResend`, and test it without touching the real folder:

```
powershell -NoProfile -ExecutionPolicy Bypass -File .\Watch-SDS.ps1 `
    -SweepOnly -Outbox C:\Temp\fakeoutbox -SweepMinutes 0
```

### If the recipient box will not take the expression

In the new designer *To* is a people picker, not a text field. If it refuses the line above:

- turn the **New designer** toggle (top right) **off**; in the classic designer *To* is a plain
  text field that accepts both dynamic content and expressions; or
- use the legacy **Send an email** action (Office 365 Outlook, no "(V2)"). Its *To* is a plain
  text box too. If you swap the action, re-pick **File content** in the attachment field afterwards.

Field syntax matters:

| Where | Form |
|---|---|
| Expression tab | `first(split(triggerOutputs()?['body/Name'], '__'))` |
| Text field (To, Subject, attachment name) | `@{first(split(...))}` |
| Code view / JSON | `"inputs": "@{first(split(...))}"` |

Pitfalls that have actually bitten here:

| Symptom | Cause |
|---|---|
| `decodeUriComponent expects a string, got Null` | `decodeUriComponent` wrapped around the file name - delete it |
| `expression '/first(...)' is not valid: character '/' at position 0` | a stray leading `/` pasted into an expression or code view |
| `invalid reference to 'Email Label'` | an `outputs('...')` pointing at a Compose that was deleted or renamed |
| File sits in the outbox for minutes | normal: the trigger polls every ~6 min. Past 15 min, the flow is off or the trigger folder is wrong |
| File never leaves the outbox **and** the requester gets the same email every few minutes | *Delete file* has no valid **Id**, so the run fails and the next poll re-sends. Fix the id, do not just resend |

If a file is already sitting in `outbox` when the flow is turned on, it will **not** send: the
trigger fires on *creation*, not on content changes. Deleting and recreating the file does **not**
help either: OneDrive matches it by name, restores the existing cloud item, and the original
creation timestamp comes back, so the trigger still never sees a new file.

To flush a stuck file, copy it to a name the flow has never seen. For example stage
`Acetone (67-64-1) [resend]__user@example.org.pdf`; the subject and attachment name become
`Acetone (67-64-1) [resend]`, which is harmless. A local delete is fine for clearing the folder -
OneDrive accepts it - but the new copy must have a new name, or it is the same cloud item again.

The worst failure seen so far is not a lost file but the opposite: *Delete file* given the output
of **Get file content** instead of the trigger's **Id**. The send step succeeds, the delete step
fails, the trigger does not advance past a file whose run failed, and so every poll sends it again.
Measured: the same attachment arrived twice, roughly five minutes apart, while the source file sat
in the outbox untouched. Always use the trigger's Id:

```
@{triggerOutputs()?['body/Id']}
```

The 20-minute sweep does not prevent these duplicates - it re-stages the file under a new name and
so can add more - which is why the sweep stops after two resends and logs `check the flow`.

How the file name is read:

```
Acetone (67-64-1)__user@example.org.pdf
                   ^^ split on "__"
   ^^^^^^^^^^^^^^^ first part = subject and attachment name
                                ^^^^^^^^^^^^^^^^^^^ last part minus .pdf = recipient
```

To pause email without touching the flow, set `"Mode": "off"` in `sds-bot.config.json`, or run the
bot with `-NoEmail`. Already-queued files are simply never sent.

## What the bot does per request

1. **CAS**: uses the supplied CAS if it validates in PubChem. Otherwise resolves it from the name,
   and if a name has several CAS numbers (ibuprofen has two) it tries them in order until one has a
   downloadable SDS, so a name-only request cannot land under a wrong CAS. PubChem throttles and
   returns 503 under load, so only an explicit "no such compound" rejects a CAS; when PubChem cannot
   answer, the number the requester typed is used rather than dropping the request.
2. **Duplicate check**: skips the download if a `*(CAS).pdf` already exists anywhere in the tree, or
   if an earlier run already succeeded for that same request id. The check looks at the **disk**, not
   just the log: if someone deleted a PDF by hand, the next request for that CAS downloads it again
   instead of reporting `duplicate` forever. Two people requesting the same chemical in one batch
   both get an email: the second is answered from the file the first request produced. A compound
   that exists only under its old name (`agar.pdf`) also counts as on hand, so a request for agar
   does not add `Agar (9002-18-0).pdf` next to it.
3. **Source ranking** (best first): requested vendor -> any other supplier (Sigma-Aldrich,
   Thermo/Fisher, TCI, Combi-Blocks, Angene pushed last because they block bots) -> ChemBlink.
   Isotope-labelled / reference-standard products (Cambridge Isotope, LGC, USP) are never used:
   same CAS, wrong substance. A download under 5 KB is rejected as a stub or error page and the next
   source is tried.
4. **Filing**: `Name (CAS).pdf` into `A-C` / `D-I` / `J-P` / `Q-Z`, using a prefix-aware rule that
   ignores locants and stereo prefixes (`N-`, `O-`, numeric, `D`/`L`/`DL`, `cis`/`trans`,
   `o`/`m`/`p`, greek letters, stereo parentheses).
5. **Email**: stages a copy in the OneDrive outbox (see flow 2). Duplicates are emailed too - if the
   PDF is already in the library the requester still gets their copy.
6. **Logging**: a row in `SDS Creator Info\Logs\SDS_Log.csv`, plus a row per run in
   `SDS Creator Info\Logs\SDS_RunLog.csv`.

## Running silently in the background

`Install-SDS-Task.ps1` registers two tasks, both started through `Run-Hidden.vbs`, so **no console
window ever appears**. Nothing runs between checks: there is no resident process to crash, restart,
or notice has died.

| Task | When | What |
|---|---|---|
| `SDS Bot (intake)` | at logon, then **every 1 min** | starts `Watch-SDS.ps1` hidden: looks at the inboxes and the workbook, runs the bot if there is work, sweeps the outbox, exits. ~0.4 s when idle |
| `SDS Bot` | monthly, day 1 at 09:00, **and daily at 09:30** | full sweep with `-IncludeFailed`, so anything that failed is retried the next day - a vendor site that was down on Monday is not left for a month |

The intake check ignores a request file that is still being written, and if another run holds the
bot's mutex (the 09:30 sweep, a manual run) it logs `bot held by another run` and leaves the work
for the next minute. A run that fails leaves the workbook timestamp untouched, so a form response
cannot be swallowed by a failed run. Overlapping triggers are ignored rather than queued, so a long
batch download is never killed halfway by the next tick.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\Install-SDS-Task.ps1 `
    -LibraryPath   "C:\Users\<you>\Box\<Shared Lab Folder>\Safety Data Sheets" `
    -ResponsesXlsx "C:\Users\<you>\OneDrive\SDS Requests.xlsx" `
    -ExtraInbox   "C:\Users\<you>\OneDrive\SDS Requests\inbox"
```

Options: `-LibraryPath`, `-CheckMinutes` (default 1), `-DayOfMonth`, `-Time`, `-RetryTime`,
`-TaskName`, `-IntakeTaskName`, `-EmailMode`, `-EmailOutbox`. Settings are saved to
`sds-bot.config.json`, so manual runs and both tasks agree. Re-run the command if a path moves.

`-LibraryPath` is the only setting a new machine must be told that it cannot work out for itself.
Omit it and the installer keeps the existing `LibraryRoot`, or uses the single library folder it
finds under `%USERPROFILE%\Box`. It refuses to register the tasks while the library is unknown,
because the tasks do not pass `-Root` and would otherwise fail every minute, invisibly.

```powershell
Start-ScheduledTask -TaskName 'SDS Bot (intake)'          # check right now
Get-ScheduledTaskInfo -TaskName 'SDS Bot (intake)'        # last/next run, last result
Get-Content "$env:LOCALAPPDATA\SDS-Bot\watch.log" -Tail 30
Get-ScheduledTaskInfo -TaskName 'SDS Bot'                 # monthly sweep
```

Missed runs start at the next opportunity (`StartWhenAvailable`), so a sleeping laptop catches up
on wake. Box Drive uploads once it is running and you are signed in.

> If Windows Script Host is disabled by policy on the machine, the installer falls back to
> `powershell.exe -WindowStyle Hidden`, and a console window may flash on each check. Raise
> `-CheckMinutes` (5, say) if that is distracting; the installer says so when it detects the policy.

## Running by hand

Double-click `Run-SDS-Bot.cmd`, or:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1            # normal
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -DryRun    # report only
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -NoEmail   # skip the outbox
powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -IncludeFailed
powershell -NoProfile -ExecutionPolicy Bypass -File .\Watch-SDS.ps1 -Force
```

A named mutex keeps the intake check and the sweep from running the bot at the same time; a second
instance simply exits, and the next check (a minute later) picks the work up.

## Status values in SDS Creator Info\Logs\SDS_Log.csv

| Status | Meaning |
|---|---|
| `found` | Downloaded from any supplier (no vendor was requested). |
| `found (vendor)` | Downloaded from the requested vendor. |
| `found (other vendor)` | Requested vendor unavailable/blocked; used an equivalent supplier. |
| `duplicate` | A file for that CAS already exists, or the request was already handled. |
| `missing` | No downloadable SDS found (request file moved to `Requests\failed`, retried daily). |
| `no CAS` | Could not resolve a CAS from the supplied name/number (also retried daily). |
| `error` | Unexpected failure (details in `Note`). |

Columns: `Timestamp, Name, CAS, Vendor, Status, Source, MatchedVendor, Url, File, Note, Request,
RequestId, RequestedBy, Emailed`.

`Emailed` is `queued` (staged for flow 2), `sent` (Outlook mode only), `off`, `no-address`, or
`failed: ...`. A mail problem never stops a request from being filed.

`SDS_RunLog.csv` columns: `Timestamp, Kind (run/dry-run), Requests, InboxFiles, Workbook,
WorkbookModified, Found, FoundVendor, FoundOther, WouldAdd, Duplicate, Missing, NoCas, Error,
DurationSec`.

## The old duplicate pairs (153 compounds)

An earlier bulk CAS backfill copied PDFs instead of renaming them, so 153 compounds sit in the
library twice: the 2018 name-only file (`acetic acid.pdf`) and a CAS-named copy of the same
substance (`Acetic Acid (64-19-7).pdf`). The bot now treats the old file as "on hand", so the
problem does not grow, but the pairs are still there.

`Report-SDS-Duplicates.ps1` writes a review list. It is read-only - nothing is moved or deleted:

```
powershell -NoProfile -ExecutionPolicy Bypass -File .\Report-SDS-Duplicates.ps1
```

The CSV lands in `SDS Creator Info\Needs review\Duplicate compounds <date>.csv` with both paths,
sizes, dates, `SizePct` (CAS copy size relative to the legacy file) and a verdict per row. On the
current library that is **113** *keep CAS copy, legacy looks redundant* and **40** *check: CAS copy
is much smaller*. The 40 are not broken - the five smallest were opened and are complete 4-5 page
SDS PDFs, just from a vendor that does not scan; read them before deleting the bigger legacy file.
Delete the copies you do not want in Box web - deleting a PDF by hand is safe, because the next
request for that CAS downloads it again.

## Notes and limitations

- **The library path is a setting, not code.** It lives in `LibraryRoot` in `sds-bot.config.json`
  (written by `Install-SDS-Task.ps1 -LibraryPath`). `-Root` still overrides it for a one-off run or
  a test. A `LibraryRoot` that no longer exists stops the scripts with a message; it never invents
  a second library somewhere else.
- **Vendor-first is best-effort.** Sigma-Aldrich, TCI, Fisher and a few others block automated
  downloads, so the bot falls back to another supplier and logs `found (other vendor)`.
- **CAS validation** is via PubChem. A wrong-but-valid CAS supplied by a person is trusted as given,
  and a PubChem outage no longer discards it either.
- **Don't rename** the generated PDFs; duplicate detection relies on the `(CAS)` suffix.
- **Deleting a PDF is safe** - the next request for that CAS downloads it again.
- The older name-only PDFs already in the folders are left alone, but they now count as "on hand":
  a request for one of them is answered with the old file instead of a second `Name (CAS).pdf`.
- The form itself is reachable from Box as a **Web Link** item at the top of
  `<Shared Lab Folder> / Safety Data Sheets` (Box cannot embed a live Microsoft Form).
- **Failed requests are not emailed** to the requester. A `missing` row is your cue to tell them by
  hand; requests are retried daily and again on the monthly sweep.
- Unreadable request files are parked in `SDS Creator Info\Requests\failed\unreadable\` as `*.bad`.
  A file that is empty or holds no request is left in the inbox and shown as `waiting:` in the bot
  output, then parked as `*.empty` once it has been that way for ten minutes.

## Troubleshooting

| Symptom | Fix |
|---|---|
| Nothing happens after a form submission | Check the flow's run history; then `Get-ScheduledTaskInfo -TaskName 'SDS Bot (intake)'` and `Get-Content "$env:LOCALAPPDATA\SDS-Bot\watch.log" -Tail 30`. |
| Intake stopped running | `Get-ScheduledTaskInfo -TaskName 'SDS Bot (intake)'`; `Start-ScheduledTask -TaskName 'SDS Bot (intake)'` to check immediately. Nothing resident to restart. |
| A window flashes every minute | Windows Script Host is disabled by policy; see the note above - `-CheckMinutes 5` makes it rarer. |
| Workbook shows fewer rows than the form | Open the workbook in Excel for the web once; Forms only syncs then. Or rely on flow 1. |
| `Forms workbook has not been written in N days` warning | Same as above; the warning is informational. |
| Request file sits in the inbox | If the bot printed `waiting:` the file is empty or was still being written - normal for a few seconds, parked as `*.empty` after ten minutes. Otherwise look at `Requests\failed\unreadable\` and `watch.log`; the file is probably not valid JSON/CSV/`Name / CAS / Vendor` text. |
| PDF is filed but no email arrives | Check flow 2's run history, and whether a file is stuck in `SDS Requests\outbox`. `Emailed` in `SDS_Log.csv` says what the bot did. |
| `Emailed = no-address` | The form did not supply a usable address (expected for anonymous submissions). |
| Task ran but nothing synced to Box web | Start Box Drive and sign in; the PDF is on disk already. |
| Need to test without writing | `-DryRun` downloads to `%TEMP%\sds-bot` and logs `would-add`; it also skips email. |

## Files

| File | Purpose |
|---|---|
| `SdsConfig.ps1` | Shared library-path resolver (dot-sourced by the other scripts). |
| `sds-bot.ps1` | The bot (PowerShell 5.1, ASCII-only). |
| `Watch-SDS.ps1` | One intake check (inbox, workbook, outbox sweep), then exit. |
| `Run-Hidden.vbs` | Starts a script with no console window; used by both scheduled tasks. |
| `Install-SDS-Task.ps1` | Saves settings and registers the intake + sweep tasks. |
| `Report-SDS-Duplicates.ps1` | Read-only list of compounds that exist twice (old name + CAS name). |
| `Run-SDS-Bot.cmd` | Double-click runner (manual). |
| `sds-bot.config.example.json` | Template for `LibraryRoot`, `ResponsesXlsx`, `ExtraInbox`, and the `Email` block. Copy it to `sds-bot.config.json` (gitignored). |
| `SDS_Requests.sample.csv` | Header-only fallback request CSV. |
| `%LOCALAPPDATA%\SDS-Bot\watch.json`, `watch.log` | Intake bookkeeping and log (kept local, not synced). |
| `README.md` | This file. |

## License

MIT. See [`LICENSE`](LICENSE).
