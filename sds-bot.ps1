<#
  sds-bot.ps1
  Reads SDS requests (Microsoft Forms responses workbook, CSV, or JSON files dropped by a
  Power Automate flow), resolves the CAS number, downloads an SDS (vendor first, any supplier
  second), and files it into the A-C / D-I / J-P / Q-Z folders under the shared Box folder.

  Run manually:   powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1
  Dry run:        powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -DryRun
  Forms workbook: powershell -NoProfile -ExecutionPolicy Bypass -File .\sds-bot.ps1 -ResponsesXlsx "C:\path\SDS Requests.xlsx"
#>
[CmdletBinding()]
param(
    [string]$Root = '',
    [string]$ResponsesXlsx = '',
    [string]$ExtraInbox = '',
    [switch]$IncludeFailed,
    [switch]$DryRun,
    [switch]$NoEmail
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'SdsConfig.ps1')
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$ProgressPreference = 'SilentlyContinue'
$script:StartTime = Get-Date
$script:WbModified = $null

# Single instance: the 5-minute watcher and the monthly sweep must never run at the same time.
$script:InstanceMutex = New-Object System.Threading.Mutex($false, 'Local\SDS-Bot-Instance')
$haveLock = $false
try { $haveLock = $script:InstanceMutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $haveLock = $true }
if (-not $haveLock) { Write-Host 'Another SDS bot run is already in progress - exiting.'; exit 0 }
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0 Safari/537.36'

# Optional settings file next to this script:
#   {"LibraryRoot":"C:\\...\\Safety Data Sheets",
#    "ResponsesXlsx":"C:\\...\\SDS Creator.xlsx","ExtraInbox":"C:\\...\\SDS Requests\\inbox"}
$ConfigFile = Join-Path $PSScriptRoot 'sds-bot.config.json'
if (Test-Path -LiteralPath $ConfigFile) {
    try {
        $cfg = Get-Content -LiteralPath $ConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if (-not $ResponsesXlsx -and $cfg.ResponsesXlsx) { $ResponsesXlsx = [string]$cfg.ResponsesXlsx }
        if (-not $ExtraInbox -and $cfg.ExtraInbox) { $ExtraInbox = [string]$cfg.ExtraInbox }
    } catch { Write-Warning "Could not read $ConfigFile" }
}

# -Root wins, then LibraryRoot in the config, then one Box library found under %USERPROFILE%.
# Stops with a clear message rather than filing into a folder that is not the library.
$Root = Resolve-SdsLibrary -Root $Root -Config $cfg

# Requester email. Mode is one of:
#   outbox   copy the finished PDF into $EmailOutbox and let a Power Automate flow mail it
#            (works with the new Outlook, needs no mail profile, never shows a prompt)
#   outlook  send straight from classic Outlook via COM (new Outlook has no COM; may prompt)
#   off      no email
$EmailMode = 'outbox'
$EmailOutbox = ''
if ($cfg -and $cfg.Email) {
    if ($cfg.Email.Mode) { $EmailMode = ([string]$cfg.Email.Mode).ToLower() }
    if ($cfg.Email.Outbox) { $EmailOutbox = [string]$cfg.Email.Outbox }
}
if ($NoEmail -or $DryRun) { $EmailMode = 'off' }

$InfoDir      = Join-Path $Root 'SDS Creator Info'
$RequestDir   = Join-Path $InfoDir 'Requests'
$InboxDir     = Join-Path $RequestDir 'inbox'
$ProcessedDir = Join-Path $RequestDir 'processed'
$FailedDir    = Join-Path $RequestDir 'failed'
$RequestCsv   = Join-Path $RequestDir 'SDS_Requests.csv'
$LogDir       = Join-Path $InfoDir 'Logs'
$LogCsv       = Join-Path $LogDir 'SDS_Log.csv'
$RunLogCsv    = Join-Path $LogDir 'SDS_RunLog.csv'
$ReviewDir    = Join-Path $InfoDir 'Needs review'
$Buckets      = @('A-C', 'D-I', 'J-P', 'Q-Z')
$TempDir      = Join-Path $env:TEMP 'sds-bot'

foreach ($d in @($Root, $InfoDir, $RequestDir, $InboxDir, $ProcessedDir, $FailedDir, $LogDir, $ReviewDir, $TempDir)) {
    New-Item -ItemType Directory -Force -Path $d | Out-Null
}

# --------------------------------------------------------------------------- helpers
function NormComp([string]$s) { if (-not $s) { return '' }; return ($s -replace '[^a-zA-Z0-9]', '').ToLower() }

function CleanName([string]$n) {
    if (-not $n) { return '' }
    $n = $n -replace '[\u00AE\u2122]', ''
    $n = $n -replace '\s*[\u2265\u2264<>]\s*\d+(\.\d+)?.*$', ''
    $n = $n -replace ',\s*(Packaging|Size)\s*=.*$', ''
    $n = $n -replace ',\s*\d+(\.\d+)?\s*%?\s*$', ''
    $n = $n -replace '\s+', ' '
    return $n.Trim(' ', ',', '-', '.')
}
function NameVariants([string]$n) {
    if (-not $n) { return @() }
    $v = @($n.Trim())
    $c = CleanName $n
    if ($c -and $c -ne $n) { $v += $c }
    $first = ($n -split ',')[0].Trim()
    if ($first -and $v -notcontains $first) { $v += $first }
    return @($v | Select-Object -Unique)
}

# prefix-aware grouping key (ignores N-/O-/numeric locants, D/L, cis/trans, o/m/p, greek, stereo parens)
function Key([string]$n) {
    $s = $n.Trim()
    for ($i = 0; $i -lt 10; $i++) {
        $o = $s
        $s = $s -replace "^\(\s*(?:[RSEZrasezdl]|[+\u2212\-]|\d|,|'|\s)+\s*\)\s*[-\u2013]?\s*", ''
        $s = $s -replace "^[NOSP](?:[,'\u2019]?[NOSP])*[-\u2013,'\u2019]+\s*", ''
        $s = $s -replace "^\d+(?:[,'\u2019]\d+)*[-\u2013,'\u2019]*\s*", ''
        $s = $s -replace "^(?:DL|D|L|dl|d|l|cis|trans|o|m|p|alpha|beta|gamma|delta|Alpha|Beta|Gamma|Delta)[-\u2013]\s*", ''
        $s = $s -replace "^[-\u2013,;:'\u2019\s]+", ''
        if ($s -eq $o) { break }
    }
    $s = $s.Trim()
    if (-not $s) { $s = $n }
    return $s
}
function Bucket([string]$k) {
    $m = [regex]::Match($k, '[A-Za-z]')
    if (-not $m.Success) { return 'A-C' }
    $L = $m.Value.ToUpper()
    if ($L -le 'C') { return 'A-C' } elseif ($L -le 'I') { return 'D-I' } elseif ($L -le 'P') { return 'J-P' } else { return 'Q-Z' }
}
function San([string]$s) {
    $s = $s -replace '[\\/:*?"<>|]', '-'
    $s = $s -replace '\s+', ' '
    return $s.Trim(' ', '.', '-')
}
# "<name> (<CAS>)" without repeating a CAS the name already carries. A request whose name is
# empty, or already typed as "Acetone (67-64-1)", used to become "Acetone (67-64-1) (67-64-1)".
function CasLabel([string]$label, [string]$cas) {
    $t = San $label
    if (-not $cas) { return $t }
    if (-not $t) { return $cas }
    if ($t -eq $cas) { return $cas }
    if ($t -match ('\(' + [regex]::Escape($cas) + '\)\s*$')) { return $t }
    return "$t ($cas)"
}

function Get-Prop($obj, [string[]]$names) {
    foreach ($n in $names) {
        $p = $obj.PSObject.Properties | Where-Object { $_.Name -eq $n } | Select-Object -First 1
        if ($p -and "$($p.Value)".Trim()) { return "$($p.Value)".Trim() }
    }
    return ''
}

# Read the first worksheet of an .xlsx without Excel (pure Open XML). Returns one object per
# non-empty data row, using row 1 as headers. Works on Forms response workbooks and avoids
# COM/Excel being installed, busy, or showing a dialog.
function Read-XlsxRows([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $shared = New-Object System.Collections.Generic.List[string]
        $se = $zip.GetEntry('xl/sharedStrings.xml')
        if ($se) {
            $xd = New-Object Xml.XmlDocument
            $st = $se.Open()
            try { $xd.Load($st) } finally { $st.Close() }
            foreach ($si in $xd.SelectNodes("//*[local-name()='si']")) {
                $sb = New-Object Text.StringBuilder
                foreach ($t in $si.SelectNodes(".//*[local-name()='t']")) { [void]$sb.Append($t.InnerText) }
                $shared.Add($sb.ToString())
            }
        }

        $sheet = $zip.Entries | Where-Object { $_.FullName -match '^xl/worksheets/sheet\d+\.xml$' } |
            Sort-Object FullName | Select-Object -First 1
        if (-not $sheet) { throw "no worksheet found in $path" }

        $doc = New-Object Xml.XmlDocument
        $st = $sheet.Open()
        try { $doc.Load($st) } finally { $st.Close() }

        $rows = @()
        foreach ($r in $doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $cells = @{}
            $max = 0
            foreach ($c in $r.SelectNodes("./*[local-name()='c']")) {
                $ref = [string]$c.GetAttribute('r')
                $col = 0
                if ($ref) {
                    $letters = ($ref -replace '[^A-Za-z]', '')
                    foreach ($ch in $letters.ToUpper().ToCharArray()) { $col = $col * 26 + ([int][char]$ch - 64) }
                } else { $col = $max + 1 }
                if ($col -gt $max) { $max = $col }

                $type = [string]$c.GetAttribute('t')
                $val = ''
                if ($type -eq 's') {
                    $v = $c.SelectSingleNode("./*[local-name()='v']")
                    if ($v) {
                        $idx = 0
                        if ([int]::TryParse($v.InnerText, [ref]$idx) -and $idx -ge 0 -and $idx -lt $shared.Count) { $val = $shared[$idx] }
                    }
                } elseif ($type -eq 'inlineStr') {
                    $sb = New-Object Text.StringBuilder
                    foreach ($t in $c.SelectNodes(".//*[local-name()='t']")) { [void]$sb.Append($t.InnerText) }
                    $val = $sb.ToString()
                } else {
                    $v = $c.SelectSingleNode("./*[local-name()='v']")
                    if ($v) { $val = $v.InnerText }
                }
                $cells[$col] = $val
            }
            $arr = New-Object object[] $max
            for ($i = 1; $i -le $max; $i++) { $arr[$i - 1] = $(if ($cells.ContainsKey($i)) { [string]$cells[$i] } else { '' }) }
            $rows += , $arr
        }

        if ($rows.Count -eq 0) { return @() }
        $headers = @($rows[0] | ForEach-Object { ([string]$_).Trim() })
        $out = @()
        for ($i = 1; $i -lt $rows.Count; $i++) {
            $vals = [ordered]@{}
            $any = $false
            for ($c = 0; $c -lt $headers.Count; $c++) {
                $h = $headers[$c]
                if (-not $h -or $vals.Contains($h)) { continue }
                $v = if ($c -lt $rows[$i].Count) { ([string]$rows[$i][$c]).Trim() } else { '' }
                $vals[$h] = $v
                if ($v) { $any = $true }
            }
            if ($any) { $out += [pscustomobject]$vals }
        }
        return $out
    } finally { $zip.Dispose() }
}

# Read the first worksheet of an .xlsx (Microsoft Forms "Open in Excel" workbook) into objects.
# Read-only and silent; Excel is closed again afterwards.
function Read-ExcelRows([string]$path) {
    $xl = $null; $wb = $null
    try {
        $xl = New-Object -ComObject Excel.Application
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $wb = $xl.Workbooks.Open($path, 0, $true)
        $ws = $wb.Worksheets.Item(1)
        $data = $ws.UsedRange.Value2
        if ($null -eq $data) { return @() }
        $rLo = $data.GetLowerBound(0); $rHi = $data.GetUpperBound(0)
        $cLo = $data.GetLowerBound(1); $cHi = $data.GetUpperBound(1)
        $headers = @()
        for ($c = $cLo; $c -le $cHi; $c++) {
            $h = [string]$data.GetValue($rLo, $c)
            $headers += $h.Trim()
        }
        $out = @()
        for ($r = $rLo + 1; $r -le $rHi; $r++) {
            $vals = [ordered]@{}
            for ($c = $cLo; $c -le $cHi; $c++) {
                $v = $data.GetValue($r, $c)
                if ($null -ne $v) { $vals[$headers[$c - $cLo]] = ([string]$v).Trim() }
            }
            if ($vals.Count) { $out += [pscustomobject]$vals }
        }
        return $out
    } finally {
        if ($wb) { $wb.Close($false) }
        if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# Three answers, because "PubChem says no" and "PubChem did not answer" must not be treated
# alike: PubChem 503s and throttles a lot, and dropping a CAS the requester typed because of a
# transient error loses the whole request.
#   'yes'     - PubChem knows this CAS
#   'no'      - PubChem answered and has no such compound
#   'unknown' - network error, timeout, 429/5xx: the CAS itself is still perfectly usable
function Test-PubChemCas([string]$cas) {
    try {
        $r = Invoke-RestMethod -Uri ("https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/" + [uri]::EscapeDataString($cas) + "/cids/JSON") -UserAgent $UA -TimeoutSec 20
        if ($r.IdentifierList.CID) { return 'yes' }
        return 'no'
    } catch {
        $m = "$($_.Exception.Message)"
        if ($m -match '\b404\b' -or $m -match 'NotFound' -or $m -match 'No CID') { return 'no' }
        return 'unknown'
    }
}
function CasFromName([string]$n) {
    try {
        $r = Invoke-RestMethod -Uri ("https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/" + [uri]::EscapeDataString($n) + "/synonyms/JSON") -UserAgent $UA -TimeoutSec 20
        $syn = @($r.InformationList.Information[0].Synonym)
        return @($syn | Where-Object { $_ -match '^\d{2,7}-\d{2}-\d$' } | Select-Object -Unique)
    } catch {}
    return @()
}
# Returns an ordered list of CAS candidates. PubChem lists several CAS numbers for one compound
# and the first is not always the one suppliers publish SDS under (e.g. ibuprofen returns
# 58560-75-1 before 15687-27-1), so the caller tries them in order until an SDS is found.
function ResolveCasList([string]$name, [string]$cas) {
    if ($cas -and $cas -match '^\d{2,7}-\d{2}-\d$') {
        # Only a definite "no such compound" rejects the requester's CAS. If PubChem is
        # unreachable the CAS is still the best thing we have; the download step will decide.
        if ((Test-PubChemCas $cas) -ne 'no') { return @($cas) }
        return @()
    }
    $all = New-Object System.Collections.Generic.List[string]
    foreach ($n in (NameVariants $name)) {
        foreach ($c in (CasFromName $n)) { if (-not $all.Contains($c)) { $all.Add($c) } }
        if ($all.Count -ge 4) { break }
        Start-Sleep -Milliseconds 200
    }
    return @($all | Select-Object -First 6)
}

function Get-CsRows([string]$cas) {
    $body = @{
        IsContains = 'false'; IncludeSynonyms = 'true'; SearchSdsServer = 'false'
        Criteria = @("cas|$cas"); HostName = 'sfs website'; Bee = 'stevia'
        Action = 'search'; SearchUrl = ''; ResultColumns = @('revision_date')
    } | ConvertTo-Json -Compress -Depth 5
    try {
        $r = Invoke-RestMethod -Uri 'https://chemicalsafety.com/sds1/sds_retriever.php?action=search' -Method Post -Body $body -ContentType 'application/json' -UserAgent $UA -TimeoutSec 30
        $cols = @($r.cols | ForEach-Object { $_.name })
        $ui = [array]::IndexOf($cols, 'HTTPMSDSREF'); $mi = [array]::IndexOf($cols, 'MANUFACT'); $ci = [array]::IndexOf($cols, 'CAS')
        if ($ui -lt 0) { return @() }
        $rows = @($r.rows | Where-Object { $_[$ui] -match '^http.+\.pdf$' })
        return @($rows | ForEach-Object {
                [pscustomobject]@{ Url = "$($_[$ui])"; Mfg = "$($_[$mi])"; Cas = "$($_[$ci])" }
            })
    } catch { return @() }
}

# A real SDS is tens of kilobytes. A %PDF header on a few hundred bytes is a stub or an error
# page, and filing that - then emailing it to a requester - is worse than trying the next source.
$MinPdfBytes = 5000

function Try-Save([string]$url, [string]$file) {
    try {
        $r = Invoke-WebRequest -Uri $url -UserAgent $UA -TimeoutSec 20 -UseBasicParsing
        $b = $r.Content
        if ($b -is [string]) { $b = [Text.Encoding]::GetEncoding(28591).GetBytes($b) }
        if ($b.Length -ge $MinPdfBytes -and $b[0] -eq 0x25 -and $b[1] -eq 0x50 -and $b[2] -eq 0x44 -and $b[3] -eq 0x46) {
            [IO.File]::WriteAllBytes($file, $b)
            return $true
        }
    } catch {}
    return $false
}

function Download-Sds([string]$cas, [string]$vendor) {
    $hits = Get-CsRows $cas
    $vn = NormComp $vendor
    $i = 0
    $scored = foreach ($h in $hits) {
        $i++
        $mn = NormComp $h.Mfg
        $match = [bool]($vn -and $mn -and ($mn.Contains($vn) -or $vn.Contains($mn)))
        # hosts that block automated downloads / are slow
        $slow = $h.Url -match 'sigmaaldrich|thermofisher|fishersci|angenechemical|combi-blocks|tcichemicals|aksci|ambeed'
        # isotope-labelled / reference-standard products: same CAS, wrong substance for our purposes
        $std = "$($h.Mfg) $($h.Url)" -match 'isotope|\bcil\b|lgc|usp|labeled|labelled|13c|15n|deuter|reference standard|analytical standard|-standard-'
        $score = ([int](-not $match)) * 10 + ([int]$std) * 20 + ([int]$slow) * 30
        [pscustomobject]@{ Url = $h.Url; Mfg = $h.Mfg; Match = $match; Score = $score; Idx = $i }
    }
    $ordered = @($scored | Sort-Object Score, Idx)
    $tmp = Join-Path $TempDir ("$cas-" + [guid]::NewGuid().ToString('N') + '.pdf')
    foreach ($h in $ordered) {
        if (Try-Save $h.Url $tmp) {
            return [pscustomobject]@{ Ok = $true; Temp = $tmp; Source = $h.Mfg; Url = $h.Url; Matched = [bool]$h.Match }
        }
        Start-Sleep -Milliseconds 200
    }
    # ChemBlink fallback
    try {
        $page = Invoke-WebRequest -Uri "https://www.chemblink.com/MSDS/${cas}MSDS.htm" -UserAgent $UA -TimeoutSec 20 -UseBasicParsing
        $ms = [regex]::Matches($page.Content, 'href=["'']([^"'']*MSDSFiles[^"'']*\.pdf)["'']')
        foreach ($m in $ms) {
            $u = $m.Groups[1].Value
            if ($u -notmatch '^http') { $u = 'https://www.chemblink.com' + $u }
            if (Try-Save $u $tmp) {
                return [pscustomobject]@{ Ok = $true; Temp = $tmp; Source = 'ChemBlink'; Url = $u; Matched = $false }
            }
        }
    } catch {}
    return [pscustomobject]@{ Ok = $false; Temp = $null; Source = ''; Url = ''; Matched = $false }
}

function Write-Log($rec) {
    [pscustomobject][ordered]@{
        Timestamp     = (Get-Date).ToString('s')
        Name          = $rec.Name
        CAS           = $rec.CAS
        Vendor        = $rec.Vendor
        Status        = $rec.Status
        Source        = $rec.Source
        MatchedVendor = $rec.MatchedVendor
        Url           = $rec.Url
        File          = $rec.File
        Note          = $rec.Note
        Request       = $rec.Request
        RequestId     = $rec.RequestId
        RequestedBy   = $rec.RequestedBy
        Emailed       = $rec.Emailed
    } | Export-Csv -LiteralPath $LogCsv -NoTypeInformation -Encoding UTF8 -Append
}

# --------------------------------------------------------------------------- requester email
function Test-EmailAddress([string]$s) {
    if (-not $s) { return $false }
    $s = $s.Trim()
    if ($s -eq 'null' -or $s -eq 'false') { return $false }
    return [bool]($s -match '^[^@\s,;]+@[^@\s,;]+\.[A-Za-z]{2,}$')
}

# Returns 'queued' | 'sent' | 'off' | 'no-address' | 'failed: ...'. Never throws: a mail
# problem must not stop a request from being filed.
function Queue-SdsEmail([string]$pdf, [string]$label, [string]$cas, [string]$to) {
    if ($EmailMode -eq 'off') { return 'off' }
    if (-not (Test-EmailAddress $to)) { return 'no-address' }
    if (-not $pdf -or -not (Test-Path -LiteralPath $pdf)) { return 'failed: no pdf on disk' }
    $to = $to.Trim()

    if ($EmailMode -eq 'outlook') {
        try {
            $ol = New-Object -ComObject Outlook.Application
            $mail = $ol.CreateItem(0)
            $mail.To = $to
            $mail.Subject = "SDS: $label"
            $mail.Body = "The safety data sheet you requested is attached.`r`n`r`n$label`r`n`r`nFiled in the shared SDS library (Box)."
            $null = $mail.Attachments.Add($pdf)
            $mail.Send()
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($mail)
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ol)
            return 'sent'
        } catch {
            return "failed: $($_.Exception.Message)"
        }
    }

    # outbox: the staging name is "<label>__<address>.pdf"; the flow splits on "__".
    try {
        New-Item -ItemType Directory -Force -Path $EmailOutbox | Out-Null
        $stage = Join-Path $EmailOutbox ((CasLabel $label $cas) + '__' + $to + '.pdf')
        Copy-Item -LiteralPath $pdf -Destination $stage -Force
        return 'queued'
    } catch {
        return "failed: $($_.Exception.Message)"
    }
}

# --------------------------------------------------------------------------- index existing PDFs
# Two indexes, because the older half of the library predates the "Name (CAS).pdf" convention:
#   $existingIndex  CAS -> file     for CAS-named PDFs (the normal duplicate check)
#   $nameIndex      name -> file    CAS-less legacy PDFs only, so a request for a compound that
#                                   is already on hand does not add a second copy beside it
# The name index uses NormComp, not Key: locants have to count, or a request for
# 3-aminobenzophenone would match the 2- isomer.
$existingIndex = @{}
$nameIndex = @{}
Get-ChildItem -LiteralPath $Root -Recurse -File -Filter *.pdf -ErrorAction SilentlyContinue | ForEach-Object {
    if ($_.BaseName -match '\((\d{2,7}-\d{2}-\d)\)\s*$') {
        $c = $Matches[1]
        if (-not $existingIndex.ContainsKey($c)) { $existingIndex[$c] = $_.FullName }
    } else {
        $k = NormComp $_.BaseName
        if ($k -and -not $nameIndex.ContainsKey($k)) { $nameIndex[$k] = $_.FullName }
    }
}

$doneCas = @{}
$doneRequestId = @{}
$logFileFor = @{}      # CAS -> path from the log, for a "found" file that is not in the CAS index
$logStale = 0
if (Test-Path -LiteralPath $LogCsv) {
    Import-Csv -LiteralPath $LogCsv -Encoding UTF8 | ForEach-Object {
        # A "found" row only counts if the PDF is still there. Files get deleted by hand
        # (or moved in Box web) while the log keeps saying found, which used to make every
        # later request for that CAS report "duplicate" and never restore the file.
        $onDisk = $existingIndex.ContainsKey([string]$_.CAS) -or
                  ($_.File -and (Test-Path -LiteralPath $_.File))
        if ($_.CAS -and ($_.Status -like 'found*' -or $_.Status -eq 'duplicate')) {
            if ($onDisk) {
                $doneCas[$_.CAS] = $true
                # remember the path: the file may since have been renamed without its CAS
                if (-not $existingIndex.ContainsKey([string]$_.CAS)) { $logFileFor[[string]$_.CAS] = [string]$_.File }
            } else { $logStale++ }
        }
        if ($_.RequestId -and ($_.Status -like 'found*' -or $_.Status -eq 'duplicate')) {
            $doneRequestId["$($_.RequestId)"] = $true
        }
    }
}
if ($logStale -gt 0) {
    Write-Host "Log has $logStale 'found' row(s) whose PDF is gone - those CAS numbers will be re-downloaded."
}

# --------------------------------------------------------------------------- load requests
$requests = New-Object System.Collections.Generic.List[object]

# optional stand-alone request list
if (Test-Path -LiteralPath $RequestCsv) {
    Import-Csv -LiteralPath $RequestCsv -Encoding UTF8 | ForEach-Object {
        $requests.Add([pscustomobject]@{
                Name        = (Get-Prop $_ @('Name', 'Chemical', 'ChemicalName', 'Chemical Name'))
                CAS         = (Get-Prop $_ @('CAS', 'CAS Number', 'CASNumber', 'CAS#', 'CAS No'))
                Vendor      = (Get-Prop $_ @('Vendor', 'Supplier', 'Manufacturer'))
                RequestedBy = (Get-Prop $_ @('RequestedBy', 'Requested By', 'Requester'))
                Source      = 'csv'
                File        = $RequestCsv
                RequestId   = ''
            })
    }
}

# Microsoft Forms responses workbook (OneDrive-synced or copied into the Requests folder). No Power Automate needed.
if (-not $ResponsesXlsx) {
    $auto = Join-Path $RequestDir 'SDS_Responses.xlsx'
    if (Test-Path -LiteralPath $auto) { $ResponsesXlsx = $auto }
}
if ($ResponsesXlsx) {
    if (Test-Path -LiteralPath $ResponsesXlsx) {
        $script:WbModified = (Get-Item -LiteralPath $ResponsesXlsx).LastWriteTime
        try {
            $rows = @()
            try {
                $rows = @(Read-XlsxRows $ResponsesXlsx)
            } catch {
                Write-Warning "Workbook XML read failed ($($_.Exception.Message)); falling back to Excel."
                $rows = @(Read-ExcelRows $ResponsesXlsx)
            }
            Write-Host ("Forms workbook: {0}  ({1} response row(s), last written {2})" -f $ResponsesXlsx, $rows.Count, $script:WbModified)
            $wbAge = [int]((Get-Date) - $script:WbModified).TotalDays
            if ($wbAge -ge 30) {
                Write-Warning ("Forms workbook has not been written in {0} day(s). Microsoft Forms only refreshes this file when it is opened in Excel for the web, so new responses may be missing - consider the Power Automate inbox (see README)." -f $wbAge)
            }
            if ($rows.Count) {
                # Map columns by keyword so Forms' own wording ("Chemical compound name?", "Vendor/supplier?") works.
                $headers = @($rows[0].PSObject.Properties.Name)
                function Pick-Col([string[]]$patterns, [string]$fallback = '') {
                    foreach ($pat in $patterns) {
                        foreach ($h in $headers) {
                            if (($h -replace '[^A-Za-z0-9]', '').ToLower() -match $pat) { return $h }
                        }
                    }
                    return $fallback
                }
                $hId = Pick-Col @('^id$', 'responseid')
                $hNm = Pick-Col @('chemical', 'compound', 'substance')
                if (-not $hNm) { $hNm = Pick-Col @('^name$') }
                $hCas = Pick-Col @('cas')
                $hVen = Pick-Col @('vendor', 'supplier', 'manufacturer')
                $hBy = Pick-Col @('requestedby', 'requester')
                if (-not $hBy) { $hBy = Pick-Col @('email') }
                if (-not $hBy) { $hBy = Pick-Col @('^name$') }
                Write-Host ("  columns: name='{0}' CAS='{1}' vendor='{2}' by='{3}' id='{4}'" -f $hNm, $hCas, $hVen, $hBy, $hId)
            } else {
                Write-Host "  (no response rows - see README: Forms only syncs the workbook when it is opened in Excel for the web)"
            }
            foreach ($row in $rows) {
                $rid = if ($hId) { "$($row.$hId)".Trim() } else { '' }
                $nm = if ($hNm) { "$($row.$hNm)".Trim() } else { '' }
                $c = if ($hCas) { "$($row.$hCas)".Trim() } else { '' }
                if (-not $nm -and -not $c) { continue }
                if ($rid -and $doneRequestId.ContainsKey($rid)) { continue }
                $requests.Add([pscustomobject]@{
                        Name        = $nm
                        CAS         = $c
                        Vendor      = $(if ($hVen) { "$($row.$hVen)".Trim() } else { '' })
                        RequestedBy = $(if ($hBy) { "$($row.$hBy)".Trim() } else { '' })
                        Source      = 'forms'
                        File        = $ResponsesXlsx
                        RequestId   = $rid
                    })
            }
        } catch {
            Write-Warning "Could not read Forms workbook '$ResponsesXlsx': $($_.Exception.Message)"
        }
    } else {
        Write-Warning "Forms workbook not found: $ResponsesXlsx"
    }
}

# Requests dropped as files: "SDS Creator Info\Requests\inbox", plus an optional second inbox (e.g. a
# OneDrive folder written by a Power Automate flow, which syncs instantly).
$inboxDirs = @($InboxDir)
if (-not $ExtraInbox -and $ResponsesXlsx) {
    $guess = Join-Path (Split-Path $ResponsesXlsx -Parent) 'SDS Requests\inbox'
    if (Test-Path -LiteralPath $guess) { $ExtraInbox = $guess }
}
if ($ExtraInbox -and (Test-Path -LiteralPath $ExtraInbox) -and ($inboxDirs -notcontains $ExtraInbox)) {
    $inboxDirs += $ExtraInbox
    Write-Host "Extra inbox: $ExtraInbox"
}
if (-not $EmailOutbox -and $ExtraInbox) {
    $EmailOutbox = Join-Path (Split-Path $ExtraInbox -Parent) 'outbox'
}
if ($EmailMode -ne 'off') { Write-Host "Requester email: $EmailMode -> $EmailOutbox" }
if ($IncludeFailed) {
    $pending = @(Get-ChildItem -LiteralPath $FailedDir -Recurse -File -ErrorAction SilentlyContinue)
    if ($pending.Count) {
        $inboxDirs += $FailedDir
        Write-Host "Retrying $($pending.Count) previously failed request file(s)"
    }
}

function Get-FileRequests($f) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($f.Extension -eq '.json') {
        $data = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($d in @($data)) {
            $list.Add([pscustomobject]@{
                    Name        = (Get-Prop $d @('Name', 'Chemical', 'ChemicalName', 'Chemical Name'))
                    CAS         = (Get-Prop $d @('CAS', 'CAS Number', 'CASNumber', 'CAS#', 'CAS No'))
                    Vendor      = (Get-Prop $d @('Vendor', 'Supplier', 'Manufacturer'))
                    RequestedBy = (Get-Prop $d @('RequestedBy', 'Requested By', 'Requester'))
                    Source      = 'form'
                    File        = $f.FullName
                    RequestId   = (Get-Prop $d @('ID', 'ResponseId', 'Response ID'))
                })
        }
    } elseif ($f.Extension -eq '.csv') {
        Import-Csv -LiteralPath $f.FullName -Encoding UTF8 | ForEach-Object {
            $list.Add([pscustomobject]@{
                    Name        = (Get-Prop $_ @('Name', 'Chemical', 'ChemicalName', 'Chemical Name'))
                    CAS         = (Get-Prop $_ @('CAS', 'CAS Number', 'CASNumber', 'CAS#', 'CAS No'))
                    Vendor      = (Get-Prop $_ @('Vendor', 'Supplier', 'Manufacturer'))
                    RequestedBy = (Get-Prop $_ @('RequestedBy', 'Requested By', 'Requester'))
                    Source      = 'form'
                    File        = $f.FullName
                    RequestId   = (Get-Prop $_ @('ID', 'ResponseId', 'Response ID'))
                })
        }
    } else {
        $line = (Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8).Trim()
        if ($line) {
            $parts = $line -split '\s*[|\t]\s*'
            $list.Add([pscustomobject]@{
                    Name        = $(if ($parts.Count -gt 0) { $parts[0] } else { '' })
                    CAS         = $(if ($parts.Count -gt 1) { $parts[1] } else { '' })
                    Vendor      = $(if ($parts.Count -gt 2) { $parts[2] } else { '' })
                    RequestedBy = $(if ($parts.Count -gt 3) { $parts[3] } else { '' })
                    Source      = 'form'
                    File        = $f.FullName
                    RequestId   = ''
                })
        }
    }
    return $list
}

$inboxFiles = @()
$WaitingSeconds = 5      # a file this fresh may still be half-written by OneDrive/Power Automate
$AbandonSeconds = 600    # still empty after ten minutes: park it for a person, do not keep rereading
foreach ($dir in $inboxDirs) {
    $files = @(Get-ChildItem -LiteralPath $dir -File -Recurse:($dir -eq $FailedDir) -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -in '.json', '.csv', '.txt' })
    foreach ($f in $files) {
        $age = ((Get-Date) - $f.LastWriteTime).TotalSeconds
        $got = 0
        if ($f.Length -gt 0 -and $age -ge $WaitingSeconds) {
            try {
                foreach ($r in (Get-FileRequests $f)) { $requests.Add($r); $got++ }
            } catch {
                Write-Warning "Could not read request file $($f.Name): $($_.Exception.Message)"
                # park unreadable files so the watcher does not retry them every few minutes
                if (-not $DryRun) {
                    $bad = Join-Path (Join-Path $FailedDir 'unreadable') ($f.Name + '.bad')
                    New-Item -ItemType Directory -Force -Path (Split-Path $bad -Parent) | Out-Null
                    Move-Item -LiteralPath $f.FullName -Destination $bad -Force -ErrorAction SilentlyContinue
                }
                continue
            }
        }
        # A file we could not get a single request out of is never archived as processed: an
        # empty or half-written .txt used to land in processed\ and vanish without a log row.
        if ($got -eq 0) {
            if ($age -ge $AbandonSeconds -and -not $DryRun) {
                $bad = Join-Path (Join-Path $FailedDir 'unreadable') ($f.Name + '.empty')
                New-Item -ItemType Directory -Force -Path (Split-Path $bad -Parent) | Out-Null
                Move-Item -LiteralPath $f.FullName -Destination $bad -Force -ErrorAction SilentlyContinue
                Write-Warning "Request file $($f.Name) held no request after $([int]$age) s - moved to the unreadable folder"
            } else {
                Write-Host ("  waiting:   {0} (empty, or written {1:N0} s ago)" -f $f.Name, $age)
            }
            continue
        }
        $inboxFiles += $f
    }
}

Write-Host "Requests found: $($requests.Count)  (existing PDFs: $($existingIndex.Count) CAS-indexed)"

# --------------------------------------------------------------------------- process
$seen = @{}          # key -> @{ File; Cas } produced by this run, or $null if it produced none
$summary = [ordered]@{}
$failedFiles = @{}

foreach ($req in $requests) {
    $name = ($req.Name).Trim()
    $cas = ($req.CAS).Trim()
    $vendor = ($req.Vendor).Trim()
    if (-not $name -and -not $cas) { continue }
    $label = if ($name) { $name } else { $cas }

    $key = if ($cas) { $cas } else { ($name.ToLower() -replace '\s+', ' ') }
    if ($seen.ContainsKey($key)) {
        # The same chemical twice in one batch (two people submitting together). Every
        # requester gets a copy, so answer this one from the file the first request produced.
        $prev = $seen[$key]
        $em = ''
        if ($prev -and $prev.File) { $em = Queue-SdsEmail $prev.File $label $prev.Cas $req.RequestedBy }
        $note = if ($prev -and $prev.File) { 'already handled in this run' } else { 'earlier request in this run produced no file' }
        Write-Log @{ Name = $name; CAS = $(if ($prev) { $prev.Cas } else { $cas }); Vendor = $vendor; Status = 'duplicate'; Source = ''; MatchedVendor = ''; Url = ''; File = $(if ($prev) { $prev.File } else { '' }); Note = $note; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = $em }
        if ($em -eq 'queued' -or $em -eq 'sent') { $summary['emailed'] = 1 + [int]$summary['emailed'] }
        $summary['duplicate'] = 1 + [int]$summary['duplicate']
        Write-Host "  [duplicate] $name ($cas)  mail=$em (same batch)"; continue
    }
    $seen[$key] = $null

    try {
        $candidates = @(ResolveCasList $name $cas)
        if (-not $candidates.Count) {
            Write-Log @{ Name = $name; CAS = $cas; Vendor = $vendor; Status = 'no CAS'; Source = ''; MatchedVendor = ''; Url = ''; File = ''; Note = 'could not resolve CAS from name/CAS'; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = '' }
            # keep the request file for the next sweep: an unresolved name is a retry, not a result
            if ($req.File) { $failedFiles[$req.File] = $true }
            $summary['no CAS'] = 1 + [int]$summary['no CAS']; Write-Host "  [no CAS]  $name"; continue
        }

        # Try each CAS candidate in order: an existing file wins, otherwise the first one with a
        # downloadable SDS wins. A name-only request therefore cannot land under a bad CAS.
        $cas = ''
        $dl = $null
        $dupNote = ''
        $tried = @()
        $nameKey = NormComp $name
        foreach ($cand in $candidates) {
            if ($doneCas.ContainsKey($cand)) { $cas = $cand; $dupNote = 'already in log'; break }
            if ($existingIndex.ContainsKey($cand)) { $cas = $cand; $dupNote = 'file already present'; break }
            if ($nameKey -and $nameIndex.ContainsKey($nameKey)) { $cas = $cand; $dupNote = 'matching file without a CAS in its name'; break }
            $tried += $cand
            $try = Download-Sds $cand $vendor
            if ($try.Ok) { $cas = $cand; $dl = $try; break }
            Start-Sleep -Milliseconds 150
        }

        if ($cas -and $dupNote) {
            # the file to email: CAS index first, then the path the log remembers, then a
            # legacy file matched by name (those have no CAS to index)
            $existingFile = $existingIndex[$cas]
            if (-not $existingFile) { $existingFile = $logFileFor[$cas] }
            if (-not $existingFile -and $nameKey) { $existingFile = $nameIndex[$nameKey] }
            if (-not $existingFile) { $dupNote = "$dupNote (no file on disk could be found for this CAS)" }
            if ($existingFile) { $seen[$key] = [pscustomobject]@{ File = $existingFile; Cas = $cas } }
            # already in the library: still send the requester their copy
            $em = Queue-SdsEmail $existingFile $label $cas $req.RequestedBy
            Write-Log @{ Name = $name; CAS = $cas; Vendor = $vendor; Status = 'duplicate'; Source = ''; MatchedVendor = ''; Url = ''; File = $existingFile; Note = $dupNote; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = $em }
            if ($em -eq 'queued' -or $em -eq 'sent') { $summary['emailed'] = 1 + [int]$summary['emailed'] }
            $summary['duplicate'] = 1 + [int]$summary['duplicate']; Write-Host "  [duplicate] $name ($cas)  mail=$em"; continue
        }
        if (-not $cas -or -not $dl) {
            $note = if ($tried.Count -gt 1) { "no downloadable SDS found (tried CAS " + ($tried -join ', ') + ")" } else { 'no downloadable SDS found' }
            Write-Log @{ Name = $name; CAS = $(if ($tried.Count) { $tried[0] } else { "" }); Vendor = $vendor; Status = 'missing'; Source = ''; MatchedVendor = ''; Url = ''; File = ''; Note = $note; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = '' }
            if ($req.File) { $failedFiles[$req.File] = $true }
            $summary['missing'] = 1 + [int]$summary['missing']; Write-Host "  [missing]  $name ($($tried -join ', '))"; continue        }

        $disp = if ($name) { $name } else { $cas }
        $bucket = Bucket (Key $disp)
        $dir = Join-Path $Root $bucket
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
        $dest = Join-Path $dir ((CasLabel $disp $cas) + '.pdf')

        if (Test-Path -LiteralPath $dest) {
            Remove-Item -LiteralPath $dl.Temp -ErrorAction SilentlyContinue
            $seen[$key] = [pscustomobject]@{ File = $dest; Cas = $cas }
            $em = Queue-SdsEmail $dest $label $cas $req.RequestedBy
            Write-Log @{ Name = $name; CAS = $cas; Vendor = $vendor; Status = 'duplicate'; Source = $dl.Source; MatchedVendor = $dl.Matched; Url = $dl.Url; File = $dest; Note = 'destination exists'; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = $em }
            if ($em -eq 'queued' -or $em -eq 'sent') { $summary['emailed'] = 1 + [int]$summary['emailed'] }
            $summary['duplicate'] = 1 + [int]$summary['duplicate']; Write-Host "  [duplicate] $name ($cas)  mail=$em"; continue
        }

        if ($DryRun) {
            Remove-Item -LiteralPath $dl.Temp -ErrorAction SilentlyContinue
            $status = 'would-add'
            $em = 'off'
        } else {
            Move-Item -LiteralPath $dl.Temp -Destination $dest
            $existingIndex[$cas] = $dest
            $doneCas[$cas] = $true
            $seen[$key] = [pscustomobject]@{ File = $dest; Cas = $cas }
            $status = if ($dl.Matched) { 'found (vendor)' } elseif ($vendor) { 'found (other vendor)' } else { 'found' }
            $em = Queue-SdsEmail $dest $label $cas $req.RequestedBy
        }

        if ($em -eq 'queued' -or $em -eq 'sent') { $summary['emailed'] = 1 + [int]$summary['emailed'] }
        Write-Log @{ Name = $name; CAS = $cas; Vendor = $vendor; Status = $status; Source = $dl.Source; MatchedVendor = $(if ($dl.Matched) { 'yes' } else { 'no' }); Url = $dl.Url; File = $dest; Note = ''; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = $em }
        $summary[$status] = 1 + [int]$summary[$status]
        Write-Host ("  [{0}] {1} ({2}) -> {3}\{4}  mail={5}" -f $status, $disp, $cas, $bucket, (Split-Path $dest -Leaf), $em)
    } catch {
        Write-Log @{ Name = $name; CAS = $cas; Vendor = $vendor; Status = 'error'; Source = ''; MatchedVendor = ''; Url = ''; File = ''; Note = $_.Exception.Message; Request = $req.Source; RequestId = $req.RequestId; RequestedBy = $req.RequestedBy; Emailed = '' }
        if ($req.File) { $failedFiles[$req.File] = $true }
        $summary['error'] = 1 + [int]$summary['error']; Write-Host "  [error]    $name : $($_.Exception.Message)"
    }
    Start-Sleep -Milliseconds 250
}

# --------------------------------------------------------------------------- archive inbox
if (-not $DryRun -and $inboxFiles.Count) {
    $ym = (Get-Date).ToString('yyyy-MM')
    foreach ($f in $inboxFiles) {
        $isFailed = $failedFiles.ContainsKey($f.FullName)
        # already sitting in the retry folder and still failing: leave it for the next full sweep
        if ($isFailed -and $f.FullName.StartsWith($FailedDir, 'OrdinalIgnoreCase')) { continue }
        $archiveRoot = if ($isFailed) { $FailedDir } else { $ProcessedDir }
        $arch = Join-Path $archiveRoot $ym
        New-Item -ItemType Directory -Force -Path $arch | Out-Null
        Move-Item -LiteralPath $f.FullName -Destination (Join-Path $arch $f.Name) -Force -ErrorAction SilentlyContinue
    }
}

Write-Host ""
Write-Host "Done. Summary:"
if ($summary.Count -eq 0) { Write-Host "  (nothing to do)" }
else { foreach ($k in $summary.Keys) { Write-Host ("  {0,-20} {1}" -f $k, $summary[$k]) } }
Write-Host "Log: $LogCsv"

# one row per run, so a silent run (0 requests) is still visible afterwards
$count = { param($k) [int]$summary[$k] }
[pscustomobject][ordered]@{
    Timestamp        = (Get-Date).ToString('s')
    Kind             = $(if ($DryRun) { 'dry-run' } else { 'run' })
    Requests         = $requests.Count
    InboxFiles       = $inboxFiles.Count
    Workbook         = $ResponsesXlsx
    WorkbookModified = $(if ($script:WbModified) { $script:WbModified.ToString('s') } else { '' })
    Found            = (& $count 'found')
    FoundVendor      = (& $count 'found (vendor)')
    FoundOther       = (& $count 'found (other vendor)')
    WouldAdd         = (& $count 'would-add')
    Duplicate        = (& $count 'duplicate')
    Missing          = (& $count 'missing')
    NoCas            = (& $count 'no CAS')
    Error            = (& $count 'error')
    DurationSec      = [math]::Round(((Get-Date) - $script:StartTime).TotalSeconds, 1)
} | Export-Csv -LiteralPath $RunLogCsv -NoTypeInformation -Encoding UTF8 -Append
