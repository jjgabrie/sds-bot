<#
  Report-SDS-Duplicates.ps1
  Finds compounds that are in the library twice: an old name-only PDF from 2018
  ("acetic acid.pdf") and the "Name (CAS).pdf" that the October CAS backfill added next to it.

  Read-only. It never moves or deletes a PDF. It writes a CSV report to
  "SDS Creator Info\Needs review" and prints a summary. Review the report, then delete the copies
  you do not want by hand - Box web is the easiest place to multi-select them.

  Run:
    powershell -NoProfile -ExecutionPolicy Bypass -File .\Report-SDS-Duplicates.ps1

  Options:
    -Root      the library folder (defaults to LibraryRoot in sds-bot.config.json, or the one
               Box library found under %USERPROFILE%\Box)
    -OutFile   write the CSV somewhere else
    -Open      open the CSV when it has been written
#>
[CmdletBinding()]
param(
    [string]$Root = '',
    [string]$OutFile = '',
    [switch]$Open
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'SdsConfig.ps1')
$Root = Resolve-SdsLibrary -Root $Root -Config (Get-SdsConfig (Join-Path $PSScriptRoot 'sds-bot.config.json'))
$casPattern = '\(\s*\d{2,7}-\d{2}-\d\s*\)\s*$'

if (-not $OutFile) {
    $dir = Join-Path $Root 'SDS Creator Info\Needs review'
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $OutFile = Join-Path $dir ("Duplicate compounds {0}.csv" -f (Get-Date -Format 'yyyy-MM-dd'))
}

$pdfs = @(Get-ChildItem -LiteralPath $Root -Recurse -File -Filter *.pdf -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -notlike '*SDS Creator Info*' })
if (-not $pdfs.Count) { throw "No PDFs found under $Root" }

function Norm([string]$s) { ($s -replace '[^a-zA-Z0-9]', '').ToLower() }
function Rel([string]$p) { $p.Substring($Root.TrimEnd('\').Length + 1) }

# group by the compound name with any trailing "(CAS)" removed, so "Acetic Acid (64-19-7).pdf"
# and "acetic acid.pdf" land in the same group
$groups = $pdfs | Group-Object {
    $b = $_.BaseName
    if ($b -match $casPattern) { $b = $b.Substring(0, $b.LastIndexOf('(')) }
    Norm $b
} | Where-Object { $_.Count -gt 1 }

$rows = New-Object System.Collections.Generic.List[object]
foreach ($g in $groups) {
    $casFiles = @($g.Group | Where-Object { $_.BaseName -match $casPattern })
    $oldFiles = @($g.Group | Where-Object { $_.BaseName -notmatch $casPattern })
    if ($oldFiles.Count -eq 0) { continue }          # two CAS-named files: a different problem
    foreach ($old in $oldFiles) {
        $cas = if ($casFiles.Count) { $casFiles[0] } else { $null }
        $pct = if ($cas -and $old.Length -gt 0) { [int][math]::Round(100 * ($cas.Length - $old.Length) / $old.Length) } else { '' }
        $verdict = if (-not $cas) {
            'no CAS copy: two name-only files'
        } elseif ($cas.LastWriteTime -lt $old.LastWriteTime) {
            'check both: CAS copy is older than the legacy file'
        } elseif ($cas.Length -lt ($old.Length * 0.6)) {
            'check: CAS copy is much smaller - maybe a shorter/scan-poor SDS'
        } else {
            'keep CAS copy, legacy looks redundant'
        }
        $rows.Add([pscustomobject][ordered]@{
                Compound    = $old.BaseName
                LegacyFile  = (Rel $old.FullName)
                LegacyKB    = [math]::Round($old.Length / 1KB)
                LegacyDate  = $old.LastWriteTime.ToString('yyyy-MM-dd')
                CasFile     = $(if ($cas) { Rel $cas.FullName } else { '' })
                CasKB       = $(if ($cas) { [math]::Round($cas.Length / 1KB) } else { '' })
                CasDate     = $(if ($cas) { $cas.LastWriteTime.ToString('yyyy-MM-dd') } else { '' })
                SizePct     = $pct
                Verdict     = $verdict
            })
    }
}

if (-not $rows.Count) { Write-Host 'No duplicate compounds found.'; exit 0 }

$rows | Sort-Object LegacyFile | Export-Csv -LiteralPath $OutFile -NoTypeInformation -Encoding UTF8

$byFolder = $rows | Group-Object { (Split-Path $_.LegacyFile -Parent) } | Sort-Object Name
Write-Host ("Duplicate compounds: {0}  (legacy PDFs involved: {1})" -f $rows.Count, $rows.Count)
foreach ($f in $byFolder) { Write-Host ("  {0,-6} {1}" -f $f.Name, $f.Count) }
Write-Host ''
Write-Host 'By verdict:'
$rows | Group-Object Verdict | Sort-Object Count -Descending | ForEach-Object { Write-Host ("  {0,-52} {1}" -f $_.Name, $_.Count) }
Write-Host ''
Write-Host "Report: $OutFile"
Write-Host 'Nothing was deleted. Review the CSV, then remove the copies you do not want.'
if ($Open) { Invoke-Item -LiteralPath $OutFile }
