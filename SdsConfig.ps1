<#
  SdsConfig.ps1
  Shared path handling. Dot-sourced by sds-bot.ps1, Watch-SDS.ps1 and Report-SDS-Duplicates.ps1.

  The library folder used to be a literal default inside each script:

      [string]$Root = 'C:\Users\<someone>\Box\<shared folder>\Safety Data Sheets'

  which is fine on one machine and wrong on every other one: a copy of this folder installed at
  another lab would quietly write into a path that does not exist there - or, worse, into a folder
  that happens to exist for a different reason. The path now comes from, in order:

    1. -Root <path>        command line, for manual runs and tests
    2. LibraryRoot         in sds-bot.config.json, written by Install-SDS-Task.ps1
    3. auto-discovery      %USERPROFILE%\Box\<shared>\Safety Data Sheets, when exactly one folder
                           that looks like a library is there

  A folder "looks like a library" if it has the A-C, D-I, J-P and Q-Z folders. If nothing
  resolves, the scripts stop with an explanation rather than creating SDS Creator Info somewhere
  arbitrary.
#>

function Get-SdsConfig([string]$Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    try { return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $null }
}

function Test-SdsLibrary([string]$Path) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $false }
    foreach ($f in @('A-C', 'D-I', 'J-P', 'Q-Z')) {
        if (-not (Test-Path -LiteralPath (Join-Path $Path $f))) { return $false }
    }
    return $true
}

function Find-SdsLibrary {
    # Box Drive mounts each shared folder under %USERPROFILE%\Box. A department that renamed the
    # library folder still works, as long as the letter folders are inside "Safety Data Sheets".
    $box = Join-Path $env:USERPROFILE 'Box'
    if (-not (Test-Path -LiteralPath $box)) { return '' }
    $candidates = @(Join-Path $box 'Safety Data Sheets')
    $candidates += @(Get-ChildItem -LiteralPath $box -Directory -ErrorAction SilentlyContinue |
            ForEach-Object { Join-Path $_.FullName 'Safety Data Sheets' })
    $hits = @($candidates | Where-Object { Test-SdsLibrary $_ } | Select-Object -Unique)
    # one hit is a library; two hits is ambiguous and needs a human, so do not guess
    if ($hits.Count -eq 1) { return $hits[0] }
    return ''
}

function Resolve-SdsLibrary([string]$Root, $Config) {
    if ($Root) {
        if (-not (Test-Path -LiteralPath $Root)) { throw "Library folder not found: $Root" }
        return (Resolve-Path -LiteralPath $Root).Path
    }
    if ($Config -and $Config.LibraryRoot) {
        $p = [string]$Config.LibraryRoot
        if (-not (Test-Path -LiteralPath $p)) { throw "LibraryRoot in sds-bot.config.json does not exist: $p" }
        return (Resolve-Path -LiteralPath $p).Path
    }
    $found = Find-SdsLibrary
    if ($found) { return (Resolve-Path -LiteralPath $found).Path }
    throw ("Could not find the SDS library. Run Install-SDS-Task.ps1 -LibraryPath <folder>, " +
        "or pass -Root. A library folder contains A-C, D-I, J-P and Q-Z.")
}
