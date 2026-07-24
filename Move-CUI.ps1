#requires -Version 5.1
<#
.SYNOPSIS
    Phase 2 of the CUI Triage Toolkit: move human-approved CUI files into the
    enclave folder, preserving folder structure, with hash verification and a
    full audit log.

.DESCRIPTION
    Reads the reviewed cui-scan-report.csv and processes ONLY rows where the
    Action column says MOVE (case-insensitive). Everything else is untouched.

    Each move is performed as copy -> SHA-256 verify -> delete source, so a
    failure at any point never loses data. Results are appended to
    cui-move-log.csv - the audit artifact showing what moved, where, and when.

.EXAMPLE
    # Preview only - prints what WOULD move, touches nothing
    .\Move-CUI.ps1 -ReportPath C:\CUI-Triage\run1\cui-scan-report.csv `
                   -SourceRoot \\FS01\CUI-Staging `
                   -DestinationRoot \\FS01\CUI-Enclave -WhatIf

.EXAMPLE
    # Real move, leaving a breadcrumb text file at each original location
    .\Move-CUI.ps1 -ReportPath C:\CUI-Triage\run1\cui-scan-report.csv `
                   -SourceRoot \\FS01\CUI-Staging `
                   -DestinationRoot \\FS01\CUI-Enclave -LeaveBreadcrumb
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [string]$ReportPath,

    [Parameter(Mandatory = $true)]
    [string]$SourceRoot,

    [Parameter(Mandatory = $true)]
    [string]$DestinationRoot,

    [string]$MoveLogPath,

    [switch]$LeaveBreadcrumb
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$script:IsWin = ($env:OS -eq 'Windows_NT')

function ConvertTo-LongPath {
    param([string]$Path)
    if (-not $script:IsWin) { return $Path }
    if ($Path.StartsWith('\\?\')) { return $Path }
    if ($Path.StartsWith('\\'))   { return '\\?\UNC' + $Path.Substring(1) }
    if ($Path -match '^[A-Za-z]:') { return '\\?\' + $Path }
    return $Path
}

# --------------------------------------------------------------------------- #
#  Validate inputs
# --------------------------------------------------------------------------- #
if (-not (Test-Path -LiteralPath $ReportPath)) { throw "Report CSV not found: $ReportPath" }
if (-not (Test-Path -LiteralPath $SourceRoot)) { throw "Source root not found: $SourceRoot" }
# ProviderPath, NOT Path: .Path on UNC roots returns a provider-qualified string
# that would make every file look like it's outside the source root.
$SourceRootFull = (Resolve-Path -LiteralPath $SourceRoot).ProviderPath.TrimEnd('\', '/')

if (-not (Test-Path -LiteralPath $DestinationRoot)) {
    if ($PSCmdlet.ShouldProcess($DestinationRoot, 'Create destination root')) {
        New-Item -ItemType Directory -Path $DestinationRoot -Force | Out-Null
    }
}
$DestRootFull = $DestinationRoot.TrimEnd('\', '/')
if (Test-Path -LiteralPath $DestinationRoot) {
    $DestRootFull = (Resolve-Path -LiteralPath $DestinationRoot).ProviderPath.TrimEnd('\', '/')
}

if (-not $MoveLogPath) { $MoveLogPath = Join-Path (Split-Path -Parent $ReportPath) 'cui-move-log.csv' }

$rows = @(Import-Csv -LiteralPath $ReportPath)
if ($rows.Count -eq 0) { throw "Report CSV is empty: $ReportPath" }
if (-not ($rows[0].PSObject.Properties.Name -contains 'Action')) {
    throw "Report CSV has no 'Action' column - is this the file produced by Scan-CUI.ps1?"
}

$toMove = @($rows | Where-Object { $_.Action -and $_.Action.Trim() -match '^(?i)MOVE$' })
# De-duplicate (a file can appear once; guard against manual edits)
$seen = New-Object 'System.Collections.Generic.HashSet[string]'
$queue = @()
foreach ($r in $toMove) {
    if ($seen.Add($r.FilePath)) { $queue += $r }
}

Write-Host "$($rows.Count) rows in report; $($queue.Count) unique files marked MOVE." -ForegroundColor Cyan
if ($queue.Count -eq 0) {
    Write-Host "Nothing marked MOVE. Edit the Action column in the report CSV first." -ForegroundColor Yellow
    return
}

# --------------------------------------------------------------------------- #
#  Move loop: copy -> verify hash -> delete source
# --------------------------------------------------------------------------- #
function Write-MoveLog {
    param([string]$Source, [string]$Destination, [string]$Sha256, [string]$Result, [string]$Detail)
    [pscustomobject]@{
        Timestamp   = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        User        = "$env:USERDOMAIN\$env:USERNAME"
        Source      = $Source
        Destination = $Destination
        Sha256      = $Sha256
        Result      = $Result
        Detail      = $Detail
    } | Export-Csv -LiteralPath $MoveLogPath -Append -NoTypeInformation -Encoding UTF8
}

$stats = @{ Moved = 0; Failed = 0; Missing = 0; OutsideRoot = 0 }
$i = 0

foreach ($row in $queue) {
    $i++
    Write-Progress -Activity 'Moving CUI files' -Status "$i / $($queue.Count)  (moved: $($stats.Moved), failed: $($stats.Failed))" `
                   -PercentComplete ([int](100 * $i / $queue.Count))
    $src = $row.FilePath

    # Source must exist and live under SourceRoot
    if (-not (Test-Path -LiteralPath (ConvertTo-LongPath $src))) {
        Write-MoveLog -Source $src -Destination '' -Sha256 '' -Result 'SKIPPED' -Detail 'Source file not found'
        $stats.Missing++
        continue
    }
    if (-not $src.StartsWith($SourceRootFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        Write-MoveLog -Source $src -Destination '' -Sha256 '' -Result 'SKIPPED' -Detail "Not under source root $SourceRootFull"
        $stats.OutsideRoot++
        continue
    }

    # Destination = DestinationRoot + relative path (structure preserved)
    $rel  = $src.Substring($SourceRootFull.Length).TrimStart('\', '/')
    $dest = Join-Path $DestRootFull $rel
    $destDir = Split-Path -Parent $dest

    # Never overwrite: uniquify on collision
    if (Test-Path -LiteralPath (ConvertTo-LongPath $dest)) {
        $base = [System.IO.Path]::GetFileNameWithoutExtension($dest)
        $ext  = [System.IO.Path]::GetExtension($dest)
        $n = 1
        do {
            $dest = Join-Path $destDir ("$base ($n)$ext")
            $n++
        } while (Test-Path -LiteralPath (ConvertTo-LongPath $dest))
    }

    if (-not $PSCmdlet.ShouldProcess($src, "Move to $dest")) { continue }

    try {
        if (-not (Test-Path -LiteralPath $destDir)) {
            New-Item -ItemType Directory -Path $destDir -Force | Out-Null
        }

        $srcLp  = ConvertTo-LongPath $src
        $destLp = ConvertTo-LongPath $dest

        # Capture original timestamps
        $fi = New-Object System.IO.FileInfo $srcLp
        $created  = $fi.CreationTimeUtc
        $modified = $fi.LastWriteTimeUtc

        $hashBefore = (Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash

        [System.IO.File]::Copy($srcLp, $destLp, $false)   # wildcard-safe, long-path aware

        $hashAfter = (Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash
        if ($hashAfter -ne $hashBefore) {
            Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
            throw "Hash mismatch after copy - source left in place"
        }

        # Restore original timestamps on the copy, then remove the source
        $dfi = New-Object System.IO.FileInfo $destLp
        $dfi.CreationTimeUtc  = $created
        $dfi.LastWriteTimeUtc = $modified

        Remove-Item -LiteralPath $src -Force

        if ($LeaveBreadcrumb) {
            $crumb = $src + '.MOVED-TO-CUI-ENCLAVE.txt'
            if (-not (Test-Path -LiteralPath $crumb)) {
                Set-Content -LiteralPath $crumb -Encoding UTF8 -Value @"
This file was identified as containing CUI and moved on $(Get-Date -Format 'yyyy-MM-dd') as part of the CUI triage effort.
New location: $dest
Contact your administrator for access.
"@
            }
        }

        Write-MoveLog -Source $src -Destination $dest -Sha256 $hashBefore -Result 'MOVED' -Detail ''
        $stats.Moved++
    }
    catch {
        Write-MoveLog -Source $src -Destination $dest -Sha256 '' -Result 'FAILED' -Detail $_.Exception.Message
        $stats.Failed++
    }
}

Write-Progress -Activity 'Moving CUI files' -Completed

$mode = 'LIVE'
if ($WhatIfPreference) { $mode = 'WHAT-IF (no changes made)' }
Write-Host @"

Move complete [$mode]
  Moved        : $($stats.Moved)
  Failed       : $($stats.Failed)
  Missing      : $($stats.Missing)
  Outside root : $($stats.OutsideRoot)
  Audit log    : $MoveLogPath
"@ -ForegroundColor Green

if ($stats.Failed -gt 0) { Write-Warning 'Some moves failed - sources were left in place. See the audit log Detail column.' }
