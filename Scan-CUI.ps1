#requires -Version 5.1
<#
.SYNOPSIS
    Phase 1 of the CUI Triage Toolkit: read-only recursive scan of a share for
    files containing CUI markings or CUI-indicative content patterns.

.DESCRIPTION
    Recursively scans every file under -SharePath, extracts text per file type
    (Office XML, legacy Office, PDF via pdftotext, scanned PDF / images via OCR,
    plain text) and tests it against the rules in cui-patterns.json.

    NOTHING IS MOVED OR MODIFIED. Output is a set of CSVs for human review:
        cui-scan-report.csv        - flagged files (fill in the Action column)
        cui-scan-notinspected.csv  - files whose content could not be inspected
        cui-scan-errors.csv        - files that errored during scanning
        cui-scan-access.csv        - ACL dump per directory holding flagged files
        cui-scan-encryption.csv    - volume/share encryption status per location
        cui-scan-summary.txt       - run summary
        cui-scan-scanned.log       - internal list of processed files (enables -Resume)

.EXAMPLE
    .\Scan-CUI.ps1 -SharePath \\FS01\CUI-Staging -ReportDir C:\CUI-Triage\run1

.EXAMPLE
    # Fast first pass without OCR, then resume with OCR later
    .\Scan-CUI.ps1 -SharePath \\FS01\CUI-Staging -ReportDir C:\CUI-Triage\run1 -SkipOcr

.NOTES
    Requires only Windows PowerShell 5.1+. The tools\ folder (bundled) provides
    portable pdftotext/pdftopng (Xpdf) and Tesseract OCR - no installation needed.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SharePath,

    [string]$ReportDir = (Join-Path (Get-Location) 'cui-scan-results'),

    [string]$PatternFile,

    [ValidateRange(1, 100)]
    [int]$MaxOcrPages = 5,

    [ValidateRange(72, 600)]
    [int]$OcrDpi = 150,

    [ValidateRange(1, 10240)]
    [int]$MaxFileSizeMB = 200,

    [switch]$SkipOcr,

    [switch]$Resume,

    [switch]$NoSnippets,

    [switch]$SkipAcl,

    [switch]$SkipEncryptionCheck
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

# --------------------------------------------------------------------------- #
#  Environment / paths
# --------------------------------------------------------------------------- #
$script:IsWin = ($env:OS -eq 'Windows_NT')
$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $PatternFile) { $PatternFile = Join-Path $ScriptRoot 'cui-patterns.json' }

Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue

function ConvertTo-LongPath {
    param([string]$Path)
    if (-not $script:IsWin) { return $Path }
    if ($Path.StartsWith('\\?\')) { return $Path }
    if ($Path.StartsWith('\\'))   { return '\\?\UNC' + $Path.Substring(1) }
    if ($Path -match '^[A-Za-z]:') { return '\\?\' + $Path }
    return $Path
}

function Get-SafeExtension {
    # [System.IO.Path]::GetExtension() throws "Illegal characters in path" on
    # .NET Framework for names containing chars Windows considers invalid
    # (files created over SMB by Mac/Linux clients can have them). Pure string
    # parsing - never throws.
    param([string]$Path)
    $name = $Path
    $cut = $Path.LastIndexOfAny(([char[]]('\', '/')))
    if ($cut -ge 0) { $name = $Path.Substring($cut + 1) }
    $dot = $name.LastIndexOf('.')
    if ($dot -gt 0 -and $dot -lt ($name.Length - 1)) { return $name.Substring($dot).ToLowerInvariant() }
    return ''
}

function Find-Tool {
    # Prefer the bundled portable exe; fall back to anything on PATH.
    param([string]$Name, [string]$SubDir)
    $exe = if ($script:IsWin) { "$Name.exe" } else { $Name }
    $bundled = Join-Path (Join-Path (Join-Path $ScriptRoot 'tools') $SubDir) $exe
    if (Test-Path -LiteralPath $bundled) { return (Resolve-Path -LiteralPath $bundled).ProviderPath }
    $cmd = Get-Command $Name -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

$Tool = @{
    PdfToText = Find-Tool -Name 'pdftotext' -SubDir 'xpdf'
    PdfToPng  = Find-Tool -Name 'pdftopng'  -SubDir 'xpdf'
    PdfToPpm  = Find-Tool -Name 'pdftoppm'  -SubDir 'xpdf'
    Tesseract = Find-Tool -Name 'tesseract' -SubDir 'tesseract'
}
$TessData = Join-Path (Join-Path (Join-Path $ScriptRoot 'tools') 'tesseract') 'tessdata'
$UseBundledTessData = (Test-Path -LiteralPath $TessData)

# --------------------------------------------------------------------------- #
#  Load detection rules
# --------------------------------------------------------------------------- #
if (-not (Test-Path -LiteralPath $PatternFile)) { throw "Pattern file not found: $PatternFile" }
$PatternDoc = Get-Content -LiteralPath $PatternFile -Raw | ConvertFrom-Json

$CompiledRules = @()
foreach ($r in $PatternDoc.rules) {
    $opts = [System.Text.RegularExpressions.RegexOptions]::None
    if (-not $r.caseSensitive) { $opts = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
    $CompiledRules += [pscustomobject]@{
        Id          = $r.id
        Description = $r.description
        Confidence  = $r.confidence
        Regex       = New-Object System.Text.RegularExpressions.Regex($r.pattern, $opts)
    }
}
# Customer keywords -> literal, case-insensitive, Medium confidence
$CustomerKeywords = @()
if ($PatternDoc.PSObject.Properties.Name -contains 'customerKeywords') { $CustomerKeywords = @($PatternDoc.customerKeywords) }
$FilenameKeywordList = @()
if ($PatternDoc.PSObject.Properties.Name -contains 'filenameKeywords') { $FilenameKeywordList = @($PatternDoc.filenameKeywords) }
foreach ($kw in $CustomerKeywords) {
    if ([string]::IsNullOrWhiteSpace([string]$kw)) { continue }
    $CompiledRules += [pscustomobject]@{
        Id          = 'CUSTOMER_KEYWORD'
        Description = "Customer keyword: $kw"
        Confidence  = 'Medium'
        Regex       = New-Object System.Text.RegularExpressions.Regex(
                          [System.Text.RegularExpressions.Regex]::Escape([string]$kw),
                          [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    }
}
# Filename keywords -> boundary-anchored, case-insensitive (checked against relative path)
$FilenameRegexes = @()
$fnameKw = $FilenameKeywordList + $CustomerKeywords
foreach ($kw in $fnameKw) {
    if ([string]::IsNullOrWhiteSpace([string]$kw)) { continue }
    $esc = [System.Text.RegularExpressions.Regex]::Escape([string]$kw)
    $FilenameRegexes += New-Object System.Text.RegularExpressions.Regex(
        "(?<![a-z0-9])$esc(?![a-z0-9])",
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
}

# Short-acronym rules whose High confidence is downgraded when the text came
# from raw binary string extraction (random bytes can look like short tokens).
$TokenRuleIds = @('CUI_TOKEN', 'LEGACY_SBU_TOKEN', 'NOFORN', 'CEII', 'UCNI', 'NNPI', 'PCII')

# --------------------------------------------------------------------------- #
#  File-type categories
# --------------------------------------------------------------------------- #
$PlainTextExt = @('.txt', '.csv', '.tsv', '.log', '.md', '.xml', '.json', '.htm', '.html', '.ini', '.cfg', '.eml', '.rtf')
$OoxmlExt     = @('.docx', '.docm', '.dotx', '.xlsx', '.xlsm', '.xltx', '.pptx', '.pptm', '.potx')
$LegacyExt    = @('.doc', '.dot', '.xls', '.xlt', '.ppt', '.pot', '.msg')
$PdfExt       = @('.pdf')
$ImageExt     = @('.tif', '.tiff', '.png', '.jpg', '.jpeg', '.bmp')

# --------------------------------------------------------------------------- #
#  Text extraction
# --------------------------------------------------------------------------- #
function Get-PlainText {
    param([string]$Path, [string]$Ext)
    $text = [System.IO.File]::ReadAllText((ConvertTo-LongPath $Path))
    if ($Ext -eq '.rtf') {
        $text = $text -replace '\\''[0-9a-fA-F]{2}', ' '        # \'xx hex escapes
        $text = $text -replace '\\[a-zA-Z]+-?\d*\s?', ' '       # control words
        $text = $text -replace '[{}]', ' '
    }
    return $text
}

function Get-OoxmlText {
    # docx/xlsx/pptx are zip archives of XML. Reads document bodies PLUS
    # headers/footers/notes/masters, where CUI banner markings usually live.
    param([string]$Path)
    $sb  = New-Object System.Text.StringBuilder
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $zip.Entries) {
            $n = $entry.FullName.ToLowerInvariant()
            $want = ($n -match '^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$') -or
                    ($n -eq 'xl/sharedstrings.xml') -or
                    ($n -match '^xl/worksheets/sheet\d+\.xml$') -or
                    ($n -match '^ppt/(slides|notesslides|slidemasters|slidelayouts)/[^/]+\.xml$') -or
                    ($n -eq 'docprops/core.xml') -or ($n -eq 'docprops/app.xml')
            if (-not $want) { continue }
            $reader = New-Object System.IO.StreamReader($entry.Open())
            try { $xmlText = $reader.ReadToEnd() } finally { $reader.Dispose() }
            # Paragraph/row/cell boundaries -> newlines, then strip tags
            $xmlText = $xmlText -replace '</(w:p|a:p|si|row)>', "`n"
            $xmlText = $xmlText -replace '<[^>]+>', ' '
            $xmlText = [System.Net.WebUtility]::HtmlDecode($xmlText)
            [void]$sb.AppendLine($xmlText)
        }
    }
    finally { $zip.Dispose() }
    return $sb.ToString()
}

function Get-BinaryStringsText {
    # Fallback for legacy OLE formats (.doc/.xls/.ppt/.msg): pull printable
    # ASCII and UTF-16LE runs out of the raw bytes. Crude but effective for
    # finding markings; extraction quality is flagged in the report.
    param([string]$Path, [int]$MaxBytes = 25MB)
    $bytes = [System.IO.File]::ReadAllBytes((ConvertTo-LongPath $Path))
    if ($bytes.Length -gt $MaxBytes) { $bytes = $bytes[0..($MaxBytes - 1)] }
    $sb = New-Object System.Text.StringBuilder
    $minRun = 6

    # ASCII runs
    $run = New-Object System.Text.StringBuilder
    foreach ($b in $bytes) {
        if ($b -ge 32 -and $b -le 126) { [void]$run.Append([char]$b) }
        else {
            if ($run.Length -ge $minRun) { [void]$sb.AppendLine($run.ToString()) }
            [void]$run.Clear()
        }
    }
    if ($run.Length -ge $minRun) { [void]$sb.AppendLine($run.ToString()) }

    # UTF-16LE runs (printable char followed by 0x00)
    $run = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $bytes.Length - 1; $i += 2) {
        $lo = $bytes[$i]; $hi = $bytes[$i + 1]
        if ($hi -eq 0 -and $lo -ge 32 -and $lo -le 126) { [void]$run.Append([char]$lo) }
        else {
            if ($run.Length -ge $minRun) { [void]$sb.AppendLine($run.ToString()) }
            [void]$run.Clear()
        }
    }
    if ($run.Length -ge $minRun) { [void]$sb.AppendLine($run.ToString()) }
    return $sb.ToString()
}

function Invoke-PdfToText {
    param([string]$Path)
    if (-not $Tool.PdfToText) { throw 'pdftotext not available' }
    $tmp = Join-Path $script:TempDir ("pt_" + [Guid]::NewGuid().ToString('N') + '.txt')
    & $Tool.PdfToText -q -enc UTF-8 $Path $tmp 2>$null
    if (Test-Path -LiteralPath $tmp) {
        $text = [System.IO.File]::ReadAllText($tmp)
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        return $text
    }
    return ''
}

function Invoke-OcrOnImage {
    param([string]$ImagePath)
    if (-not $Tool.Tesseract) { throw 'tesseract not available' }
    $tessArgs = @($ImagePath, 'stdout', '-l', 'eng')
    if ($UseBundledTessData) { $tessArgs += @('--tessdata-dir', $TessData) }
    $out = & $Tool.Tesseract @tessArgs 2>$null
    return ($out -join "`n")
}

function Invoke-PdfOcr {
    # Rasterize the first N pages, then OCR each page image.
    param([string]$Path)
    $raster = $null
    if ($Tool.PdfToPng)     { $raster = 'png' }
    elseif ($Tool.PdfToPpm) { $raster = 'ppm' }
    if (-not $raster -or -not $Tool.Tesseract) { throw 'OCR tools not available' }

    $prefix = Join-Path $script:TempDir ("ocr_" + [Guid]::NewGuid().ToString('N'))
    if ($raster -eq 'png') {
        & $Tool.PdfToPng -r $OcrDpi -f 1 -l $MaxOcrPages $Path $prefix 2>$null
    } else {
        # poppler pdftoppm (Linux test environment)
        & $Tool.PdfToPpm -png -r $OcrDpi -f 1 -l $MaxOcrPages $Path $prefix 2>$null
    }
    $pages = @(Get-ChildItem -Path ($prefix + '*') -ErrorAction SilentlyContinue | Sort-Object Name)
    $sb = New-Object System.Text.StringBuilder
    foreach ($p in $pages) {
        try { [void]$sb.AppendLine((Invoke-OcrOnImage -ImagePath $p.FullName)) }
        finally { Remove-Item -LiteralPath $p.FullName -Force -ErrorAction SilentlyContinue }
    }
    return $sb.ToString()
}

# --------------------------------------------------------------------------- #
#  Matching
# --------------------------------------------------------------------------- #
function Protect-CsvCell {
    # Guard against Excel formula injection when the reviewer opens the CSV.
    param([string]$s)
    if ($s -and $s.Length -gt 0 -and (('=', '+', '-', '@') -contains $s.Substring(0, 1))) { return "'" + $s }
    return $s
}

function Hide-SensitiveText {
    # Mask SSN-format numbers (keep last 4) so the report CSV never carries raw
    # PII. The snippet still proves the hit; the full value stays in the file.
    param([string]$s)
    if (-not $s) { return $s }
    return ($s -replace '(?<![0-9\-])[0-9]{3}-[0-9]{2}-([0-9]{4})(?![0-9\-])', '***-**-$1')
}

function Get-Snippet {
    param([string]$Text, [System.Text.RegularExpressions.Match]$Match, [int]$Context = 60)
    $start = [Math]::Max(0, $Match.Index - $Context)
    $len   = [Math]::Min($Text.Length - $start, $Match.Length + (2 * $Context))
    $snip  = $Text.Substring($start, $len)
    $snip  = $snip -replace '[\r\n\t\x00-\x1F]+', ' '
    $snip  = ($snip -replace '\s{2,}', ' ').Trim()
    if ($snip.Length -gt 220) { $snip = $snip.Substring(0, 220) }
    return (Hide-SensitiveText $snip)
}

function Test-CuiText {
    # Returns $null when clean, else @{ Rules=..; Confidence=..; Snippets=.. }
    param([string]$Text, [string]$Method)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $hits = @()
    foreach ($rule in $CompiledRules) {
        $m = $rule.Regex.Match($Text)
        if ($m.Success) {
            $hits += [pscustomobject]@{
                Id         = $rule.Id
                Confidence = $rule.Confidence
                Snippet    = (Get-Snippet -Text $Text -Match $m)
            }
        }
    }
    if ($hits.Count -eq 0) { return $null }

    $confidence = 'Medium'
    $highHits = @($hits | Where-Object { $_.Confidence -eq 'High' })
    if ($highHits.Count -gt 0) {
        $confidence = 'High'
        # Downgrade if the ONLY High hits are short acronym tokens found via
        # raw binary string extraction (higher false-positive risk).
        if ($Method -eq 'BinaryStrings') {
            $solid = @($highHits | Where-Object { $TokenRuleIds -notcontains $_.Id })
            if ($solid.Count -eq 0) { $confidence = 'Medium (token in binary extraction)' }
        }
    }
    $shown = @($hits | Select-Object -First 4)
    $snippetText = (($shown | ForEach-Object { "[$($_.Id)] $($_.Snippet)" }) -join ' || ')
    if ($NoSnippets) {
        # Rule IDs alone still drive review; no file content leaves the share.
        $snippetText = '(content snippets disabled by -NoSnippets) matched: ' +
                       ((($shown | ForEach-Object { $_.Id }) | Select-Object -Unique) -join ', ')
    }
    return @{
        Rules      = (($hits | ForEach-Object { $_.Id }) | Select-Object -Unique) -join '; '
        Confidence = $confidence
        Snippets   = $snippetText
    }
}

function Test-FileNameKeywords {
    param([string]$RelativePath)
    foreach ($rx in $FilenameRegexes) {
        $m = $rx.Match($RelativePath)
        if ($m.Success) { return $m.Value }
    }
    return $null
}

# --------------------------------------------------------------------------- #
#  Access evidence  (800-171: 3.1.1, 3.1.2, 3.1.5, 3.1.22, 3.8.2)
# --------------------------------------------------------------------------- #
# Principals whose presence on a CUI location is a least-privilege finding.
$BroadPrincipalPatterns = @(
    '^Everyone$',
    '^NT AUTHORITY\\Authenticated Users$',
    '^NT AUTHORITY\\ANONYMOUS LOGON$',
    '^NT AUTHORITY\\INTERACTIVE$',
    '^BUILTIN\\Users$',
    '^BUILTIN\\Guests$',
    '\\Domain Users$',
    '\\Domain Computers$',
    '\\Domain Guests$'
)
$script:AclCache = @{}

function Test-BroadPrincipal {
    param([string]$Identity)
    foreach ($p in $BroadPrincipalPatterns) {
        if ($Identity -match $p) { return $true }
    }
    return $false
}

function Get-DirBroadAccess {
    # Reads the ACL of the directory holding a flagged file, appends every ACE
    # to cui-scan-access.csv (the access-roster artifact), and returns a short
    # summary of broad-principal grants for the report row. Cached per directory
    # so a share with thousands of hits costs one Get-Acl per folder.
    param([string]$FilePath)
    $dir = Split-Path -Parent $FilePath
    if (-not $dir) { return '' }
    if ($script:AclCache.ContainsKey($dir)) { return $script:AclCache[$dir] }

    $summary = ''
    try {
        $acl = Get-Acl -LiteralPath $dir -ErrorAction Stop
        $broad = @()
        foreach ($ace in $acl.Access) {
            $ident = [string]$ace.IdentityReference
            $isBroad = Test-BroadPrincipal -Identity $ident
            if ($isBroad -and $ace.AccessControlType -eq 'Allow') {
                $broad += "$ident ($($ace.FileSystemRights))"
            }
            [pscustomobject]@{
                Directory      = $dir
                Identity       = Protect-CsvCell $ident
                Rights         = [string]$ace.FileSystemRights
                Type           = [string]$ace.AccessControlType
                Inherited      = $ace.IsInherited
                BroadPrincipal = $isBroad
                Owner          = Protect-CsvCell ([string]$acl.Owner)
            } | Export-Csv -LiteralPath $script:AccessCsv -Append -NoTypeInformation -Encoding UTF8 -Force
        }
        if ($broad.Count -gt 0) { $summary = ($broad | Select-Object -Unique) -join '; ' }
    }
    catch {
        $summary = "ACL read failed: $($_.Exception.Message)"
    }
    $script:AclCache[$dir] = $summary
    return $summary
}

# --------------------------------------------------------------------------- #
#  Encryption-at-rest evidence  (800-171: 3.13.16)
# --------------------------------------------------------------------------- #
$script:EncCache = @{}

function Get-VolumeRoot {
    # 'C:\dir\f.txt' -> 'C:'   '\\fs01\share\dir\f.txt' -> '\\fs01\share'
    param([string]$Path)
    $p = $Path
    if ($p.StartsWith('\\?\UNC\')) { $p = '\\' + $p.Substring(8) }
    elseif ($p.StartsWith('\\?\')) { $p = $p.Substring(4) }
    if ($p.StartsWith('\\')) {
        $parts = @($p.TrimStart('\') -split '\\' | Where-Object { $_ -ne '' })
        if ($parts.Count -ge 2) { return '\\' + $parts[0] + '\' + $parts[1] }
        return $p
    }
    if ($p -match '^([A-Za-z]:)') { return $Matches[1].ToUpperInvariant() }
    return ''
}

function Get-VolumeEncryptionStatus {
    # Best-effort BitLocker posture for the volume holding a flagged file.
    # Remote shares cannot be probed from here - that becomes the manual
    # verification item for 3.13.16 rather than a silent gap.
    param([string]$FilePath)
    $root = Get-VolumeRoot -Path $FilePath
    if (-not $root) { return 'Unknown (volume root not determined)' }
    if ($script:EncCache.ContainsKey($root)) { return $script:EncCache[$root] }

    $status = 'Unknown'
    if ($root.StartsWith('\\')) {
        $status = 'Unknown (remote share - verify volume encryption on the file server)'
    }
    else {
        try {
            $bl = Get-BitLockerVolume -MountPoint $root -ErrorAction Stop
            $prot = [string]$bl.ProtectionStatus
            $vs   = [string]$bl.VolumeStatus
            $pct  = [string]$bl.EncryptionPercentage
            $status = "ProtectionStatus=$prot; VolumeStatus=$vs; Encrypted=$pct%"
        }
        catch {
            # No BitLocker module (client SKUs / Server core without the feature)
            # or not elevated - fall back to manage-bde text output.
            try {
                $raw = (& manage-bde -status $root 2>&1 | Out-String)
                if ($LASTEXITCODE -eq 0 -and $raw -match 'Protection\s+Status:\s*(.+)') {
                    $ps = $Matches[1].Trim()
                    $cs = 'Unknown'
                    if ($raw -match 'Conversion\s+Status:\s*(.+)') { $cs = $Matches[1].Trim() }
                    $status = "ProtectionStatus=$ps; ConversionStatus=$cs"
                }
                else {
                    $status = 'Unknown (BitLocker status unavailable - re-run elevated on this host)'
                }
            }
            catch {
                $status = 'Unknown (BitLocker status unavailable - re-run elevated on this host)'
            }
        }
    }
    $script:EncCache[$root] = $status
    return $status
}

function Get-EvidenceForFlaggedFile {
    # One call site for both evidence probes, so the two report-emit branches
    # stay in sync.
    param([string]$FilePath)
    $broad = ''
    $enc   = ''
    if (-not $SkipAcl)             { $broad = Get-DirBroadAccess -FilePath $FilePath }
    if (-not $SkipEncryptionCheck) { $enc   = Get-VolumeEncryptionStatus -FilePath $FilePath }
    return @{ BroadAccess = $broad; VolumeEncryption = $enc }
}

# --------------------------------------------------------------------------- #
#  Enumeration (robocopy list-only on Windows: fast + long-path safe)
# --------------------------------------------------------------------------- #
function Get-AllFiles {
    param([string]$Root)
    if ($script:IsWin) {
        # List-only robocopy against a NONEXISTENT dummy destination: every file
        # classifies as "New" and gets listed. (Src==dst would classify everything
        # as "Same" and list nothing.)
        $nullDest = Join-Path ([System.IO.Path]::GetTempPath()) ('cui-list-' + [Guid]::NewGuid().ToString('N'))
        $rc = robocopy $Root $nullDest /L /S /XJ /FP /NS /NC /NDL /NJH /NJS /NP /R:0 /W:0
        Remove-Item -LiteralPath $nullDest -Recurse -Force -ErrorAction SilentlyContinue
        $files = @()
        foreach ($line in $rc) {
            $t = ([string]$line).Trim()
            if ($t.Length -gt 3 -and ($t -match '^(\\\\|[A-Za-z]:)')) { $files += $t }
        }
        if ($files.Count -eq 0) {
            # Fallback if robocopy output parsing yields nothing on this system
            Write-Warning 'robocopy enumeration returned nothing - falling back to Get-ChildItem.'
            $files = @(Get-ChildItem -LiteralPath $Root -Recurse -File -Force -ErrorAction SilentlyContinue |
                       ForEach-Object { $_.FullName })
        }
        return $files
    }
    else {
        return @(Get-ChildItem -LiteralPath $Root -Recurse -File -Force -ErrorAction SilentlyContinue |
                 ForEach-Object { $_.FullName })
    }
}

# --------------------------------------------------------------------------- #
#  Setup output files
# --------------------------------------------------------------------------- #
if (-not (Test-Path -LiteralPath $SharePath)) { throw "Share path not found or not accessible: $SharePath" }
# ProviderPath, NOT Path: for UNC shares .Path returns a provider-qualified
# string (Microsoft.PowerShell.Core\FileSystem::\\server\share) that breaks
# robocopy enumeration and relative-path math.
$SharePathFull = (Resolve-Path -LiteralPath $SharePath).ProviderPath.TrimEnd('\', '/')

New-Item -ItemType Directory -Path $ReportDir -Force | Out-Null
$ReportCsv     = Join-Path $ReportDir 'cui-scan-report.csv'
$NotInspCsv    = Join-Path $ReportDir 'cui-scan-notinspected.csv'
$ErrorsCsv     = Join-Path $ReportDir 'cui-scan-errors.csv'
$ScannedLog    = Join-Path $ReportDir 'cui-scan-scanned.log'
$SummaryTxt    = Join-Path $ReportDir 'cui-scan-summary.txt'
$script:AccessCsv = Join-Path $ReportDir 'cui-scan-access.csv'
$EncCsv           = Join-Path $ReportDir 'cui-scan-encryption.csv'

$AlreadyScanned = New-Object 'System.Collections.Generic.HashSet[string]'
if (Test-Path -LiteralPath $ReportCsv) {
    if (-not $Resume) {
        throw "Report already exists in $ReportDir. Use -Resume to continue that run, or point -ReportDir at a fresh folder."
    }
    if (Test-Path -LiteralPath $ScannedLog) {
        foreach ($line in [System.IO.File]::ReadLines($ScannedLog)) { [void]$AlreadyScanned.Add($line) }
    }
    # Preload the ACL cache so a resumed run does not re-dump ACEs for
    # directories already recorded in cui-scan-access.csv.
    if (Test-Path -LiteralPath $script:AccessCsv) {
        try {
            foreach ($g in (Import-Csv -LiteralPath $script:AccessCsv | Group-Object Directory)) {
                $b = @($g.Group | Where-Object { $_.BroadPrincipal -eq 'True' -and $_.Type -eq 'Allow' } |
                       ForEach-Object { "$($_.Identity) ($($_.Rights))" } | Select-Object -Unique)
                $script:AclCache[$g.Name] = ($b -join '; ')
            }
            Write-Host "Resuming: $($script:AclCache.Count) directories already ACL-mapped." -ForegroundColor Yellow
        }
        catch { Write-Warning "Could not preload $($script:AccessCsv): $($_.Exception.Message)" }
    }
    Write-Host "Resuming: $($AlreadyScanned.Count) files already processed." -ForegroundColor Yellow
}

$script:TempDir = Join-Path ([System.IO.Path]::GetTempPath()) ("cui-scan-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $script:TempDir -Force | Out-Null

# Missing-tool warnings up front
if (-not $Tool.PdfToText) { Write-Warning 'pdftotext not found - PDFs will fall back to binary string extraction.' }
if (-not $SkipOcr -and (-not $Tool.Tesseract -or (-not $Tool.PdfToPng -and -not $Tool.PdfToPpm))) {
    Write-Warning 'OCR tools not fully available - scanned PDFs/images will be listed for manual review.'
}

# --------------------------------------------------------------------------- #
#  Main loop
# --------------------------------------------------------------------------- #
Write-Host "Enumerating files under $SharePathFull ..." -ForegroundColor Cyan
$AllFiles = @(Get-AllFiles -Root $SharePathFull)   # @() guard: empty/single results stay an array under StrictMode
$total = $AllFiles.Count
Write-Host "$total files found." -ForegroundColor Cyan
if ($total -eq 0) {
    Write-Warning "0 files enumerated. Check that '$SharePathFull' is correct and that this account has read access."
}

$stats = @{ Scanned = 0; Flagged = 0; NotInspected = 0; Errors = 0; Skipped = 0 }
$sw = [System.Diagnostics.Stopwatch]::StartNew()
$i = 0

foreach ($filePath in $AllFiles) {
    $i++
    if ($AlreadyScanned.Contains($filePath)) { $stats.Skipped++; continue }
    # Never flag breadcrumb stubs left behind by Move-CUI.ps1
    if ($filePath.EndsWith('.MOVED-TO-CUI-ENCLAVE.txt', [System.StringComparison]::OrdinalIgnoreCase)) { $stats.Skipped++; continue }
    if ($i % 25 -eq 0 -or $i -eq $total) {
        $pct = 0; if ($total -gt 0) { $pct = [int](100 * $i / $total) }
        Write-Progress -Activity 'Scanning for CUI' -Status "$i / $total  (flagged: $($stats.Flagged), errors: $($stats.Errors))" -PercentComplete $pct
    }

    try {
        $relPath = $filePath
        if ($filePath.Length -gt $SharePathFull.Length) { $relPath = $filePath.Substring($SharePathFull.Length).TrimStart('\', '/') }
        $ext = Get-SafeExtension -Path $filePath
        $fnameHit = Test-FileNameKeywords -RelativePath $relPath

        $fi = $null; $sizeMB = ''; $lastMod = ''; $owner = ''
        try {
            $fi = New-Object System.IO.FileInfo (ConvertTo-LongPath $filePath)
            $sizeMB  = [Math]::Round($fi.Length / 1MB, 3)
            $lastMod = $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
            try { $owner = (Get-Acl -LiteralPath $filePath -ErrorAction Stop).Owner } catch { $owner = '' }
        } catch { }

        # ---- category routing -------------------------------------------- #
        $category = 'Other'
        if     ($PlainTextExt -contains $ext) { $category = 'PlainText' }
        elseif ($OoxmlExt     -contains $ext) { $category = 'Ooxml' }
        elseif ($LegacyExt    -contains $ext) { $category = 'Legacy' }
        elseif ($PdfExt       -contains $ext) { $category = 'Pdf' }
        elseif ($ImageExt     -contains $ext) { $category = 'Image' }

        $tooLarge = ($fi -and $fi.Length -gt ($MaxFileSizeMB * 1MB))

        if ($category -eq 'Other' -or $tooLarge) {
            $reason = 'Unsupported format'
            if ($tooLarge) { $reason = "Larger than $MaxFileSizeMB MB" }
            [pscustomobject]@{
                FilePath        = $filePath
                Extension       = $ext
                SizeMB          = $sizeMB
                LastModified    = $lastMod
                Reason          = $reason
                FilenameKeyword = Protect-CsvCell $fnameHit
            } | Export-Csv -LiteralPath $NotInspCsv -Append -NoTypeInformation -Encoding UTF8
            $stats.NotInspected++

            # A keyword hit in the NAME of an uninspectable file still goes to the main report
            if ($fnameHit) {
                $ev = Get-EvidenceForFlaggedFile -FilePath $filePath
                [pscustomobject]@{
                    FilePath         = $filePath
                    Extension        = $ext
                    SizeMB           = $sizeMB
                    LastModified     = $lastMod
                    Owner            = $owner
                    MatchedRules     = 'FILENAME_KEYWORD'
                    Confidence       = 'Medium'
                    MatchSnippet     = Protect-CsvCell "[FILENAME_KEYWORD] '$fnameHit' in path: $relPath"
                    ExtractionMethod = 'FilenameOnly'
                    BroadAccess      = Protect-CsvCell $ev.BroadAccess
                    VolumeEncryption = Protect-CsvCell $ev.VolumeEncryption
                    Action           = ''
                } | Export-Csv -LiteralPath $ReportCsv -Append -NoTypeInformation -Encoding UTF8 -Force
                $stats.Flagged++
            }
            Add-Content -LiteralPath $ScannedLog -Value $filePath
            continue
        }

        # ---- text extraction --------------------------------------------- #
        $text = ''; $method = ''
        switch ($category) {
            'PlainText' { $text = Get-PlainText -Path $filePath -Ext $ext; $method = 'PlainText' }
            'Ooxml'     { $text = Get-OoxmlText -Path $filePath;           $method = 'OfficeXml' }
            'Legacy'    { $text = Get-BinaryStringsText -Path $filePath;   $method = 'BinaryStrings' }
            'Pdf'       {
                $method = 'PdfText'
                if ($Tool.PdfToText) { $text = Invoke-PdfToText -Path $filePath }
                else                 { $text = Get-BinaryStringsText -Path $filePath; $method = 'BinaryStrings' }
                # Near-zero text yield -> likely a scanned/image-only PDF
                if (($text -replace '\s', '').Length -lt 40) {
                    if ($SkipOcr) {
                        [pscustomobject]@{
                            FilePath = $filePath; Extension = $ext; SizeMB = $sizeMB; LastModified = $lastMod
                            Reason = 'Scanned/image PDF - OCR skipped (-SkipOcr)'; FilenameKeyword = Protect-CsvCell $fnameHit
                        } | Export-Csv -LiteralPath $NotInspCsv -Append -NoTypeInformation -Encoding UTF8
                        $stats.NotInspected++
                    }
                    else {
                        try { $text = Invoke-PdfOcr -Path $filePath; $method = 'OCR' }
                        catch {
                            [pscustomobject]@{
                                FilePath = $filePath; Extension = $ext; SizeMB = $sizeMB; LastModified = $lastMod
                                Reason = "Scanned/image PDF - OCR unavailable ($($_.Exception.Message))"; FilenameKeyword = Protect-CsvCell $fnameHit
                            } | Export-Csv -LiteralPath $NotInspCsv -Append -NoTypeInformation -Encoding UTF8
                            $stats.NotInspected++
                        }
                    }
                }
            }
            'Image'     {
                if ($SkipOcr -or -not $Tool.Tesseract) {
                    [pscustomobject]@{
                        FilePath = $filePath; Extension = $ext; SizeMB = $sizeMB; LastModified = $lastMod
                        Reason = 'Image - OCR skipped or unavailable'; FilenameKeyword = Protect-CsvCell $fnameHit
                    } | Export-Csv -LiteralPath $NotInspCsv -Append -NoTypeInformation -Encoding UTF8
                    $stats.NotInspected++
                    $method = 'None'
                }
                else { $text = Invoke-OcrOnImage -ImagePath $filePath; $method = 'OCR' }
            }
        }

        # ---- pattern test ------------------------------------------------ #
        $result = Test-CuiText -Text $text -Method $method
        if (-not $result -and $fnameHit) {
            $result = @{
                Rules      = 'FILENAME_KEYWORD'
                Confidence = 'Medium'
                Snippets   = "[FILENAME_KEYWORD] '$fnameHit' in path: $relPath"
            }
            $method = "$method+FilenameOnly"
        }
        elseif ($result -and $fnameHit) {
            $result.Rules = $result.Rules + '; FILENAME_KEYWORD'
        }

        if ($result) {
            $ev = Get-EvidenceForFlaggedFile -FilePath $filePath
            [pscustomobject]@{
                FilePath         = $filePath
                Extension        = $ext
                SizeMB           = $sizeMB
                LastModified     = $lastMod
                Owner            = $owner
                MatchedRules     = $result.Rules
                Confidence       = $result.Confidence
                MatchSnippet     = Protect-CsvCell $result.Snippets
                ExtractionMethod = $method
                BroadAccess      = Protect-CsvCell $ev.BroadAccess
                VolumeEncryption = Protect-CsvCell $ev.VolumeEncryption
                Action           = ''
            } | Export-Csv -LiteralPath $ReportCsv -Append -NoTypeInformation -Encoding UTF8 -Force
            $stats.Flagged++
        }
        $stats.Scanned++
    }
    catch {
        $stats.Errors++
        [pscustomobject]@{
            FilePath = $filePath
            Error    = $_.Exception.Message
        } | Export-Csv -LiteralPath $ErrorsCsv -Append -NoTypeInformation -Encoding UTF8
    }
    Add-Content -LiteralPath $ScannedLog -Value $filePath
}

Write-Progress -Activity 'Scanning for CUI' -Completed
$sw.Stop()
Remove-Item -LiteralPath $script:TempDir -Recurse -Force -ErrorAction SilentlyContinue

# Encryption posture: one row per volume/share root that held flagged files.
# Rewritten fresh each run (the cache is authoritative for this run).
if ($script:EncCache.Count -gt 0) {
    $encRows = foreach ($k in ($script:EncCache.Keys | Sort-Object)) {
        [pscustomobject]@{
            VolumeRoot       = Protect-CsvCell $k
            EncryptionStatus = Protect-CsvCell $script:EncCache[$k]
            NeedsManualCheck = ([string]$script:EncCache[$k]).StartsWith('Unknown')
        }
    }
    $encRows | Export-Csv -LiteralPath $EncCsv -NoTypeInformation -Encoding UTF8 -Force
}

# --------------------------------------------------------------------------- #
#  Summary
# --------------------------------------------------------------------------- #
$summary = @"
CUI Triage Toolkit - scan summary
=================================
Scan root         : $SharePathFull
Completed         : $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
Duration          : $([Math]::Round($sw.Elapsed.TotalMinutes,1)) minutes
Files enumerated  : $total
Content-scanned   : $($stats.Scanned)
Flagged for review: $($stats.Flagged)   -> $ReportCsv
Not inspected     : $($stats.NotInspected)   -> $NotInspCsv
Errors            : $($stats.Errors)   -> $ErrorsCsv
Skipped (resume)  : $($stats.Skipped)

Evidence artifacts
------------------
Directories ACL-mapped : $($script:AclCache.Count)   -> $script:AccessCsv
Volumes/shares checked : $($script:EncCache.Count)   -> $EncCsv
Broad-access findings  : $(@($script:AclCache.Values | Where-Object { $_ -and -not $_.StartsWith('ACL read failed') }).Count) directories with Everyone / Domain Users / Authenticated Users grants

NEXT STEP: open cui-scan-report.csv in Excel, review each row, and put
MOVE or KEEP in the Action column. Then run Move-CUI.ps1 with the reviewed CSV.
Also skim cui-scan-notinspected.csv - those files were NOT content-checked.
The report directory contains CUI-derived content - protect it accordingly.
"@
Set-Content -LiteralPath $SummaryTxt -Value $summary -Encoding UTF8
Write-Host $summary -ForegroundColor Green
