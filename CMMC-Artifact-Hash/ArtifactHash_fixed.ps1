<#
.SYNOPSIS
    Hash artifacts for a CMMC Assessment to maintain integrity in the event
    any files are needed in the future
.DESCRIPTION
    Corrected copy of the DoD script v1.12 (CMMC Hashing Guide v2.14, Appendix A).
    This is NOT an official DoD release.

    Unchanged: SHA-256, the log layout and the output file names. For a normal set of
    files the two logs are the same as the ones the DoD script writes.

    Corrected:
      1. Names with [ ] are read literally and are no longer left out of the zip.
      2. The zip keeps the folder structure, so files with the same name do not collide.
      3. The zip is read back and every file is checked against the hash list.
         HashedArtifacts.zip only appears if that check passes.
      4. The script stops if any file or folder cannot be read, instead of leaving it out.
      5. The script's own earlier output files are not hashed as artifacts.
      6. Names with accents or other non-English characters are written correctly.
      7. Very long paths are not cut off in the log.
      8. A failed run returns an error code and never prints SCRIPT COMPLETE.

    Added: CMMCArtifactHashes_RelativePaths.csv, a sorted list with paths relative to the
    artifact folder. Two parties can compare it directly, wherever their copies are stored.
.PARAMETER ArtifactRootDirectory
    The folder that holds the assessment artifacts (or a single file)
.PARAMETER ArtifactOutputDirectory
    The existing folder for the logs and the zip. Use a folder outside the artifact folder.
#>
param
(
    [Parameter(mandatory=$false)][string]$ArtifactRootDirectory = ".",
    [Parameter(mandatory=$false)][string]$ArtifactOutputDirectory = "."
)
$version = "1.12 + local fix 2"

function Stop-Run ([string] $message)
{
    [Console]::Error.WriteLine("SCRIPT FAILED: $message")
    exit 1
}

if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Error "This script requires PowerShell 7.0 or higher. Current version: $($PSVersionTable.PSVersion)"
    exit 1
}
if ("$($ExecutionContext.SessionState.LanguageMode)" -ne "FullLanguage") {
    Write-Error "PowerShell is restricted on this computer ($($ExecutionContext.SessionState.LanguageMode)), usually by an application control policy. Run this on an approved computer that allows it."
    exit 1
}

$ErrorActionPreference = "Stop"
$logName = "CMMCAssessmentArtifacts.log"
$logHashName = "CMMCAssessmentLogHash.log"
$zipName = "HashedArtifacts.zip"
$listName = "CMMCArtifactHashes_RelativePaths.csv"

function WriteLog ([string] $filePath, [object] $fileContent)
{
    #UTF-8 without a byte order mark is the same as ASCII unless a name needs more than ASCII
    Out-File -LiteralPath $filePath -Force -Encoding utf8NoBOM -InputObject $fileContent -Width 40000
}

ECHO "Artifact Hashing Script Version $version"
$tempZip = $null
try
{
    foreach ($location in $ArtifactRootDirectory, $ArtifactOutputDirectory)
    {
        ECHO "Verifying existence of $location"
        if (-not (Test-Path -LiteralPath $location)) { Stop-Run "Location $location does not exist" }
    }
    $rootItem = Get-Item -LiteralPath $ArtifactRootDirectory -Force
    $outItem = Get-Item -LiteralPath $ArtifactOutputDirectory -Force
    if ($outItem -isnot [System.IO.DirectoryInfo]) { Stop-Run "The output location must be a folder: $ArtifactOutputDirectory" }
    $rootIsDirectory = $rootItem -is [System.IO.DirectoryInfo]
    $base = if ($rootIsDirectory) { $rootItem.FullName } else { $rootItem.DirectoryName }

    $logPath = Join-Path $outItem.FullName $logName
    $logHashPath = Join-Path $outItem.FullName $logHashName
    $zipPath = Join-Path $outItem.FullName $zipName
    $listPath = Join-Path $outItem.FullName $listName
    $tempZip = Join-Path $outItem.FullName "HashedArtifacts.unverified.zip"
    $ownOutput = $logPath, $logHashPath, $zipPath, $listPath, $tempZip

    #List every item. -ErrorAction Stop means an unreadable folder ends the run.
    if ($rootIsDirectory)
    {
        $items = @(Get-ChildItem -LiteralPath $rootItem.FullName -Recurse -Force -ErrorAction Stop)
        $links = @($items | Where-Object { $_ -is [System.IO.DirectoryInfo] -and $_.LinkType })
        if ($links.Count -gt 0) { Stop-Run "Linked folders are not followed, so their files would be missed. Replace them with real folders: $($links.FullName -join '; ')" }
        $files = @($items | Where-Object { $_ -is [System.IO.FileInfo] -and $ownOutput -notcontains $_.FullName })
        $skipped = @($items | Where-Object { $_ -is [System.IO.FileInfo] -and $ownOutput -contains $_.FullName })
        if ($skipped.Count -gt 0) { ECHO "Not hashed, because they are this script's own earlier output: $($skipped.Name -join ', ')" }
    }
    else { $files = @($rootItem) }
    if ($files.Count -eq 0) { Stop-Run "No files were found in $ArtifactRootDirectory" }

    #Remove earlier output so a failed run cannot be mistaken for a good one
    foreach ($old in $ownOutput) { if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Force } }

    $hashedFiles = @(foreach ($file in $files) { Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256 -ErrorAction Stop })
    if ($hashedFiles.Count -ne $files.Count) { Stop-Run "$($files.Count) files were found but $($hashedFiles.Count) were hashed" }

    #Relative path -> hash, sorted the same way on every computer
    $expected = [System.Collections.Generic.SortedDictionary[string,string]]::new([System.StringComparer]::Ordinal)
    foreach ($h in $hashedFiles) { $expected.Add([System.IO.Path]::GetRelativePath($base, $h.Path).Replace([System.IO.Path]::DirectorySeparatorChar, [char]'/'), $h.Hash) }

    ECHO "Creating zip archive of hashed files"
    $zip = [System.IO.Compression.ZipFile]::Open($tempZip, [System.IO.Compression.ZipArchiveMode]::Create)
    try
    {
        foreach ($name in $expected.Keys)
        {
            $source = [System.IO.Path]::Combine($base, $name.Replace([char]'/', [System.IO.Path]::DirectorySeparatorChar))
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $source, $name)
        }
    }
    finally { $zip.Dispose() }

    #Read the zip back and compare every file to the hash list
    $bad = [System.Collections.Generic.List[string]]::new()
    $seen = 0
    $zip = [System.IO.Compression.ZipFile]::OpenRead($tempZip)
    try
    {
        foreach ($entry in $zip.Entries)
        {
            $stream = $entry.Open()
            try { $hash = (Get-FileHash -InputStream $stream -Algorithm SHA256).Hash } finally { $stream.Dispose() }
            $seen++
            if (-not $expected.ContainsKey($entry.FullName) -or $expected[$entry.FullName] -ne $hash) { $bad.Add($entry.FullName) }
        }
    }
    finally { $zip.Dispose() }
    if ($bad.Count -gt 0) { Stop-Run "These files changed while the script was running. Close them and run again: $($bad -join '; ')" }
    if ($seen -ne $expected.Count) { Stop-Run "$($expected.Count) files were hashed but $seen are in the zip" }

    ECHO "Writing artifact file listing to $logPath"
    WriteLog $logPath $hashedFiles
    ECHO "Writing hashed value of artifact file listing to $logHashPath"
    WriteLog $logHashPath (Get-FileHash -LiteralPath $logPath -Algorithm SHA256)
    $csv = @('"SHA256","File"') + @(foreach ($p in $expected.GetEnumerator()) { '"{0}","{1}"' -f $p.Value, $p.Key.Replace('"', '""') })
    [System.IO.File]::WriteAllText($listPath, (($csv -join "`n") + "`n"), [System.Text.UTF8Encoding]::new($false))
    Move-Item -LiteralPath $tempZip -Destination $zipPath -Force
    ECHO "Zip check passed: $seen of $($files.Count) files are in the zip and match the hash list"

    #Things a person should look at. They do not stop the run.
    $check = [ordered]@{
        "Empty files (0 bytes)"                                      = @($files | Where-Object { $_.Length -eq 0 })
        "SharePoint failed-download notes instead of the real file"  = @($files | Where-Object { $_.Name -like '*_Error.txt' -or $_.Name -like '*All_Errors.txt' })
        "System or temporary files"                                  = @($files | Where-Object { $_.Name -in '.DS_Store','Thumbs.db','desktop.ini' -or $_.Name -like '~$*' })
        "Names Windows cannot extract"                               = @($files | Where-Object { $_.Name -match '[<>:"|?*\\]|[ .]$' })
    }
    foreach ($title in $check.Keys)
    {
        if ($check[$title].Count -gt 0)
        {
            ECHO "CHECK - ${title}: $($check[$title].Count)"
            $check[$title] | Select-Object -First 10 | ForEach-Object { ECHO "    $([System.IO.Path]::GetRelativePath($base, $_.FullName))" }
        }
    }
    $caseClash = @($expected.Keys | Group-Object { $_.ToLowerInvariant() } | Where-Object Count -gt 1)
    if ($caseClash.Count -gt 0) { ECHO "CHECK - Names that differ only by capital letters (they overwrite each other on Windows and macOS): $($caseClash.Count)"; $caseClash | Select-Object -First 10 | ForEach-Object { ECHO "    $($_.Group -join ' / ')" } }
    $longPaths = @($expected.Keys | Where-Object { $_.Length -gt 200 })
    if ($longPaths.Count -gt 0) { ECHO "CHECK - $($longPaths.Count) paths are over 200 characters. Extract the zip to a short folder such as C:\E, or turn on Windows long paths." }
    ECHO "SCRIPT COMPLETE"
}
catch { Stop-Run "$_" }
finally { if ($tempZip -and (Test-Path -LiteralPath $tempZip)) { Remove-Item -LiteralPath $tempZip -Force } }
