#Tests the DoD hashing script (v1.12) and the fixed version on dummy files only.
#Everything happens in a temporary folder that is deleted at the end. Results go to Test-Results.txt next to this file.
if ($PSVersionTable.PSVersion.Major -lt 7) { Write-Host "Please run this with pwsh (PowerShell 7), not powershell."; exit 1 }
$here = $PSScriptRoot
$pwsh = (Get-Process -Id $PID).Path
$work = Join-Path ([System.IO.Path]::GetTempPath()) ("hashtest_" + [guid]::NewGuid().ToString("N").Substring(0,8))
$out = [System.Collections.Generic.List[string]]::new()
function Say ($t) { Write-Host $t; $out.Add([string]$t) }
function NewFile ($path, $text) {
    [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
    [System.IO.File]::WriteAllText($path, $text)
}
$long = ("long-folder-name-" + ("x" * 60))
$cases = [ordered]@{
    "Plain names"                    = @{ root="in";    files=@("a/x.txt","b/y.txt") }
    "Brackets in file name"          = @{ root="in";    files=@("AC.L2-3.1.1[a]_x.txt","y.txt") }
    "Brackets in folder name"        = @{ root="in";    files=@("d[1]/x.txt","y.txt") }
    "f[1].txt next to f1.txt"        = @{ root="in";    files=@("f[1].txt","f1.txt") }
    "Same name in two folders"       = @{ root="in";    files=@("a/s.txt","b/s.txt") }
    "Brackets in evidence folder"    = @{ root="in[x]"; files=@("x.txt") }
    "Spaces in evidence folder"      = @{ root="in put"; files=@("a b/x y.txt","z.txt") }
    "Path longer than 260"           = @{ root="in";    files=@("$long/$long/$long/$long/x[a].txt","y.txt") }
}
$fixedOk = $true
try {
    Say "OS: $([System.Runtime.InteropServices.RuntimeInformation]::OSDescription)"
    Say "PowerShell: $($PSVersionTable.PSVersion)   Language mode: $($ExecutionContext.SessionState.LanguageMode)"
    Say "Date: $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
    $n = 0
    foreach ($name in $cases.Keys) {
        $n++; $c = $cases[$name]
        $root = Join-Path $work "c$n" $c.root
        foreach ($f in $c.files) { NewFile (Join-Path $root $f) "content of $f" }
        $want = @{}
        foreach ($f in $c.files) { $want[$f] = (Get-FileHash -LiteralPath (Join-Path $root $f)).Hash }
        Say ""; Say "[$n] $name"
        $logs = @{}
        foreach ($v in "ArtifactHash.ps1","ArtifactHash_fixed.ps1") {
            $o = Join-Path $work "c$n" ("out_" + $v.Replace(".ps1",""))
            [void][System.IO.Directory]::CreateDirectory($o)
            $txt = (& $pwsh -NoProfile -ExecutionPolicy ByPass -File (Join-Path $here $v) -ArtifactRootDirectory $root -ArtifactOutputDirectory $o 2>&1 | Out-String)
            $code = $LASTEXITCODE
            $log = Join-Path $o "CMMCAssessmentArtifacts.log"
            $rows = 0
            if (Test-Path -LiteralPath $log) {
                $rows = @(Get-Content -LiteralPath $log | Where-Object { $_ -match '^SHA256' }).Count
                $logs[$v] = (Get-FileHash -LiteralPath $log).Hash
            }
            #A file counts as kept if an entry with its content is in the zip
            $kept = 0; $paths = 0
            $zp = Join-Path $o "HashedArtifacts.zip"
            if (Test-Path -LiteralPath $zp) {
                $z = [System.IO.Compression.ZipFile]::OpenRead($zp)
                $have = @{}
                foreach ($e in $z.Entries) { $s = $e.Open(); $have[(Get-FileHash -InputStream $s).Hash] = $e.FullName; $s.Dispose() }
                $z.Dispose()
                foreach ($f in $c.files) { if ($have.ContainsKey($want[$f])) { $kept++; if ($have[$want[$f]] -ceq $f) { $paths++ } } }
            }
            $done = $txt -match 'SCRIPT COMPLETE'
            $total = $c.files.Count
            $good = $done -and $code -eq 0 -and $rows -eq $total -and $kept -eq $total -and $paths -eq $total
            if ($v -eq "ArtifactHash_fixed.ps1") { if (-not $good) { $fixedOk = $false }; $label = "Fixed"; $tag = if ($good) {"PASS"} else {"FAIL"} }
            else { $label = "DoD  "; $tag = if ($kept -eq $total) {"ok  "} else {"LOSS"} }
            Say ("  {0} {1}  logged {2}/{4}, in zip {3}/{4}, folder path kept {5}/{4}, said COMPLETE: {6}" -f $label,$tag,$rows,$kept,$total,$paths,$done)
            if ($label -eq "Fixed" -and -not $good) { Say $txt.Trim() }
        }
        if ($logs.Count -eq 2) { Say ("  Logs identical: " + ($logs["ArtifactHash.ps1"] -eq $logs["ArtifactHash_fixed.ps1"])) }
    }
    if ($IsWindows) {
        Say ""; Say "[Guide] The Windows command exactly as printed in the guide (powershell -command -ExecutionPolicy ByPass ...)"
        $g = Join-Path $work "guide"; NewFile (Join-Path $g "x.txt") "x"
        Copy-Item (Join-Path $here "ArtifactHash.ps1") $g
        Push-Location $g
        try { $t = (& powershell -command -ExecutionPolicy ByPass .\ArtifactHash.ps1 -ArtifactRootDirectory .\ -ArtifactOutputDirectory .\ 2>&1 | Out-String) } catch { $t = "$_" }
        Pop-Location
        Say ("  Worked: " + ($t -match 'SCRIPT COMPLETE')); Say ("  Output: " + (($t.Trim() -split "`r?`n" | Select-Object -First 4) -join " | "))
    }
    Say ""; Say ("RESULT: fixed script " + $(if ($fixedOk) {"PASSED"} else {"FAILED"}) + " all $($cases.Count) cases")
}
finally {
    $out | Set-Content -LiteralPath (Join-Path $here "Test-Results.txt")
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
}
if (-not $fixedOk) { exit 1 }
