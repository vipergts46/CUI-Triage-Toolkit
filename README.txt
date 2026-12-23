# CUI Triage Toolkit

A two-phase, human-in-the-loop toolkit for cleaning up a share where files were
bulk-moved under the assumption they were CUI. It scans every file's **content**
for CUI markings and CUI-indicative patterns, produces a review report, and then
moves only the files a human approves — leaving everything else untouched.

Runs on stock **Windows PowerShell 5.1** (any Win10 / Server 2016+). No installs:
the `tools\` folder contains portable Xpdf (PDF text extraction) and Tesseract
(OCR). Copy the whole folder to a machine that can reach the share and run it.

## Workflow

```
Phase 1  Scan-CUI.ps1   read-only scan  ->  cui-scan-report.csv
Phase 2  (human)        review in Excel ->  set Action = MOVE or KEEP per row
Phase 3  Move-CUI.ps1 -WhatIf           ->  preview the exact moves
Phase 4  Move-CUI.ps1                   ->  audited move to the enclave
```

### First-time setup on the scan machine

The zip comes from the internet, so Windows tags every file with Mark-of-the-Web
and PowerShell will nag (or block) per file. After extracting, clear it once:

```powershell
Get-ChildItem -Path .\CUI-Triage-Toolkit -Recurse | Unblock-File
```

Run the scripts with an explicit path prefix (PowerShell never loads commands
from the current directory by name alone): `.\Scan-CUI.ps1 ...`

### Phase 1 — Scan (changes nothing)

```powershell
.\Scan-CUI.ps1 -SharePath \\FS01\CUI-Staging -ReportDir C:\CUI-Triage\run1
```

Useful switches:

| Switch | Effect |
|---|---|
| `-SkipOcr` | Fast first pass — skip OCR of scanned PDFs/images (they're listed in `notinspected.csv` instead) |
| `-Resume` | Continue an interrupted run in the same `-ReportDir` (already-processed files are skipped) |
| `-MaxOcrPages 5` | OCR only the first N pages of each scanned PDF (markings are on page 1 in practice) |
| `-MaxFileSizeMB 200` | Files larger than this are listed for manual review instead of scanned |
| `-PatternFile` | Use an alternate rules file |

Outputs in `-ReportDir`:

- **cui-scan-report.csv** — flagged files: matched rules, confidence, a snippet of the matching text, extraction method, and an empty `Action` column
- **cui-scan-notinspected.csv** — files whose *content* could not be checked (CAD, unknown binaries, oversized, OCR skipped). Skim this — don't ignore it
- **cui-scan-errors.csv** — files that errored (locked, corrupt, path too long)
- **cui-scan-summary.txt** — run totals

What gets content-inspected: modern Office (docx/xlsx/pptx incl. headers/footers,
notes and masters — where CUI banners live), legacy Office and .msg (binary string
extraction), PDF (text layer via pdftotext; near-zero text triggers OCR), images
(OCR), and plain-text formats (txt/csv/rtf/eml/html/…). Everything else is checked
by file/folder **name** against `filenameKeywords` and listed for manual review.

### Phase 2 — Review

Open `cui-scan-report.csv` in Excel. For each row set **Action** to `MOVE` or
`KEEP` (case-insensitive; blank = ignored = nothing happens to that file).
The `Confidence` column helps prioritize: `High` = explicit marking found;
`Medium` = pattern that suggests CUI (contract numbers, SSNs, keywords in a
filename, tokens found in raw binary extraction) — review these carefully.
Save as CSV (keep the format).

### Phase 3 & 4 — Move

```powershell
# Preview - prints every intended move, touches nothing
.\Move-CUI.ps1 -ReportPath C:\CUI-Triage\run1\cui-scan-report.csv `
               -SourceRoot \\FS01\CUI-Staging `
               -DestinationRoot \\FS01\CUI-Enclave -WhatIf

# Real move
.\Move-CUI.ps1 -ReportPath C:\CUI-Triage\run1\cui-scan-report.csv `
               -SourceRoot \\FS01\CUI-Staging `
               -DestinationRoot \\FS01\CUI-Enclave
```

- Only rows with `Action = MOVE` are touched; folder structure is recreated under the destination
- Every move is **copy → SHA-256 verify → delete source**. A failure at any step leaves the source in place and is logged — data is never at risk
- Original modified/created timestamps are preserved; name collisions get ` (1)` suffixes, never overwritten
- **cui-move-log.csv** records timestamp, operator, source, destination, hash, and result for every row — keep it as your audit artifact for the assessor
- `-LeaveBreadcrumb` drops a small `<name>.MOVED-TO-CUI-ENCLAVE.txt` note at each original location so users know where the file went

Safe to re-run: already-moved files log as `SKIPPED / Source file not found`.

## Tuning detection — cui-patterns.json

Rules ship in two tiers: **High** (explicit markings: CUI banners and tokens —
both the `CUI//` and `CONTROLLED//` banner forms, FOUO/SBU/LES, Distribution
Statements B–F, NOFORN, ITAR/EAR/export-control language, DFARS
252.204-7012/-7019/-7020/-7021, CTI/CDI phrases, and registry-category
vocabulary: CEII, UCNI, NNPI, SSI/49 CFR 1520, PCII, Source Selection/FAR
3.104, DoD Critical Infrastructure Security Information) and **Medium**
(DoD contract-number formats, dashed SSNs, Safeguards Information/10 CFR
73.21, Federal Contract Information/FAR 52.204-21).

Two lists you should customize per customer:

- `customerKeywords` — program names, contract numbers, codewords for this
  customer's DoD work. Matched case-insensitively in file content **and** filenames.
- `filenameKeywords` — substrings that flag uninspectable files by name/path
  (boundary-anchored, so `cui` will not match "circuit").

Core acronym rules (CUI, SBU, NOFORN) are case-sensitive and word-boundary
anchored (`CUI` matches; `cui` inside a word doesn't). Category acronyms
(CEII, UCNI, NNPI, PCII) match case-insensitively but stay word-boundary
anchored. All short-token hits found only via raw binary extraction of
legacy files are automatically downgraded to Medium.

## Practical notes

- **Throughput**: expect roughly 1–5 files/sec without OCR; OCR pages take a few
  seconds each. For big shares: run `-SkipOcr` first for quick wins, then a full
  run overnight, or use `-Resume` across sessions.
- **Long paths**: enumeration is long-path-safe (robocopy listing). If files
  deeper than 260 characters show up in `cui-scan-errors.csv`, enable long paths
  (GPO: *Enable Win32 long paths*, or `HKLM\SYSTEM\CurrentControlSet\Control\FileSystem\LongPathsEnabled = 1`)
  and re-run with `-Resume`.
- **Permissions/ACLs**: run as an account with read access everywhere (scan) and
  modify on source + write on destination (move). Files moved across volumes/shares
  inherit the **destination's** ACLs — usually exactly what you want for an enclave.
  Lock down the enclave's NTFS/share permissions before moving files in.
- **What this is not**: a scanner is a triage aid, not an authority. Unmarked CUI
  with no detectable pattern will not be flagged, and OCR can miss poor-quality
  scans. The `notinspected.csv` list plus spot-checking is your safety net, and
  the human review step is the control that makes this defensible in an audit.
- **False-positive reality check**: `Medium` rows are expected to be mostly noise
  (any vendor doc quoting DFARS, HR spreadsheets with SSNs that are PII-but-not-CUI,
  etc.). That's by design — cheap to review, expensive to miss.

## Bundled tools & licenses

- `tools\xpdf\` — pdftotext/pdftopng/pdftoppm/pdfinfo from Xpdf 4.06
  (© Glyph & Cog, GPL — see COPYING files)
- `tools\tesseract\` — Tesseract OCR 5.4 + English traineddata (Apache 2.0 — see LICENSE)

If `tools\` is removed, the scripts degrade gracefully: PDFs fall back to binary
string extraction and OCR-dependent files are listed for manual review.

## Also in this repo

**[CMMC-Artifact-Hash](CMMC-Artifact-Hash/)** — a corrected copy of the DoD CMMC
artifact hashing script. Requires PowerShell 7. See its own `README.txt`.
