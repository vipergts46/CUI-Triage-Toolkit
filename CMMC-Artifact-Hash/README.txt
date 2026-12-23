CMMC ARTIFACT HASH (corrected copy of the DoD script)
=====================================================

Hashes CMMC assessment evidence the way the DoD script does, and fixes cases
where that script leaves files out of the evidence zip while still printing
SCRIPT COMPLETE.

This is NOT an official DoD release. It is based on script v1.12 in Appendix A
of the CMMC Hashing Guide v2.14, September 2025 (DoD-CIO-00008).
If you use it for an assessment, tell your C3PAO.


FILES
-----
ArtifactHash_fixed.ps1   The corrected script. Use this one.
ArtifactHash.ps1         The DoD v1.12 script, for comparison only. Copied from
                         the guide's PDF, with its wrapped lines rejoined.
Run-Test.ps1             Runs both on dummy files and shows the difference.


REQUIREMENTS
------------
PowerShell 7 or later (check with: pwsh -v). Windows PowerShell 5.1 will not
work. PowerShell must be in Full Language mode, so it will not run where an
application control policy restricts scripts.


HOW TO RUN
----------
1. Put the final evidence in one folder on local storage that does not sync to
   SharePoint or OneDrive.
2. Create an empty output folder somewhere else.
3. Run:

   pwsh -ExecutionPolicy ByPass -File ./ArtifactHash_fixed.ps1 -ArtifactRootDirectory "C:\Evidence" -ArtifactOutputDirectory "C:\HashOutput"

4. Look for "Zip check passed" and then "SCRIPT COMPLETE".
   Read any lines that start with CHECK.

Do not open, rename or move the evidence after the run.


OUTPUT
------
CMMCAssessmentArtifacts.log             SHA-256 hash and path of every file
CMMCAssessmentLogHash.log               Hash of that log: the integrity hash
HashedArtifacts.zip                     Every hashed file, folders kept
CMMCArtifactHashes_RelativePaths.csv    Sorted list with relative paths. Use
                                        this to compare two copies.

The integrity hash covers full paths. Hashing identical files from a different
folder gives a different integrity hash, so compare copies file by file.


WHAT IS FIXED
-------------
The DoD v1.12 script reports SCRIPT COMPLETE when:
  - a name has square brackets, such as AC.L2-3.1.1[a]: left out of the zip
  - f[1].txt sits next to f1.txt: f1.txt is zipped twice, f[1].txt never
  - a file or folder cannot be read: left out of the log and the zip
  - there is a linked folder: its files are skipped with no warning
  - the evidence folder is empty

It also:
  - drops the folder structure, so files with the same name can overwrite
    each other when extracted
  - writes accented letters in names as "?"
  - cuts off very long paths in the log
  - hashes its own earlier output if run twice in the same folder
  - returns a success code after a failure

The corrected script fixes these. It also reads the zip back, checks every file
against the hash list, and creates HashedArtifacts.zip only if they all match.

The hashing and log layout are unchanged. For an ordinary set of files the
CMMCAssessmentArtifacts.log is identical to the one the DoD script writes.


TESTING
-------
pwsh -ExecutionPolicy ByPass -File ./Run-Test.ps1

It creates dummy files in a temporary folder, tests 8 cases, deletes the dummy
files and writes Test-Results.txt.

Tested on PowerShell 7.4.6 on Linux. The full script has not yet been tested on
Windows or natively on macOS. No warranty: check the results yourself.
