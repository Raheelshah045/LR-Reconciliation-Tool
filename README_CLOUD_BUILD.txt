LR RECONCILIATION TOOL — CLOUD WINDOWS EXE BUILD

This package is designed for the situation where the target bank computer has:
- no Python
- no PowerShell scripting
- no admin rights
- permission to run an approved standalone EXE

The target computer is NOT used to build the program.

BUILD METHOD
GitHub Actions builds the Windows EXE on a hosted Windows runner in the cloud.
Python and PyInstaller are installed only on that temporary build runner.
The target computer does not need Python, pip, PowerShell, or an installation.

HOW TO USE
1. Create a PRIVATE GitHub repository (or use a repository approved for this tool).
2. Upload the contents of this ZIP to the repository's main branch, preserving the
   .github/workflows/build-windows-exe.yml path.
3. Open the repository's Actions tab.
4. Select "Build Windows EXE" and click "Run workflow".
5. When it finishes successfully, open the run and download the artifact
   "LR-Reconciliation-Windows-EXE".
6. Extract the artifact ZIP. It contains LR_Reconciliation_Tool.exe.
7. Transfer the EXE using your bank's approved process and test on a copy of
   the workbooks. IT allowlisting may still be required by bank policy.

IMPORTANT
- The GitHub-hosted runner uses Python only for building; this is not the target PC.
- The target PC only receives the EXE.
- This workflow does not bypass AppLocker, WDAC, antivirus, allowlisting, or other
  endpoint controls.
- The EXE is unsigned in this workflow. If bank policy requires signed binaries,
  IT must sign or approve it.
- This package builds the current Python source as-is. Before production use,
  validate all lookup, DR/CR mapping, duplicate-key, reversal, and balance logic
  against known expected results.
- The resulting EXE size is determined by the actual build and is not guaranteed
  to fit under 10 MB. It is a single-file executable and may be larger.
