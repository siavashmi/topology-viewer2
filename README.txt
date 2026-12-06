TOPOLOGY VIEWER - WINDOWS EXE BUILD PACKAGE

RECOMMENDED: BUILD ONLINE WITH GITHUB ACTIONS (no Python installation needed on your PC)

1. Download and extract this ZIP.
2. Open https://github.com/ and sign in (create a free account if needed).
3. Click the + button (top-right) > New repository.
4. Name it: topology-viewer
5. Choose Public or Private, then click Create repository.
6. On the empty repository page, choose "uploading an existing file".
7. Upload the CONTENTS of this extracted folder, including the hidden
   .github folder. The repository must show:
      topology_viewer.py
      requirements.txt
      .github/workflows/build-windows-exe.yml
8. Click Commit changes.
9. Open the repository's Actions tab.
10. Select "Build Topology Viewer Windows EXE" on the left.
11. Click "Run workflow" > green "Run workflow" button.
12. Wait until the run finishes with a green check mark.
13. Open that completed run, scroll to Artifacts, and download
    "TopologyViewer-Windows-EXE".
14. Extract the downloaded artifact ZIP. It contains TopologyViewer.exe.

The GitHub workflow builds on a Windows runner, where standard Python includes
Tkinter/Tcl-Tk. Tkinter is NOT a pip package and must not be added to
requirements.txt. This package intentionally leaves your Tkinter application
code intact.

IMPORTANT EXCEL NOTE
Your script expects a workbook named:
BUSHEHR-L3-Topology-siavash-2.xlsx
That workbook was not included with the source you sent. The application still
starts without it and displays "Excel not found - use Open Excel...". Use the
Open Excel... button to select your workbook, or upload the workbook alongside
the source and add it to the repository if you want it bundled/available by
name. Do not upload confidential network topology data to a Public repository.

LOCAL BUILD ALTERNATIVE
On a Windows PC with Python 3.11 installed, double-click build_windows.bat.
The executable will be created at dist\TopologyViewer.exe.

The EXE is unsigned. Windows SmartScreen or antivirus may show a warning for
newly built unsigned executables. Only run it if you trust the source and build.
