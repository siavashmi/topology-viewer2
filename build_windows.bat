@echo off
setlocal
cd /d "%~dp0"
echo Installing Python build dependencies...
py -3.11 -m pip install --upgrade pip pyinstaller openpyxl Pillow
if errorlevel 1 goto failed

echo Building TopologyViewer.exe...
py -3.11 -m PyInstaller --noconfirm --clean --onefile --windowed --name TopologyViewer --collect-all PIL --collect-all openpyxl topology_viewer.py
if errorlevel 1 goto failed

echo.
echo SUCCESS: dist\TopologyViewer.exe
pause
exit /b 0
:failed
echo.
echo BUILD FAILED. Check the error messages above.
pause
exit /b 1
