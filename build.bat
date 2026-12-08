@echo off
rem ============================================================
rem  Build WorkDayTimer.exe using the C# compiler that ships
rem  with Windows (.NET Framework 4.x). No installs needed.
rem ============================================================
setlocal
cd /d "%~dp0"

set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist "%CSC%" set CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not exist "%CSC%" (
    echo [ERROR] csc.exe not found. .NET Framework 4.x is required
    echo         (it is built into Windows 10 / 11).
    pause
    exit /b 1
)

echo Compiling WorkDayTimer.exe ...
"%CSC%" /nologo /target:winexe /platform:anycpu /optimize+ /out:WorkDayTimer.exe /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll Program.cs

if errorlevel 1 (
    echo [ERROR] Build failed.
    pause
    exit /b 1
)

echo.
echo [OK] Done: WorkDayTimer.exe
echo      Run it - the app lives in the system tray.
pause
