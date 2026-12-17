@echo off
rem Start-SolidWorks-Clean 2026.12.16.3: starts SolidWorks with a Windows TEMP folder that holds no user name.
rem SolidWorks writes its TEMP folder into every file it saves. Put this file in C:\cadmpeg-repro and double-click it.
rem It creates C:\cadmpeg-repro\tmp, sets TEMP and TMP for this SolidWorks only, and changes nothing else on the computer.
setlocal EnableExtensions DisableDelayedExpansion
set "SYS=%SystemRoot%\System32"
set "HERE=%~dp0"
echo "%HERE%" | "%SYS%\find.exe" /i "OneDrive" >nul && goto :personal
echo "%HERE%" | "%SYS%\find.exe" /i "\Users\" >nul || goto :neutral
echo "%HERE%" | "%SYS%\find.exe" /i "\Users\Public\" >nul || goto :personal
:neutral
"%SYS%\tasklist.exe" /FI "IMAGENAME eq SLDWORKS.exe" /NH 2>nul | "%SYS%\find.exe" /i "SLDWORKS.exe" >nul && goto :running
if not exist "C:\cadmpeg-repro\tmp\" mkdir "C:\cadmpeg-repro\tmp"
if not exist "C:\cadmpeg-repro\tmp\" goto :nofolder

set "SW="
set "LINE="
for /f "delims=" %%L in ('%SYS%\reg.exe query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\SLDWORKS.exe" /ve 2^>nul') do set "LINE=%%L"
if not defined LINE goto :folders
set "SW=%LINE:*REG_SZ    =%"
set "SW=%SW:"=%"
if exist "%SW%" goto :start
:folders
set "SW=%ProgramFiles%\SOLIDWORKS Corp\SOLIDWORKS\SLDWORKS.exe"
if exist "%SW%" goto :start
for /d %%D in ("%ProgramFiles%\SOLIDWORKS*") do if exist "%%~fD\SOLIDWORKS\SLDWORKS.exe" set "SW=%%~fD\SOLIDWORKS\SLDWORKS.exe"
if exist "%SW%" goto :start
echo.
echo SolidWorks was not found: no SLDWORKS.exe in the registry or in Program Files.
goto :stop

:start
set "TEMP=C:\cadmpeg-repro\tmp"
set "TMP=C:\cadmpeg-repro\tmp"
start "" "%SW%"
echo.
echo SolidWorks is starting with TEMP = C:\cadmpeg-repro\tmp
echo Next, in SolidWorks, run the TempProbe macro and read its box.
echo You can close this window.
pause
exit /b 0

:personal
echo.
echo This file is inside a personal folder or OneDrive, so nothing was started.
echo Make the folder C:\cadmpeg-repro, move this file into it and double-click it there.
goto :stop

:running
echo.
echo SolidWorks is already running, so its TEMP folder cannot be changed. Nothing was started.
echo Close every SolidWorks window, then double-click this file again.
goto :stop

:nofolder
echo.
echo The folder C:\cadmpeg-repro\tmp could not be created. Nothing was started.
:stop
pause
exit /b 1
