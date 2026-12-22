@echo off
rem Start-SolidWorks-Clean 2026.12.22.5: starts SolidWorks with a Windows TEMP folder that holds no user name.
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
set "PLATFORM="
rem Dropped on this file: the SolidWorks shortcut, SLDWORKS.exe or its folder.
if not "%~1"=="" call :given "%~1"
if defined SW goto :start

echo Looking for SolidWorks ...
rem A shortcut beside this file. The 3DEXPERIENCE edition starts only through the one its platform made.
for %%F in ("%HERE%SOLIDWORKS*.lnk") do call :given "%%~fF"
if defined SW goto :start
rem 1. The registry: App Paths, the class SldWorks.Application, SolidWorks' own setup entries and the uninstall entries.
set "HK=HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion"
call :default "%HK%\App Paths\SLDWORKS.exe"
if defined SW goto :start
call :value "HKCR\SldWorks.Application\CLSID"
if defined VALUE call :default "HKCR\CLSID\%VALUE%\LocalServer32"
if defined SW goto :start
for /f "tokens=3,*" %%A in ('%SYS%\reg.exe query "HKLM\SOFTWARE\SolidWorks" /s /v "SolidWorks Folder" 2^>nul') do call :folder "%%B"
if defined SW goto :start
for /f "tokens=2,*" %%A in ('%SYS%\reg.exe query "%HK%\Uninstall" /s /v InstallLocation 2^>nul ^| %SYS%\findstr.exe /i "SOLIDWORKS Dassault"') do call :folder "%%B"
if defined SW goto :start

rem 2. Folders whose name begins with SOLIDWORKS: in Program Files, then on every fixed drive (never network or USB drives).
call :folder "%ProgramFiles%\SOLIDWORKS Corp"
if defined SW goto :start
call :under "%ProgramFiles%\"
call :under "%ProgramFiles%\Dassault Systemes\"
if defined SW goto :start
for /f "tokens=1,3" %%A in ('%SYS%\reg.exe query "HKLM\SYSTEM\MountedDevices" 2^>nul ^| %SYS%\find.exe "DosDevices"') do call :drive "%%A" "%%B"
if defined SW goto :start

rem 3. Ask.
:ask
if defined PLATFORM goto :platform
echo.
echo SolidWorks was not found on this computer's drives or in its registry.
echo Drag the SolidWorks shortcut from your desktop, or SLDWORKS.exe, into this window and press Enter.
echo You can also close this window and drop the shortcut or SLDWORKS.exe onto this file.
echo To stop, press Enter alone.
:answer
set "ANSWER="
set /p "ANSWER=> "
if not defined ANSWER goto :notfound
set "ANSWER=%ANSWER:"=%"
if not defined ANSWER goto :notfound
call :given "%ANSWER%"
if defined SW goto :start
echo.
echo That is not SolidWorks: it needs the shortcut that starts it, or SLDWORKS.exe itself.
goto :ask

:platform
echo.
echo This is SOLIDWORKS 3DEXPERIENCE. It starts only through the desktop shortcut that the 3DEXPERIENCE platform made.
echo Drag that shortcut into this window and press Enter, or copy it into the folder of this file and start again.
echo Never send that shortcut to anybody: it holds your company's 3DEXPERIENCE ID and the name of your computer.
echo To stop, press Enter alone.
goto :answer

:start
set "TEMP=C:\cadmpeg-repro\tmp"
set "TMP=C:\cadmpeg-repro\tmp"
if /i "%~2"=="/find" goto :found
if /i "%~1"=="/find" goto :found
start "" "%SW%"
echo.
echo SolidWorks is starting with TEMP = C:\cadmpeg-repro\tmp
echo Next, in SolidWorks, run the TempProbe macro and read its box.
echo You can close this window.
pause
exit /b 0

:found
setlocal EnableDelayedExpansion
echo Found: !SW!
exit /b 0

:notfound
echo.
echo Nothing was started.
goto :stop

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

rem ---- Below: small routines. Each sets SW when it finds SLDWORKS.exe, and does nothing once SW is set. ----

:try
if defined SW exit /b 0
if /i not "%~nx1"=="SLDWORKS.exe" exit /b 0
if not exist "%~1" exit /b 0
echo "%~f1" | "%SYS%\find.exe" /i "3DEXPERIENCE" >nul && set "PLATFORM=1" && exit /b 0
set "SW=%~f1"
exit /b 0

:folder
rem An installation folder, or the folder that holds it.
if defined SW exit /b 0
if "%~1"=="" exit /b 0
call :try "%~1\SLDWORKS.exe"
for /d %%F in ("%~1\SOLIDWORKS*") do call :try "%%~F\SLDWORKS.exe"
exit /b 0

:under
rem Every folder named SOLIDWORKS... directly in this one (the path ends with a backslash).
if defined SW exit /b 0
for /d %%D in ("%~1SOLIDWORKS*") do call :folder "%%~D"
exit /b 0

:drive
rem One row of the drive list: \DosDevices\D: and what Windows knows the disk by. USB sticks and discs begin with "_??_" or "\??\".
if defined SW exit /b 0
set "DISK=%~1"
set "DISK=%DISK:~-2%"
set "KNOWN=%~2"
if /i "%KNOWN:~0,12%"=="5F003F003F00" exit /b 0
if /i "%KNOWN:~0,12%"=="5C003F003F00" exit /b 0
if not exist "%DISK%\" exit /b 0
call :under "%DISK%\"
if defined SW exit /b 0
for /d %%P in ("%DISK%\*") do call :under "%%~P\"
if defined SW exit /b 0
for /d %%P in ("%DISK%\*") do call :under "%%~P\Dassault Systemes\"
exit /b 0

:value
rem The default value of a registry key. Its label is translated, so the text is cut at REG_SZ.
set "VALUE="
set "LINE="
for /f "delims=" %%L in ('%SYS%\reg.exe query "%~1" /ve 2^>nul ^| %SYS%\find.exe "REG_SZ"') do set "LINE=%%L"
if not defined LINE exit /b 0
set "LINE=%LINE:"=%"
set "VALUE=%LINE:*REG_SZ    =%"
exit /b 0

:default
rem A program path in a default value, perhaps with a switch such as /Automation behind it.
if defined SW exit /b 0
call :value "%~1"
if not defined VALUE exit /b 0
for /f "delims=/" %%V in ("%VALUE%") do set "VALUE=%%V"
if "%VALUE:~-1%"==" " set "VALUE=%VALUE:~0,-1%"
call :try "%VALUE%"
exit /b 0

:given
if /i "%~1"=="/find" exit /b 0
call :try "%~1"
call :folder "%~1"
if defined SW exit /b 0
if /i not "%~x1"==".lnk" exit /b 0
if not exist "%~1" exit /b 0
rem Windows starts the right program from a shortcut, with this TEMP. It must name SLDWORKS.exe, or be called SOLIDWORKS and a year.
"%SYS%\findstr.exe" /i /m /c:"SLDWORKS.exe" "%~f1" >nul 2>nul && set "SW=%~f1"
if defined SW exit /b 0
echo "%~n1"| "%SYS%\findstr.exe" /i /r /c:"^.SOLIDWORKS[ 0-9]*.$" >nul && set "SW=%~f1"
if defined SW exit /b 0
rem The platform's shortcut starts CATSTART.exe, like those of its other programs, so its name must say SOLIDWORKS too.
echo "%~n1"| "%SYS%\find.exe" /i "SOLIDWORKS" >nul || exit /b 0
"%SYS%\findstr.exe" /i /m /c:"CATSTART.exe" "%~f1" >nul 2>nul && set "SW=%~f1"
exit /b 0
