@echo off
rem ============================================================================
rem ePDM for SOLIDWORKS (ePDM-uk): builds the add-in and puts everything the add-in folder
rem needs into dist\ePDM-SolidWorks-Addon (and a zip next to it).
rem
rem Needs: the .NET SDK (8 or newer, https://dotnet.microsoft.com/download) and internet access
rem to nuget.org for the first build (SOLIDWORKS interop and .NET Framework 4.8 reference
rem packages). SOLIDWORKS itself is not needed for this step.
rem
rem The whole build output goes to build.log next to this file.
rem
rem The compiled macros EasyPDMUpload.swp / EasyPDMDownload.swp cannot be built here: only
rem SOLIDWORKS writes them (see UPDATE-uk.md). The dist folder is NOT emptied, so .swp files
rem already saved there stay; .swp files lying next to this script are copied in too.
rem ============================================================================
setlocal
cd /d "%~dp0"
set "LOG=%~dp0build.log"
set "OUT=dist\ePDM-SolidWorks-Addon"
set "DLL=Addin\bin\Release\net48\EasyPDM.SolidWorks.Addin.dll"

echo ePDM SolidWorks add-in build %DATE% %TIME% > "%LOG%"

where dotnet >> "%LOG%" 2>&1
if errorlevel 1 (
  echo The .NET SDK was not found. Install it from https://dotnet.microsoft.com/download and run this again.
  echo dotnet not found >> "%LOG%"
  pause
  exit /b 1
)
dotnet --list-sdks >> "%LOG%" 2>&1
dotnet --list-sdks | findstr /r "[0-9]" >nul
if errorlevel 1 (
  echo Only the .NET runtime is installed, not the SDK. Install the .NET SDK from
  echo https://dotnet.microsoft.com/download ^(".NET SDK", not ".NET Runtime"^) and run this again.
  pause
  exit /b 1
)

echo Building the add-in... ^(details in build.log^)
if exist "%DLL%" del /q "%DLL%"
dotnet build Addin\EasyPDM.SolidWorks.Addin.csproj -c Release >> "%LOG%" 2>&1
if errorlevel 1 goto failed
if not exist "%DLL%" goto failed

if not exist "%OUT%" mkdir "%OUT%"
for %%F in ("%DLL%" "Addin\install.cmd" "Addin\uninstall.cmd" "Addin\README.md" "EasyPDMUpload.bas" "EasyPDMDownload.bas" "LICENSE" "UPDATE-uk.md") do (
  copy /y "%%~F" "%OUT%\" >> "%LOG%" 2>&1
  if errorlevel 1 (
    echo Could not copy %%~F - see build.log.
    pause
    exit /b 1
  )
)
if exist "EasyPDMUpload.swp" copy /y "EasyPDMUpload.swp" "%OUT%\" >> "%LOG%" 2>&1
if exist "EasyPDMDownload.swp" copy /y "EasyPDMDownload.swp" "%OUT%\" >> "%LOG%" 2>&1

if exist "dist\ePDM_SolidWorks_Addin_uk.zip" del /q "dist\ePDM_SolidWorks_Addin_uk.zip"
powershell -NoProfile -Command "Compress-Archive -Path 'dist\ePDM-SolidWorks-Addon' -DestinationPath 'dist\ePDM_SolidWorks_Addin_uk.zip' -Force" >> "%LOG%" 2>&1

echo.
echo Done: %OUT%
echo   EasyPDM.SolidWorks.Addin.dll - built
if exist "%OUT%\EasyPDMUpload.swp" (echo   EasyPDMUpload.swp - present) else (echo   EasyPDMUpload.swp - MISSING, compile it in SOLIDWORKS ^(UPDATE-uk.md, step 3^))
if exist "%OUT%\EasyPDMDownload.swp" (echo   EasyPDMDownload.swp - present) else (echo   EasyPDMDownload.swp - MISSING, take it from the old installation or compile it ^(UPDATE-uk.md, step 3^))
pause
exit /b 0

:failed
echo.
echo BUILD FAILED - the add-in DLL was not produced. The last lines of build.log:
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' -Tail 25"
echo.
echo Send build.log (in this folder) for a fix.
pause
exit /b 1
