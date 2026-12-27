@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "SLIDE_ID=909e9c7f-d872-4751-bd47-c797fad16de0"
set "SLIDE_REG=HKCU\Software\Microsoft\Office\16.0\Wef\Developer"
if not defined LOCALAPPDATA goto failed
set "SLIDE_DIR=%LOCALAPPDATA%\SlideCount"
set "SLIDE_XML=%SLIDE_DIR%\SlideCount.xml"
set "SOURCE=%~dp0SlideCount.xml"
if not exist "%SOURCE%" goto failed
"%SystemRoot%\System32\findstr.exe" /l /c:"%SLIDE_ID%" "%SOURCE%" >nul || goto failed
if exist "%SLIDE_XML%" (
  "%SystemRoot%\System32\findstr.exe" /l /c:"%SLIDE_ID%" "%SLIDE_XML%" >nul || goto conflict
)
"%SystemRoot%\System32\reg.exe" query "%SLIDE_REG%" /v "%SLIDE_ID%" >nul 2>&1
if not errorlevel 1 (
  "%SystemRoot%\System32\reg.exe" query "%SLIDE_REG%" /v "%SLIDE_ID%" | "%SystemRoot%\System32\findstr.exe" /i /l /e /c:"%SLIDE_XML%" >nul || goto conflict
)
echo SlideCount - Personal test installation for PowerPoint
echo Quit PowerPoint before continuing.
echo Manifest path "%SLIDE_XML%"
echo This registers SlideCount as a development add-in for the current user.
echo Registry key "%SLIDE_REG%" and value "%SLIDE_ID%"
echo Hosted at @PANE_URL@
echo The add-in can read and write the open presentation.
echo Updates replace the existing SlideCount manifest.
"%SystemRoot%\System32\choice.exe" /C YN /N /M "Register SlideCount? [Y/N] "
if not "%ERRORLEVEL%"=="1" exit /b 1
if not exist "%SLIDE_DIR%" mkdir "%SLIDE_DIR%"
copy /y "%SOURCE%" "%SLIDE_XML%" >nul || goto failed
"%SystemRoot%\System32\reg.exe" add "%SLIDE_REG%" /v "%SLIDE_ID%" /t REG_SZ /d "%SLIDE_XML%" /f >nul || goto failed
echo Registered. Start PowerPoint and choose SlideCount under Home - Add-ins.
pause
exit /b 0

:conflict
echo Another registration or file exists. No changes were made.
pause
exit /b 1

:failed
echo Registration failed. Extract the ZIP, then run this file from the folder containing SlideCount.xml.
pause
exit /b 1
