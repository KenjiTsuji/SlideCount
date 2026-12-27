@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "SLIDE_ID=909e9c7f-d872-4751-bd47-c797fad16de0"
set "SLIDE_REG=HKCU\Software\Microsoft\Office\16.0\Wef\Developer"
if not defined LOCALAPPDATA goto missing
set "SLIDE_XML=%LOCALAPPDATA%\SlideCount\SlideCount.xml"
"%SystemRoot%\System32\reg.exe" query "%SLIDE_REG%" /v "%SLIDE_ID%" 2>nul | "%SystemRoot%\System32\findstr.exe" /i /l /e /c:"%SLIDE_XML%" >nul || goto missing
if exist "%SLIDE_XML%" (
  "%SystemRoot%\System32\findstr.exe" /l /c:"%SLIDE_ID%" "%SLIDE_XML%" >nul || goto missing
)
echo Quit PowerPoint. This removes the SlideCount registration for the current user.
echo XML "%SLIDE_XML%"
"%SystemRoot%\System32\choice.exe" /C YN /N /M "Unregister SlideCount and delete its XML file? [Y/N] "
if not "%ERRORLEVEL%"=="1" exit /b 1
"%SystemRoot%\System32\reg.exe" delete "%SLIDE_REG%" /v "%SLIDE_ID%" /f >nul || goto failed
if exist "%SLIDE_XML%" del "%SLIDE_XML%" || goto failed
echo Unregistered. Your presentations and page numbers are unchanged.
pause
exit /b 0

:missing
echo Matching SlideCount registration not found. No changes were made.
pause
exit /b 1

:failed
echo Unregistration failed. Check the manifest and registry entry.
pause
exit /b 1
