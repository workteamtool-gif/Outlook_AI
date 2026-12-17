@echo off
setlocal
cd /d "%~dp0"

rem --- Locate MSBuild + vstest under any Visual Studio install ---
rem NOTE: no parenthesized blocks may contain paths with (x86) - cmd breaks.
set "MSBUILD="
set "VSTEST="

rem 1) vswhere: asks the VS installer registry where things really are.
set "VSWHERE=C:\Program Files (x86)\Microsoft Visual Studio\Installer\vswhere.exe"
if not exist "%VSWHERE%" goto :NoVswhere
for /f "delims=" %%F in ('"%VSWHERE%" -latest -find MSBuild\**\MSBuild.exe 2^>nul') do if not defined MSBUILD set "MSBUILD=%%F"
for /f "delims=" %%F in ('"%VSWHERE%" -latest -find Common7\IDE\CommonExtensions\Microsoft\TestWindow\vstest.console.exe 2^>nul') do if not defined VSTEST set "VSTEST=%%F"
goto :AfterFind

:NoVswhere
rem 2) Fallback: recursive search of the standard VS roots.
call :FindExe "C:\Program Files\Microsoft Visual Studio" MSBuild.exe MSBUILD
call :FindExe "C:\Program Files\Microsoft Visual Studio" vstest.console.exe VSTEST
call :FindExe "C:\Program Files (x86)\Microsoft Visual Studio" MSBuild.exe MSBUILD
call :FindExe "C:\Program Files (x86)\Microsoft Visual Studio" vstest.console.exe VSTEST
goto :AfterFind

:FindExe
rem %~1 = root folder, %~2 = exe name, %~3 = variable to set
if not exist "%~1" goto :EOF
if defined %~3 goto :EOF
for /f "delims=" %%F in ('dir /b /s "%~1\%~2" 2^>nul') do if not defined %~3 set "%~3=%%F"
goto :EOF

:AfterFind
if defined MSBUILD goto :HaveMsbuild
echo MSBUILD not found under the standard Visual Studio folders.
echo If Visual Studio is installed elsewhere, tell Claude where, or edit the
echo MSBUILD path at the top of this file manually.
pause
exit /b 1

:HaveMsbuild
if defined VSTEST goto :HaveVstest
echo vstest.console.exe not found under the Visual Studio install.
echo Build cannot run tests without it - install the test components.
pause
exit /b 1

:HaveVstest
echo Using MSBuild: %MSBUILD%
echo Using VSTest:  %VSTEST%
echo.

echo === BUILD ===
"%MSBUILD%" VSTO2\OutlookAI.sln /restore /p:RestorePackagesConfig=true /p:Configuration=Debug /p:Platform="Any CPU"
if errorlevel 1 goto :BuildFailed
echo BUILD OK.
echo.
echo === TESTS ===
"%VSTEST%" VSTO2\OutlookAI.Tests\bin\Debug\net472\OutlookAI.Tests.dll
set "TESTEXIT=%ERRORLEVEL%"
echo.
if not "%TESTEXIT%"=="0" goto :TestsFailed
echo ALL TESTS PASSED.
pause
exit /b 0

:BuildFailed
echo.
echo BUILD FAILED - see errors above.
pause
exit /b 1

:TestsFailed
echo TESTS FAILED with exit code %TESTEXIT% - see failures above.
pause
exit /b %TESTEXIT%
