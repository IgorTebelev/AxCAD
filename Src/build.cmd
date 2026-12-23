@echo off
rem Builds AxCAD (Win32 Release by default) and writes the result to build.log.
rem Close Excel first: a loaded AxCAD32.exe or AxCAD64.exe cannot be overwritten (LNK1104).
rem Usage: build.cmd [Win32^|x64] [Release^|Debug] [nopause]
setlocal
set "HERE=%~dp0"
set "PLAT=%~1"
if "%PLAT%"=="" set "PLAT=Win32"
set "CONF=%~2"
if "%CONF%"=="" set "CONF=Release"
set "LOG=%HERE%build.log"
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
set "MSBUILD="
if exist "%VSWHERE%" (
  for /f "usebackq delims=" %%i in (`"%VSWHERE%" -latest -prerelease -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do set "MSBUILD=%%i"
)
if "%MSBUILD%"=="" (
  echo MSBuild.exe not found. Install Visual Studio with the C++ desktop workload.> "%LOG%"
  echo MSBuild.exe not found. See build.log
  goto :end
)
echo Building %PLAT% %CONF% with "%MSBUILD%" ...
"%MSBUILD%" "%HERE%AxCAD.vcxproj" /p:Configuration=%CONF% /p:Platform=%PLAT% /m /nologo /v:minimal /fl /flp:logfile="%LOG%";verbosity=normal
set "RC=%ERRORLEVEL%"
echo.>> "%LOG%"
echo build.cmd exit code: %RC%>> "%LOG%"
if not "%RC%"=="0" goto :failed
echo Build succeeded. Log: %LOG%
goto :end
:failed
echo Build FAILED with code %RC%. Log: %LOG%
:end
if /i not "%~3"=="nopause" pause
endlocal
