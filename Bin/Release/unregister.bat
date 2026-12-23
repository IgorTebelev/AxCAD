@echo off
rem Removes the registration of the AxCAD control and Mcp2Com for the current user.
rem Every exe that is in this folder is processed; the ones that are missing are skipped.
rem Close Excel first. register.bat registers them again.
rem Run it with the parameter /q to skip the final pause (for scripts and installers).
cd /d "%~dp0"
for %%F in (Mcp2Com32.exe Mcp2Com64.exe AxCAD32.exe AxCAD64.exe) do (
  if exist "%%F" (
    echo Unregistering %%F
    "%%F" /unregserver /silent
  ) else (
    echo Skipped %%F: not in this folder
  )
)
echo.
echo Done.
if /i not "%~1"=="/q" pause
