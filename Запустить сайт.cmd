@echo off
cd /d "%~dp0"
where node.exe >nul 2>nul
if errorlevel 1 goto bundled
node.exe -e "process.exit(Number(process.versions.node.split('.')[0]) >= 20 ? 0 : 1)"
if errorlevel 1 goto bundled
node.exe local.mjs --open
goto done
:bundled
set "OZON_NODE=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"
if not exist "%OZON_NODE%" goto missing
"%OZON_NODE%" local.mjs --open
goto done
:missing
echo Install Node.js 20 or newer from https://nodejs.org/ and launch this file again.
pause
exit /b 1
:done
if errorlevel 1 pause

