@echo off
setlocal
cd /d "%~dp0"
rem Optional arguments:
rem   fast        Run the production E2E suite in Chromium only.
rem               The default run and the worksheet suite still cover all three engines.
rem   no_install  Skip cleaning the npm cache and installing locked dependencies (npm ci).
set "FAST="
set "NO_INSTALL="

:parse_args
if "%~1"=="" goto :args_done
if /i "%~1"=="fast" (
  set "FAST=1"
  shift
  goto :parse_args
)
if /i "%~1"=="no_install" (
  set "NO_INSTALL=1"
  shift
  goto :parse_args
)
echo Usage: run_tests.cmd [fast] [no_install]
echo   fast        Run the production E2E suite in Chromium only.
echo   no_install  Skip installing locked dependencies (npm ci).
exit /b 2

:args_done

rem Node's ESM loader is case-sensitive on Windows. If the project was opened as c:\temp\excellightweb,
rem Vitest loads its modules twice and fails with "failed to find the current suite". Canonicalize the
rem drive and directory casing before running anything.
for /f "delims=" %%I in ('node -e "process.stdout.write(require('fs').realpathSync.native(process.argv[1]))" "%~dp0."') do set "ROOT=%%I"
if defined ROOT cd /d "%ROOT%"

if defined NO_INSTALL (
  echo [1/5] Skipping locked dependency installation...
) else (
  call npm cache clean --force
  echo [1/5] Installing locked dependencies...
  call npm ci
  if errorlevel 1 goto :failed
)

echo [2/5] Running typecheck, unit tests, and production build...
call npm run check
if errorlevel 1 goto :failed

echo [3/5] Installing Playwright browsers...
call npx playwright install chromium firefox webkit
if errorlevel 1 goto :failed

echo [4/5] Running the production E2E suite...
if defined FAST (
  echo       Fast mode: Chromium only.
  call npm run test:e2e -- --project=chromium
) else (
  call npm run test:e2e
)
if errorlevel 1 goto :failed

echo [5/5] Running the worksheet browser suite...
call npm run test:worksheet
if errorlevel 1 goto :failed

echo All checks passed.
exit /b 0

:failed
set "EXIT_CODE=%ERRORLEVEL%"
echo Verification failed with exit code %EXIT_CODE%.
exit /b %EXIT_CODE%