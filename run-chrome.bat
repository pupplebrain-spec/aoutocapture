@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

set "CHROME="
if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe" set "CHROME=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" set "CHROME=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
if exist "%LocalAppData%\Google\Chrome\Application\chrome.exe" set "CHROME=%LocalAppData%\Google\Chrome\Application\chrome.exe"

if "%CHROME%"=="" (
  for /f "delims=" %%I in ('where chrome 2^>nul') do (
    if "%CHROME%"=="" set "CHROME=%%I"
  )
)

if "%CHROME%"=="" (
  echo.
  echo Chrome을 찾지 못했습니다.
  echo Google Chrome을 설치한 뒤 다시 실행하세요.
  echo 다운로드: https://www.google.com/chrome/
  echo.
  pause
  exit /b 1
)

set "PROFILE_DIR=%LOCALAPPDATA%\EvidenceCapture\ChromeProfile"
if not exist "%PROFILE_DIR%" mkdir "%PROFILE_DIR%" >nul 2>nul

echo.
echo Chrome을 증거 캡쳐용 별도 프로필로 실행합니다.
echo 열린 Chrome 창에서 필요한 사이트에 로그인해두면 이 PC에서 계속 유지됩니다.
echo.

start "Evidence Capture Chrome" "%CHROME%" ^
  --remote-debugging-port=9222 ^
  --user-data-dir="%PROFILE_DIR%" ^
  --no-first-run ^
  --no-default-browser-check ^
  --disable-gpu ^
  --disable-direct-composition ^
  --start-maximized

endlocal
