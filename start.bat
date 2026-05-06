@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

echo.
echo Evidence Capture를 시작합니다.
echo.
echo 1단계: 증거 캡쳐용 Chrome을 엽니다.
call "%~dp0run-chrome.bat"
if errorlevel 1 exit /b 1

echo.
echo Chrome이 열린 뒤 필요한 사이트에 로그인하세요.
echo 이미 로그인되어 있으면 그대로 진행하면 됩니다.
echo.
pause

echo.
echo 2단계: 캡쳐 도구를 실행합니다.
call "%~dp0run.bat"

endlocal
