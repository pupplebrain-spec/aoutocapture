@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"

set "APP_NAME=Evidence Capture"
set "VENV_DIR=%~dp0.venv"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"
set "SYSTEM_PY="

echo.
echo [%APP_NAME%] 실행 준비 중...

if exist "%VENV_PY%" goto deps

call :find_python
if "%SYSTEM_PY%"=="" goto no_python

echo Python 가상환경을 처음 한 번만 만듭니다.
%SYSTEM_PY% -m venv "%VENV_DIR%"
if errorlevel 1 goto venv_failed

:deps
echo 필요한 구성요소를 확인합니다.
"%VENV_PY%" -m pip install --upgrade pip
if errorlevel 1 goto pip_failed

"%VENV_PY%" -m pip install -r requirements.txt
if errorlevel 1 goto pip_failed

echo.
echo [%APP_NAME%] 서버를 시작합니다.
echo 브라우저가 자동으로 열리지 않으면, 아래에 표시되는 주소를 복사해서 접속하세요.
echo.
"%VENV_PY%" evidence_capture.py
pause
exit /b 0

:find_python
if exist "%~dp0python-path.txt" (
  set /p SYSTEM_PY=<"%~dp0python-path.txt"
  if not "%SYSTEM_PY%"=="" (
    call :try_python "%SYSTEM_PY%"
    if not "%SYSTEM_PY%"=="" exit /b 0
  )
)

where python >nul 2>nul
if not errorlevel 1 (
  call :try_python python
  if not "%SYSTEM_PY%"=="" exit /b 0
)

call :try_python "py -3"
if not "%SYSTEM_PY%"=="" exit /b 0

call :try_python py
if not "%SYSTEM_PY%"=="" exit /b 0

for %%I in (
  "%LOCALAPPDATA%\Programs\Python\Python*\python.exe"
  "%ProgramFiles%\Python*\python.exe"
  "%ProgramFiles(x86)%\Python*\python.exe"
  "%USERPROFILE%\AppData\Local\Programs\Python\Python*\python.exe"
  "%USERPROFILE%\anaconda3\python.exe"
  "%USERPROFILE%\miniconda3\python.exe"
  "%USERPROFILE%\miniforge3\python.exe"
  "%USERPROFILE%\mambaforge\python.exe"
) do (
  if exist "%%~I" (
    call :try_python "%%~I"
    if not "!SYSTEM_PY!"=="" exit /b 0
  )
)

for /f "tokens=2,*" %%A in ('reg query HKCU\Software\Python\PythonCore /s /v ExecutablePath 2^>nul ^| findstr /i "ExecutablePath"') do (
  call :try_python "%%B"
  if not "!SYSTEM_PY!"=="" exit /b 0
)

for /f "tokens=2,*" %%A in ('reg query HKLM\Software\Python\PythonCore /s /v ExecutablePath 2^>nul ^| findstr /i "ExecutablePath"') do (
  call :try_python "%%B"
  if not "!SYSTEM_PY!"=="" exit /b 0
)

for /f "tokens=2,*" %%A in ('reg query HKLM\Software\WOW6432Node\Python\PythonCore /s /v ExecutablePath 2^>nul ^| findstr /i "ExecutablePath"') do (
  call :try_python "%%B"
  if not "!SYSTEM_PY!"=="" exit /b 0
)

set "SYSTEM_PY="
exit /b 0

:try_python
set "CANDIDATE=%~1"
set "SYSTEM_PY="
if exist "%CANDIDATE%" (
  "%CANDIDATE%" -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
) else (
  %CANDIDATE% -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
)
if not errorlevel 1 set "SYSTEM_PY=%CANDIDATE%"
exit /b 0

:no_python
echo.
echo Python 3.10 이상을 찾지 못했습니다.
echo.
echo Python이 이미 설치되어 있다면 python.exe의 전체 경로를 python-path.txt 파일에 적은 뒤 다시 실행하세요.
echo 예: C:\Users\사용자\AppData\Local\Programs\Python\Python312\python.exe
echo.
echo 새로 설치할 때는 "Add python.exe to PATH" 항목을 꼭 체크하세요.
echo 다운로드: https://www.python.org/downloads/windows/
echo.
pause
exit /b 1

:venv_failed
echo.
echo 가상환경 생성에 실패했습니다.
echo 폴더 경로에 권한 문제가 없는지 확인한 뒤 다시 실행하세요.
echo.
pause
exit /b 1

:pip_failed
echo.
echo 필요한 구성요소 설치에 실패했습니다.
echo 인터넷 연결을 확인한 뒤 다시 실행하세요. 회사/기관 PC라면 보안 프로그램이 설치를 막을 수 있습니다.
echo.
pause
exit /b 1
