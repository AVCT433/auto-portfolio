@echo off
setlocal enabledelayedexpansion
chcp 65001 > nul
cd /d "%~dp0"

set "NO_PAUSE=0"
if /I "%~1"=="--no-pause" set "NO_PAUSE=1"

echo ========================================================================
echo  신한i indi -^> Wealthfolio 포트폴리오 자동 동기화
echo ========================================================================
echo.

if not exist ".venv32\Scripts\python.exe" (
    echo [오류] 32비트 가상환경(.venv32)을 찾을 수 없습니다.
    goto :fail
)
if not exist ".venv\Scripts\python.exe" (
    echo [오류] 64비트 가상환경(.venv)을 찾을 수 없습니다.
    goto :fail
)
if not exist ".env" (
    echo [오류] .env 파일이 없습니다. .env.example을 참고해 .env를 생성하세요.
    goto :fail
)

echo [1/2] 신한i indi 계좌 잔고 수집 중 (32-bit Python)...
".venv32\Scripts\python.exe" fetch_shinhan.py
if errorlevel 1 (
    echo.
    echo [오류] fetch_shinhan.py 실행에 실패했습니다. 위 로그를 확인하세요.
    goto :fail
)

echo.
echo [2/2] Wealthfolio DB 동기화 중 (64-bit Python)...
".venv\Scripts\python.exe" sync_wealthfolio.py
if errorlevel 1 (
    echo.
    echo [오류] sync_wealthfolio.py 실행에 실패했습니다. 위 로그를 확인하세요.
    goto :fail
)

echo.
echo ========================================================================
echo  동기화가 성공적으로 완료되었습니다! Wealthfolio 앱을 실행해 확인하세요.
echo ========================================================================
if "%NO_PAUSE%"=="0" pause
exit /b 0

:fail
echo.
if "%NO_PAUSE%"=="0" pause
exit /b 1
