@echo off
setlocal
cd /d "%~dp0"

powershell -ExecutionPolicy Bypass -File ".\build_installer.ps1"

if exist ".\installer_output\vongreetalk_setup.exe" (
    echo.
    echo 설치 파일 생성 완료:
    echo %cd%\installer_output\vongreetalk_setup.exe
) else (
    echo.
    echo 설치 파일이 생성되지 않았습니다. Inno Setup 설치 여부를 확인해 주세요.
)

pause
