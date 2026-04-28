Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectRoot

function Get-UsablePython {
    $venvPython = Join-Path $projectRoot ".venv\Scripts\python.exe"
    if (Test-Path $venvPython) {
        try {
            & $venvPython --version | Out-Null
            return $venvPython
        } catch {
        }
    }

    $pythonCmd = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($pythonCmd) {
        return $pythonCmd.Source
    }

    $pyCmd = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($pyCmd) {
        return "$($pyCmd.Source) -3"
    }

    throw "사용 가능한 Python 실행 파일을 찾지 못했습니다. Python 설치 후 다시 시도해 주세요."
}

function Get-IsccPath {
    $command = Get-Command ISCC.exe -ErrorAction SilentlyContinue
    if ($command) {
        return $command.Source
    }

    $candidates = @(
        "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
        "C:\Program Files\Inno Setup 6\ISCC.exe",
        "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
    )

    foreach ($candidate in $candidates) {
        if (Test-Path $candidate) {
            return $candidate
        }
    }

    $uninstallKeys = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )

    foreach ($key in $uninstallKeys) {
        $match = Get-ItemProperty $key -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -like "Inno Setup*" -and $_.InstallLocation } |
            Select-Object -First 1
        if ($match) {
            $candidate = Join-Path $match.InstallLocation "ISCC.exe"
            if (Test-Path $candidate) {
                return $candidate
            }
        }
    }

    return $null
}

$pythonExe = Get-UsablePython

if (Test-Path "build") { Remove-Item "build" -Recurse -Force }
if (Test-Path "dist") { Remove-Item "dist" -Recurse -Force }
if (Test-Path "installer_output") { Remove-Item "installer_output" -Recurse -Force }
Get-ChildItem -Filter "*.spec" | Remove-Item -Force

if ($pythonExe -like "*py.exe -3") {
    & py -3 -m PyInstaller --clean --noconfirm --onedir --windowed --icon=assets/app.ico --add-data "assets\videogreet_logo.png;assets" --add-data "assets\app.ico;assets" --add-data "USER_MANUAL.md;." --name vongreetalk main.py
} else {
    & $pythonExe -m PyInstaller --clean --noconfirm --onedir --windowed --icon=assets/app.ico --add-data "assets\videogreet_logo.png;assets" --add-data "assets\app.ico;assets" --add-data "USER_MANUAL.md;." --name vongreetalk main.py
}

if (-not (Test-Path "dist\vongreetalk\vongreetalk.exe")) {
    throw "PyInstaller 빌드 결과를 찾지 못했습니다: dist\vongreetalk\vongreetalk.exe"
}

$iscc = Get-IsccPath
if (-not $iscc) {
    Write-Host ""
    Write-Host "Inno Setup가 설치되어 있지 않아 setup.exe까지는 만들지 못했습니다." -ForegroundColor Yellow
    Write-Host "아래 파일을 Inno Setup에서 열어 직접 컴파일해 주세요:" -ForegroundColor Yellow
    Write-Host "  $projectRoot\installer.iss" -ForegroundColor Cyan
    exit 0
}

& $iscc "$projectRoot\installer.iss"

Write-Host ""
Write-Host "설치 파일 생성 완료:" -ForegroundColor Green
Write-Host "  $projectRoot\installer_output\vongreetalk_setup.exe" -ForegroundColor Cyan
