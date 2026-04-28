Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectRoot

function Update-AppVersion {
    $versionPath = Join-Path $projectRoot "version.json"
    if (Test-Path $versionPath) {
        $versionInfo = Get-Content $versionPath -Raw -Encoding UTF8 | ConvertFrom-Json
    } else {
        $versionInfo = [pscustomobject]@{
            version = "1.0.0"
            build = 0
            updated_at = ""
        }
    }

    $parts = [string]$versionInfo.version -split "\."
    if ($parts.Count -ne 3) {
        throw "version.json의 version은 major.minor.patch 형식이어야 합니다. 현재 값: $($versionInfo.version)"
    }

    $major = [int]$parts[0]
    $minor = [int]$parts[1]
    $patch = [int]$parts[2] + 1
    $build = [int]$versionInfo.build + 1
    $newVersion = "$major.$minor.$patch"
    $updatedAt = (Get-Date).ToString("yyyy-MM-ddTHH:mm:sszzz")

    $newInfo = [ordered]@{
        version = $newVersion
        build = $build
        updated_at = $updatedAt
    }
    $newInfo | ConvertTo-Json | Set-Content $versionPath -Encoding UTF8

    @"
APP_VERSION = "$newVersion"
APP_BUILD = $build
"@ | Set-Content (Join-Path $projectRoot "app_version.py") -Encoding UTF8

    $installerPath = Join-Path $projectRoot "installer.iss"
    $installerText = Get-Content $installerPath -Raw -Encoding UTF8
    $installerText = [regex]::Replace($installerText, "(?m)^AppVersion=.*$", "AppVersion=$newVersion")
    $installerText = [regex]::Replace($installerText, "(?m)^OutputBaseFilename=.*$", "OutputBaseFilename=vongreetalk_setup_$newVersion")
    Set-Content $installerPath $installerText -Encoding UTF8

    return [pscustomobject]$newInfo
}

function Get-UsablePython {
    $candidates = @(
        (Join-Path $projectRoot ".venv\Scripts\python.exe"),
        "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe",
        "$env:LOCALAPPDATA\Programs\Python\Python311\python.exe",
        "$env:LOCALAPPDATA\Microsoft\WindowsApps\python.exe",
        "C:\Program Files\Python312\python.exe",
        "C:\Program Files\Python311\python.exe"
    )

    foreach ($candidate in $candidates) {
        if (-not (Test-Path $candidate)) {
            continue
        }
        try {
            $versionOutput = & $candidate --version 2>$null
            if ($LASTEXITCODE -eq 0 -and $versionOutput) {
                return $candidate
            }
        } catch {
        }
    }

    $pythonCmd = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($pythonCmd) {
        try {
            $versionOutput = & $pythonCmd.Source --version 2>$null
            if ($LASTEXITCODE -eq 0 -and $versionOutput) {
                return $pythonCmd.Source
            }
        } catch {
        }
    }

    $pyCmd = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($pyCmd) {
        try {
            $versionOutput = & $pyCmd.Source -3 --version 2>$null
            if ($LASTEXITCODE -eq 0 -and $versionOutput) {
                return "$($pyCmd.Source) -3"
            }
        } catch {
        }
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

$versionInfo = Update-AppVersion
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
Write-Host "  버전: $($versionInfo.version) / 빌드: $($versionInfo.build)" -ForegroundColor Green
Write-Host "  $projectRoot\installer_output\vongreetalk_setup_$($versionInfo.version).exe" -ForegroundColor Cyan
