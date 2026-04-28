Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

param(
    [Parameter(Mandatory = $true)]
    [string]$MetadataJson,

    [Parameter(Mandatory = $true)]
    [string]$DlibPath,

    [string]$TimestampUrl = "http://timestamp.acs.microsoft.com",

    [string]$TargetFile = ".\installer_output\vongreetalk_setup.exe"
)

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectRoot

if (-not (Test-Path $TargetFile)) {
    throw "서명할 설치 파일을 찾지 못했습니다: $TargetFile"
}

if (-not (Test-Path $MetadataJson)) {
    throw "Azure Artifact Signing metadata.json 파일을 찾지 못했습니다: $MetadataJson"
}

if (-not (Test-Path $DlibPath)) {
    throw "Azure.CodeSigning.Dlib.dll 파일을 찾지 못했습니다: $DlibPath"
}

$signtoolCandidates = @(
    "${env:ProgramFiles(x86)}\Windows Kits\10\bin\*\x64\signtool.exe",
    "${env:ProgramFiles}\Windows Kits\10\bin\*\x64\signtool.exe"
)

$signtool = $signtoolCandidates |
    ForEach-Object { Get-ChildItem $_ -ErrorAction SilentlyContinue } |
    Sort-Object FullName -Descending |
    Select-Object -First 1

if (-not $signtool) {
    throw "signtool.exe를 찾지 못했습니다. Windows SDK 10.0.22621.755 이상 또는 Windows SDK Build Tools를 설치해 주세요."
}

& $signtool.FullName sign /v /debug /fd SHA256 /tr $TimestampUrl /td SHA256 /dlib $DlibPath /dmdf $MetadataJson $TargetFile
& $signtool.FullName verify /pa /v $TargetFile

Write-Host ""
Write-Host "Azure Artifact Signing 서명 완료:" -ForegroundColor Green
Write-Host "  $((Resolve-Path $TargetFile).Path)" -ForegroundColor Cyan
