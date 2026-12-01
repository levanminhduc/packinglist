param(
    [string]$Configuration = "Release",
    [string]$Output = "dist/ExcelController",
    [switch]$SkipBackend,
    [switch]$FrameworkDependent
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $root

$python = $env:EXCELCTL_PYTHON
if (-not $python) {
    $miniconda = Join-Path $env:LOCALAPPDATA "miniconda3\python.exe"
    $python = if (Test-Path $miniconda) { $miniconda } else { "python" }
}

if (-not $SkipBackend) {
    Write-Host "==> Dong goi backend Python" -ForegroundColor Cyan
    Push-Location (Join-Path $root "python")
    try {
        & $python -m PyInstaller excel_backend.spec --clean --noconfirm `
            --distpath (Join-Path $root "dist") `
            --workpath (Join-Path $root "build")
        if ($LASTEXITCODE -ne 0) { throw "PyInstaller that bai" }
    }
    finally {
        Pop-Location
    }
}

if (-not (Test-Path "dist/excel_backend/excel_backend.exe")) {
    throw "Khong tim thay dist/excel_backend/excel_backend.exe"
}

$selfContained = if ($FrameworkDependent) { "false" } else { "true" }

if (Test-Path $Output) { Remove-Item $Output -Recurse -Force }

Write-Host "==> Publish ung dung C# (self-contained=$selfContained)" -ForegroundColor Cyan
dotnet publish csharp/ExcelController.UI/ExcelController.UI.csproj `
    -c $Configuration `
    -r win-x64 `
    --self-contained $selfContained `
    -o $Output `
    --nologo
if ($LASTEXITCODE -ne 0) { throw "dotnet publish that bai" }

Write-Host "==> Chep backend vao canh file .exe" -ForegroundColor Cyan
$backendTarget = Join-Path $Output "backend"
if (Test-Path $backendTarget) { Remove-Item $backendTarget -Recurse -Force }
New-Item -ItemType Directory -Path $backendTarget -Force | Out-Null
Copy-Item "dist/excel_backend/*" $backendTarget -Recurse -Force

$exe = Join-Path $Output "ExcelRealtimeController.exe"
$backendExe = Join-Path $backendTarget "excel_backend.exe"

if (-not (Test-Path $exe)) { throw "Thieu $exe" }
if (-not (Test-Path $backendExe)) { throw "Thieu $backendExe" }

if (-not $FrameworkDependent) {
    $runtimeProbe = Join-Path $Output "System.Windows.Forms.dll"
    if (-not (Test-Path $runtimeProbe)) { throw "Thieu runtime .NET di kem: $runtimeProbe" }
}

$leftovers = Get-ChildItem $backendTarget -Recurse -Filter "*tkinter*" -ErrorAction SilentlyContinue
if ($leftovers.Count -gt 0) { throw "Backend con sot tkinter: $($leftovers.Count) file" }

Write-Host ""
Write-Host "Xong. Thu muc phat hanh: $Output" -ForegroundColor Green
Write-Host "  $exe"
Write-Host "  $backendExe"
