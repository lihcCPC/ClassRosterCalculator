<#
.SYNOPSIS
    ClassRosterCalculator Publish Script
.DESCRIPTION
    Publish as self-contained single-file executable.
    Output ZIP in publish/ folder.
#>

param(
    [string]$Configuration = "Release",
    [string]$Runtime = "win-x64"
)

$ErrorActionPreference = "Stop"
$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PublishDir = Join-Path $ProjectDir "publish\$Runtime"
$ZipName = "ClassRosterCalculator-$Runtime.zip"
$ZipPath = Join-Path $ProjectDir "publish\$ZipName"

Write-Host "===== ClassRosterCalculator Publish =====" -ForegroundColor Cyan
Write-Host ""

# 1. Clean old output
if (Test-Path $PublishDir) {
    Write-Host "[1/4] Cleaning old publish folder..." -ForegroundColor Yellow
    Remove-Item $PublishDir -Recurse -Force
}
if (Test-Path $ZipPath) {
    Remove-Item $ZipPath -Force
}

# 2. Publish as self-contained single file
Write-Host "[2/4] Publishing ($Configuration | $Runtime | self-contained)..." -ForegroundColor Yellow
dotnet publish "$ProjectDir\ClassRosterCalculator.csproj" `
    -c $Configuration `
    -r $Runtime `
    --self-contained true `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -o $PublishDir

if ($LASTEXITCODE -ne 0) {
    Write-Host "Publish FAILED!" -ForegroundColor Red
    exit 1
}

# 3. Compress to ZIP
Write-Host "[3/4] Compressing to ZIP..." -ForegroundColor Yellow
Compress-Archive -Path "$PublishDir\*" -DestinationPath $ZipPath -Force

# 4. Done
$zipSize = [math]::Round((Get-Item $ZipPath).Length / 1MB, 1)
Write-Host ""
Write-Host "[4/4] Done!" -ForegroundColor Green
Write-Host "  Output: $ZipPath ($zipSize MB)" -ForegroundColor Green
Write-Host "  Send this ZIP to your friend. Just unzip and run ClassRosterCalculator.exe" -ForegroundColor Green
