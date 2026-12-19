$ErrorActionPreference = "Stop"
$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csproj = Join-Path $root "QuanLyInAn.Wpf\QuanLyInAn.Wpf.csproj"
$outDir = Join-Path $root "publish\win-x64"

[xml]$projXml = Get-Content $csproj -Encoding UTF8
$appVersion = ($projXml.Project.PropertyGroup.Version | Where-Object { $_ } | Select-Object -First 1).Trim()
if (-not $appVersion) { $appVersion = "3.1.1" }

if (Test-Path $outDir) {
    Remove-Item -Recurse -Force $outDir
}

Write-Host "Publishing QuanLyInAn v$appVersion (ReadyToRun, Win10/Win11 x64)..." -ForegroundColor Cyan

dotnet publish $csproj `
    -c Release `
    -r win-x64 `
    --self-contained true `
    -p:PublishSingleFile=false `
    -p:PublishReadyToRun=true `
    -p:DebugType=none `
    -p:DebugSymbols=false `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -o $outDir

if ($LASTEXITCODE -ne 0) {
    throw "dotnet publish failed with exit code $LASTEXITCODE"
}

# Remove unneeded debug/crash-dump artifacts to keep bundle lean
$createdump = Join-Path $outDir "createdump.exe"
if (Test-Path $createdump) {
    Remove-Item -Force $createdump
}
Get-ChildItem -Path $outDir -Filter "*.pdb" -Recurse -ErrorAction SilentlyContinue | Remove-Item -Force

# Build Portable ZIP automatically
$zipPath = Join-Path $root "publish\QuanLyInAn_Windows_Portable_v$appVersion.zip"
if (Test-Path $zipPath) {
    Remove-Item -Force $zipPath
}

Write-Host "Creating Portable ZIP: $zipPath" -ForegroundColor Cyan
python -c "import os, sys, zipfile; src, dst = sys.argv[1], sys.argv[2]; zf = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED); [zf.write(os.path.join(r, f), os.path.join('QuanLyInAn', os.path.relpath(os.path.join(r, f), src))) for r, _, fs in os.walk(src) for f in fs]; zf.close()" $outDir $zipPath
if ($LASTEXITCODE -ne 0) {
    throw "Failed to create Portable ZIP"
}

$zipSizeMb = [math]::Round((Get-Item $zipPath).Length / 1MB, 2)
Write-Host "Publish completed at: $outDir" -ForegroundColor Green
Write-Host "Portable ZIP created: $zipPath ($zipSizeMb MB)" -ForegroundColor Green
