$ErrorActionPreference = "Stop"
$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$outDir = Join-Path $root "publish\win-x64"

if (Test-Path $outDir) {
    Remove-Item -Recurse -Force $outDir
}

dotnet publish (Join-Path $root "QuanLyInAn.Wpf\QuanLyInAn.Wpf.csproj") `
    -c Release `
    -r win-x64 `
    --self-contained true `
    -p:PublishSingleFile=false `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -o $outDir

Write-Host "Publish completed at: $outDir" -ForegroundColor Green
