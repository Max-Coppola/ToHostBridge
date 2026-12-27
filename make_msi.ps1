# Builds the MSI installer from an existing build (run build_app.ps1 first).
#   .\make_msi.ps1            -> releases\ToHostBridge_v2.1.0_x64.msi
#   .\make_msi.ps1 -Arch x86  -> releases\ToHostBridge_v2.1.0_x86.msi
param(
    [ValidateSet("x64", "x86")]
    [string]$Arch = "x64"
)
$ErrorActionPreference = "Stop"

$version = "2.1.0"
$wixBin = "packages\WiX.3.11.2\tools"
$objDir = "build-$Arch\wix"
$output = "releases\ToHostBridge_v${version}_$Arch.msi"

if (-not (Test-Path "build-$Arch\Release\ToHostBridge.exe")) {
    Write-Error "build-$Arch\Release\ToHostBridge.exe not found. Run .\build_app.ps1 -Arch $Arch first."
}
New-Item -ItemType Directory -Force -Path $objDir, "releases" | Out-Null

& "$wixBin\candle.exe" -nologo -arch $Arch "-dArch=$Arch" -ext WixUIExtension -ext WixUtilExtension `
    -out "$objDir\ToHostBridge.wixobj" ToHostBridge.wxs
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

& "$wixBin\light.exe" -nologo -ext WixUIExtension -ext WixUtilExtension -cultures:en-us `
    -out $output "$objDir\ToHostBridge.wixobj"
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Installer: $output" -ForegroundColor Green
