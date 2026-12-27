# Builds the MSI installer from an existing build (run build_app.ps1 first).
#   .\make_msi.ps1            -> releases\ToHostBridge_v2.1.0_x64.msi
#   .\make_msi.ps1 -Arch x86  -> releases\ToHostBridge_v2.1.0_x86.msi
# Springbeats' installer goes into third_party\sbvmidi\sbvmidi-setup.exe (not in the repository,
# get it from https://springbeats.com/sbvmidi/). Without it, the installer links to their website.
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

$sbvmidi = "third_party\sbvmidi\sbvmidi-setup.exe"
$defines = @("-dArch=$Arch")
if (Test-Path $sbvmidi) {
    $defines += "-dSbvmidiSetup=$sbvmidi"
    Write-Host "sbvmidi setup included: $((Get-FileHash $sbvmidi).Hash)"
} else {
    Write-Host "Without the sbvmidi setup ($sbvmidi is missing)" -ForegroundColor Yellow
}

& "$wixBin\candle.exe" -nologo -arch $Arch $defines -ext WixUIExtension -ext WixUtilExtension `
    -out "$objDir\ToHostBridge.wixobj" ToHostBridge.wxs
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

& "$wixBin\light.exe" -nologo -ext WixUIExtension -ext WixUtilExtension -cultures:en-us `
    -out $output "$objDir\ToHostBridge.wixobj"
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Installer: $output" -ForegroundColor Green
