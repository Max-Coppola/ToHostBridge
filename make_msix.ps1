# Packs an MSIX from an existing build (run build_app.ps1 first).
#   .\make_msix.ps1                          -> releases\ToHostBridge_v2.1.0_x64.msix, for the Microsoft Store
#   .\make_msix.ps1 -PfxPassword <password>  -> the same, signed for installing it on a test PC
# The Store signs packages itself, so the one to upload needs no signature.
# The signing certificate (msix\ToHostBridgeDev.pfx) is not in the repository.
# The password can also come from the THB_PFX_PASSWORD environment variable.
param(
    [ValidateSet("x64", "x86")]
    [string]$Arch = "x64",
    [string]$PfxPassword = $env:THB_PFX_PASSWORD
)
$ErrorActionPreference = "Stop"

$version = "2.1.0"
$sdkBin = "C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64"
$makeappx = "$sdkBin\makeappx.exe"
$signtool = "$sdkBin\signtool.exe"

$exeDir = "build-$Arch\Release"
$layoutDir = "build-$Arch\msix"
$outputMsix = "releases\ToHostBridge_v${version}_$Arch.msix"
$pfx = "msix\ToHostBridgeDev.pfx"

if (-not (Test-Path "$exeDir\ToHostBridge.exe")) {
    Write-Error "$exeDir\ToHostBridge.exe not found. Run .\build_app.ps1 -Arch $Arch first."
}

Write-Host "--- Creating MSIX layout ($Arch) ---"
if (Test-Path $layoutDir) { Remove-Item $layoutDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path "$layoutDir\Assets", "releases" | Out-Null

# The C runtime is linked statically, so the exe needs no VC++ or UCRT DLLs.
Copy-Item "$exeDir\ToHostBridge.exe" $layoutDir
if ($Arch -eq "x64") {
    Copy-Item "$exeDir\Windows.Devices.Midi2.dll", "$exeDir\Windows.Devices.Midi2.pri" $layoutDir
} else {
    Copy-Item "$exeDir\d3dcompiler_47.dll" $layoutDir
}
Copy-Item "msix\Assets\*" "$layoutDir\Assets"

# Stamp the version and architecture into the manifest
[xml]$manifest = Get-Content "msix\Package.appxmanifest"
$manifest.Package.Identity.SetAttribute("Version", "$version.0")
$manifest.Package.Identity.SetAttribute("ProcessorArchitecture", $Arch)
$manifest.Save((Join-Path (Resolve-Path $layoutDir) "AppxManifest.xml"))

Write-Host "--- Packing MSIX ---"
if (Test-Path $outputMsix) { Remove-Item $outputMsix -Force }
& $makeappx pack /d $layoutDir /p $outputMsix
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

if (-not $PfxPassword) {
    Write-Host "Build complete: $outputMsix (unsigned, for the Microsoft Store)" -ForegroundColor Green
    exit 0
}

Write-Host "--- Signing MSIX (for local testing) ---"
& $signtool sign /fd SHA256 /a /f $pfx /p $PfxPassword $outputMsix
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Build complete: $outputMsix" -ForegroundColor Green
Write-Host "To install it on another PC, first add the certificate to that PC's Trusted People store."
