# Downloads the two NuGet packages CMakeLists.txt expects into packages/.
# Run once after cloning, then build with build_app.ps1. WiX 3.11 (for make_msi.ps1) is fetched too.
$ErrorActionPreference = "Stop"

$packages = "packages"
New-Item -ItemType Directory -Force -Path $packages | Out-Null

function Get-NuGetPackage($url, $dest) {
    if (Test-Path $dest) {
        Write-Host "Already present: $dest"
        return
    }
    $zip = "$dest.zip"
    Write-Host "Downloading $url"
    Invoke-WebRequest -Uri $url -OutFile $zip
    Expand-Archive -Path $zip -DestinationPath $dest
    Remove-Item $zip
}

# C++/WinRT code generator (cppwinrt.exe)
Get-NuGetPackage "https://www.nuget.org/api/v2/package/Microsoft.Windows.CppWinRT/2.0.240405.15" `
    "$packages\Microsoft.Windows.CppWinRT.2.0.240405.15"

# Windows MIDI Services in-box API (x64 build only). MIT license, from Microsoft's GitHub release.
Get-NuGetPackage "https://github.com/microsoft/MIDI/releases/download/inbox-preview-11/Windows.Devices.Midi2.0.99.92-preview.11.nupkg" `
    "$packages\Windows.Devices.Midi2.0.99.92-preview.11"

# WiX 3.11 for the MSI installer
Get-NuGetPackage "https://www.nuget.org/api/v2/package/WiX/3.11.2" `
    "$packages\WiX.3.11.2"

Write-Host "Setup complete." -ForegroundColor Green
