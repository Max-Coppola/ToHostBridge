# ToHost Bridge build script
#   .\build_app.ps1            x64 (Windows MIDI Services + sbvmidi + own cable), Windows 10/11
#   .\build_app.ps1 -Arch x86  x86 (sbvmidi + own cable), Windows Vista SP2 and later
param(
    [ValidateSet("x64", "x86")]
    [string]$Arch = "x64"
)

Write-Host "--- ToHost Bridge Build Started ($Arch) ---" -ForegroundColor Cyan

# 1. Kill any running instance to avoid file locks
$running = Get-Process -Name "ToHostBridge" -ErrorAction SilentlyContinue
if ($running) {
    Write-Host "Closing existing ToHostBridge.exe..." -ForegroundColor Yellow
    Stop-Process -Name "ToHostBridge" -Force
    Start-Sleep -Seconds 1
}

$buildDir = "build-$Arch"
$cmakeArch = if ($Arch -eq "x86") { "Win32" } else { "x64" }

# 2. Configure and build
Write-Host "Configuring CMake..." -ForegroundColor Gray
cmake -B $buildDir -S . -A $cmakeArch
if ($LASTEXITCODE -ne 0) { Write-Host "--- Configure Failed! ---" -ForegroundColor Red; exit $LASTEXITCODE }

Write-Host "Compiling ToHost Bridge (Release)..." -ForegroundColor Cyan
cmake --build $buildDir --config Release
if ($LASTEXITCODE -ne 0) { Write-Host "`n--- Build Failed! ---" -ForegroundColor Red; exit $LASTEXITCODE }

$exeDir = "$buildDir\Release"
$exePath = Resolve-Path "$exeDir\ToHostBridge.exe"

# The C runtime is linked statically (/MT), so no VC++ or UCRT DLLs are needed.
# Windows Vista and 7 do not always have d3dcompiler_47.dll, so ship it with the x86 build.
if ($Arch -eq "x86") {
    $d3dcompiler = "C:\Program Files (x86)\Windows Kits\10\Redist\D3D\x86\d3dcompiler_47.dll"
    if (-not (Test-Path $d3dcompiler)) {
        $d3dcompiler = "C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x86\d3dcompiler_47.dll"
    }
    if (Test-Path $d3dcompiler) {
        Write-Host "Copying d3dcompiler_47.dll..." -ForegroundColor Gray
        Copy-Item $d3dcompiler "$exeDir\d3dcompiler_47.dll" -Force
    } else {
        Write-Host "WARNING: d3dcompiler_47.dll not found in the Windows SDK" -ForegroundColor Yellow
    }
}

Write-Host "`n--- Build Successful! ---" -ForegroundColor Green
Write-Host "Executable location: $exePath" -ForegroundColor White
Write-Host "Run with a log file: .\$exeDir\ToHostBridge.exe --log-file thb.log" -ForegroundColor Gray
