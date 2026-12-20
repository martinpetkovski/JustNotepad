# Builds JustNotepad with the Visual Studio C++ compiler. No CMake needed.
#
#   .\build.ps1          release build  -> build\JustNotepad.exe
#   .\build.ps1 -Run     build, then start the editor
#   .\build.ps1 -Test    build and run the core tests and benchmark
#   .\build.ps1 -Debug   unoptimized build with debug symbols
#   .\build.ps1 -Gfx     build, then run the DirectX renderer's self-test (pictures and timings in build\gfx)
#   .\build.ps1 -NoSetup          leave the installer out (quicker)
#   .\build.ps1 -OutDir build\dev  build into another folder than build (tools\watch-build.ps1 does)
param(
    [switch]$Run,
    [switch]$Test,
    [switch]$Debug,
    [switch]$Gfx,
    [switch]$NoSetup,
    [string]$OutDir = 'build'
)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out = Join-Path $root $OutDir
New-Item -ItemType Directory -Force $out | Out-Null
New-Item -ItemType Directory -Force (Join-Path $out 'obj') | Out-Null
New-Item -ItemType Directory -Force (Join-Path $out 'test') | Out-Null

# Find the compiler unless this is already a Developer PowerShell / Command Prompt.
if (-not (Get-Command cl.exe -ErrorAction SilentlyContinue)) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (-not (Test-Path $vswhere)) {
        throw 'Visual Studio (or the Build Tools) with the C++ workload was not found.'
    }
    $vs = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
    if (-not $vs) { throw 'No Visual Studio installation with the C++ tools was found.' }
    $vcvars = Join-Path $vs 'VC\Auxiliary\Build\vcvars64.bat'
    cmd /c "`"$vcvars`" >nul 2>&1 && set" | ForEach-Object {
        if ($_ -match '^([^=]+)=(.*)$') { Set-Item -Path "env:$($matches[1])" -Value $matches[2] }
    }
}

$core = Get-ChildItem (Join-Path $root 'src\core\*.cpp') | ForEach-Object { $_.FullName }
$common = @('/nologo', '/std:c++20', '/utf-8', '/W3', '/EHsc', '/DUNICODE', '/D_UNICODE', '/DNOMINMAX')
if ($Debug) {
    $opt = @('/Od', '/Zi', '/MTd')
    $link = @('/DEBUG')
} else {
    # /MT links the C++ runtime statically: one exe, no redistributable to install.
    $opt = @('/O2', '/GL', '/Gw', '/Gy', '/MT', '/DNDEBUG')
    $link = @('/LTCG', '/OPT:REF', '/OPT:ICF')
}
$objDir = ($out -replace '\\', '/')

if ($Test) {
    $exe = Join-Path $out 'core_tests.exe'
    & cl @common @opt "/Fo:$objDir/test/" "/Fd:$objDir/test/" "/Fe:$exe" (Join-Path $root 'tests\core_tests.cpp') @core /link @link
    if ($LASTEXITCODE) { exit $LASTEXITCODE }
    & $exe bench
    exit $LASTEXITCODE
}

$res = Join-Path $out 'app.res'
& rc /nologo /i (Join-Path $root 'docs') /i (Join-Path $root 'src\win') /fo $res (Join-Path $root 'src\win\app.rc')
if ($LASTEXITCODE) { exit $LASTEXITCODE }

$exe = Join-Path $out 'JustNotepad.exe'
# The app's own controls and dialogs (src\win\ui_*.cpp): everything on screen is drawn by the DirectX renderer.
$ui = Get-ChildItem (Join-Path $root 'src\win\ui_*.cpp') | ForEach-Object { $_.FullName }
# shell32 is only needed once a file is dropped or a shell menu opens, so it
# is delay-loaded to keep it out of the startup path. gdi32 is not linked at
# all (/NODEFAULTLIB): JustNotepad draws everything with DirectX (vgdi.h), and
# a call to GDI that crept in would stop the build at the link.
# The same for the DirectX renderer (src\win\gfx.cpp) while only its self-test uses it.
& cl @common @opt "/Fo:$objDir/obj/" "/Fd:$objDir/obj/" "/Fe:$exe" (Join-Path $root 'src\win\main.cpp') (Join-Path $root 'src\win\vcs.cpp') (Join-Path $root 'src\win\updater.cpp') (Join-Path $root 'src\win\theme.cpp') (Join-Path $root 'src\win\terminal.cpp') (Join-Path $root 'src\win\gfx.cpp') (Join-Path $root 'src\win\vgdi.cpp') (Join-Path $root 'src\win\dxui.cpp') @ui @core $res `
    /link @link /SUBSYSTEM:WINDOWS /MANIFEST:NO /NODEFAULTLIB:gdi32.lib user32.lib shell32.lib winhttp.lib advapi32.lib comctl32.lib uxtheme.lib dwmapi.lib ole32.lib uuid.lib delayimp.lib `
    d3d11.lib d3dcompiler.lib dwrite.lib dxgi.lib dcomp.lib d2d1.lib windowscodecs.lib prntvpt.lib winspool.lib imm32.lib `
    /DELAYLOAD:shell32.dll /DELAYLOAD:d3d11.dll /DELAYLOAD:d3dcompiler_47.dll /DELAYLOAD:dwrite.dll `
    /DELAYLOAD:dcomp.dll /DELAYLOAD:d2d1.dll /DELAYLOAD:prntvpt.dll /DELAYLOAD:winspool.drv /DELAYLOAD:imm32.dll
if ($LASTEXITCODE) { exit $LASTEXITCODE }

Write-Host "Built $exe ($([math]::Round((Get-Item $exe).Length / 1KB)) KB)"

if (-not $NoSetup) {
# The installer: one exe that carries JustNotepad.exe inside it (see src\setup).
New-Item -ItemType Directory -Force (Join-Path $out 'setupobj') | Out-Null
$setupRes = Join-Path $out 'setup.res'
& rc /nologo /i (Join-Path $root 'docs') /i $out /i (Join-Path $root 'src\win') /fo $setupRes (Join-Path $root 'src\setup\setup.rc')
if ($LASTEXITCODE) { exit $LASTEXITCODE }
$setupExe = Join-Path $out 'JustNotepad-Setup.exe'
& cl @common @opt "/Fo:$objDir/setupobj/" "/Fd:$objDir/setupobj/" "/Fe:$setupExe" /DTHEME_GDI_ONLY (Join-Path $root 'src\setup\setup.cpp') (Join-Path $root 'src\win\theme.cpp') $setupRes `
    /link @link /SUBSYSTEM:WINDOWS /MANIFEST:NO user32.lib gdi32.lib shell32.lib ole32.lib advapi32.lib comctl32.lib uxtheme.lib dwmapi.lib gdiplus.lib
if ($LASTEXITCODE) { exit $LASTEXITCODE }
Write-Host "Built $setupExe ($([math]::Round((Get-Item $setupExe).Length / 1KB)) KB)"
}
if ($Gfx) {
    # The renderer's self-test: fixed scenes drawn on the graphics card and with WARP, and what took how long.
    $gfxDir = Join-Path $out 'gfx'
    $gfxReport = Join-Path $gfxDir 'report.txt'
    Remove-Item -ErrorAction SilentlyContinue $gfxReport  # (so that an old one is not taken for this run's)
    $gfxRun = Start-Process -FilePath $exe -ArgumentList @('--gfxtest', "`"$gfxDir`"") -PassThru
    if (-not $gfxRun.WaitForExit(120000)) {  # (it takes a second or two; a run that hangs must not hold the build up for ever)
        $gfxRun.Kill()
        Write-Host 'The self-test did not finish within two minutes and was stopped.'
    }
    if (Test-Path $gfxReport) { Get-Content -Encoding UTF8 $gfxReport } else { Write-Host "The self-test wrote no report to $gfxDir" }
}
if ($Run) { & $exe }
