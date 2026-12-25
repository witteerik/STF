param(
    [string]$AndroidNdkRoot
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# Source-first: this script builds the library packaged by STFM.Core. An explicit
# path is authoritative; a typo must never silently select another compiler.
$ndk = $null
if (-not [string]::IsNullOrWhiteSpace($AndroidNdkRoot)) {
    $explicitCompiler = Join-Path $AndroidNdkRoot 'toolchains\llvm\prebuilt\windows-x86_64\bin\clang++.exe'
    if (-not (Test-Path -LiteralPath $explicitCompiler -PathType Leaf)) {
        throw "The explicitly selected Android NDK is invalid: $AndroidNdkRoot"
    }
    $ndk = (Resolve-Path -LiteralPath $AndroidNdkRoot).Path
} else {
    foreach ($candidate in @($env:ANDROID_NDK_ROOT, $env:ANDROID_NDK_HOME)) {
        if ([string]::IsNullOrWhiteSpace($candidate)) { continue }
        $compilerCandidate = Join-Path $candidate 'toolchains\llvm\prebuilt\windows-x86_64\bin\clang++.exe'
        if (-not (Test-Path -LiteralPath $compilerCandidate -PathType Leaf)) {
            throw "The configured Android NDK environment path is invalid: $candidate"
        }
        $ndk = (Resolve-Path -LiteralPath $candidate).Path
        break
    }
}
if ($null -eq $ndk) {
    throw 'Android NDK not selected. Pass -AndroidNdkRoot or set ANDROID_NDK_ROOT. Use an NDK supporting API 36 (r29 or newer).'
}
$toolBin = Join-Path $ndk 'toolchains\llvm\prebuilt\windows-x86_64\bin'
$compiler = Join-Path $toolBin 'clang++.exe'
$strip = Join-Path $toolBin 'llvm-strip.exe'
if (-not (Test-Path -LiteralPath $strip -PathType Leaf)) { throw "NDK llvm-strip is missing: $strip" }
$outputFolder = Join-Path $PSScriptRoot 'out\arm64-v8a'
$publishFolder = Join-Path $PSScriptRoot '..\native-libs\arm64-v8a'
New-Item -ItemType Directory -Force -Path $outputFolder, $publishFolder | Out-Null
$temporary = Join-Path $outputFolder 'libstfusb.so.tmp'
$output = Join-Path $outputFolder 'libstfusb.so'
$compilerArguments = @(
    '--target=aarch64-linux-android36', '-std=c++17', '-O2', '-fPIC',
    '-shared', '-static-libstdc++', '-fvisibility=hidden',
    '-Wall', '-Wextra', '-Wpedantic', '-Werror',
    '-Wl,-z,max-page-size=16384', '-Wl,-z,common-page-size=16384',
    '-Wl,-soname,libstfusb.so',
    (Join-Path $PSScriptRoot 'stfusb.cpp'), (Join-Path $PSScriptRoot 'uac1.cpp'),
    '-o', $temporary
)
try {
    Write-Host "Building ARM64 STF direct USB backend with $ndk"
    & $compiler @compilerArguments
    if ($LASTEXITCODE -ne 0) { throw "Native compile/link failed ($LASTEXITCODE)." }
    & $strip --strip-unneeded $temporary
    if ($LASTEXITCODE -ne 0) { throw "Native strip failed ($LASTEXITCODE)." }
    Move-Item -LiteralPath $temporary -Destination $output -Force
    $destination = Join-Path $publishFolder 'libstfusb.so'
    Copy-Item -LiteralPath $output -Destination "$destination.tmp" -Force
    Move-Item -LiteralPath "$destination.tmp" -Destination $destination -Force
    Write-Host "Published $destination"
    Get-FileHash -LiteralPath $destination -Algorithm SHA256
} finally {
    if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force }
}
