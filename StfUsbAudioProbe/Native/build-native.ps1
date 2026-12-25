param(
    [string]$AndroidNdkRoot
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# Normal MAUI builds use the binary included in the patch. This script is for
# rebuilding after editing native source. No Visual C++ solution project is needed.
$candidates = New-Object System.Collections.Generic.List[string]
foreach ($candidate in @($AndroidNdkRoot, $env:ANDROID_NDK_ROOT, $env:ANDROID_NDK_HOME)) {
    if (-not [string]::IsNullOrWhiteSpace($candidate)) { $candidates.Add($candidate) }
}
$sdkRoots = New-Object System.Collections.Generic.List[string]
foreach ($candidate in @($env:ANDROID_SDK_ROOT, $env:ANDROID_HOME)) {
    if (-not [string]::IsNullOrWhiteSpace($candidate)) { $sdkRoots.Add($candidate) }
}
if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) {
    $sdkRoots.Add((Join-Path $env:LOCALAPPDATA 'Android\Sdk'))
}
if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles(x86)})) {
    $sdkRoots.Add((Join-Path ${env:ProgramFiles(x86)} 'Android\android-sdk'))
}
foreach ($sdk in $sdkRoots) {
    $ndkFolder = Join-Path $sdk 'ndk'
    if (Test-Path -LiteralPath $ndkFolder) {
        foreach ($child in (Get-ChildItem -LiteralPath $ndkFolder -Directory |
            Where-Object { $_.Name -match '^\d+\.\d+\.\d+$' } |
            Sort-Object { [Version]$_.Name } -Descending)) {
            $candidates.Add($child.FullName)
        }
    }
    $candidates.Add((Join-Path $sdk 'ndk-bundle'))
}

$ndk = $null
foreach ($candidate in $candidates) {
    $compiler = Join-Path $candidate 'toolchains\llvm\prebuilt\windows-x86_64\bin\clang++.exe'
    if (Test-Path -LiteralPath $compiler) { $ndk = (Resolve-Path -LiteralPath $candidate).Path; break }
}
if ($null -eq $ndk) {
    throw 'Android NDK not found. Pass -AndroidNdkRoot or set ANDROID_NDK_ROOT. Use an NDK supporting API 36 (r29 or newer). The normal MAUI build does not require the NDK because libdualusb.so is included.'
}
$toolBin = Join-Path $ndk 'toolchains\llvm\prebuilt\windows-x86_64\bin'
$compiler = Join-Path $toolBin 'clang++.exe'
$strip = Join-Path $toolBin 'llvm-strip.exe'
$outputFolder = Join-Path $PSScriptRoot 'out\arm64-v8a'
$publishFolder = Join-Path $PSScriptRoot '..\Platforms\Android\native-libs\arm64-v8a'
New-Item -ItemType Directory -Force -Path $outputFolder, $publishFolder | Out-Null
$output = Join-Path $outputFolder 'libdualusb.so'
$compilerArguments = @(
    '--target=aarch64-linux-android36', '-std=c++17', '-O2', '-fPIC',
    '-shared', '-static-libstdc++', '-fvisibility=hidden',
    '-Wall', '-Wextra', '-Werror',
    '-Wl,-z,max-page-size=16384', '-Wl,-z,common-page-size=16384',
    '-Wl,-soname,libdualusb.so',
    (Join-Path $PSScriptRoot 'dualusb.cpp'), (Join-Path $PSScriptRoot 'uac1.cpp'),
    '-llog', '-o', $output
)
Write-Host "Building ARM64 direct USB backend with $ndk"
& $compiler @compilerArguments
if ($LASTEXITCODE -ne 0) { throw "Native compile/link failed ($LASTEXITCODE)." }
& $strip --strip-unneeded $output
if ($LASTEXITCODE -ne 0) { throw "Native strip failed ($LASTEXITCODE)." }
$destination = Join-Path $publishFolder 'libdualusb.so'
Copy-Item -LiteralPath $output -Destination $destination -Force
Write-Host "Published $destination"
Get-FileHash -LiteralPath $destination -Algorithm SHA256
