param(
    [string]$AndroidNdkRoot
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# Build both Android 12-compatible ARM ABIs from the checked-in source. No
# Visual C++ solution project is needed. An explicit NDK path is authoritative.
$candidates = New-Object System.Collections.Generic.List[string]
$explicitNdk = $PSBoundParameters.ContainsKey('AndroidNdkRoot')
if ($explicitNdk) {
    if ([string]::IsNullOrWhiteSpace($AndroidNdkRoot)) {
        throw '-AndroidNdkRoot must name an installed Android NDK directory.'
    }
    $candidates.Add($AndroidNdkRoot)
} else {
    foreach ($candidate in @($env:ANDROID_NDK_ROOT, $env:ANDROID_NDK_HOME)) {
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
}

$ndk = $null
foreach ($candidate in $candidates) {
    $compiler = Join-Path $candidate 'toolchains\llvm\prebuilt\windows-x86_64\bin\clang++.exe'
    $strip = Join-Path $candidate 'toolchains\llvm\prebuilt\windows-x86_64\bin\llvm-strip.exe'
    if ((Test-Path -LiteralPath $compiler -PathType Leaf) -and
        (Test-Path -LiteralPath $strip -PathType Leaf)) {
        $ndk = (Resolve-Path -LiteralPath $candidate).Path
        break
    }
}
if ($null -eq $ndk) {
    if ($explicitNdk) {
        throw "The specified Android NDK '$AndroidNdkRoot' does not contain the Windows clang++ and llvm-strip tools. No other NDK was selected."
    }
    throw 'Android NDK not found. Pass -AndroidNdkRoot or set ANDROID_NDK_ROOT. Android NDK r30 is recommended; the native API baseline is 31.'
}
$toolBin = Join-Path $ndk 'toolchains\llvm\prebuilt\windows-x86_64\bin'
$compiler = Join-Path $toolBin 'clang++.exe'
$strip = Join-Path $toolBin 'llvm-strip.exe'
$builds = @(
    @{ Abi = 'arm64-v8a'; Target = 'aarch64-linux-android31' },
    @{ Abi = 'armeabi-v7a'; Target = 'armv7a-linux-androideabi31' }
)
foreach ($build in $builds) {
    $outputFolder = Join-Path $PSScriptRoot "out\android-31\$($build.Abi)"
    New-Item -ItemType Directory -Force -Path $outputFolder | Out-Null
    $output = Join-Path $outputFolder 'libdualusb.so'
    $temporaryOutput = Join-Path $outputFolder 'libdualusb.building.so'
    $compilerArguments = @(
        "--target=$($build.Target)", '-std=c++17', '-O2', '-fPIC',
        '-shared', '-static-libstdc++', '-fvisibility=hidden',
        '-Wall', '-Wextra', '-Wpedantic', '-Werror',
        '-Wl,--no-undefined', '-Wl,-z,max-page-size=16384', '-Wl,-z,common-page-size=16384',
        '-Wl,-soname,libdualusb.so',
        (Join-Path $PSScriptRoot 'dualusb.cpp'), (Join-Path $PSScriptRoot 'uac1.cpp'),
        '-llog', '-o', $temporaryOutput
    )
    Write-Host "Building $($build.Abi), Android API 31, with $ndk"
    try {
        & $compiler @compilerArguments
        if ($LASTEXITCODE -ne 0) { throw "Native compile/link failed for $($build.Abi) ($LASTEXITCODE)." }
        & $strip --strip-unneeded $temporaryOutput
        if ($LASTEXITCODE -ne 0) { throw "Native strip failed for $($build.Abi) ($LASTEXITCODE)." }
        Move-Item -LiteralPath $temporaryOutput -Destination $output -Force
    } finally {
        if (Test-Path -LiteralPath $temporaryOutput) {
            Remove-Item -LiteralPath $temporaryOutput -Force
        }
    }
}

# Publish only after both ABIs have built successfully. Never overwrite or use
# the historical API 36 binary in native-libs\arm64-v8a.
foreach ($build in $builds) {
    $output = Join-Path $PSScriptRoot "out\android-31\$($build.Abi)\libdualusb.so"
    $publishFolder = Join-Path $PSScriptRoot "..\Platforms\Android\native-libs\android-31\$($build.Abi)"
    New-Item -ItemType Directory -Force -Path $publishFolder | Out-Null
    $destination = Join-Path $publishFolder 'libdualusb.so'
    Copy-Item -LiteralPath $output -Destination $destination -Force
    Write-Host "Published $destination"
    Get-FileHash -LiteralPath $destination -Algorithm SHA256
}
