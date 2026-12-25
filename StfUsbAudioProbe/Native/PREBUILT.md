# Included native library

The Git patch includes `Platforms/Android/native-libs/arm64-v8a/libdualusb.so` so a normal .NET MAUI build does not require the Android NDK.

## Build provenance

- Source: the C++ files in this project's `Native` directory.
- Build date: 2026-12-25.
- Toolchain: official Android NDK r30, revision `30.0.16248370`, Linux x86_64 host.
- Compiler target: `aarch64-linux-android36`.
- Build entry point: `bash Native/build-native.sh <NDK-directory>`.
- C++17, optimization `-O2`, position-independent shared library, static C++ runtime, hidden application symbol visibility, strict compiler warnings.
- Linker maximum and common page sizes: 16,384 bytes. All ELF `LOAD` segments were verified to have `0x4000` alignment.
- Runtime dependencies: Android's `liblog.so`, `libm.so`, `libdl.so`, and `libc.so`. A separate `libc++_shared.so` is not required.
- C ABI exports checked: `du_probe`, `du_start`, `du_status`, `du_finish`, `du_stop`, `du_version`.

The full build flags are in both rebuild scripts. Rebuilding with another toolchain version can produce a different binary hash. The Windows PowerShell rebuild script is supplied but was not executed in this Linux build environment.

## SHA-256 at delivery

| File | SHA-256 |
| --- | --- |
| `Platforms/Android/native-libs/arm64-v8a/libdualusb.so` | `e45d6e3949814324849e70e99a4179f05a19709e99aed3121b93267d1c035c83` |
| `Native/dualusb.cpp` | `f38d93bc09e8776a68073e20e063d3ca439d8b31444dba5dacaf1d7fcad79fe4` |
| `Native/dualusb.h` | `6e1d0ae044648ff6ca91e0cd54b0556bfb09a3a92b26b18657f4d2a1b8c192ec` |
| `Native/uac1.cpp` | `a1848ffc270e5d173db5361c79499b2e1e969d1f768bed03f86df214321d1cad` |
| `Native/uac1.h` | `08c7fc0492bb5503bbc282674258d55c140b2d0d9ea83e9b94776c749a711bbb` |
| `Native/build-native.sh` | `9ad02ed4a76fcf7c3ff4e9da3a9f0950f3f90dd6612c60b7c5540699487d6f3d` |
| `Native/build-native.ps1` | `9e4394970e83d6e770d194cc01fccdf0c63d1b02fa0d4261d1b0650902efb69b` |

These hashes identify the delivered build and its source; they do not establish device compatibility. Real streaming must still be tested on the Samsung tablet with both DACs attached.

## Third-party runtime notices

The statically linked C++ runtime and Android toolchain components retain their upstream license terms. The upstream NDK distribution's notice files are included in `ThirdParty/Android-NDK-NOTICE.txt` and `ThirdParty/Android-NDK-NOTICE.toolchain.txt`. The project's existing repository license applies to the new application source.
