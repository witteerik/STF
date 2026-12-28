# Native library provenance and Android 12 builds

The Android 12 update is supplied as source. Build the native library locally
before building the MAUI project; no new native binaries are supplied in the
patch. Both scripts build these two outputs from the same C++ source:

| Android ABI | Compiler target | Published library, relative to `StfUsbAudioProbe` |
| --- | --- | --- |
| `arm64-v8a` (64-bit ARM) | `aarch64-linux-android31` | `Platforms/Android/native-libs/android-31/arm64-v8a/libdualusb.so` |
| `armeabi-v7a` (32-bit ARM) | `armv7a-linux-androideabi31` | `Platforms/Android/native-libs/android-31/armeabi-v7a/libdualusb.so` |

API 31 is the native minimum for both Android 12 and Android 16 installations.
The MAUI project packages these API 31 paths and requires both ABIs for its
default universal APK. An explicit `-r android-arm` or `-r android-arm64` build
requires the selected ABI.
The scripts also retain build outputs in `Native/out/android-31/<ABI>/`.

## Native rebuild required for 0.3.0

The hardware-gain diagnostic adds native exports and changes native source.
Rebuild both API 31 libraries with the existing script before rebuilding and
reinstalling the MAUI app. The 0.2.x libraries are not sufficient for this update.
The managed preflight requires `du_gain_api_version()` to return `1`; an older
library produces an explicit rebuild/reinstall error before USB access.

## Build from source

Use the official Android NDK, preferably r30. No Visual C++ solution project,
CMake, or Ninja is required by these scripts.

From the repository root in PowerShell, with `$probeNdk` set to the NDK directory:

```powershell
& .\StfUsbAudioProbe\Native\build-native.ps1 -AndroidNdkRoot $probeNdk
```

From the repository root on Linux or macOS:

```bash
bash StfUsbAudioProbe/Native/build-native.sh /path/to/android-ndk-r30
```

Both scripts accept `ANDROID_NDK_ROOT` or `ANDROID_NDK_HOME` if no argument is
supplied. PowerShell additionally searches the normal SDK `ndk` directories.
An invalid explicitly supplied NDK directory fails immediately; it never falls
back to a different toolchain. Both ABIs must compile and strip successfully
before either is copied into the MAUI native-library directory.

The shared build settings are C++17, `-O2`, position-independent code, the static
C++ runtime, hidden application symbol visibility, strict compiler warnings,
and a link check for unresolved symbols. Linker maximum and common page sizes
are both 16,384 bytes. A separate `libc++_shared.so` is not required. The C ABI
retains `du_probe`, `du_start`, `du_status`, `du_finish`, `du_stop`, and `du_version`,
and adds `du_start_with_gain` and `du_gain_api_version`. The old `du_start`
signature retains inherited-gain behavior; the new app uses the new entry point
for both inherited and explicitly controlled tests. No existing signature was
changed in place.
The exact compiler and linker flags are recorded in the scripts.

For a manual CMake cross-build, configure each ABI in a separate build directory
using the NDK's `build/cmake/android.toolchain.cmake`,
`-DANDROID_PLATFORM=android-31`, `-DANDROID_ABI=arm64-v8a` or
`-DANDROID_ABI=armeabi-v7a`, and `-DANDROID_STL=c++_static`. CMake builds do not
copy their output to the MAUI project; the scripts above handle that step.

## Historical API 36 binary

The repository still contains the existing
`Platforms/Android/native-libs/arm64-v8a/libdualusb.so`. Its Android ELF note
records API 36 and NDK r30, build `16248370`; it is an ARM64 library.
Its SHA-256 on the patch's base revision is
`11f9bc944cb359ce288b397965a1bb01dd726b11690a76cc56494083f0ef8520`.

That file is retained unchanged for provenance. The updated project does **not**
package it, and the updated scripts do not overwrite it. It is not a substitute
for either API 31 output. Freshly built binaries can have different hashes across
NDK versions and host systems; the PowerShell script prints each local hash.

## Validation boundaries

The source uses the NDK's architecture-specific USBFS structures and native
pointer-sized handles. It does not impose a 64-bit structure layout on a 32-bit
process. Lowering the API baseline and supplying both ABIs makes it possible to
test on Android 12; it does not establish that a particular Lenovo USB host
controller or kernel supports the simultaneous transfers. Verify both DACs on
the physical tablet. The tone format and feedback-based packet scheduling are
unchanged. Version 0.3.0 adds descriptor-derived hardware mute/volume snapshots
during setup, and an opt-in temporary hardware-gain/unmute test with readback and
restoration. It does not establish analogue output level or prove the cause of
the reported Lenovo silence without a physical test.

## Third-party runtime notices

The statically linked C++ runtime and Android toolchain components retain their
upstream license terms. The upstream NDK distribution's notice files are included
in `ThirdParty/Android-NDK-NOTICE.txt` and
`ThirdParty/Android-NDK-NOTICE.toolchain.txt`. The project's existing repository
license applies to the application source.
