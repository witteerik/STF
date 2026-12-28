# STF Dual USB Probe

An independent .NET MAUI bench diagnostic that attempts simultaneous, direct USB audio playback through two AudioQuest DragonFlys on Android 12 and newer. It can be installed on the Lenovo Android 12 tablet as well as the Samsung Android 16 tablet. Output A generates a 500 Hz sine wave; output B generates a 1000 Hz sine wave. Each DAC has its own USB connection, worker, output queue, and feedback clock.

The project is included in `STF.sln` and has its own application ID, `se.resonic.stf.usbaudioprobe`. It does not reference or replace STF's normal audio player. This compatibility update is supplied as source: **build the native libraries once with the Android NDK before building the app**. Subsequent managed-only builds reuse those local libraries. No new compiled `.so` is supplied in this patch.

This is an experimental transport and waveform test. It is not a calibrated audiometer. The application cannot confirm analogue output, acoustic level, or suitability for a bone conductor from successful USB transfers alone.

## Supported configuration

| Item | Implementation |
| --- | --- |
| Managed target | .NET 10, `net10.0-android36.0` |
| Minimum Android version | Android 12 / API 31 |
| Processors | 32-bit ARM / `android-arm` and 64-bit ARM / `android-arm64`; both included by default |
| App version | 0.3.0 (build 4) |
| MAUI Controls package | 10.0.110 |
| USB vendor | AudioQuest, `0x21B4` / decimal 8628 |
| DragonFly Black | Product `0x0083` / decimal 131 |
| DragonFly Cobalt | Product `0x0085` / decimal 133 |
| Supported combinations | Black + Cobalt, two Cobalts, or two Blacks; one device can also be tested alone |
| USB audio transport | Full-speed USB Audio Class 1, asynchronous stereo output with explicit three-byte feedback |
| Sample rate | Fixed at 48,000 Hz |
| PCM format | Selected from descriptors; packed 24-bit preferred, with supported 16-/32-bit alternatives |
| Signals | A: 500 Hz; B: 1000 Hz |
| Channel choices | Left, right, or both channels independently for each DAC |
| Level | Default −60 dBFS; UI and native validation restrict the range to −90…−30 dBFS |
| Hardware volume/mute | Read during playback setup; inherited by default, with an explicit temporary 0 dB/unmute option |
| Duration | UI choices 5, 10, 20, or 30 seconds; default 10 seconds |
| Native libraries | `Platforms/Android/native-libs/android-31/{armeabi-v7a,arm64-v8a}/libdualusb.so` |

The compile/target SDK remains Android 16. The separate `SupportedOSPlatformVersion` setting supplies the minimum installation version, now API 31. USB attach/detach handling uses the Android 12 APIs on API 31-32 and the newer receiver flag and typed parcelable API on API 33+. Both native libraries are built for API 31, so changing only the manifest or minimum-version property is not sufficient.

Successful installation does not establish that the Lenovo's USB controller and firmware can sustain two simultaneous streams. That is what this probe is intended to investigate. The production STF USB player is not changed by this patch.

Device selection uses the physical USB path and device identity, not just the model name or product ID. Two Cobalts therefore remain two separate choices. The report includes serial numbers after permission has been granted. USB paths can change after reconnection; refresh and check the selections each time.

The parser deliberately rejects unrecognized devices, unsupported formats, and ambiguous descriptors. This is not a general-purpose UAC2/UAC3 driver. A future revision or different DAC may require a descriptor-based extension even if its product name looks familiar.

## Hardware-volume diagnostic in 0.3.0

Earlier probe versions left DAC hardware volume and mute unchanged without reading
them. A valid USB stream could therefore be inaudible if the inherited DAC setting
was muted or heavily attenuated. The digital level in the app is separate from
these hardware controls. For example, a -60 dBFS digital sine plus -40 dB of DAC
attenuation is nominally 100 dB below the corresponding full-scale output; an
active hardware mute suppresses it regardless of those level settings.

Version 0.3.0 reads the descriptor-advertised UAC1 Feature Unit controls after it
has claimed the normal audio interfaces and configured the stream, but before
submitting audio. The report retains original mute/volume, raw wire values,
available volume limits/resolution, and any read errors. The hardware card shows
the settings **at the last test start**, not a continuously polled current value.
The USB volume value `0x8000` is labelled as silence; unavailable readings remain
unavailable rather than being presented as 0 dB or unmuted.

The default mode still leaves all hardware controls unchanged. If a control read
is unavailable, that diagnostic is recorded without preventing inherited-mode
playback. No control request is added to descriptor-only **Inspect descriptors**:
even a USB interface-recipient GET request can require interface ownership.

The new unchecked option is **Temporarily set DAC hardware gain to 0 dB and
unmute**. When selected, the probe saves every relevant original control, checks
the reported volume bounds and resolution, requires 0 dB to be within the reported
range, applies volume before unmuting, and requires exact readback before that
device streams. Only controls
advertised on the selected playback path are addressed. Unsupported topology,
unreadable original state, or unconfirmed setup prevents that controlled test.

On normal stop and error cleanup, modified controls are restored and read back
while the probe still owns the control interface. Restoration failures are
reported, including failed setup rollback. A device unplug or lost interface can
make restoration impossible. The probe does not reacquire a released interface to
override a new owner. These settings are setup snapshots; no volume request is
inserted into the isochronous audio loop or the status-polling path.

Use the app's **Stop** button or let the test finish to exercise orderly cleanup.
Force-stopping the process, including terminating it from the debugger, cannot
guarantee restoration of the saved hardware settings.

**Rebuild the native libraries for this update.** The new app requires gain API 1
and reports an explicit rebuild/reinstall error if it finds an older native
library. No compiled native library is included in this patch.

### Comparing inherited and controlled playback

1. Keep the existing digital level at **-60 dBFS**, duration at **10 seconds**, and
   the temporary hardware-gain option unchecked. Run **A only**, then **B only**.
2. Read the hardware card and save the complete report. Note mute, volume/silence,
   transfer counts, feedback updates, and errors for each device.
3. Check **Temporarily set DAC hardware gain to 0 dB and unmute** and repeat the
   single-device tests with the same digital level. The report should show the
   original values and the verified applied 0 dB/unmuted state separately.
4. If the single-device tests succeed, test **Both A and B** in the same mode.
5. After stopping, check the restoration result. Hardware readback and successful
   transfers do not substitute for checking the intended analogue output.

A blue DragonFly LED indicates 48 kHz; it does not establish output level or
confirm successful sustained transfers. Silence that remains with verified
0 dB/unmuted setup needs the complete transport report and analogue-output check.
The brief sound reported during debugger shutdown is a clue, but by itself does
not identify a particular mute, volume, or USB transfer failure.

References: [AudioQuest's DragonFly FAQ](https://www.audioquest.com/products/dragonfly-cobalt)
documents the LED sample-rate colours and host-controlled DAC volume.
[USB Audio Class 1.0, section 5.2.2.4](https://www.usb.org/sites/default/files/audio10.pdf)
defines the Feature Unit requests, mute state, signed 1/256 dB volume values,
and the special `0x8000` silence value.

## Earlier Visual Studio deployment fix in 0.2.1

Version 0.2.0 could compile and install successfully from Visual Studio, then fail
with `System.DllNotFoundException: dualusb` on the first native call. The native
files could be present on the build computer while absent from the installed APK.

The project previously added `AndroidNativeLibrary` items inside a build target.
Visual Studio can evaluate the project again for a separate `SignAndroidPackage`
step that skips that target. The packaging step then saw no custom native-library
items. A normal command-line build included them, which is why the earlier CLI
validation did not catch the problem.

Version 0.2.1 declares the selected libraries during project evaluation and runs
the native-file validation in packaging-only invocations too. It retains API 31
as the minimum and supports both ARM ABIs. In that 0.2.1 update, the C++ source and
native build scripts were unchanged, so existing API 31 libraries could be reused.
Version 0.3.0 adds native functions and requires a new native build.

**Inspect descriptors** and **Start test** now check that the native library loads
before requesting USB access. A successful check is logged as
`Native USB library load check passed.` A failure records the process architecture,
pointer width, native-library directory, on-disk file presence, and original
exception. Loading is not attempted during app construction, so the diagnostic
page remains available if a load problem occurs. The on-disk check is diagnostic
only; it does not prevent loading a library directly from an APK.

## Apply the patch

The hardware-gain diagnostic source patch was prepared against:

```text
branch: feature/android-usb-player
commit: e3e641e9c7d55505e516b7ab5a18564a7ca1876a
```

From the STF repository root, check the patch before applying it. Replace the example filename with the actual downloaded patch:

```powershell
git status --short
git branch --show-current
git apply --check "C:\path\to\STF-UsbProbe-HardwareGain-e3e641e.patch"
git apply "C:\path\to\STF-UsbProbe-HardwareGain-e3e641e.patch"
```

If `--check` reports a conflict, resolve the base/version difference before applying anything. Existing uncommitted STF work need not be discarded. The historical API 36 ARM64 binary remains unchanged in the repository, but the updated project explicitly excludes it from the APK. A missing API 31 library produces a build error with instructions to compile it locally.

## Build and launch in Visual Studio

1. Apply the patch and rebuild both native libraries using **Build the native libraries** below. Even already generated API 31 libraries must be rebuilt because this update adds native functions. NDK r30 is the version used for native verification.
2. With Visual Studio closed, delete only `StfUsbAudioProbe/bin` and `StfUsbAudioProbe/obj` to remove previous generated APKs and build state. Keep the native libraries under `Platforms/Android/native-libs/android-31`.
3. Open `STF.sln` using a Visual Studio installation with .NET 10 MAUI Android support and Android SDK platform 36. You do not need to retarget the project to Android 12 or install SDK platform 31 to build it.
4. Right-click **StfUsbAudioProbe** and select **Set as Startup Project**.
5. Choose **Debug** and the Lenovo Android 12 device or the Samsung Android 16 device. Both 32-bit and 64-bit ARM are supported; x86/x64 emulators are not included.
6. Build and deploy the startup project. Building only this project avoids unrelated STF projects or platform targets.

Managed assemblies are embedded into the APK so the installed diagnostic can also be launched directly from the tablet after deployment. The page subtitle reads **Android 12+** and the diagnostic report records version **0.3.0 (4)**, the device API level, available ABIs, and the actual process architecture/pointer width.

For a command-line build from the repository root:

```powershell
dotnet build .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -f net10.0-android36.0 -c Debug
```

This command builds a universal ARM APK containing both native ABIs. Visual Studio may select a single ABI for the attached device. An explicit CLI `-r android-arm` or `-r android-arm64` build is also supported and requires the corresponding native library.

Visual Studio is the simplest deployment route. The default CLI build's signed APK is under `StfUsbAudioProbe/bin/Debug/net10.0-android36.0/`; an explicit single-runtime build adds its runtime directory. If installing manually, use the actual generated `*-Signed.apk` path with `adb install -r`.

To check what the connected tablet supports:

```powershell
adb shell getprop ro.build.version.sdk
adb shell getprop ro.product.cpu.abilist
```

For the reported Lenovo installation, the first command should return `31`. An ARM64 CPU can still be paired with a 32-bit Android installation; the reported ABI list, not the CPU's marketing specification, determines what Android can load.

## Prepare the tablet and DACs

1. Stop other applications that might use the DragonFlys, including normal STF playback.
2. On the tablet, open **Settings → Developer options** and turn **Disable USB audio routing ON**. The wording is negative: ON disables Android's automatic audio routing. Reconnect the DACs after changing it.
3. Connect the Black and Cobalt through the USB hub. Use adequate hub power. For the initial test, disconnect other USB audio/video devices so that their periodic bandwidth does not affect the result.
4. Keep both analogue outputs on the bench, connected to suitable measuring equipment or dummy loads. Do not wear connected transducers during this diagnostic.
5. Launch **STF Dual USB Probe**. Use Wi-Fi ADB if you need debugging while the tablet's USB port is in host mode.

The application only **reads** the automatic-routing setting and records it in the report. It does not modify Android settings, require root, or silently change the routing mode. Android's own [USB digital audio guidance](https://source.android.com/docs/core/audio/usb) recommends disabling automatic routing when it interferes with applications that communicate directly with USB audio devices.

After this experiment, stop the test, disconnect the DACs, turn **Disable USB audio routing OFF**, and reconnect the DAC you want to use with normal STF. If Android does not rediscover it immediately, reconnect it once more; a native driver reattachment warning is also recorded if restoration could not be completed.

## First test: Black plus Cobalt

1. Press **Refresh devices**.
2. Select the Black for **Output A · 500 Hz** and the Cobalt for **Output B · 1000 Hz**. Check their displayed USB paths.
3. Press **Inspect descriptors** and accept the USB permission dialog for each selected device. The report records the full descriptors and the native parser's chosen interface, alternate setting, endpoints, and PCM format. Inspection itself does not start audio or claim interfaces.
4. Leave the digital level at **−60 dBFS** and duration at **10 seconds**. Choose the appropriate analogue channel for each output. Selecting one channel writes digital zero to the other.
5. Confirm **Bench test: no transducers worn**.
6. Choose **A only** and press **Start test**. Observe the Black's counters and measure its analogue output.
7. Test **B only** in the same way.
8. Select **Both A and B** and repeat. Both outputs must show progress at the same time, and the respective analogue outputs should contain their different test frequencies.
9. Press **Share diagnostic report** after the run. Attach that text report when reporting the result, including a failed run.

Both USB permissions and both descriptor probes finish before either stream starts. Start times are still sequential and are not sample-synchronous. **Stop** remains available during preparation and playback. A native error, relevant USB disconnection, the first completed stream, or the application moving into the background stops the pair. Keeping the app in the foreground avoids an intentional background stop.

The −60 dBFS setting describes the **peak amplitude of the generated digital sine**, relative to full-scale PCM. Its RMS level is approximately 3.01 dB lower. Hardware gain/mute remain inherited unless the explicit temporary 0 dB/unmute option is selected. Android's ordinary media-volume slider is not used as a calibrated level control. A quiet or silent analogue output therefore needs the hardware-control readback and transport counters as well as an analogue check; raising the digital level is not proof of correct routing.

## What counts as a useful result?

For each selected DAC, look for:

- Successful permission, descriptor probing, and native start.
- Increasing completed output packet counts.
- Valid feedback updates and a feedback-derived sample rate close to 48,000 Hz. A displayed nominal 48 kHz without feedback updates is not sufficient.
- Zero output packet errors, no short-transfer fault, and no feedback timeout.
- A final status after cleanup, with no cleanup warning.
- A measured analogue sine on the intended output and channel: approximately 500 Hz for A and 1000 Hz for B, simultaneously during the dual test.

The feedback follows each DAC's own clock. Small differences in the reported rates are expected to be possible; identical nominal settings do not lock the two devices together. The driver stops if valid feedback is absent for two seconds and also rejects a run that ends without any valid feedback. It does not quietly continue indefinitely at an assumed nominal rate.

Packet counters demonstrate USB transport progress. Analogue measurements establish that the DACs actually produce the intended signals. Neither result alone establishes audiometric calibration, maximum output into a B71/B81 load, hearing-test timing compliance, or sample/phase alignment between devices.

## Reports and logcat

The report contains firmware/device information, USB identities and serial numbers, the read-only routing setting, raw descriptors, native selection metadata, requested test parameters, periodic status JSON, errors, and final cleanup results. A bounded in-memory log retains up to approximately 512 KiB. The on-screen log shows only its most recent portion; **Share diagnostic report** exports the retained full report to a timestamped text file through Android's share sheet.

For complementary logcat output:

```powershell
adb logcat -v threadtime -s STF.UsbProbe
```

After reproducing a problem, save the complete probe-tag log with:

```powershell
adb logcat -d -v threadtime -s STF.UsbProbe > usb_probe_full.txt
```

Do not filter this playback investigation to `dualusb`/`dlopen`: that earlier
loader filter omits native-load success, transfer counters, hardware snapshots,
many playback errors, and final stop/cleanup results.

If the process crashes before it can share a report, collect a wider log after reproducing the failure:

```powershell
adb logcat -d -v threadtime > usb_probe_logcat.txt
```

Describe which DACs were connected, the selected A/B paths, the hub, whether single-device tests worked, and whether both analogue outputs were measured. These details distinguish permission/claim failures from bandwidth, feedback, or analogue-output problems.

## Troubleshooting

| Symptom | Interpretation and next step |
| --- | --- |
| No compatible devices listed | Check USB host mode, hub power, and physical connections. Only the known AudioQuest vendor/product IDs are listed. Refresh after reconnecting. |
| Permission denied or a 60-second timeout | Grant the device-specific USB prompt, keep the app visible, and retry. A denied permission cannot be replaced by an Android audio-routing preference. |
| `EACCES` or `EPERM` during claim/ioctl | Android granted basic USB access, but the operation may still be restricted by this firmware or interface policy. Record the exact failing operation. This app does not attempt root or security-policy changes. |
| `EBUSY` or an unexpected bound driver | Another process/driver may own an interface. Stop other USB audio applications, enable **Disable USB audio routing**, and reconnect. The backend refuses to detach an unexpected driver. |
| `ENOSPC` / periodic bandwidth error, especially only with both DACs | USB isochronous scheduling could not reserve enough periodic bandwidth for this configuration. This is not storage space. Remove other periodic USB devices and compare the single-DAC and dual-DAC runs. A different hub/controller topology may help, but adding power alone does not increase USB periodic bandwidth. |
| An unsupported descriptor/format message | Share the complete report. The parser needs the actual descriptors before adding support. It does not assume that any AudioQuest device has the same format as these two models. |
| No valid feedback or a two-second feedback timeout | The explicit feedback endpoint did not provide usable UAC1 clock information. The driver stops. Descriptor, endpoint, or device-specific behaviour needs investigation. |
| Packet/short-transfer errors or `ENODEV` | Check the exact native error, power, cable/hub stability, and device disconnection. The pair is stopped when one stream fails. |
| Counters progress but analogue output is silent | Read the new hardware-at-start snapshot. Compare inherited mode with the explicit temporary 0 dB/unmute test at the same digital level. Preserve the full report if silence remains with verified hardware settings; also check selected L/R channel, cabling, and analogue output. |
| Cleanup/reattachment warning | The report includes the failing restoration step. Stop the app and unplug/replug the affected devices before the next test or normal STF playback. |
| Install error `Requires newer sdk version #36 (current version is #31)` | The old APK still requires Android 16. Apply this patch, build the API 31 native libraries, clear the probe's `bin`/`obj`, rebuild, and install the new APK. Keep the compile target at `net10.0-android36.0`. |
| `INSTALL_FAILED_NO_MATCHING_ABIS` | Check `ro.product.cpu.abilist`. Build the default universal ARM APK or select the matching ARM runtime. x86/x64 are not supported. |
| `DllNotFoundException: dualusb` after deploying version 0.2.0 from Visual Studio | Apply the 0.2.1 packaging fix, clear the probe's `bin`/`obj`, rebuild, and redeploy. The old project could omit the native library during the separate IDE packaging step even when compilation succeeded. Existing API 31 native libraries can be reused. |
| Native library missing or a load failure with version 0.2.1 | Check the new native-load diagnostic and original exception. If the build inputs are missing, run the native script to create the `android-31` ABI libraries. Rebuild and reinstall the app. A loader error occurs before USB streaming and does not establish a DAC/USB-routing problem. |
| `EntryPointNotFoundException` / outdated native-library message | Rebuild native code with the supplied script, then rebuild and reinstall the application. Managed code and the native ABI must match. |
| Controlled hardware setup is rejected | Save the full setup error. The probe requires readable originals, supported descriptor controls, a valid 0 dB setting, and exact readback. It does not silently select maximum gain or ignore an unsupported request. |
| Original hardware settings could not be restored | The report includes the restoration error. Keep that report; unplug/replug the affected device before another run or returning it to normal Android audio. |

The endpoint's descriptor maximum can influence bandwidth reservation even though the actual 48 kHz audio payload is smaller. A USB 3 hub also does not turn a full-speed DragonFly into a high-speed audio endpoint. Preserve the full report if each DAC works alone but the dual test fails.

## Implementation overview

| File/component | Responsibility |
| --- | --- |
| `MainPage.cs` | Device selection, bench controls, live counters, and report sharing |
| `Models/ProbeModels.cs` | Requests, device identity, distinct-device validation, and managed limits |
| `Platforms/Android/UsbPermissionReceiver.cs` | Explicit, nonexported USB permission receiver and bounded permission waits |
| `Services/UsbProbeService.cs` | Permission/probe/start sequencing, device detach handling, native ownership, polling, and pair shutdown |
| `Services/NativeUsb.cs` | C ABI interop and UTF-8 JSON status decoding |
| `Services/DiagnosticReport.cs` | Bounded diagnostic log and logcat summaries |
| `Native/uac1.*` | Descriptor validation, explicit-feedback decoding, packet lengths, and PCM sine generation |
| `Native/dualusb.*` | USBFS control requests, audio-interface claims, asynchronous URBs, completion checks, and teardown |
| `Native/tests/` | Host tests for descriptors, feedback, PCM, limits, and mocked USBFS lifecycle failures |

Android's `UsbManager` grants permission and opens each device. The native code duplicates the authorized `UsbDeviceConnection` descriptor; the managed connection then closes immediately. Native ownership of the remaining descriptor is important because final close must be able to cancel the stream's USB requests during teardown. The application does not open arbitrary USB device nodes or use root access.

The C++ code calls Linux USBFS directly; it does not depend on libusb, a commercial USB SDK, AudioTrack, or Oboe. It claims the audio control/streaming interfaces and can detach the expected `snd-usb-audio` driver. The HID/MQA interface is left alone. There is no device reset or `SET_CONFIGURATION`. Descriptor-selected alternate settings and, when supported, the endpoint sampling-frequency control configure playback.

Each DAC has its own asynchronous output and feedback queues. Eight output URBs each contain eight one-millisecond packets, giving approximately 64 ms of queued output. The code uses fractional sample counts from three-byte 10.14 feedback to choose packet payload lengths; feedback buffers are separate from output data. This diagnostic prioritizes observable, stable transport over minimum latency.

Signals have 20 ms raised-cosine onset/offset ramps. Manual stop requests a fade in newly generated samples, so queued audio plays first. Stop normally takes roughly the queue depth plus the fade/drain time; it is not an instantaneous hardware mute. Cancellation and error paths retain URB memory until reaping or final descriptor close makes it safe to release. Interface/alternate-setting restoration is attempted and any warning is included in `du_finish`'s final report.

The app uses `du_probe`, `du_start_with_gain`, `du_status`, and `du_finish`, with
`du_gain_api_version` checked during preflight. The original `du_start` remains
available with its original signature and inherited-control behavior.
`du_finish` consumes its handle on every return value. The older `du_stop` is
retained as emergency cleanup. Managed code serializes lifecycle access so status
polling cannot race destruction.

## Build the native libraries

**A native rebuild is required for 0.3.0**, including when you already built the
API 31 libraries for 0.2.x. The scripts use the NDK's Clang directly, statically
include its C++ runtime, and build both ARM ABIs for API 31 with 16 KiB ELF segment
alignment. They publish the results only after both compilations succeed. No
CMake, Ninja, or Visual C++ solution project is needed for this script-based build.

On Windows, from the repository root:

Use the `$probeNdk` variable from your earlier native build, or replace it with the path to your actual NDK installation:

```powershell
& .\StfUsbAudioProbe\Native\build-native.ps1 -AndroidNdkRoot $probeNdk
```

If PowerShell says scripts are disabled, the session-only policy used previously is sufficient:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
& .\StfUsbAudioProbe\Native\build-native.ps1 -AndroidNdkRoot $probeNdk
```

When no NDK argument is supplied, the PowerShell script searches common SDK/NDK locations and `ANDROID_NDK_ROOT` / `ANDROID_NDK_HOME`. An explicitly supplied invalid or empty path fails instead of selecting a different toolchain. NDK r30 is recommended and was used for verification.

On Linux or macOS with an appropriate NDK installation:

```bash
bash StfUsbAudioProbe/Native/build-native.sh "$ANDROID_NDK_ROOT"
```

The new files are:

```text
StfUsbAudioProbe/Platforms/Android/native-libs/android-31/armeabi-v7a/libdualusb.so
StfUsbAudioProbe/Platforms/Android/native-libs/android-31/arm64-v8a/libdualusb.so
```

These generated files and the intermediate native outputs are ignored by Git. Then rebuild the MAUI application and reinstall it. Rebuilding a native library alone does not replace the copy already installed on the tablet.

An optional MSBuild property can invoke the script during the MAUI build:

```powershell
dotnet build .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -f net10.0-android36.0 -c Debug -p:RebuildUsbProbeNative=true "-p:UsbProbeNdkDirectory=$probeNdk"
```

The older `AndroidNdkDirectory` property is also accepted as a fallback. With neither property set, the script can use its environment/discovery behavior. Leave `RebuildUsbProbeNative` unset for ordinary builds using your already compiled API 31 libraries.

## Run the native host tests

On Linux, use CMake 3.22 or newer and a C++17 compiler. The transport tests use linker-wrapped USBFS calls and do not require a USB device, Android SDK, or root access:

```bash
cmake -S StfUsbAudioProbe/Native -B /tmp/stf-usb-probe-tests -DBUILD_TESTING=ON
cmake --build /tmp/stf-usb-probe-tests --parallel
ctest --test-dir /tmp/stf-usb-probe-tests --output-on-failure
```

The descriptor/feedback/PCM suite checks valid and malformed descriptors, format/endpoint selection, fractional packet scheduling, feedback rejection, PCM values, silent unselected channels, ramps, and input limits. The mocked transport suite exercises simultaneous contexts, feedback, start/stop, injected failures, descriptor ownership, and final cleanup reporting. These tests cannot reproduce the actual Lenovo/Samsung USB controller, SELinux policy, hub scheduling, or DAC firmware.

## Validation status

### Earlier API 31 validation (0.2.0, command-line build)

The following checks passed on 2026-12-28. They did not exercise Visual Studio's
separate packaging invocation, which was subsequently found to omit the native
library in that version.

- The full Android Debug build succeeded with .NET SDK 10.0.405, with **zero warnings and zero errors**, and produced a signed APK.
- The signed APK manifest specifies minimum API 31 and target API 36, app version 0.2.0 (2), and both `armeabi-v7a` and `arm64-v8a`.
- The native libraries inside the APK match the locally built API 31 outputs byte for byte; the old API 36 binary is excluded. Both ELF Android API notes are 31. Their six C ABI exports, system-library dependencies, and 16 KiB ELF segment alignment were checked.
- The signed APK passed `zipalign -c -P 16 4` and `apksigner verify --min-sdk-version 31`.
- The bash native build and separate CMake cross-builds succeeded for both ABIs with NDK r30 (`30.0.16248370`).
- Both existing Linux host test suites passed: 58,944 descriptor/feedback/PCM checks and 232 mocked USBFS lifecycle checks, including two same-model devices, manual stop, missing feedback, short output, unplugging, bandwidth failure, and cleanup. Poll-based lifecycle assertion counts can vary between runs.
- MSBuild native item selection was checked for the default universal build and an explicit ARM32 build. Removing the generated ARM32 library produced the intended build error even with the legacy API 36 binary present.
- The optional MSBuild native rebuild succeeded from absent generated libraries, using an explicit NDK path, and selected both newly built API 31 outputs for packaging.

### Visual Studio packaging regression (0.2.1)

The pre-fix failure was reproduced with .NET SDK 10.0.405 and Android workload
36.1.2 by running these as **two separate MSBuild processes** after restoring a
clean probe copy with the API 31 native libraries present:

```powershell
dotnet msbuild .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -t:Build -p:Configuration=Debug -p:RuntimeIdentifier=android-arm -p:BuildingInsideVisualStudio=true
dotnet msbuild .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -t:SignAndroidPackage -p:Configuration=Debug -p:RuntimeIdentifier=android-arm -p:BuildingInsideVisualStudio=true -getItem:AndroidNativeLibrary
```

Before the fix, both commands succeeded, but the second invocation returned an
empty native-library item list, and both signed and unsigned APKs lacked
`lib/armeabi-v7a/libdualusb.so`. The source library and the generated .NET native
loader cache were present. This reproduced a packaging omission without requiring
the physical tablet.

After the fix, the same separate build/sign sequence passed for an explicit ARM32
build and for the default universal ARM build:

- The ARM32 APK contains `lib/armeabi-v7a/libdualusb.so`.
- The universal APK contains both `lib/armeabi-v7a/libdualusb.so` and
  `lib/arm64-v8a/libdualusb.so`.
- Every packaged native file matches the existing API 31 source-build input byte
  for byte. No native recompilation was needed for this correction.
- The manifest reports minimum API 31, target API 36, and version 0.2.1 (3).
- Both APKs passed 16 KiB ZIP alignment and signature verification for API 31.
- Removing the selected native file before a separate packaging invocation caused
  the intended missing-library build error. The file was restored afterward.

These checks exercised the SDK's Visual Studio target sequence on Linux; the
Windows IDE itself and the physical Lenovo were not available for execution.

### Hardware-gain diagnostics (0.3.0)

The following checks passed on 2026-12-28 for the source in this patch:

- Both native host suites passed. Gain tests cover the Cobalt Feature Unit from
  the supplied descriptor, master-only controls, inherited mute/attenuation,
  the `0x8000` silence value, unavailable reads, range/resolution errors, exact
  setup readback, setup-failure rollback, normal stop, unplugging, and failed
  restoration. A final-readback test also detects a later control write changing
  a value that was restored earlier.
- The mocked transport checks require saved originals before a gain write,
  verified hardware settings before controlled audio submission, and stopped
  output before restoration. Descriptor inspection and inherited playback are
  checked to perform no hardware gain/mute writes.
- Inspection of submitted USBFS output buffers confirmed nonzero 24-bit tone
  samples, a peak of 8,389 PCM counts at -60 dBFS, correct 500/1000 Hz waveform
  progression, zero in the unselected channel, and fractional 48/49-frame packet
  lengths. This was a host-side transport mock, not captured Lenovo USB traffic.
- The actual managed parser accepted four JSON snapshots generated by the native
  tests: inherited mute/attenuation, inherited silence, controlled playback, and
  completed restoration. Additional managed checks cover unavailable readings
  and restoration failure; unavailable values are not displayed as 0 dB/unmuted.
- Both final API 31 native libraries compiled with NDK r30. ELF checks confirmed
  all eight public C ABI exports, the Android API 31 note, system dependencies,
  and 16 KiB load-segment alignment for ARM32 and ARM64.
- The full universal Android Debug build and a separate Visual Studio-style
  `SignAndroidPackage` invocation passed with .NET SDK 10.0.405 and Android
  workload 36.1.2. The signed APK reports version 0.3.0 (4), minimum API 31 and
  target API 36. Both packaged native libraries match the final local source
  builds byte for byte. APK signature verification for API 31 and 16 KiB ZIP
  alignment checks passed. This exercised the IDE target sequence on Linux;
  it did not run the Windows Visual Studio interface or the physical tablet.

These checks do not establish the Lenovo's starting hardware mute/volume or
confirm audible output on that tablet. The inherited/controlled comparison and
complete report are still required to identify the physical-device failure.

See `Native/PREBUILT.md` for the build paths, flags, and historical binary provenance. The Windows PowerShell script was reviewed but not executed on Windows; the native build and APK validation above were performed on Linux. No APK or newly compiled native library is included in this source patch.

The earlier probe was reported working with the Black/Cobalt pair on the Samsung Android 16 tablet. This compatibility build still needs installation and playback testing on the physical Lenovo, plus a Samsung regression run. Successful compilation and mocked tests do not establish simultaneous-stream support on the Lenovo.

## Notices and references

The native libraries are built from the C++ source in this project with the Android NDK. `Native/PREBUILT.md` records the source-build procedure and provenance of the excluded historical binary. NDK runtime/toolchain notices are retained in `ThirdParty/Android-NDK-NOTICE.txt` and `ThirdParty/Android-NDK-NOTICE.toolchain.txt`. Keep those notices with redistributed binaries. No libusb or commercial audio-driver binaries are included.

Primary documentation:

- [.NET for Android native-library build items and ABI metadata](https://learn.microsoft.com/en-us/dotnet/android/building-apps/build-items#androidnativelibrary).
- [.NET for Android build properties, including the minimum OS setting](https://learn.microsoft.com/en-us/dotnet/android/building-apps/build-properties).
- [Android Intent APIs, including the API 33 typed parcelable overload](https://developer.android.com/reference/android/content/Intent).
- [Android Context APIs, including the API 33 receiver flags](https://developer.android.com/reference/android/content/Context).
- [Android native ABIs](https://developer.android.com/ndk/guides/abis).
- [Android USB host APIs and permissions](https://developer.android.com/develop/connectivity/usb/host).
- [UsbDeviceConnection, including native file-descriptor access](https://developer.android.com/reference/android/hardware/usb/UsbDeviceConnection).
- [Android USB digital audio and the automatic-routing recommendation](https://source.android.com/docs/core/audio/usb).
- [Linux USB host API and asynchronous USB request blocks](https://www.kernel.org/doc/html/latest/driver-api/usb/usb.html).
- [Android support for 16 KiB memory pages and native-library alignment](https://developer.android.com/guide/practices/page-sizes).
