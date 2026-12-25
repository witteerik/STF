# STF Dual USB Probe

An independent .NET MAUI bench diagnostic that attempts simultaneous, direct USB audio playback through two AudioQuest DragonFlys on the Samsung Android 16 tablet. Output A generates a 500 Hz sine wave; output B generates a 1000 Hz sine wave. Each DAC has its own USB connection, worker, output queue, and feedback clock.

The project is included in `STF.sln` and has its own application ID, `se.resonic.stf.usbaudioprobe`. It does not reference or replace STF's normal audio player. The native backend is included as both source and a prebuilt ARM64 library, so an ordinary Visual Studio build does **not** require the Android NDK.

This is an experimental transport and waveform test. It is not a calibrated audiometer. The application cannot confirm analogue output, acoustic level, or suitability for a bone conductor from successful USB transfers alone.

## Supported configuration

| Item | Implementation |
| --- | --- |
| Managed target | .NET 10, `net10.0-android36.0` |
| Minimum Android version | Android 16 / API 36 |
| Processor | ARM64 / `android-arm64` only |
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
| Duration | UI choices 5, 10, 20, or 30 seconds; default 10 seconds |
| Native library | `Platforms/Android/native-libs/arm64-v8a/libdualusb.so` |

Device selection uses the physical USB path and device identity, not just the model name or product ID. Two Cobalts therefore remain two separate choices. The report includes serial numbers after permission has been granted. USB paths can change after reconnection; refresh and check the selections each time.

The parser deliberately rejects unrecognized devices, unsupported formats, and ambiguous descriptors. This is not a general-purpose UAC2/UAC3 driver. A future revision or different DAC may require a descriptor-based extension even if its product name looks familiar.

## Apply the patch

The supplied binary Git patch was prepared against:

```text
branch: feature/android-16
commit: add8c59129d0e53b10a5d4e1aeb2a34011485e49
```

From the STF repository root, check the patch before applying it. Replace the example filename with the actual downloaded patch:

```powershell
git status --short
git apply --check --binary "C:\path\to\STF-DualUsbProbe-add8c59.patch"
git apply --binary "C:\path\to\STF-DualUsbProbe-add8c59.patch"
```

Use the complete downloaded patch file. It contains the native `.so` as a Git binary patch; copying only the visible text of a chat response would omit that library. If `--check` reports a conflict, resolve the base/version difference before applying anything. Existing uncommitted STF work need not be discarded.

## Build and launch in Visual Studio

1. Open `STF.sln` using a Visual Studio installation with .NET 10 MAUI Android support and Android SDK platform 36.
2. Reload the solution if it was already open when the patch was applied.
3. Right-click **StfUsbAudioProbe** and select **Set as Startup Project**.
4. Choose **Debug** and the Samsung Android 16 device. The project already specifies the ARM64 runtime; do not select an x86 emulator or the older Lenovo tablet.
5. Build and deploy the startup project. Building only this project avoids unrelated STF projects or platform targets.

The included native library is used automatically. C++ source does not need to be compiled for this first test. Managed assemblies are embedded into the APK so the installed diagnostic can also be launched directly from the tablet after deployment.

For a command-line build from the repository root:

```powershell
dotnet build .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -f net10.0-android36.0 -c Debug
```

Visual Studio is the simplest deployment route. A CLI build's signed APK is placed under the project's `bin/Debug/net10.0-android36.0/android-arm64/` output tree. If installing it manually, use the actual generated APK path with `adb install -r`.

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

The −60 dBFS setting describes the **peak amplitude of the generated digital sine**, relative to full-scale PCM. Its RMS level is approximately 3.01 dB lower. Hardware volume/mute inherited from the DAC is not forced to maximum or normalized. Android's ordinary media-volume slider is not used as a calibrated level control. A quiet or silent analogue output therefore needs a hardware-volume/mute investigation as well as a transport check; raising the test level is not proof of correct routing.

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
| Counters progress but analogue output is silent | Check the selected L/R channel, cabling, measurement connection, and DAC hardware mute/volume state. Transport success does not prove analogue output. |
| Cleanup/reattachment warning | The report includes the failing restoration step. Stop the app and unplug/replug the affected devices before the next test or normal STF playback. |
| Native library missing or `DllNotFoundException` | Apply the complete binary Git patch, verify the ARM64 `.so` is present, and rebuild. This project intentionally does not include x86 or 32-bit Android libraries. |
| `EntryPointNotFoundException` / outdated native-library message | Rebuild native code with the supplied script, then rebuild and reinstall the application. Managed code and the native ABI must match. |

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

The normal C ABI is `du_probe`, `du_start`, `du_status`, and `du_finish`. `du_finish` consumes its handle on every return value. The older `du_stop` is retained as emergency cleanup. Managed code serializes lifecycle access so status polling cannot race destruction.

## Rebuild native code after source changes

This is optional for the first run. Install an Android NDK that supports API 36, such as r29 or newer. The scripts use the NDK's Clang directly, statically include its C++ runtime, and build ARM64 with 16 KiB ELF segment alignment. They copy the result into the path packaged by the MAUI project.

On Windows, from the repository root:

```powershell
.\StfUsbAudioProbe\Native\build-native.ps1
```

The script searches common SDK/NDK locations and `ANDROID_NDK_ROOT` / `ANDROID_NDK_HOME`. To select an installation explicitly, replace the example path with the actual NDK directory:

```powershell
.\StfUsbAudioProbe\Native\build-native.ps1 -AndroidNdkRoot "C:\Android\Sdk\ndk\YOUR_NDK_VERSION"
```

On Linux or macOS with an appropriate NDK installation:

```bash
bash StfUsbAudioProbe/Native/build-native.sh "$ANDROID_NDK_ROOT"
```

Then rebuild the MAUI application and reinstall it. Rebuilding the native library alone does not replace the copy already installed on the tablet.

An optional MSBuild property can invoke the script during the MAUI build:

```powershell
dotnet build .\StfUsbAudioProbe\StfUsbAudioProbe.csproj -f net10.0-android36.0 -c Debug -p:RebuildUsbProbeNative=true -p:AndroidNdkDirectory="C:\Android\Sdk\ndk\YOUR_NDK_VERSION"
```

Leave `RebuildUsbProbeNative` unset for ordinary builds using the included `.so`.

## Run the native host tests

On Linux, use CMake 3.22 or newer and a C++17 compiler. The transport tests use linker-wrapped USBFS calls and do not require a USB device, Android SDK, or root access:

```bash
cmake -S StfUsbAudioProbe/Native -B /tmp/stf-usb-probe-tests -DBUILD_TESTING=ON
cmake --build /tmp/stf-usb-probe-tests --parallel
ctest --test-dir /tmp/stf-usb-probe-tests --output-on-failure
```

The descriptor/feedback/PCM suite checks valid and malformed descriptors, format/endpoint selection, fractional packet scheduling, feedback rejection, PCM values, silent unselected channels, ramps, and input limits. The mocked transport suite exercises simultaneous contexts, feedback, start/stop, injected failures, descriptor ownership, and final cleanup reporting. These tests cannot reproduce Samsung's actual USB controller, SELinux policy, hub scheduling, or DAC firmware.

## Validation status

Validation completed on 2026-12-25:

- The full Android Debug build succeeded with .NET SDK 10.0.405, with **zero warnings and zero errors**, and produced a signed APK.
- The APK manifest specifies minimum and target API 36; its packaged native ABI is ARM64 only.
- The native library inside the APK matches the included prebuilt library byte for byte. Its six C ABI exports and 16 KiB ELF segment alignment were checked; the APK passed `zipalign -c -P 16 4`.
- Both Linux host test suites passed: descriptor/feedback/PCM validation and the mocked USBFS lifecycle, including two same-model devices, manual stop, missing feedback, short output, unplugging, bandwidth failure, and cleanup.

See `Native/PREBUILT.md` for the NDK version, build flags, and delivered library/source hashes. The Windows native rebuild script was not executed in this Linux environment; normal Visual Studio builds use the included library.

Physical installation, simultaneous playback through the Samsung tablet, and analogue measurements with the Black/Cobalt pair have **not** been performed by the code author. The first run is intended to establish those results. Successful compilation and mocked tests do not establish device compatibility.

## Notices and references

The included native binary is built from the C++ source in this project with the Android NDK. `Native/PREBUILT.md` records its toolchain, exported ABI, alignment checks, runtime dependencies, and source/binary hashes. NDK runtime/toolchain notices are retained in `ThirdParty/Android-NDK-NOTICE.txt` and `ThirdParty/Android-NDK-NOTICE.toolchain.txt`. Keep those notices with redistributed binaries. No libusb or commercial audio-driver binaries are included.

Primary documentation:

- [Android USB host APIs and permissions](https://developer.android.com/develop/connectivity/usb/host).
- [UsbDeviceConnection, including native file-descriptor access](https://developer.android.com/reference/android/hardware/usb/UsbDeviceConnection).
- [Android USB digital audio and the automatic-routing recommendation](https://source.android.com/docs/core/audio/usb).
- [Linux USB host API and asynchronous USB request blocks](https://www.kernel.org/doc/html/latest/driver-api/usb/usb.html).
- [Android support for 16 KiB memory pages and native-library alignment](https://developer.android.com/guide/practices/page-sizes).
