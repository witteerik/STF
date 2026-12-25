# Android direct USB audio in STF

This change adds `STFM.AndroidUsbAudioPlayer`, an alternative to
`AndroidAudioTrackPlayer` in `STFM.Core`. It implements
`STFN.Core.Audio.SoundPlayers.iSoundPlayer` and `IStreamingSoundPlayer`.
It targets **Android 16 / API 36 or newer, ARM64**, initially with AudioQuest
DragonFly Black and Cobalt USB Audio Class 1 devices.

The patch is based on `feature/android-16`, commit
`ad59b7162046539e922c478feec005000a4aa8f7`. The existing, working
`StfUsbAudioProbe` project is unchanged. The production library has a separate
name, `libstfusb.so`, and takes arbitrary PCM supplied by STF.

## 1. Apply the patch

From the STF repository, with unrelated local changes committed or otherwise
saved, create a working branch from the expected base:

```powershell
git switch feature/android-16
git pull --ff-only
git switch -c feature/android-usb-player
git apply --check "C:\path\to\STF-AndroidUsbAudio-ad59b71.patch"
git apply "C:\path\to\STF-AndroidUsbAudio-ad59b71.patch"
```

`git apply --check` checks the current working tree before changing it. If the
branch has moved since the base commit and the check reports a conflict, keep
that diagnostic rather than forcing the patch over newer changes.

## 2. Build the native library from source

**The patch contains no compiled native library.** The new implementation has
no downloaded third-party USB driver or native runtime dependency. It uses
Android's authorized USB file descriptor, Linux USBFS requests and the NDK's
statically linked C++ runtime. The build scripts do not download tools or code.

On the Windows PC, reuse the Android NDK directory that successfully built the
probe. NDK r30 was used to validate this implementation. The compiler must
support API 36; an explicitly supplied invalid NDK path is an error.

```powershell
$stfRepo = 'C:\Users\HP\source\repos\STF'
$stfUsbNative = Join-Path $stfRepo 'STFM.Core\Platforms\Android\UsbAudio\Native'

# Reuse the working $probeNdk variable from the earlier probe build.
# If opening a new terminal, set it to the same actual NDK directory first:
# $probeNdk = 'C:\your-actual-path\android-ndk-r30'

& "$stfUsbNative\build-native.ps1" -AndroidNdkRoot $probeNdk
```

If PowerShell script execution is disabled in this new terminal, the setting
used for the probe can be applied to this PowerShell process:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
```

The script compiles `stfusb.cpp` and `uac1.cpp`, checks compiler/strip exit
codes, then publishes:

```text
STFM.Core/Platforms/Android/UsbAudio/native-libs/arm64-v8a/libstfusb.so
```

It also prints the resulting SHA-256 hash. This hash identifies your local
build; it is not a claim that different NDK installations produce identical
binary bytes. Source and compiler inspection remain possible independently.

`STFM.Core.csproj` imports `UsbAudio.targets`, which embeds the library into
the Android class library and propagates it to referencing applications.
Build/deploy `StfResearchSuite` normally in Visual Studio, selecting the
Samsung tablet, or use:

```powershell
Set-Location $stfRepo
dotnet build .\StfResearchSuite\StfResearchSuite.csproj -f net10.0-android -r android-arm64
```

After changing native source, rebuild the native library before building the
app. An optional MSBuild property combines the two steps:

```powershell
dotnet build .\StfResearchSuite\StfResearchSuite.csproj -f net10.0-android -r android-arm64 `
  -p:RebuildStfUsbNative=true -p:StfUsbNdkDirectory="$probeNdk"
```

On Linux or macOS, the equivalent native command is:

```bash
bash STFM.Core/Platforms/Android/UsbAudio/Native/build-native.sh /actual/path/to/android-ndk-r30
```

Both scripts build ARM64/API 36 with 16 KiB ELF segment alignment and a static
C++ runtime. Generated libraries and native build directories are ignored by
Git. An ordinary AudioTrack build is still possible without this library or
an installed NDK. Selecting direct USB without its native library produces an
initialization error.

## 3. Select the backend in StfBase

In **`STFN.Core/Settings/OstfBase.vb`**, change the initializer to:

```vb
Public Property DefaultAndroidMediaPlayerType As AudioSystemSpecification.MediaPlayerTypes = AudioSystemSpecification.MediaPlayerTypes.AndroidUsb
```

The delivered initializer remains `AudioTrackBased`. Change it back to select
the original Android backend. The property belongs to the existing
`StfBase` class despite the historical `OstfBase.vb` filename.

The property applies when STF initializes Android with `MediaPlayerTypes.Default`.
An application that explicitly passes a player type can instead pass
`MediaPlayerTypes.AndroidUsb`. Windows continues to use its existing backend.
Changing only a text profile does not select a different player implementation.

The shared Android factory is used both at startup and when applying edited
calibration settings. Screening preparation and speech-test talk-forward also
recognize the new player. There is no automatic switch to AudioTrack or the
tablet speaker if a direct USB setup fails.

## 4. Prepare the tablet

Turn **ON** the switch **Developer options > Disable USB audio routing**
(Swedish: **Inaktivera ljud via USB**), and reconnect the DACs. The switch is
worded negatively: ON disables Android's automatic routing. The direct USB
player reads `Settings.Secure[usb_audio_automatic_routing_disabled]` and expects
`1` before opening audio. An absent value has Android's default meaning of `0`.
Close
the probe and any other application that is currently using the USB audio
interfaces. Grant STF access to each requested USB device.

If the USB player's initialization dialog reports a failure when opening
speech tests or calibration in `StfResearchSuite`, dismissing that dialog
returns to the welcome screen instead of closing the app. Correct the reported
condition and open the page again to retry. An unreadable or unexpected setting
value is reported separately from an OFF switch, with the namespace and
observed value included in the error.

To inspect the setting for the current Android user with ADB:

```powershell
adb shell settings --user current get secure usb_audio_automatic_routing_disabled
```

The expected value is `1`. This command only reads the setting.

The production player acquires only the required audio interfaces. It does
not reset the whole USB device or change its USB configuration. It obtains
access through Android's USB permission mechanism and does not require root.

On a new connection, Android may require USB permission again. If a device is
unplugged during playback, the complete group stops; reconnect and reinitialize
the player before restarting a test.

## 5. Configure Black + Cobalt

The actual STF settings path is:

```text
<MediaRootDirectory>/AudioSystem/AudioSystemSpecification.txt
```

The filename is singular, `AudioSystemSpecification.txt`. Add an
`AndroidUsb` block alongside the existing Windows and AudioTrack blocks. A
commented complete example is included in
`docs/examples/AudioSystemSpecification.AndroidUsb.txt`.

```text
<New media player>
MediaPlayerType = AndroidUsb
OutputDevices = 21b4:0083, 21b4:0085
BufferSize = 1024
AllowDefaultOutputDevice = False
UsbHardwareVolumeDb = 0
AllowDefaultInputDevice = True

<New transducer>
Name = Headphones - DAC 1 - calibration required
HardwareOutputChannels = 1, 2
LoudspeakerAzimuths = -90, 90
LoudspeakerElevations = 0, 0
LoudspeakerDistances = 0, 0
CalibrationGain = 0, 0

<New transducer>
Name = Bone conductor - DAC 2 left - calibration required
HardwareOutputChannels = 3
LoudspeakerAzimuths = 0
LoudspeakerElevations = 0
LoudspeakerDistances = 0
CalibrationGain = 0
```

The identifiers above are Black (`21b4:0083`) followed by Cobalt (`21b4:0085`).
The calibration gains are **placeholders**. Add the measured transducer and
PTA calibration/RETSPL fields required by the intended STF tests.

STF channel numbering follows the ordered output list:

| Device position | Left channel | Right channel |
| --- | ---: | ---: |
| First DAC | 1 | 2 |
| Second DAC | 3 | 4 |
| Third DAC | 5 | 6 |
| Fourth DAC | 7 | 8 |

All `2 × number of DACs` channels remain present even when a transducer uses
only a subset. For example, selecting channel 3 alone does not renumber it to
channel 1. Unused channels receive zero samples. Other STF code continues to
use its normal mixer and hardware-channel numbering.

For a single Black, use:

```text
OutputDevices = 21b4:0083
```

That configuration exposes channels 1 and 2. `OutputDevice` is also accepted
for a single selector; do not specify both `OutputDevice` and `OutputDevices`.

### Two Cobalts, or several Blacks

A model identifier alone is accepted only when exactly one matching card is
connected. Two identical cards need a unique serial number or physical hub
port qualifier, for example:

```text
OutputDevices = 21b4:0085@port:1-1.2, 21b4:0085@port:1-1.3
```

These port values are **examples**, not values to copy without checking.

Use the calibration screen's **View devices** button. It now also inspects
connected Black/Cobalt devices and displays selectors, with an option to copy
the report. This works while `AudioTrackBased` is selected, provided the new
native library has been built and packaged. USB permission is requested on
this explicit inspection action. Inspection does not start USB streaming or
change hardware gain.

A reported unique serial can be used as:

```text
OutputDevices = 21b4:0085@serial:ACTUAL_SERIAL_A, 21b4:0085@serial:ACTUAL_SERIAL_B
```

Use the selector copied from the device listing; special serial characters
use URI percent encoding. A duplicated serial is not a unique identifier.

A physical-port selector uses the USB bus and hub-port chain reported by the
kernel. It is not the transient `/dev/bus/usb/BBB/DDD` device address, which
can change on reconnection. A port selector identifies a **socket/topology**;
label the DAC/transducer cables and keep them connected to their designated
ports. Recheck selectors after changing the hub, tablet or topology. If the
kernel cannot report a stable physical port and the devices lack unique
serials, STF rejects the ambiguous setup.

Three or four cards use the same syntax, with three or four ordered entries.
There is no two-card assumption in the renderer or transport group. Missing,
duplicate or ambiguous devices are errors; remaining cards are never shifted
into different logical channel positions.

### Additional settings

`BufferSize` is frames per managed block, a power of two from 64 to 16384.
Start with 1024. Changing it affects software block duration; it is not a
promise of an exact end-to-end delay.

`AllowDefaultOutputDevice` must be `False`. `InputDevice` and
`AllowDefaultInputDevice` concern the microphone used for talk-forward. Copy
the microphone's Android name from the device listing if an explicit input
is wanted, for example:

```text
InputDevice = SM-X230+BuiltinMic
AllowDefaultInputDevice = False
```

USB profiles are parsed strictly. Misspelled fields, empty list entries,
duplicate fields, invalid channel indices and mismatched transducer vectors
are rejected. Existing Windows and AudioTrack profile parsing retains its
previous behavior.

## 6. Hardware gain and calibration

`UsbHardwareVolumeDb` is required. It specifies the common hardware gain
requested from the DACs' USB Audio Class controls. The native backend reads
the supported control range, saves the previous volume/mute state, sets the
requested gain and unmuted state, and verifies readback before streaming.
It also checks gain/mute while the stream is open and stops on a change or
failed verification. Previous controls are restored on close where the
device remains accessible.

The graph parser follows the selected audio path and supports the master
and per-channel UAC1 controls it can establish unambiguously. Unsupported
or inconsistent control layouts and unrepresentable gain settings fail with
a diagnostic. A device accepting PCM does not by itself prove that its
hardware-gain controls satisfy these checks.

`UsbHardwareVolumeDb = 0` is an explicit 0 dB hardware setting. It does not
mean 0 dB SPL, 0 dB HL or a safe listening level. The effective output also
depends on the STF signal and digital `CalibrationGain`, the DAC and the
connected transducer/load. Verify this path with the intended measurement
setup before using calibrated test levels.

`HostVolumeOutputLevel` is not converted into USB gain. For an `AndroidUsb`
transducer, omit it or use 100. Other percentages are rejected. The Android
media slider is not used to control direct USB output. Retain the old
AudioTrack profile separately and establish/verify the USB profile at its
chosen hardware setting; do not assume the previous calibration transfers.

The new hardware-control checks have automated mock coverage. The Cobalt's
complete configuration descriptor was also transcribed from the user's probe
photo and added to the parser tests. It advertises master volume and mute
without separate left/right control entries; that compact layout is supported.
The supplied photos show both Black and Cobalt completing a ten-second probe
run with zero packet errors. They do not establish the response to the new
hardware-gain requests, so those still need verification on the devices. A
failed check reports the reason instead of sending audio with unknown gain.

## 7. Playback behavior and compatibility

The new player supplies the existing interface operations used by STF:

| Operation | Direct USB behavior |
| --- | --- |
| Normal `Sound` playback | PCM16 or IEEE float32 source, STF mixer routing and calibration |
| Sound replacement / fade | Existing linear or equal-power overlap choice; swap events |
| Streaming | `IStreamingSoundPlayer` / `IAudioSampleSource`, full logical output width |
| Streamed calibration | Sources are already routed/calibrated; no second gain application |
| Stop, fade-out, close, reopen | Group lifecycle, queue drain/flush and explicit errors |
| Speech-test talk-forward | Android microphone capture into the selected logical USB outputs |
| Device reporting | Configured mapping, discovered identifiers, native format/control diagnostics |
| General recording / duplex | Unsupported, as in the existing Android player's recording implementation |

The USB path does not use `AudioTrack` for output. Talk-forward still uses
Android `AudioRecord` for microphone input and the existing gain/limiter
logic. Its bounded microphone backlog follows the existing live-monitor
policy and reports discarded stale microphone frames. This does not apply
to calibrated normal or streaming playback.

Normal playback validates input samples and applies its configured clipping
policy. Streaming sources must provide finite, normalized samples. Invalid
streaming PCM stops playback instead of being silently repaired.

The current native formats are stereo UAC1 at **44.1, 48, 88.2 or 96 kHz**,
provided every selected DAC advertises a supported format at that rate.
Native integer USB packet width is chosen from the descriptor. There is no
automatic sample-rate conversion. Unsupported rates, formats, gain paths or
device descriptors fail explicitly.

The group stops on detach, a transport error, feedback loss, FIFO failure,
excessive inter-device drift or the app leaving the foreground. Restarting
after a failure requires explicit player/test action; an error does not
resume a test behind the user's back. Diagnostics are available through the
device report and Android log tag `STF.UsbAudio`:

```powershell
adb logcat -s STF.UsbAudio
```

As with the existing Android player, `IsPlaying` describes an open/running
group; it may be true while the group is sending silence between sounds.
Swap events describe software rendering transitions, not measured acoustic
onsets. Event handlers must dispatch player reconfiguration to the UI/control
thread; attempting to reopen the stream from its audio callback is rejected.
`StopStreaming` detaches its source and drains already queued samples;
`CloseStream` requests immediate transport cancellation.

## 8. Timing and the limits of multiple USB cards

Each DragonFly has its own sample clock. An ordered multichannel interface
does **not** make separate DACs sample synchronous or phase locked.
Start requests are issued close together after prebuffering, but USB
scheduling and device latency can create different physical onset times.

Each card has its own USB feedback-driven packet schedule and bounded PCM
FIFO. Clinical PCM samples are not silently dropped, duplicated or resampled
to force clock agreement. The managed player monitors completed source-frame
counts using their observation timestamps and a post-start baseline. A change
of more than **100 ms** in relative completion timing stops the group. This
threshold is a transport guard, not a measured synchronization specification
or an allowable interaural test offset.

Finite playback drains and reprimes at real idle boundaries. Long continuous
streaming can eventually hit a clock-drift or FIFO limit. Measure onset,
long-run behavior and routing under the intended load before depending on
multi-device timing in a test. Phase-sensitive or tightly synchronized work
needs hardware with a common clock, or separately designed and validated
clock compensation.

The implementation supports one or more cards, and tests exercise one
through four. Actual three/four-card operation also depends on the tablet's
USB host controller, hub topology, periodic-transfer bandwidth and available
power. USB isochronous allocation failure is reported; software support does
not guarantee that a particular hub/tablet can sustain every requested group
or sample rate. Start at 48 kHz on the known working Black+Cobalt arrangement.

## 9. Validation and first hardware checks

The patch includes portable tests under `Tests/AndroidUsbConfiguration` and
`Tests/UsbAudioManaged`, plus native descriptor/PCM and simulated USBFS
lifecycle tests under `STFM.Core/Platforms/Android/UsbAudio/Native/tests`.

Run the portable managed checks from the repository root:

```powershell
dotnet run --project Tests/AndroidUsbConfiguration/AndroidUsbConfiguration.Tests.csproj
dotnet run --project Tests/UsbAudioManaged/UsbAudioManaged.Tests.csproj
```

On Linux, build and run the native host tests with CMake and a C++17 compiler:

```bash
cmake -S STFM.Core/Platforms/Android/UsbAudio/Native -B /tmp/stfusb-tests -DBUILD_TESTING=ON
cmake --build /tmp/stfusb-tests
ctest --test-dir /tmp/stfusb-tests --output-on-failure
```

The USBFS tests simulate kernel operations. They test error paths and lifetime
handling, and do not replace testing on the Samsung tablet. The earlier probe
has been confirmed working by the user; the newly integrated player has not
yet been run on that hardware by the implementation author.

Validation for this patch:

| Check | Result |
| --- | --- |
| Configuration and ordered device resolution | 82 checks passed |
| Managed PCM rendering, routing, fades, clock monitor and native ABI | 52 checks passed |
| Native descriptor/gain/PCM/FIFO and simulated USBFS lifecycle suites | Both passed; includes four simultaneous simulated DACs and exhaustive PCM16 conversion |
| Native address/undefined-behavior sanitizers | Both suites passed with ASan + UBSan; LeakSanitizer disabled |
| NDK r30 ARM64/API 36 compilation | Passed; 16 KiB ELF load alignment |
| STFM.Core and StfResearchSuite Android ARM64 build | Passed with warnings and no errors |
| APK packaging | New native library present under `lib/arm64-v8a/` and byte-identical to the local native build |
| Existing AndroidPlayback, StreamingPlayback and TalkForward regressions | 51, 9 and 64 checks passed respectively |

The existing Békésy test executable stops at `Nonstandard sweep speed
accepted`: it expects 2 octaves/minute to be rejected, while the current
branch's options validation permits it. The same failure was reproduced on
the clean, unpatched base commit. This patch does not change Békésy protocol
settings or rewrite that unrelated assertion. It therefore does not claim a
fully passing Békésy test suite. The Windows PowerShell native build script
was reviewed but could not be executed on this Linux build host.

Suggested first hardware sequence, using conservative measured output levels:

1. Build the native library, select `AndroidUsb`, and add the separate profile.
2. Verify the device report, hardware gain/readback and mapping for Black+Cobalt.
3. Check channels 1, 2, 3 and 4 individually, then simultaneous output. Confirm
   the physical transducers against the configured order.
4. Test an existing finite speech presentation (QuickSiP, then HINT/Matrix),
   repeated start/stop, and calibration tone replacement/fading.
5. Test Békésy/other streaming, then the speech-test talk-forward control.
6. Confirm disconnect and background transitions stop the whole group; restore
   the connection and reinitialize before restarting.
7. Test a one-card profile. When more cards are available, obtain their actual
   port/serial selectors and extend the same ordered list.

If a new production check fails while the probe still works, copy the device
report and `STF.UsbAudio` log. In particular, volume-control diagnostics,
format/feedback details and the first transport error distinguish device
compatibility from routing or application-lifecycle issues.
