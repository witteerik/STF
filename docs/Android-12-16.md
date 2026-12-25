# STF on Android 12 through 16

## Build and package checks

Build StfResearchSuite with the .NET 10 MAUI Android workload and Android SDK
platform 36. The project keeps the minimum at API 31. The app manifest sets
the target explicitly because the AndroidX Loader library can otherwise supply
target 28 during manifest merging, even when the compile SDK is 36.

Run these commands in PowerShell from the repository root. The last two
commands assume Android SDK Build Tools 36.0.0 is on PATH.

```powershell
dotnet run --project Tests/AndroidPlayback
dotnet run --project Tests/TalkForward
dotnet build StfResearchSuite/StfResearchSuite.csproj -f net10.0-android -c Debug
$apk = "StfResearchSuite/bin/Debug/net10.0-android/com.companyname.ostftabletsuite-Signed.apk"
aapt2 dump badging $apk | Select-String 'SdkVersion|native-code|uses-permission'
zipalign -c -P 16 -v 4 $apk
```

Check for min SDK 31 and target SDK 36 in the APK. The default multi-ABI
build includes armeabi-v7a, arm64-v8a and x86_64. Visual Studio can deploy
just one ABI when a specific device is selected. For the Android 12 Lenovo
running a 32-bit OS, keep armeabi-v7a even if the CPU supports 64-bit code.

The three packaged DSP files are copies of the repository's NDK r28c,
API 31 builds from `libstfdspandroid/out` at revision `a012fca`. Normal builds
do not need the NDK. To regenerate them on Windows, use NDK r28 or newer
and run the existing `libstfdspandroid/build-android-native.ps1` with
`-Clean` to discard machine-specific CMake caches. Review the regenerated
binaries before committing. After updating native dependencies, check
[16 KB compatibility](https://developer.android.com/guide/practices/page-sizes)
for every packaged 64-bit library, including the camera SDK. ZIP alignment
and ELF segment alignment are separate checks.

## Operator setup

STF sets the Android **media** volume for the configured calibration.
It leaves the ringer, notifications, alarms, call volume and Do Not Disturb
policy alone. Silence interruptions on the tablet before testing and stop
other media apps. If using Do Not Disturb, allow media playback and check
the alarm and notification exceptions. Repeat interrupted measurements.
The same media index or percentage on two tablets does not establish
the same output level.

STF still uses shared filesystem paths for media, logs and results. Its
default setup requests microphone access and Android's special All files
access. Camera and USB permissions are handled when opening the otoscope.
Do Not Disturb access is unnecessary.

## Device checks before use

Use test data and a bench setup without a listener. Repeat on the Android 12
Lenovo and the Android 16 Samsung with the intended USB hardware.

1. Test first launch and relaunch. Check permission denial and retry, including
   returning from All files access settings after more than 30 seconds.
   Confirm that the saved media, results and log folders open.
2. With no notification policy access, note the Android sound settings.
   Play a calibration signal with Do Not Disturb off, then with it configured
   to allow media. Confirm that non-media volumes and Do Not Disturb are unchanged.
   Verify the output level and channel routing independently on each device.
3. Exercise QuickSiP and Békésy. During an adaptive sweep, change the media
   index or disconnect the selected output. Check that the run aborts and no
   completed result is recorded. Check dual output on Android 16 if available.
   The player polls every 500 ms, so a fault can precede its detection.
4. Check camera preview, permission refusal, USB reconnection, snapshots and
   report export with the audio interface attached. Check the screen edges,
   back gesture and rotation with both navigation modes.

The host playback tests use test doubles. Device routing, Android permission
dialogs, audio levels and camera operation require the physical setup.

## Checking choppy speech playback

The Android player receives one mixed sound per trial. For HINT and Matrix
(Hagerman), speech and masker have already been summed by the STF mixer.
QuickSiP can prepare trials ahead of time. The static version loads premixed
recordings. Use the same sample rate, media set, output route and transducer
settings when comparing two builds of a test.

1. Before updating, enable **Export all played sounds** (Swedish **Exportera
   alla uppspelade ljud**) on the welcome screen for a demo trial. Listen to
   the corresponding WAV in the log directory under `PlayedSoundsLog` on
   Windows. This is the input to the player, before hardware channel gains
   and crossfades. A defect already in the WAV calls for investigating the
   media and mixer. Turn export off for timing tests, since it adds file I/O.
2. Keep `BufferSize = 1024` in the `AudioTrackBased` section of
   `AudioSystem/AudioSystemSpecification.txt` under the media root. Put it
   before the first `<New transducer>`. Restart the app after editing.
3. With the updated build, use `adb logcat -v time -s STF.Audio`. Repeat
   several HINT and Hagerman sentences and QuickSiP on the Samsung and Lenovo.
   Check the speaker and USB routes separately with the correct configuration.
   Note the `Queue` line and any `Underruns +` messages during a sentence.
   The counter belongs to one AudioTrack and resets when it is recreated.
   An increase during playback indicates that the Android application buffer
   ran dry. A stable count cannot exclude device processing or downstream gaps.
4. If the WAV is clean but playback still breaks up, repeat with
   `BufferSize = 2048` and compare the log, then restore the original value.
   Check levels, left/right routing, onset timing, fades and Békésy on the
   intended hardware before collecting results. Discard interrupted trials.

`block` is the configured number of frames STF renders at a time (1024 frames
are 21.3 ms at 48 kHz). `buffer` and `capacity` are Android's effective and
maximum queue sizes in frames. Regular playback requests at least 50 ms or
one STF block, whichever is larger. The extra room can increase onset latency.
Békésy requests one block on a separate track. Android can adjust either
request for the actual route. No test timing or level constants are changed.

## Talk-forward (TF)

TF sends the clinician's microphone to the selected transducer. Use it before
or after testing, or while paused. Start and Resume turn it off. Amber indicates
setup and green indicates that both routes have been verified and data has begun
flowing. Tap again to stop. Hiding the controls or leaving the page also stops
the microphone. The legacy player interface still calls this feature Talkback.

In the Android `AudioTrackBased` section, STF matches `InputDevice` and
`OutputDevice` independently using `ProductName+DeviceType`. If the configured
microphone is blank or missing, `AllowDefaultInputDevice = True` permits the
tablet's built-in mic. With the option off, an exact input is required. If the
configured output is absent, `AllowDefaultOutputDevice = True` permits Android's
current output, which can be the tablet speaker. A route change during TF stops
forwarding. Check the hardware before restarting TF.

Only verified `UsbHeadset`, `WiredHeadphones` and `WiredHeadset` routes use
the wider range. While active, the label shows the slider position followed
by the requested microphone gain, e.g. `0 → +35 dB`. Between the minimum,
zero and maximum positions, the headphone gain increases linearly in dB,
rounded to the nearest whole dB.

| Slider | Headphones before limiting | Speaker or generic USB |
| ---: | ---: | ---: |
| −35 | −20 dB | −35 dB |
| −22 | 0 dB | −22 dB |
| −13 | +15 dB | −13 dB |
| 0 (initial) | +35 dB | 0 dB |
| +10 | +50 dB | +10 dB |
| +20 | +65 dB | +20 dB |

The previous headphone maximum is now at zero. High gain also amplifies
background noise. The headphone limiter responds immediately, holds the
microphone peak for 10 ms and then lets it decay with a 60 ms time constant.
This keeps repeated peaks from distorting the intervening waveform without
delaying the audio. The −1 dBFS sample ceiling is a digital limit. Physical
SPL depends on the entire playback chain. TF leaves Android media volume
and test calibration unchanged.

1. With headphones off the listener, set the slider to −35 before starting
   TF. Increase gradually. Verify both earpieces and measure speech and peak
   levels with a suitable coupler or ear simulator before use with a listener.
2. Run `adb logcat -v time -s STF.TalkForward` and toggle TF several times.
   Check the actual input and output on the `Ready` line. Test stop, resume,
   app backgrounding, and unplugging USB. Verify the microphone releases and
   no speech resumes on its own. Check normal speech-test playback afterwards.
3. Speak for a minute and check `Stopped` for underruns and dropped frames.
   TF uses a separate PCM16 path. It requests two short blocks of output
   buffering and increases the request on repeated underruns. Android can
   adjust the effective limit. The `BufferSize` used for test playback has
   no effect on TF. The startup code primes the initial output queue with
   silence. Subsequent buffer increases use the incoming microphone samples.
   Keep the slider fixed for each run. `Ready` and `Stopped` report the
   requested gain at those instants. `Ready` also reports Android's current
   and maximum media indices and the nominal device volume curve in dB.
   Compare these before and after the first hearing test if levels differ.
   `Stopped` includes the maximum read gap, session peaks and the following
   counters. No audio is stored.
   - `inputRmsP90Dbfs` and `outputRmsP90Dbfs` give the 90th percentiles of
     complete 100 ms RMS windows in each signal, including pauses. The
     reference is 32768 PCM units. A single tap has less influence on these
     readings than on the peak over a sustained run.
   - `overCeilingFrames` counts samples that would exceed the headphone
     ceiling at the requested gain. `limitedPct` includes all frames where
     the limiter reduced gain, including hold and recovery. If limiting is
     frequent and speech gets no louder, check downstream attenuation and
     the measured output before adding more gain.
4. To measure total delay on the bench, record a brief acoustic tap near the
   tablet mic and the corresponding headphone output on two synchronized
   channels. Divide the sample offset between the two onsets by the recording
   rate. Repeat after a minute to check for drift. Logcat buffer sizes alone
   cannot measure this delay.
