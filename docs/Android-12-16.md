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
