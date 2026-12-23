# OTOcam300 Android diagnostics

This is a diagnostic follow-up based on `feature/bekesy-audiometry`, commit
`7eddf66cbabc05e93f897cae3c3617704187fe2b` (Camera debugging). It replaces the
previous diagnostics patch that did not match the updated view. The automatic
UVC format-selection code is already included in this branch revision. This patch
does not claim to fix OTOcam300 streaming, change the requested format, or add
retries. No package versions or dependencies are changed.

## Evidence from the device

- OTOcam300, USB VID:PID `0C33:0302`.
- Android advertises YUY2 at 720x720, 650x650, 550x550 and 200x200, each with
  frame intervals 416666, 500000, 625000 and 833333 in 100 ns units
  (approximately 24, 20, 16 and 12 fps).
- Video endpoint `0x83` uses **bulk** transfers. The zero isochronous capacity
  estimate in the report is therefore expected; it is not the bulk link speed.
- The selected 720x720 / 416666 / YUY2 mode is advertised. Windows also works
  with 720x720, 24 fps, YUY2. Another USB camera works on the same Android tablet.
- The most recent reported error was `Pipeline did not reach PLAYING; it stopped
  in Ready`. The old handler overwrote every preceding SDK error with this one.

These observations do not identify the failed USB control request, transfer, or
pipeline element. They do not establish that a lower resolution will fix capture.

## What this follow-up changes

The handler retains the first fatal SDK error, records timestamped events, and
does not stop capture for `Info` or `Warning` events. The SDK's `OnError` event can
carry these non-error messages, especially with debug mode enabled.

Only VID:PID `0C33:0302` enables detailed SDK file logging. The capture engine's
telemetry is disabled. Local logs use the app's `otoscopy-sdk` cache directory,
cleared on the next OTOcam attempt after the previous engine has stopped. This
assumes the app's existing single active otoscopy view. Logs contain SDK technical
details; this patch does not add images or the examination reference to them.

**Copy camera details** includes the advertised modes from the previous patch,
the SDK event history, and available text-log excerpts. It reads logs in the
background while holding the existing camera-operation lock. It does not open or
reconfigure the USB camera. The history retains the first 16 and last 48 events,
with a 2048-character limit per event. At most two text log files are included,
with at most 32 KiB read per file (head and tail for larger files).

## Test on the tablet

1. Apply this follow-up to the current development branch at the revision above.
   Do not apply the previous diagnostics patch first. Rebuild and install.
2. Open otoscopy and connect the OTOcam300 once. Wait for success or the error.
3. If it fails, wait about five seconds for buffered SDK logs, then tap
   **Copy camera details** before reconnecting or closing/reopening the view.
4. Paste the complete copied text into the troubleshooting conversation. Text
   preserves the full log more reliably than a screenshot.

The history is useful even if no SDK file is available. If this still contains
only a generic start error, a native Android logcat trace will be needed. The
native bridge uses the `VisioForge_UVC` log tag; SDK text logs do not necessarily
include native libusb/libuvc messages.

## Validation and limits

Run the platform-independent regression checks with:

```powershell
dotnet run --project Tests/OtoscopyDiagnostics/OtoscopyDiagnostics.Tests.csproj --configuration Release
```

The tests cover bounded event history, concurrency, log excerpts and unavailable
files. The SDK APIs used here were separately checked by compiling against
VisioForge.Core from version 2026.11.12. These checks are not a full MAUI/Android
build or a test of the physical OTOcam300; both require validation on the target
development setup and tablet.
