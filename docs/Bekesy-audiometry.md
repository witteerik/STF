# Békésy sweep audiometry

This adds `STFM.Views.BekesyAudiometerView` alongside `UoAudView`, and
`BekesyScreeningSession` as the fourth step of the full screening module. It was
prepared against `feature/usb-otoscopy` at
`06193d7f4b0522d321e84438030e7e05fa1f102f`. No repository changes were pushed.

## Applying the patch

From your STF repository root, with your existing work saved:

```powershell
git switch feature/usb-otoscopy
git apply --check "C:\path\to\STF-Bekesy-usb-otoscopy.patch"
git apply "C:\path\to\STF-Bekesy-usb-otoscopy.patch"
```

If the check reports conflicts, stop and resolve them against your local version;
do not overwrite files to force the patch. The patch adds source files and tests
and changes existing player, calibration-parser and screening files. SDK-style
projects include the new source files automatically. No new application NuGet
dependencies are required.

## Selecting the test and stimulus

The hardcoded choices are in
`STFM.Extension/Screening/Tests/ScreeningAudiometryOptions.cs`:

```csharp
public const bool UseBekesy = true;
public const bool UsePulsedTones = true;
```

Set `UseBekesy` to `false` to restore the existing SAME96/UoAudView session.
Set `UsePulsedTones` to `false` for a continuous-tone Békésy run. A run uses one
stimulus mode throughout; comparison of modes requires separate examinations.
When comparing both, use pulsed first. No automated diagnostic comparison of
pulsed versus continuous traces is included.

Defaults are 125–8000 Hz, increasing frequency at 1 octave/minute; the level
changes at 2.5 dB/second. Holding the response button lowers the level; releasing
it raises the level. With pulsed tones, hold across the short interpulse gaps.
The pulse cycle is 450 ms (40 ms raised-cosine rise, 185 ms plateau, 40 ms fall,
185 ms silence). The oscillator continues advancing during silence.

Each ear starts with 25 seconds of practice at its lowest sweep frequency.
Playback then pauses for staff to confirm understanding or repeat practice.
Few responses prompt a check, but do not prevent measuring an ear with no audible
response. Practice is excluded from the recorded sweep. Both ears must complete
before a result is saved. The full default range takes 6 minutes per ear plus
practice and confirmation, approximately 13 minutes in total.

## Required transducer configuration

Add these fields to the appropriate `<New transducer>` block in your existing
`AudioSystemSpecification.txt`:

```text
PtaRetSplFrequencies = ...
PtaRetSplValues = ...
PtaRetSplReference = headphone model, coupler and source of these reference values
```

The first two fields are paired comma-separated lists: frequency in Hz and
RETSPL in dB SPL, with decimal points. Supply at least two unique positive
frequencies, finite values, and a nonempty reference description. The reference
zero must match the actual transducer and coupler. `RETSPL_Speech` is unrelated
and is not used for this test.

**Legacy DD65v2 example only:** the following values are copied from the RETSPL
table labelled DD65v2 in this branch's existing `UoAudView`. They are not a newly
verified calibration certificate. Use them only when they match your actual
headphones, coupler and calibration; replace the reference description with
your verified source/coupler details.

```text
PtaRetSplFrequencies = 125, 160, 200, 250, 315, 400, 500, 630, 750, 800, 1000, 1250, 1500, 1600, 2000, 2500, 3000, 3150, 4000, 5000, 6000, 6300, 8000
PtaRetSplValues = 30.5, 25.5, 21.5, 17, 14, 10.5, 8, 6.5, 5.5, 5, 4.5, 3.5, 2.5, 2.5, 2.5, 2, 2, 3, 9.5, 15.5, 21, 21, 21
// Set PtaRetSplReference to your verified DD65v2 reference/coupler description.
```

Keep the measured `PtaCalibrationGainFrequencies`/`PtaCalibrationGainValues`
and channel `CalibrationGain` for your actual hardware. Do not copy generic
gain values. The effective sweep is the intersection of the requested range,
the RETSPL range, and the pure-tone correction range. Both curves interpolate
linearly in dB over log2(frequency). Neither curve extrapolates. Changing the
requested range in `BekesyOptions` permits other calibrated ranges, subject to
the sample rate and validation checks.

Each physical ear is resolved from its -90/+90 degree azimuth, including a
reversed channel order. The output applies:

```text
RMS dBFS = dB HL + interpolated RETSPL + interpolated PTA correction
           + that hardware channel's mixer calibration gain - 100
peak amplitude = sqrt(2) * 10^(RMS dBFS / 20)
```

The hardware gain is applied exactly once. Other physical channels are silent.
The level ceiling is the minimum of the requested maximum (default 80 dB HL),
the 0.95 digital peak headroom, and any configured `LimiterThreshold` expressed
as an acoustic SPL ceiling. Frequency-dependent ceilings and limit contact are
recorded. The minimum defaults to -10 dB HL. Missing/inconsistent calibration or
a range that cannot even support the minimum is rejected before that ear plays.

## Playback and lifecycle

The optional `IStreamingSoundPlayer` / `IAudioSampleSource` interfaces extend
the existing PortAudio and Android AudioTrack players. Existing finite-sound
playback remains available. The Békésy source renders float samples directly
into their existing hardware callback/writer blocks. It maintains phase,
frequency, level and pulse-envelope state between blocks; it does not schedule
repeated half-second sounds or depend on crossfade alignment.

Use an STF buffer no longer than 100 ms; 1024 or 2048 frames at 48000 Hz are
reasonable starting configurations. Android adaptive playback requires
contiguous hardware-channel indices starting at 1; unusual sparse channel masks
are explicitly rejected. PortAudio supports its configured physical output
channel count. Configure the selected device and host volume as for other STF
tests. The screening audio lease prevents competing hosted tests and disables
fallback to a default output.

The source clock counts generated samples. Response changes enter subsequent
rendering; previously queued audio cannot be changed. Saved metadata identifies
this time reference and the software block duration. It does **not** claim a
measured DAC timestamp or compensate device/OS latency. Completion continues
rendering silence for a guard interval before detaching, allowing the final
tone ramp to drain. Underruns and player faults abort the run. Closing the view,
leaving the page, backgrounding, cancelling, or disposing stops the stream and
prevents partial results being reported as a complete bilateral examination.

For standalone use, initialize STF and ensure exclusive ownership of its sound
player before hosting the view:

```csharp
var view = new BekesyAudiometerView(selectedTransducer,
    new BekesyOptions { Pulsed = true });
host.Content = view;
view.Finished += (_, _) => { var results = view.Results; /* consume results */ };
view.Failed += (_, e) => { /* handle e.Exception */ };
view.StartTest(); // Displays practice-start button; patient/staff controls progression.
// Before removing the view:
// view.StopTest();
```

## Results and standards scope

The procedure follows ISO 8253-1:2010 clause 7 for unmasked air-conduction sweep
audiometry: low-to-high sweep, familiarization, bilateral measurements and
threshold estimation from the nearest three peaks and three valleys. Their
two mean levels are averaged and rounded to the nearest whole dB. More than
10 dB spread within either selected group produces an uncertainty flag.

Implementation choices beyond that rule are explicit: nearest means distance
on the log-frequency axis; limited/missing tracking is marked uncertain; any
selected reversal more than half an octave away also makes the estimate
uncertain (while retaining the numerical estimate). Sustained inaudibility at
the local upper ceiling is reported as no response with a lower-bound marker.
Lower-limit contact is uncertain, not a fabricated measured threshold. These
extra quality rules are not claimed as requirements of ISO clause 7.

The JSON examination retains the raw 20 ms trace, exact reversals, estimates,
quality counts/spans, stimulus mode, selected range, calibration curves,
physical channels/gains, acoustic ceiling and timing metadata. The PDF report
plots the tracing and estimate markers and labels them as Békésy results.
They are not SAME96 screening-level pass/fail results. The legacy journal
format remains readable because the new details are optional.

This implementation includes no contralateral masking, bone conduction, or
automatic diagnostic interpretation. The procedural implementation does not
establish conformance of the complete audiometer. Verify output level across
the sweep (including intermediate frequencies), routing, pulse envelope,
distortion, output limits, latency and interrupted playback on the actual
Windows/Android equipment before participant use.

Sources consulted:

- [ISO 8253-1:2010, official status](https://www.iso.org/standard/43601.html) (confirmed 2026).
- [Reproduction of ISO 8253-1:2010, clause 7](https://www.scribd.com/document/683588835/ISO-8253-1-2010).
- [Reproduction of IEC 60645-1:2001](https://www.scribd.com/document/660406793/BS-EN-60645-1-2001-Audiometers-Pure-tone-audiometers), the dated instrumentation reference in ISO 8253-1:2010.

The full-clause checks used reproduced primary standards text; publisher public
previews did not include all relevant clauses. No standards text is distributed
in the patch.

## Verification

Run the portable checks with the .NET 10 SDK:

```powershell
dotnet run --project Tests/Bekesy/Bekesy.Tests.csproj -c Release
dotnet run --project Tests/StreamingPlayback/StreamingPlayback.Tests.csproj -c Release
dotnet run --project Tests/ScreeningWorkflow/ScreeningWorkflow.Tests.csproj -c Release
dotnet run --project Tests/ScreeningReport/ScreeningReport.Tests.csproj -c Release
dotnet build STFN.Extension/STFN.Extension.vbproj -c Release
```

These exercise the DSP, actual PortAudio callback via an in-process harness,
calibration/routing, result persistence and report rendering. Callback tests do
not open a physical audio device. Compile-only probes against real MAUI and
Android reference assemblies also check the new view/session and Android player
APIs; they are not full application builds. Android/Windows device builds,
touch/lifecycle testing and electroacoustic measurements remain to be done on
the target systems.
