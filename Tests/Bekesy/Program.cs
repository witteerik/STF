using STFM.Audio;

int checks = 0;
void Check(bool condition, string message)
{
    checks++;
    if (!condition) throw new Exception(message);
}
void Near(double actual, double expected, double tolerance, string message) => Check(Math.Abs(actual - expected) <= tolerance, $"{message}: {actual} != {expected}");
void Throws(Action action, string message)
{
    try { action(); } catch (ArgumentException) { checks++; return; }
    throw new Exception(message);
}
void Invalid(Action action, string message)
{
    try { action(); } catch (InvalidOperationException) { checks++; return; }
    throw new Exception(message);
}
BekesyCalibration Calibration(double ret = 10, double gain = -5) => new("Test calibration",
    [new(125, ret), new(8000, ret)], [new(125, gain), new(8000, gain)]);
BekesyOptions Options() => new() { StartFrequencyHz = 500, EndFrequencyHz = 1000, SampleRate = 8000, Pulsed = false, MaximumLevelDbHl = 80 };
BekesySampleSource Source(BekesyOptions? options = null, double mixer = 0, double? limit = null) =>
    new(options ?? Options(), Calibration(), "Left", 2, 2, mixer, limit);
void Render(BekesySampleSource source, double seconds, int blockSize = 128)
{
    long remaining = (long)Math.Round(seconds * source.SampleRate);
    float[] buffer = new float[blockSize * source.OutputChannels];
    while (remaining > 0)
    {
        int frames = (int)Math.Min(remaining, blockSize);
        source.Read(buffer, frames);
        remaining -= frames;
    }
}

var calibration = new BekesyCalibration("Known fixture", [new(125, 10), new(500, 30)], [new(125, -5), new(500, 5)]);
Near(calibration.RetSplAt(250), 20, 1e-12, "RETSPL interpolation is linear in log frequency");
Near(calibration.CombinedGainAt(250), 20, 1e-12, "Separate correction interpolation");
Near(calibration.RetSplAt(125), 10, 0, "Exact calibration anchor");
Throws(() => calibration.CombinedGainAt(124), "Extrapolation accepted below range");
Throws(() => calibration.RetSplAt(501), "Extrapolation accepted above range");
Throws(() => new BekesyCalibration("Missing", [], [new(125, 0), new(8000, 0)]), "Missing RETSPL accepted");
Throws(() => new BekesyCalibration("Duplicate", [new(125, 0), new(125, 1)], [new(125, 0), new(8000, 0)]), "Duplicate frequency accepted");
Throws(() => Source(Options() with { StartFrequencyHz = 100 }), "Uncalibrated source range accepted");
Throws(() => Source(Options() with { OctavesPerMinute = 2 }), "Nonstandard sweep speed accepted");
var nonBinaryAnchor = new BekesyCalibration("200 Hz lower endpoint", [new(200, 10), new(1000, 10)], [new(200, 0), new(1000, 0)]);
var endpointSource = new BekesySampleSource(Options() with { StartFrequencyHz = 200 }, nonBinaryAnchor, "Left", 2, 1, 0, 80);
endpointSource.Read(new float[256], 128);
Near(endpointSource.Snapshot.FrequencyHz, 200, 0, "Rounded logarithm stays inside strict calibration range");

STFN.Core.Audio.AudioSettings deviceSettings = new STFN.Core.Audio.AndroidAudioTrackPlayerSettings
    { NumberOfOutputChannels = 4, NumberOfInputChannels = 0, FramesPerBuffer = 128 };
var headphones = new STFN.Core.AudioSystemSpecification(STFN.Core.AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased, ref deviceSettings)
{
    Name = "Four-channel test device",
    HostVolumeOutputLevel = 100,
    HardwareOutputChannels = [2, 4],
    LoudspeakerAzimuths = [90, -90],
    CalibrationGain = [7, -3],
    PtaRetSplFrequencies = [250, 8000],
    PtaRetSplValues = [10, 20],
    PtaRetSplReference = "Test fixture reference",
    PtaCalibrationGain = new SortedList<int, double> { [125] = -2, [6000] = 3 }
};
headphones.SetupMixer();
Check(headphones.CanPlay && headphones.IsHeadphones(), "Test transducer/mixer fixture invalid");
var selectedCalibration = BekesyTransducerCalibration.Create(headphones);
Near(selectedCalibration.MinimumFrequencyHz, 250, 0, "Calibration intersection lower limit");
Near(selectedCalibration.MaximumFrequencyHz, 6000, 0, "Calibration intersection upper limit");
var selectedRange = BekesyTransducerCalibration.RestrictRange(headphones, new BekesyOptions());
Near(selectedRange.StartFrequencyHz, 250, 0, "Requested sweep restricted to calibrated start");
Near(selectedRange.EndFrequencyHz, 6000, 0, "Requested sweep restricted to calibrated end");
var leftOutput = BekesyTransducerCalibration.GetEarOutput(headphones, "Left", 4);
var rightOutput = BekesyTransducerCalibration.GetEarOutput(headphones, "Right", 4);
Check(leftOutput.HardwareChannel == 4 && rightOutput.HardwareChannel == 2, "Swapped azimuth/noncontiguous hardware mapping");
Near(leftOutput.MixerGainDb, -3, 0, "Left physical-channel calibration");
Near(rightOutput.MixerGainDb, 7, 0, "Right physical-channel calibration");
Invalid(() => BekesyTransducerCalibration.GetEarOutput(headphones, "Left", 2), "Physical output beyond device channel count accepted");
Invalid(() => BekesyTransducerCalibration.RestrictRange(headphones, new BekesyOptions { StartFrequencyHz = 7000 }), "Disjoint requested sweep accepted");
headphones.PtaRetSplReference = "";
Invalid(() => BekesyTransducerCalibration.Create(headphones), "Missing RETSPL reference accepted");
headphones.PtaRetSplReference = "Restored test reference";
headphones.PtaRetSplValues = [];
Invalid(() => BekesyTransducerCalibration.Create(headphones), "Missing RETSPL table accepted");

// Rendering the same physical time in different block partitions must produce
// exactly identical samples: catches accidental oscillator/envelope resets.
var a = Source(Options() with { Pulsed = true });
var b = Source(Options() with { Pulsed = true });
float[] whole = new float[16000], partitioned = new float[16000];
a.Read(whole, 8000);
int done = 0;
foreach (int block in new[] { 137, 2048, 1, 2999, 2815 })
{
    float[] part = new float[block * 2];
    b.Read(part, block);
    Array.Copy(part, 0, partitioned, done * 2, part.Length);
    done += block;
}
Check(whole.SequenceEqual(partitioned), "Signal changes with callback partitioning");
Check(whole.Where((sample, index) => index % 2 == 0).All(sample => sample == 0), "Inactive physical channel is not silent");

Near(BekesySampleSource.PulseEnvelope(0), 0, 0, "Pulse starts at zero");
Near(BekesySampleSource.PulseEnvelope(.02), .5, 1e-12, "Pulse rise midpoint");
Near(BekesySampleSource.PulseEnvelope(.1), 1, 0, "Pulse plateau");
Near(BekesySampleSource.PulseEnvelope(.245), .5, 1e-12, "Pulse fall midpoint");
Near(BekesySampleSource.PulseEnvelope(.3), 0, 0, "Pulse silent interval");
Near(BekesySampleSource.PulseEnvelope(.47), .5, 1e-12, "Pulse repeats at 450 ms");

// Verify generated RMS against a separately calculated level, including mixer
// gain once. Use a held lower bound for a stationary, full-cycle sine segment.
var amplitudeOptions = Options() with { MinimumLevelDbHl = 30, StartLevelDbHl = 30 };
var amplitudeSource = Source(amplitudeOptions, mixer: -6);
amplitudeSource.SetResponse(true);
Render(amplitudeSource, 1);
float[] tone = new float[16000];
amplitudeSource.Read(tone, 8000);
double rms = Math.Sqrt(tone.Where((_, index) => index % 2 == 1).Average(sample => (double)sample * sample));
Near(20 * Math.Log10(rms), 30 + 10 - 5 - 6 - 100, 1e-6, "RMS calibration and mixer gain");
Near(STFN.Core.DSP.Standard_dBSPL_To_dBFS(0), -100, 0, "Engine SPL/FS constant agrees with STF");

var slope = Source();
Render(slope, 2);
Near(slope.Snapshot.LevelDbHl, 35, 1e-8, "Release raises level by 2.5 dB/s");
slope.SetResponse(true);
Render(slope, 1);
Near(slope.Snapshot.LevelDbHl, 32.5, 1e-8, "Press lowers level by 2.5 dB/s");
Check(slope.Snapshot.FamiliarizationReversals == 1, "Familiarization reversal not retained");
Check(slope.GetReversalSnapshot().Length == 0, "Familiarization leaked into sweep reversals");
Render(slope, 22);
Check(slope.Snapshot.Phase == BekesyPhase.AwaitingSweep, "Familiarization did not pause for operator");
float[] silence = Enumerable.Repeat(1f, 256).ToArray();
slope.Read(silence, 128);
Check(silence.All(value => value == 0), "Awaiting operator is not silent");
slope.SetResponse(false);
slope.BeginSweep();
Render(slope, 10);
Near(slope.Snapshot.FrequencyHz, 500 * Math.Pow(2, (10 - 1.0 / 8000) / 60), 1e-8, "One octave per minute");
slope.SetResponse(true);
Render(slope, .1);
var firstPeak = slope.GetReversalSnapshot().Single();
Check(firstPeak.IsPeak && Math.Abs(firstPeak.TimeSeconds - 10) < 1e-9, "Sweep response reversal has incorrect time/type");
Render(slope, 49.9);
Check(slope.IsCompleted, "Sweep did not complete at exactly one octave");
Near(slope.Snapshot.FrequencyHz, 1000, 0, "Sweep endpoint frequency");
Check(slope.GetTraceSnapshot().All(point => point.FrequencyHz >= 500 && point.FrequencyHz <= 1000), "Trace outside selected frequency range");
slope.Read(silence, 128);
Check(silence.All(value => value == 0), "Completed source continues sounding");

var stop = Source();
Render(stop, 1);
stop.RequestStop();
Render(stop, .04);
Check(stop.Snapshot.Phase == BekesyPhase.Stopped, "Stop ramp did not finish in 40 ms");
stop.Read(silence, 128);
Check(silence.All(value => value == 0), "Stopped source continues sounding");

var limited = Source(mixer: 20, limit: 55);
Render(limited, 25);
Near(limited.Snapshot.UpperLimitDbHl, 45, 1e-10, "Acoustic ceiling subtracts RETSPL only");
limited.BeginSweep();
Render(limited, 60);
Check(limited.GetTraceSnapshot().All(point => point.LevelDbHl <= point.UpperLimitDbHl + 1e-9), "Presentation exceeds calibrated ceiling");
Check(limited.GetResult().Thresholds.All(point => point.Status == BekesyThresholdStatus.NoResponse), "No-response sweep fabricated thresholds");

BekesyTracePoint[] goodTrace = [new(0, 500, 20, 80, false, false, false), new(60, 2000, 20, 80, true, false, false)];
BekesyReversal[] goodReversals = [new(10, 900, 30, true, false), new(12, 930, 10, false, false),
    new(14, 970, 32, true, false), new(16, 1020, 12, false, false), new(18, 1060, 28, true, false), new(20, 1100, 8, false, false)];
var threshold = BekesyThresholdEstimator.Estimate(1000, goodTrace, goodReversals);
Check(threshold.Status == BekesyThresholdStatus.Reached && threshold.LevelDbHl == 20, "Three-maxima/three-minima threshold rule");
var unreliable = goodReversals.ToArray();
unreliable[0] = unreliable[0] with { LevelDbHl = 45 };
Check(BekesyThresholdEstimator.Estimate(1000, goodTrace, unreliable).Status == BekesyThresholdStatus.Uncertain, "More than 10 dB peak span accepted");
Check(BekesyThresholdEstimator.Estimate(1000, goodTrace, goodReversals.Take(4).ToArray()).Status == BekesyThresholdStatus.Uncertain, "Insufficient reversals accepted");
Check(BekesyThresholdEstimator.Estimate(4000, goodTrace, goodReversals).Status == BekesyThresholdStatus.NotMeasured, "Unmeasured frequency accepted");
var stale = BekesyThresholdEstimator.Estimate(2000, goodTrace, goodReversals);
Check(stale.Status == BekesyThresholdStatus.Uncertain && stale.LevelDbHl == 20, "Distant stale reversals labelled reliable or numeric estimate lost");

Console.WriteLine($"PASS: {checks} Békésy engine checks.");
