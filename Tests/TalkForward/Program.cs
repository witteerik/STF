// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// The production PCM queue is linked directly. All I/O uses numerical test vectors.
using STFM;

int passed = 0;
void Check(bool ok, string description)
{
    if (!ok) throw new Exception(description);
    Console.WriteLine("PASS " + description);
    passed++;
}

void Reject<T>(Action action, string description) where T : Exception
{
    try { action(); }
    catch (T) { Check(true, description); return; }
    throw new Exception(description);
}

// Simulate a sink which sometimes accepts only part of the requested data.
static short[] Drain(TalkForwardPcm pcm, int channels, int limitFrames = 1024)
{
    var samples = new List<short>();
    while (pcm.QueuedFrames > 0)
    {
        int before = pcm.QueuedFrames;
        int frames = pcm.Write((buffer, offset, length) =>
        {
            if (offset % channels != 0 || length % channels != 0 || length > pcm.Input.Length * channels)
                throw new Exception("Invalid transfer boundary");
            int n = Math.Min(length, limitFrames * channels);
            samples.AddRange(buffer.AsSpan(offset, n));
            return n;
        });
        if (frames <= 0 || before - pcm.QueuedFrames != frames)
            throw new Exception("Invalid write progress");
    }
    return samples.ToArray();
}

Check(TalkForwardPcm.SampleCount(102, 240, 1) == 51, "PCM16 microphone bytes to mono frames");
Check(TalkForwardPcm.SampleCount(100, 480, 2) == 50, "Partial stereo output returns a whole number of frames");
Check(TalkForwardPcm.SampleCount(0, 480, 2) == 0, "Empty nonblocking transfer");
foreach (int invalid in new[] { -6, 1, 102, 964 })
    Reject<InvalidOperationException>(() => TalkForwardPcm.SampleCount(invalid, 480, 2),
        $"Reject failed, misaligned or oversized stereo transfer ({invalid} bytes)");

Check(TalkForwardPcm.ChannelMask([1, 2]) == 3, "Stereo hardware mask");
Check(TalkForwardPcm.ChannelMask([4, 1, 32]) == (int.MinValue | 9), "Sparse hardware mask including channel 32");
foreach (int[] invalid in new int[][] { [], [0], [1, 1], [33] })
    Reject<ArgumentException>(() => TalkForwardPcm.ChannelMask(invalid), $"Reject channel list [{string.Join(',', invalid)}]");

Check(TalkForwardPcm.SampleRate(44100, null) == 44100 && TalkForwardPcm.SampleRate(48000, []) == 48000,
    "Unrestricted sinks use the native rate");
Check(TalkForwardPcm.SampleRate(44100, [48000]) == 48000 && TalkForwardPcm.SampleRate(48000, [44100]) == 44100,
    "USB rate restrictions override the primary device rate");
Check(TalkForwardPcm.SampleRate(0, [44100, 48000]) == 48000, "Default to 48 kHz when supported");
Check(TalkForwardPcm.BlockFrames(48000, 192) == 192, "Use a suitable hardware burst");
Check(TalkForwardPcm.BlockFrames(48000, 1024) == 240 && TalkForwardPcm.BlockFrames(44100, 0) == 220,
    "Limit missing or oversized burst hints to roughly 5 ms");

var pcm = new TalkForwardPcm(4, 2, 48000);
Check(pcm.QueuedFrames == 0 && pcm.Write((_, _, _) => throw new Exception("Unexpected write")) == 0,
    "No initial queue delay");
Array.Fill(pcm.Input, (short)400);
pcm.Capture(2, 0);
pcm.Capture(0, 0);
pcm.Capture(2, 0);
Check(Drain(pcm, 2).SequenceEqual<short>([100, 100, 200, 200, 300, 300, 400, 400]),
    "Startup gain ramps once per frame across short reads");

pcm.Input[0] = -321;
pcm.Input[1] = 123;
pcm.Input[2] = short.MaxValue; // This stale tail must never reach the sink.
pcm.Capture(2, 0);
Check(pcm.Write((_, _, _) => 0) == 0 && pcm.QueuedFrames == 2, "Backpressure preserves all frames");
foreach (int invalid in new[] { -6, 1, 6 })
    Reject<InvalidOperationException>(() => pcm.Write((_, _, _) => invalid), $"Reject invalid write count {invalid}");
Check(pcm.QueuedFrames == 2 && Drain(pcm, 2, 1).SequenceEqual<short>([-321, -321, 123, 123]),
    "Partial writes respect sample offsets and omit unread data");
Reject<InvalidOperationException>(() => pcm.Capture(-6, 0), "Reject failed microphone reads");
Reject<InvalidOperationException>(() => pcm.Capture(5, 0), "Reject oversized microphone reads");
Reject<ArgumentOutOfRangeException>(() => pcm.Capture(1, float.NaN), "Reject nonfinite gain");
Check(pcm.QueuedFrames == 0, "Invalid reads enqueue nothing");

Array.Fill(pcm.Input, (short)400);
pcm.Capture(4, 20);
Check(Drain(pcm, 2).SequenceEqual<short>([1300, 1300, 2200, 2200, 3100, 3100, 4000, 4000]),
    "Gain changes smoothly to tenfold amplitude at +20 dB");
new short[] { 4000, -4000, 100, -100 }.CopyTo(pcm.Input, 0);
pcm.Capture(4, 50);
Check(Drain(pcm, 2).SequenceEqual<short>([32767, 32767, -32768, -32768, 1000, 1000, -1000, -1000]),
    "Clamp positive gain and saturate both PCM16 limits without wrapping");
pcm.Capture(4, -50);
Drain(pcm, 2);
pcm.Capture(4, -50);
Check(Drain(pcm, 2).SequenceEqual<short>([71, 71, -71, -71, 2, 2, -2, -2]),
    "Limit slider attenuation to -35 dB");

var headset = new TalkForwardPcm(240, 2, 48000);
Check(!headset.Headphones && headset.RequestedGainDb(0) == 0 && headset.RequestedGainDb(20) == 20,
    "No boost before route verification");
headset.EnableHeadphoneGain();
Check(headset.Headphones && headset.RequestedGainDb(-35) == -20 && headset.RequestedGainDb(0) == 35 &&
      headset.RequestedGainDb(20) == 65 && headset.RequestedGainDb(-99) == -20 && headset.RequestedGainDb(99) == 65,
    "Headphone endpoints and neutral gain, including out-of-range controls");
Check(Enumerable.Range(-35, 55).All(s => headset.RequestedGainDb(s + 1) > headset.RequestedGainDb(s)),
    "Every whole slider step raises the requested headphone gain");
Array.Fill(headset.Input, (short)100);
headset.Capture(240, 0);
var rising = Drain(headset, 2);
Check(rising[0] > 0 && rising[0] < 30 && rising[^1] == 5623, "Ramp into boosted speech with no extra block delay");
headset.Capture(240, 0);
Check(Drain(headset, 2, 11).All(x => x == 5623) && headset.OverCeilingFrames == 0,
    "Quiet speech gets +35 dB in both ears, including across short writes");
foreach (var (slider, expectedLevel) in new[] { (-35, 10), (-22, 100), (-13, 562), (10, 31623) })
{
    headset.Capture(240, slider);
    Drain(headset, 2);
    headset.Capture(240, slider);
    Check(Drain(headset, 2).All(x => x == Math.Min(expectedLevel, 29204)),
        $"Headphone amplitude at slider {slider} respects requested gain and ceiling");
}

var loud = new TalkForwardPcm(240, 2, 48000);
loud.EnableHeadphoneGain();
Array.Fill(loud.Input, (short)10);
loud.Capture(240, 20);
Drain(loud, 2);
loud.Capture(240, 20);
Check(Drain(loud, 2).All(x => x == 17783), "Maximum gives +65 dB to low inputs with room below ceiling");
loud.Input[0] = short.MinValue;
loud.Input[1] = short.MaxValue;
loud.Input[2] = 100;
loud.Capture(3, 20);
var peaks = Drain(loud, 2);
Check(peaks[0] == -29204 && peaks[0] == peaks[1] && peaks[2] > 29200 && peaks[2] <= 29204 &&
      peaks[2] == peaks[3] && peaks[4] == 89,
    "Peak reduction attacks on the first frame with identical gain at both ears");
Check(loud.InputPeak == 32768 && loud.OutputPeak == 29204 && loud.OverCeilingFrames == 3,
    "Statistics count microphone frames once irrespective of output channels");
Check(TalkForwardPcm.PeakDbfs(loud.InputPeak) == "0.0" && TalkForwardPcm.PeakDbfs(loud.OutputPeak) == "-1.0" &&
      TalkForwardPcm.PeakDbfs(0) == "-inf", "Report digital sample peaks even for silence and negative full scale");
Array.Fill(loud.Input, (short)10);
for (int i = 0; i < 120; i++)
{
    loud.Capture(240, 20);
    var chunk = Drain(loud, 2);
    if (chunk.Any(x => x < 0 || x > 17783)) throw new Exception("Recovery overshot requested gain.");
    if (i == 0) Check(chunk.All(x => x == 9), "Hold the peak across short reads after a tap");
    if (i == 13) Check(chunk[^1] == 24, "60 ms exponential recovery after hold even at maximum gain");
    if (i == 119) Check(chunk[^1] == 17783, "Recover fully after a transient without overshoot");
}
Check(loud.LimitedPercent is > 70 and < 85 && loud.OverCeilingFrames == 3,
    "Report time under gain reduction separately from the three samples over threshold");

// A repeating waveform should keep its shape even at deep gain reduction.
// Releasing too quickly between peaks would flatten the quieter samples.
foreach (int rate in new[] { 44100, 48000 })
{
    var sustained = new TalkForwardPcm(rate / 200, 2, rate);
    sustained.EnableHeadphoneGain();
    for (int i = 0; i < sustained.Input.Length; i++)
        sustained.Input[i] = (short)(1400 * Math.Sin(Math.PI * 2 * i / sustained.Input.Length));
    for (int i = 0; i < 40; i++)
    {
        sustained.Capture(sustained.Input.Length, 20);
        var chunk = Drain(sustained, 2, 13);
        if (i == 0) continue;
        for (int j = 0; j < sustained.Input.Length; j++)
            if (Math.Abs(chunk[2 * j] - sustained.Input[j] * 29204d / 1400) > 0.51 || chunk[2 * j] != chunk[2 * j + 1])
                throw new Exception($"Distortion during sustained limiting at {rate} Hz");
    }
    Check(sustained.OutputPeak == 29204 && sustained.LimitedPercent > 99,
        $"Sustained peaks preserve relative sample amplitudes at {rate} Hz");
}

var meter = new TalkForwardPcm(240, 2, 48000);
meter.EnableHeadphoneGain();
Check(meter.InputLevel.P90Dbfs() == "n/a", "No reading before a complete RMS window");
Array.Fill(meter.Input, (short)100);
for (int i = 0; i < 200; i++)
{
    if (i == 199) meter.Input[0] = short.MinValue;
    meter.Capture(240, 0);
    Drain(meter, 2);
}
Check(meter.InputPeak == 32768 && meter.OutputPeak == 29204 && meter.InputLevel.P90Dbfs() == "-50" &&
      meter.OutputLevel.P90Dbfs() == "-15", "One tap changes the peak but leaves sustained level estimates intact");
foreach (var (level, dbfs) in new[] { (0, "-inf"), (short.MinValue, "0"), (1, "-90") })
{
    var rms = new TalkForwardPcm.RmsMeter(44100);
    for (int i = 0; i < 4410; i++) rms.Add((short)level);
    Check(rms.P90Dbfs() == dbfs, $"RMS window handles level {level} without overflow");
}

var startup = new TalkForwardPcm(240, 2, 48000);
int primed = 0;
startup.PrimeOutput((data, offset, n) =>
{
    if (n > 480 || data.AsSpan(offset, n).ContainsAnyExcept((short)0)) throw new Exception("Invalid priming block");
    int wrote = Math.Min(90, n);
    primed += wrote;
    return wrote;
});
Check(primed == 960 && startup.QueuedFrames == 0, "Prime at most 10 ms at 48 kHz, including partial writes");
int attempts = 0;
startup.PrimeOutput((_, _, _) => { attempts++; return 0; });
Check(attempts == 1, "Never wait or force in extra silence if the startup queue is full");
Reject<InvalidOperationException>(() => startup.PrimeOutput((_, _, _) => 1), "Reject a split stereo frame while priming");
startup.Capture(1, 0);
Reject<InvalidOperationException>(() => startup.PrimeOutput((_, _, _) => 0), "Never prime on top of pending live speech");

// At 44.1 kHz the 40 ms queue spans 1764 frames, not a multiple of 220.
var wrap = new TalkForwardPcm(220, 3, 44100);
wrap.Capture(220, 0);
Drain(wrap, 3);
for (int i = 0; i < wrap.Input.Length; i++) wrap.Input[i] = (short)(i - 110);
var expected = wrap.Input.SelectMany(x => new[] { x, x, x }).ToArray();
for (int block = 0; block < 24; block++)
{
    wrap.Capture(220, 0);
    if (!Drain(wrap, 3, 73).SequenceEqual(expected)) throw new Exception("Corrupt frame after circular wrap");
}
Check(wrap.DroppedFrames == 0, "Three packed channels survive repeated wraps and short writes");

var stalled = new TalkForwardPcm(240, 2, 48000);
for (short block = 1; block <= 8; block++)
{
    Array.Fill(stalled.Input, block);
    stalled.Capture(240, 0);
}
Check(stalled.QueuedFrames == 1920 && stalled.DroppedFrames == 0, "Absorb 40 ms of bursty capture");
stalled.Input[0] = 9;
stalled.Capture(1, 0);
Check(stalled.QueuedFrames == 241 && stalled.DroppedFrames == 1680, "Discard old whole frames after a stall");
Check(Drain(stalled, 2, 31).SequenceEqual(Enumerable.Repeat((short)8, 480).Concat<short>([9, 9])),
    "Resume with the latest block and new input in order");
Console.WriteLine($"{passed} talk-forward checks passed.");
