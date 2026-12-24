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
Check(Drain(pcm, 2).SequenceEqual<short>([400, 400, -400, -400, 10, 10, -10, -10]),
    "Limit attenuation to -20 dB");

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
