// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// Portable tests link the production renderer and clock monitor, without a DAC.
using STFM;
using STFN.Core;
using STFN.Core.Audio;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundScene;

int passed = 0;
void Check(bool condition, string description)
{
    if (!condition) throw new Exception(description);
    passed++;
    Console.WriteLine("PASS " + description);
}
void Reject<T>(Action action, string description) where T : Exception
{
    try { action(); }
    catch (T) { Check(true, description); return; }
    throw new Exception("Expected " + typeof(T).Name + ": " + description);
}
bool Close(double a, double b, double tolerance = 0.000002) => Math.Abs(a - b) <= tolerance;

Check(System.Runtime.InteropServices.Marshal.SizeOf<UsbAudioNative.Stats>() == 112,
    "Managed transport statistics match the fixed 112-byte C ABI");
Check(System.Runtime.InteropServices.Marshal.OffsetOf<UsbAudioNative.Stats>(nameof(UsbAudioNative.Stats.AcceptedFrames)).ToInt32() == 32 &&
      System.Runtime.InteropServices.Marshal.OffsetOf<UsbAudioNative.Stats>(nameof(UsbAudioNative.Stats.FeedbackHz)).ToInt32() == 104,
    "Native 64-bit counters and feedback double have the expected field offsets");

DuplexMixer Mixer(int devices, int[] hardware, double[]? gains = null)
{
    AudioSettings settings = new AndroidUsbAudioPlayerSettings(Enumerable.Range(1, devices)
        .Select(index => AndroidUsbDeviceSelector.Parse($"21b4:0085@port:1-1.{index}")), 64);
    var transducer = new AudioSystemSpecification(AudioSystemSpecification.MediaPlayerTypes.AndroidUsb, ref settings)
    {
        HardwareOutputChannels = hardware.ToList(),
        CalibrationGain = (gains ?? new double[hardware.Length]).ToList(),
        LoudspeakerAzimuths = new double[hardware.Length].ToList(),
        LoudspeakerElevations = new double[hardware.Length].ToList(),
        LoudspeakerDistances = new double[hardware.Length].ToList(),
        HostVolumeOutputLevel = 100
    };
    return new DuplexMixer(transducer);
}

Sound Sound(params float[][] channels)
{
    var result = new Sound(new WaveFormat(48000, 32, channels.Length));
    for (int c = 0; c < channels.Length; c++) result.WaveData.set_SampleData(c + 1, channels[c]);
    return result;
}

foreach (int devices in new[] { 1, 2, 3, 4 })
{
    int outputs = devices * 2;
    int[] hardware = Enumerable.Range(1, outputs).ToArray();
    var mixer = Mixer(devices, hardware);
    var samples = hardware.Select(c => Enumerable.Repeat(c / 16f, 12).ToArray()).ToArray();
    var sound = Sound(samples);
    var renderer = new UsbPcmRenderer(outputs, 4, 48000, 0, false);
    renderer.Queue(sound, mixer);
    renderer.Read(false, out bool started, out bool finished);
    Check(started && finished, $"N={devices}: initial swap and one-block fade events");
    float[] block = renderer.Read(false, out started, out finished);
    Check(!started && !finished, $"N={devices}: events are not repeated on steady playback");
    var stereo = Enumerable.Range(0, devices).Select(_ => new float[8]).ToArray();
    UsbPcmRenderer.Split(block, stereo, 4);
    for (int device = 0; device < devices; device++)
    {
        Check(Enumerable.Range(0, 4).All(i => Close(stereo[device][i * 2], (device * 2 + 1) / 16f) &&
            Close(stereo[device][i * 2 + 1], (device * 2 + 2) / 16f)),
            $"N={devices}: DAC{device + 1} receives physical channels {device * 2 + 1}/{device * 2 + 2}");
    }
}

foreach (int devices in new[] { 2, 3, 4 })
{
    var renderer = new UsbPcmRenderer(devices * 2, 4, 48000, 0, false);
    renderer.Queue(Sound(Enumerable.Repeat(.2f, 12).ToArray(), Enumerable.Repeat(-.3f, 12).ToArray()),
        Mixer(devices, [3, 4]));
    renderer.Read(false, out _, out _);
    float[] block = renderer.Read(false, out _, out _);
    Check(Enumerable.Range(0, 4).All(frame => Enumerable.Range(0, devices * 2).All(channel =>
            Close(block[frame * devices * 2 + channel], channel == 2 ? .2 : channel == 3 ? -.3 : 0))),
        $"N={devices}: wave channels 1/2 route to physical 3/4; all unselected slots remain zero");
}

{
    var renderer = new UsbPcmRenderer(2, 4, 48000, 0, false);
    var mixer = Mixer(1, [1, 2], [20 * Math.Log10(2), -20 * Math.Log10(2)]);
    renderer.Queue(Sound(Enumerable.Repeat(.2f, 12).ToArray(), Enumerable.Repeat(.2f, 12).ToArray()), mixer);
    renderer.Read(false, out _, out _);
    var block = renderer.Read(false, out _, out _);
    Check(Close(block[0], .4) && Close(block[1], .1), "Apply per-hardware calibration exactly once to ordinary sounds");
    float[] alreadyCalibrated = [.4f, .1f, 0, 0];
    var stereo = new[] { new float[2], new float[2] };
    UsbPcmRenderer.Validate(alreadyCalibrated, false);
    UsbPcmRenderer.Split(alreadyCalibrated, stereo, 1);
    Check(Close(stereo[0][0], .4) && Close(stereo[0][1], .1) && stereo[1].All(x => x == 0),
        "Streaming blocks bypass mixer calibration and retain already-routed physical silence");
}

{
    var format = new WaveFormat(48000, 16, 1, Encoding: WaveFormat.WaveFormatEncodings.PCM);
    Check(Close(UsbPcmRenderer.Normalization(format), 1d / 32768, 1e-12), "PCM16 normalization is floating point, not zero integer division");
    var sound = new Sound(format);
    sound.WaveData.set_SampleData(1, [-32768, -16384, 16384, 32767, -32768, -16384, 16384, 32767]);
    var mixer = Mixer(1, [1, 2]);
    mixer.OutputRouting[2] = 0;
    var renderer = new UsbPcmRenderer(2, 4, 48000, 0, false);
    renderer.Queue(sound, mixer);
    renderer.Read(false, out _, out _);
    var block = renderer.Read(false, out _, out _);
    Check(Close(block[0], -1) && Close(block[2], -.5) && Close(block[4], .5) && Close(block[6], 32767d / 32768),
        "Signed PCM16 endpoints and intermediate samples retain their levels and polarity");
    Check(new[] { block[1], block[3], block[5], block[7] }.All(x => x == 0), "A disabled software input produces exact zero");
}

{
    var renderer = new UsbPcmRenderer(2, 4, 48000, 0, false);
    var mixer = Mixer(1, [1, 2]);
    renderer.Queue(Sound(Enumerable.Repeat(.25f, 16).ToArray(), Enumerable.Repeat(.25f, 16).ToArray()), mixer);
    renderer.Read(false, out _, out _);
    renderer.Queue(Sound(Enumerable.Repeat(-.5f, 16).ToArray(), Enumerable.Repeat(-.5f, 16).ToArray()), mixer);
    float[] block = renderer.Read(false, out bool started, out bool finished);
    Check(started && finished && Close(block[0], .25) && Close(block[6], -.5),
        "A normal sound swap overlaps old/new cursors with correct linear-fade endpoints");
    renderer.FadeOut();
    block = renderer.Read(false, out started, out finished);
    Check(started && finished && Close(block[0], -.5) && Close(block[6], 0) && !renderer.HasWork,
        "FadeOut releases the current sound and ends with a complete swap notification");
    renderer.Queue(Sound([.1f, .2f], [.1f, .2f]), mixer);
    renderer.Reset();
    Check(!renderer.HasWork && renderer.Read(false, out started, out _).All(x => x == 0) && !started,
        "Streaming/close reset discards every queued ordinary sound");
}

{
    var mixer = Mixer(1, [1, 2]);
    var renderer = new UsbPcmRenderer(2, 4, 48000, 8d / 48000, false);
    renderer.Queue(Sound([.25f], [-.25f]), mixer);
    int starts = 0, finishes = 0, blocks = 0;
    while (renderer.HasWork && blocks++ < 10)
    {
        renderer.Read(false, out bool start, out bool finish);
        starts += start ? 1 : 0;
        finishes += finish ? 1 : 0;
    }
    Check(starts == 1 && finishes == 1 && !renderer.HasWork && blocks <= 2,
        "A sound shorter than its crossfade still emits exactly one start and finish event");
    var equalPower = new UsbPcmRenderer(2, 4, 48000, 0, true);
    var constant = Sound(Enumerable.Repeat(.4f, 16).ToArray(), Enumerable.Repeat(.4f, 16).ToArray());
    equalPower.Queue(constant, mixer);
    equalPower.Read(false, out _, out _);
    equalPower.Queue(constant, mixer);
    Check(equalPower.Read(false, out _, out _)[2] > .55f, "Equal-power fades use square-root gains, distinct from linear fades");
    Check(new UsbPcmRenderer(2, 64, 48000, .001, false).OverlapFrames == 64,
        "Overlap rounds up to whole software blocks with a nonzero duration");
    var changed = new UsbPcmRenderer(2, 4, 48000, 8d / 48000, false);
    changed.Queue(constant, mixer);
    changed.Read(false, out _, out _);
    changed.SetEqualPower(true);
    Check(Close(changed.Read(false, out _, out _)[0], .4 * 4 / 7),
        "Changing the fade preference does not interrupt or reshape an active fade");
    changed.Queue(constant, mixer);
    Check(changed.Read(false, out _, out _)[6] > .55f,
        "The next sound swap adopts the changed equal-power preference");
}

{
    float[] clip = [-2, 0, 1.5f];
    Check(UsbPcmRenderer.Validate(clip, true) == 2 && clip.SequenceEqual([-1, 0, 1]),
        "Ordinary PCM clipping clamps and counts both polarities");
    Reject<InvalidOperationException>(() => UsbPcmRenderer.Validate([1.01f], false), "Streaming/out-of-range PCM fails instead of silently clipping");
    Reject<InvalidOperationException>(() => UsbPcmRenderer.Validate([float.NaN], true), "NaN fails even when normal clipping is enabled");
    Reject<InvalidOperationException>(() => UsbPcmRenderer.Validate([float.PositiveInfinity], true), "Infinity is never converted to an integer sample");
    Reject<NotSupportedException>(() => UsbPcmRenderer.Normalization(new WaveFormat(48000, 32, 1, Encoding: WaveFormat.WaveFormatEncodings.PCM)),
        "Unsupported integer PCM formats fail explicitly");
    Reject<ArgumentException>(() => UsbPcmRenderer.Split([0f, 0f], [new float[4]], 1), "Reject a mis-sized stereo transport block");
    var invalid = Mixer(1, [1, 2]);
    invalid.OutputRouting[3] = 1;
    Reject<ArgumentException>(() => new UsbPcmRenderer(2, 4, 48000, 0, false).Queue(Sound([.1f], [.2f]), invalid),
        "A nonexistent physical channel cannot alias into a different DAC");
}

{
    const ulong t = 10_000_000_000;
    var monitor = new UsbClockMonitor(2, 48000);
    Check(monitor.Observe([0, 0], [t, t]) == 0, "Clock monitor waits through initial silent USB packets");
    Check(monitor.Observe([960, 960], [t, t]) == 0, "Clock baseline starts only after all DACs completed PCM");
    Check(Close(monitor.Observe([48960, 49920], [t + 1_000_000_000, t + 1_020_000_000]), 0),
        "Sequential statistics sampling delay is not mistaken for oscillator drift");
    Check(Close(monitor.Observe([96960, 99360], [t + 2_000_000_000, t + 2_000_000_000]), .05),
        "Detect a real 50 ms source-frame divergence");
    Reject<IOException>(() => monitor.Observe([144960, 149808], [t + 3_000_000_000, t + 3_000_000_000]),
        "More than 100 ms independent-clock drift stops the whole clinical group");
    monitor.Reset();
    Check(monitor.Observe([960, 960], [t + 5_000_000_000, t + 5_000_000_000]) == 0,
        "A genuine drained idle boundary establishes a fresh frame/clock baseline");
    Reject<IOException>(() => monitor.Observe([1, 960], [t + 6_000_000_000, t + 6_000_000_000]),
        "Unexpected source-counter reset during playback fails closed");
    Check(new UsbClockMonitor(1, 48000).Observe([1000], [t]) == 0, "One DAC requires no cross-device clock comparison");
    var four = new UsbClockMonitor(4, 48000);
    four.Observe([960, 960, 960, 960], [t, t, t, t]);
    Check(Close(four.Observe([48960, 49440, 48480, 48960],
        [t + 1_000_000_000, t + 1_000_000_000, t + 1_000_000_000, t + 1_000_000_000]), .02),
        "Clock monitoring spans the fastest and slowest of four DACs");
}

Console.WriteLine($"{passed} direct USB managed checks passed.");
