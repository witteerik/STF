// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM;

// One worker, mono PCM16 in, identical samples on the selected output indices.
// Read and Write use counts of shorts. Capacity and delay are measured in frames.
internal sealed class TalkForwardPcm
{
    // The direct Android buffers report bytes. Keep byte counts outside the
    // PCM queue and reject any result that is not a complete channel frame.
    internal static int SampleCount(int bytes, int requestedSamples, int channels)
    {
        if (bytes < 0 || bytes > requestedSamples * sizeof(short) || bytes % (channels * sizeof(short)) != 0)
            throw new InvalidOperationException($"Invalid PCM16 transfer ({bytes} bytes, {channels} channel(s)).");
        return bytes / sizeof(short);
    }

    internal static int ChannelMask(IEnumerable<int> hardwareChannels)
    {
        int mask = 0;
        foreach (int channel in hardwareChannels)
        {
            if (channel is < 1 or > 32 || (mask & (1 << (channel - 1))) != 0)
                throw new ArgumentException("Invalid talk-forward output channel.");
            mask |= 1 << (channel - 1);
        }
        return mask != 0 ? mask : throw new ArgumentException("No talk-forward output channels.");
    }

    internal static int BlockFrames(int rate, int preferredFrames) =>
        preferredFrames >= rate / 400 && preferredFrames <= rate / 200 ? preferredFrames : rate / 200;

    internal static int SampleRate(int nativeRate, int[]? sinkRates)
    {
        // An empty rate list means arbitrary rates. Prefer the device rate over
        // the sample rate of whichever test recording was last played.
        bool Supports(int rate) => sinkRates is not { Length: > 0 } || sinkRates.Contains(rate);
        if (nativeRate is 44100 or 48000 && Supports(nativeRate)) return nativeRate;
        return Supports(48000) || !Supports(44100) ? 48000 : 44100;
    }

    private readonly int channels;
    private readonly short[] queue;
    private int head, count;
    private float gain, target, step;
    private int ramp;
    private float lastDb = float.NaN;

    internal short[] Input { get; }
    internal int QueuedFrames => count / channels;
    internal long DroppedFrames { get; private set; }

    internal TalkForwardPcm(int blockFrames, int channels, int rate)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(channels);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(blockFrames);
        this.channels = channels;
        Input = new short[blockFrames];
        // No prefill here. This only absorbs bursty USB I/O or clock drift.
        queue = new short[checked(Math.Max(rate / 25, blockFrames * 2) * channels)];
    }

    internal void Capture(int frames, float db)
    {
        if (frames < 0 || frames > Input.Length)
            throw new InvalidOperationException($"Microphone read failed ({frames}).");
        if (frames == 0) return;
        if (!float.IsFinite(db)) throw new ArgumentOutOfRangeException(nameof(db));

        // A stalled sink must never replay a long backlog. Drop whole frames.
        if (count + frames * channels > queue.Length)
        {
            int discard = (QueuedFrames - Input.Length) * channels;
            head = (head + discard) % queue.Length;
            count -= discard;
            DroppedFrames += discard / channels;
        }

        if (lastDb != db)
        {
            lastDb = db;
            target = MathF.Pow(10f, Math.Clamp(db, -20f, 20f) / 20f);
            ramp = Input.Length;
            step = (target - gain) / ramp;
        }

        int tail = (head + count) % queue.Length;
        for (int i = 0; i < frames; i++)
        {
            if (ramp > 0) gain = --ramp == 0 ? target : gain + step;
            short sample = (short)Math.Clamp(MathF.Round(Input[i] * gain), short.MinValue, short.MaxValue);
            for (int c = 0; c < channels; c++) queue[tail++] = sample;
            if (tail == queue.Length) tail = 0;
        }
        count += frames * channels;
    }

    // A nonblocking write may consume only a prefix, or no frames at all.
    internal int Write(Func<short[], int, int, int> write)
    {
        if (count == 0) return 0;
        int n = Math.Min(Input.Length * channels, Math.Min(count, queue.Length - head));
        int written = write(queue, head, n);
        if (written < 0 || written > n || written % channels != 0)
            throw new InvalidOperationException($"Talk-forward output write failed ({written} of {n} samples).");
        count -= written;
        head = (head + written) % queue.Length;
        return written / channels;
    }
}
