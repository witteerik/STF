// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM;

// Completed packets are quantized to native URB boundaries. This detects
// sustained independent-clock divergence, not acoustic onset or phase lock.
internal sealed class UsbClockMonitor
{
    internal const double LimitSeconds = 0.100;
    private readonly int rate;
    private readonly ulong[] firstFrames, firstNs;
    private bool initialized;
    internal double MaximumObservedSeconds { get; private set; }

    internal UsbClockMonitor(int devices, int rate)
    {
        if (devices < 1 || rate < 1) throw new ArgumentOutOfRangeException(nameof(devices));
        firstFrames = new ulong[devices];
        firstNs = new ulong[devices];
        this.rate = rate;
    }

    internal void Reset() { initialized = false; MaximumObservedSeconds = 0; }

    internal double Observe(ReadOnlySpan<ulong> completedFrames, ReadOnlySpan<ulong> sampledAtNs)
    {
        if (completedFrames.Length != firstFrames.Length || sampledAtNs.Length != firstNs.Length)
            throw new ArgumentException("Inconsistent USB clock group.");
        if (firstFrames.Length == 1) return 0;
        if (!initialized)
        {
            // Wait until every device has completed some PCM, rather than
            // assigning a clock baseline to initial USB silence.
            for (int i = 0; i < firstFrames.Length; i++)
                if (completedFrames[i] < (ulong)(rate / 50)) return 0;
            completedFrames.CopyTo(firstFrames);
            sampledAtNs.CopyTo(firstNs);
            initialized = true;
            return 0;
        }
        double low = double.PositiveInfinity, high = double.NegativeInfinity;
        for (int i = 0; i < firstFrames.Length; i++)
        {
            if (completedFrames[i] < firstFrames[i] || sampledAtNs[i] < firstNs[i])
                throw new IOException("USB clock statistics reset during playback.");
            // Subtract each observation's own monotonic timestamp; querying
            // sequential handles must not turn a delayed poll into false drift.
            double progress = (completedFrames[i] - firstFrames[i]) / (double)rate -
                (sampledAtNs[i] - firstNs[i]) / 1_000_000_000d;
            low = Math.Min(low, progress);
            high = Math.Max(high, progress);
        }
        double skew = high - low;
        MaximumObservedSeconds = Math.Max(MaximumObservedSeconds, skew);
        if (skew > LimitSeconds)
            throw new IOException($"Independent USB clocks diverged by {skew * 1000:F1} ms (limit {LimitSeconds * 1000:F0} ms). " +
                "The entire output group was stopped. Use a single shared-clock multichannel interface for synchronized long playback.");
        return skew;
    }
}
