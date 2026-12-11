// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM.Audio;

public static class BekesyThresholdEstimator
{
    public const double MaximumReversalDistanceOctaves = 0.5;
    /// <summary>
    /// ISO 8253-1:2010 7.5: average the means of the nearest three maxima and
    /// nearest three minima; round to 1 dB. More than 10 dB spread within either
    /// set is unreliable. Distance is measured on the logarithmic frequency axis.
    /// Saturation/no-response handling is an additional conservative implementation
    /// rule; a level limit is never counted as a patient reversal. An estimate is
    /// also flagged uncertain when any selected turning point is more than half
    /// an octave away. This locality check is an implementation quality rule,
    /// not an additional ISO requirement; the numeric ISO estimate is retained.
    /// </summary>
    public static BekesyThreshold Estimate(double frequencyHz, IReadOnlyList<BekesyTracePoint> trace,
        IReadOnlyList<BekesyReversal> reversals)
    {
        if (!double.IsFinite(frequencyHz) || frequencyHz <= 0) throw new ArgumentOutOfRangeException(nameof(frequencyHz));
        if (trace.Count == 0 || frequencyHz < trace[0].FrequencyHz || frequencyHz > trace[^1].FrequencyHz)
            return new(frequencyHz, null, BekesyThresholdStatus.NotMeasured, 0, 0, null, null);
        var peaks = reversals.Where(point => point.IsPeak).OrderBy(point => Math.Abs(Math.Log2(point.FrequencyHz / frequencyHz))).Take(3).ToArray();
        var valleys = reversals.Where(point => !point.IsPeak).OrderBy(point => Math.Abs(Math.Log2(point.FrequencyHz / frequencyHz))).Take(3).ToArray();
        double? peakSpan = peaks.Length > 0 ? peaks.Max(point => point.LevelDbHl) - peaks.Min(point => point.LevelDbHl) : null;
        double? valleySpan = valleys.Length > 0 ? valleys.Max(point => point.LevelDbHl) - valleys.Min(point => point.LevelDbHl) : null;
        // A sustained upper-limit segment within +/-1/12 octave is explicitly
        // reported, even if unrelated turning points exist elsewhere in the sweep.
        var local = trace.Where(point => Math.Abs(Math.Log2(point.FrequencyHz / frequencyHz)) <= 1.0 / 12).ToArray();
        if (local.Length > 1 && local.All(point => point.AtUpperLimit && !point.Heard))
        {
            int ceiling = (int)Math.Floor(local.Min(point => point.UpperLimitDbHl));
            return new(frequencyHz, ceiling, BekesyThresholdStatus.NoResponse, peaks.Length, valleys.Length, peakSpan, valleySpan);
        }
        if (peaks.Length != 3 || valleys.Length != 3)
            return new(frequencyHz, null, BekesyThresholdStatus.Uncertain, peaks.Length, valleys.Length, peakSpan, valleySpan);
        int threshold = (int)Math.Round((peaks.Average(point => point.LevelDbHl) + valleys.Average(point => point.LevelDbHl)) / 2,
            MidpointRounding.AwayFromZero);
        bool uncertain = peakSpan > 10 || valleySpan > 10 || peaks.Any(point => point.AtLimit) || valleys.Any(point => point.AtLimit) ||
            local.Any(point => point.AtUpperLimit || point.AtLowerLimit) ||
            peaks.Concat(valleys).Any(point => Math.Abs(Math.Log2(point.FrequencyHz / frequencyHz)) > MaximumReversalDistanceOctaves);
        return new(frequencyHz, threshold, uncertain ? BekesyThresholdStatus.Uncertain : BekesyThresholdStatus.Reached,
            peaks.Length, valleys.Length, peakSpan, valleySpan);
    }
}
