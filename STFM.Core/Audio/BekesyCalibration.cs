// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM.Audio;

/// <summary>
/// Immutable transducer-specific RETSPL and measured pure-tone correction curves.
/// Values in dB are linearly interpolated in log2(f). Extrapolation is forbidden.
/// No generic headphone RETSPL curve is substituted when calibration is absent.
/// </summary>
public sealed class BekesyCalibration
{
    private readonly BekesyCalibrationPoint[] retspl;
    private readonly BekesyCalibrationPoint[] pureToneGain;
    private readonly double[] combinedLogFrequencies;
    private readonly double[] combinedValues;
    public string Description { get; }
    public IReadOnlyList<BekesyCalibrationPoint> RetSplPoints { get; }
    public IReadOnlyList<BekesyCalibrationPoint> PureToneGainPoints { get; }
    public double MinimumFrequencyHz { get; }
    public double MaximumFrequencyHz { get; }

    public BekesyCalibration(string description, IEnumerable<BekesyCalibrationPoint> retSplPoints,
        IEnumerable<BekesyCalibrationPoint> pureToneGainPoints)
    {
        if (string.IsNullOrWhiteSpace(description)) throw new ArgumentException("Identify the transducer and RETSPL reference.", nameof(description));
        Description = description;
        retspl = ValidateCurve(retSplPoints, "RETSPL");
        pureToneGain = ValidateCurve(pureToneGainPoints, "Pure-tone calibration");
        RetSplPoints = Array.AsReadOnly(retspl);
        PureToneGainPoints = Array.AsReadOnly(pureToneGain);
        MinimumFrequencyHz = Math.Max(retspl[0].FrequencyHz, pureToneGain[0].FrequencyHz);
        MaximumFrequencyHz = Math.Min(retspl[^1].FrequencyHz, pureToneGain[^1].FrequencyHz);
        if (MinimumFrequencyHz >= MaximumFrequencyHz) throw new ArgumentException("The calibration curves have no shared sweep interval.");
        var knots = retspl.Concat(pureToneGain).Select(point => point.FrequencyHz)
            .Where(f => f >= MinimumFrequencyHz && f <= MaximumFrequencyHz)
            .Append(MinimumFrequencyHz).Append(MaximumFrequencyHz).Distinct().Order().ToArray();
        combinedLogFrequencies = knots.Select(Math.Log2).ToArray();
        combinedValues = knots.Select(f => Interpolate(retspl, f) + Interpolate(pureToneGain, f)).ToArray();
        if (combinedValues.Any(value => !double.IsFinite(value)))
            throw new ArgumentException("The combined calibration must be finite throughout the sweep range.");
    }

    private static BekesyCalibrationPoint[] ValidateCurve(IEnumerable<BekesyCalibrationPoint> points, string name)
    {
        ArgumentNullException.ThrowIfNull(points);
        var result = points.OrderBy(point => point.FrequencyHz).ToArray();
        if (result.Length < 2 || result.Any(point => !double.IsFinite(point.FrequencyHz) || point.FrequencyHz <= 0 ||
            !double.IsFinite(point.ValueDb)) || result.Select(point => point.FrequencyHz).Distinct().Count() != result.Length)
            throw new ArgumentException($"{name} requires at least two unique positive frequencies and finite values.");
        return result;
    }

    public double RetSplAt(double frequencyHz) => Interpolate(retspl, frequencyHz);
    public double PureToneGainAt(double frequencyHz) => Interpolate(pureToneGain, frequencyHz);
    public double CombinedGainAt(double frequencyHz)
    {
        EnsureInRange(frequencyHz);
        return CombinedGainAtLogFrequency(Math.Log2(frequencyHz));
    }

    internal double CombinedGainAtLogFrequency(double logFrequency)
    {
        // The engine advances monotonically over this prevalidated interval.
        int index = Array.BinarySearch(combinedLogFrequencies, logFrequency);
        if (index >= 0) return combinedValues[index];
        index = ~index;
        if (index == 0) return combinedValues[0]; // floating-point endpoint rounding only
        if (index == combinedValues.Length) return combinedValues[^1];
        double fraction = (logFrequency - combinedLogFrequencies[index - 1]) /
            (combinedLogFrequencies[index] - combinedLogFrequencies[index - 1]);
        return combinedValues[index - 1] + fraction * (combinedValues[index] - combinedValues[index - 1]);
    }

    internal IEnumerable<double> CombinedKnotGains => combinedValues;

    public void EnsureInRange(double frequencyHz)
    {
        if (!double.IsFinite(frequencyHz) || frequencyHz < MinimumFrequencyHz || frequencyHz > MaximumFrequencyHz)
            throw new ArgumentOutOfRangeException(nameof(frequencyHz), "Frequency lies outside the shared calibrated range.");
    }

    private static double Interpolate(BekesyCalibrationPoint[] curve, double frequencyHz)
    {
        if (!double.IsFinite(frequencyHz) || frequencyHz < curve[0].FrequencyHz || frequencyHz > curve[^1].FrequencyHz)
            throw new ArgumentOutOfRangeException(nameof(frequencyHz), "Calibration extrapolation is not allowed.");
        for (int i = 0; i < curve.Length; i++)
        {
            if (frequencyHz == curve[i].FrequencyHz) return curve[i].ValueDb;
            if (frequencyHz < curve[i].FrequencyHz)
            {
                double fraction = Math.Log2(frequencyHz / curve[i - 1].FrequencyHz) /
                    Math.Log2(curve[i].FrequencyHz / curve[i - 1].FrequencyHz);
                return curve[i - 1].ValueDb + fraction * (curve[i].ValueDb - curve[i - 1].ValueDb);
            }
        }
        throw new ArgumentOutOfRangeException(nameof(frequencyHz));
    }
}
