// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM.Audio;

/// <summary>ISO 8253-1:2010 clause 7 sweep parameters. A run measures one ear.</summary>
public sealed record BekesyOptions
{
    public double StartFrequencyHz { get; init; } = 500; //125;
    public double EndFrequencyHz { get; init; } = 8000;
    public double StartLevelDbHl { get; init; } = 30;
    public double MinimumLevelDbHl { get; init; } = -10;
    public double MaximumLevelDbHl { get; init; } = 80;
    public double OctavesPerMinute { get; init; } = 2; //1;
    public double LevelRateDbPerSecond { get; init; } = 2.5;
    public double FamiliarizationSeconds { get; init; } = 25;
    public bool Pulsed { get; init; } = true;
    public int SampleRate { get; init; } = 48000;
    public double TraceIntervalSeconds { get; init; } = 0.02;
    public double SweepDurationSeconds => 60 * Math.Log2(EndFrequencyHz / StartFrequencyHz) / OctavesPerMinute;

    public void Validate()
    {
        double[] finite = [StartFrequencyHz, EndFrequencyHz, StartLevelDbHl, MinimumLevelDbHl,
            MaximumLevelDbHl, OctavesPerMinute, LevelRateDbPerSecond, FamiliarizationSeconds, TraceIntervalSeconds];
        if (finite.Any(value => !double.IsFinite(value))) throw new ArgumentException("Békésy settings must be finite.");
        if (SampleRate < 8000 || SampleRate > 192000 || StartFrequencyHz <= 0 || EndFrequencyHz <= StartFrequencyHz ||
            EndFrequencyHz >= SampleRate / 2.0) throw new ArgumentException("Invalid Békésy frequency range or sample rate.");
        if (MinimumLevelDbHl >= MaximumLevelDbHl || StartLevelDbHl < MinimumLevelDbHl || StartLevelDbHl > MaximumLevelDbHl)
            throw new ArgumentException("Invalid Békésy presentation levels.");

        // Accepts LevelRateDbPerSecond values of 1.25, 2,5 or 5 dB/s
        if (LevelRateDbPerSecond != 1.25 && LevelRateDbPerSecond != 2.5 && LevelRateDbPerSecond != 5.0 || FamiliarizationSeconds < 20 || FamiliarizationSeconds > 30)
            throw new ArgumentException("The sweep protocol requires 1.25, 2.5 or 5 dB/s and 20–30 seconds of familiarization.");

        // Or keep the standard protocol explicit, rather than silently accepting a nonstandard sweep.
        //if (OctavesPerMinute != 1 || LevelRateDbPerSecond != 2.5 || FamiliarizationSeconds < 20 || FamiliarizationSeconds > 30)
        //    throw new ArgumentException("The sweep protocol requires 1 octave/min, 2.5 dB/s and 20–30 seconds of familiarization.");

        if (TraceIntervalSeconds < 0.005 || TraceIntervalSeconds > 0.1 || SweepDurationSeconds > 1200)
            throw new ArgumentException("Invalid tracing interval or excessively long sweep.");
    }
}

public readonly record struct BekesyCalibrationPoint(double FrequencyHz, double ValueDb);
public enum BekesyPhase { Familiarization, AwaitingSweep, Sweep, Completed, Stopped }
public enum BekesyThresholdStatus { Reached, Uncertain, NoResponse, NotMeasured }

public readonly record struct BekesySnapshot(BekesyPhase Phase, double FrequencyHz, double LevelDbHl,
    double UpperLimitDbHl, double ElapsedSeconds, bool Heard, int FamiliarizationReversals);

/// <summary>Time is seconds from the start of the sweep in the generated sample stream, not DAC time.</summary>
public readonly record struct BekesyTracePoint(double TimeSeconds, double FrequencyHz, double LevelDbHl,
    double UpperLimitDbHl, bool Heard, bool AtLowerLimit, bool AtUpperLimit);

public readonly record struct BekesyReversal(double TimeSeconds, double FrequencyHz, double LevelDbHl,
    bool IsPeak, bool AtLimit);

public sealed record BekesyThreshold(double FrequencyHz, int? LevelDbHl, BekesyThresholdStatus Status,
    int PeakCount, int ValleyCount, double? PeakSpanDb, double? ValleySpanDb);

public sealed record BekesyEarResult(string Ear, BekesyOptions Options, BekesyTracePoint[] Trace,
    BekesyReversal[] Reversals, BekesyThreshold[] Thresholds, double MixerGainDb, int HardwareChannel);
