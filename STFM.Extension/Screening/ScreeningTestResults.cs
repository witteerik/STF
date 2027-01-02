// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

namespace STFM.Extension.Screening;

public sealed record Ssq12Answer(int Number, string Question, int? Rating, bool DontKnow);

/// <summary>Numeric answers are averaged; "don't know" is excluded, never scored zero.</summary>
public sealed record Ssq12Result(DateTimeOffset CompletedAt, Ssq12Answer[] Answers,
    bool? UsesHearingAids, bool HearingAidLeft, bool HearingAidRight)
{
    public int NumericAnswerCount => Answers.Count(answer => answer.Rating.HasValue);
    public double? MeanScore => NumericAnswerCount == 0 ? null
        : Answers.Where(answer => answer.Rating.HasValue).Average(answer => (double)answer.Rating!.Value);
}

/// <summary>Preserves the existing QuickSiP engine's score, including its handling of timeouts.</summary>
public sealed record QuickSipResult(DateTimeOffset CompletedAt, int Correct, int TrialCount,
    int PlannedTrialCount, int TimedOutCount, double? ScoreFraction, string Transducers, string StartList);

public enum AudiometryPointStatus { NotMeasured, Reached, NoResponse, Uncertain }

/// <summary>
/// AtScreeningLevel is an upper bound on threshold (heard at the screening level),
/// not an exact threshold. NoResponse is a lower bound; uncertain values retain that status.
/// </summary>
public sealed record AudiometryPoint(string Ear, int FrequencyHz, int? LevelDbHl,
    AudiometryPointStatus Status, bool IsReliabilityRetest, bool AtScreeningLevel);

/// <summary>Points retain the separate reliability retest; the last point per ear/frequency is used for plotting.</summary>
public sealed record AudiometryResult(DateTimeOffset CompletedAt, AudiometryPoint[] Points,
    string Transducers, string Protocol, int ScreeningLevelDbHl, int MaximumLevelDbHl)
{
    /// <summary>Present only for a sweep test. ScreeningLevelDbHl is not used in that case.</summary>
    public BekesyScreeningDetails? Bekesy { get; init; }
}

/// <summary>Preserves the sweep, reversals, quality information and the calibration used to generate it.</summary>
public sealed record BekesyScreeningDetails(BekesyCalibrationSnapshot Calibration, BekesyEarTrace[] Ears)
{
    /// <summary>Configured acoustic output ceiling used by the source, if any.</summary>
    public double? MaximumLevelDbSpl { get; init; }
    /// <summary>Player-reported software buffer estimate; not a measured end-to-end hardware latency.</summary>
    public double? SoftwareBufferDurationSeconds { get; init; }
    public string TraceTimeReference => "Generated sample stream; not measured DAC playback time";
}

public sealed record BekesyCalibrationNode(double FrequencyHz, double ValueDb);
public sealed record BekesyCalibrationSnapshot(string Description,
    BekesyCalibrationNode[] RetSplPoints, BekesyCalibrationNode[] PureToneGainPoints);

public sealed record BekesyRunSettings(double StartFrequencyHz, double EndFrequencyHz,
    double StartLevelDbHl, double MinimumLevelDbHl, double MaximumLevelDbHl,
    double OctavesPerMinute, double LevelRateDbPerSecond, double FamiliarizationSeconds,
    bool Pulsed, int SampleRate, double TraceIntervalSeconds);

public sealed record BekesyTraceSample(double TimeSeconds, double FrequencyHz, double LevelDbHl,
    double UpperLimitDbHl, bool Heard, bool AtLowerLimit, bool AtUpperLimit);
public sealed record BekesyTraceReversal(double TimeSeconds, double FrequencyHz, double LevelDbHl,
    bool IsPeak, bool AtLimit);
public sealed record BekesyThresholdEstimate(double FrequencyHz, int? LevelDbHl, AudiometryPointStatus Status,
    int PeakCount, int ValleyCount, double? PeakSpanDb, double? ValleySpanDb);
public sealed record BekesyEarTrace(string Ear, BekesyRunSettings Settings,
    BekesyTraceSample[] Trace, BekesyTraceReversal[] Reversals, BekesyThresholdEstimate[] ThresholdEstimates,
    double MixerGainDb, int HardwareChannel);
