// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFN.Core.Audio.SoundPlayers;
using System.Threading;

namespace STFM.Audio;

/// <summary>
/// Sample-clock-driven Békésy oscillator. Oscillator phase, pulse phase and level
/// are continuous across every buffer boundary. Read never allocates or blocks.
/// </summary>
public sealed class BekesySampleSource : IAudioSampleSource
{
    public const double PulseRampSeconds = 0.04;
    public const double PulsePlateauSeconds = 0.185;
    public const double PulsePeriodSeconds = 0.45;
    public const double PeakHeadroom = 0.95;
    private const double SplToFsOffsetDb = 100; // DSP.Standard_dBFS_dBSPL_Difference
    private static readonly double MaximumRmsDbFs = 20 * Math.Log10(PeakHeadroom / Math.Sqrt(2));
    private static readonly double[] StandardFrequencies = [125, 250, 500, 1000, 2000, 3000, 4000, 6000, 8000];

    private readonly BekesyOptions options;
    private readonly BekesyCalibration calibration;
    private readonly string ear;
    private readonly int hardwareChannel;
    private readonly double mixerGainDb;
    private readonly double? maximumLevelDbSpl;
    private readonly long familiarizationFrames;
    private readonly long sweepFrames;
    private readonly long traceIntervalFrames;
    private readonly long rampFrames;
    private readonly double startLogFrequency;
    private readonly double logFrequencyStep;
    private readonly double levelStep;
    private readonly BekesyTracePoint[] trace;
    private readonly BekesyReversal[] reversals = new BekesyReversal[8192];
    private int traceCount;
    private int reversalCount;
    private int requestedResponse;
    private int beginSweep;
    private int stopRequested;
    private long stoppingFrames = -1;
    private bool previousResponse;
    private int familiarizationReversals;
    private BekesyPhase phase = BekesyPhase.Familiarization;
    private long stageFrame;
    private double oscillatorPhase;
    private double levelDbHl;
    private double frequencyHz;
    private double upperLimitDbHl;
    private int snapshotVersion;
    private BekesySnapshot snapshot;

    public int SampleRate => options.SampleRate;
    public int OutputChannels { get; }
    public bool IsCompleted => Snapshot.Phase == BekesyPhase.Completed;

    /// <param name="hardwareChannel">One-based physical output channel; other channels remain silent.</param>
    /// <param name="mixerGainDb">The selected hardware channel's mixer calibration, applied exactly once here.</param>
    /// <param name="maximumLevelDbSpl">Optional transducer acoustic output ceiling (before electrical calibration gains).</param>
    public BekesySampleSource(BekesyOptions options, BekesyCalibration calibration, string ear,
        int outputChannels, int hardwareChannel, double mixerGainDb, double? maximumLevelDbSpl = null)
    {
        ArgumentNullException.ThrowIfNull(options);
        ArgumentNullException.ThrowIfNull(calibration);
        options.Validate();
        calibration.EnsureInRange(options.StartFrequencyHz);
        calibration.EnsureInRange(options.EndFrequencyHz);
        if (ear is not ("Left" or "Right")) throw new ArgumentException("Ear must be Left or Right.", nameof(ear));
        if (outputChannels < 1 || outputChannels > 128 || hardwareChannel < 1 || hardwareChannel > outputChannels)
            throw new ArgumentOutOfRangeException(nameof(hardwareChannel));
        if (!double.IsFinite(mixerGainDb) || maximumLevelDbSpl.HasValue && !double.IsFinite(maximumLevelDbSpl.Value))
            throw new ArgumentException("Invalid hardware calibration or acoustic ceiling.");
        this.options = options;
        this.calibration = calibration;
        this.ear = ear;
        OutputChannels = outputChannels;
        this.hardwareChannel = hardwareChannel;
        this.mixerGainDb = mixerGainDb;
        this.maximumLevelDbSpl = maximumLevelDbSpl;
        familiarizationFrames = (long)Math.Round(options.FamiliarizationSeconds * SampleRate);
        sweepFrames = (long)Math.Ceiling(options.SweepDurationSeconds * SampleRate);
        traceIntervalFrames = Math.Max(1, (long)Math.Round(options.TraceIntervalSeconds * SampleRate));
        rampFrames = Math.Max(1, (long)Math.Round(PulseRampSeconds * SampleRate));
        trace = new BekesyTracePoint[checked((int)(sweepFrames / traceIntervalFrames + 3))];
        startLogFrequency = Math.Log2(options.StartFrequencyHz);
        logFrequencyStep = options.OctavesPerMinute / (60 * SampleRate);
        levelStep = options.LevelRateDbPerSecond / SampleRate;

        // The sum of both calibration curves is piecewise linear in log frequency;
        // all extrema are at these knots. Verify the entire selected interval.
        var knots = calibration.RetSplPoints.Concat(calibration.PureToneGainPoints).Select(point => point.FrequencyHz)
            .Where(f => f >= options.StartFrequencyHz && f <= options.EndFrequencyHz)
            .Append(options.StartFrequencyHz).Append(options.EndFrequencyHz).Distinct();
        foreach (double f in knots)
            if (UpperLimitAt(f, calibration.CombinedGainAt(f)) < options.MinimumLevelDbHl)
                throw new ArgumentException($"The calibrated output cannot present even the minimum level at {f:G6} Hz.");
        frequencyHz = options.StartFrequencyHz;
        upperLimitDbHl = UpperLimitAt(frequencyHz, calibration.CombinedGainAt(frequencyHz));
        levelDbHl = Math.Clamp(options.StartLevelDbHl, options.MinimumLevelDbHl, upperLimitDbHl);
        PublishSnapshot();
    }

    public void SetResponse(bool heard) => Volatile.Write(ref requestedResponse, heard ? 1 : 0);

    /// <summary>Called after the operator has checked the familiarization tracing/response behavior.</summary>
    public void BeginSweep()
    {
        if (Snapshot.Phase != BekesyPhase.AwaitingSweep)
            throw new InvalidOperationException("Complete familiarization before starting the sweep.");
        Volatile.Write(ref beginSweep, 1);
    }

    /// <summary>Request a 40 ms release ramp; keep pulling samples until Stopped, then detach the source.</summary>
    public void RequestStop() => Volatile.Write(ref stopRequested, 1);

    public BekesySnapshot Snapshot
    {
        get
        {
            // Sequence lock: the audio writer never waits for the UI reader.
            while (true)
            {
                int before = Volatile.Read(ref snapshotVersion);
                if ((before & 1) != 0) continue;
                var result = snapshot;
                Thread.MemoryBarrier();
                if (before == Volatile.Read(ref snapshotVersion)) return result;
            }
        }
    }

    public void Read(float[] buffer, int frameCount)
    {
        if (buffer is null || frameCount < 0 || (long)frameCount * OutputChannels > buffer.Length)
            throw new ArgumentException("Invalid audio output buffer.");
        Array.Clear(buffer, 0, frameCount * OutputChannels);
        for (int frame = 0; frame < frameCount; frame++)
        {
            if (phase is BekesyPhase.Completed or BekesyPhase.Stopped) break;
            if (Volatile.Read(ref stopRequested) != 0 && stoppingFrames < 0)
            {
                stoppingFrames = rampFrames;
                if (phase == BekesyPhase.AwaitingSweep) { phase = BekesyPhase.Stopped; break; }
            }
            if (phase == BekesyPhase.AwaitingSweep)
            {
                if (Volatile.Read(ref beginSweep) == 0) continue;
                phase = BekesyPhase.Sweep;
                stageFrame = 0;
                previousResponse = Volatile.Read(ref requestedResponse) != 0;
            }

            bool heard = Volatile.Read(ref requestedResponse) != 0;
            double logFrequency = startLogFrequency + (phase == BekesyPhase.Sweep ? stageFrame * logFrequencyStep : 0);
            // Pow(2, Log2(f)) may be a fraction below f (e.g. 200 Hz).
            // Preserve exact range endpoints before querying the strict curves.
            frequencyHz = phase == BekesyPhase.Familiarization || stageFrame == 0 ? options.StartFrequencyHz :
                Math.Clamp(Math.Pow(2, logFrequency), options.StartFrequencyHz, options.EndFrequencyHz);
            double correctionDb = calibration.CombinedGainAtLogFrequency(logFrequency);
            upperLimitDbHl = UpperLimitAt(frequencyHz, correctionDb);
            levelDbHl = Math.Clamp(levelDbHl, options.MinimumLevelDbHl, upperLimitDbHl);

            if (heard != previousResponse)
            {
                if (phase == BekesyPhase.Sweep)
                {
                    if (reversalCount == reversals.Length) throw new InvalidOperationException("Too many Békésy response reversals.");
                    reversals[reversalCount] = new BekesyReversal((double)stageFrame / SampleRate, frequencyHz,
                        levelDbHl, heard, AtLowerLimit() || AtUpperLimit());
                    Volatile.Write(ref reversalCount, reversalCount + 1);
                }
                else familiarizationReversals++;
                previousResponse = heard;
            }
            if (phase == BekesyPhase.Sweep && stageFrame % traceIntervalFrames == 0) AppendTrace(heard);

            double rmsDbFs = levelDbHl + correctionDb + mixerGainDb - SplToFsOffsetDb;
            double amplitude = Math.Sqrt(2) * Math.Pow(10, rmsDbFs / 20);
            double time = (double)stageFrame / SampleRate;
            double envelope = options.Pulsed ? PulseEnvelope(time) : 1;
            long totalFrames = phase == BekesyPhase.Familiarization ? familiarizationFrames : sweepFrames;
            envelope *= RaisedCosine(Math.Min(1, (double)stageFrame / rampFrames));
            envelope *= RaisedCosine(Math.Min(1, (double)(totalFrames - 1 - stageFrame) / rampFrames));
            if (stoppingFrames >= 0) envelope *= RaisedCosine((double)(stoppingFrames - 1) / rampFrames);
            double sample = amplitude * Math.Sin(oscillatorPhase) * envelope;
            if (!double.IsFinite(sample) || Math.Abs(sample) > PeakHeadroom + 1e-6)
                throw new InvalidOperationException("The calibrated Békésy output exceeded its digital headroom.");
            buffer[frame * OutputChannels + hardwareChannel - 1] = (float)sample;
            oscillatorPhase += 2 * Math.PI * frequencyHz / SampleRate;
            if (oscillatorPhase >= 2 * Math.PI) oscillatorPhase -= 2 * Math.PI;
            levelDbHl = Math.Clamp(levelDbHl + (heard ? -levelStep : levelStep), options.MinimumLevelDbHl, upperLimitDbHl);
            stageFrame++;

            if (stoppingFrames >= 0 && --stoppingFrames <= 0) { phase = BekesyPhase.Stopped; break; }
            if (stageFrame >= totalFrames)
            {
                if (phase == BekesyPhase.Familiarization) phase = BekesyPhase.AwaitingSweep;
                else
                {
                    frequencyHz = options.EndFrequencyHz;
                    upperLimitDbHl = UpperLimitAt(frequencyHz, calibration.CombinedGainAt(frequencyHz));
                    levelDbHl = Math.Clamp(levelDbHl, options.MinimumLevelDbHl, upperLimitDbHl);
                    AppendTrace(heard);
                    phase = BekesyPhase.Completed;
                }
            }
        }
        PublishSnapshot();
    }

    private bool AtLowerLimit() => levelDbHl <= options.MinimumLevelDbHl + 1e-6;
    private bool AtUpperLimit() => levelDbHl >= upperLimitDbHl - 1e-6;

    private double UpperLimitAt(double frequency, double correctionDb)
    {
        double result = Math.Min(options.MaximumLevelDbHl, SplToFsOffsetDb + MaximumRmsDbFs - correctionDb - mixerGainDb);
        if (maximumLevelDbSpl.HasValue) result = Math.Min(result, maximumLevelDbSpl.Value - calibration.RetSplAt(frequency));
        return result;
    }

    private void AppendTrace(bool heard)
    {
        if (traceCount >= trace.Length) throw new InvalidOperationException("Békésy trace capacity exceeded.");
        trace[traceCount] = new BekesyTracePoint((double)stageFrame / SampleRate, frequencyHz, levelDbHl,
            upperLimitDbHl, heard, AtLowerLimit(), AtUpperLimit());
        Volatile.Write(ref traceCount, traceCount + 1);
    }

    private void PublishSnapshot()
    {
        Interlocked.Increment(ref snapshotVersion);
        snapshot = new BekesySnapshot(phase, frequencyHz, levelDbHl, upperLimitDbHl,
            (double)stageFrame / SampleRate, previousResponse, familiarizationReversals);
        Interlocked.Increment(ref snapshotVersion);
    }

    private static double RaisedCosine(double fraction) => 0.5 - 0.5 * Math.Cos(Math.PI * Math.Clamp(fraction, 0, 1));

    /// <summary>
    /// 40 ms rise, 185 ms plateau, 40 ms fall, 185 ms zero. Midpoint on/off
    /// durations are both 225 ms. Oscillator phase continues during the zero part.
    /// Levels refer to the unmodulated sine's RMS, never the whole pulse's RMS.
    /// </summary>
    public static double PulseEnvelope(double timeSeconds)
    {
        double cycle = timeSeconds % PulsePeriodSeconds;
        if (cycle < 0) cycle += PulsePeriodSeconds;
        if (cycle < PulseRampSeconds) return RaisedCosine(cycle / PulseRampSeconds);
        if (cycle < PulseRampSeconds + PulsePlateauSeconds) return 1;
        if (cycle < 2 * PulseRampSeconds + PulsePlateauSeconds)
            return RaisedCosine((2 * PulseRampSeconds + PulsePlateauSeconds - cycle) / PulseRampSeconds);
        return 0;
    }

    /// <summary>Safe while audio is running: published entries are never subsequently changed.</summary>
    public BekesyTracePoint[] GetTraceSnapshot() => trace.AsSpan(0, Volatile.Read(ref traceCount)).ToArray();
    public BekesyReversal[] GetReversalSnapshot() => reversals.AsSpan(0, Volatile.Read(ref reversalCount)).ToArray();

    public BekesyEarResult GetResult()
    {
        if (!IsCompleted) throw new InvalidOperationException("Only a completed sweep can produce a result.");
        var tracing = GetTraceSnapshot();
        var turningPoints = GetReversalSnapshot();
        var frequencies = StandardFrequencies.Where(f => f >= options.StartFrequencyHz && f <= options.EndFrequencyHz).ToArray();
        return new BekesyEarResult(ear, options, tracing, turningPoints,
            frequencies.Select(f => BekesyThresholdEstimator.Estimate(f, tracing, turningPoints)).ToArray(),
            mixerGainDb, hardwareChannel);
    }
}
