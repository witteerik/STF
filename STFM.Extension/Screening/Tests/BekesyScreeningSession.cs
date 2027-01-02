// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFM.Audio;
using STFM.Views;
using STFN.Core;

namespace STFM.Extension.Screening.Tests;

/// <summary>Hosts one complete bilateral Békésy run using the screening workflow's audio lease.</summary>
public sealed class BekesyScreeningSession(AudioSystemSpecification transducer, BekesyOptions? options = null)
    : IScreeningTestSession
{
    private readonly ContentView host = new();
    private readonly BekesyOptions requestedOptions = options ?? new();
    private BekesyAudiometerView? audiometer;
    private ScreeningAudioLease? lease;
    private CancellationTokenRegistration cancellationRegistration;
    private bool started, running, disposed;

    public View View => host;
    public event EventHandler<ScreeningTestCompletedEventArgs>? Completed;
    public event EventHandler<ScreeningTestFailedEventArgs>? Failed;

    public Task StartAsync(CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        if (started) throw new InvalidOperationException("Create a new Békésy session to restart.");
        cancellationToken.ThrowIfCancellationRequested();
        started = true;
        try
        {
            lease = ScreeningAudioLease.Acquire(transducer);
            ScreeningAudioPreparation.ValidateTransducers(transducer, requireDiscretePtaCalibration: false);
            audiometer = new BekesyAudiometerView(transducer, requestedOptions) { StopWhenUnloaded = true };
            Globals.StfBase.SoundPlayer.FatalPlayerError += FatalPlayerError;
            audiometer.Finished += Finished;
            audiometer.Failed += AudiometerFailed;
            host.Content = audiometer;
            running = true;
            cancellationRegistration = cancellationToken.Register(() =>
                MainThread.BeginInvokeOnMainThread(() => { _ = StopAsync(); }));
            audiometer.StartTest();
        }
        catch
        {
            StopCore();
            throw;
        }
        return Task.CompletedTask;
    }

    private void Finished(object? sender, EventArgs args)
    {
        if (!running || audiometer is null) return;
        AudiometryResult result;
        try { result = CreateResult(audiometer); }
        catch (Exception exception) { Fail(exception); return; }
        try { StopCore(); }
        catch (Exception exception)
        {
            Failed?.Invoke(this, new ScreeningTestFailedEventArgs(exception.Message, exception));
            return;
        }
        Completed?.Invoke(this, new ScreeningTestCompletedEventArgs(result));
    }

    private AudiometryResult CreateResult(BekesyAudiometerView view)
    {
        var ears = view.Results.ToArray();
        if (ears.Length != 2 || ears.Count(ear => ear.Ear == "Left") != 1 ||
            ears.Count(ear => ear.Ear == "Right") != 1 || ears.Any(ear => ear.Trace.Length == 0))
            throw new InvalidOperationException("Båda öronens frekvenssvep måste vara klara innan resultatet kan sparas.");
        var calibration = view.Calibration;
        var details = new BekesyScreeningDetails(
            new BekesyCalibrationSnapshot(calibration.Description,
                calibration.RetSplPoints.Select(point => new BekesyCalibrationNode(point.FrequencyHz, point.ValueDb)).ToArray(),
                calibration.PureToneGainPoints.Select(point => new BekesyCalibrationNode(point.FrequencyHz, point.ValueDb)).ToArray()),
            ears.Select(ear => new BekesyEarTrace(ear.Ear,
                new BekesyRunSettings(ear.Options.StartFrequencyHz, ear.Options.EndFrequencyHz,
                    ear.Options.StartLevelDbHl, ear.Options.MinimumLevelDbHl, ear.Options.MaximumLevelDbHl,
                    ear.Options.OctavesPerMinute, ear.Options.LevelRateDbPerSecond, ear.Options.FamiliarizationSeconds,
                    ear.Options.Pulsed, ear.Options.SampleRate, ear.Options.TraceIntervalSeconds),
                ear.Trace.Select(point => new BekesyTraceSample(point.TimeSeconds, point.FrequencyHz, point.LevelDbHl,
                    point.UpperLimitDbHl, point.Heard, point.AtLowerLimit, point.AtUpperLimit)).ToArray(),
                ear.Reversals.Select(point => new BekesyTraceReversal(point.TimeSeconds, point.FrequencyHz,
                    point.LevelDbHl, point.IsPeak, point.AtLimit)).ToArray(),
                ear.Thresholds.Select(point => new BekesyThresholdEstimate(point.FrequencyHz, point.LevelDbHl,
                    MapStatus(point.Status), point.PeakCount, point.ValleyCount, point.PeakSpanDb, point.ValleySpanDb)).ToArray(),
                ear.MixerGainDb, ear.HardwareChannel)).ToArray())
        {
            MaximumLevelDbSpl = transducer.LimiterThreshold,
            SoftwareBufferDurationSeconds = view.SoftwareBufferDurationSeconds
        };
        return new AudiometryResult(DateTimeOffset.Now,
            ears.SelectMany(ear => ear.Thresholds.Select(point => new AudiometryPoint(ear.Ear,
                checked((int)Math.Round(point.FrequencyHz)), point.LevelDbHl, MapStatus(point.Status), false, false))).ToArray(),
            transducer.Name, requestedOptions.Pulsed ? "Bekesy_Sweep_Pulsed" : "Bekesy_Sweep_Continuous",
            0, checked((int)Math.Ceiling(ears.Max(ear => ear.Options.MaximumLevelDbHl)))) { Bekesy = details };
    }

    private static AudiometryPointStatus MapStatus(BekesyThresholdStatus status) => status switch
    {
        BekesyThresholdStatus.Reached => AudiometryPointStatus.Reached,
        BekesyThresholdStatus.NoResponse => AudiometryPointStatus.NoResponse,
        BekesyThresholdStatus.Uncertain => AudiometryPointStatus.Uncertain,
        _ => AudiometryPointStatus.NotMeasured
    };

    private void FatalPlayerError() => MainThread.BeginInvokeOnMainThread(() =>
        Fail(new InvalidOperationException("Ljudenheten slutade fungera. Testet har avbrutits och behöver göras om.")));

    private void AudiometerFailed(object? sender, UoAudErrorEventArgs args) => Fail(args.Exception);

    private void Fail(Exception exception)
    {
        if (!running) return;
        try { StopCore(); }
        catch (Exception stopException) { System.Diagnostics.Debug.WriteLine(stopException); }
        Failed?.Invoke(this, new ScreeningTestFailedEventArgs(exception.Message, exception));
    }

    private void StopCore()
    {
        running = false;
        cancellationRegistration.Dispose();
        if (audiometer is not null)
        {
            audiometer.Finished -= Finished;
            audiometer.Failed -= AudiometerFailed;
        }
        try
        {
            if (audiometer is not null) audiometer.StopTest();
            else if (lease is not null) ScreeningAudioPreparation.StopPlayback();
        }
        finally
        {
            if (lease is not null)
            {
                Globals.StfBase.SoundPlayer.FatalPlayerError -= FatalPlayerError;
                lease.Dispose();
                lease = null;
            }
        }
    }

    public Task StopAsync()
    {
        StopCore();
        return Task.CompletedTask;
    }

    public ValueTask DisposeAsync()
    {
        if (!disposed)
        {
            StopCore();
            disposed = true;
            host.Content = null;
        }
        return ValueTask.CompletedTask;
    }
}
