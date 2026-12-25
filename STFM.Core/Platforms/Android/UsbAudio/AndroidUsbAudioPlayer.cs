// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Content;
using Android.Hardware.Usb;
using STFN.Core;
using STFN.Core.Audio;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundPlayers;
using STFN.Core.Audio.SoundScene;
using System.Text;

namespace STFM;

/// <summary>
/// Android USB-host PCM player. Configured DAC order defines physical channels
/// 1/2, 3/4, ... . It never routes through AudioTrack or the tablet speaker.
/// Every selected DAC has its own oscillator; bounded drift is monitored, not
/// corrected by dropping/repeating calibrated samples or hidden resampling.
/// </summary>
public sealed class AndroidUsbAudioPlayer : iSoundPlayer, IStreamingSoundPlayer, IDisposable
{
    private const string Tag = "STF.UsbAudio";
    private readonly object lifecycle = new(), renderGate = new(), logGate = new();
    private readonly AutoResetEvent wake = new(false);
    private readonly StringBuilder diagnostics = new();
    private readonly UsbAudioDetachReceiver detachReceiver;
    private readonly UsbAudioActivityCallbacks activityCallbacks;
    private readonly Android.App.Application? application;
    private AndroidUsbAudioPlayerSettings settings;
    private DuplexMixer mixer;
    private UsbPcmRenderer? renderer;
    private IAudioSampleSource? streamingSource;
    private Run? active;
    private long epoch;
    private bool disposed, equalPower = true, clipping = true;
    private volatile bool foreground = true;
    private int sampleRate = 48000, bitDepth = 32;
    private WaveFormat.WaveFormatEncodings encoding = WaveFormat.WaveFormatEncodings.IeeeFloatingPoints;
    private double overlapSeconds = 0.05;
    private float talkbackGain;
    private string lastError = "";

    private sealed class Run(int rate, int frames, int outputs, long epoch,
        UsbAudioDevices.AuthorizedDevice[] devices, UsbAudioNative.Session[] sessions,
        UsbMicrophoneSource? microphone, Action<string?, bool>? talkForwardStatus)
    {
        internal readonly int Rate = rate, Frames = frames, Outputs = outputs;
        internal readonly long Epoch = epoch;
        internal readonly UsbAudioDevices.AuthorizedDevice[] Devices = devices;
        internal readonly UsbAudioNative.Session[] Sessions = sessions;
        internal readonly UsbMicrophoneSource? Microphone = microphone;
        internal readonly Action<string?, bool>? TalkForwardStatus = talkForwardStatus;
        internal volatile bool Cancelled;
        internal readonly ManualResetEventSlim Startup = new(false);
        internal Thread? Thread;
        internal volatile bool Ready;
        internal Exception? Failure;
        internal string? ExternalError;
    }

    public event iSoundPlayer.MessageFromPlayerEventHandler? MessageFromPlayer;
    public event iSoundPlayer.StartedSwappingOutputSoundsEventHandler? StartedSwappingOutputSounds;
    public event iSoundPlayer.FinishedSwappingOutputSoundsEventHandler? FinishedSwappingOutputSounds;
    public event iSoundPlayer.FatalPlayerErrorEventHandler? FatalPlayerError;

    public static async Task<bool> InitializeAndroidUsbPlayer()
    {
        try
        {
            UsbAudioDevices.RequirePlatform();
            var transducers = Globals.StfBase.AvaliableTransducers;
            if (transducers.Count == 0) throw new InvalidOperationException("No transducer is defined in AudioSystemSpecification.txt.");
            var configurations = transducers.Select(t => t.ParentAudioApiSettings as AndroidUsbAudioPlayerSettings
                ?? throw new InvalidOperationException("The selected transducer does not use AndroidUsb settings.")).Distinct().ToArray();
            if (UsbAudioDevices.AutomaticRoutingSetting() != "1")
                throw new InvalidOperationException("Enable Developer options > Disable USB audio routing, then reconnect the DACs and initialize STF again. " +
                    "Direct USB owns the audio interfaces independently of Android media routing.");
            await UsbAudioDevices.PrepareAsync(configurations);
            foreach (var transducer in transducers) transducer.SetupMixer();
            if (Globals.StfBase.SoundPlayer == null)
            {
                var configuration = configurations[0];
                var selectedMixer = transducers[0].Mixer;
                Globals.StfBase.SoundPlayer = new AndroidUsbAudioPlayer(ref configuration, ref selectedMixer);
            }
            return true;
        }
        catch (Exception ex)
        {
            Android.Util.Log.Error(Tag, ex.ToString());
            await Messager.MsgBoxAsync(ex.GetBaseException().Message, Messager.MsgBoxStyle.Exclamation,
                "Direct USB audio", "OK");
            return false;
        }
    }

    public static bool CheckIfDevicesExist(AndroidUsbAudioPlayerSettings configuration) => UsbAudioDevices.ArePresent(configuration);

    public static Task<string> InspectAvailableDevicesAsync() => UsbAudioDevices.InspectAvailableAsync();

    public AndroidUsbAudioPlayer(ref AndroidUsbAudioPlayerSettings settings, ref DuplexMixer mixer)
    {
        UsbAudioDevices.RequirePlatform();
        settings.Validate();
        this.settings = settings;
        this.mixer = mixer ?? throw new ArgumentNullException(nameof(mixer));
        ValidateMixer();
        string nativeVersion = UsbAudioNative.Version; // Fail before registering Java callbacks if the source-only library was not built.
        detachReceiver = new UsbAudioDetachReceiver { Detached = DeviceDetached };
        if (System.OperatingSystem.IsAndroidVersionAtLeast(33))
            UsbAudioDevices.Context.RegisterReceiver(detachReceiver,
                new IntentFilter(UsbManager.ActionUsbDeviceDetached), ReceiverFlags.NotExported);
        activityCallbacks = new UsbAudioActivityCallbacks
        {
            Resumed = () => foreground = true,
            Stopped = () =>
            {
                foreground = false;
                RequestExternalStop("Direct USB playback stopped because the activity left the foreground.");
            }
        };
        application = UsbAudioDevices.Context as Android.App.Application;
        application?.RegisterActivityLifecycleCallbacks(activityCallbacks);
        Log($"Native={nativeVersion}; Android={Android.OS.Build.VERSION.Release}; " +
            $"SDK={(int)Android.OS.Build.VERSION.SdkInt}; model={Android.OS.Build.Manufacturer} {Android.OS.Build.Model}; " +
            $"usb_audio_automatic_routing_disabled={UsbAudioDevices.AutomaticRoutingSetting()}.");
        Log(settings.ToString());
        Log(UsbAudioDevices.DescribeKnown());
    }

    public bool WideFormatSupport => true;
    public bool RaisePlaybackBufferTickEvents { get; set; } // Legacy interface has no buffer-tick event.
    public bool EqualPowerCrossFade
    {
        get => equalPower;
        set
        {
            RequireControlThread();
            lock (lifecycle)
            {
                ThrowIfDisposed();
                if (equalPower == value) return;
                equalPower = value;
                lock (renderGate) renderer?.SetEqualPower(value);
            }
        }
    }

    public DuplexMixer GetMixer() => mixer;
    public double GetOverlapDuration() => (double)EffectiveOverlapFrames() / sampleRate;
    public bool IsPlaying => Volatile.Read(ref active) is { Ready: true } run && !run.Cancelled;
    public int StreamingSampleRate => sampleRate;
    public int StreamingOutputChannels => settings.NumberOfOutputChannels ?? 0;
    public double StreamingBufferDurationSeconds => (double)settings.FramesPerBuffer / sampleRate;
    public bool IsStreaming => Volatile.Read(ref streamingSource) != null;
    public bool SupportsTalkBack => true;
    public string LastError => Volatile.Read(ref lastError);

    public float TalkbackGain
    {
        get => Volatile.Read(ref talkbackGain);
        set
        {
            if (!float.IsFinite(value)) throw new ArgumentOutOfRangeException(nameof(value));
            Volatile.Write(ref talkbackGain, value);
        }
    }

    public void ChangePlayerSettings(AudioSettings? AudioApiSettings = null, int? SampleRate = null,
        int? BitDepth = null, WaveFormat.WaveFormatEncodings? Encoding = null, double? OverlapDuration = null,
        DuplexMixer? Mixer = null, iSoundPlayer.SoundDirections? SoundDirection = null,
        bool ReOpenStream = true, bool ReStartStream = true, bool? ClippingIsActivated = null)
    {
        RequireControlThread();
        if (SoundDirection.HasValue && SoundDirection != iSoundPlayer.SoundDirections.PlaybackOnly)
            throw new NotSupportedException("DragonFly USB DACs are playback-only. General recording/duplex is not supported by this Android player.");
        lock (lifecycle)
        {
            ThrowIfDisposed();
            bool restart = IsPlaying;
            StopLocked();
            if (AudioApiSettings != null)
                settings = AudioApiSettings as AndroidUsbAudioPlayerSettings
                    ?? throw new ArgumentException("AndroidUsb requires AndroidUsbAudioPlayerSettings.", nameof(AudioApiSettings));
            if (Mixer != null) mixer = Mixer;
            if (SampleRate.HasValue) sampleRate = SampleRate.Value;
            if (BitDepth.HasValue) bitDepth = BitDepth.Value;
            if (Encoding.HasValue) encoding = Encoding.Value;
            if (OverlapDuration.HasValue) overlapSeconds = OverlapDuration.Value;
            if (ClippingIsActivated.HasValue) clipping = ClippingIsActivated.Value;
            settings.Validate();
            ValidateFormat(sampleRate, bitDepth, encoding);
            ValidateMixer();
            _ = EffectiveOverlapFrames();
            // Same restart semantics as the existing Android player: an active
            // player stays active after a settings change; false/false prepares
            // a previously closed player for its next SwapOutputSounds call.
            if (restart || ReStartStream) OpenLocked();
        }
    }

    public bool SwapOutputSounds(ref Sound NewOutputSound, bool Record = false, bool AppendRecordedSound = false)
    {
        RequireControlThread();
        if (Record || AppendRecordedSound)
            throw new NotSupportedException("The direct USB DAC player cannot record sound; recording flags cannot be honored.");
        if (NewOutputSound == null || NewOutputSound.WaveData.LongestChannelSampleCount <= 0) return false;
        try
        {
            lock (lifecycle)
            {
                ThrowIfDisposed();
                int rate = checked((int)NewOutputSound.WaveFormat.SampleRate);
                ValidateFormat(rate, NewOutputSound.WaveFormat.BitDepth, NewOutputSound.WaveFormat.Encoding);
                bool replace = active?.Microphone != null || !IsPlaying || rate != sampleRate ||
                    NewOutputSound.WaveFormat.BitDepth != bitDepth || NewOutputSound.WaveFormat.Encoding != encoding;
                if (replace)
                {
                    StopLocked();
                    sampleRate = rate;
                    bitDepth = NewOutputSound.WaveFormat.BitDepth;
                    encoding = NewOutputSound.WaveFormat.Encoding;
                    OpenLocked();
                }
                lock (renderGate)
                {
                    if (streamingSource != null)
                    {
                        Volatile.Write(ref streamingSource, null);
                        renderer!.Reset();
                    }
                    renderer!.Queue(NewOutputSound, mixer);
                }
                wake.Set();
                if (Globals.StfBase.LogAllPlayedSoundFiles)
                {
                    string path = Logging.GetSoundFileExportLogPath(mixer.GetOutputRoutingToString());
                    NewOutputSound.WriteWaveFile(ref path);
                }
                return true;
            }
        }
        catch (Exception ex)
        {
            CloseStream();
            RecordFailure(ex);
            long failedEpoch = Interlocked.Read(ref epoch);
            var fatal = FatalPlayerError;
            MainThread.BeginInvokeOnMainThread(() =>
            {
                if (Interlocked.Read(ref epoch) == failedEpoch) fatal?.Invoke();
            });
            return false;
        }
    }

    public Sound GetRecordedSound(bool ClearRecordingBuffer = true) =>
        throw new NotSupportedException("The Android direct USB player does not implement recording. Talk-forward microphone capture is not retained.");

    public void FadeOutPlayback()
    {
        lock (renderGate)
        {
            Volatile.Write(ref streamingSource, null);
            renderer?.FadeOut();
        }
        wake.Set();
    }

    public void StartStreaming(IAudioSampleSource source)
    {
        ArgumentNullException.ThrowIfNull(source);
        RequireControlThread();
        lock (lifecycle)
        {
            ThrowIfDisposed();
            if (source.SampleRate != sampleRate || source.OutputChannels != StreamingOutputChannels)
                throw new ArgumentException($"Adaptive source must supply {sampleRate} Hz and all {StreamingOutputChannels} physical USB channels.");
            if (IsStreaming) throw new InvalidOperationException("A streaming source is already active.");
            StopLocked(); // Cancels any queued speech before attaching a new clinical source.
            lock (renderGate) Volatile.Write(ref streamingSource, source);
            try { OpenLocked(preserveStreamingSource: true); }
            catch { lock (renderGate) Volatile.Write(ref streamingSource, null); throw; }
            wake.Set();
        }
    }

    public void StopStreaming()
    {
        lock (renderGate)
        {
            Volatile.Write(ref streamingSource, null);
            renderer?.Reset();
        }
        // The current group block and device queues may finish. CloseStream
        // aborts every DAC immediately when cancellation, not draining, is needed.
        wake.Set();
    }

    public void StartTalkback() => StartTalkForward((error, _) =>
    {
        if (error != null) Messager.MsgBox(error, Messager.MsgBoxStyle.Exclamation, "Talk-forward");
    });

    internal void StartTalkForward(Action<string?, bool> report)
    {
        ArgumentNullException.ThrowIfNull(report);
        RequireControlThread();
        lock (lifecycle)
        {
            ThrowIfDisposed();
            if (IsStreaming) throw new InvalidOperationException("Stop adaptive playback before starting talk-forward.");
            StopLocked();
            var microphone = new UsbMicrophoneSource(settings, mixer.OutputRouting.Keys.ToArray(), StreamingOutputChannels,
                48000, () => TalkbackGain, () => wake.Set(), Log);
            try { OpenLocked(microphone: microphone, talkForwardStatus: report); }
            catch { microphone.Stop(); throw; }
        }
    }

    public void StopTalkback()
    {
        var run = Volatile.Read(ref active);
        if (run?.Microphone == null) return;
        if (run.Thread == Thread.CurrentThread) { CloseStream(); return; }
        lock (lifecycle) { if (active?.Microphone != null) StopLocked(); }
    }

    public void CloseStream()
    {
        var run = Volatile.Read(ref active);
        if (run?.Thread == Thread.CurrentThread)
        {
            run.Cancelled = true;
            foreach (var session in run.Sessions) session.Abort();
            return; // The writer's finally owns cleanup; never join or free itself.
        }
        lock (lifecycle) StopLocked();
    }

    public void Dispose()
    {
        if (Volatile.Read(ref active)?.Thread == Thread.CurrentThread)
        {
            CloseStream();
            ThreadPool.QueueUserWorkItem(_ => Dispose());
            return;
        }
        lock (lifecycle)
        {
            if (disposed) return;
            StopLocked();
            disposed = true;
            UsbAudioDevices.Context.UnregisterReceiver(detachReceiver);
            application?.UnregisterActivityLifecycleCallbacks(activityCallbacks);
            detachReceiver.Detached = null;
            activityCallbacks.Stopped = null;
            activityCallbacks.Resumed = null;
            detachReceiver.Dispose();
            activityCallbacks.Dispose();
            wake.Dispose();
        }
    }

    public string GetAvaliableDeviceInfo()
    {
        lock (logGate)
            return $"Android direct USB player; {StreamingOutputChannels} physical output channels; general recording unavailable.\n" +
                $"Configured rate={sampleRate}; frames/block={settings.FramesPerBuffer}; hardware gain={settings.UsbHardwareVolumeDb:F4} dB.\n" +
                $"Clock-drift stop limit={UsbClockMonitor.LimitSeconds * 1000:F0} ms; no shared clock or phase synchronization.\n" +
                $"Last error: {LastError}\n" + diagnostics;
    }

    private void OpenLocked(bool preserveStreamingSource = false, UsbMicrophoneSource? microphone = null,
        Action<string?, bool>? talkForwardStatus = null)
    {
        if (active != null) StopLocked();
        if (!foreground) throw new InvalidOperationException("Return STF to the foreground before opening direct USB audio.");
        if (UsbAudioDevices.AutomaticRoutingSetting() != "1")
            throw new InvalidOperationException("Enable Developer options > Disable USB audio routing and reconnect the DACs before direct USB playback.");
        settings.Validate();
        ValidateMixer();
        int rate = microphone?.Rate ?? sampleRate;
        int frames = microphone?.BlockFrames ?? settings.FramesPerBuffer;
        int outputs = StreamingOutputChannels;
        var devices = UsbAudioDevices.Resolve(settings, rate);
        int capacity = Math.Max(rate / 4, checked(frames * 4));
        var sessions = new List<UsbAudioNative.Session>();
        try
        {
            foreach (var device in devices)
                sessions.Add(UsbAudioDevices.Open(device, rate, capacity, settings.UsbHardwareVolumeDb));
            if (!foreground) throw new InvalidOperationException("STF left the foreground while opening USB audio.");
            lock (renderGate)
            {
                if (!preserveStreamingSource) Volatile.Write(ref streamingSource, null);
                renderer = new UsbPcmRenderer(outputs, frames, rate, overlapSeconds, equalPower);
            }
            var run = new Run(rate, frames, outputs, ++epoch, devices, sessions.ToArray(), microphone, talkForwardStatus);
            Volatile.Write(ref active, run);
            run.Thread = new Thread(() => RenderLoop(run)) { IsBackground = true, Name = "STF direct USB output" };
            microphone?.Start();
            run.Thread.Start();
            if (!run.Startup.Wait(2500)) throw new TimeoutException("USB feedback clocks did not become ready within 2.5 seconds.");
            if (run.Failure != null) throw new IOException("Direct USB startup failed.", run.Failure);
            if (!run.Ready || run.Cancelled) throw new IOException("Direct USB startup was cancelled.");
            Log($"Opened {sessions.Count} DAC(s); rate={rate}; softwareBlock={frames}; FIFOcapacity={capacity}; " +
                $"hardwareDb={settings.UsbHardwareVolumeDb:F4}; clinical PCM sample dropping/repeating/SRC disabled.");
            for (int i = 0; i < devices.Length; i++)
                Log($"Logical {i * 2 + 1}/{i * 2 + 2} -> {devices[i].Product}; " +
                    $"path={devices[i].Identity.DeviceKey}; port={devices[i].Identity.PhysicalPort}; serial={devices[i].Identity.SerialNumber}. " + sessions[i].Status());
        }
        catch
        {
            if (active != null) StopLocked();
            // A Thread.Start or microphone-start failure has no writer finally.
            // Close is idempotent after a successfully stopped writer; never
            // reach this loop if StopLocked reports a still-running owner.
            foreach (var session in sessions)
                try { Log(session.Close()); } catch (Exception ex) { Log(ex.Message); }
            throw;
        }
    }

    private void StopLocked()
    {
        ++epoch; // Suppress a delayed fatal event from a deliberately closed run.
        var run = active;
        if (run != null)
        {
            run.Cancelled = true;
            wake.Set();
            foreach (var session in run.Sessions)
                try { session.Abort(); } catch (Exception ex) { Log(ex.Message); }
            bool micStopped = run.Microphone?.Stop() ?? true;
            if (run.Thread is { IsAlive: true } thread && thread != Thread.CurrentThread && !thread.Join(15000))
                throw new IOException("The USB audio worker did not stop; its native handles remain owned by that worker.");
            if (!micStopped) throw new IOException("The microphone worker did not stop; no new capture can be opened yet.");
            Volatile.Write(ref active, null);
            run.Startup.Dispose();
        }
        lock (renderGate)
        {
            Volatile.Write(ref streamingSource, null);
            renderer?.Reset();
        }
    }

    private void RenderLoop(Run run)
    {
        Exception? failure = null;
        var stats = new UsbAudioNative.Stats[run.Sessions.Length];
        var completed = new ulong[stats.Length];
        var timestamps = new ulong[stats.Length];
        var clocks = new UsbClockMonitor(stats.Length, run.Rate);
        var stereo = Enumerable.Range(0, stats.Length).Select(_ => new float[run.Frames * 2]).ToArray();
        var sourceBlock = new float[checked(run.Frames * run.Outputs)];
        bool playing = false, draining = false;
        int primed = 0;
        int minimumPrime = 0;
        long noInputSince = Environment.TickCount64;
        long nextDiagnostics = noInputSince + 5000;

        void CheckGroup(bool clock = true)
        {
            for (int i = 0; i < stats.Length; i++)
            {
                stats[i] = run.Sessions[i].ReadStats();
                if (stats[i].State is UsbAudioNative.StreamState.Error or UsbAudioNative.StreamState.Stopped ||
                    stats[i].Underruns != 0 || stats[i].PacketErrors != 0)
                    throw new IOException($"USB DAC {i + 1} stopped or lost PCM continuity: {run.Sessions[i].Status()}");
                completed[i] = stats[i].CompletedFrames;
                timestamps[i] = stats[i].SampledAtNs;
            }
            if (clock && playing && !draining) clocks.Observe(completed, timestamps);
        }

        void BeginDrain()
        {
            foreach (var session in run.Sessions) session.Drain();
            draining = true;
            noInputSince = Environment.TickCount64;
        }

        try
        {
            try { Android.OS.Process.SetThreadPriority(Android.OS.ThreadPriority.Audio); }
            catch (Java.Lang.SecurityException) { Log("Audio thread priority unavailable."); }
            long feedbackDeadline = Environment.TickCount64 + 1800;
            while (!run.Cancelled)
            {
                CheckGroup(false);
                if (stats.All(s => s.FeedbackUpdates != 0)) break;
                if (Environment.TickCount64 >= feedbackDeadline) throw new IOException("A USB DAC did not provide its explicit feedback clock.");
                wake.WaitOne(2);
            }
            minimumPrime = stats.Max(s => s.MinimumPrimeFrames);
            run.Ready = !run.Cancelled;
            run.Startup.Set();

            while (!run.Cancelled)
            {
                CheckGroup();
                if (run.Microphone?.Error is { } microphoneError) throw new IOException(microphoneError);
                long now = Environment.TickCount64;
                if (now >= nextDiagnostics)
                {
                    Log($"USB transport: playing={playing}; draining={draining}; clockSkewMaxMs={clocks.MaximumObservedSeconds * 1000:F2}; " +
                        string.Join("; ", stats.Select((s, i) => $"DAC{i + 1}: accepted={s.AcceptedFrames} completed={s.CompletedFrames} " +
                            $"queued={s.QueuedFrames} feedbackHz={s.FeedbackHz:F3} rejectedFeedback={s.FeedbackRejected}")));
                    nextDiagnostics = now + 5000;
                }
                if (draining)
                {
                    bool done = true;
                    foreach (var session in run.Sessions) done &= session.Drain();
                    if (!done)
                    {
                        if (now - noInputSince > 3000) throw new TimeoutException("The USB output group did not drain within three seconds.");
                        wake.WaitOne(2);
                        continue;
                    }
                    foreach (var session in run.Sessions) session.Flush();
                    playing = draining = false;
                    primed = 0;
                    clocks.Reset();
                    Log("USB group drained; idle silence, source counters and clock baseline reset.");
                    continue;
                }

                // Keep source generation close to real output, while native
                // capacity absorbs burst scheduling and independent clocks.
                // Audio remains bounded by this software queue + 64 ms USB OUT.
                int queueTarget = Math.Max(run.Frames, Math.Max(minimumPrime, run.Rate * 80 / 1000));
                if (playing && stats.Any(s => s.QueuedFrames + run.Frames > queueTarget))
                {
                    wake.WaitOne(1);
                    continue;
                }

                float[] block = sourceBlock;
                bool hasBlock, started = false, finished = false;
                if (run.Microphone != null)
                    hasBlock = run.Microphone.TryRead(sourceBlock);
                else
                {
                    lock (renderGate)
                    {
                        var source = streamingSource;
                        if (source != null)
                        {
                            Array.Clear(sourceBlock);
                            source.Read(sourceBlock, run.Frames);
                            UsbPcmRenderer.Validate(sourceBlock, false); // Already routed and calibrated.
                            hasBlock = true;
                        }
                        else if (renderer!.HasWork)
                        {
                            block = renderer.Read(clipping, out started, out finished);
                            hasBlock = true;
                        }
                        else hasBlock = false;
                    }
                }
                if (!hasBlock)
                {
                    if (run.Microphone != null)
                    {
                        if (now - noInputSince > 1800) throw new TimeoutException("Talk-forward stopped supplying microphone blocks.");
                        wake.WaitOne(1);
                        continue;
                    }
                    if (playing) { BeginDrain(); continue; }
                    if (primed == 0) { wake.WaitOne(10); continue; }
                    // A very short finite sound still needs the native 20 ms
                    // prime. Explicit zero padding is its silent tail, not SRC.
                    Array.Clear(sourceBlock);
                    block = sourceBlock;
                }
                else noInputSince = now;

                UsbPcmRenderer.Split(block, stereo, run.Frames);
                for (int i = 0; i < run.Sessions.Length; i++)
                {
                    long deadline = Environment.TickCount64 + 1500;
                    while (!run.Cancelled && run.Sessions[i].Write(stereo[i], run.Frames) == 0)
                    {
                        CheckGroup();
                        if (Environment.TickCount64 >= deadline) throw new TimeoutException($"USB DAC {i + 1} stopped accepting PCM.");
                        wake.WaitOne(1);
                    }
                }
                if (run.Cancelled) break;
                if (started) StartedSwappingOutputSounds?.Invoke();
                if (finished) FinishedSwappingOutputSounds?.Invoke();
                if (!playing)
                {
                    primed += run.Frames;
                    if (primed < minimumPrime) continue;
                    long begin = System.Diagnostics.Stopwatch.GetTimestamp();
                    foreach (var session in run.Sessions) session.Play();
                    double startMs = System.Diagnostics.Stopwatch.GetElapsedTime(begin).TotalMilliseconds;
                    if (startMs > 100) throw new IOException($"Sequential USB starts took {startMs:F1} ms; output timing could not be established.");
                    playing = true;
                    clocks.Reset();
                    Log($"USB group playing; sequential play calls={startMs:F3} ms. This is not a measured acoustic onset offset.");
                    if (run.TalkForwardStatus != null)
                        MainThread.BeginInvokeOnMainThread(() =>
                        {
                            if (ReferenceEquals(active, run) && !run.Cancelled)
                                run.TalkForwardStatus(null, true);
                        });
                }
            }
        }
        catch (Exception ex)
        {
            if (!run.Cancelled) failure = ex;
        }
        finally
        {
            run.Ready = false;
            failure ??= run.ExternalError == null ? null : new IOException(run.ExternalError);
            run.Failure = failure;
            run.Cancelled = true;
            foreach (var session in run.Sessions)
                try { session.Abort(); } catch (Exception ex) { Log(ex.Message); }
            run.Microphone?.Stop();
            foreach (var session in run.Sessions)
                try { Log("USB close: " + session.Close()); } catch (Exception ex) { Log(ex.Message); }
            lock (renderGate)
            {
                Volatile.Write(ref streamingSource, null);
                if (renderer != null && renderer.ClippedSamples > 0) Log($"Clipped normal-playback samples: {renderer.ClippedSamples}.");
                renderer?.Reset();
            }
            run.Startup.Set();
            if (failure != null)
            {
                RecordFailure(failure);
                var fatal = FatalPlayerError;
                MainThread.BeginInvokeOnMainThread(() =>
                {
                    if (Interlocked.Read(ref epoch) != run.Epoch) return;
                    if (run.TalkForwardStatus != null)
                        run.TalkForwardStatus(failure.GetBaseException().Message, false);
                    else fatal?.Invoke();
                });
            }
        }
    }

    private int EffectiveOverlapFrames()
    {
        if (sampleRate <= 0 || !double.IsFinite(overlapSeconds) || overlapSeconds < 0 || overlapSeconds > 10)
            throw new ArgumentOutOfRangeException(nameof(overlapSeconds));
        return checked(settings.FramesPerBuffer * (int)Math.Ceiling(Math.Max(1, sampleRate * overlapSeconds) / settings.FramesPerBuffer));
    }

    private static void ValidateFormat(int rate, int bits, WaveFormat.WaveFormatEncodings format)
    {
        if (rate <= 0) throw new ArgumentOutOfRangeException(nameof(rate));
        _ = UsbPcmRenderer.Normalization(new WaveFormat(rate, bits, 1, "", format));
    }

    private void ValidateMixer()
    {
        int outputs = StreamingOutputChannels;
        if (outputs <= 0 || mixer.OutputRouting.Count == 0 ||
            mixer.OutputRouting.Any(route => route.Key < 1 || route.Key > outputs || route.Value < 0))
            throw new ArgumentException($"Mixer output channels must be within the configured USB range 1..{outputs}.");
        if (mixer.HostVolumeOutputLevel != 100)
            throw new ArgumentException("AndroidUsb uses explicit UsbHardwareVolumeDb. HostVolumeOutputLevel must be 100 (or omitted in the USB profile).");
    }

    private void DeviceDetached(string path, int id)
    {
        var run = Volatile.Read(ref active);
        if (run?.Devices.Any(d => d.Identity.DeviceKey == path || d.DeviceId == id) == true)
            RequestExternalStop($"Selected USB DAC detached ({path}); all output channels stopped.");
    }

    private void RequestExternalStop(string reason)
    {
        var run = Volatile.Read(ref active);
        if (run == null || run.Cancelled) return;
        run.ExternalError = reason;
        run.Cancelled = true;
        wake.Set();
        foreach (var session in run.Sessions)
            try { session.Abort(); } catch (Exception ex) { Log(ex.Message); }
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(disposed, this);

    private void RequireControlThread()
    {
        if (Volatile.Read(ref active)?.Thread == Thread.CurrentThread)
            throw new InvalidOperationException("Dispatch USB reconfiguration to the UI/control thread; an audio callback cannot reopen its own stream.");
    }

    private void RecordFailure(Exception error)
    {
        Volatile.Write(ref lastError, error.GetBaseException().Message);
        Log("ERROR " + error);
        var message = MessageFromPlayer;
        if (message != null) ThreadPool.QueueUserWorkItem(_ => message(error.GetBaseException().Message));
    }

    private void Log(string text)
    {
        Android.Util.Log.Info(Tag, text);
        lock (logGate)
        {
            diagnostics.Append(DateTimeOffset.Now.ToString("O")).Append(' ').AppendLine(text);
            if (diagnostics.Length > 256 * 1024) diagnostics.Remove(0, diagnostics.Length - 192 * 1024);
        }
    }
}

// Dynamic non-exported receiver. A parameterless Java-visible constructor is
// intentional; do not put managed Action arguments in a Java peer constructor.
public sealed class UsbAudioDetachReceiver : BroadcastReceiver
{
    internal Action<string, int>? Detached { get; set; }
    public override void OnReceive(Context? context, Intent? intent)
    {
        if (intent?.Action != UsbManager.ActionUsbDeviceDetached || !System.OperatingSystem.IsAndroidVersionAtLeast(33)) return;
        using var type = Java.Lang.Class.FromType(typeof(UsbDevice));
        if (intent.GetParcelableExtra(UsbManager.ExtraDevice, type) is UsbDevice device)
            Detached?.Invoke(device.DeviceName, device.DeviceId);
    }
}

public sealed class UsbAudioActivityCallbacks : Java.Lang.Object, Android.App.Application.IActivityLifecycleCallbacks
{
    internal Action? Stopped { get; set; }
    internal Action? Resumed { get; set; }
    public void OnActivityCreated(Android.App.Activity activity, Android.OS.Bundle? savedInstanceState) { }
    public void OnActivityStarted(Android.App.Activity activity) { }
    public void OnActivityResumed(Android.App.Activity activity) => Resumed?.Invoke();
    public void OnActivityPaused(Android.App.Activity activity) { }
    public void OnActivityStopped(Android.App.Activity activity) { if (!activity.IsChangingConfigurations) Stopped?.Invoke(); }
    public void OnActivitySaveInstanceState(Android.App.Activity activity, Android.OS.Bundle outState) { }
    public void OnActivityDestroyed(Android.App.Activity activity) { }
}
