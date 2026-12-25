// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Content;
using Android.Media;
using Android.Util;
using System.Runtime.InteropServices;
using Java.Nio;
using STFN.Core.Audio;
using static STFM.AndroidPlaybackChecks;
using Pcm = Android.Media.Encoding;

namespace STFM;

// One worker owns both native streams for the lifetime of a single press.
// The speech-test track has a separate queue, format, calibration and monitor.
internal sealed class AndroidTalkForward
{
    private const string Tag = "STF.TalkForward";
    private readonly AndroidAudioTrackPlayerSettings settings;
    private readonly int mask, channels;
    private readonly Func<float> gainDb;
    private readonly Action<string?, bool> status;
    private readonly Thread worker;
    private volatile bool cancelled;
    private int routeChanged;

    internal AndroidTalkForward(AndroidAudioTrackPlayerSettings settings, int[] hardwareChannels,
        Func<float> gainDb, Action<string?, bool> status)
    {
        this.settings = settings;
        mask = TalkForwardPcm.ChannelMask(hardwareChannels);
        channels = hardwareChannels.Length;
        this.gainDb = gainDb;
        this.status = status;
        worker = new Thread(Run) { IsBackground = true, Name = "STF talk-forward" };
    }

    internal void Start() => worker.Start();

    internal bool Stop()
    {
        cancelled = true;
        // I/O is nonblocking. Only the worker releases native objects, even
        // if Android is still busy opening a device when the operator cancels.
        return !worker.IsAlive || worker.Join(750);
    }

    private void Report(string? error, bool headphones = false) => MainThread.BeginInvokeOnMainThread(() =>
    {
        if (!cancelled) status(error, headphones);
    });

    private void Run()
    {
        try
        {
            try { Android.OS.Process.SetThreadPriority(Android.OS.ThreadPriority.Audio); }
            catch (Java.Lang.SecurityException) { Log.Warn(Tag, "Audio thread priority unavailable."); }
            if (cancelled) return;

            var manager = Android.App.Application.Context.GetSystemService(Context.AudioService) as AudioManager
                ?? throw new InvalidOperationException("Android audio service unavailable.");
            var inputs = manager.GetDevices(GetDevicesTargets.Inputs) ?? [];
            var outputs = manager.GetDevices(GetDevicesTargets.Outputs) ?? [];
            var input = TalkForwardInput(inputs, settings.SelectedInputDeviceName, settings.AllowDefaultInputDevice == true)
                ?? throw new InvalidOperationException("No permitted microphone. Check InputDevice and AllowDefaultInputDevice.");
            var output = FindDevice(outputs, settings.SelectedOutputDeviceName);
            if (output is null && settings.AllowDefaultOutputDevice != true)
                throw new InvalidOperationException("The selected output device is unavailable.");
            if (manager.MicrophoneMute)
                throw new InvalidOperationException("The microphone is muted. Check Android microphone access.");

            int rate = TalkForwardPcm.SampleRate(AudioTrack.GetNativeOutputSampleRate(Android.Media.Stream.Music),
                output?.GetSampleRates());
            int.TryParse(manager.GetProperty(AudioManager.PropertyOutputFramesPerBuffer), out int preferred);
            int block = TalkForwardPcm.BlockFrames(rate, preferred);
            Log.Info(Tag, $"Requested input={Name(input)} output={Name(output)} PCM16 rate={rate} " +
                $"mask=0x{mask:X} block={block} frames");

            // Some Android implementations do not support the live-performance
            // preset on a particular microphone. Retry only before going live.
            bool live = false;
            try { Monitor(manager, input, output, rate, block, AudioSource.VoicePerformance, ref live); }
            catch (Exception ex) when (!live && !cancelled && ex is not Java.Lang.SecurityException)
            {
                Log.Warn(Tag, $"Live preset unavailable ({ex.Message}). Retrying with Mic.");
                Monitor(manager, input, output, rate, block, AudioSource.Mic, ref live);
            }
        }
        catch (Exception ex)
        {
            if (cancelled) return;
            Log.Error(Tag, ex.ToString());
            Report(ex.GetBaseException().Message);
        }
    }

    private static string Name(AudioDeviceInfo? device) =>
        device == null ? "(Android default)" : $"{device.ProductName}+{device.Type} id={device.Id}";

    private static AudioRecord OpenInput(int rate, int block, AudioSource source)
    {
        int min = AudioRecord.GetMinBufferSize(rate, ChannelIn.Mono, Pcm.Pcm16bit);
        if (min <= 0) throw new InvalidOperationException($"Microphone does not support PCM16 at {rate} Hz.");
        using var formatBuilder = new AudioFormat.Builder();
        // The .NET binding types the shared Java mask argument as ChannelOut.
        // Pass CHANNEL_IN_MONO (16), never CHANNEL_OUT_MONO (4).
        using var format = formatBuilder.SetSampleRate(rate)!.SetChannelMask((ChannelOut)ChannelIn.Mono)!
            .SetEncoding(Pcm.Pcm16bit)!.Build()!;
        using var builder = new AudioRecord.Builder();
        return builder.SetAudioFormat(format)!.SetAudioSource(source)!.SetPrivacySensitive(true)!
            .SetBufferSizeInBytes(Math.Max(min, 4 * block * sizeof(short)))!.Build()
            ?? throw new InvalidOperationException("Could not open the microphone.");
    }

    private AudioTrack OpenOutput(int rate)
    {
        using var formatBuilder = new AudioFormat.Builder();
        formatBuilder.SetEncoding(Pcm.Pcm16bit)!.SetSampleRate(rate);
        // A standard stereo mask allows the fast stereo path on Android.
        // Sparse/multichannel transducers use STF's packed hardware indices.
        if (mask == 3) formatBuilder.SetChannelMask(ChannelOut.Stereo);
        else formatBuilder.SetChannelIndexMask(mask);
        using var format = formatBuilder.Build()!;
        using var attributesBuilder = new AudioAttributes.Builder();
        using var attributes = attributesBuilder.SetUsage(AudioUsageKind.Media)!
            .SetContentType(AudioContentType.Speech)!.Build()!;
        using var builder = new AudioTrack.Builder();
        // Keep spare capacity for underrun recovery. The effective queue is
        // reduced before Play, and again after routing to the actual DAC.
        int min = AudioTrack.GetMinBufferSize(rate, ChannelOut.Stereo, Pcm.Pcm16bit);
        int capacity = Math.Max(rate / 25, (min + 3) / 4);
        return builder.SetAudioAttributes(attributes)!.SetAudioFormat(format)!
            .SetPerformanceMode(AudioTrackPerformanceMode.LowLatency)!
            .SetTransferMode(AudioTrackMode.Stream)!.SetBufferSizeInBytes(capacity * channels * sizeof(short))!
            .Build() ?? throw new InvalidOperationException("Could not open talk-forward output.");
    }

    private static int Tune(AudioTrack track, int frames)
    {
        int actual = track.SetBufferSizeInFrames(Math.Min(track.BufferCapacityInFrames, frames));
        if (actual <= 0 || track.SetStartThresholdInFrames(actual) <= 0)
            throw new InvalidOperationException("Could not set the talk-forward playback buffer.");
        return actual;
    }

    private void RoutingChanged(object? sender, EventArgs e) => Interlocked.Exchange(ref routeChanged, 1);

    // TF can run before test playback sets the calibrated media index.
    // Observe the downstream Android volume curve without changing it.
    private static string MediaLevel(AudioManager manager, AudioDeviceInfo sink)
    {
        const Android.Media.Stream media = Android.Media.Stream.Music;
        try
        {
            int index = manager.GetStreamVolume(media);
            int max = manager.GetStreamMaxVolume(media);
            float db = manager.GetStreamVolumeDb(media, index, (int)sink.Type);
            return FormattableString.Invariant($"mediaIndex={index}/{max} mediaCurveDb={db:F1}");
        }
        catch (Java.Lang.RuntimeException) { return "mediaIndex=unavailable"; }
    }

    private void Monitor(AudioManager manager, AudioDeviceInfo input, AudioDeviceInfo? output, int rate, int block,
        AudioSource source, ref bool live)
    {
        if (cancelled) return;
        using var track = OpenOutput(rate);
        try
        {
            using var record = OpenInput(rate, block, source);
            try
            {
                if (cancelled) return;
                if (record.State != Android.Media.State.Initialized || track.State != AudioTrackState.Initialized ||
                    record.AudioFormat != Pcm.Pcm16bit || track.AudioFormat != Pcm.Pcm16bit ||
                    record.ChannelCount != 1 || track.ChannelCount != channels ||
                    record.SampleRate != rate || track.SampleRate != rate)
                    throw new InvalidOperationException("Android did not open the requested PCM16 format.");

                // A successful output preference says nothing about the input.
                if (!record.SetPreferredDevice(input))
                    throw new InvalidOperationException($"Android rejected microphone {Name(input)}.");
                if (output != null && !track.SetPreferredDevice(output))
                    throw new InvalidOperationException($"Android rejected output {Name(output)}.");
                track.RoutingChanged += RoutingChanged;
                record.RoutingChanged += RoutingChanged;
                Tune(track, 2 * block);
                track.Play();
                record.StartRecording();
                if (record.RecordingState != RecordState.Recording || track.PlayState != PlayState.Playing)
                    throw new InvalidOperationException("Could not start microphone or audio output.");

                var pcm = new TalkForwardPcm(block, channels, rate);
                // The short[] JNI overloads marshal entire arrays for each call.
                // Reuse a direct, native-endian transfer buffer on this one thread.
                // AudioRecord leaves position unchanged. AudioTrack advances it.
                using var buffer = ByteBuffer.AllocateDirect(block * channels * sizeof(short))
                    ?? throw new InvalidOperationException("Could not allocate the audio buffer.");
                IntPtr address = buffer.GetDirectBufferAddress();
                if (address == IntPtr.Zero) throw new InvalidOperationException("No direct audio buffer.");
                int Read()
                {
                    int bytes = record.Read(buffer, block * sizeof(short), (int)AudioRecordReadOptions.NonBlocking);
                    int n = TalkForwardPcm.SampleCount(bytes, block, 1);
                    if (n > 0) Marshal.Copy(address, pcm.Input, 0, n);
                    return n;
                }
                int Write(short[] samples, int offset, int count)
                {
                    Marshal.Copy(samples, offset, address, count);
                    int bytes = track.Write(buffer, count * sizeof(short), WriteMode.NonBlocking);
                    buffer.Rewind();
                    return TalkForwardPcm.SampleCount(bytes, count, channels);
                }

                var sink = VerifyStart(record, track, input.Id, output?.Id, block, Read, Write);
                if (cancelled || sink == null) return;
                if (IsHeadphoneOutput(sink)) pcm.EnableHeadphoneGain();
                int effective = Tune(track, 2 * block);
                float slider = gainDb();
                Log.Info(Tag, $"Ready input={Name(record.RoutedDevice)} output={Name(sink)} " +
                    $"source={source} mode={track.PerformanceMode} rate={rate} block={block} " +
                    $"inputCapacity={record.BufferSizeInFrames} outputLimit={effective} channels={channels} " +
                    $"slider={slider} gainDb={pcm.RequestedGainDb(slider)} {MediaLevel(manager, sink)}");
                live = true;
                Report(null, pcm.Headphones);
                Pump(record, track, pcm, input.Id, sink.Id, rate, effective, Read, Write);
            }
            finally
            {
                // Pause + flush drops pending speech. Stop alone drains it.
                try { track.Pause(); track.Flush(); }
                catch (Exception ex) { Log.Warn(Tag, ex.Message); }
                try
                {
                    record.RoutingChanged -= RoutingChanged;
                    if (record.RecordingState == RecordState.Recording) record.Stop();
                }
                finally { record.Release(); }
            }
        }
        finally
        {
            try { track.RoutingChanged -= RoutingChanged; }
            finally { track.Release(); }
        }
    }

    private AudioDeviceInfo? VerifyStart(AudioRecord record, AudioTrack track, int inputId, int? outputId, int block,
        Func<int> read, Func<short[], int, int, int> write)
    {
        // Preferences are requests. Only route silence until both endpoints
        // are active and verified. Discard pre-route capture, including any
        // samples recorded from Android's initial default device.
        var silence = new short[block * channels];
        bool primed = false;
        long deadline = Environment.TickCount64 + 1200;
        while (!cancelled)
        {
            primed |= write(silence, 0, silence.Length) > 0;
            // This check handles earlier notifications. Keep later ones pending.
            Interlocked.Exchange(ref routeChanged, 0);
            var mic = record.RoutedDevice;
            var sink = GetOutput(track, out bool mirrored);
            if (mirrored) throw new InvalidOperationException("Talk-forward requires one output device.");
            bool ready = TalkForwardRoutesMatch(mic, sink, inputId, outputId);
            bool captured = false;
            for (int i = 0; i < 32 && read() > 0; i++) captured = true;
            if (ready && primed && captured) return sink;
            if (Environment.TickCount64 >= deadline)
                throw new InvalidOperationException($"Could not verify talk-forward routes. Actual microphone: {Name(mic)}. Output: {Name(sink)}.");
            Thread.Sleep(4);
        }
        return null;
    }

    private void Pump(AudioRecord record, AudioTrack track, TalkForwardPcm pcm, int inputId, int outputId,
        int rate, int effective, Func<int> read, Func<short[], int, int, int> write)
    {
        int block = pcm.Input.Length;
        int underruns = track.UnderrunCount;
        int initialUnderruns = underruns;
        long lastRead = Environment.TickCount64, lastWrite = lastRead;
        long nextCheck = lastRead + 200, nextGrowth = lastRead + 250;
        long maxReadGap = 0;
        // Routing, logging and UI startup can consume the initial silent lead.
        // Refill any free space before forwarding the first mic samples.
        pcm.PrimeOutput(write);

        while (!cancelled)
        {
            long now = Environment.TickCount64;
            if (Interlocked.Exchange(ref routeChanged, 0) != 0 || now >= nextCheck)
            {
                var output = GetOutput(track, out bool mirrored);
                if (mirrored || !TalkForwardRoutesMatch(record.RoutedDevice, output, inputId, outputId))
                    throw new InvalidOperationException("Talk-forward stopped because the microphone or output changed.");
                nextCheck = now + 200;

                int current = track.UnderrunCount;
                if (current > underruns && now >= nextGrowth && effective < rate / 25)
                {
                    // The counter is retrospective. The track may already have
                    // recovered, so don't splice silence into live speech.
                    effective = Tune(track, Math.Min(effective + block, rate / 25));
                    Log.Warn(Tag, $"Underruns={current - initialUnderruns} outputLimit={effective}");
                    nextGrowth = now + 500;
                }
                underruns = current;
            }

            // Always service capture even when USB is temporarily full. This
            // bounds backlog when the microphone and DAC clocks drift apart.
            int n = read();
            if (n != 0)
            {
                pcm.Capture(n, gainDb());
                maxReadGap = Math.Max(maxReadGap, now - lastRead);
                lastRead = now;
            }
            if (cancelled) break;
            int sent = pcm.Write(write);
            if (sent > 0) lastWrite = now;
            if (now - lastRead > 1000 || now - lastWrite > 1000)
                throw new InvalidOperationException("Talk-forward audio stopped flowing.");
            if (n == 0 && sent == 0) Thread.Sleep(1);
        }
        Log.Info(Tag, $"Stopped underruns={track.UnderrunCount - initialUnderruns} droppedFrames={pcm.DroppedFrames} " +
            $"outputLimit={effective} maxReadGapMs={maxReadGap} gainDb={pcm.RequestedGainDb(gainDb())} " +
            $"inputPeakDbfs={TalkForwardPcm.PeakDbfs(pcm.InputPeak)} outputPeakDbfs={TalkForwardPcm.PeakDbfs(pcm.OutputPeak)} " +
            $"overCeilingFrames={pcm.OverCeilingFrames} inputRmsP90Dbfs={pcm.InputLevel.P90Dbfs()} " +
            $"outputRmsP90Dbfs={pcm.OutputLevel.P90Dbfs()} " +
            FormattableString.Invariant($"limitedPct={pcm.LimitedPercent:F2}"));
    }
}
