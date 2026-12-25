// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Content;
using Android.Media;
using Java.Nio;
using STFN.Core.Audio;
using System.Runtime.InteropServices;
using Pcm = Android.Media.Encoding;

namespace STFM;

// Talk-forward only, not a general recording implementation. Capture owns its
// AudioRecord and uses the existing STF microphone gain/limiter. The USB writer
// consumes complete mono blocks and maps them to explicit physical channels.
internal sealed class UsbMicrophoneSource
{
    private const string Tag = "STF.UsbMicrophone";
    private readonly AndroidUsbAudioPlayerSettings settings;
    private readonly int[] physicalChannels;
    private readonly int outputs;
    private readonly Func<float> gain;
    private readonly Action wake;
    private readonly Action<string> log;
    private readonly Thread worker;
    private readonly object queueGate = new();
    private readonly short[] queue;
    private int head, count;
    private long droppedFrames;
    private int routeChanged;
    private volatile bool cancelled, ready;
    private string? error;
    internal int Rate { get; }
    internal int BlockFrames { get; }
    internal bool IsReady => ready;
    internal string? Error => Volatile.Read(ref error);

    internal UsbMicrophoneSource(AndroidUsbAudioPlayerSettings settings, int[] physicalChannels,
        int outputs, int rate, Func<float> gain, Action wake, Action<string> log)
    {
        if (physicalChannels.Length == 0 || physicalChannels.Any(c => c < 1 || c > outputs) ||
            physicalChannels.Distinct().Count() != physicalChannels.Length)
            throw new ArgumentException("Talk-forward needs valid, distinct USB output channels.");
        this.settings = settings;
        this.physicalChannels = physicalChannels;
        this.outputs = outputs;
        this.gain = gain;
        this.wake = wake;
        this.log = log;
        Rate = rate;
        BlockFrames = TalkForwardPcm.BlockFrames(rate, 0); // Five milliseconds.
        queue = new short[Math.Max(rate / 20, BlockFrames * 4)];
        worker = new Thread(Run) { IsBackground = true, Name = "STF USB microphone" };
    }

    internal void Start() => worker.Start();

    internal bool Stop()
    {
        cancelled = true;
        wake();
        return !worker.IsAlive || worker == Thread.CurrentThread || worker.Join(2000);
    }

    // The USB writer never blocks inside an IAudioSampleSource.Read call.
    // This separate live-monitor queue can say "not ready" while the group
    // keeps its previously primed PCM. Invalid timing stops the monitor.
    internal bool TryRead(float[] block)
    {
        if (block.Length != BlockFrames * outputs) throw new ArgumentException("Incorrect talk-forward block.");
        lock (queueGate)
        {
            if (!ready || count < BlockFrames) return false;
            Array.Clear(block);
            for (int frame = 0; frame < BlockFrames; frame++)
            {
                float value = queue[head] / 32768f;
                head = (head + 1) % queue.Length;
                foreach (int channel in physicalChannels) block[frame * outputs + channel - 1] = value;
            }
            count -= BlockFrames;
        }
        return true;
    }

    private int Enqueue(short[] samples, int offset, int samplesCount)
    {
        lock (queueGate)
        {
            // This is the same bounded-backlog policy as existing talk-forward,
            // confined to uncalibrated live speech. Clinical PCM never drops a
            // sample. Keep the latest mic speech and report every discarded frame.
            int discard = Math.Max(0, count + samplesCount - queue.Length);
            if (discard != 0)
            {
                head = (head + discard) % queue.Length;
                count -= discard;
                droppedFrames += discard;
            }
            int tail = (head + count) % queue.Length;
            for (int i = 0; i < samplesCount; i++)
            {
                queue[tail] = samples[offset + i];
                tail = (tail + 1) % queue.Length;
            }
            count += samplesCount;
        }
        wake();
        return samplesCount;
    }

    private void Run()
    {
        try
        {
            try { Android.OS.Process.SetThreadPriority(Android.OS.ThreadPriority.Audio); }
            catch (Java.Lang.SecurityException) { }
            var manager = Android.App.Application.Context.GetSystemService(Context.AudioService) as AudioManager
                ?? throw new InvalidOperationException("Android's audio service is unavailable.");
            var input = AndroidPlaybackChecks.TalkForwardInput(manager.GetDevices(GetDevicesTargets.Inputs) ?? [],
                settings.SelectedInputDeviceName, settings.AllowDefaultInputDevice == true)
                ?? throw new IOException("No permitted microphone. Check InputDevice and AllowDefaultInputDevice.");
            if (manager.MicrophoneMute) throw new IOException("Android's microphone is muted.");
            bool live = false;
            try { Capture(manager, input, AudioSource.VoicePerformance, ref live); }
            catch (Exception ex) when (!live && !cancelled && ex is not Java.Lang.SecurityException)
            {
                log($"Microphone live preset unavailable ({ex.Message}); trying Mic.");
                Capture(manager, input, AudioSource.Mic, ref live);
            }
        }
        catch (Exception ex)
        {
            if (!cancelled)
            {
                Volatile.Write(ref error, ex.GetBaseException().Message);
                log("Talk-forward capture failed: " + ex);
                wake();
            }
        }
        finally { ready = false; }
    }

    private AudioRecord Open(AudioSource source)
    {
        int minimum = AudioRecord.GetMinBufferSize(Rate, ChannelIn.Mono, Pcm.Pcm16bit);
        if (minimum <= 0) throw new IOException($"The microphone does not support PCM16 at {Rate} Hz.");
        using var formatBuilder = new AudioFormat.Builder();
        using var format = formatBuilder.SetSampleRate(Rate)!.SetChannelMask((ChannelOut)ChannelIn.Mono)!
            .SetEncoding(Pcm.Pcm16bit)!.Build()!;
        using var builder = new AudioRecord.Builder();
        return builder.SetAudioFormat(format)!.SetAudioSource(source)!.SetPrivacySensitive(true)!
            .SetBufferSizeInBytes(Math.Max(minimum, 4 * BlockFrames * sizeof(short)))!.Build()
            ?? throw new IOException("Could not create microphone capture.");
    }

    private void RoutingChanged(object? sender, EventArgs e) => Interlocked.Exchange(ref routeChanged, 1);

    private void Capture(AudioManager manager, AudioDeviceInfo input, AudioSource source, ref bool live)
    {
        if (cancelled) return;
        using var record = Open(source);
        try
        {
            if (record.State != Android.Media.State.Initialized || record.SampleRate != Rate || record.ChannelCount != 1 ||
                record.AudioFormat != Pcm.Pcm16bit || !record.SetPreferredDevice(input))
                throw new IOException("Android rejected the requested microphone format or route.");
            var pcm = new TalkForwardPcm(BlockFrames, 1, Rate);
            using var buffer = ByteBuffer.AllocateDirect(BlockFrames * sizeof(short))
                ?? throw new IOException("Could not allocate microphone transfer memory.");
            IntPtr address = buffer.GetDirectBufferAddress();
            if (address == IntPtr.Zero) throw new IOException("No direct microphone transfer memory.");
            int Read()
            {
                int bytes = record.Read(buffer, BlockFrames * sizeof(short), (int)AudioRecordReadOptions.NonBlocking);
                int frames = TalkForwardPcm.SampleCount(bytes, BlockFrames, 1);
                if (frames > 0) Marshal.Copy(address, pcm.Input, 0, frames);
                return frames;
            }

            record.RoutingChanged += RoutingChanged;
            record.StartRecording();
            if (record.RecordingState != RecordState.Recording) throw new IOException("The microphone did not start.");
            long deadline = Environment.TickCount64 + 1500;
            while (!cancelled)
            {
                bool captured = false;
                for (int i = 0; i < 32 && Read() > 0; i++) captured = true; // Discard all pre-route capture.
                if (record.RoutedDevice?.Id == input.Id && captured) break;
                if (Environment.TickCount64 >= deadline) throw new IOException("The configured microphone route could not be verified.");
                Thread.Sleep(2);
            }
            if (cancelled) return;
            // Only the supported, explicitly selected DragonFly headphone DACs
            // receive this gain policy; there is no tablet-speaker fallback.
            pcm.EnableHeadphoneGain();
            live = ready = true;
            wake();
            log($"Talk-forward mic={input.ProductName}+{input.Type} id={input.Id}; preset={source}; " +
                $"rate={Rate}; block={BlockFrames}; USB channels={string.Join(",", physicalChannels)}; " +
                $"gainDb={pcm.RequestedGainDb(gain()):F1}; live speech is not a calibrated stimulus.");
            long lastRead = Environment.TickCount64, nextCheck = lastRead;
            while (!cancelled)
            {
                long now = Environment.TickCount64;
                if (Interlocked.Exchange(ref routeChanged, 0) != 0 || now >= nextCheck)
                {
                    if (record.RoutedDevice?.Id != input.Id || manager.MicrophoneMute)
                        throw new IOException("Talk-forward stopped because the microphone route or mute state changed.");
                    nextCheck = now + 200;
                }
                int frames = Read();
                if (frames != 0)
                {
                    pcm.Capture(frames, gain());
                    while (pcm.Write(Enqueue) > 0) { }
                    lastRead = now;
                }
                else if (now - lastRead > 1000) throw new IOException("The microphone stopped delivering samples.");
                else Thread.Sleep(1);
            }
            log($"Talk-forward stopped: microphoneFramesDiscarded={droppedFrames + pcm.DroppedFrames}; " +
                $"inputPeakDbfs={TalkForwardPcm.PeakDbfs(pcm.InputPeak)}; outputPeakDbfs={TalkForwardPcm.PeakDbfs(pcm.OutputPeak)}; " +
                $"limitedPercent={pcm.LimitedPercent:F2}; inputRmsP90Dbfs={pcm.InputLevel.P90Dbfs()}; outputRmsP90Dbfs={pcm.OutputLevel.P90Dbfs()}.");
        }
        finally
        {
            ready = false;
            record.RoutingChanged -= RoutingChanged;
            try { if (record.RecordingState == RecordState.Recording) record.Stop(); }
            finally { record.Release(); }
        }
    }
}
