// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using System.Runtime.InteropServices;
using System.Text;

namespace STFM;

internal static class UsbAudioNative
{
    private const string Library = "stfusb";
    internal enum StreamState { Paused, Playing, Draining, Error, Stopped }

    // Must match Native/stfusb.h. This is a fixed-width 112-byte C ABI,
    // independent of C long size or JSON serialization/reflection support.
    [StructLayout(LayoutKind.Sequential)]
    internal struct Stats
    {
        internal int AbiVersion, StructBytes;
        internal StreamState State;
        internal int Rate, CapacityFrames, QueuedFrames, MinimumPrimeFrames, Reserved;
        internal ulong AcceptedFrames, SubmittedFrames, CompletedFrames, Underruns,
            PacketErrors, FeedbackUpdates, FeedbackRejected, Generation, SampledAtNs;
        internal double FeedbackHz;
    }

    [DllImport(Library, EntryPoint = "stfusb_probe", CallingConvention = CallingConvention.Cdecl)]
    private static extern int ProbeNative(int fd, int rate, [Out] byte[] json, int capacity);
    [DllImport(Library, EntryPoint = "stfusb_open", CallingConvention = CallingConvention.Cdecl)]
    private static extern int OpenNative(int fd, int rate, int frames, double hardwareVolumeDb,
        out IntPtr handle, [Out] byte[] error, int capacity);
    [DllImport(Library, EntryPoint = "stfusb_write", CallingConvention = CallingConvention.Cdecl)]
    private static extern int WriteNative(IntPtr handle, [In] float[] stereo, int frames);
    [DllImport(Library, EntryPoint = "stfusb_play", CallingConvention = CallingConvention.Cdecl)]
    private static extern int PlayNative(IntPtr handle);
    [DllImport(Library, EntryPoint = "stfusb_drain", CallingConvention = CallingConvention.Cdecl)]
    private static extern int DrainNative(IntPtr handle, int timeoutMs);
    [DllImport(Library, EntryPoint = "stfusb_pause_flush", CallingConvention = CallingConvention.Cdecl)]
    private static extern int FlushNative(IntPtr handle, int timeoutMs);
    [DllImport(Library, EntryPoint = "stfusb_abort", CallingConvention = CallingConvention.Cdecl)]
    private static extern void AbortNative(IntPtr handle);
    [DllImport(Library, EntryPoint = "stfusb_get_stats", CallingConvention = CallingConvention.Cdecl)]
    private static extern int StatsNative(IntPtr handle, out Stats stats, int size);
    [DllImport(Library, EntryPoint = "stfusb_status", CallingConvention = CallingConvention.Cdecl)]
    private static extern int StatusNative(IntPtr handle, [Out] byte[] json, int capacity);
    [DllImport(Library, EntryPoint = "stfusb_close", CallingConvention = CallingConvention.Cdecl)]
    private static extern int CloseNative(IntPtr handle, [Out] byte[] json, int capacity);
    [DllImport(Library, EntryPoint = "stfusb_version", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr VersionNative();

    internal static string Version => Marshal.PtrToStringUTF8(VersionNative()) ?? "unknown";

    internal static string Probe(int fd, int rate)
    {
        byte[] buffer = new byte[65536];
        int result = ProbeNative(fd, rate, buffer, buffer.Length);
        string json = Decode(buffer);
        if (result != 0) throw new IOException($"USB descriptor probe rejected {rate} Hz ({result}): {json}");
        return json;
    }

    internal static IntPtr Open(int fd, int rate, int capacityFrames, double volumeDb)
    {
        byte[] error = new byte[4096];
        int result = OpenNative(fd, rate, capacityFrames, volumeDb, out IntPtr handle, error, error.Length);
        if (result != 0 || handle == IntPtr.Zero)
            throw new IOException($"Direct USB open failed ({result}): {Decode(error)}");
        return handle;
    }

    // Serializes lifetime operations around a single native handle. Abort is
    // permitted from the UI/detach thread; Close never races with any P/Invoke.
    internal sealed class Session(string label, IntPtr opened)
    {
        private readonly object gate = new();
        private IntPtr handle = opened;
        internal string Label { get; } = label;
        internal string LastJson { get; private set; } = "";

        internal int Write(float[] stereo, int frames)
        {
            lock (gate)
            {
                EnsureOpen();
                int result = WriteNative(handle, stereo, frames);
                if (result < 0) Fail("write");
                if (result != 0 && result != frames) throw new IOException($"{Label}: incomplete atomic USB write ({result}/{frames}).");
                return result;
            }
        }

        internal void Play()
        {
            lock (gate) { EnsureOpen(); if (PlayNative(handle) != 0) Fail("play"); }
        }

        internal bool Drain()
        {
            lock (gate)
            {
                EnsureOpen();
                int result = DrainNative(handle, 0);
                if (result < 0) Fail("drain");
                return result == 0;
            }
        }

        internal void Flush()
        {
            lock (gate) { EnsureOpen(); if (FlushNative(handle, 1500) != 0) Fail("pause/flush"); }
        }

        internal Stats ReadStats()
        {
            lock (gate)
            {
                EnsureOpen();
                if (StatsNative(handle, out Stats result, Marshal.SizeOf<Stats>()) != 0) Fail("statistics");
                if (result.AbiVersion != 1 || result.StructBytes != 112)
                    throw new InvalidOperationException("The packaged stfusb native ABI is incompatible. Rebuild and reinstall the application.");
                return result;
            }
        }

        internal string Status()
        {
            lock (gate)
            {
                if (handle == IntPtr.Zero) return LastJson;
                byte[] json = new byte[16384];
                int result = StatusNative(handle, json, json.Length);
                LastJson = Decode(json);
                if (result != 0) throw new IOException($"{Label}: USB status failed ({result}): {LastJson}");
                return LastJson;
            }
        }

        internal void Abort()
        {
            lock (gate) { if (handle != IntPtr.Zero) AbortNative(handle); }
        }

        internal string Close()
        {
            lock (gate)
            {
                if (handle == IntPtr.Zero) return LastJson;
                IntPtr consumed = handle;
                handle = IntPtr.Zero; // Close consumes the pointer on EVERY return.
                byte[] json = new byte[16384];
                int result = CloseNative(consumed, json, json.Length);
                LastJson = Decode(json);
                if (result != 0) throw new IOException($"{Label}: USB cleanup report failed ({result}): {LastJson}");
                return LastJson;
            }
        }

        private void EnsureOpen()
        {
            if (handle == IntPtr.Zero) throw new ObjectDisposedException(Label);
        }

        private void Fail(string operation) => throw new IOException($"{Label}: USB {operation} failed. {Status()}");
    }

    private static string Decode(byte[] buffer)
    {
        int count = Array.IndexOf(buffer, (byte)0);
        return Encoding.UTF8.GetString(buffer, 0, count < 0 ? buffer.Length : count);
    }
}
