using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace StfUsbAudioProbe.Services;

// Every call is made under UsbProbeService's lifecycle gate. In particular,
// du_status and du_stop must never race on a native pointer.
internal static class NativeUsb
{
    private const string Library = "dualusb";

    [DllImport(Library, EntryPoint = "du_version", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr VersionNative();

    [DllImport(Library, EntryPoint = "du_gain_api_version", CallingConvention = CallingConvention.Cdecl)]
    private static extern int GainApiVersionNative();

    [DllImport(Library, EntryPoint = "du_probe", CallingConvention = CallingConvention.Cdecl)]
    private static extern int ProbeNative(int fd, [Out] byte[] json, int capacity);

    [DllImport(Library, EntryPoint = "du_start_with_gain", CallingConvention = CallingConvention.Cdecl)]
    private static extern int StartNative(int fd, int rate, int frequency, double dbfs,
        int channelMask, int durationMs, int controlHardwareGain, double hardwareDb,
        out IntPtr handle, [Out] byte[] error, int capacity);

    [DllImport(Library, EntryPoint = "du_status", CallingConvention = CallingConvention.Cdecl)]
    private static extern int StatusNative(IntPtr handle, [Out] byte[] json, int capacity);

    [DllImport(Library, EntryPoint = "du_stop", CallingConvention = CallingConvention.Cdecl)]
    private static extern void StopNative(IntPtr handle);

    [DllImport(Library, EntryPoint = "du_finish", CallingConvention = CallingConvention.Cdecl)]
    private static extern int FinishNative(IntPtr handle, [Out] byte[] json, int capacity);

    // A read-only native call that needs no USB descriptor or device permission.
    // Keep it out of app construction so a loader error can be shown and shared.
    internal static void VerifyLibraryLoaded()
    {
        if (VersionNative() == IntPtr.Zero)
            throw new InvalidOperationException("The native USB library returned an invalid version pointer.");
        if (GainApiVersionNative() != 1)
            throw new InvalidOperationException("The packaged USB native library does not support this probe's hardware-gain diagnostics. " +
                "Run Native/build-native.ps1 (or build-native.sh), then rebuild and reinstall StfUsbAudioProbe.");
    }

    internal static string Probe(int fd)
    {
        var buffer = new byte[65536];
        int code = ProbeNative(fd, buffer, buffer.Length);
        string text = Decode(buffer);
        if (code != 0)
            throw new IOException($"USB descriptor probe failed ({code}): {text}");
        using var parsed = JsonDocument.Parse(text);
        if (parsed.RootElement.TryGetProperty("ok", out var ok) && !ok.GetBoolean())
            throw new IOException($"USB descriptor probe rejected this device: {text}");
        return text;
    }

    internal static IntPtr Start(int fd, int frequency, double level, int mask, int durationMs,
        bool controlHardwareGain)
    {
        var error = new byte[4096];
        int code = StartNative(fd, 48000, frequency, level, mask, durationMs,
            controlHardwareGain ? 1 : 0, 0.0,
            out var handle, error, error.Length);
        if (code != 0 || handle == IntPtr.Zero)
        {
            // A failed native start normally returns no handle. Be defensive if
            // a future backend returns a partially constructed, stoppable one.
            if (handle != IntPtr.Zero)
                StopNative(handle);
            throw new IOException($"Native USB start failed ({code}): {Decode(error)}");
        }
        return handle;
    }

    internal static NativeSnapshot GetStatus(IntPtr handle)
    {
        var buffer = new byte[16384];
        int code = StatusNative(handle, buffer, buffer.Length);
        string text = Decode(buffer);
        if (code != 0)
            throw new IOException($"Native USB status failed ({code}): {text}");
        return ParseStatus(text);
    }

    // Consumes handle on every native return, including errors and a short
    // output buffer. The caller must never poll or free this pointer again.
    internal static NativeSnapshot Finish(IntPtr handle)
    {
        if (handle == IntPtr.Zero)
            throw new ArgumentException("No native stream to finish.", nameof(handle));
        var buffer = new byte[16384];
        int code;
        try
        {
            code = FinishNative(handle, buffer, buffer.Length);
        }
        catch (EntryPointNotFoundException)
        {
            // The newer function was never entered, so this is the one case
            // where the older emergency function may safely consume handle.
            StopNative(handle);
            throw new InvalidOperationException("The packaged USB native library is outdated. Rebuild the native library and reinstall the application.");
        }
        string text = Decode(buffer);
        if (code != 0)
            throw new IOException($"Native USB cleanup completed but its report failed ({code}): {text}");
        return ParseStatus(text);
    }

    private static NativeSnapshot ParseStatus(string text)
    {
        using var parsed = JsonDocument.Parse(text);
        var root = parsed.RootElement;
        return new NativeSnapshot(text, Text(root, "state"), Text(root, "error"),
            Number(root, "elapsed_ms"), Number(root, "frames_submitted"),
            Number(root, "packets_completed"), Number(root, "packet_errors"),
            Number(root, "feedback_updates"), Real(root, "feedback_hz"),
            Text(root, "cleanup_warning"), HardwareAtStart(root), HardwareRestoration(root));
    }

    private static string HardwareAtStart(JsonElement root)
    {
        if (!root.TryGetProperty("hardware", out var hardware) || hardware.ValueKind != JsonValueKind.Object)
            return "Hardware readback unavailable; see the report.";
        string original = HardwareControls(hardware, applied: false);
        string display = Text(hardware, "mode") == "controlled"
            ? $"Before change: {original}. Applied: {HardwareControls(hardware, applied: true)}; " +
                (Toggle(hardware, "verified") == true ? "verified at setup." : "setup verification not confirmed.")
            : $"Inherited: {original}.";
        if (!string.IsNullOrEmpty(Text(hardware, "read_error")))
            display += " Some hardware controls could not be read; see the report.";
        return display;
    }

    private static string HardwareControls(JsonElement hardware, bool applied)
    {
        if (!hardware.TryGetProperty("controls", out var controls) || controls.ValueKind != JsonValueKind.Array)
            return "controls unavailable";
        var channels = new SortedDictionary<int, List<string>>();
        foreach (var control in controls.EnumerateArray())
        {
            if (control.ValueKind != JsonValueKind.Object)
                continue;
            string kind = Text(control, "kind");
            string detail;
            if (kind == "mute")
            {
                detail = "mute " + (Toggle(control, applied ? "applied_mute" : "original_mute") switch
                {
                    true => "on",
                    false => "off",
                    _ => "unavailable"
                });
            }
            else if (kind == "volume")
            {
                detail = "volume " + (!applied && Toggle(control, "original_silent") == true
                    ? "silent"
                    : Db(control, applied ? "applied_db" : "original_db"));
            }
            else
                continue;
            int channel = (int)Number(control, "channel");
            if (!channels.TryGetValue(channel, out var values))
                channels[channel] = values = new List<string>();
            values.Add(detail);
        }
        if (channels.Count == 0)
            return "controls unavailable";
        return string.Join("; ", channels.Select(channel =>
            $"{ChannelName(channel.Key)}: {string.Join(", ", channel.Value)}"));
    }

    private static string HardwareRestoration(JsonElement root)
    {
        if (!root.TryGetProperty("hardware", out var hardware) || hardware.ValueKind != JsonValueKind.Object)
            return "Hardware restoration status unavailable; see the report.";
        if (Text(hardware, "mode") == "inherited")
            return "Hardware gain and mute were left unchanged.";
        if (Toggle(hardware, "restore_attempted") != true)
            return "Hardware restoration was not reported; see the report.";
        return Toggle(hardware, "restore_succeeded") == true
            ? "Original hardware settings restored."
            : "Hardware restoration was not confirmed; see the report.";
    }

    private static string ChannelName(int channel) => channel switch
    {
        0 => "master",
        1 => "left",
        2 => "right",
        _ => $"channel {channel}"
    };

    private static string Db(JsonElement root, string name) =>
        root.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.Number &&
        value.TryGetDouble(out double result) && double.IsFinite(result)
            ? result.ToString("0.##", CultureInfo.InvariantCulture) + " dB" : "unavailable";

    private static bool? Toggle(JsonElement root, string name)
    {
        if (!root.TryGetProperty(name, out var value))
            return null;
        if (value.ValueKind is JsonValueKind.True or JsonValueKind.False)
            return value.GetBoolean();
        if (value.ValueKind == JsonValueKind.Number && value.TryGetInt32(out int number) && number is 0 or 1)
            return number == 1;
        return null;
    }

    private static string Decode(byte[] buffer)
    {
        int count = Array.IndexOf(buffer, (byte)0);
        return Encoding.UTF8.GetString(buffer, 0, count < 0 ? buffer.Length : count);
    }

    private static string Text(JsonElement root, string name) =>
        root.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
            ? value.GetString() ?? "" : "";
    private static long Number(JsonElement root, string name) =>
        root.TryGetProperty(name, out var value) && value.TryGetInt64(out long result) ? result : 0;
    private static double Real(JsonElement root, string name) =>
        root.TryGetProperty(name, out var value) && value.TryGetDouble(out double result) ? result : 0;
}

internal sealed record NativeSnapshot(string Json, string State, string Error,
    long ElapsedMs, long FramesSubmitted, long PacketsCompleted, long PacketErrors,
    long FeedbackUpdates, double FeedbackHz, string CleanupWarning,
    string HardwareAtStart, string HardwareRestoration)
{
    public bool Failed => State == "error" || !string.IsNullOrEmpty(Error) || PacketErrors > 0;
    public bool Finished => State == "completed";
    public string Display => $"{State} · {ElapsedMs / 1000.0:F1} s · {PacketsCompleted:N0} packets · " +
        $"{FeedbackUpdates:N0} feedback updates · {FeedbackHz:F2} Hz · {PacketErrors} errors";
}
