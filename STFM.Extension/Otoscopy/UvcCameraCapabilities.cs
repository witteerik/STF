// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace STFM.Extension.Otoscopy;

internal sealed record UvcCameraMode(int InterfaceNumber, string Format, int Width, int Height,
    uint DefaultInterval100Ns, IReadOnlyList<uint> Intervals100Ns,
    uint MinimumInterval100Ns, uint MaximumInterval100Ns, uint IntervalStep100Ns)
{
    public bool CanCapture => Format is "MJPEG" or "YUY2";

    // Keep requests within what the pinned native bridge (2026.11.5) enumerates.
    // Otherwise its second selection pass can silently choose a faster mode.
    public IEnumerable<uint> CandidateIntervals(uint minimumInterval)
    {
        if (Intervals100Ns.Count > 0)
            return Intervals100Ns.Where(value => value >= minimumInterval && value <= 10_000_000);
        if (MinimumInterval100Ns == 0 || MaximumInterval100Ns < MinimumInterval100Ns)
            return [];
        // The native enumerator exposes just the fastest whole-fps candidate of
        // a continuous range. A slower point may be legal UVC, but cannot be
        // selected through this SDK version. Retain the range for diagnostics.
        uint fps = 10_000_000 / MinimumInterval100Ns;
        if (fps == 0)
            return [];
        uint interval = 10_000_000 / fps;
        return interval >= minimumInterval && interval <= MaximumInterval100Ns &&
            (IntervalStep100Ns == 0 || (interval - MinimumInterval100Ns) % IntervalStep100Ns == 0)
            ? [interval] : [];
    }
}

internal sealed record UvcCameraSelection(UvcCameraMode Mode, uint Interval100Ns, double? PayloadBudgetBytesPerSecond)
{
    public double FramesPerSecond => 10_000_000d / Interval100Ns;
    public string Describe() => FormattableString.Invariant(
        $"{Mode.Width}x{Mode.Height} @ {FramesPerSecond:0.######} fps {Mode.Format}; interval {Interval100Ns} x 100 ns") +
        (PayloadBudgetBytesPerSecond is { } budget
            ? FormattableString.Invariant($"; estimated raw payload {Mode.Width * (double)Mode.Height * 2 * FramesPerSecond / 1_000_000:0.###} MB/s, compatibility budget {budget / 1_000_000:0.###} MB/s")
            : "");
}

/// <summary>
/// Reads USB/UVC descriptors without a native stream probe. No Android or SDK
/// dependencies: malformed descriptors and mode selection can be tested off-device.
/// </summary>
internal sealed class UvcCameraCapabilities
{
    private readonly List<UvcCameraMode> modes = [];
    private readonly List<string> warnings = [];
    private readonly Dictionary<int, int> streamEndpoints = [];
    private readonly Dictionary<(int Interface, int Address), Endpoint> endpoints = [];
    private int? firstStreamingInterface;
    public IReadOnlyList<UvcCameraMode> Modes => modes;
    public bool HasSupportedFormat => modes.Any(mode => mode.InterfaceNumber == firstStreamingInterface && mode.CanCapture);

    private sealed class Endpoint
    {
        public double HighSpeedBytesPerSecond;
        public bool Bulk;
        public bool SuperSpeed;
    }

    public static UvcCameraCapabilities Parse(byte[] descriptors)
    {
        ArgumentNullException.ThrowIfNull(descriptors);
        var result = new UvcCameraCapabilities();
        int interfaceNumber = -1;
        int configurations = 0;
        bool streaming = false;
        string? format = null;
        byte expectedFrameType = 0;
        Endpoint? lastEndpoint = null;
        for (int offset = 0; offset < descriptors.Length;)
        {
            int length = descriptors[offset];
            if (length < 2 || length > descriptors.Length - offset)
            {
                result.warnings.Add($"Truncated/invalid descriptor at byte {offset}; remaining descriptors ignored.");
                break;
            }
            var data = descriptors.AsSpan(offset, length);
            offset += length;
            int type = data[1];
            if (type != 0x30)
                lastEndpoint = null;
            if (type == 2)
            {
                // libuvc uses the first configuration. Do not mix identical
                // interface numbers from different configurations into one mode list.
                if (++configurations > 1)
                {
                    result.warnings.Add("Additional USB configurations were not used for mode selection.");
                    break;
                }
                streaming = false;
                format = null;
            }
            else if (type == 4)
            {
                streaming = length >= 9 && data[5] == 14 && data[6] == 2;
                interfaceNumber = length >= 9 ? data[2] : -1;
                if (streaming)
                    result.firstStreamingInterface ??= interfaceNumber;
                format = null;
                expectedFrameType = 0;
            }
            else if (streaming && type == 5 && length >= 7 && (data[2] & 0x80) != 0)
            {
                var key = (interfaceNumber, (int)data[2]);
                if (!result.endpoints.TryGetValue(key, out var endpoint))
                    result.endpoints[key] = endpoint = new Endpoint();
                int transferType = data[3] & 3;
                endpoint.Bulk |= transferType == 2;
                ushort packet = BinaryPrimitives.ReadUInt16LittleEndian(data[4..]);
                int transactions = 1 + ((packet >> 11) & 3);
                if (transferType == 1 && data[6] is >= 1 and <= 16 && transactions <= 3 && (packet & 0x7ff) <= 1024)
                {
                    double capacity = (packet & 0x7ff) * transactions * 8000d / (1 << (data[6] - 1));
                    endpoint.HighSpeedBytesPerSecond = Math.Max(endpoint.HighSpeedBytesPerSecond, capacity);
                }
                lastEndpoint = endpoint;
            }
            else if (type == 0x30 && length >= 6 && lastEndpoint is not null)
            {
                // A SuperSpeed companion changes capacity calculation. Do not
                // apply the USB 2.0 estimate to such an endpoint.
                lastEndpoint.SuperSpeed = true;
                lastEndpoint = null;
            }
            else if (streaming && type == 0x24 && length >= 3)
            {
                switch (data[2])
                {
                    case 1 when length >= 13: // VS_INPUT_HEADER
                        result.streamEndpoints[interfaceNumber] = data[6];
                        break;
                    case 4: // VS_FORMAT_UNCOMPRESSED
                    case 0x10: // VS_FORMAT_FRAME_BASED (diagnostic only)
                        format = null;
                        expectedFrameType = data[2] == 4 ? (byte)5 : (byte)0x11;
                        if (length >= 27)
                        {
                            var guid = new Guid(data.Slice(5, 16));
                            // Match the complete standard GUID and packing, not just
                            // its printable FOURCC. The pinned bridge accepts YUY2/16bpp.
                            format = data[2] == 4 && data[21] == 16 &&
                                guid == new Guid("32595559-0000-0010-8000-00aa00389b71")
                                ? "YUY2" : $"{guid:D} ({data[21]} bpp; unsupported)";
                        }
                        break;
                    case 6: // VS_FORMAT_MJPEG
                        format = length >= 11 ? "MJPEG" : null;
                        expectedFrameType = 7;
                        break;
                    case 5:
                    case 7:
                    case 0x11:
                        if (format is not null && data[2] == expectedFrameType)
                            result.ReadFrame(interfaceNumber, format, data);
                        break;
                    case 0x0a: // Other format descriptors must not inherit MJPEG/YUY2.
                    case 0x0c:
                    case 0x12:
                    case 0x13:
                    case 0x15:
                    case 0x16:
                    case 0x18:
                        format = null;
                        expectedFrameType = 0;
                        result.warnings.Add($"Unsupported UVC format descriptor 0x{data[2]:X2} on interface {interfaceNumber}.");
                        break;
                }
            }
        }
        return result;
    }

    private void ReadFrame(int interfaceNumber, string format, ReadOnlySpan<byte> data)
    {
        if (data.Length < 26)
        {
            warnings.Add("Truncated video frame descriptor ignored.");
            return;
        }
        int width = BinaryPrimitives.ReadUInt16LittleEndian(data[5..]);
        int height = BinaryPrimitives.ReadUInt16LittleEndian(data[7..]);
        bool frameBased = data[2] == 0x11;
        uint defaultInterval = BinaryPrimitives.ReadUInt32LittleEndian(data[(frameBased ? 17 : 21)..]);
        int count = data[frameBased ? 21 : 25];
        if (width == 0 || height == 0 || data.Length < 26 + (count == 0 ? 12 : count * 4))
        {
            warnings.Add("Invalid size or truncated frame intervals ignored.");
            return;
        }
        var intervals = new List<uint>();
        uint min = 0, max = 0, step = 0;
        if (count > 0)
        {
            for (int index = 0; index < count; index++)
            {
                uint interval = BinaryPrimitives.ReadUInt32LittleEndian(data[(26 + index * 4)..]);
                if (interval > 0)
                    intervals.Add(interval);
            }
            if (intervals.Count == 0)
                return;
        }
        else
        {
            min = BinaryPrimitives.ReadUInt32LittleEndian(data[26..]);
            max = BinaryPrimitives.ReadUInt32LittleEndian(data[30..]);
            step = BinaryPrimitives.ReadUInt32LittleEndian(data[34..]);
            if (min == 0 || max < min || (step == 0 && min != max))
            {
                warnings.Add("Invalid continuous frame interval range ignored.");
                return;
            }
        }
        modes.Add(new UvcCameraMode(interfaceNumber, format, width, height, defaultInterval,
            intervals.Distinct().Order().ToArray(), min, max, step));
    }

    private double? PayloadBudget(int interfaceNumber)
    {
        Endpoint? endpoint = null;
        if (streamEndpoints.TryGetValue(interfaceNumber, out var address))
            endpoints.TryGetValue((interfaceNumber, address), out endpoint);
        else
        {
            var matches = endpoints.Where(item => item.Key.Interface == interfaceNumber).ToArray();
            if (matches.Length == 1)
                endpoint = matches[0].Value;
        }
        return endpoint is { Bulk: false, SuperSpeed: false, HighSpeedBytesPerSecond: > 0 }
            ? endpoint.HighSpeedBytesPerSecond * 0.9 : null;
    }

    public UvcCameraSelection? Select()
    {
        var candidates = new List<UvcCameraSelection>();
        // The pinned native bridge enumerates the first streaming interface;
        // settings cannot request a different one. Keep other interfaces visible
        // in diagnostics without asking the SDK for a mode it cannot select.
        foreach (var mode in modes.Where(mode => mode.InterfaceNumber == firstStreamingInterface && mode.CanCapture))
        {
            double? budget = mode.Format == "YUY2" ? PayloadBudget(mode.InterfaceNumber) : null;
            double requiredInterval = budget is { } limit
                ? Math.Ceiling(mode.Width * (double)mode.Height * 2 * 10_000_000 / limit) : 1;
            if (requiredInterval > uint.MaxValue)
                continue;
            foreach (var interval in mode.CandidateIntervals((uint)requiredInterval))
                candidates.Add(new UvcCameraSelection(mode, interval, budget));
        }
        // Full image size takes precedence over frame rate. A slower advertised
        // 720x720 mode therefore wins over a faster, lower-resolution mode.
        return candidates.OrderBy(item => Math.Abs((long)item.Mode.Width * item.Mode.Height - 1280L * 720))
            .ThenBy(item => item.Mode.Format == "MJPEG" ? 0 : 1)
            .ThenBy(item => Math.Abs(item.FramesPerSecond - 30))
            .ThenBy(item => item.Mode.InterfaceNumber)
            .FirstOrDefault();
    }

    public string Describe()
    {
        static string Fps(uint interval) => interval == 0 ? "unspecified" :
            (10_000_000d / interval).ToString("0.######", CultureInfo.InvariantCulture);
        var text = new StringBuilder("Advertised USB video modes (not measured output):\n");
        text.AppendLine($"SDK capture interface: {firstStreamingInterface?.ToString(CultureInfo.InvariantCulture) ?? "none"} (first video streaming interface).");
        foreach (var mode in modes)
        {
            string rates = mode.Intervals100Ns.Count > 0
                ? string.Join(", ", mode.Intervals100Ns.Select(value => $"{Fps(value)} fps [{value}]"))
                : $"continuous intervals {mode.MinimumInterval100Ns}..{mode.MaximumInterval100Ns}, step {mode.IntervalStep100Ns}";
            text.AppendLine($"IF {mode.InterfaceNumber}: {mode.Width}x{mode.Height} {mode.Format}; {rates}; default {Fps(mode.DefaultInterval100Ns)} fps [{mode.DefaultInterval100Ns}]");
        }
        if (modes.Count == 0)
            text.AppendLine("No parseable video frame descriptors.");
        foreach (var item in endpoints.OrderBy(item => item.Key.Interface).ThenBy(item => item.Key.Address))
            text.AppendLine(FormattableString.Invariant(
                $"IF {item.Key.Interface}, endpoint 0x{item.Key.Address:X2}: bulk={item.Value.Bulk}, SuperSpeed companion={item.Value.SuperSpeed}, high-speed isochronous capacity estimate={item.Value.HighSpeedBytesPerSecond / 1_000_000:0.###} MB/s"));
        text.AppendLine("Intervals are in 100 ns units. Raw YUY2 selection reserves 10% of estimated high-speed isochronous capacity for overhead. Link speed/shared-bus availability are not measured; no such budget is applied to bulk or SuperSpeed endpoints.");
        text.AppendLine("Pinned SDK limitations: only MJPEG/YUY2 on the first video streaming interface; no rates below 1 fps. For continuous ranges the native bridge exposes only its fastest whole-fps candidate, if it lies on the advertised grid.");
        foreach (var warning in warnings)
            text.AppendLine("Descriptor note: " + warning);
        return text.ToString().TrimEnd();
    }
}
