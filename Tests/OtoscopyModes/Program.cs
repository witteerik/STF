// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
using System.Buffers.Binary;
using STFM.Extension.Otoscopy;

var tests = new (string Name, Action Run)[]
{
    ("A square YUY2 camera keeps 720 pixels and uses an advertised lower rate", LowerRate),
    ("A fixed-rate square camera uses 650 pixels within the USB budget", LowerResolution),
    ("MJPEG retains the original square resolution and rate", Mjpeg),
    ("MJPEG is preferred over YUY2 at the same resolution", PreferMjpeg),
    ("Bulk video does not inherit the high-speed isochronous budget", Bulk),
    ("SuperSpeed video does not inherit the high-speed isochronous budget", SuperSpeed),
    ("An exact fractional interval survives selection", FractionalInterval),
    ("A lower frame rate is never invented for a discrete-only camera", NoInventedRate),
    ("Continuous modes cannot invent a slower rate the pinned bridge never exposes", ContinuousNoSlowerRate),
    ("A usable continuous mode requests the exact interval exposed by the bridge", ContinuousFastest),
    ("A continuous range rejected by native interval matching is not selected", ContinuousNativeGrid),
    ("Rates below one frame per second remain diagnostic only", SubOneFps),
    ("The largest alternate setting supplies the endpoint capacity", MaximumAlternate),
    ("A different endpoint cannot lend capacity to the video endpoint", OtherEndpoint),
    ("A different interface cannot lend capacity to the video interface", OtherInterface),
    ("Selection follows the first streaming interface in descriptor order", FirstStreamingInterface),
    ("Format state cannot leak into the next interface", ResetFormat),
    ("A vendor GUID beginning with YUY2 is not treated as standard YUY2", VendorGuid),
    ("Unsupported modes remain visible in diagnostic details", UnsupportedDiagnostics),
    ("Every truncated prefix is handled without out-of-range reads", TruncatedPrefixes),
    ("Malformed descriptor lengths and interval counts are rejected safely", MalformedDescriptors)
};

var failures = 0;
foreach (var (name, run) in tests)
{
    try { run(); Console.WriteLine($"PASS {name}"); }
    catch (Exception ex) { failures++; Console.Error.WriteLine($"FAIL {name}: {ex.Message}"); }
}
Console.WriteLine($"{tests.Length - failures}/{tests.Length} otoscopy mode checks passed.");
return failures == 0 ? 0 : 1;

static void LowerRate()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(720, 720, 416667, 416667, 500000),
        Interface(1, 1), Endpoint());
    Selected(camera, "YUY2", 720, 720, 500000);
}

static void LowerResolution()
{
    var medium = Frame(650, 650, 416667, 416667);
    medium[3] = 2;
    var small = Frame(550, 550, 416667, 416667);
    small[3] = 3;
    var camera = Parse(Interface(1), Header(), Uncompressed(frameCount: 3),
        Frame(720, 720, 416667, 416667), medium, small,
        Interface(1, 1), Endpoint());
    Selected(camera, "YUY2", 650, 650, 416667);
}

static void Mjpeg()
{
    var camera = Parse(Interface(1), Header(), MjpegFormat(), MjpegFrame(720, 720, 416667),
        Interface(1, 1), Endpoint());
    Selected(camera, "MJPEG", 720, 720, 416667);
}

static void PreferMjpeg()
{
    var camera = Parse(Interface(1), Header(formats: 2), Uncompressed(), Frame(720, 720, 500000, 500000),
        MjpegFormat(), MjpegFrame(720, 720, 416667), Interface(1, 1), Endpoint());
    Selected(camera, "MJPEG", 720, 720, 416667);
}

static void Bulk()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(720, 720, 416667, 416667),
        Endpoint(attributes: 2, packet: 512));
    Selected(camera, "YUY2", 720, 720, 416667);
}

static void SuperSpeed()
{
    // A SuperSpeed companion gives this endpoint 48,000 bytes per service interval.
    // It must not be reduced to the high-speed maximum of 3,072 bytes.
    var camera = UvcCameraCapabilities.Parse(DeviceAndConfiguration(0x0300,
        Interface(1), Header(), Uncompressed(), Frame(720, 720, 416667, 416667),
        Interface(1, 1), Endpoint(packet: 1024), new byte[] { 6, 0x30, 15, 2, 0x80, 0xBB }));
    Selected(camera, "YUY2", 720, 720, 416667);
}

static void FractionalInterval()
{
    var camera = Parse(Interface(1), Header(), MjpegFormat(), MjpegFrame(1280, 720, 333667),
        Interface(1, 1), Endpoint());
    Selected(camera, "MJPEG", 1280, 720, 333667);
}

static void NoInventedRate()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(720, 720, 416667, 416667),
        Interface(1, 1), Endpoint());
    Check(camera.Select() is null, "The sole mode exceeds the compatibility budget; no unadvertised 20/15 fps mode may be invented.");
}

static void ContinuousNoSlowerRate()
{
    const uint minimum = 333333, maximum = 1000000, step = 66667;
    var camera = Parse(Interface(1), Header(), Uncompressed(),
        ContinuousFrame(720, 720, 600001, minimum, maximum, step), Interface(1, 1), Endpoint());
    Check(camera.Select() is null, "The bridge exposes only the fastest continuous mode, which exceeds the budget; requesting a slower rate would silently become 30 fps.");
    Check(camera.Describe().Contains("continuous", StringComparison.OrdinalIgnoreCase), "Continuous ranges should remain in the diagnostic export.");
}

static void ContinuousFastest()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(),
        ContinuousFrame(550, 550, 600001, 333333, 1000000, 66667), Interface(1, 1), Endpoint());
    Selected(camera, "YUY2", 550, 550, 333333);
}

static void ContinuousNativeGrid()
{
    // The pinned bridge matches floor(10,000,000/minimum) whole fps. For 416667
    // this becomes 23 fps / interval 434782, which is not on this camera's grid.
    var camera = Parse(Interface(1), Header(), Uncompressed(),
        ContinuousFrame(550, 550, 416667, 416667, 1000000, 83333), Interface(1, 1), Endpoint());
    Check(camera.Select() is null, "A continuous mode the pinned native bridge omits must not be presented as capturable.");
}

static void SubOneFps()
{
    var camera = Parse(Interface(1), Header(), MjpegFormat(), MjpegFrame(720, 720, 20000000),
        Interface(1, 1), Endpoint());
    Check(camera.Modes.Count == 1, "A sub-1-fps mode should remain in diagnostics.");
    Check(camera.Select() is null, "The pinned native bridge drops modes whose whole-frame rate is zero.");
}

static void MaximumAlternate()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(650, 650, 416667, 416667),
        Interface(1, 1), Endpoint(packet: 1024), Interface(1, 2), Endpoint(packet: 0x1400));
    Selected(camera, "YUY2", 650, 650, 416667);
}

static void OtherEndpoint()
{
    var camera = Parse(Interface(1), Header(0x81), Uncompressed(), Frame(650, 650, 416667, 416667),
        Interface(1, 1), Endpoint(packet: 1024), Endpoint(address: 0x82, packet: 0x1400));
    Check(camera.Select() is null, "An unrelated IN endpoint must not increase the declared video endpoint's capacity.");
}

static void OtherInterface()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(650, 650, 416667, 416667),
        Interface(1, 1), Endpoint(packet: 1024), Interface(2, 1), Endpoint(packet: 0x1400));
    Check(camera.Select() is null, "An endpoint on another interface must not increase this stream's capacity.");
}

static void FirstStreamingInterface()
{
    var camera = Parse(Interface(5), Header(), Uncompressed(), Frame(550, 550, 666667, 666667),
        Interface(5, 1), Endpoint(), Interface(1), Header(), MjpegFormat(), MjpegFrame(720, 720, 416667),
        Interface(1, 1), Endpoint());
    Check(camera.Modes.Any(m => m.InterfaceNumber == 1), "Other interfaces must remain in diagnostics.");
    Selected(camera, "YUY2", 550, 550, 666667);
    Check(camera.Select()!.Mode.InterfaceNumber == 5, "The bridge uses descriptor order, not the numerically smallest interface or highest-resolution interface.");
}

static void ResetFormat()
{
    var camera = Parse(Interface(1), Header(), Uncompressed(), Frame(550, 550, 666667, 666667),
        Interface(1, 1), Endpoint(), Interface(2), Header(), Frame(1280, 720, 333333, 333333),
        Interface(2, 1), Endpoint());
    Check(camera.Modes.All(m => m.InterfaceNumber != 2), "A frame with no format on its own interface was incorrectly accepted.");
    Selected(camera, "YUY2", 550, 550, 666667);
}

static void VendorGuid()
{
    var spoof = Uncompressed();
    spoof[20] ^= 0x01; // Preserve the FourCC but change the rest of the 16-byte GUID.
    var camera = Parse(Interface(1), Header(), spoof, Frame(550, 550, 666667, 666667),
        Interface(1, 1), Endpoint());
    Check(camera.Modes.All(m => m.Format != "YUY2"), "Checking only the FourCC accepts a vendor-specific format as YUY2.");
    Check(camera.Select() is null, "A vendor-specific format must not be passed to the YUY2 decoder.");
}

static void UnsupportedDiagnostics()
{
    var camera = Parse(Interface(1), Header(), Uncompressed("NV12"), Frame(720, 720, 416667, 416667),
        Interface(1, 1), Endpoint());
    Check(camera.Select() is null, "NV12 is not supported by this VisioForge bridge.");
    Check(camera.Modes.Count == 1, "Unsupported modes should still be available for diagnostic export.");
    var description = camera.Describe();
    Check(description.Contains("720", StringComparison.Ordinal), "Diagnostics omitted the unsupported mode's dimensions.");
    Check(description.Contains(camera.Modes[0].Format, StringComparison.Ordinal), "Diagnostics omitted the unsupported format identifier.");
}

static void TruncatedPrefixes()
{
    var complete = DeviceAndConfiguration(0x0200, Interface(1), Header(), Uncompressed(),
        Frame(720, 720, 416667, 416667, 500000), Interface(1, 1), Endpoint());
    for (var length = 0; length < complete.Length; length++)
    {
        var parsed = UvcCameraCapabilities.Parse(complete[..length]);
        _ = parsed.Describe();
        var selection = parsed.Select();
        if (selection is not null)
            Check(selection.Mode.Width > 0 && selection.Mode.Height > 0 && selection.Interval100Ns > 0,
                $"Invalid selected mode at prefix length {length}.");
    }
}

static void MalformedDescriptors()
{
    foreach (var malformed in new[] { new byte[] { 0, 0x24 }, new byte[] { 1, 0x24 }, new byte[] { 255, 0x24, 5 } })
        Check(Parse(Interface(1), Header(), malformed).Select() is null, "Malformed descriptor unexpectedly yielded a mode.");

    var badFrame = Frame(550, 550, 666667, 666667);
    badFrame[25] = 255; // Claims 255 intervals while the descriptor contains one.
    var camera = Parse(Interface(1), Header(), Uncompressed(), badFrame, Interface(1, 1), Endpoint());
    Check(camera.Select() is null, "A truncated discrete interval list must not be treated as a valid mode.");

    var zeroInterval = Parse(Interface(1), Header(), Uncompressed(), Frame(550, 550, 0, 0), Interface(1, 1), Endpoint());
    Check(zeroInterval.Select() is null, "A zero interval must not be converted into a fabricated default rate.");
}

static void Selected(UvcCameraCapabilities camera, string format, int width, int height, uint interval)
{
    var selected = camera.Select() ?? throw new Exception("No supported mode selected. " + camera.Describe());
    Check(selected.Mode.Format == format, $"Expected {format}, got {selected.Mode.Format}.");
    Check(selected.Mode.Width == width && selected.Mode.Height == height,
        $"Expected {width}x{height}, got {selected.Mode.Width}x{selected.Mode.Height}.");
    Check(selected.Interval100Ns == interval, $"Expected interval {interval}, got {selected.Interval100Ns}.");
}

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

static UvcCameraCapabilities Parse(params byte[][] descriptors)
    => UvcCameraCapabilities.Parse(DeviceAndConfiguration(0x0200, descriptors));

static byte[] DeviceAndConfiguration(ushort usbVersion, params byte[][] descriptors)
{
    var device = new byte[] { 18, 1, 0, 0, 0, 0, 0, 64, 0x34, 0x12, 0x78, 0x56, 0, 1, 0, 0, 0, 1 };
    Write16(device, 2, usbVersion);
    // Keep bookkeeping consistent with the USB/UVC specification even though
    // these fields are not needed by the mode-selection logic under test.
    descriptors = descriptors.Select(d => d.ToArray()).ToArray();
    for (var index = 0; index < descriptors.Length; index++)
    {
        var current = descriptors[index];
        if (current.Length >= 9 && current[1] == 4)
            current[4] = checked((byte)descriptors.Skip(index + 1)
                .TakeWhile(d => d.Length < 2 || d[1] != 4).Count(d => d.Length >= 2 && d[1] == 5));
        if (current.Length >= 13 && current[1] == 0x24 && current[2] == 1)
        {
            var classLength = descriptors.Skip(index).TakeWhile(d => d.Length >= 2 && d[1] == 0x24).Sum(d => d.Length);
            Write16(current, 4, checked((ushort)classLength));
        }
    }
    var configuration = new byte[] { 9, 2, 0, 0, 0, 1, 0, 0x80, 250 };
    configuration[4] = checked((byte)descriptors.Where(d => d.Length >= 9 && d[1] == 4).Select(d => d[2]).Distinct().Count());
    Write16(configuration, 2, checked((ushort)(configuration.Length + descriptors.Sum(d => d.Length))));
    return device.Concat(configuration).Concat(descriptors.SelectMany(d => d)).ToArray();
}

static byte[] Interface(byte number, byte alternate = 0)
    => [9, 4, number, alternate, 1, 0x0E, 2, 0, 0];

static byte[] Header(byte endpoint = 0x81, byte formats = 1)
{
    var descriptor = new byte[13 + formats];
    descriptor[0] = checked((byte)descriptor.Length);
    descriptor[1] = 0x24;
    descriptor[2] = 1;
    descriptor[3] = formats;
    descriptor[6] = endpoint;
    descriptor[8] = 2;
    descriptor[12] = 1;
    return descriptor;
}

static byte[] Endpoint(byte address = 0x81, byte attributes = 1, ushort packet = 0x1400)
{
    var descriptor = new byte[] { 7, 5, address, attributes, 0, 0, 1 };
    Write16(descriptor, 4, packet);
    return descriptor;
}

static byte[] Uncompressed(string fourCc = "YUY2", byte frameCount = 1)
{
    var descriptor = new byte[] { 27, 0x24, 4, 1, frameCount, 0, 0, 0, 0, 0, 0, 0x10, 0, 0x80, 0, 0, 0xAA, 0, 0x38, 0x9B, 0x71, 16, 1, 0, 0, 0, 0 };
    for (var i = 0; i < 4; i++) descriptor[5 + i] = (byte)fourCc[i];
    return descriptor;
}

static byte[] MjpegFormat() => [11, 0x24, 6, 2, 1, 0, 1, 0, 0, 0, 0];

static byte[] Frame(int width, int height, uint defaultInterval, params uint[] intervals)
{
    var descriptor = new byte[26 + intervals.Length * 4];
    descriptor[0] = checked((byte)descriptor.Length);
    descriptor[1] = 0x24;
    descriptor[2] = 5;
    descriptor[3] = 1;
    Write16(descriptor, 5, checked((ushort)width));
    Write16(descriptor, 7, checked((ushort)height));
    Write32(descriptor, 17, checked((uint)(width * height * 2)));
    Write32(descriptor, 21, defaultInterval);
    descriptor[25] = checked((byte)intervals.Length);
    for (var i = 0; i < intervals.Length; i++) Write32(descriptor, 26 + i * 4, intervals[i]);
    return descriptor;
}

static byte[] MjpegFrame(int width, int height, uint interval)
{
    var descriptor = Frame(width, height, interval, interval);
    descriptor[2] = 7;
    return descriptor;
}

static byte[] ContinuousFrame(int width, int height, uint defaultInterval, uint minimum, uint maximum, uint step)
{
    var descriptor = Frame(width, height, defaultInterval, minimum, maximum, step);
    descriptor[25] = 0;
    return descriptor;
}

static void Write16(byte[] bytes, int offset, ushort value)
    => BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(offset, 2), value);

static void Write32(byte[] bytes, int offset, uint value)
    => BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(offset, 4), value);
