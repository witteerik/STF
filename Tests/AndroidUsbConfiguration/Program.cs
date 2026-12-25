// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// Portable production-parser/channel-map checks. No Android device or audio I/O.
using STFN.Core;
using STFN.Core.Audio;

int passed = 0;
void Check(bool condition, string description)
{
    if (!condition) throw new Exception(description);
    Console.WriteLine("PASS " + description);
    passed++;
}
void Reject(Action action, string description, string? expectedText = null)
{
    Exception? failure = null;
    try { action(); }
    catch (Exception ex) { failure = ex; }
    Check(failure != null && (expectedText == null || failure.ToString().Contains(expectedText, StringComparison.Ordinal)), description);
}
AndroidUsbAudioPlayerSettings Header(string outputs, params string[] extra) =>
    AndroidUsbAudioPlayerSettings.ParseHeader(new[] { "OutputDevices = " + outputs, "UsbHardwareVolumeDb = 0" }.Concat(extra));

Check((int)AudioSystemSpecification.MediaPlayerTypes.PaBased == 0 &&
      (int)AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased == 1 &&
      (int)AudioSystemSpecification.MediaPlayerTypes.Default == 2,
    "Append the new backend without changing the existing enum values");

var unique = Header("21B4:0083, 21b4:0085 // Black, then Cobalt", "BufferSize = 1024", "AllowDefaultOutputDevice = False",
    "InputDevice = SM-X230+BuiltinMic", "AllowDefaultInputDevice = False");
Check(unique.NumberOfOutputChannels == 4 && unique.NumberOfInputChannels == 0 && unique.FramesPerBuffer == 1024,
    "Two ordered DACs expose four output channels and no recording channels");
Check(unique.SelectedInputDeviceName == "SM-X230+BuiltinMic" && unique.AllowDefaultInputDevice == false,
    "Microphone selection remains separate from the direct USB output list");
Check(unique.GetSelectedOutputDeviceName() == "21b4:0083, 21b4:0085", "Preserve written DAC order and normalize model IDs");
var cobalt = new AndroidUsbDeviceIdentity("/dev/bus/usb/001/020", 0x21b4, 0x0085, physicalPort: "1-1.2");
var black = new AndroidUsbDeviceIdentity("/dev/bus/usb/001/090", 0x21b4, 0x0083, physicalPort: "1-1.1");
Check(unique.ResolveDevices(new[] { cobalt, black }).Select(device => device.ProductId).SequenceEqual(new[] { 0x0083, 0x0085 }),
    "Discovery order and device-address order cannot change logical channel order");

var four = Header("21b4:0085@port:1-1.4, 21b4:0085@port:1-1.2, 21b4:0085@port:1-1.1, 21b4:0085@port:1-1.3");
AndroidUsbDeviceIdentity[] attached = Enumerable.Range(1, 4).Select(port =>
    new AndroidUsbDeviceIdentity($"/dev/bus/usb/001/{40 - port:D3}", 0x21b4, 0x0085, physicalPort: $"1-1.{port}")).ToArray();
Check(four.ResolveDevices(attached).Select(device => device.PhysicalPort).SequenceEqual(new[] { "1-1.4", "1-1.2", "1-1.1", "1-1.3" }),
    "Four identical Cobalts bind by physical port in configuration order");
Check(four.NumberOfOutputChannels == 8 && Enumerable.Range(1, 8).Select(four.GetDeviceIndexForChannel)
    .SequenceEqual(new[] { 0, 0, 1, 1, 2, 2, 3, 3 }) && Enumerable.Range(1, 8).Select(four.GetChannelWithinDevice)
    .SequenceEqual(new[] { 1, 2, 1, 2, 1, 2, 1, 2 }), "Ordered stereo entries map to channels 1/2, 3/4, 5/6 and 7/8");
var reconnected = attached.Reverse().Select((device, index) =>
    new AndroidUsbDeviceIdentity($"/dev/bus/usb/001/{100 + index:D3}", device.VendorId, device.ProductId,
        physicalPort: device.PhysicalPort)).ToArray();
Check(four.ResolveDevices(reconnected).Select(device => device.PhysicalPort)
    .SequenceEqual(four.ResolveDevices(attached).Select(device => device.PhysicalPort)),
    "Reconnection with new Android device addresses retains the physical channel map");
var six = Header(string.Join(", ", Enumerable.Range(1, 6).Select(port => $"21b4:0085@port:1-1.{port}")));
Check(six.NumberOfOutputChannels == 12 && six.GetDeviceIndexForChannel(12) == 5 && six.GetChannelWithinDevice(12) == 2,
    "Configuration is not hard-coded to two or four DACs");

Reject(() => four.ResolveDevices(attached.Where(device => device.PhysicalPort != "1-1.4")),
    "A missing first DAC rejects the complete map instead of shifting later channels", "Configured USB output 1");
Reject(() => Header("21b4:0085").ResolveDevices(attached), "A model-only selector rejects identical attached DACs", "matches several");
Reject(() => four.ResolveDevices(new[] { new AndroidUsbDeviceIdentity("unavailable-topology", 0x21b4, 0x0085) }),
    "An unavailable physical-port query cannot fall back to the device address", "No output channels were reassigned");
Reject(() => Header("21b4:0085@port:1-1.1").ResolveDevices(new[] { black }),
    "A different DAC model at the same port cannot satisfy a selector");
Reject(() => Header("21b4:0085, 21b4:0085@port:1-1.2").ResolveDevices(new[] { cobalt }),
    "Overlapping selectors cannot claim one DAC twice", "same connected DAC");
Reject(() => unique.ResolveDevices(new[] { black, black }), "Duplicate discovery connection keys are rejected");

var serialSettings = Header("21b4:0085@serial:A%2C%2FB%3D7");
var serialIdentity = new AndroidUsbDeviceIdentity("serial-dac", 0x21b4, 0x0085, "A,/B=7", "1-2.1");
Check(serialSettings.ResolveDevices(new[] { serialIdentity }).Single() == serialIdentity &&
    serialSettings.OrderedOutputDevices[0].SerialNumber == "A,/B=7", "URI-escaped serial delimiters round-trip exactly");
Reject(() => Header("21b4:0085@serial:abc").ResolveDevices(new[] { new AndroidUsbDeviceIdentity("other", 0x21b4, 0x0085, "ABC") }),
    "Serial identity matching is case sensitive");
Check(AndroidUsbDeviceSelector.Parse("21B4:0085@port:01-01.02").ToString() == "21b4:0085@port:1-1.2",
    "Equivalent physical-port spellings have one canonical representation");

foreach (string selector in new[] { "", "21b4", "21b4:0086", "0001:0085", "/dev/bus/usb/001/009",
    "21b4:0085@path:001/009", "21b4:0085@serial:", "21b4:0085@serial:%GG", "21b4:0085@serial:%00",
    "21b4:0085@port:1-0", "21b4:0085@port:1-256", "21b4:0085@port:1-1.2.3.4.5.6.7.8" })
    Reject(() => AndroidUsbDeviceSelector.Parse(selector), $"Reject malformed or unsupported selector: {selector}");
foreach (string list in new[] { "", "21b4:0083,,21b4:0085", "21b4:0083,", "21b4:0085,21B4:0085",
    "21b4:0085@port:1-1.2,21b4:0085@port:01-01.02" })
    Reject(() => Header(list), $"Reject empty or duplicate ordered-list entries: {list}");
Reject(() => Header("21b4:0085", "OutputDevice = 21b4:0085"), "Singular and plural output settings are mutually exclusive");
Reject(() => Header("21b4:0085", "OutputDevices = 21b4:0083"), "Repeated output-list headers are rejected");
Reject(() => Header("21b4:0085", "AllowDefaultOutputDevice = True"), "Default-output fallback cannot be enabled for USB");
Reject(() => Header("21b4:0085", "InputDevices = microphone"), "General USB recording/input lists are not silently accepted");
Reject(() => Header("21b4:0085", "UsbHardwareVolume = 0"), "Misspelled USB settings are not silently ignored");
Reject(() => Header("21b4:0085", "BufferSize = 300"), "Software buffer sizing rejects unsupported block lengths");
Reject(() => AndroidUsbAudioPlayerSettings.ParseHeader(new[] { "OutputDevice = 21b4:0085" }),
    "Text profiles require an explicit DAC hardware gain", "UsbHardwareVolumeDb");
foreach (string gain in new[] { "NaN", "Infinity", "1", "-128", "0,5" })
    Reject(() => AndroidUsbAudioPlayerSettings.ParseHeader(new[] { "OutputDevice = 21b4:0085", "UsbHardwareVolumeDb = " + gain }),
        $"Reject invalid requested hardware gain: {gain}");
var single = AndroidUsbAudioPlayerSettings.ParseHeader(new[] { "OutputDevice = 21b4:0085", "UsbHardwareVolumeDb = -6" });
Check(single.NumberOfOutputChannels == 2 && single.UsbHardwareVolumeDb == -6, "A single DAC and explicit attenuation remain valid configurations");
Reject(() => single.NumberOfOutputChannels = 4, "Output-channel counts cannot diverge from the configured DAC list");
Reject(() => single.NumberOfInputChannels = 2, "Talk-forward does not advertise general input channels");
Reject(() => single.ValidateHardwareChannels(new[] { 0 }), "Hardware channels start at one");
Reject(() => single.ValidateHardwareChannels(new[] { 3 }), "Hardware channels cannot extend beyond the configured list");
Reject(() => single.ValidateHardwareChannels(new[] { 1, 1 }), "Duplicate physical channel routing is rejected");

string[] Profile(params string[] changes)
{
    var lines = new List<string>
    {
    "<New media player>", "MediaPlayerType = AudioTrackBased", "OutputDevice = Legacy+UsbHeadset",
    "AllowDefaultOutputDevice = False", "AllowDefaultInputDevice = True", "<New transducer>", "Name = Legacy",
    "HostVolumeOutputLevel = 75", "<New media player>", "MediaPlayerType = AndroidUsb",
    "OutputDevices = 21b4:0085@port:1-1.4, 21b4:0085@port:1-1.2", "UsbHardwareVolumeDb = 0",
    "<New transducer>", "Name = Headphones on second DAC", "HardwareOutputChannels = 3, 4",
    "LoudspeakerAzimuths = -90, 90", "LoudspeakerElevations = 0, 0", "LoudspeakerDistances = 0, 0",
    "CalibrationGain = -2, -3"
    };
    foreach (string change in changes)
    {
        string key = change.Split('=', 2)[0].Trim();
        int at = lines.FindLastIndex(line => line.StartsWith(key + " =", StringComparison.Ordinal));
        if (at >= lines.IndexOf("MediaPlayerType = AndroidUsb")) lines[at] = change;
        else lines.Add(change);
    }
    return lines.ToArray();
}

Globals.StfBase = new StfBase { CurrentMediaPlayerType = AudioSystemSpecification.MediaPlayerTypes.AndroidUsb };
Globals.StfBase.LoadAudioSystemSpecifications(Profile(), "portable test");
var transducer = Globals.StfBase.AvaliableTransducers.Single();
Check(transducer.CanPlay && !transducer.CanRecord && transducer.NumberOfApiOutputChannels() == 4 &&
    transducer.Mixer.OutputRouting.Keys.SequenceEqual(new[] { 3, 4 }) &&
    transducer.Mixer.OutputRouting.Values.SequenceEqual(new[] { 1, 2 }),
    "The actual STF parser and mixer retain a transducer routed to the second DAC");
Check(transducer.Mixer.get_CalibrationGain(3) == -2 && transducer.Mixer.get_CalibrationGain(4) == -3 &&
    transducer.HostVolumeOutputLevel == 100, "Calibration remains per logical channel; omitted legacy host volume has explicit bookkeeping value");
foreach (string bad in new[] { "HardwareOutputChannels = 4, 5", "HardwareOutputChannels = 3, 3", "CalibrationGain = 0",
    "CalibrationGain = NaN, 0", "HostVolumeOutputLevel = 75", "HostVolumeOutputLevel = 200",
    "PtaCalibrationGainFrequencies = 500, 1000", "HardwareOutputChannels = 3,,4", "HardwareOutputChannel = 3, 4" })
{
    Reject(() => Globals.StfBase.LoadAudioSystemSpecifications(Profile(bad), "invalid profile"), $"Reject invalid USB transducer configuration: {bad}");
    Check(Globals.StfBase.AvaliableTransducers.Count == 0, "A failed profile leaves no stale transducer/channel map");
}
foreach (var malformed in new[]
{
    new[] { "<New media player>", "OutputDevice = 21b4:0085", "MediaPlayerType = AndroidUsb", "UsbHardwareVolumeDb = 0" },
    new[] { "<New media player>", "MediaPlayerType = AndroidUsb", "MediaPlayerType = AndroidUsb", "OutputDevice = 21b4:0085", "UsbHardwareVolumeDb = 0" },
    new[] { "<New media player>", "MediaPlayerType = AndroidUsb", "OutputDevice = 21b4:0085", "UsbHardwareVolumeDb = 0", "<New media player>" },
    new[] { "<New media player>", "MediaPlayerType = AudioTrackBased", "OutputDevice = Legacy+UsbHeadset" },
    new[] { "<New media player>", "MediaPlayerType = AndroidUsb", "OutputDevice = 21b4:0085", "UsbHardwareVolumeDb = 0" }
})
    Reject(() => Globals.StfBase.LoadAudioSystemSpecifications(malformed, "malformed profile"), "Malformed or missing USB profile cannot select another backend");

Globals.StfBase = new StfBase { CurrentMediaPlayerType = AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased };
Globals.StfBase.LoadAudioSystemSpecifications(Profile(), "legacy profile");
Check(Globals.StfBase.AvaliableTransducers.Single().ParentAudioApiSettings is AndroidAudioTrackPlayerSettings legacy &&
    legacy.SelectedOutputDeviceName == "Legacy+UsbHeadset" && Globals.StfBase.AvaliableTransducers.Single().HostVolumeOutputLevel == 75,
    "The existing AudioTrack profile and its percentage-volume semantics remain unchanged");

string mediaRoot = Path.Combine(Path.GetTempPath(), "stf-usb-config-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(Path.Combine(mediaRoot, "AudioSystem"));
try
{
    Globals.StfBase = new StfBase();
    Globals.StfBase.InitializeSTF(Platforms.Android, AudioSystemSpecification.MediaPlayerTypes.Default, mediaRoot);
    Check(Globals.StfBase.CurrentMediaPlayerType == AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased,
        "Default Android startup retains the legacy player");
    Globals.StfBase = new StfBase { DefaultAndroidMediaPlayerType = AudioSystemSpecification.MediaPlayerTypes.AndroidUsb };
    Globals.StfBase.InitializeSTF(Platforms.Android, AudioSystemSpecification.MediaPlayerTypes.Default, mediaRoot);
    Check(Globals.StfBase.CurrentMediaPlayerType == AudioSystemSpecification.MediaPlayerTypes.AndroidUsb,
        "The central selector enables USB for applications that request the default player");
    Globals.StfBase = new StfBase { DefaultAndroidMediaPlayerType = AudioSystemSpecification.MediaPlayerTypes.AndroidUsb };
    Globals.StfBase.InitializeSTF(Platforms.WinUI, AudioSystemSpecification.MediaPlayerTypes.Default, mediaRoot);
    Check(Globals.StfBase.CurrentMediaPlayerType == AudioSystemSpecification.MediaPlayerTypes.PaBased,
        "The Android selector does not alter Windows default player selection");
}
finally { Directory.Delete(mediaRoot, recursive: true); }

Console.WriteLine($"{passed} direct USB configuration checks passed.");
