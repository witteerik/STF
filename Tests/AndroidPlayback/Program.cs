// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// Link the production checks against small test doubles. No device or audio I/O.
using Android.Media;
using STFM;
using STFN.Core;
using STFN.Core.Audio;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundScene;
using static STFM.AndroidPlaybackChecks;

int passed = 0;
void Check(bool ok, string description)
{
    if (!ok) throw new Exception(description);
    Console.WriteLine("PASS " + description);
    passed++;
}

var manager = new AudioManager { Level = 3 };
Check(EnsureMediaVolume(manager, 50, false) && manager.Level == 7 && manager.Writes == 1,
    "Preserve STF's percentage truncation on a 15-step device");
Check(EnsureMediaVolume(manager, 50, false) && manager.Writes == 1, "Do not rewrite a matching level");
Check(!EnsureMediaVolume(manager, 100, true) && manager.Writes == 1, "Never correct volume during adaptive playback");
manager.IsVolumeFixed = true;
Check(!EnsureMediaVolume(manager, 100, false) && manager.Writes == 1, "Fixed and wrong volume fails");
Check(EnsureMediaVolume(manager, 50, false) && manager.Writes == 1, "Fixed and correct volume passes");
manager.IsVolumeFixed = false;
manager.IgnoreWrites = true;
Check(!EnsureMediaVolume(manager, 100, false) && manager.Writes == 2, "Read back and reject ignored writes");
manager.Muted = true;
Check(!EnsureMediaVolume(manager, 50, false), "A muted stream cannot pass a nonzero calibration");
Check(!EnsureMediaVolume(manager, 101, false) && manager.Writes == 2, "Reject invalid configuration");
manager.Muted = false;
manager.IgnoreWrites = false;
manager.Maximum = 150;
Check(EnsureMediaVolume(manager, 80, false) && manager.Level == 120, "Use the device volume range");

var headphones = new AudioDeviceInfo
{
    Id = 42, ProductName = "USB-Audio - AudioQuest DragonFly Black v1.5", Type = AudioDeviceType.UsbHeadset
};
var track = new AudioTrack { RoutedDevice = headphones };
foreach (int api in new[] { 31, 32, 33, 34, 35 })
{
    STFM.OperatingSystem.Api = api;
    Check(GetOutput(track, out bool multiple) == headphones && !multiple, $"API {api} uses the legacy routing query");
}
STFM.OperatingSystem.Api = 36;
Check(GetOutput(track, out bool mirrored) is null && !mirrored, "An empty route is not a verified output");
track.Outputs = [headphones];
Check(GetOutput(track, out mirrored) == headphones && !mirrored, "One active output on API 36");
track.Outputs = [headphones, new AudioDeviceInfo()];
Check(GetOutput(track, out mirrored) is null && mirrored, "Reject mirroring even when headphones are first");

const string micName = "SM-X230+BuiltinMic";
const string dacName = "USB-Audio - AudioQuest DragonFly Black v1.5+UsbHeadset";
var configured = new AndroidAudioTrackPlayerSettings
{
    SelectedInputDeviceName = InputFileSupport.GetInputFileValue($"InputDevice = {micName} // Device name + Device type", true),
    SelectedOutputDeviceName = InputFileSupport.GetInputFileValue($"OutputDevice = {dacName} // TB328FU", true)
};
Check(configured.SelectedInputDeviceName == micName && configured.SelectedOutputDeviceName == dacName,
    "Preserve spaces and plus signs while ignoring trailing device comments");
Check(configured.ToString().Contains("Selected input device:\n" + micName) &&
      configured.ToString().Contains("Selected output device:\n" + dacName),
    "Describe the input and output in the right direction");
var mic = new AudioDeviceInfo { Id = 7, ProductName = "SM-X230", Type = AudioDeviceType.BuiltinMic };
var usbInput = new AudioDeviceInfo { Id = 8, ProductName = "USB Mic", Type = AudioDeviceType.UsbDevice };
var speaker = new AudioDeviceInfo { Id = 9, ProductName = "SM-X230", Type = AudioDeviceType.BuiltinSpeaker };
Check(IsHeadphoneOutput(headphones), "Recognize the DragonFly UsbHeadset route for talk-forward gain");
Check(IsHeadphoneOutput(new AudioDeviceInfo { Type = AudioDeviceType.WiredHeadset }) &&
      IsHeadphoneOutput(new AudioDeviceInfo { Type = AudioDeviceType.WiredHeadphones }),
    "Recognize the two wired headphone route types");
Check(!IsHeadphoneOutput(speaker) && !IsHeadphoneOutput(new AudioDeviceInfo { Type = AudioDeviceType.UsbDevice }),
    "No headphone boost on a speaker fallback or unclassified USB output");
AudioDeviceInfo[] inputs = [usbInput, mic];
AudioDeviceInfo[] outputs = [speaker, headphones];
Check(FindDevice(outputs, dacName) == headphones && FindDevice(inputs, micName) == mic,
    "Resolve exact USB output and tablet microphone names independently");
Check(FindDevice(outputs, micName) is null && FindDevice(inputs, "sm-x230+BuiltinMic") is null,
    "A different device type or product name cannot satisfy a route");
Check(FindDevice(inputs, null) is null && FindDevice(outputs, " ") is null, "Blank names have no exact match");
Check(TalkForwardInput(inputs, "USB Mic+UsbDevice", true) == usbInput, "Explicit USB microphone overrides fallback");
Check(TalkForwardInput(inputs, micName, false) == mic, "Strict input uses an available configured microphone");
Check(TalkForwardInput(inputs, "", false) is null && TalkForwardInput(inputs, "missing", false) is null,
    "Strict input refuses a missing or blank microphone");
Check(TalkForwardInput(inputs, null, true) == mic && TalkForwardInput(inputs, "missing", true) == mic,
    "Permitted fallback prefers the tablet microphone over an unused USB jack");
Check(TalkForwardInput([usbInput], "", true) is null, "No arbitrary input fallback without a built-in microphone");
Check(TalkForwardRoutesMatch(mic, headphones, mic.Id, headphones.Id), "Verify both active endpoints");
Check(!TalkForwardRoutesMatch(usbInput, headphones, mic.Id, headphones.Id) &&
      !TalkForwardRoutesMatch(null, headphones, mic.Id, headphones.Id), "Correct output cannot excuse wrong or absent input");
Check(!TalkForwardRoutesMatch(mic, speaker, mic.Id, headphones.Id) &&
      !TalkForwardRoutesMatch(mic, null, mic.Id, headphones.Id), "Correct input cannot excuse wrong or absent output");
Check(TalkForwardRoutesMatch(mic, speaker, mic.Id, null) && !TalkForwardRoutesMatch(mic, null, mic.Id, null),
    "Even a permitted default output must have an active route");
var reconnected = new AudioDeviceInfo { Id = 43, ProductName = headphones.ProductName, Type = headphones.Type };
Check(TalkForwardRoutesMatch(mic, headphones, mic.Id, null) &&
      !TalkForwardRoutesMatch(mic, reconnected, mic.Id, headphones.Id),
    "A pinned default route rejects a reconnected device with the same name and a new ID");

// Use real STF objects and the production Android renderer, with a fake sink.
AudioSettings settings = new AndroidAudioTrackPlayerSettings { NumberOfOutputChannels = 2 };
var transducer = new AudioSystemSpecification(AudioSystemSpecification.MediaPlayerTypes.AudioTrackBased, ref settings)
    { HostVolumeOutputLevel = 100 };
var mixer = new DuplexMixer(transducer);

foreach (var (rate, seconds) in new[] { (48000, 14), (44100, 12) })
{
    const int frames = 1024;
    int length = seconds * rate;
    var sound = new Sound(new WaveFormat(rate, 32, 2));
    float[] left = new float[length], right = new float[length];
    for (int i = 0; i < length; i++)
    {
        float noise = (i % 43 - 21) / 128f;
        float target = i < rate / 2 ? 0 : (i % 53 - 26) / 64f;
        left[i] = noise + target;
        right[i] = noise - target;
    }
    sound.WaveData.set_SampleData(1, left);
    sound.WaveData.set_SampleData(2, right);
    var player = new AndroidPcmPlayback(2, frames, Enumerable.Repeat(1f, 2 * frames).ToArray(), new float[2 * frames]);
    player.Queue(sound, mixer, 1);
    var written = new List<float>();
    track.WriteFloats = (samples, offset, count) =>
    {
        int n = Math.Min(314, count); // deliberately split each block across writes
        written.AddRange(samples.AsSpan(offset, n));
        return n;
    };
    for (int start = 0; start < length; start += frames)
    {
        float[] block = player.Read(out bool started, out bool finished);
        if (started != (start == 0) || finished != started) throw new Exception("Unexpected swap event");
        AndroidPcmPlayback.WriteBlock(track, block, 2, () => true);
    }
    Check(written.Count == ((length + frames - 1) / frames) * frames * 2 &&
          Enumerable.Range(0, length).All(i => written[i * 2] == left[i] && written[i * 2 + 1] == right[i]) &&
          written.Skip(length * 2).All(x => x == 0), $"{seconds}s at {rate} Hz, 1024 frames, every sample survives short writes");
    Check(player.Read(out _, out _).All(x => x == 0), "No stale audio after the last block");
}

// Two multi-block swaps with steady playback in between. The old player
// could use a source buffer (even its silence sentinel) as fade scratch.
var first = new Sound(new WaveFormat(48000, 32, 2));
var second = new Sound(first.WaveFormat);
for (int c = 1; c <= 2; c++)
{
    first.WaveData.set_SampleData(c, Enumerable.Repeat(0.25f, 16).ToArray());
    second.WaveData.set_SampleData(c, Enumerable.Repeat(-0.5f, 16).ToArray());
}
var fades = new AndroidPcmPlayback(2, 2, [0, 0, 0.25f, 0.25f, 0.5f, 0.5f, 1, 1],
    [1, 1, 0.75f, 0.75f, 0.5f, 0.5f, 0, 0]);
fades.Queue(first, mixer, 1);
fades.Read(out _, out _);
fades.Read(out _, out _);
fades.Read(out _, out _);
fades.Queue(second, mixer, 1);
Check(fades.Read(out bool begin, out bool end).SequenceEqual(new float[] { 0.25f, 0.25f, 0.0625f, 0.0625f }) &&
    begin && !end, "A new fade begins at the outgoing sound");
Check(fades.Read(out begin, out end).SequenceEqual(new float[] { -0.125f, -0.125f, -0.5f, -0.5f }) &&
    !begin && end, "Both channels complete the fade together");
fades.FadeOut();
fades.Read(out _, out _);
fades.Read(out _, out _);
Check(fades.Read(out _, out _).All(x => x == 0) && first.WaveData.get_SampleData(1).All(x => x == 0.25f) &&
    second.WaveData.get_SampleData(2).All(x => x == -0.5f), "Crossfades leave both sources and silence intact");

var testSound = new Sound(new WaveFormat(48000, 32, 2));
testSound.WaveData.set_SampleData(1, [0.2f, 0.4f, 0.6f, 0.8f, 1f]);
testSound.WaveData.set_SampleData(2, [-0.5f, -0.75f]);
mixer.OutputRouting = new() { [1] = 2, [3] = 1 };
mixer.SetCalibrationValues(new() { [1] = 0, [3] = 20 * Math.Log10(0.5) });
var pcm = new AndroidPcmPlayback(2, 2, [0, 0, 1, 1], [1, 1, 0, 0]);
pcm.Queue(testSound, mixer, 1);
mixer.OutputRouting[1] = 0;
Check(pcm.Read(out _, out _).SequenceEqual(new float[] { 0, 0, -0.75f, 0.2f }),
    "Fade, packed hardware channels 1 and 3, captured routing and calibration");
Check(pcm.Read(out _, out _).SequenceEqual(new float[] { 0, 0.3f, 0, 0.4f }), "Shorter channel is zero padded");
pcm.FadeOut();
Check(pcm.Read(out _, out _).SequenceEqual(new float[] { 0, 0.5f, 0, 0 }) &&
    pcm.Read(out _, out _).All(x => x == 0), "Fade out without corrupting silence");
pcm.Queue(testSound, mixer, 1);
pcm.Reset();
Check(pcm.Read(out bool swapped, out _).All(x => x == 0) && !swapped, "Adaptive reset discards pending sounds");
foreach (int n in new[] { -6, 0, 1, 6 })
{
    track.WriteFloats = (_, _, _) => n;
    bool rejected = false;
    try { AndroidPcmPlayback.WriteBlock(track, new float[4], 2, () => true); }
    catch (InvalidOperationException) { rejected = true; }
    Check(rejected, $"Reject invalid blocking write result {n}");
}
bool running = true;
track.WriteFloats = (_, _, _) => { running = false; return -3; };
AndroidPcmPlayback.WriteBlock(track, new float[4], 2, () => running);
Check(!running, "Stopping during a write is cancellation");
Console.WriteLine($"{passed} Android playback checks passed.");

namespace STFM
{
    internal static class OperatingSystem
    {
        public static int Api;
        public static bool IsAndroidVersionAtLeast(int version) => Api >= version;
    }
}

namespace Android.Media
{
    internal enum AudioDeviceType { BuiltinMic, BuiltinSpeaker, UsbDevice, UsbHeadset, WiredHeadset, WiredHeadphones }
    internal sealed class AudioDeviceInfo
    {
        public int Id { get; init; }
        public string? ProductName { get; init; }
        public AudioDeviceType Type { get; init; }
    }
    internal enum WriteMode { Blocking }
    internal sealed class AudioTrack
    {
        public Func<float[], int, int, int> WriteFloats = null!;
        public int Write(float[] block, int offset, int count, WriteMode mode) => WriteFloats(block, offset, count);

        public AudioDeviceInfo? RoutedDevice { get; set; }
        public List<AudioDeviceInfo> Outputs = [];
        public IList<AudioDeviceInfo> RoutedDevices => STFM.OperatingSystem.Api >= 36
            ? Outputs : throw new MissingMethodException("RoutedDevices requires API 36");
    }

    internal enum Stream { Music, Ring, Alarm, Notification, System, VoiceCall, Dtmf }
    internal enum VolumeNotificationFlags { RemoveSoundAndVibrate }

    internal sealed class AudioManager
    {
        public int Level, Writes, Maximum = 15;
        public bool Muted, IgnoreWrites, IsVolumeFixed;
        private static void RequireMusic(Stream stream)
        {
            if (stream != Stream.Music) throw new Exception($"Access to unrelated stream {stream}");
        }
        public int GetStreamMinVolume(Stream s) { RequireMusic(s); return 0; }
        public int GetStreamMaxVolume(Stream s) { RequireMusic(s); return Maximum; }
        public int GetStreamVolume(Stream s) { RequireMusic(s); return Level; }
        public bool IsStreamMute(Stream s) { RequireMusic(s); return Muted; }
        public void SetStreamVolume(Stream s, int index, VolumeNotificationFlags flags)
        {
            RequireMusic(s);
            Writes++;
            if (!IgnoreWrites) Level = index;
        }
    }
}
