// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// Link the production checks against small test doubles. No device or audio I/O.
using Android.Media;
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

var headphones = new AudioDeviceInfo();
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
    internal sealed class AudioDeviceInfo { }
    internal sealed class AudioTrack
    {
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
