// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Media;
using MediaStream = Android.Media.Stream;

namespace STFM;

internal static class AndroidPlaybackChecks
{
    // AudioSystemSpecification.txt identifies each endpoint by ProductName+Type.
    // Search the input and output lists independently, even on a duplex USB device.
    internal static AudioDeviceInfo? FindDevice(AudioDeviceInfo[] devices, string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        return devices.FirstOrDefault(device => device.ProductName is string product &&
            string.Equals(product + "+" + device.Type, name, StringComparison.Ordinal));
    }

    internal static AudioDeviceInfo? TalkForwardInput(AudioDeviceInfo[] inputs, string? name, bool allowDefault)
    {
        var configured = FindDevice(inputs, name);
        if (configured != null || !allowDefault) return configured;

        // Android's default may be an unused input jack on the USB interface.
        return inputs.FirstOrDefault(device => device.Type == AudioDeviceType.BuiltinMic);
    }

    // A USB interface can also feed a loudspeaker. Apply the extra microphone
    // gain only when Android identifies the active device as headphones.
    internal static bool IsHeadphoneOutput(AudioDeviceInfo output) =>
        output.Type is AudioDeviceType.UsbHeadset or AudioDeviceType.WiredHeadset or AudioDeviceType.WiredHeadphones;

    // A permitted default output still has to become active. Once selected,
    // its ID can be pinned for the rest of the session, including on hotplug.
    internal static bool TalkForwardRoutesMatch(AudioDeviceInfo? input, AudioDeviceInfo? output,
        int requiredInputId, int? requiredOutputId) =>
        input?.Id == requiredInputId && output != null &&
        (requiredOutputId == null || output.Id == requiredOutputId);

    // A mirrored output can include the tablet speaker. RoutedDevice alone
    // returns only one device, even when Android 16 is playing on several.
    internal static AudioDeviceInfo? GetOutput(AudioTrack track, out bool mirrored)
    {
        mirrored = false;
        if (!OperatingSystem.IsAndroidVersionAtLeast(36))
            return track.RoutedDevice;

        var devices = track.RoutedDevices;
        mirrored = devices.Count > 1;
        return devices.Count == 1 ? devices[0] : null;
    }

    // Only the media stream belongs to STF's calibration. Lowering the ring,
    // notification or aliased system streams can trigger a protected DND change.
    internal static bool EnsureMediaVolume(AudioManager manager, int hostLevel, bool streaming)
    {
        const MediaStream media = MediaStream.Music;
        int min = manager.GetStreamMinVolume(media);
        int max = manager.GetStreamMaxVolume(media);
        if (min < 0 || max < min || hostLevel is < 0 or > 100)
            return false;

        // Preserve the original index mapping and truncation for existing calibrations.
        int target = (int)Math.Clamp(hostLevel / 100d * (max - min), min, max);
        if (manager.GetStreamVolume(media) != target)
        {
            // A change during an adaptive run invalidates the run.
            if (streaming || manager.IsVolumeFixed)
                return false;

            manager.SetStreamVolume(media, target, VolumeNotificationFlags.RemoveSoundAndVibrate);
            if (manager.GetStreamVolume(media) != target)
                return false;
        }

        return target == 0 || !manager.IsStreamMute(media);
    }
}
