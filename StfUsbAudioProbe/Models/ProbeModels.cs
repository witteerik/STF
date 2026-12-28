namespace StfUsbAudioProbe.Models;

public sealed record UsbCandidate(string DeviceName, string ProductName, int VendorId,
    int ProductId, int DeviceId, bool HasPermission)
{
    public string DisplayName => $"{ProductName}  [{DeviceName}]";
}

public enum PlaybackSelection { A, B, Both }

public sealed record ProbeRequest(UsbCandidate? DeviceA, UsbCandidate? DeviceB,
    PlaybackSelection Selection, int ChannelMaskA, int ChannelMaskB,
    double LevelDbfs, int DurationMilliseconds, bool BenchAcknowledged,
    bool ControlHardwareGain = false)
{
    public IReadOnlyList<ToneTarget> GetTargets()
    {
        if (!BenchAcknowledged)
            throw new InvalidOperationException("Confirm that this is a bench test with no transducers worn.");
        if (!double.IsFinite(LevelDbfs) || LevelDbfs is < -90 or > -30)
            throw new ArgumentOutOfRangeException(nameof(LevelDbfs), "Digital level must be between −90 and −30 dBFS.");
        if (DurationMilliseconds is < 1000 or > 30000)
            throw new ArgumentOutOfRangeException(nameof(DurationMilliseconds), "Duration must be between 1 and 30 seconds.");
        var targets = new List<ToneTarget>();
        if (Selection is PlaybackSelection.A or PlaybackSelection.Both)
            targets.Add(new ToneTarget("A", DeviceA ?? throw new InvalidOperationException("Select output A."), 500, ValidateMask(ChannelMaskA)));
        if (Selection is PlaybackSelection.B or PlaybackSelection.Both)
            targets.Add(new ToneTarget("B", DeviceB ?? throw new InvalidOperationException("Select output B."), 1000, ValidateMask(ChannelMaskB)));
        if (targets.Count == 0)
            throw new InvalidOperationException("Select A, B, or both outputs.");
        if (targets.Select(x => x.Device.DeviceName).Distinct(StringComparer.Ordinal).Count() != targets.Count)
            throw new InvalidOperationException("A and B must be different USB devices. Two Cobalts are supported when their USB paths differ.");
        return targets;
    }

    private static int ValidateMask(int value) => value is 1 or 2 or 3 ? value
        : throw new ArgumentOutOfRangeException(nameof(value), "Select left, right, or both channels.");
}

public sealed record ToneTarget(string Slot, UsbCandidate Device, int FrequencyHz, int ChannelMask);
