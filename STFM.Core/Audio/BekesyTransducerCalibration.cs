// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFN.Core;

namespace STFM.Audio;

/// <summary>Copies the selected STF transducer's calibration; never guesses an earphone model.</summary>
public static class BekesyTransducersCalibration
{
    public static BekesyCalibration Create(AudioSystemSpecification transducer)
    {
        ArgumentNullException.ThrowIfNull(transducer);
        if (!transducer.CanPlay || transducer.Mixer is null || !transducer.IsHeadphones())
            throw new InvalidOperationException("Békésy audiometry requires a configured headphone output.");
        if (transducer.PtaRetSplFrequencies is null || transducer.PtaRetSplValues is null ||
            transducer.PtaRetSplFrequencies.Count < 2 ||
            transducer.PtaRetSplFrequencies.Count != transducer.PtaRetSplValues.Count)
            throw new InvalidOperationException($"Add matching PtaRetSplFrequencies and PtaRetSplValues " +
                $"for '{transducer.Name}' in AudioSystemSpecification.txt. Specify the actual headphone/coupler reference zero.");
        if (string.IsNullOrWhiteSpace(transducer.PtaRetSplReference))
            throw new InvalidOperationException("Set PtaRetSplReference to identify the headphone/coupler and RETSPL source.");
        if (transducer.PtaCalibrationGain is null || transducer.PtaCalibrationGain.Count < 2)
            throw new InvalidOperationException("At least two pure-tone calibration frequencies are required for a sweep.");
        return new BekesyCalibration($"{transducer.Name}; {transducer.PtaRetSplReference}",
            transducer.PtaRetSplFrequencies.Select((frequency, index) =>
                new BekesyCalibrationPoint(frequency, transducer.PtaRetSplValues[index])),
            transducer.PtaCalibrationGain.Select(pair => new BekesyCalibrationPoint(pair.Key, pair.Value)));
    }

    /// <summary>Intersect the requested sweep with BOTH tables. Never extrapolate.</summary>
    public static BekesyOptions RestrictRange(AudioSystemSpecification transducer, BekesyOptions requested)
    {
        _ = Create(transducer); // Validate before Min/Max and before opening an acoustic test.
        double start = Math.Max(requested.StartFrequencyHz,
            Math.Max(transducer.PtaRetSplFrequencies.Min(), transducer.PtaCalibrationGain.Keys.Min()));
        double end = Math.Min(requested.EndFrequencyHz,
            Math.Min(transducer.PtaRetSplFrequencies.Max(), transducer.PtaCalibrationGain.Keys.Max()));
        if (!double.IsFinite(start) || !double.IsFinite(end) || start >= end)
            throw new InvalidOperationException("The requested sweep and the two calibration tables have no common frequency interval.");
        return requested with { StartFrequencyHz = start, EndFrequencyHz = end };
    }

    /// <summary>Resolve the physical ear by azimuth, including reversed left/right device channel order.</summary>
    public static (int HardwareChannel, double MixerGainDb) GetEarOutput(AudioSystemSpecification transducer,
        string ear, int outputChannels)
    {
        double azimuth = ear switch { "Left" => -90, "Right" => 90, _ => throw new ArgumentOutOfRangeException(nameof(ear)) };
        int index = transducer.LoudspeakerAzimuths.FindIndex(value => value == azimuth);
        if (index < 0 || index >= transducer.HardwareOutputChannels.Count || index >= transducer.CalibrationGain.Count)
            throw new InvalidOperationException($"The {ear} headphone has no calibrated hardware output.");
        int channel = transducer.HardwareOutputChannels[index];
        if (channel < 1 || channel > outputChannels ||
            transducer.HardwareOutputChannels.Count(value => value == channel) != 1 ||
            !transducer.Mixer.OutputRouting.ContainsKey(channel) ||
            !double.IsFinite(transducer.CalibrationGain[index]))
            throw new InvalidOperationException($"Invalid hardware routing/calibration for the {ear} headphone.");
        double gain = transducer.Mixer.get_CalibrationGain(channel);
        if (!double.IsFinite(gain)) throw new InvalidOperationException("The mixer calibration gain is not finite.");
        return (channel, gain);
    }
}
