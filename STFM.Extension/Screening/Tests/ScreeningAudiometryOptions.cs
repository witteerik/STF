// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFM.Audio;
using STFN.Core;

namespace STFM.Extension.Screening.Tests;

/// <summary>Temporary compile-time choices for the fourth screening step.</summary>
public static class ScreeningAudiometryOptions
{
    // Set false to restore the existing UoAudView / SAME96 screening session.
    public const bool UseBekesy = true;
    // Békésy defaults to interrupted tones. Set false for a continuous-tone run.
    public const bool UsePulsedTones = true;

    public static void ValidateSelectedTransducers(AudioSystemSpecification transducer)
    {
        if (UseBekesy)
            BekesyTransducersCalibration.RestrictRange(transducer,
                new BekesyOptions { Pulsed = UsePulsedTones }).Validate();
    }

    public static IScreeningTestSession CreateSession(AudioSystemSpecification transducer) =>
        UseBekesy
            ? new BekesyScreeningSession(transducer, new BekesyOptions { Pulsed = UsePulsedTones })
            : new AudiometryScreeningSession(transducer);
}
