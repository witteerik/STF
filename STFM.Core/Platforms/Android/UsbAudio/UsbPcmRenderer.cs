// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFN.Core.Audio;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundScene;

namespace STFM;

// Platform-independent renderer. Array slots are physical channels 1..2N,
// including unused channels, never the packed subset in Mixer.OutputRouting.
// The player serializes Read/Reset/Queue and changes to the mixer.
internal sealed class UsbPcmRenderer
{
    private sealed class Clip
    {
        internal static readonly Clip Silence = new();
        private readonly (float[] Samples, double Gain)[] channels = [];
        private int position;
        private readonly int length;
        internal bool HasRemaining => position < length;

        private Clip() { }

        internal Clip(Sound sound, DuplexMixer mixer, int outputs)
        {
            double scaling = Normalization(sound.WaveFormat);
            channels = new (float[], double)[outputs];
            for (int c = 0; c < outputs; c++) channels[c] = ([], 0);
            foreach (var (hardware, input) in mixer.OutputRouting)
            {
                if (hardware < 1 || hardware > outputs || input < 0)
                    throw new ArgumentException($"Invalid route {hardware} <- {input}; USB outputs are 1..{outputs}.");
                float[] samples = input > 0 && input <= sound.WaveFormat.Channels
                    ? sound.WaveData.get_SampleData(input) ?? [] : [];
                double gain = samples.Length == 0 ? 0 :
                    scaling * Math.Pow(10, mixer.get_CalibrationGain(hardware) / 20d);
                if (!double.IsFinite(gain)) throw new ArgumentException($"Invalid calibration on USB channel {hardware}.");
                channels[hardware - 1] = (samples, gain);
                length = Math.Max(length, samples.Length);
            }
        }

        internal bool Read(float[] block)
        {
            Array.Clear(block);
            if (!HasRemaining) return false;
            int frames = block.Length / channels.Length;
            for (int c = 0; c < channels.Length; c++)
            {
                var (samples, gain) = channels[c];
                int count = Math.Min(frames, samples.Length - position);
                for (int i = 0; i < count; i++)
                    block[i * channels.Length + c] = (float)(samples[position + i] * gain);
            }
            position += Math.Min(frames, length - position);
            return true;
        }
    }

    private readonly int outputs;
    private readonly float[] currentBlock, previousBlock, fadeIn, fadeOut;
    private Clip? pending;
    private Clip current = Clip.Silence, previous = Clip.Silence;
    private int fadePosition;
    private bool requestedEqualPower, currentEqualPower;
    internal int OverlapFrames { get; }
    internal long ClippedSamples { get; private set; }
    internal bool HasWork => pending != null || current.HasRemaining ||
        fadePosition < OverlapFrames;

    internal UsbPcmRenderer(int outputs, int frames, int rate, double overlapSeconds, bool equalPower)
    {
        if (outputs <= 0 || (outputs & 1) != 0 || frames <= 0 || rate <= 0 ||
            !double.IsFinite(overlapSeconds) || overlapSeconds < 0 || overlapSeconds > 10)
            throw new ArgumentOutOfRangeException(nameof(overlapSeconds), "Invalid USB render format or crossfade duration.");
        this.outputs = outputs;
        currentBlock = new float[checked(outputs * frames)];
        previousBlock = new float[currentBlock.Length];
        OverlapFrames = checked(frames * (int)Math.Ceiling(Math.Max(1, rate * overlapSeconds) / frames));
        fadeIn = new float[OverlapFrames];
        fadeOut = new float[OverlapFrames];
        requestedEqualPower = equalPower;
        BuildFades(equalPower);
        Reset();
    }

    private void BuildFades(bool equalPower)
    {
        currentEqualPower = equalPower;
        for (int i = 0; i < OverlapFrames; i++)
        {
            double x = OverlapFrames == 1 ? 1 : (double)i / (OverlapFrames - 1);
            fadeIn[i] = (float)(equalPower ? Math.Sqrt(x) : x);
            fadeOut[i] = (float)(equalPower ? Math.Sqrt(1 - x) : 1 - x);
        }
    }

    internal void SetEqualPower(bool value) => requestedEqualPower = value;

    internal static double Normalization(WaveFormat format) => (format.Encoding, format.BitDepth) switch
    {
        (WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 32) => 1d,
        (WaveFormat.WaveFormatEncodings.PCM, 16) => 1d / 32768d,
        _ => throw new NotSupportedException("Direct USB playback accepts IEEE float32 or signed PCM16 STF sounds.")
    };

    internal void Queue(Sound sound, DuplexMixer mixer) => pending = new Clip(sound, mixer, outputs);
    internal void FadeOut() => pending = Clip.Silence;

    internal void Reset()
    {
        pending = null;
        current = previous = Clip.Silence;
        fadePosition = OverlapFrames;
    }

    internal float[] Read(bool clip, out bool started, out bool finished)
    {
        started = pending != null;
        finished = false;
        if (pending != null)
        {
            // A preference change applies at the next swap; an in-progress
            // fade and any streaming source keep their current samples.
            if (requestedEqualPower != currentEqualPower) BuildFades(requestedEqualPower);
            previous = current;
            current = pending;
            pending = null;
            fadePosition = 0;
        }
        bool playing = current.Read(currentBlock);
        if (!playing) current = Clip.Silence;
        if (fadePosition < OverlapFrames)
        {
            bool outgoing = previous.Read(previousBlock);
            int frames = currentBlock.Length / outputs;
            for (int i = 0; i < frames; i++, fadePosition++)
                for (int c = 0; c < outputs; c++)
                {
                    int slot = i * outputs + c;
                    currentBlock[slot] = currentBlock[slot] * fadeIn[fadePosition] + previousBlock[slot] * fadeOut[fadePosition];
                }
            if (fadePosition == OverlapFrames || (!playing && !outgoing))
            {
                previous = Clip.Silence;
                fadePosition = OverlapFrames;
                finished = true;
            }
        }
        ClippedSamples += Validate(currentBlock, clip);
        return currentBlock;
    }

    // Streaming samples are already routed/calibrated and must pass clip=false.
    // Native conversion never adds a gain or silently repairs invalid samples.
    internal static long Validate(float[] block, bool clip)
    {
        long clipped = 0;
        for (int i = 0; i < block.Length; i++)
        {
            float value = block[i];
            if (!float.IsFinite(value)) throw new InvalidOperationException("A USB audio source produced a non-finite sample.");
            if (Math.Abs(value) <= 1f) continue;
            if (!clip) throw new InvalidOperationException("A USB audio source exceeded digital full scale; reduce the stimulus/calibration gain.");
            block[i] = Math.Clamp(value, -1f, 1f);
            clipped++;
        }
        return clipped;
    }

    internal static void Split(float[] source, float[][] stereo, int frames)
    {
        int channels = checked(stereo.Length * 2);
        if (source.Length != checked(frames * channels)) throw new ArgumentException("Incorrect interleaved USB block length.");
        for (int card = 0; card < stereo.Length; card++)
        {
            if (stereo[card].Length != frames * 2) throw new ArgumentException("Incorrect stereo USB block length.");
            for (int frame = 0; frame < frames; frame++)
            {
                int input = frame * channels + card * 2;
                stereo[card][frame * 2] = source[input];
                stereo[card][frame * 2 + 1] = source[input + 1];
            }
        }
    }
}
