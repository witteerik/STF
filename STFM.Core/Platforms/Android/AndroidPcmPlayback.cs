// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using Android.Media;
using STFN.Core.Audio;
using STFN.Core.Audio.SoundScene;

namespace STFM;

// The speech tests give us one already mixed Sound. Capture its channel
// references, routing and gains once. Only the writer touches the cursors or
// interleaved buffers. No worker can still be filling a channel during Write.
internal sealed class AndroidPcmPlayback
{
    private sealed class Clip
    {
        internal static readonly Clip Silence = new();
        private readonly (float[] Samples, double Gain)[] channels;
        private int position;
        private readonly int length;

        private Clip() => channels = [];

        internal Clip(Sound sound, DuplexMixer mixer, int outputs, double scaling)
        {
            if (mixer.OutputRouting.Count != outputs)
                throw new InvalidOperationException("The output routing changed. Reopen the audio device.");

            channels = new (float[], double)[outputs];
            // AudioTrack packs selected index-mask channels in ascending order.
            int slot = 0;
            foreach (var (hardware, input) in mixer.OutputRouting)
            {
                float[] samples = input > 0 && input <= sound.WaveFormat.Channels
                    ? sound.WaveData.get_SampleData(input) : Array.Empty<float>();
                double gain = samples.Length == 0 ? 0 :
                    scaling * Math.Pow(10, mixer.get_CalibrationGain(hardware) / 20);
                channels[slot++] = (samples, gain);
                length = Math.Max(length, samples.Length);
            }
        }

        internal bool Read(float[] block)
        {
            Array.Clear(block);
            if (position >= length) return false;

            int frames = block.Length / channels.Length;
            for (int c = 0; c < channels.Length; c++)
            {
                var (samples, gain) = channels[c];
                int count = Math.Min(frames, samples.Length - position);
                for (int i = 0; i < count; i++)
                    block[i * channels.Length + c] = (float)(samples[position + i] * gain);
            }
            position += frames;
            return true;
        }
    }

    private readonly int outputs;
    private readonly float[] currentBlock, previousBlock, fadeIn, fadeOut;
    private Clip? pending;
    private Clip current = Clip.Silence, previous = Clip.Silence;
    private int fadePosition;

    internal AndroidPcmPlayback(int outputs, int frames, float[] fadeIn, float[] fadeOut)
    {
        this.outputs = outputs;
        currentBlock = new float[checked(outputs * frames)];
        previousBlock = new float[currentBlock.Length];
        if (fadeIn.Length != fadeOut.Length || fadeIn.Length % currentBlock.Length != 0)
            throw new ArgumentException("The crossfade must span whole audio blocks.");
        this.fadeIn = fadeIn;
        this.fadeOut = fadeOut;
        Reset();
    }

    internal void Queue(Sound sound, DuplexMixer mixer, double scaling) =>
        Interlocked.Exchange(ref pending, new Clip(sound, mixer, outputs, scaling));

    internal void FadeOut() => Interlocked.Exchange(ref pending, Clip.Silence);

    // Called with the writer excluded when starting or stopping adaptive playback.
    internal void Reset()
    {
        Interlocked.Exchange(ref pending, null);
        current = previous = Clip.Silence;
        fadePosition = fadeIn.Length;
    }

    internal float[] Read(out bool started, out bool finished)
    {
        var next = Interlocked.Exchange(ref pending, null);
        started = next is not null;
        finished = false;
        if (next is not null)
        {
            previous = current;
            current = next;
            fadePosition = 0;
        }

        bool playing = current.Read(currentBlock);
        if (!playing) current = Clip.Silence;
        if (fadePosition < fadeIn.Length)
        {
            bool outgoing = previous.Read(previousBlock);
            for (int i = 0; i < currentBlock.Length; i++, fadePosition++)
                currentBlock[i] = currentBlock[i] * fadeIn[fadePosition] +
                                  previousBlock[i] * fadeOut[fadePosition];

            if (fadePosition == fadeIn.Length || (!playing && !outgoing))
            {
                previous = Clip.Silence;
                fadePosition = fadeIn.Length;
                finished = true;
            }
        }
        return currentBlock;
    }

    // AudioTrack.Write(float[]) returns floats, not bytes or frames. Never
    // advance to a new block while the device is still accepting this one.
    internal static void WriteBlock(AudioTrack track, float[] block, int outputs, Func<bool> running)
    {
        int offset = 0;
        while (offset < block.Length && running())
        {
            int remaining = block.Length - offset;
            int written = track.Write(block, offset, remaining, WriteMode.Blocking);
            if (!running()) return; // Stop interrupts a blocking write.
            if (written <= 0 || written > remaining || written % outputs != 0)
                throw new InvalidOperationException($"AudioTrack write returned {written} for {remaining} floats.");
            offset += written;
        }
    }
}
