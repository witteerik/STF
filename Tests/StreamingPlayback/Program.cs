// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.
// Exercises the actual managed PortAudio callback without loading a native
// driver or sending sound to any device. Reflection sets only hardware state.
using System.Reflection;
using System.Runtime.InteropServices;
using STFN.Core;
using STFN.Core.Audio;
using STFN.Core.Audio.SoundPlayers;
using STFN.Extension;
using STFN.Extension.Audio;
using STFN.Extension.Audio.PortAudioVB;

int passed = 0;
Check("source samples reach hardware slots unchanged", () =>
{
    var player = CreatePlayer();
    player.StartStreaming(new Source((buffer, _) =>
    {
        for (int i = 0; i < buffer.Length; i += 2) { buffer[i] = 0.125f; buffer[i + 1] = -0.25f; }
    }));
    var output = Render(player);
    Require(output.Where((_, i) => i % 2 == 0).All(value => value == 0.125f));
    Require(output.Where((_, i) => i % 2 != 0).All(value => value == -0.25f));
    player.StopStreaming();
});
Check("new blocks are cleared before source writes", () =>
{
    var player = CreatePlayer();
    int calls = 0;
    player.StartStreaming(new Source((buffer, _) => { if (calls++ == 0) Array.Fill(buffer, 0.5f); }));
    Require(Render(player).All(value => value == 0.5f));
    Require(Render(player).All(value => value == 0));
    player.StopStreaming();
});
Check("stop prevents resuming old/pending sounds", () =>
{
    var player = CreatePlayer();
    var old = new BufferHolder(2, 8);
    Array.Fill(old.InterleavedSampleArray, 0.75f);
    Set(player, "OutputSoundA", new[] { old });
    Set(player, "NewSound", new[] { old });
    player.StartStreaming(new Source((buffer, _) => Array.Fill(buffer, 0.1f)));
    Require(Render(player).All(value => value == 0.1f));
    player.StopStreaming();
    Require(!player.IsStreaming);
    Require(Render(player).All(value => value == 0));
    Require(Render(player).All(value => value == 0));
});
Check("closing an unopened stream is idempotent and detaches source", () =>
{
    var player = CreatePlayer();
    player.StartStreaming(new Source((buffer, _) => Array.Fill(buffer, 0.2f)));
    player.CloseStream();
    player.CloseStream();
    Require(!player.IsStreaming && !player.IsPlaying);
    Require(Render(player).All(value => value == 0));
});
Check("mismatched rate/channels and duplicate start are refused", () =>
{
    var player = CreatePlayer();
    RequireThrows<ArgumentException>(() => player.StartStreaming(new Source((_, _) => { }, sampleRate: 44100)));
    RequireThrows<ArgumentException>(() => player.StartStreaming(new Source((_, _) => { }, channels: 1)));
    player.StartStreaming(new Source((_, _) => { }));
    RequireThrows<InvalidOperationException>(() => player.StartStreaming(new Source((_, _) => { })));
    player.StopStreaming();
});
Check("source exception silences output and signals failure once", () =>
{
    var player = CreatePlayer();
    using var failed = new ManualResetEventSlim();
    int errors = 0;
    player.FatalPlayerError += () => { Interlocked.Increment(ref errors); failed.Set(); };
    player.StartStreaming(new Source((buffer, _) => { buffer[0] = 0.9f; throw new InvalidOperationException(); }));
    Require(Render(player).All(value => value == 0));
    Require(failed.Wait(2000));
    Require(!player.IsStreaming && errors == 1);
    Require(Render(player).All(value => value == 0));
});
Check("nonfinite and clipped samples are refused", () =>
{
    foreach (float invalid in new[] { float.NaN, float.PositiveInfinity, 1.01f, -1.01f })
    {
        var player = CreatePlayer();
        using var failed = new ManualResetEventSlim();
        player.FatalPlayerError += () => failed.Set();
        player.StartStreaming(new Source((buffer, _) => buffer[0] = invalid));
        Require(Render(player).All(value => value == 0));
        Require(failed.Wait(2000));
        Require(!player.IsStreaming);
    }
});
Check("mid-run underrun invalidates playback", () =>
{
    var player = CreatePlayer();
    using var failed = new ManualResetEventSlim();
    player.FatalPlayerError += () => failed.Set();
    player.StartStreaming(new Source((buffer, _) => Array.Fill(buffer, 0.1f)));
    Require(Render(player).All(value => value == 0.1f));
    Require(Render(player, PortAudio.PaStreamCallbackFlags.paOutputUnderflow).All(value => value == 0));
    Require(failed.Wait(2000));
    Require(!player.IsStreaming);
});
Check("unexpected native block size is entirely silenced", () =>
{
    var player = CreatePlayer();
    using var failed = new ManualResetEventSlim();
    player.FatalPlayerError += () => failed.Set();
    player.StartStreaming(new Source((buffer, _) => Array.Fill(buffer, 0.1f)));
    Require(Render(player, frames: 13).All(value => value == 0));
    Require(failed.Wait(2000));
    Require(!player.IsStreaming);
});
Console.WriteLine($"PASS: {passed} native-callback streaming checks (no audio hardware used).");

void Check(string name, Action test) { test(); passed++; Console.WriteLine($"PASS {name}"); }
static void Require(bool condition) { if (!condition) throw new Exception("Assertion failed."); }
static void RequireThrows<T>(Action action) where T : Exception
{
    try { action(); } catch (T) { return; }
    throw new Exception($"Expected {typeof(T).Name}.");
}
static void Set(object target, string name, object value) =>
    target.GetType().GetField(name, BindingFlags.NonPublic | BindingFlags.Instance)!.SetValue(target, value);
static PortAudioBasedSoundPlayer CreatePlayer()
{
    Globals.StfBase = new FakeBase();
    STFN.Core.Audio.AudioSettings settings = new PortAudioApiSettings();
    var transducer = new AudioSystemSpecification(AudioSystemSpecification.MediaPlayerTypes.PaBased, ref settings);
    transducer.HostVolumeOutputLevel = 100;
    Globals.StfBase.AvaliableTransducers.Add(transducer);
    var player = new PortAudioBasedSoundPlayer();
    // There is no native stream to dispose; avoid the real driver's finalizer.
    GC.SuppressFinalize(player);
    player.FramesPerBuffer = 8;
    Set(player, "SampleRate", 48000d);
    Set(player, "NumberOfOutputChannels", 2);
    Set(player, "_IsPlaying", true);
    Set(player, "PlaybackIsActive", true);
    var silence = new[] { new BufferHolder(2, 8) };
    Set(player, "SilentSound", silence);
    Set(player, "SilentBuffer", new float[16]);
    Set(player, "OutputSoundA", silence);
    Set(player, "OutputSoundB", silence);
    return player;
}
static float[] Render(PortAudioBasedSoundPlayer player,
    PortAudio.PaStreamCallbackFlags flags = 0, int frames = 8)
{
    var callback = (PortAudio.PaStreamCallbackDelegate)player.GetType()
        .GetField("paStreamCallback", BindingFlags.NonPublic | BindingFlags.Instance)!.GetValue(player)!;
    var output = Enumerable.Repeat(0.9f, frames * 2).ToArray();
    var pointer = Marshal.AllocHGlobal(sizeof(float) * output.Length);
    try
    {
        Marshal.Copy(output, 0, pointer, output.Length);
        var timeInfo = new PortAudio.PaStreamCallbackTimeInfo();
        callback(IntPtr.Zero, pointer, (uint)frames, ref timeInfo, flags, IntPtr.Zero);
        Marshal.Copy(pointer, output, 0, output.Length);
        return output;
    }
    finally { Marshal.FreeHGlobal(pointer); }
}
sealed class FakeBase : SftBaseExtension
{
    public FakeBase() { _PortAudioIsInitialized = true; _AvaliableTransducers = new(); }
}
sealed class Source(Action<float[], int> read, int sampleRate = 48000, int channels = 2) : IAudioSampleSource
{
    public int SampleRate => sampleRate;
    public int OutputChannels => channels;
    public void Read(float[] buffer, int frameCount) => read(buffer, frameCount);
}
