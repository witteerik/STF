// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

using STFM.Audio;
using STFN.Core;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundPlayers;

namespace STFM.Views;

/// <summary>
/// Bilateral, unmasked air-conduction sweep audiometry using STF's configured sound player.
/// One view represents one run. The screening host owns the shared-audio lease.
/// </summary>
public sealed class BekesyAudiometerView : ContentView
{
    private readonly AudioSystemSpecification transducer;
    private readonly BekesyOptions options;
    private readonly List<BekesyEarResult> results = [];
    private readonly Label instruction = new() { TextColor = Colors.Black, FontSize = 22,
        HorizontalTextAlignment = TextAlignment.Center };
    private readonly Label status = new() { TextColor = Colors.DarkSlateGray, FontSize = 18,
        HorizontalTextAlignment = TextAlignment.Center };
    private readonly ProgressBar progress = new();
    private readonly Button action = new() { FontSize = 22, MinimumHeightRequest = 70 };
    private readonly Button repeat = new() { FontSize = 18, IsVisible = false };
    private readonly Button response = new() { FontSize = 26, HeightRequest = 200,
        CornerRadius = 100, BackgroundColor = Colors.LightGray, TextColor = Colors.Black,
        BorderColor = Colors.Gray, BorderWidth = 1, IsEnabled = false };
    private readonly IDispatcherTimer timer;
    private iSoundPlayer? player;
    private IStreamingSoundPlayer? streaming;
    private BekesySampleSource? source;
    private Window? ownerWindow;
    private Page? ownerPage;
    private bool started, stopped, showingPracticeReview;
    private double lastElapsed = -1;
    private long lastProgressTimestamp;
    private long? completionTimestamp;
    private readonly bool swedish = SharedSpeechTestObjects.GuiLanguage == STFN.Core.Utils.EnumCollection.Languages.Swedish;

    public event EventHandler<EventArgs>? Finished;
    public event EventHandler<UoAudErrorEventArgs>? Failed;
    public bool StopWhenUnloaded { get; set; } = true;
    public IReadOnlyList<BekesyEarResult> Results => results.AsReadOnly();
    public BekesyCalibration Calibration { get; }
    public BekesyOptions Options => options;
    public double SoftwareBufferDurationSeconds { get; private set; }

    public BekesyAudiometerView(AudioSystemSpecification transducer, BekesyOptions? options = null)
    {
        this.transducer = transducer;
        Calibration = BekesyTransducersCalibration.Create(transducer);
        this.options = BekesyTransducersCalibration.RestrictRange(transducer, options ?? new BekesyOptions());
        this.options.Validate();
        string instructionText = this.options.Pulsed
            ? Text("Håll knappen intryckt så länge du hör de pulserande tonerna, även under de korta pauserna mellan tonerna. Släpp när du inte längre hör dem.",
                "Hold the button while you hear the pulsing tones, including the short gaps between pulses. Release when you can no longer hear them.")
            : Text("Håll knappen intryckt så länge du hör tonen. Släpp när du inte längre hör den.",
                "Hold the button while you hear the tone. Release when you can no longer hear it.");
        instruction.Text = instructionText;
        response.Text = Text("Jag hör tonen", "I hear the tone");
        action.Text = Text("Starta övningen – vänster öra", "Start practice — left ear");
        repeat.Text = Text("Öva igen", "Repeat practice");
        var layout = new Grid { Padding = 20, RowSpacing = 16, BackgroundColor = Colors.White,
            RowDefinitions = { new RowDefinition(GridLength.Auto), new RowDefinition(GridLength.Auto),
                new RowDefinition(GridLength.Auto), new RowDefinition(GridLength.Auto),
                new RowDefinition(GridLength.Auto), new RowDefinition(GridLength.Star) } };
        layout.Add(instruction, 0, 0); layout.Add(status, 0, 1); layout.Add(progress, 0, 2);
        layout.Add(action, 0, 3); layout.Add(repeat, 0, 4); layout.Add(response, 0, 5);
        Content = layout;
        action.Clicked += (_, _) => RunGuarded(HandleAction);
        repeat.Clicked += (_, _) => RunGuarded(BeginEar);
        response.Pressed += (_, _) => SetResponse(true);
        response.Released += (_, _) => SetResponse(false);
        response.Unfocused += (_, _) => SetResponse(false);
        timer = Dispatcher.CreateTimer();
        timer.Interval = TimeSpan.FromMilliseconds(100);
        timer.Tick += Tick;
        Loaded += (_, _) => { if (started && !stopped) { DetachLifecycle(); AttachLifecycle(); } };
        Unloaded += (_, _) => { if (StopWhenUnloaded && started && !stopped) FailTest(
            new OperationCanceledException(Text("Mätningen avbröts när vyn stängdes.", "The test was interrupted when the view closed."))); };
    }

    private string Text(string sv, string en) => swedish ? sv : en;

    /// <summary>Prepare this run. The participant starts practice with the displayed button.</summary>
    public void StartTest()
    {
        if (started || stopped) throw new InvalidOperationException("Create a new Békésy view to restart.");
        started = true;
        try
        {
            player = Globals.StfBase.SoundPlayer ?? throw new InvalidOperationException("STF's sound player is unavailable.");
            streaming = player as IStreamingSoundPlayer ??
                throw new NotSupportedException("This STF sound player does not support continuous adaptive playback.");
            player.FatalPlayerError += FatalPlayerError;
            ConfigurePlayer();
            // Validate BOTH ear routes before presenting any stimulus.
            _ = BekesyTransducersCalibration.GetEarOutput(transducer, "Left", streaming.StreamingOutputChannels);
            _ = BekesyTransducersCalibration.GetEarOutput(transducer, "Right", streaming.StreamingOutputChannels);
            AttachLifecycle();
            action.IsEnabled = true;
            status.Text = Text("Vi börjar med en kort övning.", "We will start with a short practice.");
        }
        catch { StopTest(); throw; }
    }

    private void ConfigurePlayer()
    {
        player!.ChangePlayerSettings(transducer.ParentAudioApiSettings, options.SampleRate, 32,
            WaveFormat.WaveFormatEncodings.IeeeFloatingPoints, 0.04, transducer.Mixer,
            iSoundPlayer.SoundDirections.PlaybackOnly, ReOpenStream: true, ReStartStream: true);
        SoftwareBufferDurationSeconds = streaming!.StreamingBufferDurationSeconds;
        if (!double.IsFinite(SoftwareBufferDurationSeconds) || SoftwareBufferDurationSeconds <= 0 ||
            SoftwareBufferDurationSeconds > 0.1)
            throw new InvalidOperationException("Békésy tracking requires an STF audio buffer of at most 100 ms " +
                "(for example 1024 or 2048 frames at 48000 Hz). Reduce the configured BufferSize.");
    }

    private void HandleAction()
    {
        if (!started || stopped) return;
        if (source?.Snapshot.Phase == BekesyPhase.AwaitingSweep)
        {
            source.SetResponse(false);
            source.BeginSweep();
            showingPracticeReview = false;
            action.IsVisible = repeat.IsVisible = false;
            response.IsEnabled = true;
            lastElapsed = -1;
            lastProgressTimestamp = System.Diagnostics.Stopwatch.GetTimestamp();
        }
        else BeginEar();
    }

    private void BeginEar()
    {
        if (!started || stopped || results.Count >= 2) return;
        // Close first: AudioTrack.Stop unblocks a pending device Write before
        // the backend acquires its callback lock to detach the source.
        player!.CloseStream();
        ConfigurePlayer();
        string ear = results.Count == 0 ? "Left" : "Right";
        var output = BekesyTransducersCalibration.GetEarOutput(transducer, ear, streaming!.StreamingOutputChannels);
        source = new BekesySampleSource(options, Calibration, ear, streaming.StreamingOutputChannels,
            output.HardwareChannel, output.MixerGainDb, transducer.LimiterThreshold);
        showingPracticeReview = false;
        completionTimestamp = null;
        lastElapsed = -1;
        lastProgressTimestamp = System.Diagnostics.Stopwatch.GetTimestamp();
        action.IsVisible = repeat.IsVisible = false;
        response.BackgroundColor = Colors.LightGray;
        response.IsEnabled = true;
        progress.Progress = 0;
        streaming.StartStreaming(source);
        SoftwareBufferDurationSeconds = streaming.StreamingBufferDurationSeconds;
        timer.Start();
    }

    private void SetResponse(bool heard)
    {
        if (!started || stopped || !response.IsEnabled) return;
        source?.SetResponse(heard);
        response.BackgroundColor = heard ? Colors.Yellow : Colors.LightGray;
    }

    private void Tick(object? sender, EventArgs args) => RunGuarded(UpdateStatus);

    private void UpdateStatus()
    {
        if (stopped || source is null) return;
        var snapshot = source.Snapshot;
        string ear = results.Count == 0 ? Text("Vänster öra", "Left ear") : Text("Höger öra", "Right ear");
        if (snapshot.Phase == BekesyPhase.AwaitingSweep)
        {
            if (showingPracticeReview) return;
            showingPracticeReview = true;
            response.IsEnabled = false;
            response.BackgroundColor = Colors.LightGray;
            bool practiced = snapshot.FamiliarizationReversals >= 2;
            status.Text = practiced
                ? Text("Övningen är klar. Personalen kontrollerar att uppgiften är förstådd innan mätningen startar.",
                    "Practice is complete. Staff should check that the task is understood before starting the measurement.")
                : Text("Få svar registrerades. Personalen behöver kontrollera instruktionen och om tonen hördes. Öva igen vid behov.",
                    "Few responses were recorded. Staff should check understanding and whether the tone was audible. Repeat practice if needed.");
            action.Text = Text("Starta mätningen", "Start measurement");
            // Severe hearing loss can make the practice tone inaudible. Staff may
            // still confirm understanding; do not make a NoResponse result impossible.
            action.IsEnabled = true;
            action.IsVisible = repeat.IsVisible = true;
            return;
        }
        if (source.IsCompleted)
        {
            // Completion is on the render clock. Continue pulling silence before
            // closing the device so the last queued tone and release ramp can drain.
            // This guard is not a measured DAC timestamp (see the implementation notes).
            completionTimestamp ??= System.Diagnostics.Stopwatch.GetTimestamp();
            if (System.Diagnostics.Stopwatch.GetElapsedTime(completionTimestamp.Value).TotalSeconds <
                Math.Max(0.25, 4 * SoftwareBufferDurationSeconds)) return;
            results.Add(source.GetResult());
            streaming!.StopStreaming();
            source = null;
            timer.Stop();
            response.IsEnabled = false;
            response.BackgroundColor = Colors.LightGray;
            progress.Progress = 1;
            if (results.Count == 2)
            {
                StopTest();
                status.Text = Text("Mätningen är klar.", "The measurement is complete.");
                Finished?.Invoke(this, EventArgs.Empty);
            }
            else
            {
                action.Text = Text("Fortsätt – höger öra", "Continue — right ear");
                action.IsEnabled = action.IsVisible = true;
                status.Text = Text("Nu ska vi mäta det andra örat.", "We will now test the other ear.");
            }
            return;
        }
        if (snapshot.Phase is BekesyPhase.Sweep or BekesyPhase.Familiarization)
        {
            if (snapshot.ElapsedSeconds != lastElapsed)
            {
                lastElapsed = snapshot.ElapsedSeconds;
                lastProgressTimestamp = System.Diagnostics.Stopwatch.GetTimestamp();
            }
            else if (System.Diagnostics.Stopwatch.GetElapsedTime(lastProgressTimestamp).TotalSeconds > 2)
                throw new InvalidOperationException(Text("Ljudströmmen stannade. Mätningen måste göras om.",
                    "The audio stream stalled. The measurement must be repeated."));
            status.Text = ear + (snapshot.Phase == BekesyPhase.Familiarization ? Text(" – övning", " — practice") : "");
            progress.Progress = snapshot.Phase == BekesyPhase.Familiarization ? 0 :
                Math.Clamp(Math.Log2(snapshot.FrequencyHz / options.StartFrequencyHz) /
                    Math.Log2(options.EndFrequencyHz / options.StartFrequencyHz), 0, 1);
        }
    }

    private void RunGuarded(Action work)
    {
        if (stopped) return;
        try { work(); } catch (Exception exception) { FailTest(exception); }
    }

    private void FatalPlayerError() => MainThread.BeginInvokeOnMainThread(() => FailTest(
        new InvalidOperationException(Text("Ljudenheten slutade fungera. Mätningen måste göras om.",
            "The audio device failed. The measurement must be repeated."))));

    private void FailTest(Exception exception)
    {
        if (stopped) return;
        try { StopTest(); } catch (Exception stopException) { System.Diagnostics.Debug.WriteLine(stopException); }
        Failed?.Invoke(this, new UoAudErrorEventArgs(exception.Message, exception));
    }

    public void StopTest()
    {
        if (stopped) return;
        stopped = true;
        timer.Stop();
        timer.Tick -= Tick;
        response.IsEnabled = action.IsEnabled = repeat.IsEnabled = false;
        response.BackgroundColor = Colors.LightGray;
        DetachLifecycle();
        if (player is not null) player.FatalPlayerError -= FatalPlayerError;
        try { player?.CloseStream(); }
        finally { source = null; }
    }

    private void AttachLifecycle()
    {
        ownerWindow = Window;
        if (ownerWindow is not null)
        {
            ownerWindow.Stopped += Interrupted;
            ownerWindow.Destroying += Interrupted;
        }
        for (Element? parent = Parent; parent is not null; parent = parent.Parent)
            if (parent is Page page) { ownerPage = page; page.Disappearing += Interrupted; break; }
    }

    private void DetachLifecycle()
    {
        if (ownerWindow is not null)
        {
            ownerWindow.Stopped -= Interrupted;
            ownerWindow.Destroying -= Interrupted;
            ownerWindow = null;
        }
        if (ownerPage is not null) { ownerPage.Disappearing -= Interrupted; ownerPage = null; }
    }

    private void Interrupted(object? sender, EventArgs args) => FailTest(new OperationCanceledException(
        Text("Mätningen avbröts när appen lämnades.", "The measurement was interrupted when the app was left.")));
}
