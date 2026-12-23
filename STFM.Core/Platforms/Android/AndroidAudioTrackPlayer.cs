// License
// This project is available free for noncommercial use under the PolyForm Noncommercial License 1.0.0.
// Commercial use requires a separate commercial license.See the `LICENSE` file for details.
// 
// Copyright (c) 2025 Erik Witte


using Android.Media;
using STFN.Core.Audio;
using STFN.Core.Audio.Formats;
using STFN.Core.Audio.SoundPlayers;
using STFN.Core.Audio.SoundScene;
using System.Runtime.Versioning;
using STFN.Core;
using Android.Content;


namespace STFM
{

    public class AndroidAudioTrackPlayer : STFN.Core.Audio.SoundPlayers.iSoundPlayer, IStreamingSoundPlayer
    {

        public static async Task<bool> InitializeAudioTrackBasedPlayer()
        {

            // We now need to check that the requested devices exist, which could not be done in STFN, since the Android AudioTrack do not exist there.

            // Getting available devices
            // Getting the AudioSettings from the first available transducer
            List<AudioSystemSpecification> AllTranducers = Globals.StfBase.AvaliableTransducers;
            AndroidAudioTrackPlayerSettings currentAudioSettings = null;
            if (AllTranducers.Count > 0)
            {
                currentAudioSettings = (AndroidAudioTrackPlayerSettings)AllTranducers[0].ParentAudioApiSettings;
            }
            else
            {
                await Messager.MsgBoxAsync("No transducer has been defined in the audio system specifications file.\n\n" +
                    "Please add a transducer specification and restart the app!\n\n" +
                    "Unable to start the application. Press OK to close the app.", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                return false;
            }

            if (currentAudioSettings.AllowDefaultOutputDevice.HasValue == false)
            {
                await Messager.MsgBoxAsync("The AllowDefaultOutputDevice behaviour must be specified in the audio system specifications file.\n\n" +
                    "Please add either of the following to the settings of the intended media player:\n\n" +
                    "Use either:\nAllowDefaultOutputDevice = True\nor\nAllowDefaultOutputDevice = False\n\n" +
                    "Unable to start the application. Press OK to close the app.", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                return false;
            }

            if (currentAudioSettings.AllowDefaultInputDevice.HasValue == false)
            {
                await Messager.MsgBoxAsync("The AllowDefaultInputDevice behaviour must be specified in the audio system specifications file.\n\n" +
                    "Please add either of the following to the settings of the intended media player:\n\n" +
                    "Use either:\nAllowDefaultInputDevice = True\nor\nAllowDefaultInputDevice = False\n\n" +
                    "Unable to start the application. Press OK to close the app.", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                return false;
            }

            // Setting up the mixers
            int OutputChannels;
            int InputChannels;

            // Selects the transducer indicated in the settings file
            if (AndroidAudioTrackPlayer.CheckIfDeviceExists(currentAudioSettings.SelectedOutputDeviceName, true) == true)
            {
                // Getting the actual number of channels on the device
                OutputChannels = AndroidAudioTrackPlayer.GetNumberChannelsOnDevice(currentAudioSettings.SelectedOutputDeviceName, true);
            }
            else
            {
                if (currentAudioSettings.AllowDefaultOutputDevice.Value == true)
                {
                    await Messager.MsgBoxAsync("Unable to find the correct sound device!\nThe following audio device should be used:\n\n'" + currentAudioSettings.SelectedOutputDeviceName + "'\n\nClick OK to use the default audio output device instead!\n\n" +
                        "IMPORTANT: Sound tranducer calibration and/or routing may not be correct!", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                }
                else
                {
                    await Messager.MsgBoxAsync("Unable to find the correct sound device!\nThe following audio device should be used:\n\n'" + currentAudioSettings.SelectedOutputDeviceName + "'\n\nPlease connect the correct sound device and restart the app!\n\nPress OK to close the app.", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                    return false;
                }

                // Unable to use the intended device. Assuming 2 output channels. TODO: There is probably a better way to get the actual number of channels in the device automatically selected for the output and input sound streams!
                OutputChannels = 2;
            }

            // Selects the input source indicated in the settings file
            if (AndroidAudioTrackPlayer.CheckIfDeviceExists(currentAudioSettings.SelectedInputDeviceName, false) == true)
            {
                // Getting the actual number of channels on the device
                InputChannels = AndroidAudioTrackPlayer.GetNumberChannelsOnDevice(currentAudioSettings.SelectedInputDeviceName, false);
            }
            else
            {
                if (currentAudioSettings.AllowDefaultInputDevice.Value == true)
                {
                    await Messager.MsgBoxAsync("Unable to find the correct sound input device!\nThe following audio input device should be used:\n\n'" + currentAudioSettings.SelectedInputDeviceName + "'\n\nClick OK to use the default audio input device instead!\n\n" +
                        "IMPORTANT: Sound calibration and/or routing may not be correct!", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                }
                else
                {
                    await Messager.MsgBoxAsync("Unable to find the correct sound input device!\nThe following audio input device should be used:\n\n'" + currentAudioSettings.SelectedInputDeviceName + "'\n\nPlease connect the correct sound input device and restart the app!\n\nPress OK to close the app.", Messager.MsgBoxStyle.Exclamation, "Warning!", "OK");
                    return false;
                }

                // Unable to use the intended device. Assuming 2 input channel. TODO: There is probably a better way to get the actual number of channels in the device automatically selected for the output and input sound streams!
                InputChannels = 2;
            }

            for (int i = 0; i < AllTranducers.Count; i++)
            {
                AllTranducers[i].ParentAudioApiSettings.NumberOfOutputChannels = Math.Max(OutputChannels, 0);
                AllTranducers[i].ParentAudioApiSettings.NumberOfInputChannels = Math.Max(InputChannels, 0);
                AllTranducers[i].SetupMixer();
            }

            if (Globals.StfBase.SoundPlayer == null)
            {
                await Messager.MsgBoxAsync("Silence notifications and other interruptions before testing. " +
                    "STF adjusts media volume only. If you use Do Not Disturb, make sure it allows media audio.",
                    Messager.MsgBoxStyle.Information, "Before audio testing", "OK");

                // Initiates the sound player with the mixer of the first available transducer
                DuplexMixer SelectedMixer = AllTranducers[0].Mixer;

                // Creating the player if not already created
                Globals.StfBase.SoundPlayer = new STFM.AndroidAudioTrackPlayer(ref currentAudioSettings, ref SelectedMixer);
            }

            return true;

        }



        private AndroidAudioTrackPlayerSettings AudioSettings = null;

        private DuplexMixer Mixer;
        public DuplexMixer GetMixer()
        {
            return Mixer;
        }


        private IAudioSampleSource? streamingSource;
        private float[] streamingBuffer = Array.Empty<float>();
        private int streamingUnderrunCount;
        private bool streamingBlockWritten;

        public int StreamingSampleRate => SampleRate;
        public int StreamingOutputChannels => Mixer.GetHighestOutputChannel();
        public double StreamingBufferDurationSeconds => (double)AudioSettings.FramesPerBuffer / SampleRate;
        public bool IsStreaming => Volatile.Read(ref streamingSource) is not null;

        public void StartStreaming(IAudioSampleSource source)
        {
            ArgumentNullException.ThrowIfNull(source);
            if (source.SampleRate != SampleRate || source.OutputChannels != StreamingOutputChannels ||
                source.SampleRate <= 0 || source.OutputChannels <= 0 || AudioSettings.FramesPerBuffer <= 0)
                throw new ArgumentException("The source format does not match the configured STF output stream.");
            // AudioTrack's sparse channel mask packs channels, whereas STF buffers
            // use hardware indices. Refuse this ambiguous configuration.
            if (Mixer.OutputRouting.Count != StreamingOutputChannels ||
                Enumerable.Range(1, StreamingOutputChannels).Any(channel => !Mixer.OutputRouting.ContainsKey(channel)))
                throw new NotSupportedException("Adaptive AudioTrack playback requires contiguous hardware channels starting at channel 1.");
            if (IsStreaming) throw new InvalidOperationException("A streaming source is already active.");
            if (!IsPlaying)
            {
                CurrentFormat = new WaveFormat(SampleRate, 32, source.OutputChannels, "",
                    WaveFormat.WaveFormatEncodings.IeeeFloatingPoints);
                StartPlayer();
            }
            var track = audioTrack as AudioTrack
                ?? throw new InvalidOperationException("The configured AudioTrack could not be opened.");
            // setPreferredDevice only accepts a routing request. Wait while
            // sending silence until Android reports the selected hardware route.
            var routeDeadline = System.Diagnostics.Stopwatch.StartNew();
            while (!IsRequiredOutputRoute(track) && routeDeadline.ElapsedMilliseconds < 1500)
                Thread.Sleep(10);
            if (!IsRequiredOutputRoute(track) || !CheckAudioSettings())
            {
                CloseStream();
                throw new InvalidOperationException("The configured audio device or calibrated volume could not be established.");
            }
            var preparedBuffer = new float[AudioSettings.FramesPerBuffer * source.OutputChannels];
            bool taken = false;
            try
            {
                callbackSpinLock.Enter(ref taken);
                ResetLegacyOutput();
                streamingBuffer = preparedBuffer;
                streamingUnderrunCount = track.UnderrunCount;
                streamingBlockWritten = false;
                Volatile.Write(ref streamingSource, source);
            }
            finally { if (taken) callbackSpinLock.Exit(); }
        }

        public void StopStreaming()
        {
            if (Volatile.Read(ref streamingSource) is null) return;
            bool taken = false;
            try
            {
                callbackSpinLock.Enter(ref taken);
                Volatile.Write(ref streamingSource, null);
                ResetLegacyOutput();
            }
            finally { if (taken) callbackSpinLock.Exit(); }
        }

        // The caller holds callbackSpinLock. Never resume pre-streaming sounds.
        private void ResetLegacyOutput()
        {
            NewSound = null;
            OutputSoundA = SilentSound;
            OutputSoundB = SilentSound;
            PositionA = PositionB = CrossFadeProgress = 0;
            CurrentOutputSound = OutputSounds.OutputSoundA;
        }

        private void FailStreamingLocked()
        {
            if (Interlocked.Exchange(ref streamingSource, null) is null) return;
            ResetLegacyOutput();
            // Handlers can dispose this player; do not call them under its lock.
            var handlers = FatalPlayerError;
            ThreadPool.QueueUserWorkItem(_ => handlers?.Invoke());
        }

        // Generation is performed under callbackSpinLock; platform writes are
        // outside it so cancellation can detach even if the device stops draining.
        private bool PrepareStreamingBufferLocked(AudioTrack track, IAudioSampleSource source)
        {
            try
            {
                if (streamingBlockWritten && track.UnderrunCount != streamingUnderrunCount)
                    throw new InvalidOperationException("AudioTrack underrun during adaptive playback.");
                Array.Clear(streamingBuffer);
                source.Read(streamingBuffer, AudioSettings.FramesPerBuffer);
                foreach (float sample in streamingBuffer)
                    if (!float.IsFinite(sample) || Math.Abs(sample) > 1f)
                        throw new InvalidOperationException("Invalid adaptive audio sample.");
                return true;
            }
            catch
            {
                FailStreamingLocked();
                runBufferLoop = false;
                runAudioCheckLoop = false;
                try { track.Pause(); track.Flush(); } catch { }
                return false;
            }
        }

        private void WriteStreamingBuffer(AudioTrack track, IAudioSampleSource source, float[] buffer)
        {
            try
            {
                if (!runBufferLoop || !ReferenceEquals(Volatile.Read(ref streamingSource), source)) return;
                int offset = 0;
                long writeStarted = System.Diagnostics.Stopwatch.GetTimestamp();
                while (offset < buffer.Length)
                {
                    if (!runBufferLoop) return;
                    int count = track.Write(buffer, offset, buffer.Length - offset, WriteMode.NonBlocking);
                    if (count < 0) throw new InvalidOperationException("AudioTrack rejected an adaptive audio buffer.");
                    if (count == 0)
                    {
                        if (System.Diagnostics.Stopwatch.GetElapsedTime(writeStarted).TotalSeconds > 1)
                            throw new InvalidOperationException("AudioTrack stopped accepting adaptive audio.");
                        Thread.Sleep(1);
                    }
                    offset += count;
                }
                buffersSent++;
                if (!streamingBlockWritten) streamingUnderrunCount = track.UnderrunCount;
                streamingBlockWritten = true;
            }
            catch
            {
                // Stop() deliberately interrupts the writer. This is cancellation,
                // and must not raise a delayed failure in the next session.
                if (!runBufferLoop) return;
                bool taken = false;
                try
                {
                    callbackSpinLock.Enter(ref taken);
                    if (!ReferenceEquals(streamingSource, source)) return;
                    FailStreamingLocked();
                    runBufferLoop = false;
                    runAudioCheckLoop = false;
                    try { track.Pause(); track.Flush(); } catch { }
                }
                finally { if (taken) callbackSpinLock.Exit(); }
            }
        }

        private bool IsRequiredOutputRoute(AudioTrack track)
        {
            var device = AndroidPlaybackChecks.GetOutput(track, out _);
            return device is not null &&
                AudioSettings.SelectedOutputDeviceName == device.ProductName + "+" + device.Type;
        }

        private Thread? bufferThread;
        private Thread? audioCheckThread;

        private void StopWorkerThreads(AudioTrack track)
        {
            runBufferLoop = false;
            runAudioCheckLoop = false;
            if (track.PlayState == PlayState.Playing) track.Stop();
            // Stop unblocks a blocking Write. Join before releasing/reusing the
            // track so an old writer cannot resume in a new test session.
            if (bufferThread is not null && bufferThread != Thread.CurrentThread && !bufferThread.Join(2000))
                throw new InvalidOperationException("The audio writer did not stop.");
            if (audioCheckThread is not null && audioCheckThread != Thread.CurrentThread && !audioCheckThread.Join(2000))
                throw new InvalidOperationException("The audio monitor did not stop.");
        }

        //Se documentation for AudioTrack at: https://developer.android.com/reference/android/media/AudioTrack

        bool iSoundPlayer.WideFormatSupport { get { return true; } }

        private bool raisePlaybackBufferTickEvents = false;
        bool iSoundPlayer.RaisePlaybackBufferTickEvents
        {
            get { return raisePlaybackBufferTickEvents; }
            set { raisePlaybackBufferTickEvents = value; }
        }

        private bool equalPowerCrossFade = true;
        bool iSoundPlayer.EqualPowerCrossFade
        {
            get { return equalPowerCrossFade; }
            set { equalPowerCrossFade = value; }
        }

        public event iSoundPlayer.MessageFromPlayerEventHandler MessageFromPlayer;
        public event iSoundPlayer.StartedSwappingOutputSoundsEventHandler StartedSwappingOutputSounds;
        public event iSoundPlayer.FinishedSwappingOutputSoundsEventHandler FinishedSwappingOutputSounds;
        public event iSoundPlayer.FatalPlayerErrorEventHandler FatalPlayerError;

        public bool IsPlaying
        {
            get
            {
                if (audioTrack != null)
                {
                    AudioTrack castAudioTrack = (AudioTrack)audioTrack;
                    if (castAudioTrack.PlayState == PlayState.Playing)
                    {
                        return true;
                    }
                }
                return false;
            }
        }

        private double? currentOverlapDuration = null;

        private void SetOverlapDuration(double Duration)
        {
            currentOverlapDuration = Duration;

            //Enforcing at least one sample overlap
            OverlapFrameCount = (int)Math.Max(1, (double)SampleRate * Duration);

        }

        public double GetOverlapDuration()
        {
            return _OverlapFrameCount / SampleRate;
        }

        STFN.Core.Audio.Formats.WaveFormat CurrentFormat = null;


        Object audioTrack = null; // This is declared as an Object instead of AudioTrack since it will otherwise register an error in the Visual Studio editor.

        private System.Threading.SpinLock callbackSpinLock = new System.Threading.SpinLock();
        private readonly object audioCheckLock = new();

        private STFN.Core.Audio.BufferHolder[] OutputSoundA;
        private STFN.Core.Audio.BufferHolder[] OutputSoundB;
        private STFN.Core.Audio.BufferHolder[] NewSound;
        private STFN.Core.Audio.BufferHolder[] SilentSound;

        private float[] OverlapFadeInArray;
        private float[] OverlapFadeOutArray;

        private int PositionA;
        private int PositionB;
        private int CrossFadeProgress;

        private OutputSounds CurrentOutputSound = OutputSounds.OutputSoundA;
        private enum OutputSounds
        {
            OutputSoundA,
            OutputSoundB,
            FadingToB,
            FadingToA,
        }

        private float[] SilentBuffer = new float[512];
        private float[] PlaybackBuffer = new float[512];
        int NumberOfOutputChannels; // This corresponds to the number higest numbered physical output channel on the selected device.
        int SampleRate;

        volatile bool runBufferLoop = false;
        int buffersSent = 0;

        volatile bool runAudioCheckLoop = false;
        private volatile bool audioSettingsVerified;

        volatile bool runTalkBackLoop = true;

        [SupportedOSPlatform("Android31.0")]
        public AndroidAudioTrackPlayer(ref AndroidAudioTrackPlayerSettings AudioSettings, ref DuplexMixer Mixer)
        {
            this.AudioSettings = AudioSettings;
            this.Mixer = Mixer;
        }


        [SupportedOSPlatform("Android31.0")]
        void StartPlayer()
        {

            if (DeviceInfo.Current.Platform == DevicePlatform.Android)
            {

                // A format change must not leave the old writer/monitor running.
                if (audioTrack is AudioTrack previous)
                {
                    StopWorkerThreads(previous);
                    previous.Release();
                    previous.Dispose();
                    audioTrack = null;
                }
                audioSettingsVerified = false;
                this.SampleRate = (int)CurrentFormat.SampleRate;
                NumberOfOutputChannels = Mixer.GetHighestOutputChannel();

                if (currentOverlapDuration == null) { currentOverlapDuration = 0.05; } // This value is default, set only on first call
                SetOverlapDuration(currentOverlapDuration.Value);

                SilentBuffer = new float[AudioSettings.FramesPerBuffer * NumberOfOutputChannels];
                PlaybackBuffer = new float[AudioSettings.FramesPerBuffer * NumberOfOutputChannels];

                // Cretaing a ChannelIndexMask representing the output channels
                // Define a bit array containing boolean values for channels 1-32 ?
                // https://developer.android.com/reference/android/media/AudioFormat.Builder#setChannelIndexMask(int)

                List<bool> channelInclusionList = new List<bool>();
                for (int c = 1; c <= Mixer.GetHighestOutputChannel(); c++)
                {
                    if (Mixer.OutputRouting.ContainsKey(c))
                    {
                        channelInclusionList.Add(true);
                    }
                    else
                    {
                        // Maybe this will also require true, and that silent buffers are sent to these channels. Probably it will work with false, but then the Buffer stucture may need to be adjusted 
                        channelInclusionList.Add(false);
                    }
                }

                System.Collections.BitArray bitArray = new System.Collections.BitArray(channelInclusionList.ToArray()); // channel 1, channel 2, ...

                // This is how a hard coded eight channel system channel mask would look
                //System.Collections.BitArray bitArray_NotUsed = new System.Collections.BitArray(new bool[] { true, true, true, true, true, true, true, true }); // channel 1, channel 2, ...

                // Create a byte array with length of 4 (32 bits)
                byte[] bytes = new byte[4];

                // Copy bits from the BitArray to the byte array
                bitArray.CopyTo(bytes, 0);

                // Convert byte array to integer
                int ChannelIndexMask = BitConverter.ToInt32(bytes, 0);

                // Create AudioTrack with PCM float format using AudioTrack.Builder
                var audioTrackBuilder = new AudioTrack.Builder();

                audioTrackBuilder.SetAudioFormat(new AudioFormat.Builder()
                    .SetEncoding(Android.Media.Encoding.PcmFloat)
                    .SetSampleRate((int)CurrentFormat.SampleRate)
                    .SetChannelIndexMask(ChannelIndexMask)
                    .Build());

                audioTrackBuilder.SetBufferSizeInBytes(sizeof(float) * NumberOfOutputChannels * AudioSettings.FramesPerBuffer);

                audioTrackBuilder.SetAudioAttributes(new Android.Media.AudioAttributes.Builder()
                    .SetUsage(AudioUsageKind.Media)
                    .SetContentType(AudioContentType.Music)
                    .Build());

                audioTrackBuilder.SetPerformanceMode(AudioTrackPerformanceMode.None);
                audioTrackBuilder.SetTransferMode(AudioTrackMode.Stream);

                // Building the audio tracks
                audioTrack = audioTrackBuilder.Build();

                buffersSent = 0;

                AudioTrack castAudioTrack = (AudioTrack)audioTrack;

                //Setting both sounds to silent sound
                SilentSound = [new STFN.Core.Audio.BufferHolder(NumberOfOutputChannels, AudioSettings.FramesPerBuffer)];
                ResetLegacyOutput();

                castAudioTrack.SetStartThresholdInFrames(2);

                // Start the AudioTrack
                castAudioTrack.Play();

                // Sets the output device
                CheckAndSetRequiredMainOutputDevice();

                // Starting the loop that supplied samples tothe AudioTrack on a new thread
                runBufferLoop = true;
                bufferThread = new Thread(new ThreadStart(BufferLoop)) { IsBackground = true };
                bufferThread.Start();

                // Staring the loop that ensures correct player settings
                runAudioCheckLoop = true;
                audioCheckThread = new Thread(new ThreadStart(AudioSettingsCheckLoop)) { IsBackground = true };
                audioCheckThread.Start();

            }
        }

        private void CheckWaveFormat(int? BitDepth, WaveFormat.WaveFormatEncodings? Encoding)
        {

            List<WaveFormat.WaveFormatEncodings> SupportedWaveFormatEncodings = new List<WaveFormat.WaveFormatEncodings> { WaveFormat.WaveFormatEncodings.PCM, WaveFormat.WaveFormatEncodings.IeeeFloatingPoints };
            List<int> SupportedSoundBitDepths = new List<int> { 16, 32 };

            if (Encoding != null)
            {
                if (SupportedWaveFormatEncodings.Contains(Encoding.Value) == false)
                {
                    throw new Exception("Unable to start the sound AndroidAudioTrackPlayer. Unsupported audio encoding.");
                }
            }
            if (BitDepth != null)
            {
                if (SupportedSoundBitDepths.Contains(BitDepth.Value) == false)
                {
                    throw new Exception("Unable to start the sound AndroidAudioTrackPlayer. Unsupported audio bit depth.");
                }
            }
        }

        [SupportedOSPlatform("Android31.0")]
        public void ChangePlayerSettings(AudioSettings AudioApiSettings, int? SampleRate, int? BitDepth, WaveFormat.WaveFormatEncodings? Encoding, double? OverlapDuration, DuplexMixer Mixer, iSoundPlayer.SoundDirections? SoundDirection, bool ReOpenStream, bool ReStartStream, bool? ClippingIsActivated)
        {

            // Inactivating any active talkback 
            runTalkBackLoop = false;

            bool WasPlaying = false;

            if (audioTrack is AudioTrack previousTrack)
            {
                WasPlaying = previousTrack.PlayState == PlayState.Playing;
                StopWorkerThreads(previousTrack);
                StopStreaming();
                previousTrack.Release();
                previousTrack.Dispose();
                audioTrack = null;
            }
            else StopStreaming();

            if (AudioApiSettings != null)
            {
                this.AudioSettings = (AndroidAudioTrackPlayerSettings)AudioApiSettings;
            }

            if (SampleRate != null)
            {
                this.SampleRate = SampleRate.Value;
                // And also updating the sample rate in the current format (by changing it to a new instance, as SampleRate is ReadOnly)
                if (CurrentFormat != null)
                {
                    CurrentFormat = new WaveFormat(SampleRate.Value, CurrentFormat.BitDepth, CurrentFormat.Channels, "", CurrentFormat.Encoding);
                }
            }

            CheckWaveFormat(BitDepth, Encoding);

            //'Updating values
            //  If PortAudioApiSettings IsNot Nothing Then SetApiAndDevice(PortAudioApiSettings, True)

            if (Mixer != null)
            {
                this.Mixer = Mixer;
            }

            // I would like to update the NumberOfOutputChannels here but it crashed the calibrationapp, don't know why, but probably a threading problem...
            //if (this.Mixer != null)
            //{
            //    // Updating the number of output channels
            //    NumberOfOutputChannels = Mixer.GetHighestOutputChannel();
            //}

            if (OverlapDuration != null)
            {
                SetOverlapDuration(OverlapDuration.Value);
            }

            // SoundDirection is ignored, since this class is only PlaybackOnly

            // ClippingIsActivated is ignored for now (This player should clip all data at Int32.Max and Min values)


            if (WasPlaying || (ReStartStream && CurrentFormat is not null))
            {
                StartPlayer();
            }

        }

        public void CloseStream()
        {
            runBufferLoop = false;
            runAudioCheckLoop = false;
            if (audioTrack is AudioTrack track) StopWorkerThreads(track);
            StopStreaming();
        }

        public void Dispose()
        {
            runBufferLoop = false;
            runAudioCheckLoop = false;
            if (audioTrack is AudioTrack track)
            {
                StopWorkerThreads(track);
                StopStreaming();
                track.Release();
                track.Dispose();
                audioTrack = null;
            }
        }

        public void FadeOutPlayback()
        {
            StopStreaming();
            //Doing fade out by swapping to SilentSound
            NewSound = SilentSound;
        }

        public Sound GetRecordedSound(bool ClearRecordingBuffer)
        {
            throw new NotImplementedException("The AndroidAudioTrackPlayer cannot record sound.");
        }

        [SupportedOSPlatform("Android31.0")]
        public bool SwapOutputSounds(ref Sound NewOutputSound, bool Record, bool AppendRecordedSound)
        {
            StopStreaming();

            if (NewOutputSound == null)
            {
                return false;
            }

            if (NewOutputSound.WaveData.LongestChannelSampleCount == 0)
            {
                return false;
            }

            if (CurrentFormat == null)
            {
                CurrentFormat = NewOutputSound.WaveFormat;
                StartPlayer();
            }

            CheckWaveFormat(NewOutputSound.WaveFormat.BitDepth, NewOutputSound.WaveFormat.Encoding);

            if (NewOutputSound.WaveFormat.IsEqual(ref CurrentFormat, true, true, true, true) == false)
            {
                CurrentFormat = NewOutputSound.WaveFormat;
                StartPlayer();
            }

            if (IsPlaying == false)
            {
                // Raising event FatalPlayerError
                FatalPlayerError?.Invoke();
                return false;
            }

            double BitdepthScaling;
            switch (NewOutputSound.WaveFormat.Encoding)
            {
                case WaveFormat.WaveFormatEncodings.PCM:
                    switch (NewOutputSound.WaveFormat.BitDepth)
                    {
                        case 16:
                            // Dividing by short.MaxValue to get the range +/- unity
                            BitdepthScaling = 1 / short.MaxValue;
                            break;

                        default:
                            throw new NotImplementedException("Unsupported bit depth");
                            break;
                    }
                    break;

                case WaveFormat.WaveFormatEncodings.IeeeFloatingPoints:
                    switch (NewOutputSound.WaveFormat.BitDepth)
                    {
                        case 32:
                            // No scaling, already in 32 bit floats
                            BitdepthScaling = 1;
                            break;

                        default:
                            throw new NotImplementedException("Unsupported bit depth");
                            break;
                    }
                    break;

                default:
                    throw new NotImplementedException("Unsupported bit encoding");
                    break;
            }

            //'Setting NewSound to the NewOutputSound to indicate that the output sound should be swapped by the callback
            NewSound = STFN.Core.Audio.BufferHolder.CreateBufferHoldersOnNewThread(ref NewOutputSound, ref Mixer, AudioSettings.FramesPerBuffer, ref NumberOfOutputChannels, BitdepthScaling);

            //Exports the output sound
            if (NewOutputSound != null)
            {
                if (Globals.StfBase.LogAllPlayedSoundFiles == true)
                {
                    string logFilePath = Logging.GetSoundFileExportLogPath(Mixer.GetOutputRoutingToString());
                    NewOutputSound.WriteWaveFile(ref logFilePath);
                }
            }

            return true;

        }

        private void BufferLoop()
        {

            AudioTrack castAudioTrack = (AudioTrack)audioTrack;
            int localFramesPerBuffer = AudioSettings.FramesPerBuffer;
            double checkTimesPerBuffer = 5;
            int bufferNeedCheckInterval = (int)(((double)1000 * ((double)localFramesPerBuffer / (double)CurrentFormat.SampleRate)) / checkTimesPerBuffer);

            do
            {

                if (castAudioTrack != null)
                {
                    if (castAudioTrack.State == AudioTrackState.Initialized)
                    {
                        try
                        {
                            int buffersPlayed = (int)System.Math.Floor((double)castAudioTrack.PlaybackHeadPosition / (double)localFramesPerBuffer);
                            int buffersAheadOfPlayback = 2;

                            if ((buffersSent - buffersAheadOfPlayback) < buffersPlayed)
                            {
                                // Let Android establish the route, but do not consume
                                // test samples before the first successful volume check.
                                if (audioSettingsVerified)
                                    NewSoundBuffer(castAudioTrack);
                                else if (castAudioTrack.Write(SilentBuffer, 0, SilentBuffer.Length, WriteMode.Blocking) == SilentBuffer.Length)
                                    buffersSent++;
                            };
                        }
                        catch (Exception)
                        {
                            //throw;
                        }
                    }
                    else
                    {
                        // Stops the loop if castAudioTrack no longer refers to any instance, or is in a non-initialized state
                        if (castAudioTrack.State == AudioTrackState.Initialized)
                        {
                            runBufferLoop = false;
                        }
                    }
                }
                else
                {
                    // Stops the loop if castAudioTrack no longer refers to any instance, or is in a non-initialized state
                    runBufferLoop = false;
                }
                Thread.Sleep(bufferNeedCheckInterval);
            } while (runBufferLoop == true);
        }

        [SupportedOSPlatform("Android31.0")]
        private void AudioSettingsCheckLoop()
        {
            while (runAudioCheckLoop)
            {
                if (!CheckAudioSettings())
                {
                    if (runAudioCheckLoop)
                    {
                        Dispose();
                        FatalPlayerError?.Invoke();
                    }
                    return;
                }
                audioSettingsVerified = true;
                Thread.Sleep(500);
            }
        }

        [SupportedOSPlatform("Android31.0")]
        public bool CheckAudioSettings()
        {
            // Startup and the monitor can check concurrently. Android service
            // calls can block, so do not hold a spin lock across them.
            lock (audioCheckLock)
            {
                if (!runAudioCheckLoop || audioTrack is not AudioTrack track)
                    return false;

                try
                {
                    // Do not start a second pair of worker threads from the monitor.
                    // Unity track gain and the calibrated system media index are independent.
                    if (track.State != AudioTrackState.Initialized || track.PlayState != PlayState.Playing ||
                        track.StreamType != Android.Media.Stream.Music || track.SetVolume(1f) != TrackStatus.Success)
                        return false;

                    if (Android.App.Application.Context.GetSystemService(Context.AudioService) is not AudioManager manager ||
                        !CheckAndSetRequiredMainOutputDevice(manager))
                        return false;

                    CheckTalkBackAudioDevice(manager);
                    return AndroidPlaybackChecks.EnsureMediaVolume(manager, Mixer.HostVolumeOutputLevel, IsStreaming);
                }
                catch (Java.Lang.SecurityException ex)
                {
                    // Device policy may restrict even media volume. Never proceed
                    // with an unverified level or request global DND access here.
                    System.Diagnostics.Debug.WriteLine(ex);
                    Messager.MsgBox("Android blocked access to audio settings. Check that media playback is allowed " +
                        "and the configured media volume is available, then retry.", Messager.MsgBoxStyle.Exclamation, "Audio settings");
                    return false;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine(ex);
                    Messager.MsgBox("Could not verify the audio device and media volume. " + ex.Message,
                        Messager.MsgBoxStyle.Exclamation, "Audio settings");
                    return false;
                }
            }
        }

        private void NewSoundBuffer(object castAudioTrack_in)
        {

            // Sending a buffer tick to the controller
            // Temporarily outcommented, until better solutions are fixed:
            // SendMessageToController(PlayBack.ISoundPlayerControl.MessagesFromSoundPlayer.NewBufferTick);

            // Declaring a spin lock taken variable
            bool spinLockTaken = false;

            bool playSilence = false;

            // Attempts to enter a spin lock to avoid multiple threads calling before complete
            callbackSpinLock.Enter(ref spinLockTaken);
            try
            {
            var source = Volatile.Read(ref streamingSource);
            if (source is not null)
            {
                var track = (AudioTrack)castAudioTrack_in;
                if (!PrepareStreamingBufferLocked(track, source)) return;
                var buffer = streamingBuffer;
                callbackSpinLock.Exit();
                spinLockTaken = false;
                WriteStreamingBuffer(track, source, buffer);
                return;
            }

            // Checking if the current sound should be swapped (if there is a new sound in NewSound)
            if (NewSound != null)
            {
                // Swapping sound
                switch (CurrentOutputSound)
                {
                    case OutputSounds.OutputSoundA:
                    case OutputSounds.FadingToA:
                        OutputSoundB = NewSound;
                        NewSound = null;
                        CurrentOutputSound = OutputSounds.FadingToB;
                        PositionB = 0;
                        break;

                    case OutputSounds.OutputSoundB:
                    case OutputSounds.FadingToB:
                        OutputSoundA = NewSound;
                        NewSound = null;
                        CurrentOutputSound = OutputSounds.FadingToA;
                        PositionA = 0;
                        break;
                }

                // Setting CrossFadeProgress to 0 since a new fade period has begun
                CrossFadeProgress = 0;

                // Raising event StartedSwappingOutputSounds
                StartedSwappingOutputSounds?.Invoke();
            }

            // Ignoring Checking current positions to see if an EndOfBufferAlert should be sent

            //Copying buffers 
            switch (CurrentOutputSound)
            {
                case OutputSounds.OutputSoundA:
                    if (PositionA >= OutputSoundA.Length)
                    {
                        playSilence = true;
                    }
                    else
                    {
                        PlaybackBuffer = OutputSoundA[PositionA].InterleavedSampleArray;
                        PositionA += 1;
                    }
                    break;

                case OutputSounds.OutputSoundB:

                    if (PositionB >= OutputSoundB.Length)
                    {
                        playSilence = true;
                    }
                    else
                    {
                        PlaybackBuffer = OutputSoundB[PositionB].InterleavedSampleArray;
                        PositionB += 1;
                    }
                    break;

                case OutputSounds.FadingToA:

                    if (PositionA < OutputSoundA.Length && PositionB < OutputSoundB.Length)
                    {
                        // Mixing sound A and B to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundB[PositionB].InterleavedSampleArray[j] * OverlapFadeOutArray[CrossFadeProgress] + OutputSoundA[PositionA].InterleavedSampleArray[j] * OverlapFadeInArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else if (PositionA < OutputSoundA.Length && PositionB >= OutputSoundB.Length)
                    {
                        // Copying only sound A to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundA[PositionA].InterleavedSampleArray[j] * OverlapFadeInArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else if (PositionA >= OutputSoundA.Length && PositionB < OutputSoundB.Length)
                    {
                        // Copying only sound B to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundB[PositionB].InterleavedSampleArray[j] * OverlapFadeOutArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else
                    {
                        // End of both sounds: Copying silence
                        CrossFadeProgress = FadeArrayLength();
                        playSilence = true;
                    }

                    PositionA += 1;
                    PositionB += 1;

                    if (CrossFadeProgress >= FadeArrayLength() - 1)
                    {
                        CurrentOutputSound = OutputSounds.OutputSoundA;
                        CrossFadeProgress = 0;

                        // Raising event FinishedSwappingOutputSounds
                        FinishedSwappingOutputSounds?.Invoke();

                    }
                    break;

                case OutputSounds.FadingToB:

                    if (PositionA < OutputSoundA.Length && PositionB < OutputSoundB.Length)
                    {
                        // Mixing sound A and B to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundB[PositionB].InterleavedSampleArray[j] * OverlapFadeInArray[CrossFadeProgress] + OutputSoundA[PositionA].InterleavedSampleArray[j] * OverlapFadeOutArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else if (PositionA < OutputSoundA.Length && PositionB >= OutputSoundB.Length)
                    {
                        // Copying only sound A to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundA[PositionA].InterleavedSampleArray[j] * OverlapFadeOutArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else if (PositionA >= OutputSoundA.Length && PositionB < OutputSoundB.Length)
                    {
                        // Copying only sound B to the buffer
                        for (int j = 0; j < PlaybackBuffer.Length; j++)
                        {
                            PlaybackBuffer[j] = OutputSoundB[PositionB].InterleavedSampleArray[j] * OverlapFadeInArray[CrossFadeProgress];
                            CrossFadeProgress += 1;
                        }
                    }
                    else
                    {
                        // End of both sounds: Copying silence
                        CrossFadeProgress = FadeArrayLength();
                        playSilence = true;
                    }

                    PositionA += 1;
                    PositionB += 1;

                    if (CrossFadeProgress >= FadeArrayLength() - 1)
                    {
                        CurrentOutputSound = OutputSounds.OutputSoundB;
                        CrossFadeProgress = 0;

                        // Raising event FinishedSwappingOutputSounds
                        FinishedSwappingOutputSounds?.Invoke();
                    }
                    break;
            }

            AudioTrack castAudioTrack = (AudioTrack)castAudioTrack_in;

            if (castAudioTrack != null)
            {
                if (castAudioTrack.State == AudioTrackState.Initialized)
                {

                    if (playSilence == false)
                    {
                        try
                        {

                            int retVal = castAudioTrack.Write(PlaybackBuffer, 0, PlaybackBuffer.Length, WriteMode.Blocking);
                            buffersSent += 1;

                            //Console.WriteLine(SilentBuffer.Length.ToString());
                            //Console.WriteLine(buffersSent + " " + retVal.ToString());

                            //if (retVal != PlaybackBuffer.Length)
                            //{

                            //    switch (retVal)
                            //    {
                            //        case -3: //AudioTrack.ErrorInvalidOperation
                            //            break;

                            //        case -2: //AudioTrack.ErrorBadValue
                            //            break;

                            //        case -6: //AudioTrack.ErrorDeadObject
                            //            break;

                            //        case -1: //AudioTrack.Error
                            //            break;

                            //        default:
                            //            break;
                            //    }
                            //}
                        }
                        catch (Exception)
                        {
                            //throw;
                        }
                    }
                    else
                    {
                        try
                        {

                            int retVal = castAudioTrack.Write(SilentBuffer, 0, SilentBuffer.Length, WriteMode.Blocking);
                            buffersSent += 1;

                            //Console.WriteLine(SilentBuffer.Length.ToString());
                            //Console.WriteLine(buffersSent + " " + retVal.ToString());

                            //if (retVal != SilentBuffer.Length)
                            //{

                            //    switch (retVal)
                            //    {
                            //        case -3: //AudioTrack.ErrorInvalidOperation
                            //            break;

                            //        case -2: //AudioTrack.ErrorBadValue
                            //            break;

                            //        case -6: //AudioTrack.ErrorDeadObject
                            //            break;

                            //        case -1: //AudioTrack.Error
                            //            break;

                            //        default:
                            //            break;
                            //    }
                            //}
                        }
                        catch (Exception)
                        {
                            //throw;
                        }
                    }
                }
                else
                {
                    //throw;
                }
            }
            else
            {
                //throw;
            }

            }
            finally { if (spinLockTaken) callbackSpinLock.Exit(); }
        }


        private int FadeArrayLength()
        {
            return NumberOfOutputChannels * _OverlapFrameCount;
        }


        private int _OverlapFrameCount;

        /// <summary>
        /// A value that holds the number of overlapping frames between two sounds. Setting this value automatically creates overlap fade arrays (OverlapFadeInArray and OverlapFadeOutArray).
        /// </summary>
        private int OverlapFrameCount
        {
            get
            {
                return _OverlapFrameCount;
            }
            set
            {
                try
                {
                    // Enforcing overlap fade length to be a multiple of FramesPerBuffer
                    _OverlapFrameCount = AudioSettings.FramesPerBuffer * (int)Math.Ceiling((double)value / AudioSettings.FramesPerBuffer);

                    int fadeArrayLength = NumberOfOutputChannels * (int)_OverlapFrameCount;

                    if (equalPowerCrossFade)
                    {

                        // Equal power fades

                        // fade in array
                        OverlapFadeInArray = new float[fadeArrayLength];
                        for (int n = 0; n < _OverlapFrameCount; n++)
                        {
                            for (int c = 0; c < NumberOfOutputChannels; c++)
                            {
                                OverlapFadeInArray[n * NumberOfOutputChannels + c] = (float)Math.Sqrt( n / (float)(_OverlapFrameCount - 1));
                            }
                        }

                        // fade out array
                        OverlapFadeOutArray = new float[fadeArrayLength];
                        for (int n = 0; n < _OverlapFrameCount; n++)
                        {
                            for (int c = 0; c < NumberOfOutputChannels; c++)
                            {
                                OverlapFadeOutArray[n * NumberOfOutputChannels + c] = (float)Math.Sqrt(1 - (float)((float)n / (float)(_OverlapFrameCount - 1)));
                            }
                        }

                    }
                    else
                    {

                        // Linear fading
                        // fade in array
                        OverlapFadeInArray = new float[fadeArrayLength];
                        for (int n = 0; n < _OverlapFrameCount; n++)
                        {
                            for (int c = 0; c < NumberOfOutputChannels; c++)
                            {
                                OverlapFadeInArray[n * NumberOfOutputChannels + c] = (float)n / (float)(_OverlapFrameCount - 1);
                            }
                        }

                        // fade out array
                        OverlapFadeOutArray = new float[fadeArrayLength];
                        for (int n = 0; n < _OverlapFrameCount; n++)
                        {
                            for (int c = 0; c < NumberOfOutputChannels; c++)
                            {
                                OverlapFadeOutArray[n * NumberOfOutputChannels + c] = (float)1 - (float)((float)n / (float)(_OverlapFrameCount - 1));
                            }
                        }

                    }
                }
                catch (Exception ex)
                {
                    //Messager.MsgBox(ex.ToString());
                }
            }
        }


        // Some helper functions

        /// <summary>
        /// Checks if an output or input sound device with the ProductName of DeviceProductName exist on the system. 
        /// </summary>
        /// <param name="DeviceProductNameAndType"></param>
        /// <returns>Returns true if output exists on the system, or false if not.</returns>
        [SupportedOSPlatform("Android31.0")]
        public static bool CheckIfDeviceExists(string DeviceProductNameAndType, bool IsOutput)
        {
            try
            {
                var audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager;
                AudioDeviceInfo[] devices;
                if (IsOutput == true)
                {
                    devices = audioManager.GetDevices(GetDevicesTargets.Outputs);
                }
                else
                {
                    devices = audioManager.GetDevices(GetDevicesTargets.Inputs);
                }

                foreach (var device in devices)
                {
                    if (device.ProductName != null)
                    {
                        string ProductName = device.ProductName;
                        string deviceType = device.Type.ToString();
                        string evaluationString = ProductName + "+" + deviceType;
                        if (evaluationString == DeviceProductNameAndType)
                        {
                            return true;
                        }
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                //Messager.MsgBox(ex.ToString());
                //throw;
                return false;
            }
        }

        /// <summary>
        /// Checks if the IntendedDevice exist on the system and returns the highest output or input channel count that the indicated device supports, or minus 1 if the device does not exist. 
        /// </summary>
        /// <param name="IntendedDevice"></param>
        /// <param name="IsOutput">Set to true for output channels or false for input channels.</param>
        /// <returns>Returns the highest number of channels or -1 if no device exists.</returns>
        [SupportedOSPlatform("Android31.0")]
        public static int GetNumberChannelsOnDevice(string IntendedDevice, bool IsOutput)
        {
            try
            {
                var audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager;

                GetDevicesTargets devicesTargets = GetDevicesTargets.Inputs;
                if (IsOutput == true)
                {
                    devicesTargets = GetDevicesTargets.Outputs;
                }

                var devices = audioManager.GetDevices(devicesTargets);

                foreach (var device in devices)
                {
                    if (device.ProductName != null)
                    {
                        if (device.ProductName + "+" + device.Type.ToString() == IntendedDevice)
                        {
                            int[] channelCounts = device.GetChannelCounts();
                            List<string> ChannelCountList = new List<string>();
                            foreach (int c in channelCounts)
                            {
                                ChannelCountList.Add(c.ToString());
                            }
                            return channelCounts.Max();
                        }
                    }
                }
                return -1;
            }
            catch (Exception ex)
            {
                //Messager.MsgBox(ex.ToString());
                //throw;
                return -1;
            }
        }


        /// <summary>
        /// Sets the output device to the first output device with a ProductName of DeviceProductName. 
        /// </summary>
        /// <returns>Returns true if the intended device was set, otherwise false.</returns>
        [SupportedOSPlatform("Android31.0")]
        public bool CheckAndSetRequiredMainOutputDevice(AudioManager audioManager = null)
        {

            try
            {

                AudioTrack castAudioTrack = (AudioTrack)audioTrack;

                // Trying to get the currently selected output device 
                if (audioManager == null) { audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager; }
                var devices = audioManager.GetDevices(GetDevicesTargets.Outputs);
                var CurrentlySelectedOutputDevice = AndroidPlaybackChecks.GetOutput(castAudioTrack, out bool mirrored);
                if (mirrored) return false;

                if (CurrentlySelectedOutputDevice != null)
                {
                    if (AudioSettings.SelectedOutputDeviceName == CurrentlySelectedOutputDevice.ProductName + "+" + CurrentlySelectedOutputDevice.Type.ToString())
                    {
                        return true;
                    }
                }

                if (IsStreaming) return false;

                // Trying to set the intended output device.
                foreach (var device in devices)
                {
                    if (device.ProductName != null)
                    {
                        string ProductName = device.ProductName;
                        string deviceType = device.Type.ToString();
                        string evaluationString = ProductName + "+" + deviceType;
                        if (evaluationString == AudioSettings.SelectedOutputDeviceName)
                        {
                            if (castAudioTrack.SetPreferredDevice(device) == true)
                            {
                                return true;
                            };
                        }
                    }
                }

                if (AudioSettings.AllowDefaultOutputDevice.Value == false)
                {
                    return false;
                }
                else
                {
                    // Leaves the default device (which should have been selected upon audio track creation
                    return true;
                }

            }
            catch (Exception ex)
            {
                return false;
            }
        }

        [SupportedOSPlatform("Android31.0")]
        public string GetAvaliableOutputDeviceNames()
        {

            var audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager;
            var devices = audioManager.GetDevices(GetDevicesTargets.Outputs);

            List<string> DeviceList = new List<string>();

            foreach (var device in devices)
            {
                string ProductName = device.ProductName.ToString();
                DeviceList.Add(ProductName);
            }

            return string.Join("\n", DeviceList);
        }

        [SupportedOSPlatform("Android31.0")]
        public static string GetAvaliableDeviceInformation()
        {
            var audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager;
            var devices = audioManager.GetDevices(GetDevicesTargets.All);

            List<string> DeviceList = new List<string>();

            foreach (var device in devices)
            {
                //DeviceList.Add(device.ToString() + " " + device.ProductNameFormatted + " " + (string)device.ProductName + " " + device.Type.ToString() + " " + (int)device.GetChannelCounts());

                int[] channelCounts = device.GetChannelCounts();
                List<string> ChannelCountList = new List<string>();
                foreach (int c in channelCounts)
                {
                    ChannelCountList.Add(c.ToString());
                }

                string ChannelCountString = string.Join("|", ChannelCountList);

                string DeviceType = device.Type.ToString();

                string ProductNameFormatted = device.ProductNameFormatted.ToString();

                string ProductName = (string)device.ProductName;

                //https://developer.android.com/reference/android/media/AudioDeviceInfo#getEncodings()
                Android.Media.Encoding[] Encodings = device.GetEncodings();
                List<string> EncodingList = new List<string>();
                foreach (Android.Media.Encoding en in Encodings)
                {
                    EncodingList.Add(en.ToString());
                }
                string EncodingString = string.Join("|", EncodingList);

                //DeviceList.Add(device.ToString() + ", " + ProductNameFormatted + ", " + ProductName + ", " + DeviceType + ", IsSink:" + device.IsSink.ToString() + ", IsSource:" + device.IsSource.ToString() + ", Channels " + ChannelCountString + "\n   Encodings: " + EncodingString);

                DeviceList.Add("Device: " + device.ToString() + ", ProductNameFormatted: " + ProductNameFormatted + ", ProductName:" + ProductName + ", DeviceType: " + DeviceType + ", IsSink:" + device.IsSink.ToString() + ", IsSource:" + device.IsSource.ToString() + ", Channels " + ChannelCountString + "\n   Encodings: " + EncodingString);

            }

            return string.Join("\n", DeviceList);

        }



        Object TalkbackAudioTrack = null; // This is declared as an Object instead of AudioTrack since it will otherwise register an error in the Visual Studio editor.
        Object TalkbackAudioRecord = null;
        int TalkbackBufferSize = 1024;


        [SupportedOSPlatform("Android31.0")]
        public void StartTalkback()
        {

            int talkbackSampleRate = 48000;
            if (CurrentFormat != null)
            {
                talkbackSampleRate = (int)CurrentFormat.SampleRate;
            }

            runTalkBackLoop = false;

            // (re-)Initializing audio
            if (TalkbackAudioTrack != null)
            {
                AudioTrack castPreviuosTalkbackAudioTrack = (AudioTrack)TalkbackAudioTrack;
                castPreviuosTalkbackAudioTrack.Stop();
                castPreviuosTalkbackAudioTrack.Release();
                castPreviuosTalkbackAudioTrack.Dispose();
                TalkbackAudioTrack = null;
            }

            if (TalkbackAudioRecord != null)
            {
                AudioRecord castPreviuosTalkbackAudioRecord = (AudioRecord)TalkbackAudioRecord;
                castPreviuosTalkbackAudioRecord.Stop();
                castPreviuosTalkbackAudioRecord.Release();
                castPreviuosTalkbackAudioRecord.Dispose();
                TalkbackAudioRecord = null;
            }

            // Creating an AudioTrack object for talkback
            var TackbackAudioTrackBuilder = new AudioTrack.Builder();

            TackbackAudioTrackBuilder.SetAudioFormat(new AudioFormat.Builder()
                .SetEncoding(Android.Media.Encoding.Pcm32bit)
                .SetSampleRate(talkbackSampleRate)
                .SetChannelMask(ChannelOut.Mono)
                .Build());

            TackbackAudioTrackBuilder.SetBufferSizeInBytes(TalkbackBufferSize);

            TackbackAudioTrackBuilder.SetAudioAttributes(new Android.Media.AudioAttributes.Builder()
                .SetUsage(AudioUsageKind.Media)
                .SetContentType(AudioContentType.Music)
                .Build());

            TackbackAudioTrackBuilder.SetPerformanceMode(AudioTrackPerformanceMode.None);
            TackbackAudioTrackBuilder.SetTransferMode(AudioTrackMode.Stream);

            // Building the audio tracks
            TalkbackAudioTrack = TackbackAudioTrackBuilder.Build();

            AudioTrack castTalkbackAudioTrack = (AudioTrack)TalkbackAudioTrack;

            castTalkbackAudioTrack.SetStartThresholdInFrames(2);

            // Start the AudioTrack
            castTalkbackAudioTrack.Play();

            TalkbackAudioRecord = new AudioRecord(AudioSource.Default, talkbackSampleRate, ChannelIn.Mono, Encoding.Pcm32bit, TalkbackBufferSize);

            AudioRecord castTalkbackAudioRecord = (AudioRecord)TalkbackAudioRecord;

            //var mics = castTalkbackAudioRecord.ActiveMicrophones;
            //castTalkbackAudioRecord.SetPreferredDevice()

            castTalkbackAudioRecord.StartRecording();

            // Starting loop
            Thread newThread = new Thread(new ThreadStart(TalkbackLoop));
            newThread.Start();

        }

        private float talkbackGain = 0;
        public float TalkbackGain
        {
            get
            {
                return talkbackGain;
            }
            set
            {
                talkbackGain = value;
            }
        }

        public bool SupportsTalkBack
        {
            get
            {
                return true;
            }
        }

        [SupportedOSPlatform("Android31.0")]
        private void TalkbackLoop()
        {

            AudioTrack castTalkbackAudioTrack = (AudioTrack)TalkbackAudioTrack;
            AudioRecord castTalkbackAudioRecord = (AudioRecord)TalkbackAudioRecord;
            runTalkBackLoop = true;

            // Checking that we have the right output device
            CheckTalkBackAudioDevice();

            byte[] talkbackBuffer = new byte[TalkbackBufferSize];

            int bytesEachLoop = TalkbackBufferSize / 10;
            int loopsPerBuffer = TalkbackBufferSize / bytesEachLoop;

            Android.Media.Audiofx.LoudnessEnhancer loudnessEnhancer = new Android.Media.Audiofx.LoudnessEnhancer(castTalkbackAudioTrack.AudioSessionId);
            loudnessEnhancer.SetTargetGain((int)(100 * talkbackGain));
            loudnessEnhancer.SetEnabled(true);
            castTalkbackAudioTrack.AttachAuxEffect(loudnessEnhancer.Id);
            castTalkbackAudioTrack.SetAuxEffectSendLevel(1);

            float lastTalkbackGainValue = talkbackGain;

            do
            {
                try
                {
                    //castTalkbackAudioTrack.SetVolume(talkbackGain);

                    if (lastTalkbackGainValue != talkbackGain)
                    {
                        loudnessEnhancer.SetTargetGain((int)(100 * talkbackGain));
                    }

                    for (int i = 0; i < loopsPerBuffer; i++)
                    {
                        int lastBytesRead = castTalkbackAudioRecord.Read(talkbackBuffer, i * bytesEachLoop, bytesEachLoop, 0);
                        int lastBytesWritten = castTalkbackAudioTrack.Write(talkbackBuffer, i * bytesEachLoop, bytesEachLoop, WriteMode.Blocking);
                    }

                }
                catch (Exception)
                {
                    runTalkBackLoop = false;
                }
            } while (runTalkBackLoop == true);
        }

        public void StopTalkback()
        {
            runTalkBackLoop = false;
        }

        [SupportedOSPlatform("Android31.0")]
        bool CheckTalkBackAudioDevice(AudioManager audioManager = null)
        {

            // Output device
            AudioTrack castTalkbackAudioTrack = (AudioTrack)TalkbackAudioTrack;

            if (castTalkbackAudioTrack == null)
            {
                // This means that the talkback is not active. Simply returns true.
                return true;
            }

            // Trying to get the currently selected output device 
            if (audioManager == null) { audioManager = Android.App.Application.Context.GetSystemService(Context.AudioService) as Android.Media.AudioManager; }
            var devices = audioManager.GetDevices(GetDevicesTargets.Outputs);
            AudioDeviceInfo CurrentlySelectedOutputDevice = castTalkbackAudioTrack.RoutedDevice;

            if (CurrentlySelectedOutputDevice != null)
            {
                if (AudioSettings.SelectedOutputDeviceName == CurrentlySelectedOutputDevice.ProductName + "+" + CurrentlySelectedOutputDevice.Type.ToString())
                {
                    return true;
                }
            }

            // Trying to set the intended output device.
            foreach (var device in devices)
            {
                if (device.ProductName != null)
                {
                    string ProductName = device.ProductName;
                    string deviceType = device.Type.ToString();
                    string evaluationString = ProductName + "+" + deviceType;
                    if (evaluationString == AudioSettings.SelectedOutputDeviceName)
                    {
                        if (castTalkbackAudioTrack.SetPreferredDevice(device) == true)
                        {
                            return true;
                        };
                    }
                }
            }

            if (AudioSettings.AllowDefaultOutputDevice.Value == false)
            {
                return false;
            }
            //Else, leaves the default device (which should have been selected upon audio track creation

            // Input device
            AudioRecord castTalkbackAudioRecord = (AudioRecord)TalkbackAudioRecord;

            if (castTalkbackAudioRecord == null)
            {
                // This means that the talkback is not active. Simply returns true. (This should not be needed since a null castTalkbackAudioTrack will be caught above)
                return true;
            }

            // Trying to get the currently selected output device 
            var inputDevices = audioManager.GetDevices(GetDevicesTargets.Inputs);
            AudioDeviceInfo CurrentlySelectedInputDevice = castTalkbackAudioRecord.RoutedDevice;

            if (CurrentlySelectedInputDevice != null)
            {
                if (AudioSettings.SelectedInputDeviceName == CurrentlySelectedInputDevice.ProductName + "+" + CurrentlySelectedInputDevice.Type.ToString())
                {
                    return true;
                }
            }

            // Trying to set the intended input device.
            foreach (var device in inputDevices)
            {
                if (device.ProductName != null)
                {
                    if (device.ProductName + "+" + device.Type.ToString() == AudioSettings.SelectedInputDeviceName)
                    {
                        if (castTalkbackAudioRecord.SetPreferredDevice(device) == true)
                        {
                            return true;
                        };
                    }
                }
            }

            if (AudioSettings.AllowDefaultInputDevice.Value == false)
            {
                return false;
            }
            //Else, leaves the default device (which should have been selected upon audio track creation

            return true;
        }

        public string GetAvaliableDeviceInfo()
        {
            return GetAvaliableDeviceInformation();
        }
    }



    /// <summary>
    /// Represents permission to access notification policy.
    /// </summary>
    public partial class AccessNotificationPolicy : Microsoft.Maui.ApplicationModel.Permissions.BasePermission
    {
        public override async Task<PermissionStatus> CheckStatusAsync()
        {
            var context = Android.App.Application.Context;

            var notificationManager = (Android.App.NotificationManager)context.GetSystemService(Android.Content.Context.NotificationService);

            if (Android.OS.Build.VERSION.SdkInt >= Android.OS.BuildVersionCodes.M
                && notificationManager.IsNotificationPolicyAccessGranted)
            {
                return PermissionStatus.Granted;
            }

            return PermissionStatus.Denied;
        }

        public override async Task<PermissionStatus> RequestAsync()
        {
            var status = await CheckStatusAsync();
            if (status == PermissionStatus.Granted)
            {
                return status;
            }

            //var intent2 = new Android.Content.Intent(Android.Provider.Settings.ExtraDoNotDisturbModeEnabled);
            //var intent3 = new Android.Content.Intent(Android.Provider.Settings.ActionVoiceControlDoNotDisturbMode);

            var intent = new Android.Content.Intent(Android.Provider.Settings.ActionNotificationPolicyAccessSettings);
            intent.AddFlags(Android.Content.ActivityFlags.NewTask);
            Android.App.Application.Context.StartActivity(intent);

            // After returning to the app, you should check the permission status again
            // This could be done by the user manually calling a method to check the status
            // after setting the permission from the settings.
            return PermissionStatus.Denied; // Temporary response, actual check should be done after returning to the app

        }

        public override void EnsureDeclared()
        {
            // Only hosts opting into ACCESS_NOTIFICATION_POLICY should use this helper.
        }

        public override bool ShouldShowRationale()
        {
            // For ACCESS_NOTIFICATION_POLICY, we typically won't show a rationale, as this
            // permission is granted through the system settings and not a standard permission request.
            return false;
        }

    }

}
