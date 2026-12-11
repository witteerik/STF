' Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

Namespace Audio.SoundPlayers

    ''' <summary>
    ''' An optional extension to iSoundPlayer for phase-continuous, adaptive signals.
    ''' Configure the normal STF player and mixer before starting a source.
    ''' </summary>
    Public Interface IStreamingSoundPlayer
        ReadOnly Property StreamingSampleRate As Integer
        ReadOnly Property StreamingOutputChannels As Integer
        ''' <summary>One software block's duration; excludes hardware/OS buffering.</summary>
        ReadOnly Property StreamingBufferDurationSeconds As Double
        ReadOnly Property IsStreaming As Boolean
        Sub StartStreaming(source As IAudioSampleSource)
        ''' <summary>
        ''' Detaches the source and silences subsequent blocks. Does not close the
        ''' device. Already queued device samples may still play; use CloseStream
        ''' when immediate cancellation is required. A source must supply its own
        ''' onset/offset ramps for normal completion.
        ''' </summary>
        Sub StopStreaming()
    End Interface

    ''' <summary>
    ''' Produces float samples in physical hardware-channel order, already routed
    ''' and calibrated (including the mixer's hardware-channel calibration gain).
    ''' This path does not apply BufferHolder's routing or gain a second time.
    ''' </summary>
    Public Interface IAudioSampleSource
        ReadOnly Property SampleRate As Integer
        ReadOnly Property OutputChannels As Integer
        ''' <summary>
        ''' Fill frameCount * OutputChannels samples, including zeros for unused
        ''' channels. Called serially on the audio thread. Must not block, allocate,
        ''' invoke the UI, or retain the buffer. Every value must be finite and in
        ''' [-1, 1]. Keep phase/envelope state across calls. After completion, return
        ''' silence until detached. Source time is rendered frames, not a DAC clock.
        ''' </summary>
        Sub Read(buffer As Single(), frameCount As Integer)
    End Interface
End Namespace
