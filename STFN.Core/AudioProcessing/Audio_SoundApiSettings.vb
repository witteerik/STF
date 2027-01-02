' License
' This project Is available free for noncommercial use under the PolyForm Noncommercial License 1.0.0.
' Commercial use requires a separate commercial license.See the `LICENSE` file for details.
' 
' Copyright (c) 2025 Erik Witte


Namespace Audio

    Public MustInherit Class AudioSettings

        Property SelectedInputDevice As Integer?
        Property SelectedOutputDevice As Integer?
        Property FramesPerBuffer As Integer
        MustOverride Overrides Function ToString() As String
        MustOverride Property NumberOfInputChannels() As Integer?
        MustOverride Property NumberOfOutputChannels() As Integer?
        Property AllowDefaultOutputDevice As Boolean?
        Property AllowDefaultInputDevice As Boolean?
        Public MustOverride Function GetSelectedOutputDeviceName() As String

    End Class

    Public Class AndroidAudioTrackPlayerSettings
        Inherits AudioSettings

        Public SelectedOutputDeviceName As String = ""
        Public SelectedInputDeviceName As String = ""

        Private _NumberOfInputChannels As Integer? = Nothing

        Public Overrides Property NumberOfInputChannels As Integer?
            Get
                Return _NumberOfInputChannels
            End Get
            Set(value As Integer?)
                _NumberOfInputChannels = value
            End Set
        End Property

        Private _NumberOfOutputChannels As Integer? = Nothing

        Public Overrides Property NumberOfOutputChannels As Integer?
            Get
                Return _NumberOfOutputChannels
            End Get
            Set(value As Integer?)
                _NumberOfOutputChannels = value
            End Set
        End Property

        Public Overrides Function ToString() As String
            Dim OutputString As String = "Selected sound settings:"

            If SelectedOutputDeviceName <> "" Then OutputString &= "Selected output device:" & vbLf & SelectedOutputDeviceName & vbCrLf
            If SelectedInputDeviceName <> "" Then OutputString &= "Selected input device:" & vbLf & SelectedInputDeviceName & vbCrLf
            OutputString &= "FramesPerBuffer: " & FramesPerBuffer

            Return OutputString
        End Function

        Public Overrides Function GetSelectedOutputDeviceName() As String
            Return SelectedOutputDeviceName
        End Function
    End Class


    ''' <summary>
    ''' One explicitly configured stereo USB output. The VID/PID identify the
    ''' model; a serial or physical hub port disambiguates units of that model.
    ''' Android's changing /dev/bus/usb device address is never a selector.
    ''' </summary>
    Public NotInheritable Class AndroidUsbDeviceSelector
        Public ReadOnly Property VendorId As Integer
        Public ReadOnly Property ProductId As Integer
        Public ReadOnly Property SerialNumber As String
        Public ReadOnly Property PhysicalPort As String

        Private Sub New(vendorId As Integer, productId As Integer, serialNumber As String, physicalPort As String)
            Me.VendorId = vendorId
            Me.ProductId = productId
            Me.SerialNumber = serialNumber
            Me.PhysicalPort = physicalPort
        End Sub

        Public Shared Function Parse(value As String) As AndroidUsbDeviceSelector
            If String.IsNullOrWhiteSpace(value) Then Throw New FormatException("Every USB output list entry must contain a device selector; empty entries are not skipped.")
            value = value.Trim()
            Dim marker = value.IndexOf("@"c)
            Dim model = If(marker < 0, value, value.Substring(0, marker))
            If Not System.Text.RegularExpressions.Regex.IsMatch(model, "\A[0-9a-fA-F]{4}:[0-9a-fA-F]{4}\z") Then
                Throw New FormatException("USB output '" & value & "' must use VID:PID, optionally followed by @serial:value or @port:bus-port.chain.")
            End If
            Dim vendor = Integer.Parse(model.Substring(0, 4), Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture)
            Dim product = Integer.Parse(model.Substring(5, 4), Globalization.NumberStyles.HexNumber, Globalization.CultureInfo.InvariantCulture)
            If vendor <> &H21B4 OrElse (product <> &H83 AndAlso product <> &H85) Then
                Throw New FormatException("AndroidUsb currently supports AudioQuest DragonFly Black (21b4:0083) and Cobalt (21b4:0085), not '" & model & "'.")
            End If

            Dim serial = ""
            Dim port = ""
            If marker >= 0 Then
                Dim qualifier = value.Substring(marker + 1)
                If qualifier.StartsWith("serial:", StringComparison.OrdinalIgnoreCase) Then
                    Dim encoded = qualifier.Substring(7)
                    If encoded.Contains(",") OrElse encoded.Contains("//") Then
                        Throw New FormatException("URI-escape commas and slashes in USB serial selectors, for example %2C and %2F.")
                    End If
                    Dim i = 0
                    While i < encoded.Length
                        If encoded(i) = "%"c Then
                            If i + 2 >= encoded.Length OrElse Not Uri.IsHexDigit(encoded(i + 1)) OrElse Not Uri.IsHexDigit(encoded(i + 2)) Then
                                Throw New FormatException("Invalid percent escape in USB serial selector '" & value & "'.")
                            End If
                            i += 2
                        End If
                        i += 1
                    End While
                    serial = Uri.UnescapeDataString(encoded)
                    If String.IsNullOrWhiteSpace(serial) OrElse serial.Any(Function(c) Char.IsControl(c)) Then
                        Throw New FormatException("A USB serial selector must contain a nonempty serial number without control characters.")
                    End If
                ElseIf qualifier.StartsWith("port:", StringComparison.OrdinalIgnoreCase) Then
                    port = NormalizePhysicalPort(qualifier.Substring(5))
                Else
                    Throw New FormatException("Unknown USB selector qualifier in '" & value & "'. Use @serial:value or @port:bus-port.chain.")
                End If
            End If
            Return New AndroidUsbDeviceSelector(vendor, product, serial, port)
        End Function

        Friend Shared Function NormalizePhysicalPort(value As String) As String
            Dim parts = value.Split("-"c)
            Dim bus As UInteger
            If parts.Length <> 2 OrElse Not UInteger.TryParse(parts(0), Globalization.NumberStyles.None, Globalization.CultureInfo.InvariantCulture, bus) OrElse bus = 0 Then
                Throw New FormatException("A physical USB port must have the form bus-port.chain, for example 1-1.2. Copy the port from STF's device listing.")
            End If
            Dim portParts = parts(1).Split("."c)
            If portParts.Length = 0 OrElse portParts.Length > 7 Then Throw New FormatException("A USB physical port chain must contain between one and seven port numbers.")
            Dim normalized As New List(Of String)
            For Each part In portParts
                Dim portNumber As Byte
                If Not Byte.TryParse(part, Globalization.NumberStyles.None, Globalization.CultureInfo.InvariantCulture, portNumber) OrElse portNumber = 0 Then
                    Throw New FormatException("USB physical port numbers must be between 1 and 255.")
                End If
                normalized.Add(portNumber.ToString(Globalization.CultureInfo.InvariantCulture))
            Next
            Return bus.ToString(Globalization.CultureInfo.InvariantCulture) & "-" & String.Join(".", normalized)
        End Function

        Public Function Matches(device As AndroidUsbDeviceIdentity) As Boolean
            Return device IsNot Nothing AndAlso device.VendorId = VendorId AndAlso device.ProductId = ProductId AndAlso
                (SerialNumber = "" OrElse String.Equals(SerialNumber, device.SerialNumber, StringComparison.Ordinal)) AndAlso
                (PhysicalPort = "" OrElse String.Equals(PhysicalPort, device.PhysicalPort, StringComparison.Ordinal))
        End Function

        Public Overrides Function ToString() As String
            Dim model = VendorId.ToString("x4", Globalization.CultureInfo.InvariantCulture) & ":" & ProductId.ToString("x4", Globalization.CultureInfo.InvariantCulture)
            If SerialNumber <> "" Then Return model & "@serial:" & Uri.EscapeDataString(SerialNumber)
            If PhysicalPort <> "" Then Return model & "@port:" & PhysicalPort
            Return model
        End Function
    End Class

    ''' <summary>
    ''' Authorized USB discovery information. DeviceKey identifies the current
    ''' connection only; SerialNumber/PhysicalPort determine persistent routing.
    ''' </summary>
    Public NotInheritable Class AndroidUsbDeviceIdentity
        Public ReadOnly Property DeviceKey As String
        Public ReadOnly Property VendorId As Integer
        Public ReadOnly Property ProductId As Integer
        Public ReadOnly Property SerialNumber As String
        Public ReadOnly Property PhysicalPort As String

        Public Sub New(deviceKey As String, vendorId As Integer, productId As Integer,
                       Optional serialNumber As String = "", Optional physicalPort As String = "")
            If String.IsNullOrWhiteSpace(deviceKey) Then Throw New ArgumentException("USB discovery must provide a current connection key.", NameOf(deviceKey))
            If vendorId < 0 OrElse vendorId > UShort.MaxValue OrElse productId < 0 OrElse productId > UShort.MaxValue Then
                Throw New ArgumentOutOfRangeException(NameOf(vendorId), "USB vendor and product IDs are unsigned 16-bit values.")
            End If
            Me.DeviceKey = deviceKey
            Me.VendorId = vendorId
            Me.ProductId = productId
            Me.SerialNumber = If(serialNumber, "")
            Me.PhysicalPort = If(String.IsNullOrEmpty(physicalPort), "", AndroidUsbDeviceSelector.NormalizePhysicalPort(physicalPort))
        End Sub

        Public Overrides Function ToString() As String
            Dim model = VendorId.ToString("x4", Globalization.CultureInfo.InvariantCulture) & ":" & ProductId.ToString("x4", Globalization.CultureInfo.InvariantCulture)
            Dim selectors As New List(Of String)
            If SerialNumber <> "" Then selectors.Add(model & "@serial:" & Uri.EscapeDataString(SerialNumber))
            If PhysicalPort <> "" Then selectors.Add(model & "@port:" & PhysicalPort)
            If selectors.Count = 0 Then selectors.Add(model & " (no serial or physical port available)")
            Return String.Join(" or ", selectors) & " [current connection " & DeviceKey & "]"
        End Function
    End Class

    ''' <summary>
    ''' Ordered, playback-only USB output settings. Entry n contributes logical
    ''' hardware channels 2*n+1 (left) and 2*n+2 (right), with n starting at zero.
    ''' The input selection is solely for talk-forward through AudioRecord.
    ''' </summary>
    Public NotInheritable Class AndroidUsbAudioPlayerSettings
        Inherits AudioSettings

        Public ReadOnly Property OrderedOutputDevices As IReadOnlyList(Of AndroidUsbDeviceSelector)
        Public Property SelectedInputDeviceName As String = ""
        Public Property UsbHardwareVolumeDb As Double = 0

        Public Sub New(outputs As IEnumerable(Of AndroidUsbDeviceSelector), Optional framesPerBuffer As Integer = 2048)
            If outputs Is Nothing Then Throw New ArgumentNullException(NameOf(outputs))
            Dim selectors = outputs.ToArray()
            If selectors.Length = 0 OrElse selectors.Any(Function(item) item Is Nothing) Then Throw New ArgumentException("Configure at least one nonempty USB output selector.", NameOf(outputs))
            Dim unique As New HashSet(Of String)(StringComparer.Ordinal)
            For Each item In selectors
                If Not unique.Add(item.ToString()) Then Throw New ArgumentException("A USB output selector is listed more than once: " & item.ToString(), NameOf(outputs))
            Next
            OrderedOutputDevices = Array.AsReadOnly(selectors)
            Me.FramesPerBuffer = framesPerBuffer
            AllowDefaultOutputDevice = False
            AllowDefaultInputDevice = True
            Validate()
        End Sub

        Public Overrides Property NumberOfOutputChannels As Integer?
            Get
                Return OrderedOutputDevices.Count * 2
            End Get
            Set(value As Integer?)
                If Not value.HasValue OrElse value.Value <> OrderedOutputDevices.Count * 2 Then Throw New ArgumentException("USB output channels are fixed at two per configured DAC.")
            End Set
        End Property

        Public Overrides Property NumberOfInputChannels As Integer?
            Get
                Return 0
            End Get
            Set(value As Integer?)
                If Not value.HasValue OrElse value.Value <> 0 Then Throw New ArgumentException("AndroidUsb does not provide general recording channels; its microphone is for talk-forward only.")
            End Set
        End Property

        Public Sub Validate()
            If AllowDefaultOutputDevice.GetValueOrDefault() Then Throw New InvalidOperationException("AndroidUsb never substitutes a default output. Set AllowDefaultOutputDevice = False.")
            If FramesPerBuffer < 64 OrElse FramesPerBuffer > 16384 OrElse (FramesPerBuffer And (FramesPerBuffer - 1)) <> 0 Then
                Throw New ArgumentException("AndroidUsb BufferSize must be a power of two between 64 and 16384 frames.")
            End If
            If Not Double.IsFinite(UsbHardwareVolumeDb) OrElse UsbHardwareVolumeDb > 0 OrElse UsbHardwareVolumeDb < -127.99609375 Then
                Throw New ArgumentOutOfRangeException(NameOf(UsbHardwareVolumeDb), "UsbHardwareVolumeDb must be a finite UAC1 hardware attenuation from -127.99609375 to 0 dB. The connected DAC must also support the requested value exactly.")
            End If
        End Sub

        Public Shared Function ParseHeader(lines As IEnumerable(Of String), Optional sourceDescription As String = "AudioSystemSpecification.txt") As AndroidUsbAudioPlayerSettings
            If lines Is Nothing Then Throw New ArgumentNullException(NameOf(lines))
            Dim values As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            For Each sourceLine In lines
                Dim line = If(sourceLine, "").Split(New String() {"//"}, StringSplitOptions.None)(0).Trim()
                If line = "" Then Continue For
                If line.StartsWith("<New transducer setup>", StringComparison.Ordinal) Then Exit For
                Dim separator = line.IndexOf("="c)
                If separator <= 0 Then Throw New FormatException("Invalid AndroidUsb setting in " & sourceDescription & ": " & line)
                Dim key = line.Substring(0, separator).Trim()
                Dim value = line.Substring(separator + 1).Trim()
                Select Case key.ToLowerInvariant()
                    Case "outputdevice", "outputdevices", "inputdevice", "buffersize", "allowdefaultoutputdevice", "allowdefaultinputdevice", "usbhardwarevolumedb"
                    Case Else
                        Throw New FormatException("Unknown AndroidUsb setting '" & key & "' in " & sourceDescription & ". Use InputDevice only for talk-forward; input recording and input-device lists are not supported.")
                End Select
                If Not values.TryAdd(key, value) Then Throw New FormatException("AndroidUsb setting '" & key & "' is repeated in " & sourceDescription & ".")
            Next
            If values.ContainsKey("OutputDevice") = values.ContainsKey("OutputDevices") Then
                Throw New FormatException("Specify exactly one OutputDevice or one ordered OutputDevices list for AndroidUsb in " & sourceDescription & ".")
            End If
            Dim outputText = If(values.ContainsKey("OutputDevices"), values("OutputDevices"), values("OutputDevice"))
            Dim outputEntries = outputText.Split(","c)
            If values.ContainsKey("OutputDevice") AndAlso outputEntries.Length <> 1 Then Throw New FormatException("Use OutputDevices, not OutputDevice, when listing several USB DACs.")
            Dim selectors = outputEntries.Select(Function(entry) AndroidUsbDeviceSelector.Parse(entry)).ToArray()
            Dim buffer = 2048
            If values.ContainsKey("BufferSize") AndAlso Not Integer.TryParse(values("BufferSize"), Globalization.NumberStyles.Integer, Globalization.CultureInfo.InvariantCulture, buffer) Then
                Throw New FormatException("AndroidUsb BufferSize must be an integer frame count.")
            End If
            Dim settings As New AndroidUsbAudioPlayerSettings(selectors, buffer)
            If values.ContainsKey("InputDevice") Then settings.SelectedInputDeviceName = values("InputDevice")
            For Each key In New String() {"AllowDefaultOutputDevice", "AllowDefaultInputDevice"}
                If Not values.ContainsKey(key) Then Continue For
                Dim enabled As Boolean
                If Not Boolean.TryParse(values(key), enabled) Then Throw New FormatException(key & " must be True or False.")
                If key = "AllowDefaultOutputDevice" Then settings.AllowDefaultOutputDevice = enabled Else settings.AllowDefaultInputDevice = enabled
            Next
            Dim hardwareDb As Double
            If Not values.ContainsKey("UsbHardwareVolumeDb") OrElse Not Double.TryParse(values("UsbHardwareVolumeDb"), Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, hardwareDb) Then
                Throw New FormatException("AndroidUsb requires an explicit UsbHardwareVolumeDb value, for example UsbHardwareVolumeDb = 0. Android media-volume percentages do not control this backend.")
            End If
            settings.UsbHardwareVolumeDb = hardwareDb
            settings.Validate()
            Return settings
        End Function

        Public Function ResolveDevices(devices As IEnumerable(Of AndroidUsbDeviceIdentity)) As IReadOnlyList(Of AndroidUsbDeviceIdentity)
            Validate()
            If devices Is Nothing Then Throw New ArgumentNullException(NameOf(devices))
            Dim connected = devices.ToArray()
            If connected.Any(Function(device) device Is Nothing) OrElse connected.Select(Function(device) device.DeviceKey).Distinct(StringComparer.Ordinal).Count() <> connected.Length Then
                Throw New ArgumentException("USB discovery must contain distinct, nonempty connection identities.", NameOf(devices))
            End If
            Dim available = String.Join(Environment.NewLine, connected.Select(Function(device) device.ToString()))
            If available = "" Then available = "No compatible USB devices are available."
            Dim result As New List(Of AndroidUsbDeviceIdentity)
            Dim used As New HashSet(Of String)(StringComparer.Ordinal)
            For index = 0 To OrderedOutputDevices.Count - 1
                Dim selector = OrderedOutputDevices(index)
                Dim matches = connected.Where(Function(device) selector.Matches(device)).ToArray()
                If matches.Length <> 1 Then
                    Dim reason = If(matches.Length = 0, "was not found", "matches several connected DACs; specify a unique @serial: or @port: selector")
                    Throw New InvalidOperationException("Configured USB output " & (index + 1).ToString(Globalization.CultureInfo.InvariantCulture) & " ('" & selector.ToString() & "') " & reason & ". No output channels were reassigned." & Environment.NewLine & "Available devices:" & Environment.NewLine & available)
                End If
                If Not used.Add(matches(0).DeviceKey) Then Throw New InvalidOperationException("Several USB output selectors resolve to the same connected DAC. Each configured output must identify a separate device.")
                result.Add(matches(0))
            Next
            Return result.AsReadOnly()
        End Function

        Public Function GetDeviceIndexForChannel(channel As Integer) As Integer
            ValidateChannel(channel)
            Return (channel - 1) \ 2
        End Function

        Public Function GetChannelWithinDevice(channel As Integer) As Integer
            ValidateChannel(channel)
            Return ((channel - 1) Mod 2) + 1
        End Function

        Private Sub ValidateChannel(channel As Integer)
            If channel < 1 OrElse channel > NumberOfOutputChannels.Value Then Throw New ArgumentOutOfRangeException(NameOf(channel), "The logical hardware channel is outside the configured USB output list.")
        End Sub

        Public Sub ValidateHardwareChannels(channels As IEnumerable(Of Integer))
            If channels Is Nothing Then Throw New ArgumentNullException(NameOf(channels))
            Dim values = channels.ToArray()
            If values.Length = 0 OrElse values.Distinct().Count() <> values.Length Then Throw New ArgumentException("USB transducer hardware channels must be nonempty and distinct.")
            For Each channel In values
                ValidateChannel(channel)
            Next
        End Sub

        Public Overrides Function GetSelectedOutputDeviceName() As String
            Return String.Join(", ", OrderedOutputDevices.Select(Function(device) device.ToString()))
        End Function

        Public Overrides Function ToString() As String
            Return "Android direct USB outputs (in channel order): " & GetSelectedOutputDeviceName() & Environment.NewLine &
                "Output channels: " & NumberOfOutputChannels.Value.ToString(Globalization.CultureInfo.InvariantCulture) & Environment.NewLine &
                "UsbHardwareVolumeDb: " & UsbHardwareVolumeDb.ToString(Globalization.CultureInfo.InvariantCulture) & Environment.NewLine &
                "Talk-forward input: " & SelectedInputDeviceName & Environment.NewLine & "FramesPerBuffer: " & FramesPerBuffer.ToString(Globalization.CultureInfo.InvariantCulture)
        End Function
    End Class


End Namespace
