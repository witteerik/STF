using System.Globalization;
using Android.Content;
using Android.Hardware.Usb;
using Android.OS;
using OperationCanceledException = System.OperationCanceledException;
using Microsoft.Maui.ApplicationModel;
using Microsoft.Maui.ApplicationModel.DataTransfer;
using Microsoft.Maui.Storage;
using StfUsbAudioProbe.Models;
using StfUsbAudioProbe.Platforms.Android;

namespace StfUsbAudioProbe.Services;

public sealed class UsbProbeService : IAsyncDisposable, IDisposable
{
    private readonly Context _context = Android.App.Application.Context;
    private readonly UsbManager _manager;
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly object _stateSync = new();
    private readonly DiagnosticReport _report = new();
    private readonly UsbConnectionReceiver _receiver;
    private readonly List<Session> _sessions = new();
    private HashSet<string> _watchedPaths = new(StringComparer.Ordinal);
    private CancellationTokenSource? _operationCancellation;
    private CancellationTokenSource? _runCancellation;
    private Task? _monitorTask;
    private volatile bool _busy;
    private volatile bool _streaming;
    private int _disposeRequested;
    private string _status = "Connect the DragonFlys, then refresh devices.";
    private string _statusA = "A: idle";
    private string _statusB = "B: idle";
    private string _hardwareStatusA = "A: not read yet";
    private string _hardwareStatusB = "B: not read yet";
    private IReadOnlyList<UsbCandidate> _devices = Array.Empty<UsbCandidate>();

    public event Action? Changed;
    public bool IsBusy => _busy;
    public bool IsStreaming => _streaming;
    public string Status => _status;
    public string StatusA => _statusA;
    public string StatusB => _statusB;
    public string HardwareStatusA => _hardwareStatusA;
    public string HardwareStatusB => _hardwareStatusB;
    public IReadOnlyList<UsbCandidate> Devices => _devices;
    public string Report => _report.Snapshot();

    public UsbProbeService()
    {
        _manager = _context.GetSystemService(Context.UsbService) as UsbManager
            ?? throw new InvalidOperationException("Android's USB host service is unavailable.");
        _receiver = new UsbConnectionReceiver { Callback = OnUsbConnectionChanged };
        var filter = new IntentFilter(UsbManager.ActionUsbDeviceDetached);
        filter.AddAction(UsbManager.ActionUsbDeviceAttached);
        if (System.OperatingSystem.IsAndroidVersionAtLeast(33))
            _context.RegisterReceiver(_receiver, filter, ReceiverFlags.NotExported);
        else
        {
            // Android 12/12L: these USB attach/detach actions are protected
            // system broadcasts; the API 33 receiver flags are not available.
            _context.RegisterReceiver(_receiver, filter);
        }
        _report.Add("STF USB audio probe. Direct native USBFS; no AudioTrack fallback.");
        _report.Add($"App {AppInfo.Current.VersionString} ({AppInfo.Current.BuildString}); " +
            $"{Build.Manufacturer} {Build.Model}; Android {Build.VERSION.Release}; API {(int)Build.VERSION.SdkInt}; " +
            $"ABIs={string.Join(",", Build.SupportedAbis ?? Array.Empty<string>())}; " +
            $"process={System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture}; " +
            $"pointerBits={IntPtr.Size * 8}");
        _report.Add($"Firmware fingerprint: {Build.Fingerprint}");
        _report.Add("Digital levels are peak sine amplitude in dBFS, not dB HL or SPL. Hardware gain/mute are inherited unless the temporary hardware-gain option is selected. " +
            "Bench measurements only; no transducers worn. The two DACs do not share a sample clock.");
        LogRoutingSetting();
    }

    public Task RefreshAsync() => ExecuteOperationAsync("Refreshing devices", token =>
    {
        token.ThrowIfCancellationRequested();
        var result = (_manager.DeviceList?.Values ?? Array.Empty<UsbDevice>())
            .Where(IsSupported)
            .Select(device => new UsbCandidate(device.DeviceName,
                device.ProductName ?? (device.ProductId == 0x0083 ? "DragonFly Black" : "DragonFly Cobalt"),
                device.VendorId, device.ProductId, device.DeviceId, _manager.HasPermission(device)))
            .OrderBy(x => x.ProductId).ThenBy(x => x.DeviceName, StringComparer.Ordinal).ToArray();
        _devices = result;
        foreach (var device in result)
            _report.Add($"Detected {Describe(device)}; permission={device.HasPermission}.");
        _status = result.Length == 0 ? "No Black or Cobalt found. Check the hub and USB host connection."
            : $"Found {result.Length} compatible USB device(s). Select distinct paths for A and B.";
        _report.Add(_status);
        return Task.CompletedTask;
    });

    public Task InspectAsync(UsbCandidate? first, UsbCandidate? second) => ExecuteOperationAsync(
        "Inspecting USB descriptors", async token =>
        {
            var candidates = new[] { first, second }.Where(x => x != null).Cast<UsbCandidate>()
                .DistinctBy(x => x.DeviceName).ToArray();
            if (candidates.Length == 0)
                throw new InvalidOperationException("Select at least one device to inspect.");
            VerifyNativeLibrary();
            Watch(candidates.Select(x => x.DeviceName));
            foreach (var candidate in candidates)
            {
                var device = Resolve(candidate);
                await ObtainPermissionAsync(device, token).ConfigureAwait(false);
                await ProbeAsync(candidate, device, token).ConfigureAwait(false);
            }
            _status = "Descriptor inspection completed. The report contains the raw descriptors and native format selection.";
            _report.Add(_status);
        });

    public Task StartAsync(ProbeRequest request) => ExecuteOperationAsync("Preparing playback", async token =>
    {
        var targets = request.GetTargets();
        VerifyNativeLibrary();
        LogRoutingSetting();
        Watch(targets.Select(x => x.Device.DeviceName));
        _statusA = "A: idle";
        _statusB = "B: idle";
        _hardwareStatusA = targets.Any(x => x.Slot == "A") ? "A: waiting for playback setup" : "A: not selected in this test";
        _hardwareStatusB = targets.Any(x => x.Slot == "B") ? "B: waiting for playback setup" : "B: not selected in this test";
        _report.Add($"TEST BEGIN: {request.Selection}; rate=48000 Hz; level=" +
            $"{request.LevelDbfs.ToString("F1", CultureInfo.InvariantCulture)} dBFS; " +
            $"duration={request.DurationMilliseconds} ms; " +
            (request.ControlHardwareGain
                ? "hardware_mode=controlled; hardware_target=0 dB; mute=off; restore_original_controls=true. "
                : "hardware_mode=inherited; hardware_gain_and_mute=unchanged. ") +
            "Separate device clocks; start is not sample-synchronous.");

        // Complete BOTH permission dialogs and descriptor probes before starting
        // either device. Native start/stop alone owns all interface claims.
        foreach (var target in targets)
        {
            var device = Resolve(target.Device);
            await ObtainPermissionAsync(device, token).ConfigureAwait(false);
            await ProbeAsync(target.Device, device, token).ConfigureAwait(false);
        }

        try
        {
            foreach (var target in targets)
            {
                token.ThrowIfCancellationRequested();
                var device = Resolve(target.Device);
                IntPtr handle;
                var connection = _manager.OpenDevice(device)
                    ?? throw new IOException($"USB open failed for {target.Device.DeviceName}.");
                try
                {
                    int fd = connection.FileDescriptor;
                    if (fd < 0)
                        throw new IOException("Android returned an invalid USB file descriptor.");
                    _report.Add($"Starting {target.Slot}: {Describe(target.Device)}; " +
                        $"frequency={target.FrequencyHz} Hz; channel_mask={target.ChannelMask}.");
                    handle = await Task.Run(() => NativeUsb.Start(fd, target.FrequencyHz,
                        request.LevelDbfs, target.ChannelMask, request.DurationMilliseconds,
                        request.ControlHardwareGain)).ConfigureAwait(false);
                    // Track the handle before any later operation can fail.
                    _sessions.Add(new Session(target, handle));
                }
                finally
                {
                    // du_start duplicated fd. Close this original promptly so
                    // native's final close can synchronously tear down USB URBs.
                    connection.Close();
                    connection.Dispose();
                }
                token.ThrowIfCancellationRequested();
                SetSlot(target.Slot, $"{target.Slot}: native stream started");
            }
            _streaming = true;
            _status = $"Streaming {request.Selection} for up to {request.DurationMilliseconds / 1000} seconds.";
            _runCancellation = new CancellationTokenSource();
            var runToken = _runCancellation.Token;
            _monitorTask = Task.Run(() => MonitorAsync(runToken));
        }
        catch
        {
            await StopCoreAsync("Start did not complete; stopping every opened stream.").ConfigureAwait(false);
            throw;
        }
    });

    public async Task StopAsync(string reason = "Stopped by user")
    {
        // This takes effect even while Start/Inspect owns _gate and is waiting
        // for the permission dialog. Native calls are completed before teardown.
        lock (_stateSync)
        {
            _operationCancellation?.Cancel();
            _runCancellation?.Cancel();
        }
        await _gate.WaitAsync().ConfigureAwait(false);
        try
        {
            _busy = true;
            _status = "Stopping USB streams…";
            Notify();
            await StopCoreAsync(reason).ConfigureAwait(false);
        }
        finally
        {
            _busy = false;
            _gate.Release();
            Notify();
        }
    }

    public async Task ShareReportAsync()
    {
        if (IsBusy || IsStreaming)
            throw new InvalidOperationException("Stop the test before sharing the report.");
        string path = Path.Combine(FileSystem.CacheDirectory,
            $"STF-USB-Audio-{DateTime.Now:yyyyMMdd-HHmmss}.txt");
        await File.WriteAllTextAsync(path, Report).ConfigureAwait(false);
        await MainThread.InvokeOnMainThreadAsync(() => Share.Default.RequestAsync(new ShareFileRequest
        {
            Title = "USB audio diagnostic report",
            File = new ShareFile(path, "text/plain")
        }));
    }

    private async Task ExecuteOperationAsync(string label, Func<CancellationToken, Task> operation)
    {
        ObjectDisposedException.ThrowIf(_disposeRequested != 0, this);
        if (!await _gate.WaitAsync(0).ConfigureAwait(false))
            throw new InvalidOperationException("Another USB operation is already in progress.");
        CancellationTokenSource? cancellation = null;
        try
        {
            if (_sessions.Count != 0)
                throw new InvalidOperationException("Stop playback before refreshing, inspecting, or starting another test.");
            cancellation = new CancellationTokenSource();
            lock (_stateSync)
                _operationCancellation = cancellation;
            _busy = true;
            _status = label;
            Notify();
            await operation(cancellation.Token).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            _status = "USB operation cancelled.";
            _report.Add(_status);
            throw;
        }
        catch (Exception ex)
        {
            _status = ex.Message;
            _report.Add($"ERROR: {ex}");
            throw;
        }
        finally
        {
            lock (_stateSync)
            {
                if (ReferenceEquals(_operationCancellation, cancellation))
                    _operationCancellation = null;
                cancellation?.Dispose();
                if (_sessions.Count == 0)
                    _watchedPaths.Clear();
            }
            _busy = false;
            _gate.Release();
            Notify();
        }
    }

    private void VerifyNativeLibrary()
    {
        string? nativeDirectory = _context.ApplicationInfo?.NativeLibraryDir;
        string? nativePath = string.IsNullOrEmpty(nativeDirectory)
            ? null : Path.Combine(nativeDirectory, "libdualusb.so");
        _report.Add($"Native library check: libdualusb.so; " +
            $"process={System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture}; " +
            $"pointerBits={IntPtr.Size * 8}; " +
            $"nativeDirectory={nativeDirectory ?? "(unavailable)"}; fileOnDisk={File.Exists(nativePath)}.");
        try
        {
            NativeUsb.VerifyLibraryLoaded();
        }
        catch (Exception ex) when (ex is DllNotFoundException or BadImageFormatException or EntryPointNotFoundException)
        {
            throw new InvalidOperationException(
                "The probe's native USB library (libdualusb.so) could not be loaded or is outdated. " +
                "Run Native/build-native.ps1 (or build-native.sh), then rebuild and reinstall StfUsbAudioProbe. No USB stream was started. " +
                "The diagnostic log includes the library path, process architecture, and original error.", ex);
        }
        _report.Add("Native USB library load check passed.");
    }

    private async Task ObtainPermissionAsync(UsbDevice device, CancellationToken token)
    {
        _status = $"Requesting USB access: {device.ProductName ?? device.DeviceName}";
        _report.Add($"Requesting USB permission for {device.DeviceName}.");
        Notify();
        await UsbPermissionReceiver.RequestAsync(_context, _manager, device, token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        _report.Add($"USB permission granted for {device.DeviceName}.");
    }

    private async Task ProbeAsync(UsbCandidate candidate, UsbDevice device, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        using var connection = _manager.OpenDevice(device)
            ?? throw new IOException($"USB open failed for {candidate.DeviceName}.");
        try
        {
            string serial;
            try { serial = device.SerialNumber ?? "(not supplied)"; }
            catch (Exception ex) { serial = $"(unavailable: {ex.Message})"; }
            _report.Add($"Inspecting {Describe(candidate)}; serial={serial}.");
            byte[] descriptors = connection.GetRawDescriptors() ?? Array.Empty<byte>();
            _report.Add($"Android raw descriptors ({descriptors.Length} bytes) for {candidate.DeviceName}:\n" +
                Convert.ToHexString(descriptors));
            string probe = await Task.Run(() => NativeUsb.Probe(connection.FileDescriptor), token).ConfigureAwait(false);
            _report.Add($"Native probe {candidate.DeviceName}: {probe}");
            token.ThrowIfCancellationRequested();
        }
        finally
        {
            connection.Close();
        }
    }

    private async Task MonitorAsync(CancellationToken token)
    {
        int ticks = 0;
        try
        {
            while (true)
            {
                await Task.Delay(250, token).ConfigureAwait(false);
                await _gate.WaitAsync(token).ConfigureAwait(false);
                try
                {
                    if (_sessions.Count == 0)
                        return;
                    string? finishReason = null;
                    ++ticks;
                    foreach (var session in _sessions)
                    {
                        var status = NativeUsb.GetStatus(session.Handle);
                        session.LastStatus = status;
                        SetSlot(session.Target.Slot, $"{session.Target.Slot}: {status.Display}");
                        SetHardwareStatus(session, status, afterCleanup: false);
                        if (ticks % 4 == 0 || status.Failed || status.Finished)
                            _report.Add($"Status {session.Target.Slot}: {status.Json}");
                        if (status.Failed)
                            finishReason = $"Output {session.Target.Slot} failed: {status.Error}. Stopping both outputs.";
                        else if (status.Finished && finishReason == null)
                            finishReason = "Test duration completed. Both outputs stopped.";
                    }
                    if (finishReason != null)
                    {
                        _busy = true;
                        Notify();
                        await StopCoreAsync(finishReason).ConfigureAwait(false);
                        _busy = false;
                        return;
                    }
                }
                catch (Exception ex)
                {
                    _report.Add($"Monitor error: {ex}");
                    await StopCoreAsync($"USB monitor failed: {ex.Message}").ConfigureAwait(false);
                    _busy = false;
                    return;
                }
                finally
                {
                    _gate.Release();
                    Notify();
                }
            }
        }
        catch (OperationCanceledException) { }
    }

    // Caller owns _gate. No await of _monitorTask here: this can be called by
    // the monitor itself. All native destruction runs off the UI thread.
    private async Task StopCoreAsync(string reason)
    {
        lock (_stateSync)
            _runCancellation?.Cancel();
        // Parallel stop requests let both drivers ramp down/cancel together.
        var cleanupProblems = new System.Collections.Concurrent.ConcurrentQueue<string>();
        var stops = _sessions.Select(session => Task.Run(() =>
        {
            IntPtr handle = session.TakeHandle();
            if (handle == IntPtr.Zero)
                return;
            try
            {
                session.LastStatus = NativeUsb.Finish(handle);
                _report.Add($"Final status after cleanup {session.Target.Slot}: {session.LastStatus.Json}");
                if (!string.IsNullOrEmpty(session.LastStatus.CleanupWarning))
                {
                    cleanupProblems.Enqueue(session.LastStatus.CleanupWarning);
                    _report.Add($"Cleanup warning {session.Target.Slot}: {session.LastStatus.CleanupWarning}");
                }
            }
            catch (Exception ex)
            {
                // du_finish consumes the pointer even on an error return.
                // Never attempt another stop using this session's old handle.
                cleanupProblems.Enqueue(ex.Message);
                _report.Add($"Native cleanup report error {session.Target.Slot}: {ex}");
            }
        })).ToArray();
        await Task.WhenAll(stops).ConfigureAwait(false);
        foreach (var session in _sessions)
        {
            string detail = session.LastStatus?.Display ?? "no final counters";
            SetSlot(session.Target.Slot, $"{session.Target.Slot}: stopped · {detail}");
            if (session.LastStatus != null)
                SetHardwareStatus(session, session.LastStatus, afterCleanup: true);
        }
        _sessions.Clear();
        lock (_stateSync)
        {
            _runCancellation?.Dispose();
            _runCancellation = null;
            _watchedPaths.Clear();
        }
        _streaming = false;
        _status = cleanupProblems.IsEmpty ? reason
            : reason + " Cleanup could not be fully confirmed; see the report and reconnect the DACs.";
        _report.Add($"TEST STOP: {_status}");
    }

    private void LogRoutingSetting()
    {
        try
        {
            string value = Android.Provider.Settings.Secure.GetString(_context.ContentResolver,
                "usb_audio_automatic_routing_disabled") ?? "unset";
            _report.Add($"Android USB automatic routing disabled (Settings.Secure): {value}. Setting read only; no settings changed by this app.");
            if (value != "1")
                _report.Add("Preparation: enable Developer options → Disable USB audio routing, then reconnect the DACs. " +
                    "Automatic Android audio routing can interfere with direct USB applications.");
        }
        catch (Exception ex)
        {
            _report.Add($"USB automatic-routing setting could not be read: {ex.Message}");
        }
    }

    private UsbDevice Resolve(UsbCandidate candidate)
    {
        var device = _manager.DeviceList?.Values.FirstOrDefault(x =>
            x.DeviceName == candidate.DeviceName && x.DeviceId == candidate.DeviceId &&
            x.VendorId == candidate.VendorId && x.ProductId == candidate.ProductId);
        return device ?? throw new IOException($"{candidate.ProductName} at {candidate.DeviceName} is no longer connected. Refresh devices.");
    }

    private void Watch(IEnumerable<string> paths)
    {
        lock (_stateSync)
            _watchedPaths = paths.ToHashSet(StringComparer.Ordinal);
    }

    private void OnUsbConnectionChanged(string action, string? path)
    {
        if (_disposeRequested != 0)
            return;
        _report.Add($"USB {(action == UsbManager.ActionUsbDeviceDetached ? "detached" : "attached")}: {path ?? "unknown device"}.");
        bool relevant;
        lock (_stateSync)
            relevant = path != null && _watchedPaths.Contains(path);
        if (action == UsbManager.ActionUsbDeviceDetached && relevant)
            _ = StopAfterDetachAsync(path!);
        Notify();
    }

    private async Task StopAfterDetachAsync(string path)
    {
        try { await StopAsync($"USB device disconnected: {path}. Both outputs stopped.").ConfigureAwait(false); }
        catch (Exception ex) { _report.Add($"Detach cleanup failed: {ex}"); }
    }

    private static bool IsSupported(UsbDevice device) => device.VendorId == 0x21b4 &&
        device.ProductId is 0x0083 or 0x0085;

    private static string Describe(UsbCandidate device) =>
        $"{device.ProductName}; path={device.DeviceName}; device_id={device.DeviceId}; " +
        $"VID=0x{device.VendorId:X4}; PID=0x{device.ProductId:X4}";

    private void SetSlot(string slot, string text)
    {
        if (slot == "A") _statusA = text;
        else _statusB = text;
    }

    private void SetHardwareStatus(Session session, NativeSnapshot status, bool afterCleanup)
    {
        string text = $"{session.Target.Slot} [{session.Target.Device.DeviceName}]: {status.HardwareAtStart}";
        if (afterCleanup)
            text += " " + status.HardwareRestoration;
        if (session.Target.Slot == "A") _hardwareStatusA = text;
        else _hardwareStatusB = text;
        if (!session.HardwareStartLogged)
        {
            _report.Add($"Hardware settings at test start {session.Target.Slot} [{session.Target.Device.DeviceName}]: {status.HardwareAtStart}");
            session.HardwareStartLogged = true;
        }
    }

    private void Notify() => Changed?.Invoke();

    public async ValueTask DisposeAsync()
    {
        if (Interlocked.Exchange(ref _disposeRequested, 1) != 0)
            return;
        await StopAsync("Application disposed").ConfigureAwait(false);
        if (_monitorTask != null)
            await _monitorTask.ConfigureAwait(false);
        _context.UnregisterReceiver(_receiver);
        _receiver.Dispose();
        _manager.Dispose();
        _gate.Dispose();
    }

    public void Dispose() => DisposeAsync().AsTask().GetAwaiter().GetResult();

    private sealed class Session(ToneTarget target, IntPtr handle)
    {
        private IntPtr _handle = handle;
        public ToneTarget Target { get; } = target;
        public IntPtr Handle => _handle;
        public IntPtr TakeHandle() => Interlocked.Exchange(ref _handle, IntPtr.Zero);
        public NativeSnapshot? LastStatus { get; set; }
        public bool HardwareStartLogged { get; set; }
    }

    private sealed class UsbConnectionReceiver : BroadcastReceiver
    {
        public Action<string, string?>? Callback { get; set; }

        public UsbConnectionReceiver() { }

        public override void OnReceive(Context? context, Intent? intent)
        {
            if (intent?.Action is not { } action ||
                (action != UsbManager.ActionUsbDeviceAttached && action != UsbManager.ActionUsbDeviceDetached))
                return;
            UsbDevice? device;
            if (System.OperatingSystem.IsAndroidVersionAtLeast(33))
            {
                using var deviceClass = Java.Lang.Class.FromType(typeof(UsbDevice));
                device = intent.GetParcelableExtra(UsbManager.ExtraDevice, deviceClass) as UsbDevice;
            }
            else
            {
                // The typed overload was added in API 33. Android 12 must use
                // the original API, including when a DAC is unplugged mid-test.
#pragma warning disable CS0618
                device = intent.GetParcelableExtra(UsbManager.ExtraDevice) as UsbDevice;
#pragma warning restore CS0618
            }
            Callback?.Invoke(action, device?.DeviceName);
        }
    }
}
