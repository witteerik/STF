// Copyright (c) 2026 Erik Witte. See License.txt in the repository root.

#if ANDROID
using Android.Content;
using Android.Hardware.Usb;
using SkiaSharp;
using VisioForge.Core;
using VisioForge.Core.GStreamer.Android.UVC;
using VisioForge.Core.Types;
using VisioForge.Core.Types.Events;
using VisioForge.Core.Types.X.Sources.AndroidUVC;
using VisioForge.Core.VideoCaptureX;
using VideoView = VisioForge.Core.UI.MAUI.VideoView;

namespace STFM.Extension.Otoscopy;

/// <summary>Direct USB/UVC capture. It never falls back to a built-in camera.</summary>
internal sealed class AndroidUsbOtoscopyCamera : IOtoscopyCamera
{
    private static readonly SemaphoreSlim SdkInitializationLock = new(1, 1);
    private static readonly object ProcessShutdownLock = new();
    private static readonly TimeSpan ShutdownWaitTimeout = TimeSpan.FromSeconds(15);
    // Closing a view may stop waiting while native shutdown continues. A new view
    // must join that shutdown too, and must never bypass a failed native cleanup.
    private static Task processShutdownTask = Task.CompletedTask;
    private readonly OtoscopyDiagnosticHistory sdkHistory = new();
    private string? sdkLogDirectory;
    private readonly VideoView preview = new()
    {
        HorizontalOptions = LayoutOptions.Fill,
        VerticalOptions = LayoutOptions.Fill
    };
    private readonly Context context = global::Android.App.Application.Context;
    private UsbChangeReceiver? receiver;
    private VideoCaptureCoreX? core;
    // Keep ownership of an in-flight (or failed) shutdown after clearing core.
    // A timeout is not cancellation and must never permit another USB open.
    private Task shutdownTask = Task.CompletedTask;
    private bool shutdownWaitTimedOut;
    private string? connectedDeviceId;
    private HashSet<string> knownDeviceIds = [];
    private volatile bool isConnected;
    private int deviceGeneration;
    private string? lastError;
    private string deviceDetails = "No USB camera has been opened yet.";
    private string modeDetails = "USB video descriptors have not been read yet.";
    private string requestedMode = "Not selected yet.";

    public View Preview => preview;
    public bool IsPreviewReady => preview.GetVideoView() is not null;
    public bool IsConnected => isConnected;
    public string Diagnostics => $"{deviceDetails}\n" +
        $"Requested mode: {requestedMode}\n" +
        $"Last camera/SDK error: {lastError ?? "none"}\n{modeDetails}";
    public event EventHandler? DevicesChanged;
    public event EventHandler<OtoscopyCameraErrorEventArgs>? Error;

    // The exported report includes files; internal status logging stays lightweight.
    string IOtoscopyCamera.Diagnostics => $"{Diagnostics}\n\n{sdkHistory.Describe(sdkLogDirectory)}";

    public Task<IReadOnlyList<OtoscopyCameraDevice>> GetCamerasAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(GetCameras());
    }

    private IReadOnlyList<OtoscopyCameraDevice> GetCameras()
        => AndroidUVCDevices.FindCameras()
            .Select(device => new OtoscopyCameraDevice(device.DeviceName,
                string.IsNullOrWhiteSpace(device.ProductName) ? "USB camera" : device.ProductName))
            .OrderBy(device => device.Id, StringComparer.Ordinal)
            .ToArray();

    public void StartWatching()
    {
        if (receiver is not null)
            return;

        knownDeviceIds = GetCameras().Select(device => device.Id).ToHashSet(StringComparer.Ordinal);
        var newReceiver = new UsbChangeReceiver(UsbDevicesChanged);
        var filter = new IntentFilter();
        filter.AddAction(UsbManager.ActionUsbDeviceAttached);
        filter.AddAction(UsbManager.ActionUsbDeviceDetached);
        try
        {
            if (OperatingSystem.IsAndroidVersionAtLeast(33))
                context.RegisterReceiver(newReceiver, filter, ReceiverFlags.NotExported);
            else
                context.RegisterReceiver(newReceiver, filter);
            receiver = newReceiver;
        }
        catch
        {
            newReceiver.Dispose();
            throw;
        }
    }

    public void StopWatching()
    {
        var oldReceiver = receiver;
        receiver = null;
        if (oldReceiver is null)
            return;
        try
        {
            context.UnregisterReceiver(oldReceiver);
        }
        finally
        {
            oldReceiver.Dispose();
        }
    }

    public async Task ConnectAsync(OtoscopyCameraDevice selected, CancellationToken cancellationToken)
    {
        await DisconnectAsync();
        await WaitForProcessShutdownAsync(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        sdkHistory.Clear();
        sdkLogDirectory = null;
        lastError = null;
        deviceDetails = $"Camera: {selected.Name}";
        modeDetails = "USB video descriptors have not been read yet.";
        requestedMode = "Not selected yet.";
        var nativeView = preview.GetVideoView()
            ?? throw new InvalidOperationException("The camera preview is not ready. Tap Reconnect to try again.");

        // Android also requires CAMERA permission for direct USB video capture.
        var permission = await Permissions.CheckStatusAsync<Permissions.Camera>();
        if (permission != PermissionStatus.Granted)
            permission = await Permissions.RequestAsync<Permissions.Camera>();
        cancellationToken.ThrowIfCancellationRequested();
        if (permission != PermissionStatus.Granted)
            throw new InvalidOperationException("Allow camera access in Android settings, then tap Reconnect.");

        var device = AndroidUVCDevices.FindCameras().FirstOrDefault(camera => camera.DeviceName == selected.Id)
            ?? throw new InvalidOperationException("The USB camera was disconnected. Reconnect the cable to try again.");
        deviceDetails = $"Camera: {selected.Name}\nUSB VID:PID: {device.VendorId:X4}:{device.ProductId:X4}\n" +
            $"Android: {(global::Android.OS.Build.VERSION.Release)}; tablet: {(global::Android.OS.Build.Model)}\n" +
            $"VisioForge managed SDK: {VideoCaptureCoreX.SDK_Version}";

        if (!await AndroidUVCDevices.RequestPermissionAsync(device, cancellationToken))
            throw new InvalidOperationException("USB camera access was not granted. Tap Reconnect to try again.");
        cancellationToken.ThrowIfCancellationRequested();

        await EnsureSdkInitializedAsync(cancellationToken);
        // Permission dialogs can yield while another view closes. Recheck the
        // process barrier immediately before creating/starting a capture engine.
        await WaitForProcessShutdownAsync(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();

        // Read standard descriptors only, after permission and before capture.
        // Do not call GetModes: it opens the native streaming bridge separately.
        // Apply the high-speed isochronous budget only to isochronous endpoints.
        // Bulk cameras such as OTOcam300 retain their advertised mode candidates.
        var capabilities = ReadCapabilities(device);
        cancellationToken.ThrowIfCancellationRequested();
        var selection = capabilities?.Select();
        if (selection is null && capabilities is { Modes.Count: > 0 })
        {
            lastError = capabilities.HasSupportedFormat
                ? "No advertised mode fits the Android capture SDK's frame-rate and USB compatibility limits. Copy camera details for analysis. No stream was started."
                : "The camera's video interface advertises no MJPEG or YUY2 modes supported by the Android capture SDK. Copy camera details for analysis. No stream was started.";
            requestedMode = "None: no compatible advertised mode.";
            throw new InvalidOperationException(lastError);
        }
        var source = new AndroidUVCSourceSettings
        {
            Device = device,
            Width = selection?.Mode.Width ?? 1280,
            Height = selection?.Mode.Height ?? 720,
            FrameRate = selection is null ? new VideoFrameRate(30)
                : new VideoFrameRate(10_000_000u, selection.Interval100Ns),
            Format = selection?.Mode.Format switch
            {
                "MJPEG" => AndroidUVCFrameFormat.MJPEG,
                "YUY2" => AndroidUVCFrameFormat.YUY2,
                _ => AndroidUVCFrameFormat.Unknown
            }
        };
        requestedMode = selection?.Describe() ??
            "Automatic 1280x720 @30 preference (no parsed video modes; SDK chooses the mode).";
        global::Android.Util.Log.Info("Otoscopy", Diagnostics);

        connectedDeviceId = selected.Id;
        var generation = Volatile.Read(ref deviceGeneration);

        var newCore = new VideoCaptureCoreX(nativeView)
        {
            Debug_Telemetry = false,
            Video_Source = source,
            Video_Play = true,
            Audio_Play = false,
            Audio_Record = false,
            Snapshot_Grabber_Enabled = true,
            Video_Renderer_IsSync = false,
            Video_Output_IsSync = false
        };

        core = newCore;
        newCore.OnError += CoreOnError;
        try
        {
            // Temporary detailed diagnostics for the OTOcam300. This does not
            // probe another mode, reopen the device, or change stream settings.
            if (device.VendorId == 0x0C33 && device.ProductId == 0x0302)
                EnableOtoCamDiagnostics(newCore);

            // StartAsync and snapshots have no cancellable overload. Keep ownership until
            // each native operation finishes; never dispose an engine underneath it.
            if (!await newCore.StartAsync())
                throw new InvalidOperationException(lastError ?? "Unable to start the USB camera. Close other camera apps and tap Reconnect.");
            cancellationToken.ThrowIfCancellationRequested();
            if (!await newCore.WaitForStartAsync(TimeSpan.FromSeconds(20), cancellationToken))
                throw new InvalidOperationException(lastError ?? "The camera did not start. Check the USB connection and tap Reconnect.");
            cancellationToken.ThrowIfCancellationRequested();

            if (generation != Volatile.Read(ref deviceGeneration) || lastError is not null ||
                !AndroidUVCDevices.FindCameras().Any(camera => camera.DeviceName == selected.Id))
                throw new InvalidOperationException(lastError ?? "The USB camera was disconnected while starting.");

            isConnected = true;
        }
        catch (Exception exception)
        {
            if (exception is not OperationCanceledException)
                lastError ??= exception.Message;
            await DisconnectAsync();
            throw;
        }
    }

    private UvcCameraCapabilities? ReadCapabilities(UsbDevice device)
    {
        try
        {
            using var manager = context.GetSystemService(Context.UsbService) as UsbManager
                ?? throw new InvalidOperationException("Android USB service unavailable.");
            using var connection = manager.OpenDevice(device)
                ?? throw new InvalidOperationException("Unable to open the USB descriptor handle.");
            byte[] descriptors;
            try
            {
                descriptors = connection.GetRawDescriptors()
                    ?? throw new InvalidOperationException("Android returned no USB descriptors.");
            }
            finally
            {
                // This handle never claims an interface, changes alternate settings,
                // submits video transfers, or issues a UVC PROBE/COMMIT/reset.
                // Close it before allowing the capture SDK to open the camera.
                connection.Close();
            }
            var capabilities = UvcCameraCapabilities.Parse(descriptors);
            modeDetails = capabilities.Describe() + "\nRaw USB descriptors (hex):\n" + Convert.ToHexString(descriptors);
            return capabilities;
        }
        catch (Exception exception)
        {
            // Descriptor access must not disable cameras that already worked via
            // the SDK. Retain the original automatic preference in this case.
            modeDetails = $"USB descriptor read failed: {exception.GetType().Name}: {exception.Message}";
            return null;
        }
    }

    public async Task<byte[]> CaptureJpegAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var activeCore = core;
        var generation = Volatile.Read(ref deviceGeneration);
        if (!isConnected || activeCore is null || !IsDevicePresent())
            throw new InvalidOperationException("Connect the USB camera before taking a picture.");

        using var bitmap = await activeCore.Snapshot_GetSKAsync();
        cancellationToken.ThrowIfCancellationRequested();
        if (bitmap is null)
            throw new InvalidOperationException("No camera frame is available yet. Wait for the preview and try again.");

        // Encode the original camera frame, not a screenshot of the scaled preview.
        var jpeg = await Task.Run(() =>
        {
            using var encoded = bitmap.Encode(SKEncodedImageFormat.Jpeg, 95)
                ?? throw new InvalidOperationException("The camera image could not be encoded.");
            return encoded.ToArray();
        }, cancellationToken);

        cancellationToken.ThrowIfCancellationRequested();
        if (!isConnected || generation != Volatile.Read(ref deviceGeneration) || !IsDevicePresent())
            throw new InvalidOperationException("The camera disconnected before the picture was captured. Please try again.");
        return jpeg;
    }

    public async Task DisconnectAsync()
    {
        isConnected = false;
        connectedDeviceId = null;
        var oldCore = core;
        if (oldCore is not null)
        {
            core = null;
            oldCore.OnError -= CoreOnError;
            shutdownWaitTimedOut = false;
            shutdownTask = RegisterShutdown(oldCore);
        }

        // The view serializes start/capture/stop. Repeated cleanup calls must still
        // join this same task, even if the first caller stopped waiting for it.
        if (shutdownWaitTimedOut && !shutdownTask.IsCompleted)
            throw new InvalidOperationException("The camera is still stopping. No new stream was opened. Close and restart the app before continuing.");

        try
        {
            await shutdownTask.WaitAsync(ShutdownWaitTimeout);
        }
        catch (TimeoutException) when (!shutdownTask.IsFaulted)
        {
            shutdownWaitTimedOut = true;
            lastError = "Camera shutdown did not finish within 15 seconds. No new stream was opened. Close and restart the app before continuing.";
            throw new InvalidOperationException(lastError);
        }
        catch (Exception ex)
        {
            lastError = "Camera shutdown failed. No new stream was opened. Close and restart the app before continuing.";
            // Leave the failed task in place: another connection must not bypass
            // an engine whose USB resources may not have been released safely.
            throw new InvalidOperationException(lastError, ex);
        }
    }

    private static Task RegisterShutdown(VideoCaptureCoreX oldCore)
    {
        var completion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        lock (ProcessShutdownLock)
        {
            // Publish before invoking SDK code, which may complete synchronously
            // or raise callbacks. Never replace a pending/faulted barrier with a
            // later successful shutdown from another view.
            processShutdownTask = processShutdownTask.IsCompletedSuccessfully
                ? completion.Task
                : Task.WhenAll(processShutdownTask, completion.Task);
        }

        _ = CompleteShutdownAsync(oldCore, completion);
        return completion.Task;
    }

    private static async Task CompleteShutdownAsync(VideoCaptureCoreX oldCore, TaskCompletionSource<bool> completion)
    {
        try
        {
            await StopAndDisposeCoreAsync(oldCore).ConfigureAwait(false);
            completion.TrySetResult(true);
        }
        catch (Exception ex)
        {
            completion.TrySetException(ex);
        }
    }

    private async Task WaitForProcessShutdownAsync(CancellationToken cancellationToken)
    {
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
        while (true)
        {
            Task previousShutdown;
            lock (ProcessShutdownLock)
                previousShutdown = processShutdownTask;

            try
            {
                var remaining = ShutdownWaitTimeout - elapsed.Elapsed;
                if (remaining <= TimeSpan.Zero)
                    throw new TimeoutException();
                // Cancelling the caller's wait does not cancel native shutdown.
                await previousShutdown.WaitAsync(remaining, cancellationToken);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                throw;
            }
            catch (TimeoutException) when (!previousShutdown.IsFaulted)
            {
                lastError = "An earlier camera shutdown is still running. No new stream was opened. Close and restart the app before continuing.";
                throw new InvalidOperationException(lastError);
            }
            catch (Exception ex)
            {
                lastError = "An earlier camera shutdown failed. No new stream was opened. Close and restart the app before continuing.";
                throw new InvalidOperationException(lastError, ex);
            }

            lock (ProcessShutdownLock)
            {
                if (ReferenceEquals(previousShutdown, processShutdownTask))
                    return;
            }
            // Another view registered a shutdown while this wait was pending.
        }
    }

    private static async Task StopAndDisposeCoreAsync(VideoCaptureCoreX oldCore)
    {
        // Await stream shutdown before disposing the engine. No delays, blocking
        // waits, overlapping cleanup, or forced USB reset are used here.
        try
        {
            await oldCore.StopAsync().ConfigureAwait(false);
        }
        finally
        {
            await oldCore.DisposeAsync().ConfigureAwait(false);
        }
    }

    public async ValueTask DisposeAsync()
    {
        StopWatching();
        await DisconnectAsync();
        // VisioForgeX is shared across the process. Do not destroy another view's SDK.
    }

    private bool IsDevicePresent()
        => connectedDeviceId is not null &&
           AndroidUVCDevices.FindCameras().Any(device => device.DeviceName == connectedDeviceId);

    private static async Task EnsureSdkInitializedAsync(CancellationToken cancellationToken)
    {
        await SdkInitializationLock.WaitAsync(cancellationToken);
        try
        {
            if (!VisioForgeX.IsSDKInitialized)
                await VisioForgeX.InitSDKAsync();
        }
        finally
        {
            SdkInitializationLock.Release();
        }
    }

    private void EnableOtoCamDiagnostics(VideoCaptureCoreX capture)
    {
        try
        {
            // Previous native shutdown has completed before reaching this point.
            // This private directory contains only otoscopy diagnostic files.
            var directory = Path.Combine(FileSystem.CacheDirectory, "otoscopy-sdk");
            Directory.CreateDirectory(directory);
            foreach (var file in Directory.EnumerateFiles(directory))
                File.Delete(file);
            capture.Debug_Dir = directory;
            capture.Debug_Mode = true;
            sdkLogDirectory = directory;
            sdkHistory.Add("Detailed OTOcam300 SDK logging enabled for this connection attempt.");
        }
        catch (Exception exception)
        {
            // Optional diagnostics must never prevent an otherwise working camera.
            sdkHistory.Add($"Could not enable SDK file logging: {exception.Message}");
        }
    }

    private void CoreOnError(object? sender, ErrorsEventArgs args)
    {
        if (!ReferenceEquals(sender, core))
            return;

        sdkHistory.Add($"{args.Timestamp:O} [{args.Level}] {args.CallSite}: {args.Message}\n{args.StackTrace}");
        // OnError also carries informational messages and warnings. Treating
        // those as fatal can stop capture merely because debug logging is on.
        if (args.Level != DebugLevel.Error)
            return;

        var message = string.IsNullOrWhiteSpace(args.Message) ? "Unspecified camera SDK error." : args.Message;
        global::Android.Util.Log.Warn("Otoscopy", message);
        // Preserve the first failure: a later generic 'stopped in Ready' error
        // must not replace it or queue another disconnect in the view.
        if (Interlocked.CompareExchange(ref lastError, message, null) is not null)
            return;
        isConnected = false;
        Interlocked.Increment(ref deviceGeneration);
        Error?.Invoke(this, new OtoscopyCameraErrorEventArgs(message));
    }

    private void UsbDevicesChanged(Intent? intent)
    {
        try
        {
            var current = GetCameras().Select(device => device.Id).ToHashSet(StringComparer.Ordinal);
            bool changed = !knownDeviceIds.SetEquals(current);
            knownDeviceIds = current;
            // A quickly reconnected camera can reuse its device path before enumeration.
            // Honour the detach notification as well as the current list in that case.
            bool wasDetached = false;
            if (intent?.Action == UsbManager.ActionUsbDeviceDetached && connectedDeviceId is not null)
            {
                UsbDevice? removedDevice;
                if (OperatingSystem.IsAndroidVersionAtLeast(33))
                    removedDevice = intent.GetParcelableExtra(UsbManager.ExtraDevice,
                        Java.Lang.Class.FromType(typeof(UsbDevice))) as UsbDevice;
                else
                {
#pragma warning disable CS0618 // Typed overload is available only from Android 13.
                    removedDevice = intent.GetParcelableExtra(UsbManager.ExtraDevice) as UsbDevice;
#pragma warning restore CS0618
                }
                wasDetached = removedDevice is null || removedDevice.DeviceName == connectedDeviceId;
            }
            // Invalidate immediately, before the view queues its serialized disconnect.
            bool disconnected = connectedDeviceId is not null &&
                (wasDetached || !current.Contains(connectedDeviceId));
            if (disconnected)
            {
                isConnected = false;
                Interlocked.Increment(ref deviceGeneration);
            }
            if (changed || disconnected)
                DevicesChanged?.Invoke(this, EventArgs.Empty);
        }
        catch (Exception ex)
        {
            isConnected = false;
            Interlocked.Increment(ref deviceGeneration);
            Error?.Invoke(this, new OtoscopyCameraErrorEventArgs(ex.Message));
        }
    }

    private sealed class UsbChangeReceiver(Action<Intent?> changed) : BroadcastReceiver
    {
        public override void OnReceive(Context? context, Intent? intent) => changed(intent);
    }
}
#endif
